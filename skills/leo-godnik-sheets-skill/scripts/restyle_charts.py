"""Диаграммы готовой таблицы: цвета стиля у прежних диаграмм и новые диаграммы на отдельном листе.

`recolor_chart` меняет только цвета рядов и точек (`spPr` внутри `ser` и `dPt`), правкой байтов
по позициям тегов: ссылки на данные, подписи и всё остальное в диаграмме остаются как были.

`check_charts` проверяет описание новых диаграмм, `add_charts_sheet` собирает их во временной книге
тем же кодом, что и для новых таблиц (`_build_chart`), и переносит готовые части в файл человека
последним листом «Диаграммы». Прежние листы, их порядок и имена диапазонов не меняются.

Описание новых диаграмм — список (или {"charts": [...]}) из элементов
    {"chart": "bar|line|doughnut", "title": "…", "sheet": "Лист1", "header_row": 1,
     "first_row": 2, "last_row": 13, "x": "A", "y": ["C", "D"]}
"""
import io
import posixpath
import re
import zipfile
from collections import defaultdict
from types import SimpleNamespace
from xml.sax.saxutils import escape, quoteattr

from openpyxl import Workbook

from build_sheet import CHART_ROWS, CHARTS, LINE_WIDTH, Context, _anchor_chart, _build_chart, _clean
from xlsx_parts import Unsupported, col_letters, col_number, rels_name, resolve_target, splice, start_tag_end, tags

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_SHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"
CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
CT_RELS = "application/vnd.openxmlformats-package.relationships+xml"
REL_SHEET = REL_NS + "/worksheet"
REL_DRAWING = REL_NS + "/drawing"
REL_CHART = REL_NS + "/chart"

SHEET_NAME = "Диаграммы"
SPAN = 10           # колонок под диаграмму на новом листе
GAP_ROWS = 2        # пустых строк между диаграммами
TITLE_HEIGHT = 30   # высота строки с названием диаграммы, пункты
DEFAULT_WIDTH = b"9.140625"  # обычная ширина колонки нового листа (шрифт 11 пт)
SLICE_EDGE = 19050  # разделитель секторов, EMU (как в новых таблицах)
MARKER_EDGE = 9525  # обводка маркера, EMU
LAST_ROW, LAST_COLUMN = 1048576, 16384

# --- цвета прежних диаграмм ---

COLOUR_TAGS = {"srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"}
KEEP = {"alpha", "alphaMod", "alphaOff"}  # прозрачность; остальные преобразования относятся к старому цвету
COLOUR_PARENTS = {"solidFill", "gs", "fgClr"}  # заливка, точки градиента, узор (фон узора не трогаем)
FILLS = {"noFill", "solidFill", "gradFill", "pattFill", "blipFill", "grpFill"}
GEOMETRY = {"xfrm", "custGeom", "prstGeom"}
AFTER_LINE = {"effectLst", "effectDag", "scene3d", "sp3d", "extLst"}
LINE_GROUPS = {"lineChart", "line3DChart", "scatterChart", "radarChart"}
NO_INSERT_GROUPS = {"stockChart", "surfaceChart", "surface3DChart"}  # там цвет рядов задаёт сам вид диаграммы
PIE_GROUPS = {"pieChart", "pie3DChart", "doughnutChart", "ofPieChart"}
SERIES_HEAD = ("idx", "order", "tx")
AFTER_POINTS = {"dLbls", "trendline", "errBars", "cat", "val", "xVal", "yVal", "smooth", "shape",
                "bubbleSize", "bubble3D", "extLst"}
AFTER_POINT_SPPR = {"pictureOptions", "extLst"}


def _hex(color):
    return color.lstrip("#").upper()[:6].encode()


def _prefix(data, t):
    head = data[t.start + 1:t.start + 1 + 64]
    colon = head.find(b":")
    end = min((i for i in (head.find(b" "), head.find(b">"), head.find(b"/")) if i >= 0), default=len(head))
    return head[:colon + 1] if 0 <= colon < end else b""


def _close_pos(data, t):
    """Позиция `</` закрывающего тега (для вставки последним ребёнком)."""
    return data.rindex(b"</", t.start, t.end)


def _self_closing(data, t):
    return start_tag_end(data, t.start) == t.end


def _solid(colour, declare=True):
    ns = b' xmlns:a="%s"' % A_NS.encode() if declare else b""
    return b'<a:solidFill%s><a:srgbClr val="%s"/></a:solidFill>' % (ns, colour)


def _line(colour, declare=True, width=LINE_WIDTH, rounded=True):
    ns = b' xmlns:a="%s"' % A_NS.encode() if declare else b""
    cap, tail = (b' cap="rnd"', b"<a:round/>") if rounded else (b"", b"")
    return b'<a:ln%s w="%d"%s>%s%s</a:ln>' % (ns, width, cap, _solid(colour, False), tail)


def _mode_line(mode, colour, edge, declare=True):
    """Линия по виду: у графика — цвета ряда, у сектора — разделитель цвета фона, у маркера — тонкая обводка."""
    if mode == "slice":
        return _line(edge, declare, SLICE_EDGE, False)
    if mode == "marker":
        return _line(colour, declare, MARKER_EDGE, False)
    return _line(colour, declare)


def _body(mode, colour, edge, declare=True):
    """Содержимое нового `spPr` по виду: линия, заливка, сектор с разделителем, маркер."""
    if mode == "line":
        return _mode_line(mode, colour, edge, declare)
    if mode in ("slice", "marker"):
        return _solid(colour, declare) + _mode_line(mode, colour, edge, declare)
    return _solid(colour, declare)


def _new_sppr(p, mode, colour, edge):
    return b'<%sspPr xmlns:a="%s">%s</%sspPr>' % (p, A_NS.encode(), _body(mode, colour, edge, False), p)


class _Tree:
    def __init__(self, data):
        self.data = data
        self.ts = list(tags(data))
        self.parent, self.kids = [], defaultdict(list)
        stack = []
        for i, t in enumerate(self.ts):
            del stack[t.depth:]
            p = stack[-1] if stack else None
            self.parent.append(p)
            self.kids[p].append(i)
            stack.append(i)

    def name(self, i):
        return self.ts[i].name

    def kid(self, i, name):
        return next((k for k in self.kids[i] if self.ts[k].name == name), None)

    def inside(self, i):
        """Все потомки элемента `i` по порядку."""
        end = self.ts[i].end
        j = i + 1
        while j < len(self.ts) and self.ts[j].start < end:
            yield j
            j += 1

    def ancestors(self, j, stop):
        p = self.parent[j]
        while p is not None and p != stop:
            yield p
            p = self.parent[p]


def _paint(tree, sp, colour, mode, insert, edge):
    """Правки одного `spPr`.

    mode: "line" — цвет у линии (и у заливки, если она есть), "fill" — цвет у заливки, линия как была
    (обводка столбцов и областей — решение автора), "slice" — заливка сектора, а его линия-разделитель
    цвета фона, "marker" — заливка и обводка маркера. При `insert` недостающая заливка или линия
    добавляется; «нет заливки» и «нет линии» остаются."""
    data, ts = tree.data, tree.ts
    edits = []
    for j in tree.inside(sp):
        t = ts[j]
        if t.name not in COLOUR_TAGS or tree.name(tree.parent[j]) not in COLOUR_PARENTS:
            continue
        up = [tree.name(a) for a in tree.ancestors(j, sp)]
        if any(a in AFTER_LINE for a in up):
            continue
        new_colour = colour
        if "ln" in up:
            if mode == "fill":
                continue
            if mode == "slice":
                new_colour = edge
        p = _prefix(data, t)
        kept = b"".join(data[ts[k].start:ts[k].end] for k in tree.kids[j] if ts[k].name in KEEP)
        new = b'<%ssrgbClr val="%s"' % (p, new_colour)
        new += b">" + kept + b"</%ssrgbClr>" % p if kept else b"/>"
        edits.append((t.start, t.end, new))
    if not insert:
        return edits
    t = ts[sp]
    kids = tree.kids[sp]
    if not kids:
        head = data[t.start:start_tag_end(data, t.start)]
        if head.endswith(b"/>"):
            head = head[:-2].rstrip() + b">"
        return [(t.start, t.end, head + _body(mode, colour, edge) + b"</%sspPr>" % _prefix(data, t))]
    if mode in ("fill", "slice", "marker") and not any(tree.name(k) in FILLS for k in kids):
        nxt = next((k for k in kids if tree.name(k) not in GEOMETRY), None)
        pos = ts[nxt].start if nxt is not None else _close_pos(data, t)
        edits.append((pos, pos, _solid(colour)))
    if mode in ("line", "slice", "marker"):
        ink = edge if mode == "slice" else colour
        ln = tree.kid(sp, "ln")
        if ln is None:
            nxt = next((k for k in kids if tree.name(k) in AFTER_LINE), None)
            pos = ts[nxt].start if nxt is not None else _close_pos(data, t)
            edits.append((pos, pos, _mode_line(mode, colour, edge)))
        elif not any(tree.name(k) in FILLS for k in tree.kids[ln]):
            lt = ts[ln]
            if _self_closing(data, lt):
                head = data[lt.start:lt.end][:-2].rstrip() + b">"
                edits.append((lt.start, lt.end, head + _solid(ink) + b"</%sln>" % _prefix(data, lt)))
            else:
                pos = start_tag_end(data, lt.start)
                edits.append((pos, pos, _solid(ink)))
    return edits


def _marker_edits(tree, owner, colour, insert, edge):
    """Цвет маркера ряда или точки (`marker/spPr`); маркер «нет» не трогаем."""
    ts, data = tree.ts, tree.data
    m = tree.kid(owner, "marker")
    if m is None or _self_closing(data, ts[m]):
        return []
    symbol = tree.kid(m, "symbol")
    if symbol is not None and ts[symbol].attrs.get("val") == "none":
        return []
    sp = tree.kid(m, "spPr")
    if sp is not None:
        return _paint(tree, sp, colour, "marker", insert, edge)
    if not insert or not tree.kids[m]:
        return []  # пустой <marker></marker> — маркер по умолчанию, его вид не наш
    nxt = tree.kid(m, "extLst")
    pos = ts[nxt].start if nxt is not None else _close_pos(data, ts[m])
    return [(pos, pos, _new_sppr(_prefix(data, ts[m]), "marker", colour, edge))]


_RANGE = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$")


def _point_count(tree, ser):
    """Сколько точек у ряда: из кеша значений, а если его нет — по диапазону ссылки."""
    data, ts = tree.data, tree.ts
    for name in ("val", "yVal", "cat", "xVal"):
        src = tree.kid(ser, name)
        if src is None:
            continue
        for j in tree.inside(src):
            if ts[j].name == "ptCount":
                try:
                    return int(ts[j].attrs.get("val", "0"))
                except ValueError:
                    break
        for j in tree.inside(src):
            if ts[j].name == "f":
                body = data[start_tag_end(data, ts[j].start):_close_pos(data, ts[j])].decode("utf-8", "replace")
                m = _RANGE.search(body.rsplit("!", 1)[-1].strip())
                if m:
                    c1, r1 = col_number(m.group(1)), int(m.group(2))
                    c2, r2 = (col_number(m.group(3)), int(m.group(4))) if m.group(3) else (c1, r1)
                    return max(abs(r2 - r1), abs(c2 - c1)) + 1
    return 0


def _mix(colour, share):
    """Цвет, осветлённый к белому на долю `share` (байты RRGGBB)."""
    rgb = [int(colour[i:i + 2], 16) for i in (0, 2, 4)]
    return ("%02X%02X%02X" % tuple(round(v + (255 - v) * share) for v in rgb)).encode()


def point_colours(hexes, count):
    """Цвета точек по кругу так, чтобы соседние секторы (и последний с первым) не совпадали."""
    pal = list(dict.fromkeys(hexes))
    while len(pal) < 3:
        pal.append(_mix(pal[0], 0.35 * len(pal)))
    out = [pal[i % len(pal)] for i in range(count)]
    if count > 1 and out[-1] == out[0]:
        out[-1] = next(c for c in pal if c != out[0] and c != out[-2])
    return out


def recolor_chart(data, colors, edge="#FFFFFF"):
    """Диаграмма (`xl/charts/chartN.xml`) с цветами стиля у рядов, точек и маркеров; остальное байт в байт.

    Цвета идут по кругу. Элемент цвета внутри заливки и линии заменяется целиком, прозрачность
    остаётся; «нет заливки» остаётся. Ряду без своего оформления добавляется `spPr` сразу после
    названия ряда; у линейных графиков окрашивается линия и маркеры. Обводка столбцов и областей
    остаётся прежней. В круговых и кольцевых (и при «разных цветах точек») свой цвет получает каждая
    точка, соседние секторы разного цвета, а разделители секторов — цвета фона `edge`."""
    hexes = [_hex(c) for c in colors]
    if not hexes:
        return data
    edge = _hex(edge)
    tree = _Tree(data)
    ts = tree.ts
    edits = []
    k = 0
    for gi, g in enumerate(ts):
        if not g.name.endswith("Chart") or tree.parent[gi] is None or tree.name(tree.parent[gi]) != "plotArea":
            continue
        sers = [i for i in tree.kids[gi] if ts[i].name == "ser"]
        vary_el = tree.kid(gi, "varyColors")
        vary = (vary_el is not None and ts[vary_el].attrs.get("val", "1").lower() in ("1", "true")
                and (g.name in PIE_GROUPS or len(sers) == 1))
        mode = "line" if g.name in LINE_GROUPS else "slice" if g.name in PIE_GROUPS else "fill"
        insert = g.name not in NO_INSERT_GROUPS
        for si in sers:
            colour = hexes[k % len(hexes)]
            k += 1
            sp = tree.kid(si, "spPr")
            if sp is not None:
                edits += _paint(tree, sp, colour, mode, insert and not vary, edge)
            elif insert and not vary:
                head = [i for i in tree.kids[si] if ts[i].name in SERIES_HEAD]
                pos = ts[head[-1]].end if head else start_tag_end(data, ts[si].start)
                edits.append((pos, pos, _new_sppr(_prefix(data, ts[si]), mode, colour, edge)))
            if mode == "line":
                edits += _marker_edits(tree, si, colour, insert, edge)
            points = []
            for pi in (i for i in tree.kids[si] if ts[i].name == "dPt"):
                idx_el = tree.kid(pi, "idx")
                try:
                    idx = int(ts[idx_el].attrs.get("val", "0")) if idx_el is not None else 0
                except ValueError:
                    idx = 0
                points.append((pi, idx))
            count = max([_point_count(tree, si)] + [idx + 1 for _, idx in points]) if vary else 0
            shades = point_colours(hexes, count) if vary else []
            for pi, idx in points:
                pc = shades[idx] if vary else hexes[k % len(hexes)]
                psp = tree.kid(pi, "spPr")
                if psp is not None:
                    edits += _paint(tree, psp, pc, mode, insert, edge)
                elif insert:
                    nxt = next((i for i in tree.kids[pi] if ts[i].name in AFTER_POINT_SPPR), None)
                    pos = ts[nxt].start if nxt is not None else _close_pos(data, ts[pi])
                    edits.append((pos, pos, _new_sppr(_prefix(data, ts[pi]), mode, pc, edge)))
                if mode == "line":
                    edits += _marker_edits(tree, pi, pc, insert, edge)
            if vary and insert:
                p = _prefix(data, ts[si])
                seen = {idx for _, idx in points}
                new = b"".join(
                    b'<%sdPt><%sidx val="%d"/>%s</%sdPt>' % (p, p, n, _new_sppr(p, mode, shades[n], edge), p)
                    for n in range(count) if n not in seen)
                if new:
                    nxt = next((i for i in tree.kids[si] if ts[i].name in AFTER_POINTS), None)
                    pos = ts[nxt].start if nxt is not None else _close_pos(data, ts[si])
                    edits.append((pos, pos, new))
    return splice(data, edits) if edits else data


# --- описание новых диаграмм ---

def _bad(detail):
    return Unsupported("В описании диаграмм ошибка: %s." % detail,
                       "Поправьте описание диаграмм и запустите оформление снова.")


_LETTERS = re.compile(r"^[A-Za-z]{1,3}$")


def _letter(value, label, what):
    if not isinstance(value, str) or not _LETTERS.match(value) or col_number(value) > LAST_COLUMN:
        raise _bad("у %s %s «%s» не читается, нужна буква колонки, например B" % (label, what, value))
    return value.upper()


MAX_RING_ROWS = 4  # в палитре стиля 4 цвета: у кольца с 5 строками цвета долей повторятся


def _is_row(x):
    return type(x) is int and 1 <= x <= LAST_ROW


def check_charts(charts, sheets, cells_of):
    """Проверенный список новых диаграмм. `sheets` — имена листов с данными, `cells_of(имя)` — ячейки листа.

    Ошибка описания даёт `Unsupported` с понятной причиной."""
    if isinstance(charts, dict):
        charts = charts.get("charts")
    if not isinstance(charts, list):
        raise _bad("нужен список диаграмм")
    out = []
    for n, item in enumerate(charts, 1):
        if not isinstance(item, dict):
            raise _bad("диаграмма %d описана не полями" % n)
        title = item.get("title")
        label = "диаграммы %d" % n + (" «%s»" % title if isinstance(title, str) and title.strip() else "")
        if title is not None and not isinstance(title, str):
            raise _bad("у %s название (title) должно быть текстом" % label)
        kind = item.get("chart")
        if kind not in CHARTS:
            raise _bad("у %s вид «%s» не подходит, можно: %s" % (label, kind, ", ".join(CHARTS)))
        sheet = item.get("sheet")
        if not isinstance(sheet, str) or sheet not in sheets:
            raise _bad("у %s указан лист «%s», а такого листа с данными в файле нет; есть: %s"
                       % (label, sheet, ", ".join("«%s»" % s for s in sheets)))
        x = _letter(item.get("x"), label, "колонка подписей x")
        y = item.get("y")
        if not isinstance(y, list) or not y:
            raise _bad("у %s поле y должно быть непустым списком букв колонок с числами" % label)
        y = [_letter(v, label, "колонка ряда") for v in y]
        if kind == "doughnut" and len(y) != 1:
            raise _bad("у %s вид doughnut (кольцо), у него ровно одна колонка в y, а сейчас %d" % (label, len(y)))
        header, first, last = item.get("header_row"), item.get("first_row"), item.get("last_row")
        if header is not None and not _is_row(header):
            raise _bad("у %s номер строки шапки (header_row) должен быть целым числом от 1" % label)
        if not (_is_row(first) and _is_row(last)) or first > last:
            raise _bad("у %s строки данных first_row и last_row должны быть целыми числами от 1, "
                       "и первая не больше последней" % label)
        if kind == "doughnut" and last - first + 1 > MAX_RING_ROWS:
            raise _bad("у %s вид doughnut (кольцо), у него не больше %d строк: в палитре стиля %d цвета, а сейчас "
                       "строк %d (%d–%d); для такого числа строк возьми bar"
                       % (label, MAX_RING_ROWS, MAX_RING_ROWS, last - first + 1, first, last))
        if header is not None and header >= first:
            raise _bad("у %s строка шапки (%d) должна стоять выше строк данных (%d–%d)" % (label, header, first, last))
        cells = cells_of(sheet)
        bottom = max((r for r, _ in cells), default=0)
        if last > bottom:
            raise _bad("у %s строки %d–%d выходят за данные листа «%s»: последняя строка с данными — %d"
                       % (label, first, last, sheet, bottom))
        for col in y:
            c = col_number(col)
            if not any(cells.get((r, c)) is not None and cells[(r, c)].kind in ("num", "formula")
                       for r in range(first, last + 1)):
                raise _bad("у %s в колонке %s на листе «%s» в строках %d–%d нет чисел"
                           % (label, col, sheet, first, last))
        out.append({"chart": kind, "title": title.strip() if isinstance(title, str) else "", "sheet": sheet,
                    "header_row": header, "first_row": first, "last_row": last, "x": x, "y": y})
    return out


# --- новые диаграммы на отдельном листе ---

def _free_name(sheet_names):
    taken = {s.casefold() for s in sheet_names}
    name, n = SHEET_NAME, 2
    while name.casefold() in taken:
        name = "%s %d" % (SHEET_NAME, n)
        n += 1
    return name


def _free_part(used, pattern):
    low = {u.lower() for u in used}
    n = 1
    while (pattern % n).lower() in low:
        n += 1
    name = pattern % n
    used.add(name)
    return name


def _number_kind(book, cells):
    """Формат колонки для оси: доли, если у ячеек процентный формат, иначе числа с разрядами."""
    codes = []
    for cell in cells:
        num = book.xf(cell.style).numfmt
        codes.append("0%" if num == 9 else "0.00%" if num == 10 else book.formats.get(num, ""))
    pct = [c for c in codes if "%" in c]
    if pct and len(pct) * 2 >= len(codes):
        m = re.search(r"0[.,](0+)", pct[0])
        return "percent", len(m.group(1)) if m else 0
    values = [c.value for c in cells if c.kind == "num"]
    return "money", 0 if all(float(v).is_integer() for v in values) else 2


def _table(book, cells, item):
    first, last, header = item["first_row"], item["last_row"], item["header_row"]

    def title(col):
        cell = cells.get((header, col_number(col))) if header else None
        if cell is not None and cell.kind == "text" and cell.value.strip():
            return cell.value.strip()
        if cell is not None and cell.kind == "num":
            v = cell.value
            return str(int(v)) if float(v).is_integer() else str(v)
        return "Колонка %s" % col

    columns, seen = [], set()
    for key in [item["x"]] + item["y"]:
        if key in seen:
            continue
        seen.add(key)
        if key == item["x"] and key not in item["y"]:
            columns.append({"key": key, "title": title(key), "format": "text"})
        else:
            filled = [cells[(r, col_number(key))] for r in range(first, last + 1) if cells.get((r, col_number(key))) is not None
                      and cells[(r, col_number(key))].kind == "num"]
            fmt, decimals = _number_kind(book, filled)
            columns.append({"key": key, "title": title(key), "format": fmt, "decimals": decimals})
    rows = []
    for r in range(first, last + 1):
        row = []
        for col in columns:
            cell = cells.get((r, col_number(col["key"])))
            row.append(cell.value if cell is not None and cell.kind == "num" else None)
        rows.append(row)
    return SimpleNamespace(sheet=item["sheet"], cols={c["key"]: (col_number(c["key"]),) for c in columns},
                           first_row=first, last_row=last, has_rows=True,
                           block={"columns": columns, "rows": rows})


def _sheet_xml(titles, title_xf, page_xf=None):
    rows = []
    for row, title in titles:
        cells = [b'<c r="A%d" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>'
                 % (row, title_xf, escape(_clean(title)).encode())]
        for c in range(2, SPAN + 1):
            cells.append(b'<c r="%s%d" s="%d"/>' % (col_letters(c).encode(), row, title_xf))
        rows.append(b'<row r="%d" ht="%d" customHeight="1">%s</row>' % (row, TITLE_HEIGHT, b"".join(cells)))
    # фон страницы у всех колонок, как у оформленных листов: в тёмных стилях диаграммы не на белом
    cols = (b'<cols><col min="1" max="%d" width="%s" style="%d"/></cols>' % (LAST_COLUMN, DEFAULT_WIDTH, page_xf)
            if page_xf is not None else b"")
    return (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            b'<worksheet xmlns="%s" xmlns:r="%s"><sheetViews><sheetView showGridLines="0" workbookViewId="0"/>'
            b'</sheetViews><sheetFormatPr defaultRowHeight="15"/>%s<sheetData>%s</sheetData>'
            b'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
            b'<drawing r:id="rId1"/></worksheet>' % (MAIN_NS.encode(), REL_NS.encode(), cols, b"".join(rows)))


def _rels_xml(items):
    body = b"".join(b'<Relationship Id=%s Type="%s" Target=%s/>' % (quoteattr(i).encode(), t.encode(),
                                                                       quoteattr(target).encode())
                    for i, t, target in items)
    return (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="%s">%s</Relationships>'
            % (PKG_REL_NS.encode(), body))


def _build_parts(charts, style, target, cells_of, book, name):
    """Временная книга с диаграммами: (xml рисунка, связи рисунка {rId: имя диаграммы}, {имя: xml}, названия)."""
    wb = Workbook()
    host = wb.active
    host.title = name
    ctx = Context(spec={"target": target, "currency": ""}, theme=style, wb=wb, labels={})
    for item in charts:
        if item["sheet"] not in ctx.sheets:
            ctx.sheets[item["sheet"]] = wb.create_sheet(item["sheet"])
    titles = []
    row = 1
    for item in charts:
        table = _table(book, cells_of(item["sheet"]), item)
        block = {"type": "chart", "chart": item["chart"], "x": item["x"], "y": item["y"], "title": item["title"]}
        chart = _build_chart(ctx, block, table)
        _anchor_chart(chart, SimpleNamespace(row=row, col=1, span=SPAN, rows=CHART_ROWS))
        host.add_chart(chart)
        if item["title"]:
            titles.append((row, item["title"]))
        row += CHART_ROWS + GAP_ROWS
    buf = io.BytesIO()
    wb.save(buf)
    with zipfile.ZipFile(io.BytesIO(buf.getvalue())) as z:
        names = set(z.namelist())

        def rels_of(part):
            rn = rels_name(part)
            if rn not in names:
                return []
            return [(t.attrs.get("Id"), t.attrs.get("Type", ""), resolve_target(part, t.attrs.get("Target", "")))
                    for t in tags(z.read(rn)) if t.name == "Relationship"]

        wb_rels = {i: tgt for i, _, tgt in rels_of("xl/workbook.xml")}
        host_part = None
        for t in tags(z.read("xl/workbook.xml")):
            if t.name == "sheet" and t.attrs.get("name") == name:
                host_part = wb_rels[t.attrs["{%s}id" % REL_NS]]
        drawing = next(tgt for _, typ, tgt in rels_of(host_part) if typ.endswith("/drawing"))
        chart_rels = [(i, tgt) for i, typ, tgt in rels_of(drawing) if typ.endswith("/chart")]
        return z.read(drawing), chart_rels, {tgt: z.read(tgt) for _, tgt in chart_rels}, titles


def _insert_before_close(data, edits_extra=b""):
    root = next(tags(data))
    if _self_closing(data, root):
        head = data[root.start:root.end][:-2].rstrip() + b">"
        return data[:root.start] + head + edits_extra + b"</%s%s>" % (_prefix(data, root), root.name.encode()) \
            + data[root.end:]
    pos = _close_pos(data, root)
    return data[:pos] + edits_extra + data[pos:]


def add_charts_sheet(pkg, book, charts, style, target, title_xf, page_xf=lambda: None):
    """Новые диаграммы последним листом. Возвращает (имя листа, новые части файла)."""
    name = _free_name([s.name for s in pkg.sheets()])

    def cells_of(sheet_name):
        part = next(s.part for s in pkg.sheets() if s.name == sheet_name)
        return book.sheet(part)[0]

    drawing_xml, chart_rels, chart_xml, titles = _build_parts(charts, style, target, cells_of, book, name)
    used = set(pkg.names())
    sheet_part = _free_part(used, "xl/worksheets/sheet%d.xml")
    drawing_part = _free_part(used, "xl/drawings/drawing%d.xml")
    rename = {old: _free_part(used, "xl/charts/chart%d.xml") for _, old in chart_rels}
    xf = title_xf() if titles else 0
    parts = {
        sheet_part: _sheet_xml(titles, xf, page_xf()),
        rels_name(sheet_part): _rels_xml([("rId1", REL_DRAWING, posixpath.relpath(drawing_part, "xl/worksheets"))]),
        drawing_part: drawing_xml,
        rels_name(drawing_part): _rels_xml([(i, REL_CHART, posixpath.relpath(rename[old], "xl/drawings"))
                                            for i, old in chart_rels]),
    }
    for old, new in rename.items():
        parts[new] = chart_xml[old]
    for part, data in parts.items():
        pkg.add(part, data)

    # книга: новый лист в конце списка листов
    wb_part = pkg.workbook_part()
    wb_rels_part = rels_name(wb_part)
    ids = {r.id for r in pkg.rels(wb_part)}
    n = 1
    while "rId%d" % n in ids:
        n += 1
    rid = "rId%d" % n
    data = pkg.read(wb_part)
    ts = list(tags(data))
    root = ts[0]
    sheets_tag = next(t for t in ts if t.name == "sheets" and t.depth == 1)
    sheet_ids = [int(t.attrs["sheetId"]) for t in ts if t.name == "sheet" and t.depth == 2
                 and t.attrs.get("sheetId", "").isdigit()]
    root_head = data[root.start:start_tag_end(data, root.start)].decode("utf-8")
    m = re.search(r'xmlns:([\w.-]+)\s*=\s*["\']%s["\']' % re.escape(REL_NS), root_head)
    r = m.group(1).encode() if m else b"r"
    declare = b"" if m else b' xmlns:r="%s"' % REL_NS.encode()
    p = _prefix(data, sheets_tag)
    new_sheet = b'<%ssheet%s name=%s sheetId="%d" %s:id="%s"/>' % (
        p, declare, quoteattr(name).encode(), max(sheet_ids, default=0) + 1, r, rid.encode())
    if _self_closing(data, sheets_tag):
        head = data[sheets_tag.start:sheets_tag.end][:-2].rstrip() + b">"
        data = splice(data, [(sheets_tag.start, sheets_tag.end, head + new_sheet + b"</%ssheets>" % p)])
    else:
        pos = _close_pos(data, sheets_tag)
        data = splice(data, [(pos, pos, new_sheet)])
    pkg.replace(wb_part, data)
    wb_rels = pkg.read(wb_rels_part)
    rp = _prefix(wb_rels, next(tags(wb_rels)))
    pkg.replace(wb_rels_part, _insert_before_close(wb_rels, b'<%sRelationship Id="%s" Type="%s" Target=%s/>' % (
        rp, rid.encode(), REL_SHEET.encode(), quoteattr(posixpath.relpath(sheet_part, posixpath.dirname(wb_part)))
        .encode())))

    # список частей
    ct = pkg.read("[Content_Types].xml")
    cp = _prefix(ct, next(tags(ct)))
    _, defaults = pkg.content_types()
    extra = b""
    if "rels" not in defaults:
        extra += b'<%sDefault Extension="rels" ContentType="%s"/>' % (cp, CT_RELS.encode())
    for part, kind in [(sheet_part, CT_SHEET), (drawing_part, CT_DRAWING)] + [(c, CT_CHART) for c in rename.values()]:
        extra += b'<%sOverride PartName="/%s" ContentType="%s"/>' % (cp, part.encode(), kind.encode())
    pkg.replace("[Content_Types].xml", _insert_before_close(ct, extra))
    return name, set(parts)
