"""Сверка оформленной копии с исходником: копия может отличаться только видом.

`compare(исходник, копия, added_parts)` возвращает список расхождений по-русски. Пустой
список — копию можно отдавать. Любое отличие, которого нет в списке разрешённых, считается
расхождением, и копию отдавать нельзя.

Разрешено:
- `xl/styles.xml`: новые записи в конце разделов numFmts, fonts, fills, borders, cellXfs
  (и раздел целиком, если его не было) и их `count`; прежние записи и всё остальное — без изменений;
  новый числовой формат не может занять номер прежнего;
- листы: атрибут `s` у ячеек; у строк `s`, `customFormat`, `ht`, `customHeight`; раздел `cols`,
  кроме скрытия (`hidden`) и группировки (`outlineLevel`, `collapsed`); `showGridLines` у вида листа;
  новые ячейки без значения и формулы (и новые строки только из таких ячеек);
- диаграммы: содержимое `spPr` внутри рядов (`ser`), точек (`dPt`) и их маркеров (`marker`),
  новые точки только с цветом;
- части из `added_parts` и записи, которые подключают их в книге, связях книги и списке частей.

Даже среди разрешённого вид не может прятать данные: новая высота строки меньше 3 пт и новая
ширина столбца меньше 1 знака считаются скрытием; новый числовой формат ячейки не может прятать
значение (`;;;`) или подменять его цифрами в тексте; защита ячейки (блокировка, скрытие формулы)
не меняется; новые форматы ячеек ссылаются только на существующие шрифты, заливки, границы,
стили и числовые форматы.

Начало каждой сверяемой части (объявление XML и открывающий тег корня с пространствами имён)
обязано совпадать байт в байт: иначе Excel может посчитать файл повреждённым.
"""
import math
import posixpath
import re
from xml.parsers import expat

from xlsx_parts import NS_SEP, Package, Unsupported, open_package, resolve_target, start_tag_end

MAX_PER_PART = 20

ROW_FREE = {"s", "customFormat", "ht", "customHeight"}
# Высоту строки и ширину столбца менять можно, но не до почти нуля: так строку или столбец прячут.
# Самая тонкая строка-разделитель при оформлении — около 4–6 пт, самый узкий столбец-отступ — 1–2 знака,
# поэтому новая высота меньше 3 пт и новая ширина меньше 1 знака считаются скрытием.
MIN_ROW_HEIGHT = 3.0
MIN_COL_WIDTH = 1.0
FIRST_CUSTOM_NUMFMT = 164  # номера 0–163 Excel оставляет за встроенными числовыми форматами
STYLE_LISTS = {"numFmts": "числовой формат", "fonts": "шрифт", "fills": "заливка",
               "borders": "граница", "cellXfs": "формат ячеек"}
STYLE_SECTIONS = {"cellStyleXfs": "базовые форматы стилей", "cellStyles": "именованные стили",
                  "dxfs": "форматы условного форматирования и таблиц", "tableStyles": "стили умных таблиц",
                  "colors": "палитра", "extLst": "дополнительные настройки Excel"}
SHEET_SECTIONS = {
    "sheetPr": "свойства листа", "dimension": "размер заполненной области",
    "sheetViews": "вид листа (закрепление, масштаб, выделение)",
    "sheetFormatPr": "размеры строк и столбцов по умолчанию", "sheetCalcPr": "пересчёт листа",
    "sheetProtection": "защита листа", "protectedRanges": "защищённые диапазоны", "scenarios": "сценарии",
    "autoFilter": "фильтр", "sortState": "сортировка", "dataConsolidate": "консолидация",
    "customSheetViews": "представления", "mergeCells": "объединения ячеек", "phoneticPr": "фонетика",
    "conditionalFormatting": "условное форматирование",
    "dataValidations": "проверка данных (выпадающие списки и ограничения)",
    "hyperlinks": "гиперссылки", "printOptions": "настройки печати", "pageMargins": "поля печати",
    "pageSetup": "настройки печати", "headerFooter": "колонтитулы", "rowBreaks": "разрывы страниц",
    "colBreaks": "разрывы страниц", "customProperties": "свойства листа", "cellWatches": "контрольные значения",
    "ignoredErrors": "скрытые предупреждения об ошибках", "smartTags": "смарт-теги",
    "drawing": "рисунки и диаграммы", "legacyDrawing": "примечания", "legacyDrawingHF": "картинки в колонтитулах",
    "picture": "фон листа", "oleObjects": "встроенные объекты", "controls": "элементы управления",
    "webPublishItems": "публикация в интернете", "tableParts": "умные таблицы",
    "extLst": "дополнительные настройки Excel (условное форматирование и проверка данных новых версий)",
}
WORKBOOK_SECTIONS = {
    "fileVersion": "версия файла", "fileSharing": "общий доступ", "workbookPr": "свойства книги",
    "workbookProtection": "защита книги", "bookViews": "вид книги (активный лист)",
    "functionGroups": "группы функций", "externalReferences": "связи с другими файлами",
    "definedNames": "именованные диапазоны", "calcPr": "настройки пересчёта формул",
    "oleSize": "размер встроенного объекта", "customWorkbookViews": "представления",
    "pivotCaches": "сводные таблицы", "smartTagPr": "смарт-теги", "smartTagTypes": "смарт-теги",
    "webPublishing": "публикация в интернете", "fileRecoveryPr": "восстановление файла",
    "webPublishObjects": "публикация в интернете", "extLst": "дополнительные настройки Excel",
}
PART_KINDS = [
    ("xl/pivotTables/", "сводная таблица"), ("xl/pivotCache/", "данные сводной таблицы"),
    ("xl/charts/", "диаграмма"), ("xl/drawings/", "рисунки и диаграммы"), ("xl/tables/", "умная таблица"),
    ("xl/media/", "картинка"), ("xl/comments", "примечания"), ("xl/threadedComments/", "примечания"),
    ("xl/sharedStrings.xml", "тексты ячеек"), ("xl/calcChain.xml", "порядок пересчёта формул"),
    ("xl/theme/", "тема оформления"), ("docProps/", "свойства файла"),
    ("xl/externalLinks/", "связь с другим файлом"), ("xl/connections.xml", "подключения к данным"),
    ("xl/queryTables/", "подключения к данным"), ("xl/printerSettings/", "настройки печати"),
    ("xl/slicers/", "срезы"), ("xl/slicerCaches/", "срезы"), ("xl/persons/", "участники примечаний"),
    ("customXml/", "служебные данные"), ("[Content_Types].xml", "список частей файла"),
]


# --- разбор XML в дерево (имена с пространством имён, без префиксов) ---

class Node:
    __slots__ = ("name", "attrs", "text", "children")

    def __init__(self, name, attrs):
        self.name, self.attrs, self.text, self.children = name, attrs, [], []

    @property
    def local(self):
        return self.name.rsplit("}", 1)[-1]

    def iter(self):
        yield self
        for c in self.children:
            yield from c.iter()


def _qname(name):
    if NS_SEP in name:
        uri, local = name.rsplit(NS_SEP, 1)
        return "{%s}%s" % (uri, local)
    return name


def parse(data):
    parser = expat.ParserCreate(namespace_separator=NS_SEP)
    root = []
    stack = []

    def start(name, attrs):
        node = Node(_qname(name), {_qname(k): v for k, v in attrs.items()})
        if stack:
            stack[-1].children.append(node)
        else:
            root.append(node)
        stack.append(node)

    def end(name):
        node = stack.pop()
        text = "".join(node.text)
        node.text = "" if node.children and not text.strip() else text

    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.CharacterDataHandler = lambda d: stack[-1].text.append(d) if stack else None
    parser.Parse(data, True)
    return root[0]


def key(node, drop=()):
    """Канонический вид элемента для сравнения (порядок атрибутов и префиксы не важны)."""
    attrs = tuple(sorted((k, v) for k, v in node.attrs.items() if k not in drop))
    return (node.name, attrs, node.text, tuple(key(c) for c in node.children))


def _head(data):
    first = data.index(b"<")
    while data.startswith((b"<?", b"<!--", b"<!"), first):
        first = data.index(b"<", data.index(b">", first) + 1)
    return data[:start_tag_end(data, first)]


def _bool(v):
    return str(v).lower() in ("1", "true")


def _col_letters(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _col_number(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


_REF = re.compile(r"([A-Z]+)(\d+)$")


def _short(text, limit=60):
    text = text.replace("\n", " ")
    return text if len(text) <= limit else text[:limit - 1] + "…"


# --- сверка ---

def compare(source, copy, added_parts=frozenset()):
    """Расхождения копии с исходником по-русски; пустой список — копия отличается только видом."""
    try:
        src = source if isinstance(source, Package) else open_package(source)
    except Unsupported as e:
        return ["Исходный файл не открывается: " + e.reason]
    try:
        dst = copy if isinstance(copy, Package) else open_package(copy)
    except Unsupported as e:
        return ["Оформленная копия не открывается: " + e.reason]
    return _Comparer(src, dst, set(added_parts)).run()


class _Comparer:
    def __init__(self, src, dst, added):
        self.src, self.dst, self.added = src, dst, added
        self.workbook = src.workbook_part()
        self.sheet_names = {}
        for s in src.sheets():
            if s.part and "worksheet" in src.content_type(s.part):
                self.sheet_names[s.part] = s.name
        self.host = self._host_sheets()
        self.styles = next((r.target for r in src.rels(self.workbook)
                            if r.type.endswith("/styles") and not r.external), "xl/styles.xml")
        dst_wb = dst.workbook_part()
        self.styles_b = next((r.target for r in dst.rels(dst_wb)
                              if r.type.endswith("/styles") and not r.external), self.styles) if dst_wb else self.styles
        self._strings = {}

    # подписи частей для человека

    def _host_sheets(self):
        host = {}
        for part, name in self.sheet_names.items():
            level = [part]
            for _ in range(3):
                nxt = []
                for p in level:
                    for r in self.src.rels(p):
                        if not r.external and r.target not in host and r.target not in self.sheet_names:
                            host[r.target] = name
                            nxt.append(r.target)
                level = nxt
        return host

    def label(self, part):
        if part in self.sheet_names:
            return "лист «%s» (%s)" % (self.sheet_names[part], part)
        if part == self.styles:
            return "таблица стилей (%s)" % part
        if part == self.workbook:
            return "книга: список листов и имён (%s)" % part
        if part.endswith(".rels"):
            return "связи между частями файла (%s)" % part
        kind = next((k for prefix, k in PART_KINDS if part.startswith(prefix)), "часть файла")
        if part in self.host:
            kind += " на листе «%s»" % self.host[part]
        return "%s (%s)" % (kind, part)

    # общий ход

    def run(self):
        msgs = []
        a_names = self.src.names()
        b_names = self.dst.names()
        a_set, b_set = set(a_names), set(b_names)
        for n in a_names:
            if n not in b_set:
                msgs.append("В копии пропала часть файла: %s." % self.label(n))
        for n in b_names:
            if n not in a_set and n not in self.added:
                msgs.append("В копии появилась лишняя часть файла: %s." % n)
        over, _ = self.src.content_types()
        self.style_a = _StyleInfo.load(self.src, self.styles)
        self.style_b = _StyleInfo.load(self.dst, self.styles_b)
        xf_count = len(self.style_b.xfs) if self.style_b else None
        for n in a_names:
            if n not in b_set:
                continue
            a, b = self.src.read(n), self.dst.read(n)
            if a == b:
                continue
            if n in self.sheet_names:
                check = lambda: self._sheet(n, a, b, xf_count)  # noqa: E731
            elif n == self.styles:
                check = lambda: self._styles(a, b)  # noqa: E731
            elif n == self.workbook:
                check = lambda: self._workbook(a, b)  # noqa: E731
            elif n == "[Content_Types].xml":
                check = lambda: self._content_types(a, b)  # noqa: E731
            elif n.endswith(".rels"):
                check = lambda: self._rels(n, a, b)  # noqa: E731
            elif "drawingml.chart+xml" in over.get(n, ""):
                check = lambda: self._chart(n, a, b)  # noqa: E731
            else:
                msgs.append("Изменена часть файла: %s." % self.label(n))
                continue
            found = []
            try:
                if _head(a) != _head(b):
                    found.append("%s: изменилось начало части (объявления пространств имён), "
                                 "Excel может посчитать файл повреждённым." % _cap(self.label(n)))
                found += check()
            except (expat.ExpatError, ValueError):
                found.append("%s: часть в копии повреждена и не читается." % _cap(self.label(n)))
            except Exception:  # сверка не должна падать: непроверенная часть — тоже расхождение
                found.append("%s: часть не удалось сверить, копию отдавать нельзя." % _cap(self.label(n)))
            if len(found) > MAX_PER_PART:
                rest = len(found) - MAX_PER_PART
                found = found[:MAX_PER_PART] + ["…и ещё %d отличий: %s." % (rest, self.label(n))]
            msgs += found
        if self.styles not in a_set and self.styles_b in b_set:
            try:
                msgs += self._new_styles(self.dst.read(self.styles_b))
            except (expat.ExpatError, ValueError):
                msgs.append("Таблица стилей в копии (%s) повреждена и не читается." % self.styles_b)
        return msgs

    def _new_styles(self, data):
        """В исходнике стилей не было: в новой таблице стилей всё новое и проверяется целиком."""
        B = parse(data)
        where = "Таблица стилей"
        msgs = []
        for c in B.children:
            if c.local in STYLE_LISTS:
                msgs += _count_ok(where, c)
            if c.local == "cellXfs":
                msgs += _new_xfs_ok(where, B, [], c.children)
            if c.local == "numFmts":
                for y in c.children:
                    code = y.attrs.get("formatCode", "")
                    if not _safe_format(code):
                        msgs.append("%s: новый числовой формат «%s» прячет или подменяет значения."
                                    % (where, _short(code)))
        return msgs

    # листы

    def _shared(self, pkg):
        if id(pkg) not in self._strings:
            items = []
            part = next((r.target for r in pkg.rels(pkg.workbook_part()) if r.type.endswith("/sharedStrings")), None)
            if part and part in pkg.names():
                for si in parse(pkg.read(part)).children:
                    items.append(_inline_text(si))
            self._strings[id(pkg)] = items
        return self._strings[id(pkg)]

    def _show(self, pkg, cell):
        t = cell.attrs.get("t", "n")
        v = next((c.text for c in cell.children if c.local == "v"), None)
        if t == "inlineStr":
            node = next((c for c in cell.children if c.local == "is"), None)
            return "«%s»" % _short(_inline_text(node)) if node is not None else "пусто"
        if v is None or v == "":
            return "пусто"
        if t == "s":
            items = self._shared(pkg)
            try:
                return "«%s»" % _short(items[int(v)])
            except (ValueError, IndexError):
                return "текст №%s" % v
        return "«%s»" % _short(v)

    def _sheet(self, part, a, b, xf_count):
        name = self.sheet_names[part]
        where = "Лист «%s»" % name
        A, B = parse(a), parse(b)
        msgs = []
        if key(Node(A.name, A.attrs)) != key(Node(B.name, B.attrs)):
            msgs.append("%s: изменились свойства листа." % where)
        for root in (A, B):
            for sv in (c for c in root.children if c.local == "sheetViews"):
                for v in sv.children:
                    v.attrs.pop("showGridLines", None)
        ra = [c for c in A.children if c.local not in ("sheetData", "cols")]
        rb = [c for c in B.children if c.local not in ("sheetData", "cols")]
        msgs += _sections(where, ra, rb, SHEET_SECTIONS)
        msgs += self._cols(where, A, B)
        msgs += self._col_widths(where, A, B)
        msgs += self._cells(where, A, B, xf_count)
        return msgs

    def _cols(self, where, A, B):
        pa, pb = _col_props(A), _col_props(B)
        changed = sorted(i for i in set(pa) | set(pb) if pa.get(i) != pb.get(i))
        if not changed:
            return []
        shown = ", ".join(_col_letters(i) for i in changed[:10]) + (" и другие" if len(changed) > 10 else "")
        what = "у столбца" if len(changed) == 1 else "у столбцов"
        return ["%s: %s %s изменилось скрытие или группировка." % (where, what, shown)]

    def _col_widths(self, where, A, B):
        wa, wb = _col_widths(A), _col_widths(B)
        thin = sorted(i for i, w in wb.items() if w != wa.get(i) and not _at_least(w, MIN_COL_WIDTH))
        shown_again = sorted(i for i, w in wa.items() if not _at_least(w, MIN_COL_WIDTH) and wb.get(i) != w)
        msgs = []
        for found, text in ((thin, "стал почти нулевой ширины — это скрытие столбца"),
                            (shown_again, "был скрыт нулевой шириной, а в копии стал виден")):
            if found:
                shown = ", ".join(_col_letters(i) for i in found[:10]) + (" и другие" if len(found) > 10 else "")
                msgs.append("%s: столбец %s %s." % (where, shown, text))
        return msgs

    def _cells(self, where, A, B, xf_count):
        msgs = []
        rows_a, _, other_a = _rows(A)
        rows_b, ordered, other_b = _rows(B)
        for place in sorted(set(other_a) | set(other_b), key=str):
            if other_a.get(place, []) != other_b.get(place, []):
                inside = "в данных листа" if place == "sheetData" else "в строке %d" % place
                msgs.append("%s: %s изменились служебные записи." % (where, inside))
        if not ordered:
            msgs.append("%s: строки или ячейки в копии идут не по порядку, Excel посчитает файл повреждённым." % where)
        for rnum, (row_a, cells_a) in rows_a.items():
            if rnum not in rows_b:
                msgs.append("%s: удалена строка %d." % (where, rnum))
                continue
            row_b, cells_b = rows_b[rnum]
            msgs += _row_attrs(where, rnum, row_a.attrs, row_b.attrs)
            msgs += _row_height(where, rnum, row_a.attrs.get("ht"), row_b.attrs.get("ht"))
            for col, ca in cells_a.items():
                ref = "%s%d" % (_col_letters(col), rnum)
                cb = cells_b.get(col)
                if cb is None:
                    msgs.append("%s, ячейка %s: ячейка удалена (было %s)." % (where, ref, self._show(self.src, ca)))
                    continue
                msgs += self._cell(where, ref, ca, cb)
                msgs += self._cell_style(where, ref, ca.attrs.get("s", "0"), cb.attrs.get("s", "0"))
            for col, cb in cells_b.items():
                if col not in cells_a and not _empty_new_cell(cb):
                    msgs.append("%s, ячейка %s: появилась новая ячейка со значением %s."
                                % (where, "%s%d" % (_col_letters(col), rnum), self._show(self.dst, cb)))
        for rnum, (row_b, cells_b) in rows_b.items():
            if rnum in rows_a:
                continue
            extra = set(row_b.attrs) - ROW_FREE - {"r", "spans"}
            if extra:
                msgs.append("%s: у новой строки %d есть свойства, которые меняют не только вид (%s)."
                            % (where, rnum, ", ".join(sorted(extra))))
            msgs += _row_height(where, rnum, None, row_b.attrs.get("ht"))
            for col, cb in cells_b.items():
                if not _empty_new_cell(cb):
                    msgs.append("%s, ячейка %s: появилась новая ячейка со значением %s."
                                % (where, "%s%d" % (_col_letters(col), rnum), self._show(self.dst, cb)))
        if xf_count is not None:
            for rnum, (row_b, cells_b) in rows_b.items():
                for col, cb in cells_b.items():
                    s = cb.attrs.get("s")
                    if s is not None and (not s.isdigit() or int(s) >= xf_count):
                        msgs.append("%s, ячейка %s%d: ссылается на формат №%s, которого нет в таблице стилей."
                                    % (where, _col_letters(col), rnum, s))
                s = row_b.attrs.get("s")
                if s is not None and (not s.isdigit() or int(s) >= xf_count):
                    msgs.append("%s, строка %d: ссылается на формат №%s, которого нет в таблице стилей."
                                % (where, rnum, s))
        return msgs

    def _cell_style(self, where, ref, sa, sb):
        """Новый формат ячейки не должен прятать значение и менять защиту."""
        if sa == sb or not self.style_a or not self.style_b:
            return []
        xa, xb = self.style_a.xf(sa), self.style_b.xf(sb)
        if xa is None or xb is None:
            return []  # несуществующий формат отмечается отдельно
        msgs = []
        place = "%s, ячейка %s" % (where, ref)
        if xa[1] != xb[1]:
            msgs.append("%s: изменилась защита ячейки (блокировка или скрытие формулы)." % place)
        ca, cb = self.style_a.code(xa[0]), self.style_b.code(xb[0])
        if ca != cb and not _safe_format(cb):
            msgs.append("%s: числовой формат «%s» прячет или подменяет значение." % (place, _short(cb)))
        return msgs

    def _cell(self, where, ref, ca, cb):
        fa = next((c for c in ca.children if c.local == "f"), None)
        fb = next((c for c in cb.children if c.local == "f"), None)
        place = "%s, ячейка %s" % (where, ref)
        if (fa is None) != (fb is None) or (fa is not None and key(fa) != key(fb)):
            if fa is None:
                return ["%s: появилась формула =%s." % (place, _short(fb.text))]
            if fb is None:
                return ["%s: формула =%s удалена." % (place, _short(fa.text))]
            return ["%s: изменена формула: было =%s, стало =%s." % (place, _short(fa.text) or "(общая)",
                                                                  _short(fb.text) or "(общая)")]
        if key(ca, drop=("s",)) == key(cb, drop=("s",)):
            return []
        va, vb = self._show(self.src, ca), self._show(self.dst, cb)
        if va != vb:
            return ["%s: изменено значение: было %s, стало %s." % (place, va, vb)]
        return ["%s: изменились тип или служебные данные ячейки." % place]

    # стили

    def _styles(self, a, b):
        A, B = parse(a), parse(b)
        msgs = []
        where = "Таблица стилей"
        if A.attrs != B.attrs:
            msgs.append("%s: изменились свойства корня." % where)
        a_locals = [c.local for c in A.children]
        b_kids = [c for c in B.children if not (c.local in STYLE_LISTS and c.local not in a_locals)]
        new_lists = [c for c in B.children if c.local in STYLE_LISTS and c.local not in a_locals]
        if [c.local for c in b_kids] != a_locals:
            return msgs + ["%s: изменился состав разделов." % where]
        for c in new_lists:
            msgs += _count_ok(where, c)
        for ca, cb in zip(A.children, b_kids):
            ln = ca.local
            if ln not in STYLE_LISTS:
                if key(ca) != key(cb):
                    msgs.append("%s: изменён раздел «%s»." % (where, STYLE_SECTIONS.get(ln, ln)))
                continue
            label = STYLE_LISTS[ln]
            if {k: v for k, v in ca.attrs.items() if k != "count"} != {k: v for k, v in cb.attrs.items() if k != "count"}:
                msgs.append("%s: изменились свойства раздела «%s»." % (where, label))
            ea, eb = ca.children, cb.children
            if len(eb) < len(ea):
                msgs.append("%s: удалены прежние записи «%s» (было %d, стало %d)." % (where, label, len(ea), len(eb)))
            for i, (x, y) in enumerate(zip(ea, eb)):
                if key(x) != key(y):
                    msgs.append("%s: изменена прежняя запись «%s» №%d." % (where, label, i))
            if "count" in ca.attrs and "count" not in cb.attrs:
                msgs.append("%s: у раздела «%s» пропало число записей." % (where, label))
            msgs += _count_ok(where, cb)
            if ln == "numFmts":
                old_ids = {x.attrs.get("numFmtId") for x in ea}
                for y in eb[len(ea):]:
                    if y.attrs.get("numFmtId") in old_ids:
                        msgs.append("%s: новый числовой формат занял номер прежнего (%s)."
                                    % (where, y.attrs.get("numFmtId")))
            if ln == "cellXfs":
                msgs += _new_xfs_ok(where, B, ea, eb[len(ea):])
        for c in new_lists:
            if c.local == "cellXfs":
                msgs += _new_xfs_ok(where, B, [], c.children)
        old_fmt = {}
        for c in A.children:
            if c.local == "numFmts":
                old_fmt = {x.attrs.get("numFmtId"): x.attrs.get("formatCode", "") for x in c.children}
        for c in B.children:
            if c.local == "numFmts":
                for y in c.children:
                    code = y.attrs.get("formatCode", "")
                    if old_fmt.get(y.attrs.get("numFmtId")) != code and not _safe_format(code):
                        msgs.append("%s: новый числовой формат «%s» прячет или подменяет значения."
                                    % (where, _short(code)))
        return msgs

    # книга

    def _workbook(self, a, b):
        A, B = parse(a), parse(b)
        targets = {r.id: r.target for r in self.dst.rels(self.workbook) if not r.external}
        _drop_links(B, lambda rid: targets.get(rid) in self.added)
        msgs = []
        if A.attrs != B.attrs:
            msgs.append("Книга: изменились её свойства.")
        sa = _sheet_list(A)
        sb = _sheet_list(B)
        na, nb = [s.attrs.get("name") for s in sa], [s.attrs.get("name") for s in sb]
        for n in na:
            if n not in nb:
                msgs.append("Пропал лист «%s»." % n)
        for n in nb:
            if n not in na:
                msgs.append("Появился лист «%s»." % n)
        common_a = [n for n in na if n in nb]
        common_b = [n for n in nb if n in na]
        if common_a != common_b:
            msgs.append("Порядок листов изменился: было %s, стало %s."
                        % (", ".join("«%s»" % n for n in na), ", ".join("«%s»" % n for n in nb)))
        by_b = {s.attrs.get("name"): s for s in sb}
        for s in sa:
            n = s.attrs.get("name")
            t = by_b.get(n)
            if t is None:
                continue
            ha = s.attrs.get("state", "visible")
            hb = t.attrs.get("state", "visible")
            if ha != hb:
                if hb == "visible":
                    msgs.append("Лист «%s» был скрыт, а в копии стал видимым." % n)
                else:
                    msgs.append("Лист «%s» в копии стал скрытым." % n)
            if key(s, drop=("state",)) != key(t, drop=("state",)):
                msgs.append("Лист «%s»: изменилась ссылка на его данные." % n)
        sheets_a = [c for c in A.children if c.local == "sheets"]
        sheets_b = [c for c in B.children if c.local == "sheets"]
        if [c.attrs for c in sheets_a] != [c.attrs for c in sheets_b]:
            msgs.append("Книга: изменились свойства списка листов.")
        ra = [c for c in A.children if c.local != "sheets"]
        rb = [c for c in B.children if c.local != "sheets"]
        return msgs + _sections("Книга", ra, rb, WORKBOOK_SECTIONS)

    # связи и список частей

    def _rels(self, name, a, b):
        owner = posixpath.join(posixpath.dirname(posixpath.dirname(name)), posixpath.basename(name)[:-len(".rels")])
        A, B = parse(a), parse(b)
        rb = []
        for r in B.children:  # новые части подключаются только из книги (новый лист), а не из прежних частей
            if owner == self.workbook and r.attrs.get("TargetMode") != "External" and \
                    resolve_target(owner, r.attrs.get("Target", "")) in self.added:
                continue
            rb.append(r)
        ra = list(A.children)
        if A.attrs == B.attrs and sorted(map(key, ra)) == sorted(map(key, rb)):
            return []
        where = "Связи части %s" % (owner or "файла")
        by_id_b = {r.attrs.get("Id"): r for r in rb}
        ids_a = {r.attrs.get("Id") for r in ra}
        msgs = []
        for r in ra:
            t = by_id_b.get(r.attrs.get("Id"))
            target = r.attrs.get("Target", "")
            label = target if r.attrs.get("TargetMode") == "External" else self.label(resolve_target(owner, target))
            if t is None:
                msgs.append("%s: пропала связь с частью %s." % (where, label))
            elif key(t) != key(r):
                msgs.append("%s: изменена связь с частью %s." % (where, label))
        for r in rb:
            if r.attrs.get("Id") not in ids_a:
                msgs.append("%s: появилась лишняя связь с %s." % (where, r.attrs.get("Target", "")))
        return msgs or ["%s: изменились." % where]

    def _content_types(self, a, b):
        A, B = parse(a), parse(b)
        a_over = {c.attrs.get("PartName") for c in A.children if c.local == "Override"}
        a_ext = {c.attrs.get("Extension", "").lower() for c in A.children if c.local == "Default"}
        added_ext = {posixpath.splitext(p)[1].lstrip(".").lower() for p in self.added}
        rb = []
        for c in B.children:
            if c.local == "Override" and c.attrs.get("PartName") not in a_over and \
                    c.attrs.get("PartName", "").lstrip("/") in self.added:
                continue
            ext = c.attrs.get("Extension", "").lower()
            if c.local == "Default" and ext not in a_ext and ext in added_ext:
                continue
            rb.append(c)
        ka, kb = sorted(map(key, A.children)), sorted(map(key, rb))
        if A.attrs == B.attrs and ka == kb:
            return []
        msgs = []
        for c in A.children:
            if key(c) not in kb:
                what = c.attrs.get("PartName") or "." + c.attrs.get("Extension", "")
                msgs.append("Список частей файла: изменена или пропала запись для %s." % what)
        for c in rb:
            if key(c) not in ka:
                what = c.attrs.get("PartName") or "." + c.attrs.get("Extension", "")
                msgs.append("Список частей файла: появилась лишняя запись для %s." % what)
        return msgs or ["Список частей файла изменился."]

    # диаграммы

    def _chart(self, name, a, b):
        A, B = parse(a), parse(b)
        for root in (A, B):
            _strip_chart_colors(root)
        if key(A) == key(B):
            return []
        where = _cap(self.label(name))
        fa = [n.text for n in A.iter() if n.local == "f"]
        fb = [n.text for n in B.iter() if n.local == "f"]
        if fa != fb:
            was = ", ".join(x for x in fa if x not in fb) or "—"
            now = ", ".join(x for x in fb if x not in fa) or "—"
            return ["%s: изменилась ссылка на данные (было %s, стало %s)." % (where, was, now)]
        return ["%s: изменилось содержимое диаграммы, а не только цвета рядов." % where]


# --- вспомогательное ---

def _cap(text):
    return text[:1].upper() + text[1:]


def _inline_text(node):
    out = []

    def walk(n):
        if n.local == "rPh":
            return
        if n.local == "t":
            out.append(n.text)
        for c in n.children:
            walk(c)

    walk(node)
    return "".join(out)


def _sections(where, ra, rb, labels):
    ka, kb = [key(c) for c in ra], [key(c) for c in rb]
    if ka == kb:
        return []
    msgs = []
    seen = []
    for c in ra + rb:
        ln = c.local
        if ln in seen:
            continue
        seen.append(ln)
        la = [k for c2, k in zip(ra, ka) if c2.local == ln]
        lb = [k for c2, k in zip(rb, kb) if c2.local == ln]
        if la != lb:
            label = labels.get(ln, ln)
            text = "%s: изменено — %s." % (where, label)
            if text not in msgs:
                msgs.append(text)
    return msgs or ["%s: изменился порядок разделов." % where]


def _count_ok(where, node):
    cnt = node.attrs.get("count")
    if cnt is not None and (not cnt.isdigit() or int(cnt) != len(node.children)):
        return ["%s: число записей «%s» указано неверно (%s вместо %d)."
                % (where, STYLE_LISTS.get(node.local, node.local), cnt, len(node.children))]
    return []


class _StyleInfo:
    """Форматы ячеек: (номер числового формата, защита) и коды числовых форматов."""

    def __init__(self, root=None):
        self.xfs, self.codes = [], {}
        if root is None:  # стилей нет: у всех ячеек обычный формат (число как есть, ячейка заблокирована)
            self.xfs = [("0", (True, False))]
            return
        for c in root.children:
            if c.local == "numFmts":
                self.codes = {x.attrs.get("numFmtId"): x.attrs.get("formatCode", "") for x in c.children}
            elif c.local == "cellXfs":
                for x in c.children:
                    self.xfs.append((x.attrs.get("numFmtId", "0"), _protection(x)))

    @classmethod
    def load(cls, pkg, part):
        if part not in pkg.names():
            return cls()
        try:
            return cls(parse(pkg.read(part)))
        except (KeyError, expat.ExpatError, ValueError):
            return None

    def xf(self, s):
        return self.xfs[int(s)] if s.isdigit() and int(s) < len(self.xfs) else None

    def code(self, num_id):
        return self.codes.get(num_id, "встроенный формат №%s" % num_id)


def _protection(xf):
    prot = next((c for c in xf.children if c.local == "protection"), None)
    attrs = prot.attrs if prot is not None else {}
    return _bool(attrs.get("locked", "1")), _bool(attrs.get("hidden", "0"))


def _new_xfs_ok(where, styles_root, old_xfs, new_xfs):
    """Новые записи формата ячеек ссылаются только на существующие шрифты, заливки, границы и форматы."""
    sizes = {c.local: len(c.children) for c in styles_root.children}
    defined = set()
    for c in styles_root.children:
        if c.local == "numFmts":
            defined = {x.attrs.get("numFmtId") for x in c.children}
    old_prot = {_protection(x) for x in old_xfs} | {(True, False)}
    msgs = []
    start = len(old_xfs)
    for i, x in enumerate(new_xfs, start):
        for attr, section in (("fontId", "fonts"), ("fillId", "fills"), ("borderId", "borders"),
                              ("xfId", "cellStyleXfs")):
            v = x.attrs.get(attr, "0")
            if not v.isdigit() or int(v) >= sizes.get(section, 0 if attr != "xfId" else 1):
                msgs.append("%s: новый формат ячеек №%d ссылается на несуществующую запись (%s=%s)."
                            % (where, i, attr, v))
        v = x.attrs.get("numFmtId", "0")
        if not v.isdigit() or (int(v) >= FIRST_CUSTOM_NUMFMT and v not in defined):
            msgs.append("%s: новый формат ячеек №%d ссылается на несуществующий числовой формат №%s."
                        % (where, i, v))
        if _protection(x) not in old_prot:
            msgs.append("%s: новый формат ячеек №%d меняет защиту ячеек." % (where, i))
    return msgs


def _format_sections(code):
    """Разбить код числового формата на разделы; вернуть [(видимый код без литералов, литералы)]."""
    sections, cur, lit = [], [], []
    i = 0
    while i < len(code):
        ch = code[i]
        if ch == '"':
            j = code.find('"', i + 1)
            j = len(code) if j < 0 else j
            lit.append(code[i + 1:j])
            i = j + 1
            continue
        if ch == "\\" and i + 1 < len(code):
            lit.append(code[i + 1])
            i += 2
            continue
        if ch == "[":
            j = code.find("]", i + 1)
            j = len(code) if j < 0 else j
            inner = code[i + 1:j]
            if re.fullmatch(r"[hHmMsS]+", inner):  # прошедшее время [h], [mm]
                cur.append(inner)
            i = j + 1
            continue
        if ch == ";":
            sections.append(("".join(cur), lit))
            cur, lit = [], []
            i += 1
            continue
        if ch in "_*":  # отступ под символ / заполнение символом
            i += 2
            continue
        cur.append(ch)
        i += 1
    sections.append(("".join(cur), lit))
    return sections


def _safe_format(code):
    """Формат показывает значение: в числовых разделах есть место под число или дату,
    в текстовом — @, и нет цифр-подделок в тексте формата."""
    if code.startswith("встроенный формат"):
        return True
    sections = _format_sections(code)
    for visible, lit in sections:
        if any(ch.isdigit() for part in lit for ch in part):
            return False
        if re.search(r"(?<![/\d])[1-9]", visible):
            return False
    if len(sections) > 4:
        return False
    if len(sections) == 1 and "@" in sections[0][0]:
        return True
    for n, (visible, lit) in enumerate(sections[:3]):
        low = visible.lower()
        if re.search(r"[0#?]", low) or "general" in low or re.search(r"[ymdhse]", low):
            continue
        if n == 2 and not visible.strip() and any(x.strip() in ("-", "–", "—") for x in lit):
            continue  # ноль показан прочерком, как в бухгалтерских форматах
        return False
    if len(sections) == 4 and "@" not in sections[3][0]:
        return False
    return True


def _at_least(value, minimum):
    try:
        number = float(value)
        return math.isfinite(number) and number >= minimum
    except (TypeError, ValueError):
        return False


def _row_height(where, rnum, old, new):
    if new == old:
        return []
    if old is not None and not _at_least(old, MIN_ROW_HEIGHT):
        return ["%s, строка %d: строка была скрыта нулевой высотой (%s), а в копии стала видна."
                % (where, rnum, old)]
    if new is None or _at_least(new, MIN_ROW_HEIGHT):
        return []
    return ["%s, строка %d: высота стала почти нулевой (%s) — это скрытие строки." % (where, rnum, new)]


def _col_widths(root):
    widths = {}
    for cols in (c for c in root.children if c.local == "cols"):
        for col in cols.children:
            try:
                lo, hi = int(col.attrs.get("min", "0")), int(col.attrs.get("max", "0"))
            except ValueError:
                continue
            if "width" in col.attrs:
                for i in range(max(lo, 1), min(hi, 16384) + 1):
                    widths[i] = col.attrs["width"]
    return widths


def _col_props(root):
    props = {}
    for cols in (c for c in root.children if c.local == "cols"):
        for col in cols.children:
            try:
                lo, hi = int(col.attrs.get("min", "0")), int(col.attrs.get("max", "0"))
            except ValueError:
                continue
            val = (_bool(col.attrs.get("hidden", "0")), col.attrs.get("outlineLevel", "0"),
                   _bool(col.attrs.get("collapsed", "0")))
            for i in range(max(lo, 1), min(hi, 16384) + 1):
                props[i] = val
    return {i: v for i, v in props.items() if v != (False, "0", False)}


def _rows(root):
    """{номер строки: (строка, {номер столбца: ячейка})}, признак верного порядка и прочие записи
    внутри данных листа и строк ({"sheetData" или номер строки: [канонический вид]})."""
    rows, other = {}, {}
    ordered = True
    sd = next((c for c in root.children if c.local == "sheetData"), None)
    if sd is None:
        return rows, ordered, other
    prev_r = 0
    for row in sd.children:
        if row.local != "row":
            other.setdefault("sheetData", []).append(key(row))
            continue
        r = int(row.attrs["r"]) if row.attrs.get("r", "").isdigit() else prev_r + 1
        if r <= prev_r:
            ordered = False
        prev_r = r
        cells = {}
        prev_c = 0
        for c in row.children:
            if c.local != "c":
                other.setdefault(r, []).append(key(c))
                continue
            m = _REF.match(c.attrs.get("r", ""))
            col = _col_number(m.group(1)) if m else prev_c + 1
            if col <= prev_c:
                ordered = False
            prev_c = col
            cells[col] = c
        rows[r] = (row, cells)
    return rows, ordered, other


def _row_attrs(where, rnum, a, b):
    da = {k: v for k, v in a.items() if k not in ROW_FREE}
    db = {k: v for k, v in b.items() if k not in ROW_FREE}
    if da == db:
        return []
    keys = {k for k in set(da) | set(db) if da.get(k) != db.get(k)}
    if "hidden" in keys:
        what = "скрытие"
    elif keys & {"outlineLevel", "collapsed"}:
        what = "группировка"
    else:
        what = "свойства (%s)" % ", ".join(sorted(k.rsplit("}", 1)[-1] for k in keys))
    return ["%s, строка %d: изменилось %s строки." % (where, rnum, what)]


def _empty_new_cell(c):
    if set(c.attrs) - {"r", "s", "t"}:
        return False
    return all(ch.local == "v" and not ch.text and not ch.children for ch in c.children)


def _sheet_list(root):
    for c in root.children:
        if c.local == "sheets":
            return [s for s in c.children if s.local == "sheet"]
    return []


def _drop_links(node, is_added):
    """Убрать элементы, которые подключают новые части (атрибут вида r:id указывает на них)."""
    keep = []
    for c in node.children:
        rid = next((v for k, v in c.attrs.items() if k.startswith("{") and k.endswith("}id")), None)
        if rid is not None and is_added(rid):
            continue
        _drop_links(c, is_added)
        keep.append(c)
    node.children = keep


def _strip_chart_colors(root):
    """Убрать то, что можно менять в диаграмме: оформление рядов, точек и их маркеров."""
    for n in root.iter():
        if n.local in ("ser", "dPt"):
            n.children = [c for c in n.children if c.local != "spPr"]
            for m in n.children:
                if m.local == "marker":
                    m.children = [c for c in m.children if c.local != "spPr"]
    for n in root.iter():
        if n.local == "ser":
            n.children = [c for c in n.children
                          if not (c.local == "dPt" and all(x.local == "idx" for x in c.children))]
