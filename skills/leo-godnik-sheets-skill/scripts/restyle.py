"""Оформление готовой таблицы человека.

`inspect` читает .xlsx и составляет разметку: где заголовки и таблицы, сколько строк шапки
и итога, каким колонкам нужны пробелы между разрядами, какие ячейки человек выделил сам и
каким ячейкам в тёмном стиле нужен светлый фон. Модель читает разметку и может поправить её
до оформления.

    restyle.py inspect in.xlsx -o plan.json
    restyle.py apply in.xlsx --plan plan.json (--style ID | --style-file ПУТЬ) [--target google|excel]
        [--charts charts.json] -o out.xlsx

`apply` делает оформленную копию: меняются только шрифты, цвета, рамки, выравнивание, высота строк,
ширина колонок, формат чисел без формата и цвета рядов у диаграмм (restyle_charts.py). С `--charts`
новые диаграммы встают последним листом «Диаграммы». Копия сверяется с исходником и получает имя `out`,
только если отличается от него лишь видом. Код 0 — копия готова, код 2 — копии нет, причина в тексте.

Файл читается только через `xlsx_parts` (части архива как есть), рядом с исходником ничего
не пишется. Код 0 — разметка готова, код 2 — файл оформить нельзя, причина и совет в тексте.

Разметка:
    {"sheets": [{"name": ..., "titles": ["A1:F1"],
      "tables": [{"ref": "A3:F20", "header_rows": 1, "total_rows": 1, "number_columns": {"C": 0, "D": 2}}],
      "highlights": ["D7"], "light_cells": ["E4:E19"], "notes": [...]}]}
"""
import argparse
import colorsys
import errno
import json
import math
import os
import re
import shutil
import stat
import sys
import tempfile
import time
import zipfile
from collections import Counter, namedtuple
from html import unescape
from pathlib import Path
from xml.parsers import expat

sys.path.insert(0, str(Path(__file__).resolve().parent))

from build_sheet import (FILTER_BUTTON, LINE_HEIGHT, MAX_DECIMALS, MAX_ROW_HEIGHT, ROW_PADDING,  # noqa: E402
                         SIZE_BODY, _text_height, _whole_need, _word_need, load_themes)
from check_copy import MIN_COL_WIDTH, MIN_ROW_HEIGHT, compare  # noqa: E402
from sheet_style import (MIN_TEXT_CONTRAST, StyleError, check_style, contrast, fit_color,  # noqa: E402
                         load_style, resolve_font)
from xlsx_parts import (DAMAGED_ADVICE, Unsupported, col_letters, col_number, open_package, splice,  # noqa: E402
                        start_tag_end, tags)
from restyle_charts import add_charts_sheet, check_charts, recolor_chart  # noqa: E402,F401

# --- правила разметки ---

TOTAL_WORDS = ("итог", "всего", "total")
ID_WORDS = {
    "год", "года", "годы", "году", "номер", "номера", "номеру", "код", "кода", "коды",
    "артикул", "артикула", "артикулы", "инн", "кпп", "счёт", "счет", "счёта", "счета",
    "телефон", "телефона", "телефоны", "тел", "индекс", "индекса", "id",
    # номера документов: «Заказ», «№ договора», «Чек», «Накладная» — без пробелов, как в самих документах
    "заказ", "заказа", "заказы", "договор", "договора", "договоры", "чек", "чека", "чеки",
    "накладная", "накладной", "накладные", "документ", "документа", "заявка", "заявки",
    "order", "invoice",
}
AMOUNT_WORDS = {  # слово суммы перевешивает номер: «Сумма заказа», «Оплата по счёту» — это суммы
    "сумма", "суммы", "сумму", "стоимость", "цена", "оплата", "оплачено", "выручка", "итого", "всего",
    "остаток", "долг", "руб", "рублей", "amount", "total", "price",
}
MIN_SEPARATED = 1000    # подряд идущие целые от тысячи без слова в шапке — номера (заказы, чеки)
ID_DIGITS = 9           # целые числа от 9 знаков — номера (ИНН, телефоны, счета)
YEARS = (1900, 2100)    # целые в этих пределах без слова «год» в шапке — сомнение
MAX_TITLE_GAP = 2       # пустых строк между заголовком и таблицей
MAX_TITLE_PEEL = 2      # строк заголовка над шапкой в одном блоке

Cell = namedtuple("Cell", "kind value style rich")
Cell.__doc__ = """Ячейка листа. kind: None (пусто, есть только стиль), "text", "num", "formula"
(формула без посчитанного значения), "bool", "err", "date". rich — в тексте несколько цветов."""

Xf = namedtuple("Xf", "numfmt font fill")


# --- адреса ---

_CELL = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d+)$")


def parse_cell(ref):
    m = _CELL.match(ref)
    if not m:
        raise ValueError("адрес ячейки: %r" % ref)
    return int(m.group(2)), col_number(m.group(1))


def parse_range(ref):
    """«A1:B2» или «A1» → (строка1, колонка1, строка2, колонка2)."""
    a, _, b = ref.partition(":")
    r1, c1 = parse_cell(a)
    r2, c2 = parse_cell(b) if b else (r1, c1)
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def _decimals(value):
    """Сколько знаков после запятой нужно числу, чтобы показать его без округления (до MAX_DECIMALS + 1).

    Хвост двоичной дроби не считается: 0.1 + 0.2 = 0.30000000000000004 — это один знак."""
    for d in range(MAX_DECIMALS + 1):
        if abs(round(value, d) - value) <= 1e-9 * max(1.0, abs(value)):
            return d
    return MAX_DECIMALS + 1


def range_ref(r1, c1, r2, c2):
    a = "%s%d" % (col_letters(c1), r1)
    return a if (r1, c1) == (r2, c2) else "%s:%s%d" % (a, col_letters(c2), r2)


def compress(cells):
    """Набор ячеек → короткий список прямоугольников «A1:B2» по порядку строк."""
    runs = []
    by_row = {}
    for r, c in cells:
        by_row.setdefault(r, []).append(c)
    for r in sorted(by_row):
        cols = sorted(by_row[r])
        start = prev = cols[0]
        for c in cols[1:] + [None]:
            if c is not None and c == prev + 1:
                prev = c
                continue
            runs.append((r, start, prev))
            if c is not None:
                start = prev = c
    open_rects = {}  # (c1, c2) -> [r1, r2]
    rects = []
    for r, c1, c2 in runs:
        rect = open_rects.get((c1, c2))
        if rect and rect[1] == r - 1:
            rect[1] = r
        else:
            rect = [r, r]
            open_rects[(c1, c2)] = rect
            rects.append((rect, c1, c2))
    rects.sort(key=lambda x: (x[0][0], x[1]))
    return [range_ref(rr[0], c1, rr[1], c2) for rr, c1, c2 in rects]


# --- чтение частей ---

def _inner(data, t):
    """Текст внутри элемента без вложенных тегов."""
    head = start_tag_end(data, t.start)
    if head >= t.end:
        return ""
    body = data[head:data.rindex(b"</", head, t.end)]
    return unescape(re.sub(rb"<[^>]*>", b"", body).decode("utf-8"))


def _color(attrs):
    out = []
    for k in ("rgb", "theme", "tint", "indexed", "auto"):
        if k in attrs:
            v = attrs[k].upper()
            if k == "rgb" and len(v) == 6:
                v = "FF" + v
            if k == "tint" and float(v or 0) == 0:
                continue
            out.append((k, v))
    return tuple(out) or None


def _string_items(data, ts):
    """Текст и признак «несколько цветов» у строки (`si` или `is`) по её вложенным тегам."""
    parts, colours, runs = [], [], 0
    skip_until = -1
    run_end, run_colour = -1, None
    for t in ts:
        if t.start < skip_until:
            continue
        if t.name == "rPh":  # фонетическая подсказка — не текст ячейки
            skip_until = t.end
        elif t.name == "r":
            if run_end >= 0:
                colours.append(run_colour)
            runs += 1
            run_end, run_colour = t.end, None
        elif t.name == "color" and t.start < run_end:
            run_colour = _color(t.attrs)
        elif t.name == "t":
            parts.append(_inner(data, t))
    if run_end >= 0:
        colours.append(run_colour)
    return "".join(parts), runs > 1 and len(set(colours)) > 1


def _children(ts, i):
    """Вложенные теги элемента ts[i] и индекс первого тега после него."""
    end = ts[i].end
    j = i + 1
    while j < len(ts) and ts[j].start < end:
        j += 1
    return ts[i + 1:j], j


class Book:
    """Книга, прочитанная для разметки: строки, стили и ячейки листов."""

    def __init__(self, pkg):
        self.pkg = pkg
        wb = pkg.workbook_part()
        rels = pkg.rels(wb)
        self.strings = self._strings(next((r.target for r in rels if r.type.endswith("/sharedStrings")), None))
        self._styles(next((r.target for r in rels if r.type.endswith("/styles")), None))

    def _strings(self, part):
        if not part or part not in self.pkg.names():
            return []
        data = self.pkg.read(part)
        ts = list(tags(data))
        out = []
        i = 0
        while i < len(ts):
            if ts[i].name == "si":
                kids, i = _children(ts, i)
                out.append(_string_items(data, kids))
            else:
                i += 1
        return out

    def _styles(self, part):
        self.xfs, self.fills, self.fonts, self.formats = [], [], [], {}
        if not part or part not in self.pkg.names():
            return
        data = self.pkg.read(part)
        ts = list(tags(data))
        i = 0
        while i < len(ts):
            t = ts[i]
            if t.depth != 1:
                i += 1
                continue
            kids, i = _children(ts, i)
            if t.name == "numFmts":
                for k in kids:
                    if k.name == "numFmt":
                        self.formats[int(k.attrs.get("numFmtId", "0"))] = k.attrs.get("formatCode", "")
            elif t.name == "cellXfs":
                for k in kids:
                    if k.name == "xf" and k.depth == 2:
                        self.xfs.append(Xf(int(k.attrs.get("numFmtId", "0")), int(k.attrs.get("fontId", "0")),
                                           int(k.attrs.get("fillId", "0"))))
            elif t.name == "fills":
                self.fills = self._groups(kids, "fill", self._fill_key)
            elif t.name == "fonts":
                self.fonts = self._groups(kids, "font", self._font_colour)
        default = self.fonts[0] if self.fonts else None
        self.fonts = [None if _plain_text_colour(c, default) else c for c in self.fonts]

    @staticmethod
    def _groups(kids, name, key):
        out, cur = [], None
        for k in kids:
            if k.name == name and k.depth == 2:
                cur = []
                out.append(cur)
            elif cur is not None:
                cur.append(k)
        return [key(g) for g in out]

    @staticmethod
    def _fill_key(kids):
        pattern, fg, bg = None, None, None
        for k in kids:
            if k.name == "gradientFill":
                return ("gradient", k.start)
            if k.name == "patternFill":
                pattern = k.attrs.get("patternType", "none")
            elif k.name == "fgColor":
                fg = _color(k.attrs)
            elif k.name == "bgColor":
                bg = _color(k.attrs)
        if pattern in (None, "none", "gray125"):
            return None
        if pattern == "solid" and fg in _WHITE:
            return None
        return (pattern, fg, bg if pattern != "solid" else None)

    @staticmethod
    def _font_colour(kids):
        for k in kids:
            if k.name == "color":
                return _color(k.attrs)
        return None

    def xf(self, s):
        return self.xfs[s] if 0 <= s < len(self.xfs) else Xf(0, 0, 0)

    def is_general(self, s):
        n = self.xf(s).numfmt
        return n == 0 or self.formats.get(n, "").strip().lower() == "general"

    def fill(self, s):
        f = self.xf(s).fill
        return self.fills[f] if 0 <= f < len(self.fills) else None

    def font_colour(self, s):
        f = self.xf(s).font
        return self.fonts[f] if 0 <= f < len(self.fonts) else None

    def sheet(self, part):
        """Ячейки, объединения, условное форматирование и таблицы листа."""
        cells, merges, cf, parts = {}, [], [], []
        if not part or part not in self.pkg.names():
            return cells, merges, cf, parts
        data = self.pkg.read(part)
        ts = list(tags(data))
        row, col = 0, 0
        cf_end = -1
        i = 0
        while i < len(ts):
            t = ts[i]
            if t.name == "row":
                row = int(t.attrs["r"]) if "r" in t.attrs else row + 1
                col = 0
            elif t.name == "c":
                kids, i = _children(ts, i)
                if "r" in t.attrs:
                    r, col = parse_cell(t.attrs["r"])
                else:
                    r, col = row, col + 1
                cells[(r, col)] = self._cell(data, t, kids)
                continue
            elif t.name == "mergeCell" and "ref" in t.attrs:
                merges.append(parse_range(t.attrs["ref"]))
            elif t.name == "conditionalFormatting":
                if "sqref" in t.attrs:
                    cf.extend(t.attrs["sqref"].split())
                else:
                    cf_end = t.end  # x14: диапазон лежит во вложенном sqref
            elif t.name == "sqref" and t.start < cf_end:
                cf.extend(_inner(data, t).split())
            i += 1
        for r in self.pkg.rels(part):
            if r.type.endswith("/table") and not r.external and r.target in self.pkg.names():
                root = next(tags(self.pkg.read(r.target)))
                if "ref" in root.attrs:
                    parts.append((parse_range(root.attrs["ref"]), int(root.attrs.get("headerRowCount", "1")),
                                  int(root.attrs.get("totalsRowCount", "0"))))
        return cells, merges, cf, parts

    def _cell(self, data, t, kids):
        s = int(t.attrs.get("s", "0"))
        typ = t.attrs.get("t", "n")
        v = next((k for k in kids if k.name == "v"), None)
        has_f = any(k.name == "f" for k in kids)
        raw = _inner(data, v) if v is not None else None
        if typ == "inlineStr":
            text, rich = _string_items(data, kids)
            return Cell("text" if text.strip() or has_f else None, text, s, rich)
        if raw is None:
            return Cell("formula" if has_f else None, None, s, False)
        if typ == "s":
            idx = int(raw)
            text, rich = self.strings[idx] if 0 <= idx < len(self.strings) else ("", False)
            return Cell("text" if text.strip() or has_f else None, text, s, rich)
        if typ == "str":
            return Cell("text" if raw.strip() else None, raw, s, False)
        if typ in ("b", "e", "d"):
            return Cell({"b": "bool", "e": "err", "d": "date"}[typ], raw, s, False)
        try:
            return Cell("num", float(raw), s, False)
        except ValueError:
            return Cell("formula", None, s, False)


_WHITE = {(("rgb", "FFFFFFFF"),), (("theme", "0"),), (("indexed", "9"),), (("indexed", "65"),)}
_BLACK = {(("rgb", "FF000000"),), (("theme", "1"),), (("indexed", "8"),), (("indexed", "64"),), (("auto", "1"),),
          (("auto", "TRUE"),)}


def _plain_text_colour(colour, default):
    return colour is None or colour == default or colour in _BLACK


# --- разметка листа ---

def _blocks(filled):
    """Связные группы заполненных ячеек (соседи и по диагонали) → прямоугольники без пересечений.

    Возвращает [(прямоугольник, ячейки группы)] по порядку строк."""
    seen = set()
    rects = []
    for start in filled:
        if start in seen:
            continue
        seen.add(start)
        stack = [start]
        group = []
        r1, c1, r2, c2 = start[0], start[1], start[0], start[1]
        while stack:
            r, c = stack.pop()
            group.append((r, c))
            r1, c1, r2, c2 = min(r1, r), min(c1, c), max(r2, r), max(c2, c)
            for dr in (-1, 0, 1):
                for dc in (-1, 0, 1):
                    n = (r + dr, c + dc)
                    if n in filled and n not in seen:
                        seen.add(n)
                        stack.append(n)
        rects.append(((r1, c1, r2, c2), group))
    merged = True
    while merged:  # пустоты внутри таблицы не делят её на части
        merged = False
        out = []
        for a, ga in rects:
            for k, (b, gb) in enumerate(out):
                if a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]:
                    out[k] = ((min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3])), gb + ga)
                    merged = True
                    break
            else:
                out.append((a, ga))
        rects = out
    return sorted(rects, key=lambda x: x[0])


class _Sheet:
    def __init__(self, book, name, part):
        self.book = book
        self.name = name
        self.cells, self.merges, self.cf, self.parts = book.sheet(part)
        self.merge_at = {}
        for m in self.merges:
            for r in range(m[0], m[2] + 1):
                for c in range(m[1], m[3] + 1):
                    self.merge_at[(r, c)] = m
        self.notes = []

    def kind(self, r, c):
        m = self.merge_at.get((r, c))
        cell = self.cells.get((m[0], m[1]) if m else (r, c))
        return cell.kind if cell else None

    def text(self, r, c):
        m = self.merge_at.get((r, c))
        cell = self.cells.get((m[0], m[1]) if m else (r, c))
        return cell.value if cell and cell.kind == "text" else ""

    def unit(self, cells):
        """Ячейки — одна ячейка или одно объединение? Вернуть его прямоугольник."""
        units = {self.merge_at.get(p, (p[0], p[1], p[0], p[1])) for p in cells}
        return units.pop() if len(units) == 1 else None

    # таблицы и заголовки

    def plan(self):
        part_rects = [p[0] for p in self.parts]

        def in_part(p):
            return any(a <= p[0] <= c and b <= p[1] <= d for a, b, c, d in part_rects)

        filled = {p for p in self.cells if self.kind(*p)}
        for m in self.merges:
            if self.kind(m[0], m[1]):
                filled.update((r, c) for r in range(m[0], m[2] + 1) for c in range(m[1], m[3] + 1))
        if part_rects:
            filled = {p for p in filled if not in_part(p)}

        tables = [(rect, hdr, tot) for rect, hdr, tot in self.parts]
        titles, loose = [], []
        for rect, cells in _blocks(filled):
            rect = self._peel(rect, filled, titles)
            if rect[2] - rect[0] >= 1 and rect[3] - rect[1] >= 1:
                tables.append((rect, self._header(rect), None))
            else:
                loose.append(cells)
        tables.sort(key=lambda t: (t[0][0], t[0][1]))
        for cells in loose:
            u = self.unit(cells)
            if u and self.kind(u[0], u[1]) == "text" and any(
                    0 < t[0][0] - u[2] <= MAX_TITLE_GAP + 1 and t[0][1] <= u[1] <= t[0][3] for t in tables):
                titles.append(u)

        out_tables, highlights = [], set()
        for rect, hdr, tot in tables:
            if tot is None:
                tot = self._total(rect, hdr)
            out_tables.append({"ref": range_ref(*rect), "header_rows": hdr, "total_rows": tot,
                               "number_columns": self._numbers(rect, hdr)})
            highlights |= self._highlights(rect, hdr, tot)

        light = []
        for ref in self.cf:
            ref = ref.replace("$", "").upper()
            if ref not in light:
                light.append(ref)
        light += [r for r in compress([p for p, c in self.cells.items() if c.rich]) if r not in light]
        titles.sort()
        return {"name": self.name, "titles": [range_ref(*u) for u in titles], "tables": out_tables,
                "highlights": compress(highlights), "light_cells": light, "notes": self.notes}

    def _row_cells(self, rect, r, filled):
        return [(r, c) for c in range(rect[1], rect[3] + 1) if (r, c) in filled]

    def _peel(self, rect, filled, titles):
        """Заголовок вплотную над шапкой: одна текстовая ячейка или объединение в верхней строке."""
        for _ in range(MAX_TITLE_PEEL):
            if rect[2] - rect[0] < 2:
                break
            u = self.unit(self._row_cells(rect, rect[0], filled))
            if not u or u[0] != rect[0] or self.kind(u[0], u[1]) != "text":
                break
            below = u[2] + 1
            if below > rect[2] or len({self.merge_at.get(p, p) for p in self._row_cells(rect, below, filled)}) < 2:
                break
            titles.append(u)
            rect = (below, rect[1], rect[2], rect[3])
        return rect

    def _year(self, r, c):
        m = self.merge_at.get((r, c))
        cell = self.cells.get((m[0], m[1]) if m else (r, c))
        return bool(cell and cell.kind == "num" and cell.value == int(cell.value)
                    and YEARS[0] <= cell.value <= YEARS[1])

    def _header(self, rect):
        """Шапка: верхняя строка из текста. Годы по колонкам («Статья | 2023 | 2024») — тоже шапка,
        если первая ячейка текст и в строке ниже есть числа."""
        r = rect[0]
        filled = [c for c in range(rect[1], rect[3] + 1) if self.kind(r, c)]
        if not filled:
            return 0
        if any(self.kind(r, c) != "text" for c in filled):
            first, rest = filled[0], filled[1:]
            years = [c for c in rest if self.kind(r, c) != "text"]
            if (self.kind(r, first) != "text" or not all(self._year(r, c) for c in years)
                    or not any(self.kind(r + 1, c) == "num" for c in range(rect[1], rect[3] + 1))):
                return 0
        rows = 1
        for c in range(rect[1], rect[3] + 1):  # шапка из объединений в две строки
            m = self.merge_at.get((r, c))
            if m and m[0] == r:
                rows = max(rows, m[2] - r + 1)
        return min(rows, rect[2] - rect[0])

    def _total(self, rect, hdr):
        r = rect[2]
        if r - rect[0] < hdr + 1:
            return 0
        for c in range(rect[1], rect[3] + 1):
            text = self.text(r, c).strip()
            if text:
                return 1 if text.lower().startswith(TOTAL_WORDS) else 0
        return 0

    # числа

    def _numbers(self, rect, hdr):
        out = {}
        for c in range(rect[1], rect[3] + 1):
            letter = col_letters(c)
            cells = [self.cells.get((r, c)) for r in range(rect[0] + hdr, rect[2] + 1)]
            nums = [x for x in cells if x and x.kind in ("num", "formula")]
            if not nums or not all(self.book.is_general(x.style) for x in nums):
                continue  # нет чисел или формат задан человеком
            head = " ".join(self.text(r, c) for r in range(rect[0], rect[0] + hdr)).lower()
            words = set(re.findall(r"[a-zа-яё]+", head))
            amount = bool(AMOUNT_WORDS & words)
            if not amount and ("№" in head or ID_WORDS & words):
                continue
            values = [x.value for x in nums if x.kind == "num"]
            ints = [v for v in values if v == int(v)]
            if any(abs(v) >= 10 ** (ID_DIGITS - 1) for v in ints):
                continue
            if values and len(ints) == len(values) and len(values) >= 2:
                if all(YEARS[0] <= v <= YEARS[1] for v in values):
                    self.notes.append("Колонка %s похожа на годы: пробелы между разрядами не добавлены." % letter)
                    continue
                if len(values) >= 3 and values == [float(i) for i in range(1, len(values) + 1)]:
                    self.notes.append("Колонка %s похожа на номера строк: пробелы между разрядами не добавлены."
                                      % letter)
                    continue
                if (not amount and len(values) >= 3 and values[0] >= MIN_SEPARATED
                        and all(b - a == 1 for a, b in zip(values, values[1:]))):
                    self.notes.append("Колонка %s похожа на номера документов (идут подряд): пробелы между "
                                      "разрядами не добавлены." % letter)
                    continue
            if not values:
                self.notes.append("В колонке %s формулы ещё не посчитаны: показываю два знака после запятой."
                                  % letter)
                out[letter] = 2
                continue
            if len(ints) == len(values):
                out[letter] = 0
                continue
            if all(abs(v) < 1 for v in values):
                self.notes.append("В колонке %s все числа меньше единицы (похоже на доли или ставки): формат "
                                  "оставлен прежним, чтобы не потерять знаки после запятой." % letter)
                continue
            need = max(_decimals(v) for v in values)
            if need > MAX_DECIMALS:
                self.notes.append("В колонке %s есть числа больше чем с %d знаками после запятой: формат "
                                  "оставлен прежним, чтобы их не округлить." % (letter, MAX_DECIMALS))
                continue
            out[letter] = max(need, 2)  # дробные суммы — хотя бы с копейками: 1 234,50
        return out

    # выделения

    def _highlights(self, rect, hdr, tot):
        rows = range(rect[0] + hdr, rect[2] - tot + 1)
        cols = range(rect[1], rect[3] + 1)
        if not rows:
            return set()
        found = set()
        for key_of in (self.book.fill, self.book.font_colour):
            keys = {}
            for r in rows:
                for c in cols:
                    cell = self.cells.get((r, c))
                    k = key_of(cell.style) if cell else None
                    if k is not None:
                        keys[(r, c)] = k
            count = Counter(keys.values())
            total = len(rows) * len(cols)
            for k, n in count.items():
                if n * 2 > total or self._banded(keys, k, cols):
                    continue  # фон всей таблицы или чередование строк
                found.update(p for p, kk in keys.items() if kk == k)
        return found

    @staticmethod
    def _banded(keys, k, cols):
        per_row = Counter(p[0] for p, kk in keys.items() if kk == k)
        full = sorted(r for r, n in per_row.items() if n * 2 > len(cols))
        if len(full) < 2 or len(full) != len(per_row):
            return False
        return all(b - a == 2 for a, b in zip(full, full[1:]))


# --- размер файла и временные копии ---

# Оформление держит в памяти все ячейки исходника и копии. Замер на сервере (8 ядер, 15 ГБ): листы
# в 11,7 МБ (24 000 строк по 12 колонок) — разметка 6 с и 0,4 ГБ, копия 17 с и 0,9 ГБ; 13,7 МБ
# (20 000 строк по 15 колонок, треть — текст) — копия 20 с и 1,0 ГБ; 15,2 МБ (36 000 строк по 12 колонок
# мелких чисел) — разметка 10 с, копия 24 с и 1,25 ГБ; 19,5 МБ — копия 30 с и 1,4 ГБ; 50 000 строк
# по 20 колонок — 61 с и 2,7 ГБ. Поэтому крупнее 15 МБ файл отклоняется сразу, ещё до чтения.
MAX_SHEET_BYTES = 15_000_000    # распакованные части с разметкой (листы, общие строки, стили)
BYTES_PER_CELL = 50             # для оценки «сколько это ячеек» в сообщении человеку
TEMP_PREFIX = ".restyle_"
STALE_AGE = 120                 # временная копия старше этого (секунды) осталась от прерванного запуска


def _check_size(path):
    """Отказ по размеру до чтения файла: считаются распакованные части с разметкой листов."""
    try:
        with zipfile.ZipFile(path) as z:
            size = sum(i.file_size for i in z.infolist() if i.filename.lower().endswith(".xml"))
    except (OSError, zipfile.BadZipFile, ValueError, RuntimeError, NotImplementedError):
        return  # не архив или не читается: причину назовёт open_package
    if size > MAX_SHEET_BYTES:
        raise Unsupported(
            "Таблица слишком большая для оформления: её листы занимают %s МБ, а оформить можно до %d МБ "
            "(примерно %d тысяч заполненных ячеек)." % (("%.1f" % (size / 1e6)).replace(".", ","),
                                                        MAX_SHEET_BYTES // 1_000_000,
                                                        MAX_SHEET_BYTES // BYTES_PER_CELL // 1000),
            "Исходный файл не изменён. Разделите таблицу на несколько файлов поменьше или оставьте в копии "
            "только нужные листы и оформите их по очереди.")


def _drop_stale(folder):
    """Убрать временные копии, оставшиеся в папке от прерванных запусков. Свежие не трогать:
    они могут принадлежать запуску, который идёт сейчас."""
    now = time.time()
    try:
        found = list(Path(folder).glob(TEMP_PREFIX + "*.xlsx"))
    except OSError:
        return
    for p in found:
        try:
            if p.is_file() and not p.is_symlink() and now - p.stat().st_mtime > STALE_AGE:
                p.unlink()
        except OSError:
            pass


def _move(tmp, dst, mode):
    """Перенести проверенную копию на её место. Между дисками — через временный файл рядом с `dst`,
    чтобы под именем `dst` никогда не лежала недописанная копия."""
    os.chmod(tmp, mode)
    try:
        os.replace(tmp, dst)
        return
    except OSError as e:
        if e.errno != errno.EXDEV:
            raise
    fd, side = tempfile.mkstemp(prefix=TEMP_PREFIX, suffix=".xlsx", dir=str(Path(dst).resolve().parent))
    os.close(fd)
    try:
        shutil.copyfile(tmp, side)
        os.chmod(side, mode)
        os.replace(side, dst)
    finally:
        if os.path.exists(side):
            os.unlink(side)


def inspect(path):
    """Разметка готовой таблицы для оформления (см. описание в начале файла)."""
    _check_size(path)
    pkg = open_package(path)
    try:
        book = Book(pkg)
        return {"sheets": [_Sheet(book, s.name, s.part).plan() for s in pkg.sheets()]}
    except (expat.ExpatError, ValueError, KeyError, IndexError, StopIteration):
        raise Unsupported("Файл повреждён: его не получается разобрать как таблицу Excel.",
                          DAMAGED_ADVICE) from None


# --- оформление по разметке ---
#
# Копия правится только вставкой и заменой байтов: у ячеек меняется номер формата (`s`), у строк
# высота, у листа колонки и сетка, в таблицу стилей дописываются новые шрифты, заливки, рамки и
# форматы ячеек. Новый формат ячейки копирует прежний и меняет только шрифт, заливку, рамку,
# выравнивание и (у колонок из `number_columns`) формат числа; защита остаётся прежней.

MAX_WIDTH = 60          # колонки расширяются не больше этой ширины
TITLE_SIZE = 16         # заголовок человека стоит в одной ячейке, а не на всю сетку, поэтому мельче 22
SERIF_STEP = 4          # заголовок вида serif крупнее и без жирного, как в новой таблице
LAST_COLUMN = 16384
DEFAULT_HEIGHT = 15.0
WHITE, BLACK, DARK_TEXT = "#FFFFFF", "#000000", "#111111"
BUILTIN_NUMBER = {0: 3, 2: 4}  # встроенные «#,##0» и «#,##0.00», как у новых таблиц
EXPAND_LIMIT = 10000    # диапазоны выделений меньше этого раскладываются по ячейкам
SPANS = re.compile(r"(\d+):(\d+)")
_RGB = re.compile(r"[0-9A-Fa-f]{6,8}$")
DATE_IDS = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))
BUILTIN_CODES = {1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00",
                 37: "#,##0", 38: "#,##0", 39: "#,##0.00", 40: "#,##0.00", 48: "##0.0E+0"}
SCHEME = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
          "hlink", "folHlink")  # порядок номеров theme в ячейках: светлый и тёмный переставлены
INDEXED = (
    "000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF "
    "00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 "
    "0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF "
    "FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 "
    "993300 993366 333399 333333").split()
TABLE_ROLES = ("header", "body", "total", "highlight", "light")
LAST_ROW = 1048576
TITLE_LINE = 255        # заголовок не переносится: ширина для оценки высоты с запасом
LIGHT = {"title": "title_light", "header": "header_light", "total": "total_light", "body": "light",
         "loose": "light_out"}  # роль на светлом фоне: размер и жирность прежние, фон белый, текст тёмный


def _base(role):
    """Роль без светлого фона: header_light → header, light → body."""
    return {"light": "body", "light_out": "loose"}.get(role, role.replace("_light", ""))


def _esc(value):
    return (str(value).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


def _attrs_xml(attrs):
    return "".join(' %s="%s"' % (k, _esc(v)) for k, v in attrs.items())


_ATTR = {}


def _set_attrs(head, changes):
    """Открывающий тег `head` (байты) с изменёнными атрибутами; None удаляет атрибут."""
    for name, value in changes.items():
        pat = _ATTR.get(name)
        if pat is None:
            pat = _ATTR[name] = re.compile(rb"""\s%s\s*=\s*("[^"]*"|'[^']*')""" % re.escape(name.encode()))
        m = pat.search(head)
        new = b"" if value is None else (' %s="%s"' % (name, _esc(value))).encode("utf-8")
        if m:
            head = head[:m.start()] + new + head[m.end():]
        elif value is not None:
            cut = len(head) - (2 if head.endswith(b"/>") else 1)
            head = head[:cut].rstrip() + new + head[cut:]
    return head


def _prefix(data, t):
    """Префикс пространства имён тега (`x:` или пусто)."""
    head = data[t.start + 1:t.start + 1 + 64]
    colon = head.find(b":")
    end = min((i for i in (head.find(b" "), head.find(b">"), head.find(b"/")) if i >= 0), default=len(head))
    return head[:colon + 1] if 0 <= colon < end else b""


def _num(x):
    """Число для атрибута без потери точности: 9.140625 остаётся 9.140625."""
    return ("%.6f" % x).rstrip("0").rstrip(".")


def _tinted(color, tint):
    r, g, b = (int(color[i:i + 2], 16) / 255 for i in (1, 3, 5))
    h, light, s = colorsys.rgb_to_hls(r, g, b)
    light = light * (1 + tint) if tint < 0 else light * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, min(1, max(0, light)), s)
    return "#%02X%02X%02X" % tuple(round(v * 255) for v in (r, g, b))


def _rect(ref):
    """Диапазон «A1:B2», «A1», «A:C» или «3:5» → (строка1, колонка1, строка2, колонка2)."""
    ref = ref.replace("$", "").strip().upper()
    a, _, b = ref.partition(":")
    b = b or a
    if a.isalpha() and b.isalpha():
        return 1, min(col_number(a), col_number(b)), 1048576, max(col_number(a), col_number(b))
    if a.isdigit() and b.isdigit():
        return min(int(a), int(b)), 1, max(int(a), int(b)), LAST_COLUMN
    return parse_range(ref)


class _Area:
    """Набор ячеек из диапазонов: мелкие раскладываются по ячейкам, крупные проверяются как есть."""

    def __init__(self, refs):
        self.cells, self.rects = set(), []
        for ref in refs:
            r1, c1, r2, c2 = _rect(ref)
            if (r2 - r1 + 1) * (c2 - c1 + 1) <= EXPAND_LIMIT:
                self.cells.update((r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1))
            else:
                self.rects.append((r1, c1, r2, c2))

    def __contains__(self, p):
        return p in self.cells or any(a <= p[0] <= c and b <= p[1] <= d for a, b, c, d in self.rects)


def _whole(ref):
    """Диапазон без номеров строк или без букв колонок («A:C», «3:9»)."""
    a, _, b = ref.replace("$", "").strip().partition(":")
    b = b or a
    return (a.isalpha() and b.isalpha()) or (a.isdigit() and b.isdigit())


def _checked_ref(ref, cells_only):
    """Прямоугольник диапазона из разметки или ValueError с понятной причиной."""
    if not isinstance(ref, str):
        raise ValueError("диапазон %r записан не текстом" % (ref,))
    if cells_only and _whole(ref):
        raise ValueError("диапазон «%s» без номеров строк или букв колонок, нужен вид A3:F20" % ref)
    try:
        r1, c1, r2, c2 = _rect(ref)
    except ValueError:
        raise ValueError("диапазон «%s» не читается" % ref) from None
    if r1 < 1 or c1 < 1 or r2 > LAST_ROW or c2 > LAST_COLUMN:
        raise ValueError("диапазон «%s» выходит за пределы листа (до XFD%d)" % (ref, LAST_ROW))
    return r1, c1, r2, c2


def _check_sheet_plan(s):
    for key in ("titles", "highlights", "light_cells"):
        refs = s.get(key, [])
        if not isinstance(refs, list):
            raise ValueError("«%s» должен быть списком диапазонов" % key)
        for ref in refs:
            _checked_ref(ref, key == "titles")
    tables = s.get("tables", [])
    if not isinstance(tables, list):
        raise ValueError("«tables» должен быть списком таблиц")
    rects = []
    for t in tables:
        if not isinstance(t, dict) or "ref" not in t:
            raise ValueError("таблица описана без диапазона «ref»")
        r1, c1, r2, c2 = _checked_ref(t["ref"], True)
        hdr, tot = t.get("header_rows", 0), t.get("total_rows", 0)
        if not all(type(x) is int and x >= 0 for x in (hdr, tot)) or hdr + tot > r2 - r1 + 1:
            raise ValueError("у таблицы %s неверное число строк шапки или итога" % t["ref"])
        nums = t.get("number_columns", {})
        if not isinstance(nums, dict):
            raise ValueError("у таблицы %s «number_columns» должен быть словарём" % t["ref"])
        for letter, dec in nums.items():
            if not (isinstance(letter, str) and letter.isalpha() and type(dec) is int
                    and 0 <= dec <= MAX_DECIMALS and c1 <= col_number(letter) <= c2):
                raise ValueError("у таблицы %s неверная колонка чисел «%s»" % (t["ref"], letter))
        for other, rect in rects:
            if r1 <= rect[2] and rect[0] <= r2 and c1 <= rect[3] and rect[1] <= c2:
                raise ValueError("таблицы %s и %s пересекаются" % (other, t["ref"]))
        rects.append((t["ref"], (r1, c1, r2, c2)))


def _check_plan(plan, names):
    def bad(detail):
        return Unsupported("В разметке ошибка: %s." % detail,
                           "Составьте разметку заново для этого файла и поправьте в ней только значения.")

    if not isinstance(plan, dict) or not isinstance(plan.get("sheets"), list):
        raise bad("нет списка листов")
    seen = set()
    for s in plan["sheets"]:
        name = s.get("name") if isinstance(s, dict) else None
        if not isinstance(name, str):
            raise bad("у листа нет имени")
        if name not in names:
            raise bad("в ней есть лист «%s», которого нет в файле" % name)
        if name in seen:
            raise bad("лист «%s» описан дважды" % name)
        seen.add(name)
        try:
            _check_sheet_plan(s)
        except ValueError as e:
            raise bad("на листе «%s» %s" % (name, e)) from None


class _Styles:
    """Таблица стилей: прежние записи как байты и новые записи в конце разделов."""

    LISTS = ("numFmts", "fonts", "fills", "borders", "cellXfs")
    ORDER = ("numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs",
             "tableStyles", "colors", "extLst")
    ITEM = {"numFmts": "numFmt", "fonts": "font", "fills": "fill", "borders": "border", "cellXfs": "xf"}

    def __init__(self, data):
        self.data = data
        ts = list(tags(data))
        self.root = ts[0]
        self.p = _prefix(data, self.root)
        self.sections, self.items, self.inner = {}, {}, {}
        self.indexed = list(INDEXED)
        cur = None
        n_rgb = 0
        for t in ts[1:]:
            if t.depth == 1:
                cur = t.name
                self.sections.setdefault(cur, t)
                self.items.setdefault(cur, [])
            elif t.depth == 2 and cur:
                self.items[cur].append(t)
                self.inner[t.start] = []
            elif t.depth >= 3 and cur and self.items[cur]:
                self.inner[self.items[cur][-1].start].append(t)
            if t.name == "rgbColor" and cur == "colors":
                if n_rgb < len(self.indexed) and _RGB.match(t.attrs.get("rgb", "")):
                    self.indexed[n_rgb] = t.attrs["rgb"][-6:]
                n_rgb += 1
        self.new = {k: [] for k in self.LISTS}
        self.known = {}
        self.fmt_ids = {int(t.attrs.get("numFmtId", "0")) for t in self.items.get("numFmts", [])}

    def count(self, section):
        return len(self.items.get(section, [])) + len(self.new.get(section, []))

    def item(self, section, i):
        items = self.items.get(section, [])
        return items[i] if 0 <= i < len(items) else None

    def kids(self, t):
        return self.inner.get(t.start, []) if t is not None else []

    def add(self, section, xml):
        """Номер записи с таким содержимым: прежний, если такую уже добавили, иначе новый."""
        key = (section, xml)
        if key not in self.known:
            self.known[key] = self.count(section)
            self.new[section].append(xml)
        return self.known[key]

    def number_format(self, decimals):
        if decimals in BUILTIN_NUMBER:
            return BUILTIN_NUMBER[decimals]
        code = "#,##0." + "0" * decimals
        for t in self.items.get("numFmts", []):
            if t.attrs.get("formatCode") == code:
                return int(t.attrs["numFmtId"])
        key = ("numFmts", code)
        if key not in self.known:
            nid = max(self.fmt_ids | {163}) + 1
            self.fmt_ids.add(nid)
            self.known[key] = nid
            self.new["numFmts"].append(b'<%snumFmt numFmtId="%d" formatCode="%s"/>'
                                       % (self.p, nid, _esc(code).encode()))
        return self.known[key]

    def render(self):
        edits = []
        p = self.p
        for section in self.LISTS:
            new = self.new[section]
            if not new:
                continue
            body = b"".join(new)
            total = self.count(section)
            t = self.sections.get(section)
            if t is None:
                after = self.ORDER[self.ORDER.index(section) + 1:]
                nxt = [self.sections[s].start for s in after if s in self.sections]
                pos = min(nxt) if nxt else self.data.rindex(b"</", self.root.start, self.root.end)
                edits.append((pos, pos, b'<%s%s count="%d">%s</%s%s>' % (p, section.encode(), total, body, p,
                                                                       section.encode())))
                continue
            head_end = start_tag_end(self.data, t.start)
            head = self.data[t.start:head_end]
            if "count" in t.attrs:
                head = _set_attrs(head, {"count": str(total)})
            if head.endswith(b"/>"):
                head = head[:-2].rstrip() + b">"
                edits.append((t.start, t.end, head + body + b"</%s%s>" % (_prefix(self.data, t), section.encode())))
            else:
                edits.append((t.start, head_end, head))
                close = self.data.rindex(b"</", t.start, t.end)
                edits.append((close, close, body))
        return splice(self.data, edits)


class _Look:
    """Новые форматы ячеек по ролям: заголовок, шапка, тело, итог, выделение, светлая ячейка, прочие."""

    def __init__(self, book, styles, style, font, theme):
        self.book, self.st, self.style, self.font = book, styles, style, font
        c = self.c = style["colors"]
        self.theme = theme
        self.body_bg = (c.get("card") or c["page"]).upper()
        self.page = c["page"].upper()
        self.dark = contrast(self.body_bg, WHITE) > contrast(self.body_bg, BLACK)
        self.dark_page = contrast(self.page, WHITE) > contrast(self.page, BLACK)
        self.cache = {}
        self.default_font = self._font_colour_key(0)
        self.coloured_strings = set()
        self.wrap_cache = {}

    # цвета прежних записей

    def hex_of(self, key):
        if not key:
            return None
        d = dict(key)
        base = None
        if "rgb" in d and _RGB.match(d["rgb"]):
            base = "#" + d["rgb"][-6:].upper()
        elif "theme" in d and d["theme"].isdigit():
            i = int(d["theme"])
            base = self.theme[i] if i < len(self.theme) else None
        elif "indexed" in d and d["indexed"].isdigit():
            i = int(d["indexed"])
            base = ("#" + self.st.indexed[i]) if i < len(self.st.indexed) else (BLACK if i == 64 else WHITE)
        if base and "tint" in d:
            try:
                base = _tinted(base, float(d["tint"]))
            except ValueError:
                pass
        return base

    def _font_colour_key(self, font_id):
        t = self.st.item("fonts", font_id)
        for k in self.st.kids(t):
            if k.name == "color":
                return _color(k.attrs)
        return None

    def own_fill(self, xf):
        """Цвет своей заливки ячейки (None — заливки нет или она белая)."""
        f = self.book.fills[xf.fill] if 0 <= xf.fill < len(self.book.fills) else None
        if f is None:
            return None
        if f[0] == "gradient":
            return WHITE
        return self.hex_of(f[1]) or self.hex_of(f[2]) or WHITE

    def own_ink(self, xf):
        """Цвет своего текста (None — не задан: авто, чёрный или как у шрифта по умолчанию)."""
        key = self._font_colour_key(xf.font)
        if _plain_text_colour(key, self.default_font):
            return None, None
        return self.hex_of(key), key

    def wraps(self, s):
        """У прежнего формата включён перенос текста."""
        if s not in self.wrap_cache:
            t = self.st.item("cellXfs", s)
            self.wrap_cache[s] = any(k.name == "alignment" and k.attrs.get("wrapText", "0").lower() in ("1", "true")
                                     for k in self.st.kids(t))
        return self.wrap_cache[s]

    # сборка записей

    def _font(self, base_id, size=None, bold=None, color=None, keep_colour=None):
        t = self.st.item("fonts", base_id)
        props = {k.name: k.attrs for k in self.st.kids(t)}

        def on(name):
            return name in props and props[name].get("val", "1").lower() not in ("0", "false")

        p = self.st.p
        parts = []
        if bold if bold is not None else on("b"):
            parts.append(b"<%sb/>" % p)
        for flag in ("i", "strike"):
            if on(flag):
                parts.append(b"<%s%s/>" % (p, flag.encode()))
        for keep in ("u", "vertAlign"):
            if keep in props and (keep != "u" or props[keep].get("val", "single") != "none"):
                parts.append(b"<%s%s%s/>" % (p, keep.encode(), _attrs_xml(props[keep]).encode()))
        sz = size if size is not None else props.get("sz", {}).get("val", "11")
        parts.append(b'<%ssz val="%s"/>' % (p, str(sz).encode()))
        if color:
            parts.append(b'<%scolor rgb="FF%s"/>' % (p, color.lstrip("#").upper().encode()))
        elif keep_colour:
            parts.append(b"<%scolor%s/>" % (p, _attrs_xml(dict(keep_colour)).encode()))
        parts.append(b'<%sname val="%s"/>' % (p, _esc(self.font).encode()))
        return self.st.add("fonts", b"<%sfont>%s</%sfont>" % (p, b"".join(parts), p))

    def _fill(self, color):
        p = self.st.p
        return self.st.add("fills", b'<%sfill><%spatternFill patternType="solid"><%sfgColor rgb="FF%s"/>'
                                    b'<%sbgColor indexed="64"/></%spatternFill></%sfill>'
                           % (p, p, p, color.lstrip("#").upper().encode(), p, p, p))

    def _line(self):
        p = self.st.p
        return self.st.add("borders", b'<%sborder><%sleft/><%sright/><%stop/><%sbottom style="thin">'
                                      b'<%scolor rgb="FF%s"/></%sbottom><%sdiagonal/></%sborder>'
                           % (p, p, p, p, p, p, self.c["line"].lstrip("#").upper().encode(), p, p, p))

    def _no_border(self):
        p = self.st.p
        return self.st.add("borders", b"<%sborder><%sleft/><%sright/><%stop/><%sbottom/><%sdiagonal/></%sborder>"
                           % (p, p, p, p, p, p, p))

    def _readable(self, bg, preferred=None):
        """Чёрный или белый по контрасту; заданный цвет, если он читается."""
        if preferred:
            return preferred if contrast(preferred, bg) >= MIN_TEXT_CONTRAST else fit_color(preferred, [bg])
        return max((BLACK, WHITE), key=lambda ink: contrast(ink, bg))

    def xf(self, s, role, decimals=None, wrap=False):
        key = (s, role, decimals, wrap)
        if key in self.cache:
            return self.cache[key]
        st = self.st
        base = st.item("cellXfs", s) or st.item("cellXfs", 0)
        old = self.book.xf(s if base is st.item("cellXfs", s) else 0)
        attrs = dict(base.attrs) if base is not None else {"numFmtId": "0", "fontId": "0", "fillId": "0",
                                                           "borderId": "0", "xfId": "0"}
        align = {}
        rest = []
        for k in st.kids(base):
            if k.depth != 3:
                continue
            if k.name == "alignment":
                align = dict(k.attrs)
            else:
                rest.append(st.data[k.start:k.end])
        c = self.c
        fill = font = border = None
        fill_hex, (ink_hex, ink_key) = self.own_fill(old), self.own_ink(old)
        base_role = _base(role)
        if base_role == "title":
            kind = self.style.get("title_style", "plain")
            size, bold = TITLE_SIZE + (SERIF_STEP if kind == "serif" else 0), kind != "serif"
            if kind in ("band", "block"):
                fill, ink = c["band"], c["band_ink"]
            else:
                fill, ink = self.page, c["band"] if kind == "plain" else c["ink"]
            if role != base_role:
                fill, ink = WHITE, DARK_TEXT
            font = self._font(old.font, size, bold, ink)
            fill = self._fill(fill)
            align["vertical"] = "center"
        elif base_role in ("header", "total"):
            light = role != base_role
            font = self._font(old.font, SIZE_BODY, True, DARK_TEXT if light else c["ink"])
            fill = self._fill(WHITE if light else c["tint"][0])
            border = self._no_border()
            align["vertical"] = "center"
            if base_role == "header":
                align["wrapText"] = "1"
        elif role in ("body", "highlight", "light"):
            border = self._line()
            align["vertical"] = "center"
            if role == "light":
                font, fill = self._font(old.font, SIZE_BODY, None, DARK_TEXT), self._fill(WHITE)
            elif role == "highlight" and fill_hex:
                fill = old.fill
                if ink_hex is None:
                    font = self._font(old.font, SIZE_BODY, None, self._readable(fill_hex))
                else:
                    font = self._font(old.font, SIZE_BODY, None, None, ink_key)
            elif role == "highlight" and ink_hex:
                fill = self._fill(self.body_bg)
                if self.dark:
                    font = self._font(old.font, SIZE_BODY, None, self._readable(self.body_bg, ink_hex))
                else:
                    font = self._font(old.font, SIZE_BODY, None, None, ink_key)
            else:
                font, fill = self._font(old.font, SIZE_BODY, None, c["ink"]), self._fill(self.body_bg)
        elif role == "light_out":  # светлая ячейка вне таблиц: свой размер, рамка и выравнивание
            font, fill = self._font(old.font, None, None, DARK_TEXT), self._fill(WHITE)
        else:  # прочие ячейки листа: шрифт стиля, свой размер, фон страницы
            if fill_hex:
                fill = old.fill
                ink = self._readable(fill_hex) if ink_hex is None else None
                font = self._font(old.font, None, None, ink, None if ink else ink_key)
            else:
                fill = self._fill(self.page) if self.page != WHITE else old.fill
                if ink_hex is None:
                    font = self._font(old.font, None, None, c["ink"])
                elif self.dark_page:
                    font = self._font(old.font, None, None, self._readable(self.page, ink_hex))
                else:
                    font = self._font(old.font, None, None, None, ink_key)
        if wrap:
            align["wrapText"] = "1"
        attrs["fontId"], attrs["applyFont"] = str(font), "1"
        attrs["fillId"], attrs["applyFill"] = str(fill), "1"
        if border is not None:
            attrs["borderId"], attrs["applyBorder"] = str(border), "1"
        if decimals is not None and self.book.is_general(s):
            attrs["numFmtId"], attrs["applyNumberFormat"] = str(st.number_format(decimals)), "1"
        if align:
            attrs["applyAlignment"] = "1"
        p = st.p
        kids = (b"<%salignment%s/>" % (p, _attrs_xml(align).encode()) if align else b"") + b"".join(rest)
        xml = b"<%sxf%s%s" % (p, _attrs_xml(attrs).encode(), b">" + kids + b"</%sxf>" % p if kids else b"/>")
        self.cache[key] = st.add("cellXfs", xml)
        return self.cache[key]


def _coloured_strings(pkg):
    """Номера общих строк, в которых у кусков текста свой цвет."""
    part = next((r.target for r in pkg.rels(pkg.workbook_part()) if r.type.endswith("/sharedStrings")), None)
    out = set()
    if not part or part not in pkg.names():
        return out
    n = -1
    for t in tags(pkg.read(part)):
        if t.name == "si" and t.depth == 1:
            n += 1
        elif t.name == "color" and n >= 0:
            out.add(n)
    return out


def _theme_colours(pkg):
    part = next((r.target for r in pkg.rels(pkg.workbook_part()) if r.type.endswith("/theme") and not r.external),
                None)
    out = {}
    if part and part in pkg.names():
        ts = list(tags(pkg.read(part)))
        for i, t in enumerate(ts[:-1]):
            if t.name in SCHEME and t.name not in out:
                k = ts[i + 1]
                val = k.attrs.get("lastClr") if k.name == "sysClr" else k.attrs.get("val")
                if val and _RGB.match(val):
                    out[t.name] = "#" + val[-6:].upper()
    defaults = {"lt1": WHITE, "dk1": BLACK, "lt2": "#E7E6E6", "dk2": "#44546A"}
    return [out.get(n) or defaults.get(n) for n in SCHEME]


def _number_text(cell, book, decimals):
    """Как число выглядит в ячейке: по этой строке считается ширина колонки."""
    v = cell.value
    if decimals is not None and book.is_general(cell.style):
        return "{:,.{}f}".format(v, decimals)
    fid = book.xf(cell.style).numfmt
    code = book.formats.get(fid) or BUILTIN_CODES.get(fid, "General")
    low = re.sub(r'"[^"]*"|\[[^\]]*\]', "", code.split(";")[0]).lower()
    if fid in DATE_IDS or (re.search(r"[dmyhs]", low) and not re.search(r"[0#]", low)):
        return "00.00.0000"
    if "general" in low:
        return ("%d" % v) if v == int(v) and abs(v) < 1e11 else ("%.10g" % v)
    places = min(sum(1 for ch in low.split(".", 1)[1] if ch in "0#?") if "." in low else 0, 10)
    if "%" in low:
        v *= 100
    text = "{:{}.{}f}".format(v, "," if "," in low else "", places)
    extra = len("".join(re.findall(r'"([^"]*)"', code.split(";")[0])))
    return text + "%" * ("%" in low) + "0" * extra


def _cell_text(cell, book, decimals):
    if cell is None or cell.kind is None:
        return ""
    if cell.kind == "num":
        return _number_text(cell, book, decimals)
    if cell.kind == "formula":
        return "{:,.{}f}".format(1234567.0, decimals or 0)
    return str(cell.value or "")


def _table_filters(pkg, part):
    """Диапазоны фильтров таблиц Excel листа: у таблицы с кнопками фильтра есть autoFilter."""
    out = []
    for r in pkg.rels(part):
        if r.type.endswith("/table") and not r.external and r.target in pkg.names():
            f = next((t for t in tags(pkg.read(r.target)) if t.name == "autoFilter" and t.depth == 1), None)
            if f is not None and "ref" in f.attrs:
                out.append(parse_range(f.attrs["ref"]))
    return out


class _SheetLook:
    """Оформление одного листа по его разметке."""

    def __init__(self, book, look, data, plan, filters=()):
        """filters: диапазоны фильтров таблиц Excel на листе; фильтр самого листа найдёт scan."""
        self.book, self.look, self.data = book, look, data
        self.filters = list(filters)
        self.titles = [_rect(r) for r in plan.get("titles", [])]
        self.tables = []
        for t in plan.get("tables", []):
            r1, c1, r2, c2 = _rect(t["ref"])
            nums = {col_number(k): v for k, v in t.get("number_columns", {}).items()}
            self.tables.append(((r1, c1, r2, c2), t.get("header_rows", 0), t.get("total_rows", 0), nums))
        self.highlights = _Area(plan.get("highlights", []))
        self.light = _Area(plan.get("light_cells", []) if look.dark else [])
        self.scan()

    # чтение

    def scan(self):
        data = self.data
        ts = list(tags(data))
        self.rows, self.cols, self.views, self.sheet_data, self.format_pr = [], None, [], None, {}
        self.merges = []
        self.coloured = set()
        row = None
        rnum = col = 0
        i = 0
        while i < len(ts):
            t = ts[i]
            if t.name == "row" and t.depth == 2:
                rnum = int(t.attrs["r"]) if t.attrs.get("r", "").isdigit() else rnum + 1
                col = 0
                row = [t, rnum, []]
                self.rows.append(row)
            elif t.name == "c" and row is not None and t.depth == 3:
                kids, i = _children(ts, i)
                col = parse_cell(t.attrs["r"])[1] if "r" in t.attrs else col + 1
                cell = self.book._cell(data, t, kids)
                if self.look.dark and self._coloured(data, t, kids):
                    self.coloured.add((rnum, col))
                row[2].append((t, col, cell))
                continue
            elif t.depth == 1:
                if t.name == "cols":
                    self.cols = t
                elif t.name == "sheetData":
                    self.sheet_data = t
                elif t.name == "sheetFormatPr":
                    self.format_pr = t.attrs
                elif t.name == "autoFilter" and "ref" in t.attrs:
                    self.filters.append(parse_range(t.attrs["ref"]))
            elif t.name == "sheetView" and t.depth == 2:
                self.views.append(t)
            elif t.name == "mergeCell" and "ref" in t.attrs:
                self.merges.append(parse_range(t.attrs["ref"]))
            i += 1
        self.used_cols = max((c for _, _, cells in self.rows for _, c, _ in cells), default=0)
        self.col_tags = [t for t in ts if self.cols and t.name == "col" and self.cols.start < t.start < self.cols.end]

    def _coloured(self, data, t, kids):
        """В тексте ячейки есть куски своего цвета (на тёмном фоне они могут не читаться)."""
        typ = t.attrs.get("t")
        if typ == "inlineStr":
            return any(k.name == "color" for k in kids)
        if typ == "s":
            v = next((k for k in kids if k.name == "v"), None)
            raw = _inner(data, v).strip() if v is not None else ""
            return raw.isdigit() and int(raw) in self.look.coloured_strings
        return False

    # роли

    def table_at(self, r, c):
        for t in self.tables:
            a, b, cc, d = t[0]
            if a <= r <= cc and b <= c <= d:
                return t
        return None

    def role(self, r, c):
        """(роль, знаков после запятой или None). В тёмном стиле ячейки условного форматирования
        и текст из кусков своего цвета получают светлый фон, но сохраняют вид своей роли."""
        role, dec = self._role(r, c)
        p = (r, c)
        if role != "highlight" and (p in self.light or p in self.coloured):
            role = LIGHT[role]
        return role, dec

    def _role(self, r, c):
        for a, b, cc, d in self.titles:
            if a <= r <= cc and b <= c <= d:
                return "title", None
        t = self.table_at(r, c)
        if t is None:
            return "loose", None
        (r1, _, r2, _), hdr, tot, nums = t
        if r < r1 + hdr:
            return "header", None
        if r > r2 - tot:
            return "total", nums.get(c)
        return ("highlight" if (r, c) in self.highlights else "body"), nums.get(c)

    # ширина и высота

    def default_width(self):
        fp = self.format_pr
        try:
            if "defaultColWidth" in fp:
                return float(fp["defaultColWidth"])
            base = int(float(fp.get("baseColWidth", "8")))
        except ValueError:
            base = 8
        px = math.ceil((base * 7 + 5) / 8) * 8
        return int(px / 7 * 256) / 256

    def col_attrs(self):
        """{номер колонки: атрибуты её записи в cols}."""
        out = {}
        for t in self.col_tags:
            try:
                lo, hi = int(t.attrs["min"]), int(t.attrs["max"])
            except (KeyError, ValueError):
                continue
            attrs = {k: v for k, v in t.attrs.items() if k not in ("min", "max")}
            for i in range(max(lo, 1), min(hi, LAST_COLUMN) + 1):
                out[i] = attrs
        return out

    def run(self):
        book = self.book
        default_w = self.default_width()
        old_cols = self.col_attrs()

        def width_of(c, widths):
            if c in widths:
                return widths[c]
            try:
                return float(old_cols.get(c, {}).get("width", default_w))
            except ValueError:
                return default_w

        hidden_cols = {c for c, a in old_cols.items()
                       if a.get("hidden", "0").lower() in ("1", "true") or width_of(c, {}) < MIN_COL_WIDTH}
        wide = {}
        for m in self.merges:
            if m[3] > m[1]:
                for r in range(m[0], m[2] + 1):
                    for c in range(m[1], m[3] + 1):
                        wide[(r, c)] = m
        roles = []  # по строкам: [(тег, колонка, ячейка, роль, знаки, текст)]
        need = {}
        units = {}

        def measure(text, size, bold, header):
            k = (text, size, bold, header)
            if k not in units:
                units[k] = (_word_need if header else _whole_need)(text, size, bold)
            return units[k]

        def button(r, c):
            """В верхней строке фильтра справа стоит его кнопка: тексту ячейки остаётся меньше места."""
            return FILTER_BUTTON if any(f[0] == r and f[1] <= c <= f[3] for f in self.filters) else 0

        for row_tag, rnum, cells in self.rows:
            line = []
            for t, c, cell in cells:
                role, dec = self.role(rnum, c)
                base = _base(role)
                text = _cell_text(cell, book, dec) if base != "loose" else ""
                line.append((t, c, cell, role, dec, text))
                if base in TABLE_ROLES and text and (rnum, c) not in wide and c not in hidden_cols:
                    bold = base in ("header", "total")
                    by_word = base == "header" or self.look.wraps(self._style_of(t))
                    w = min(measure(text, SIZE_BODY, bold, by_word) + button(rnum, c), MAX_WIDTH)
                    if w > need.get(c, 0):
                        need[c] = w
            roles.append(line)
        widths = {}
        for c, w in need.items():
            if w > width_of(c, {}) + 0.01:
                widths[c] = round(w, 2)  # больше прежней ширины, округление её не уменьшит
        edits = []
        cols_xml = self.cols_xml(old_cols, widths, default_w)
        if cols_xml is not None:
            if self.cols is not None:
                edits.append((self.cols.start, self.cols.end, cols_xml))
            elif self.sheet_data is not None:
                edits.append((self.sheet_data.start, self.sheet_data.start, cols_xml))
        if self.tables or self.titles:
            for v in self.views:
                head_end = start_tag_end(self.data, v.start)
                edits.append((v.start, head_end, _set_attrs(self.data[v.start:head_end], {"showGridLines": "0"})))
        default_h = self.format_pr.get("defaultRowHeight", DEFAULT_HEIGHT)
        try:
            default_h = float(default_h)
        except ValueError:
            default_h = DEFAULT_HEIGHT
        for (row_tag, rnum, cells), line in zip(self.rows, roles):
            edits += self.row_edits(row_tag, rnum, line, widths, width_of, default_h)
        return splice(self.data, edits), widths

    def row_edits(self, row_tag, rnum, line, widths, width_of, default_h):
        look, data = self.look, self.data
        edits = []
        height = 0.0
        p = _prefix(data, row_tag)
        for t, c, cell, role, dec, text in line:
            head_end = start_tag_end(data, t.start)
            old = self._style_of(t)
            wrap = False
            base = _base(role)
            if base in ("body", "highlight", "total") and cell is not None and cell.kind == "text":
                wrap = _whole_need(text, SIZE_BODY, base == "total") > MAX_WIDTH
            s = look.xf(old, role, dec if cell is not None and cell.kind in ("num", "formula") else None, wrap)
            if str(s) != t.attrs.get("s", "0"):
                edits.append((t.start, head_end, _set_attrs(data[t.start:head_end], {"s": str(s)})))
            wraps = wrap or base == "header" or look.wraps(old)
            height = max(height, self._height(rnum, c, role, text, wraps, width_of, widths))
        # пустые ячейки внутри таблицы, только в существующей строке и в пределах её spans
        present = {c for _, c, *_ in line}
        missing = []
        allowed = [(int(a), int(b)) for a, b in SPANS.findall(row_tag.attrs.get("spans", ""))]
        for (r1, c1, r2, c2), *_ in self.tables:
            if r1 <= rnum <= r2:
                for c in range(c1, min(c2, self.used_cols) + 1):  # не дальше заполненных колонок листа
                    if c not in present and (not allowed or any(a <= c <= b for a, b in allowed)):
                        missing.append(c)
        custom = (row_tag.attrs.get("customFormat", "0").lower() in ("1", "true")
                  and row_tag.attrs.get("s", "").isdigit())
        row_s = int(row_tag.attrs["s"]) if custom else 0
        inserts = {}
        for c in sorted(missing):
            role, dec = self.role(rnum, c)
            s = look.xf(row_s, role)
            nxt = next((t for t, cc, *_ in line if cc > c), None)
            pos = nxt.start if nxt is not None else None
            inserts.setdefault(pos, []).append(b'<%sc r="%s%d" s="%d"/>' % (p, col_letters(c).encode(), rnum, s))
            height = max(height, self._height(rnum, c, role, "", False, width_of, widths))
        head_end = start_tag_end(data, row_tag.start)
        head = data[row_tag.start:head_end]
        changes = {}
        if custom:
            changes["s"] = str(look.xf(row_s, "loose"))
        hidden = row_tag.attrs.get("hidden", "0").lower() in ("1", "true")
        try:
            old_h = float(row_tag.attrs.get("ht", default_h))
        except ValueError:
            old_h = default_h
        hidden = hidden or old_h < MIN_ROW_HEIGHT  # высота 0 — тоже скрытая строка
        if height and not hidden and height > old_h + 0.01:
            changes["ht"] = _num(min(height, MAX_ROW_HEIGHT))
            changes["customHeight"] = "1"
        new_head = _set_attrs(head, changes) if changes else head
        tail = inserts.pop(None, [])
        if head.endswith(b"/>"):
            if tail:
                new_head = new_head[:-2].rstrip() + b">" + b"".join(tail) + b"</%srow>" % p
            if new_head != head:
                edits.append((row_tag.start, head_end, new_head))
            return edits
        if new_head != head:
            edits.append((row_tag.start, head_end, new_head))
        for pos, chunk in inserts.items():
            edits.append((pos, pos, b"".join(chunk)))
        if tail:
            close = data.rindex(b"</", row_tag.start, row_tag.end)
            edits.append((close, close, b"".join(tail)))
        return edits

    @staticmethod
    def _style_of(t):
        s = t.attrs.get("s", "0")
        return int(s) if s.isdigit() else 0

    def _height(self, rnum, c, role, text, wrap, width_of, widths):
        role = _base(role)
        if role == "loose":
            return 0.0
        if role == "title":
            kind = self.look.style.get("title_style", "plain")
            size = TITLE_SIZE + (SERIF_STEP if kind == "serif" else 0)
            return _text_height(text or "x", TITLE_LINE, size, kind != "serif")
        m = next((m for m in self.merges if m[0] <= rnum <= m[2] and m[1] <= c <= m[3]), None) \
            if self.merges else None
        if m and m[2] > m[0]:
            return SIZE_BODY * LINE_HEIGHT + ROW_PADDING
        if not wrap or not text:
            return SIZE_BODY * LINE_HEIGHT + ROW_PADDING
        width = sum(width_of(x, widths) for x in range(m[1], m[3] + 1)) if m else width_of(c, widths)
        if any(f[0] == rnum and f[1] <= c <= f[3] for f in self.filters):
            width -= FILTER_BUTTON
        return _text_height(text, width, SIZE_BODY, role in ("header", "total"))

    def cols_xml(self, old_cols, widths, default_w):
        page = self.look.page != WHITE
        if not widths and not page:
            return None
        p = _prefix(self.data, self.sheet_data) if self.sheet_data is not None else b""
        look = self.look
        out = []
        prev, start, last = None, None, None
        upto = LAST_COLUMN if page else max(set(old_cols) | set(widths))
        for i in range(1, upto + 2):
            a = None
            if i <= upto:
                a = old_cols.get(i)
                if i in widths or page:
                    a = dict(a) if a else {"width": _num(default_w)}
                    if i in widths:
                        a["width"] = _num(widths[i])
                        a["customWidth"] = "1"
                    if page:
                        old_s = a.get("style", "0")
                        a["style"] = str(look.xf(int(old_s) if old_s.isdigit() else 0, "loose"))
            if a != prev or (a is not None and i != last + 1):
                if prev is not None:
                    out.append(b"<%scol%s/>" % (p, _attrs_xml({"min": str(start), "max": str(last), **prev}).encode()))
                prev, start = a, i
            last = i
        return b"<%scols>%s</%scols>" % (p, b"".join(out), p)


def apply(source, plan, style, out, target="google", charts=None):
    """Оформленная копия `source` по разметке `plan` и стилю `style` в `out`; фразы для человека.

    Копия пишется во временный файл в системной временной папке, сверяется с исходником (`compare`)
    и только потом переносится на место `out` с правами исходника; прежний файл `out` заменяется.
    При любом расхождении копии нет, а `Unsupported` объясняет причину."""
    src, dst = Path(source), Path(out)
    if dst.resolve() == src.resolve() or (dst.exists() and src.exists() and os.path.samefile(dst, src)):
        raise Unsupported("Копию нельзя записать поверх исходного файла.",
                          "Укажите для оформленной копии другое имя.")
    if not dst.resolve().parent.is_dir():
        raise Unsupported("Папки для копии нет: %s." % dst.parent, "Укажите существующую папку.")
    errors = check_style(style)
    if errors:
        raise Unsupported("Стиль не подходит: " + " ".join(errors), "Выберите другой стиль.")
    _drop_stale(dst.resolve().parent)
    _drop_stale(tempfile.gettempdir())
    _check_size(src)
    pkg = open_package(src)
    sheets = {s.name: s for s in pkg.sheets()}
    _check_plan(plan, set(sheets))
    font, note = resolve_font(style.get("font") or "Inter", target)
    phrases = [note] if note else []
    try:
        book = Book(pkg)
        wb_rels = pkg.rels(pkg.workbook_part())
        styles_part = next((r.target for r in wb_rels if r.type.endswith("/styles") and not r.external), None)
        if not styles_part or styles_part not in pkg.names():
            raise Unsupported("В файле нет таблицы стилей, поэтому его нельзя оформить без риска потерь.",
                              "Откройте файл в Excel или Google Таблицах, сохраните его заново как .xlsx "
                              "и пришлите снова.")
        styles = _Styles(pkg.read(styles_part))
        look = _Look(book, styles, style, font, _theme_colours(pkg))
        if look.dark:
            look.coloured_strings = _coloured_strings(pkg)
        new_charts = None
        if charts:
            data_sheets = [n for n, ref in sheets.items() if ref.part in pkg.names()
                           and "worksheet" in pkg.content_type(ref.part)]
            new_charts = check_charts(charts, data_sheets, lambda name: book.sheet(sheets[name].part)[0])
        n_charts, n_chartex = 0, 0
        for name in pkg.names():
            kind = pkg.content_type(name)
            if "drawingml.chart+xml" in kind:
                old = pkg.read(name)
                new = recolor_chart(old, style["colors"]["chart"], look.body_bg)
                if new != old:
                    pkg.replace(name, new)
                    n_charts += 1
            elif "chartex" in kind.lower():
                n_chartex += 1
        n_tables = 0
        for s in plan["sheets"]:
            ref = sheets[s["name"]]
            if not ref.part or ref.part not in pkg.names() or "worksheet" not in pkg.content_type(ref.part):
                continue
            sheet = _SheetLook(book, look, pkg.read(ref.part), s, _table_filters(pkg, ref.part))
            data, _ = sheet.run()
            pkg.replace(ref.part, data)
            n_tables += len(sheet.tables)
        added, chart_sheet = set(), None
        if new_charts:
            chart_sheet, added = add_charts_sheet(
                pkg, book, new_charts, style, target, lambda: look.xf(0, "title"),
                lambda: look.xf(0, "loose") if look.page != WHITE else None)
        pkg.replace(styles_part, styles.render())
    except Unsupported:
        raise
    except expat.ExpatError:
        raise Unsupported("Файл повреждён: его не получается разобрать как таблицу Excel.",
                          DAMAGED_ADVICE) from None
    except Exception:  # копии нет, исходник не тронут: о сбое честно, без «файл повреждён»
        raise Unsupported("Не получилось оформить копию, исходный файл не изменён.",
                          "Пришлите этот ответ и файл автору навыка.") from None
    mode = stat.S_IMODE(os.stat(src).st_mode)
    fd, tmp = tempfile.mkstemp(prefix=TEMP_PREFIX, suffix=".xlsx")
    os.close(fd)
    try:
        pkg.save(tmp)
        problems = compare(src, tmp, added)
        if problems:
            shown = " ".join(problems[:5]) + (" …и ещё %d." % (len(problems) - 5) if len(problems) > 5 else "")
            raise Unsupported("Оформленная копия не совпала с исходником, поэтому копии нет. " + shown,
                              "Исходный файл не изменён. Пришлите этот ответ автору навыка.")
        _move(tmp, dst, mode)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)
    phrases.append("Оформлено: листов %d, таблиц %d. Копия сверена с исходником: значения, формулы, "
                   "листы и скрытое те же." % (len(plan["sheets"]), n_tables))
    if n_charts:
        phrases.append("Диаграммы в файле перекрашены в цвета стиля: %d, данные и подписи у них прежние." % n_charts)
    if n_chartex:
        phrases.append("Диаграммы нового вида (%d) оставлены в прежних цветах: их цвета так поменять нельзя, "
                       "при желании перекрасьте их вручную." % n_chartex)
    if chart_sheet:
        phrases.append("Новые диаграммы (%d) стоят на последнем листе «%s», остальные листы на прежних местах."
                       % (len(new_charts), chart_sheet))
    return phrases


# --- команды ---

def _cmd_inspect(args):
    src, out = Path(args.source), Path(args.out)
    if out.resolve() == src.resolve() or (out.exists() and src.exists() and os.path.samefile(out, src)):
        raise Unsupported("Разметку нельзя записать поверх исходного файла.",
                          "Укажите для разметки другое имя, например plan.json.")
    plan = inspect(src)
    out.write_text(json.dumps(plan, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    n = sum(len(s["tables"]) for s in plan["sheets"])
    print("Разметка готова: %s (листов %d, таблиц %d)." % (out, len(plan["sheets"]), n))
    for s in plan["sheets"]:
        for note in s["notes"]:
            print("%s: %s" % (s["name"], note))
    return 0


def _read_json(path, what):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except (OSError, UnicodeDecodeError, ValueError):
        raise Unsupported("Не получается прочитать %s: %s." % (what, path),
                          "Проверьте, что файл на месте и не повреждён.") from None


def _cmd_apply(args):
    if args.style_file:
        try:
            style = load_style(args.style_file)
        except StyleError as e:
            ready = list(load_themes()["themes"])
            raise Unsupported(str(e), "Сохраните стиль заново или выберите один из %d готовых: %s."
                              % (len(ready), ", ".join(ready))) from None
    else:
        themes = load_themes()["themes"]
        if args.style not in themes:
            raise Unsupported("Стиля «%s» нет." % args.style, "Доступны: %s." % ", ".join(themes))
        style = themes[args.style]
    plan = _read_json(args.plan, "разметку")
    charts = _read_json(args.charts, "описание диаграмм") if args.charts else None
    for phrase in apply(args.source, plan, style, args.out, args.target, charts):
        print(phrase)
    print("Копия готова: %s" % args.out)
    return 0


def _apply_args(p):
    p.add_argument("source")
    p.add_argument("--plan", required=True)
    which = p.add_mutually_exclusive_group(required=True)
    which.add_argument("--style")
    which.add_argument("--style-file")
    p.add_argument("--target", choices=("google", "excel"), default="google")
    p.add_argument("--charts")
    p.add_argument("-o", "--out", required=True)


COMMANDS = {
    "inspect": ("разметка готовой таблицы для проверки перед оформлением", _cmd_inspect,
                lambda p: (p.add_argument("source"), p.add_argument("-o", "--out", required=True))),
    "apply": ("оформленная копия по разметке и стилю, сверенная с исходником", _cmd_apply, _apply_args),
}


def main(argv=None):
    parser = argparse.ArgumentParser(description="Оформление готовой таблицы .xlsx: разметка и копия.")
    sub = parser.add_subparsers(dest="command", required=True)
    for name, (help_text, run, add_args) in COMMANDS.items():
        p = sub.add_parser(name, help=help_text)
        add_args(p)
        p.set_defaults(run=run)
    args = parser.parse_args(argv)
    try:
        return args.run(args)
    except Unsupported as e:
        print(e.reason)
        print(e.advice)
        return 2


if __name__ == "__main__":
    sys.exit(main())
