"""Собирает стильную таблицу .xlsx из JSON-описания. Только openpyxl и стандартная библиотека.

Запуск: python build_sheet.py spec.json -o out.xlsx
"""
from __future__ import annotations

import argparse
import json
import math
import re
import sys
import unicodedata
from datetime import date, datetime
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.chart import AreaChart, BarChart, DoughnutChart, LineChart, Reference, Series
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.legend import LegendEntry
from openpyxl.chart.marker import DataPoint, Marker
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.drawing.text import CharacterProperties, Font as DrawingFont, Paragraph, ParagraphProperties
from openpyxl.xml.functions import Element
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.merge import MergedCellRange
from openpyxl.worksheet.properties import PageSetupProperties

sys.path.insert(0, str(Path(__file__).resolve().parent))
from sheet_style import MIN_TEXT_CONTRAST, StyleError, contrast, load_style, resolve_font  # noqa: E402

THEMES_PATH = Path(__file__).resolve().parent.parent / "references" / "themes.json"

TARGETS = ("google", "excel")
LANGS = ("ru", "en")
FORMATS = ("text", "int", "money", "percent", "date", "delta", "status")
CHARTS = ("bar", "line", "doughnut")
FONT = "Inter"  # шрифт, если в стиле он не назван
CUSTOM_STYLE = "custom"  # имя своего стиля из --style-file
BLOCK_TYPES = ("kpi", "row", "chart", "table", "progress")
KPI_FUNCS = {"total": 1, "avg": 1, "count": 1, "ratio": 2}
SHEETS = ("data",)
MAX_LIST_LENGTH = 255  # предел Excel для списка, записанного прямо в проверку данных
GRID_COLS = 12
HALF = GRID_COLS // 2
NUMERIC_FORMATS = ("int", "money", "percent", "delta")
TEXT_RESULT_FORMATS = ("text", "date", "status")  # у таких формул нет осмысленного итога
# Приоритет двухместных операторов формулы: чем больше, тем раньше выполняется.
BINARY_LEVELS = {"=": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "<>": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}
ARITHMETIC_OPERATORS = ("+", "-", "*", "/", "^")
NUMERIC_FUNCS = ("ABS", "ROUND", "MIN", "MAX", "SUM", "AVERAGE")  # считают только числа, в отличие от IF и IFERROR
MAX_DECIMALS = 4
KEY_FORBIDDEN = re.compile(r"[\s.,(){}]")

_CALL = re.compile(r"^=\s*([A-Za-z_]+)\s*\((.*)\)\s*$")
_REF = re.compile(r"^\s*([^.\s,()]+)\.([^.\s,()]+)\s*$")
_FORMULA_KEY = re.compile(r"\{([^{}]*)\}")
_FORMULA_STRING = re.compile(r'"[^"]*"')
_FORMULA_TOKEN = re.compile(
    r'\s*(?:(?P<ref>\{[^{}]*\})|(?P<str>"(?:[^"]|"")*")|(?P<num>\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)'
    r'|(?P<name>[^\W\d]\w*)|(?P<op><=|>=|<>|[-+*/^&=<>])|(?P<punct>[(),;%]))')
# Функции формул колонок: наименьшее и наибольшее число аргументов.
FORMULA_FUNCS = {"IF": (2, 3), "IFERROR": (2, 2), "ABS": (1, 1), "ROUND": (2, 2),
                 "MIN": (1, 255), "MAX": (1, 255), "SUM": (1, 255), "AVERAGE": (1, 255)}
FORMULA_CONSTANTS = ("TRUE", "FALSE")


class SpecError(ValueError):
    """Описание таблицы не прошло проверку. В errors лежит список ошибок, в тексте они по одной на строку."""

    def __init__(self, errors):
        self.errors = [errors] if isinstance(errors, str) else list(errors)
        super().__init__("\n".join(self.errors))


def load_themes(path=None):
    path = Path(path) if path else THEMES_PATH
    return json.loads(path.read_text(encoding="utf-8"))


def _is_num(v):
    """Настоящее конечное число: NaN и бесконечность из JSON сюда не проходят."""
    return isinstance(v, (int, float)) and not isinstance(v, bool) and -1e308 < v < 1e308


def _not_finite(v):
    """NaN и бесконечность из JSON: в таблице это пустая ячейка."""
    return isinstance(v, float) and not math.isfinite(v)


def _opts(values):
    return ", ".join(values)


def _collect_tables(blocks, tables, errors, where="blocks"):
    """Собирает таблицы (в том числе внутри row) в tables: id -> block. Дубли id попадают в errors."""
    if not isinstance(blocks, list):
        return
    for b in blocks:
        if not isinstance(b, dict):
            continue
        if b.get("type") == "row":
            _collect_tables(b.get("blocks"), tables, errors)
        elif b.get("type") == "table":
            tid = b.get("id")
            if not isinstance(tid, str) or not tid:
                continue
            if tid in tables:
                errors.append(f"Таблица «{tid}»: id повторяется, у каждой таблицы он должен быть уникальным.")
            else:
                tables[tid] = b


def _columns(table):
    """Словарь key -> column для корректных колонок таблицы."""
    out = {}
    cols = table.get("columns")
    if isinstance(cols, list):
        for c in cols:
            if isinstance(c, dict) and isinstance(c.get("key"), str):
                out.setdefault(c["key"], c)
    return out


def _check_ref(tables, tid, col, label, errors):
    """Проверяет пару таблица.колонка; возвращает колонку или None."""
    if tid not in tables:
        errors.append(f"{label}: таблицы «{tid}» нет. Доступны: {_opts(tables) or 'нет таблиц'}.")
        return None
    cols = _columns(tables[tid])
    if col not in cols:
        errors.append(f"{label}: в таблице «{tid}» нет колонки «{col}». Доступны: {_opts(cols) or 'нет колонок'}.")
        return None
    return cols[col]


def _formula_text(formula):
    """Формула без пробелов по краям и без начального знака равенства."""
    text = formula.strip()
    return text[1:] if text.startswith("=") else text


def _formula_tokens(text):
    """Части формулы: (вид, текст). Нераспознанный знак идёт как ("bad", знак) и завершает список."""
    tokens, pos, end = [], 0, len(text.rstrip())
    while pos < end:
        m = _FORMULA_TOKEN.match(text, pos)
        if not m:
            tokens.append(("bad", text[pos:].lstrip()[:1]))
            break
        tokens.append((m.lastgroup, m.group(m.lastgroup)))
        pos = m.end()
    return tokens


def _function_problem(name):
    if not name.isascii():
        return f"название функции «{name}» написано не латиницей. Разрешены: {_opts(FORMULA_FUNCS)}."
    if name not in FORMULA_FUNCS:
        return f"функция «{name}» не поддерживается. Разрешены: {_opts(FORMULA_FUNCS)}, заглавными буквами."
    return None


def _formula_syntax_problem(formula):
    """Разбирает формулу со сбалансированными скобками; возвращает текст первой ошибки или None."""
    tokens = _formula_tokens(_formula_text(formula))
    missing = "между значениями нет оператора."
    stack, function, need_value, previous = [], None, True, None  # stack: [функция или None, аргументов]
    for i, (kind, tok) in enumerate(tokens):
        following = tokens[i + 1][1] if i + 1 < len(tokens) else None
        if kind == "bad":
            return f"недопустимый знак «{tok}». Ссылайтесь на колонки только через {{ключ}}."
        if kind == "str" and _FORMULA_KEY.search(tok):
            return "ссылка на колонку стоит внутри строки в кавычках и не будет подставлена."
        if tok == ";" and kind == "punct":
            return "знак «;» не допускается, аргументы функций разделяются запятой."
        if kind == "name" and following == "(":
            problem = _function_problem(tok)
            if problem:
                return problem
            if not need_value:
                return missing
            function = tok
        elif kind in ("ref", "num", "str", "name"):
            if kind == "name" and tok not in FORMULA_CONSTANTS:
                return f"неизвестное имя «{tok}». Колонки указываются как {{ключ}}, функции со скобками."
            if not need_value:
                return missing
            need_value = False
        elif tok == "(":
            if not need_value:
                return missing
            stack.append([function, 1])
            function = None
        elif tok == ")":
            if need_value:
                return ("после запятой нет значения." if previous == "," else "пустые скобки."
                        if previous == "(" else "перед закрывающей скобкой стоит оператор.")
            name, count = stack.pop()
            low, high = FORMULA_FUNCS.get(name, (1, 1))
            if name and not low <= count <= high:
                wanted = str(low) if low == high else f"от {low} до {high}"
                return f"функция {name} принимает аргументов: {wanted}, передано {count}."
        elif tok == ",":
            if not stack or stack[-1][0] is None:
                return "запятая стоит вне функции."
            if need_value:
                return "перед запятой нет значения."
            stack[-1][1] += 1
            need_value = True
        elif tok == "%":
            if need_value:
                return "знак % стоит не после значения."
        elif not need_value:
            need_value = True
        elif tok != "-":
            return f"формула начинается с оператора «{tok}»." if i == 0 else "два оператора подряд."
        previous = tok
    return "формула заканчивается оператором." if tokens and need_value else None


def _gives_text(column):
    """Колонка с формулой, результат которой считается текстом: складывать и суммировать его нельзя."""
    return "formula" in column and column.get("format", "text") in TEXT_RESULT_FORMATS


def _text_problem(key, column):
    return (f"колонка «{key}» с форматом «{column.get('format', 'text')}» считается как текст, вычисления с ней "
            f"дадут ошибку. Поставьте ей числовой формат ({_opts(NUMERIC_FORMATS)}) или уберите её из расчёта.")


def _counted_refs(formula):
    """Колонки, значение которых доходит до арифметики или числовой функции. Формула уже проверена на синтаксис.

    Разбор идёт по выражению: каждая часть возвращает колонки, чьё значение может стать её результатом.
    Скобки и ветки IF их пропускают, сравнение даёт новое значение и обрывает цепочку.
    """
    tokens = _formula_tokens(_formula_text(formula))
    counted, pos = [], 0

    def current():
        return tokens[pos][1] if pos < len(tokens) else None

    def binary(level=1):
        nonlocal pos
        left = unary()
        while BINARY_LEVELS.get(current(), 0) >= level:
            op = current()
            pos += 1
            right = binary(BINARY_LEVELS[op] + 1)
            if op in ARITHMETIC_OPERATORS:
                counted.extend(left + right)
            left = left + right if op == "&" else []
        return left

    def unary():
        nonlocal pos
        if current() == "-":
            pos += 1
            counted.extend(unary())
            return []
        value = primary()
        while current() == "%":
            pos += 1
            counted.extend(value)
            value = []
        return value

    def call(name):
        nonlocal pos
        args = [binary()]
        while current() == ",":
            pos += 1
            args.append(binary())
        pos += 1  # закрывающая скобка
        if name in NUMERIC_FUNCS:
            counted.extend(ref for arg in args for ref in arg)
            return []
        return [ref for arg in (args[1:] if name == "IF" else args) for ref in arg]  # условие IF не результат

    def primary():
        nonlocal pos
        kind, tok = tokens[pos]
        pos += 1
        if kind == "ref":
            return [tok[1:-1]]
        if tok == "(":
            value = binary()
            pos += 1  # закрывающая скобка
            return value
        if kind == "name" and current() == "(":
            pos += 1
            return call(tok)
        return []

    binary()
    return counted


def _check_formula(formula, key, columns, label, errors):
    """Проверяет формулу колонки: ссылки, их формат, скобки, кавычки и синтаксис."""
    where = f"{label}, колонка «{key}»: в формуле «{formula}»"
    refs = _FORMULA_KEY.findall(formula)
    if not refs:
        errors.append(f"{where} нет ни одной ссылки на колонку. Пример: {{plan}}-{{fact}}.")
    for ref in refs:
        if ref == key:
            errors.append(f"{where} колонка ссылается на саму себя.")
        elif ref not in columns:
            errors.append(f"{where} нет колонки «{ref}». Доступны: {_opts(columns)}.")
        elif "formula" not in columns[ref] and columns[ref].get("format", "text") not in NUMERIC_FORMATS:
            errors.append(f"{where} колонка «{ref}» имеет формат «{columns[ref].get('format', 'text')}». "
                          f"Ссылаться можно только на числовые колонки ({_opts(NUMERIC_FORMATS)}) и колонки с формулой.")
    broken = False
    rest = _FORMULA_KEY.sub("", formula)
    if rest.count('"') % 2:
        errors.append(f"{where} незакрытая кавычка.")
        broken = True
    code = _FORMULA_STRING.sub("", rest)
    if "{" in code or "}" in code:
        errors.append(f"{where} непарная фигурная скобка.")
        broken = True
    depth = 0
    for ch in code:
        depth += (ch == "(") - (ch == ")")
        if depth < 0:
            errors.append(f"{where} лишняя закрывающая скобка.")
            return
    if depth:
        errors.append(f"{where} незакрытая скобка.")
    elif not broken:
        problem = _formula_syntax_problem(formula)
        if problem:
            errors.append(f"{where} {problem}")
            return
        for ref in dict.fromkeys(_counted_refs(formula)):
            if ref in columns and ref != key and _gives_text(columns[ref]):
                errors.append(f"{where} {_text_problem(ref, columns[ref])}")


def _check_formula_cycles(cols, label, errors):
    """Колонки с формулами не должны ссылаться друг на друга по кругу."""
    deps = {c["key"]: set(_FORMULA_KEY.findall(c["formula"])) - {c["key"]}
            for c in cols if isinstance(c.get("formula"), str)}
    done, active = set(), set()

    def visit(key):
        if key in active:
            return True
        if key in done or key not in deps:
            return False
        active.add(key)
        looped = any(visit(d) for d in deps[key])
        active.discard(key)
        done.add(key)
        return looped

    looped = sorted(k for k in deps if visit(k))
    if looped:
        errors.append(f"{label}: формулы колонок ссылаются друг на друга по кругу (цикл): {_opts(looped)}.")


def _check_cell(value, col, n, label, errors):
    """Значение строки таблицы: число в числовой колонке. Статус вне списка допустим."""
    fmt, key = col.get("format"), col["key"]
    if fmt in NUMERIC_FORMATS and value is not None and not _not_finite(value) and not _is_num(value):
        errors.append(f"{label}, строка {n}, колонка «{key}»: нужно число или null, сейчас «{value}».")


def _check_options(options, label, key, errors):
    """Список статусов записывается прямо в проверку данных, а такой список живёт недолго."""
    where = f"{label}, колонка «{key}»"
    seen = set()
    for x in options:
        name = x.strip().casefold()
        if not name:
            errors.append(f"{where}: вариант статуса пустой или из одних пробелов.")
        elif name in seen:
            errors.append(f"{where}: вариант «{x}» повторяется (регистр и пробелы по краям не учитываются).")
        seen.add(name)
        if any(ch in x for ch in ',"\n\r'):
            errors.append(f"{where}: вариант «{x}» содержит запятую, кавычку или перенос строки. "
                          f"Такой список не переживёт импорт в Excel и Google Таблицы, уберите эти знаки.")
    total = len(",".join(options))
    if total > MAX_LIST_LENGTH:
        errors.append(f"{where}: варианты вместе занимают {total} знаков, а в выпадающий список помещается "
                      f"не больше {MAX_LIST_LENGTH}. Сократите варианты.")


def _check_decimals(owner, label, errors):
    """decimals у колонки или плашки: целое число знаков, только для числовых форматов."""
    if "decimals" not in owner:
        return
    value, fmt = owner["decimals"], owner.get("format", "text")
    if not isinstance(value, int) or isinstance(value, bool) or not 0 <= value <= MAX_DECIMALS:
        errors.append(f"{label}: decimals должен быть целым числом от 0 до {MAX_DECIMALS}, сейчас «{value}».")
    if fmt not in NUMERIC_FORMATS:
        errors.append(f"{label}: decimals работает только с форматами {_opts(NUMERIC_FORMATS)}, сейчас формат «{fmt}».")


def _check_table(b, tables, errors):
    tid = b.get("id")
    if not isinstance(tid, str) or not tid:
        errors.append("Таблица: нужен id, непустая строка.")
        tid = "?"
    label = f"Таблица «{tid}»"
    if "title" in b and not isinstance(b["title"], str):
        errors.append(f"{label}: title должен быть строкой.")
    if "total" in b and not isinstance(b["total"], bool):
        errors.append(f"{label}: total должен быть true или false.")
    if "filter" in b and not isinstance(b["filter"], bool):
        errors.append(f"{label}: filter должен быть true или false.")
    if "sheet" in b and b["sheet"] not in SHEETS:
        errors.append(f"{label}: sheet «{b['sheet']}» не поддерживается. Допустимо: {_opts(SHEETS)}.")
    cols = b.get("columns")
    if not isinstance(cols, list) or not cols:
        errors.append(f"{label}: columns должен быть непустым списком колонок.")
        cols = []
    if len(cols) > GRID_COLS:
        errors.append(f"{label}: колонок {len(cols)}, а на лист помещается не больше {GRID_COLS}.")
    keys, valid_cols = [], []
    for i, c in enumerate(cols, 1):
        if not isinstance(c, dict):
            errors.append(f"{label}: колонка {i} должна быть объектом.")
            continue
        key = c.get("key")
        if not isinstance(key, str) or not key:
            errors.append(f"{label}: у колонки {i} нужен key, непустая строка.")
            continue
        if key in keys:
            errors.append(f"{label}: ключ колонки «{key}» повторяется.")
        if KEY_FORBIDDEN.search(key):
            errors.append(f"{label}: ключ колонки «{key}» содержит пробел, точку, запятую или скобку. "
                          f"Такой ключ нельзя использовать в =total(таблица.колонка).")
        keys.append(key)
        valid_cols.append(c)
        if "title" in c and not isinstance(c["title"], str):
            errors.append(f"{label}, колонка «{key}»: title должен быть строкой.")
        if "total" in c and not isinstance(c["total"], bool):
            errors.append(f"{label}, колонка «{key}»: total должен быть true или false.")
        fmt = c.get("format", "text")
        if fmt not in FORMATS:
            errors.append(f"{label}, колонка «{key}»: формат «{fmt}» не поддерживается. Допустимо: {_opts(FORMATS)}.")
        _check_decimals(c, f"{label}, колонка «{key}»", errors)
        if "formula" in c:
            if "format" not in c:
                errors.append(f"{label}, колонка «{key}»: у колонки с formula нужен format (например money, "
                              f"percent, delta или text), иначе итог и вид числа пропадут.")
            f = c["formula"]
            if not isinstance(f, str):
                errors.append(f"{label}, колонка «{key}»: formula должна быть строкой.")
            else:
                _check_formula(f, key, _columns(b), label, errors)
        if fmt == "status":
            o = c.get("options")
            if not isinstance(o, list) or not o or not all(isinstance(x, str) for x in o):
                errors.append(f"{label}, колонка «{key}»: для status нужен options, непустой список строк.")
            else:
                _check_options(o, label, key, errors)
    _check_formula_cycles(valid_cols, label, errors)
    rows = b.get("rows")
    if not isinstance(rows, list):
        errors.append(f"{label}: rows должен быть списком строк.")
        return
    value_cols = [c for c in valid_cols if "formula" not in c]
    if len(valid_cols) != len(cols):
        return  # структура колонок сломана, длину строк не сверяем
    for n, row in enumerate(rows, 1):
        if not isinstance(row, list):
            errors.append(f"{label}, строка {n}: должна быть списком значений.")
            continue
        if len(row) != len(value_cols):
            errors.append(f"{label}, строка {n}: {len(row)} значений, а колонок без формулы {len(value_cols)} "
                          f"({_opts(c['key'] for c in value_cols) or 'нет'}).")
            continue
        for c, v in zip(value_cols, row):
            _check_cell(v, c, n, label, errors)


def _check_kpi(b, tables, errors):
    items = b.get("items")
    if not isinstance(items, list) or not items:
        errors.append("Плашки (kpi): items должен быть непустым списком.")
        return
    if len(items) > GRID_COLS:
        errors.append(f"Плашки (kpi): их {len(items)}, а в одном блоке можно не больше {GRID_COLS}.")
    for i, it in enumerate(items, 1):
        if not isinstance(it, dict):
            errors.append(f"Плашка {i}: должна быть объектом.")
            continue
        name = it.get("label") if isinstance(it.get("label"), str) else f"№{i}"
        label = f"Плашка «{name}»"
        if not isinstance(it.get("label"), str):
            errors.append(f"Плашка {i}: нужен label, строка.")
        fmt = it.get("format", "text")
        if fmt not in FORMATS:
            errors.append(f"{label}: формат «{fmt}» не поддерживается. Допустимо: {_opts(FORMATS)}.")
        _check_decimals(it, label, errors)
        v = it.get("value")
        if _is_num(v):
            continue
        if not isinstance(v, str):
            errors.append(f"{label}: value должно быть числом или формулой вида =total(таблица.колонка).")
            continue
        m = _CALL.match(v)
        if not m:
            errors.append(f"{label}: значение «{v}» не формула. Допустимо: число или "
                          f"=total(t.c), =avg(t.c), =count(t.c), =ratio(t.a,t.b).")
            continue
        fn, args = m.group(1), [a for a in m.group(2).split(",")]
        if fn not in KPI_FUNCS:
            errors.append(f"{label}: функции «{fn}» нет. Допустимо: {_opts(KPI_FUNCS)}.")
            continue
        if len(args) != KPI_FUNCS[fn]:
            errors.append(f"{label}: {fn} принимает аргументов: {KPI_FUNCS[fn]}, передано {len(args)}.")
            continue
        for a in args:
            r = _REF.match(a)
            if not r:
                errors.append(f"{label}: аргумент «{a.strip()}» должен быть вида таблица.колонка.")
                continue
            col = _check_ref(tables, r.group(1), r.group(2), label, errors)
            if col is not None and fn != "count" and _gives_text(col):
                errors.append(f"{label}: {_text_problem(r.group(2), col)}")


def _check_chart(b, tables, errors):
    tid = b.get("table")
    label = f"График «{b['title']}»" if isinstance(b.get("title"), str) else "График"
    if "title" in b and not isinstance(b["title"], str):
        errors.append(f"{label}: title должен быть строкой.")
    if b.get("chart") not in CHARTS:
        errors.append(f"{label}: вид «{b.get('chart')}» не поддерживается. Допустимо: {_opts(CHARTS)}.")
    if not isinstance(tid, str):
        errors.append(f"{label}: нужно поле table, id таблицы.")
        return
    if tid not in tables:
        errors.append(f"{label}: таблицы «{tid}» нет. Доступны: {_opts(tables) or 'нет таблиц'}.")
        return
    x = b.get("x")
    if not isinstance(x, str):
        errors.append(f"{label}: нужно поле x, ключ колонки.")
    else:
        _check_ref(tables, tid, x, label + ", ось x", errors)
    y = b.get("y")
    if not isinstance(y, list) or not y or not all(isinstance(k, str) for k in y):
        errors.append(f"{label}: y должен быть непустым списком ключей колонок.")
    else:
        if b.get("chart") == "doughnut" and len(y) != 1:
            errors.append(f"{label}: у кольца (doughnut) в y ровно одна колонка, сейчас {len(y)}.")
        for k in y:
            col = _check_ref(tables, tid, k, label + ", ряд y", errors)
            if col is not None and col.get("format", "text") not in NUMERIC_FORMATS:
                errors.append(f"{label}, ряд y: колонка «{k}» таблицы «{tid}» не числовая. "
                              f"Нужен формат {_opts(NUMERIC_FORMATS)}, в том числе у колонки с формулой.")


def _check_progress(b, tables, errors):
    tid, col, done = b.get("table"), b.get("column"), b.get("done")
    if not isinstance(tid, str) or not isinstance(col, str) or not isinstance(done, str):
        errors.append("Прогресс: нужны поля table, column и done, все строки.")
        return
    label = f"Прогресс «{tid}.{col}»"
    if "title" in b and not isinstance(b["title"], str):
        errors.append(f"{label}: title должен быть строкой.")
    if not done:
        errors.append(f"{label}: done не должен быть пустой строкой.")
    c = _check_ref(tables, tid, col, label, errors)
    if c is None:
        return
    if c.get("format") != "status":
        errors.append(f"{label}: колонка должна иметь формат status, сейчас «{c.get('format', 'text')}».")
        return
    o = c.get("options")
    if isinstance(o, list) and done not in o:
        errors.append(f"{label}: значения «{done}» нет в options. Допустимо: {_opts(str(x) for x in o)}.")


def _block_sheet(block):
    """Лист блока: только таблица может уйти на лист данных."""
    return "data" if block.get("type") == "table" and block.get("sheet") == "data" else "main"


def _check_row_tables(inner, errors):
    """Таблица рядом с другим блоком занимает половину сетки."""
    if len(inner) != 2 or not all(isinstance(x, dict) for x in inner):
        return
    if _block_sheet(inner[0]) != _block_sheet(inner[1]):
        return
    for x in inner:
        cols = x.get("columns")
        if x.get("type") == "table" and isinstance(cols, list) and len(cols) > HALF:
            errors.append(f"Таблица «{x.get('id')}»: в row рядом с другим блоком можно не больше {HALF} колонок, "
                          f"сейчас {len(cols)}.")


def _alone_on_data_sheet(blocks, block):
    """Таблица одна на листе данных: тогда каждая её колонка занимает одну колонку листа."""
    if _block_sheet(block) != "data":
        return False
    count = 0
    for b in blocks:
        inner = b.get("blocks") if isinstance(b, dict) and b.get("type") == "row" else [b]
        count += sum(1 for x in inner or [] if isinstance(x, dict) and _block_sheet(x) == "data")
    return count == 1


def _check_filters(blocks, errors):
    """Кнопка фильтра встаёт в каждую колонку листа, поэтому колонка таблицы с фильтром должна быть одной ячейкой.

    Так бывает у таблицы из GRID_COLS колонок и у таблицы, которая одна на листе данных.
    Фильтр на листе один, и он скрывает строки целиком: рядом с такой таблицей ничего стоять не может.
    """
    filtered = {}
    for b in blocks:
        if not isinstance(b, dict):
            continue
        inner = b.get("blocks") if b.get("type") == "row" else [b]
        if not isinstance(inner, list):
            continue
        inner = [x for x in inner if isinstance(x, dict)]
        for x in inner:
            if x.get("type") != "table" or x.get("filter") is not True:
                continue
            sheet = _block_sheet(x)
            if any(y is not x and _block_sheet(y) == sheet for y in inner):
                errors.append(f"Таблица «{x.get('id')}»: filter нельзя ставить таблице, рядом с которой в row стоит "
                              f"другой блок. Поставь её отдельным блоком.")
            cols = x.get("columns")
            count = len(cols) if isinstance(cols, list) else 0
            if count != GRID_COLS and not _alone_on_data_sheet(blocks, x):
                errors.append(f"Таблица «{x.get('id')}»: filter работает у таблицы из {GRID_COLS} колонок или у таблицы, "
                              f"которая одна стоит на втором листе. Сейчас колонок {count}: добавь ей "
                              f'"sheet": "data" и не клади на этот лист другие таблицы, либо убери filter.')
            filtered.setdefault(sheet, []).append(str(x.get("id")))
    for sheet, ids in filtered.items():
        if len(ids) > 1:
            name = "листе данных" if sheet == "data" else "главном листе"
            errors.append(f"На {name} filter стоит у нескольких таблиц ({_opts(ids)}), а фильтр на листе может быть "
                          f"только один. Оставь его у одной таблицы или перенеси другую на второй лист.")


def _check_block(b, tables, errors, nested=False):
    if not isinstance(b, dict):
        errors.append("Блок должен быть объектом с полем type.")
        return
    t = b.get("type")
    if t not in BLOCK_TYPES:
        errors.append(f"Блок: тип «{t}» не поддерживается. Допустимо: {_opts(BLOCK_TYPES)}.")
    elif t == "row":
        if nested:
            errors.append("row: внутрь row нельзя вкладывать другой row.")
            return
        inner = b.get("blocks")
        if not isinstance(inner, list) or not 1 <= len(inner) <= 2:
            errors.append("row: blocks должен содержать один или два блока.")
            return
        for x in inner:
            _check_block(x, tables, errors, nested=True)
        _check_row_tables(inner, errors)
    elif t == "kpi":
        _check_kpi(b, tables, errors)
    elif t == "table":
        _check_table(b, tables, errors)
    elif t == "chart":
        _check_chart(b, tables, errors)
    elif t == "progress":
        _check_progress(b, tables, errors)


def _leaf_blocks(blocks):
    """Все блоки, включая вложенные в row."""
    for b in blocks if isinstance(blocks, list) else []:
        if isinstance(b, dict) and b.get("type") == "row" and isinstance(b.get("blocks"), list):
            yield from _leaf_blocks(b["blocks"])
        elif isinstance(b, dict):
            yield b


def _check_switches(spec, blocks, errors):
    """charts: false и kpi: false запрещают диаграммы и плашки. Без полей или с true проверки нет."""
    types = {b.get("type") for b in _leaf_blocks(blocks)}
    if spec.get("charts") is False and "chart" in types:
        errors.append("В описании стоит charts: false, а в блоках есть диаграмма. Убери диаграмму или поставь charts: true.")
    if spec.get("kpi") is False and types & {"kpi", "progress"}:
        errors.append("В описании стоит kpi: false, а в блоках есть плашки показателей или прогресс. "
                      "Убери их или поставь kpi: true.")


def validate_spec(spec, themes):
    """Проверяет описание целиком. Возвращает список ошибок на русском, пустой список значит всё верно. Не бросает исключений."""
    errors = []
    try:
        if not isinstance(spec, dict):
            return ["Описание должно быть JSON-объектом с полями style и blocks."]
        ids = list((themes.get("themes") or {}).keys()) if isinstance(themes, dict) else []
        style = spec.get("style")
        if not isinstance(style, str) or style not in ids:
            errors.append(f"Стиль «{style}» не найден. Доступны: {_opts(ids)}.")
        for key in ("title", "subtitle", "currency"):
            if key in spec and spec[key] is not None and not isinstance(spec[key], str):
                errors.append(f"Поле {key} должно быть строкой.")
        if "target" in spec and spec["target"] not in TARGETS:
            errors.append(f"target «{spec['target']}» не поддерживается. Допустимо: {_opts(TARGETS)}.")
        if "lang" in spec and spec["lang"] not in LANGS:
            errors.append(f"lang «{spec['lang']}» не поддерживается. Допустимо: {_opts(LANGS)} (по умолчанию ru).")
        for key in ("demo", "charts", "kpi", "signature"):
            if key in spec and not isinstance(spec[key], bool):
                errors.append(f"Поле {key} должно быть true или false.")
        blocks = spec.get("blocks")
        if not isinstance(blocks, list):
            errors.append("Поле blocks должно быть списком блоков.")
            return errors
        if not blocks:
            errors.append("В blocks нет ни одного блока.")
        tables = {}
        _collect_tables(blocks, tables, errors)
        for b in blocks:
            _check_block(b, tables, errors)
        _check_filters(blocks, errors)
        _check_switches(spec, blocks, errors)
    except Exception as exc:  # защита от непредвиденной формы: ошибка в списке, не трассировка
        errors.append(f"Описание не удалось проверить: {type(exc).__name__}: {exc}.")
    return errors


# --- Сборка: константы ---

FOOTER = "Сделано с Leo Godnik Sheets Skill"
LABELS = {
    "ru": {"main": "Дашборд", "table": "Таблица", "data": "Данные", "demo": "Демонстрационные данные", "total": "Итого", "progress": "Выполнено"},
    "en": {"main": "Dashboard", "table": "Table", "data": "Data", "demo": "Demo data", "total": "Total", "progress": "Done"},
}
DEFAULT_CURRENCY = {"ru": "₽", "en": ""}
SUM_FORMATS = ("int", "money", "delta")

CHART_ROWS = 14  # строки под график вместе с полосой названия
PROGRESS_ROWS = 3
MIN_CONTRAST = MIN_TEXT_CONTRAST  # 4,5:1, как в проверке стиля
BAR_PER_UNIT = 0.6  # знаков полосы на единицу ширины колонки: с запасом, чтобы полоса не обрезалась
BAR_MIN = 10
BAR_FULL, BAR_EMPTY = "█", "░"
DATE_FORMATS = {"ru": "DD.MM.YYYY", "en": "YYYY-MM-DD"}
MIN_DATE_YEAR = 1900  # раньше Excel даты не хранит
_ISO_DATE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")

SIZE_BODY = 10
SIZE_SMALL = 9
SIZE_SECTION = 11
SIZE_KPI = 16
SIZE_TITLE = 22
SIZE_SUBTITLE = 11
GAP_HEIGHT = 8
DEFAULT_ROW_HEIGHT = 15  # высота строки, которой высоту не задавали
FROZEN_MAX_HEIGHT = 330  # выше этого закреплённый верх не оставит на экране ноутбука места для строк таблицы
DATA_TOP_WITH_NOTE = 3  # пометка о демо-данных, отступ, затем первая таблица

# Оценка ширины в единицах колонки Excel (ширина цифры шрифта 11 pt).
# Запас 1.3 рассчитан на широкие шрифты темы: Verdana и Montserrat.
CHAR_UNITS = 1.3
BOLD_UNITS = 1.08
CELL_PADDING = 2.5  # отступ слева и справа внутри ячейки
# Кнопка фильтра справа в ячейке шапки: в Google Таблицах она 20–22 px, в Excel около 17 px.
# Единица ширины колонки около 7 px, так что 3 единицы (~21 px) оставляют место под кнопку.
FILTER_BUTTON = 3
WRAP_SLACK = 1.1  # перенос идёт по словам, строки заполняются не до конца
MIN_GRID_WIDTH = 10
MAX_COL_WIDTH = 255
MAX_ROW_HEIGHT = 409
MAX_CELL_TEXT = 32767  # предел Excel для одной ячейки
LINE_HEIGHT = 1.4  # высота строки текста относительно размера шрифта
ROW_PADDING = 6
LONGEST_WORD = 24  # более длинное слово переносится, а не раздувает колонку
WRAP_WORD = 14  # в колонках разной ширины слово длиннее этого переносится, если на экране нет места
MIN_COL_WIDTH = 6  # самая узкая колонка, когда у колонок своя ширина
CHART_MIN_WIDTH = 40  # уже этого подписи графика не читаются
WIDTH_STEP = 0.5  # точность подбора ширины под длинный текст
SCREEN_UNITS = 170  # ширина листа, которая помещается на экран ноутбука без прокрутки
COMFORT_TEXT = 36  # сколько места просит длинный текст при делении сетки между колонками
BILLIONS_SAMPLE = 1234567890  # запас для значений, которые посчитает только таблица
PERCENT_SAMPLE = 12.345

_SURROGATES = re.compile("[\ud800-\udfff]")
_FILE_FORBIDDEN = set('/\\:*?"<>|')
_FILE_DROP_CATEGORIES = ("Cc", "Cf", "Cs", "Co", "Cn", "So", "Me")
_WINDOWS_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}
MAX_FILENAME = 100
SUFFIX = ".xlsx"


class Formula(str):
    """Строка, которую надо записать как формулу. Обычный str всегда пишется как текст."""


# --- Раскладка: где что лежит ---

@dataclass
class Slot:
    """Место блока в сетке. Задачи с графиками и прогрессом рисуют внутри него."""
    block: dict
    sheet: str  # "main" или "data"
    row: int
    col: int
    span: int
    rows: int
    section: int = 0  # номер цвета раздела


@dataclass
class TableLayout:
    """Где на листе лежат части таблицы."""
    block: dict
    sheet: str
    band_row: int | None
    header_row: int
    first_row: int
    last_row: int  # меньше first_row, если строк нет
    total_row: int | None
    cols: dict  # key -> (колонка, ширина в колонках сетки)

    @property
    def has_rows(self):
        return self.last_row >= self.first_row

    def letter(self, key):
        return get_column_letter(self.cols[key][0])

    def range(self, key, absolute=False):
        c = self.letter(key)
        if absolute:
            return f"${c}${self.first_row}:${c}${self.last_row}"
        return f"{c}{self.first_row}:{c}{self.last_row}"


@dataclass
class TitlePart:
    text: str
    col: int
    span: int
    font: Font
    align: str


@dataclass
class TitleLine:
    parts: list
    fill: str | None = None


@dataclass
class Context:
    """Всё, что нужно при сборке: описание, тема, листы и раскладка."""
    spec: dict
    theme: dict
    wb: Workbook
    labels: dict
    sheets: dict = field(default_factory=dict)
    slots: list = field(default_factory=list)
    tables: dict = field(default_factory=dict)
    title_lines: list = field(default_factory=list)
    gap_rows: list = field(default_factory=list)
    widths: dict = field(default_factory=dict)  # ключ листа -> средняя ширина колонки сетки
    column_widths: dict = field(default_factory=dict)  # ключ листа -> список ширин колонок сетки
    footer_row: int = 0

    @property
    def colors(self):
        return self.theme["colors"]

    @property
    def lang(self):
        return self.spec.get("lang") or "ru"

    @property
    def currency(self):
        value = self.spec.get("currency")
        return DEFAULT_CURRENCY[self.lang] if value is None else _clean(value)

    @property
    def card(self):
        """Цвет карточек в стилях-дашбордах: фон таблиц и графиков. В остальных стилях его нет."""
        return self.colors.get("card")

    def font_name(self):
        """Шрифт файла: тот, что в стиле, а если на платформе его нет, то замена (одна проверка для всех)."""
        return resolve_font(self.theme.get("font") or FONT, self.spec.get("target") or "google")[0]

    def font(self, size=SIZE_BODY, bold=False, color=None, italic=False):
        return Font(name=self.font_name(), size=size, bold=bold, italic=italic,
                    color=_argb(color or self.colors["ink"]))

    def sheet_key(self, ws):
        return next(k for k, v in self.sheets.items() if v is ws)

    def span_width(self, sheet, col, span):
        return sum(self.column_widths[sheet][col - 1:col - 1 + span])


# --- Мелкие помощники ---

def _clean(text):
    """Убирает символы, которые нельзя записать в XML файла."""
    return _SURROGATES.sub("", ILLEGAL_CHARACTERS_RE.sub("", str(text)))


def _argb(color):
    return "FF" + color.lstrip("#").upper()


def _fill(color):
    return PatternFill("solid", fgColor=_argb(color))


def _places(fmt, decimals=None):
    """Сколько знаков после запятой показать: заданное число или обычное для формата."""
    return decimals if decimals is not None else 1 if fmt == "percent" else 0


def _number_format(fmt, currency, lang="ru", decimals=None):
    if fmt == "date":
        return DATE_FORMATS[lang]
    places = _places(fmt, decimals)
    tail = "." + "0" * places if places else ""
    number = "#,##0" + tail
    if fmt == "money":
        if not currency:
            return number
        return number + ' "' + currency.replace('"', '"\\""') + '"'
    if fmt == "int":
        return number
    if fmt == "delta":
        return f"+{number};-{number};0{tail}"
    if fmt == "percent":
        return f"0{tail}%"
    return "General"


def _as_date(value):
    """Строка ГГГГ-ММ-ДД, которая существует в календаре, как дата; всё остальное None."""
    if not isinstance(value, str) or not _ISO_DATE.fullmatch(value):
        return None
    try:
        day = date.fromisoformat(value)
    except ValueError:
        return None
    return datetime(day.year, day.month, day.day) if day.year >= MIN_DATE_YEAR else None


def _sample(fmt):
    return PERCENT_SAMPLE if fmt == "percent" else BILLIONS_SAMPLE


def _number_text(value, fmt, currency, decimals=None):
    """Как число выглядит в ячейке: по этой строке считается ширина."""
    if not _is_num(value):
        value = _sample(fmt)
    places = _places(fmt, decimals)
    if fmt == "percent":
        return f"{value * 100:,.{places}f}%"
    sign = "-" if value < 0 else "+" if fmt == "delta" and value > 0 else ""
    text = f"{sign}{abs(value):,.{places}f}"
    return f"{text} {currency}" if fmt == "money" and currency else text


def _char_count(text):
    wide = sum(1 for ch in text if ord(ch) > 0xFFFF or unicodedata.east_asian_width(ch) in "WF")
    return len(text) + wide


def _units(text, size, bold=False):
    return _char_count(text) * CHAR_UNITS * size / 11 * (BOLD_UNITS if bold else 1)


def _whole_need(text, size, bold=False):
    """Ширина, в которую текст или число входит одной строкой."""
    return _units(text, size, bold) + CELL_PADDING


def _word_need(text, size, bold=False, limit=LONGEST_WORD):
    """Ширина, в которую входит самое длинное слово текста; слово длиннее limit переносится."""
    longest = max(str(text).split() or [""], key=len)
    return _whole_need(longest[:limit], size, bold)


def _line_count(text, width, size, bold):
    room = max(width - CELL_PADDING, 1)
    lines = 0
    for part in text.split("\n"):
        units = _units(part, size, bold)
        lines += 1 if units <= room else math.ceil(units * WRAP_SLACK / room)  # запас нужен только при переносе
    return lines


def _text_height(text, width, size, bold):
    """Высота строки, в которую текст входит при данной ширине."""
    return _line_count(text, width, size, bold) * size * LINE_HEIGHT + ROW_PADDING


def _as_text(value):
    """Текст ячейки для значения, которое не является числом или формулой."""
    return _clean(value if isinstance(value, str) else json.dumps(value, ensure_ascii=False))


def _split_even(total, parts):
    """Делит сетку почти поровну: остаток по одной колонке первым частям."""
    base, rest = divmod(total, parts)
    return [base + (1 if i < rest else 0) for i in range(parts)]


def _table_spans(count, total=GRID_COLS):
    """Колонки таблицы: всем поровну, весь остаток первой."""
    base, rest = divmod(total, count)
    return [base + rest] + [base] * (count - 1)


def _balanced_spans(weights, total=GRID_COLS):
    """Делит сетку по потребности: очередная часть идёт той колонке, которой сейчас теснее всего."""
    spans = [1] * len(weights)
    for _ in range(total - len(weights)):
        tightest = max(range(len(weights)), key=lambda i: (weights[i] / spans[i], -i))
        spans[tightest] += 1
    return spans


def _kpi_lines(items, span):
    """Плашки по строкам: в строке не больше плашек, чем колонок в блоке."""
    return [items[i:i + span] for i in range(0, len(items), span)]


def _value_columns(table):
    return [c for c in table["columns"] if "formula" not in c]


def _row_values(table, row):
    return {c["key"]: None if _not_finite(v) else v for c, v in zip(_value_columns(table), row)}


def _parse_kpi(value):
    """Разбирает =total(t.c) в имя функции и список пар (таблица, колонка)."""
    fn, args = _CALL.match(value).groups()
    return fn, [_REF.match(a).groups() for a in args.split(",")]


def _column_title(col):
    return col.get("title", col["key"])


# --- Раскладка ---

def _row_groups(blocks):
    """Группы блоков, стоящих рядом: (лист, [(блок, колонка, ширина), ...])."""
    for block in blocks:
        inner = block["blocks"] if block["type"] == "row" else [block]
        if len(inner) == 2 and _block_sheet(inner[0]) == _block_sheet(inner[1]):
            yield _block_sheet(inner[0]), [(inner[0], 1, HALF), (inner[1], HALF + 1, HALF)]
        else:
            for b in inner:
                yield _block_sheet(b), [(b, 1, GRID_COLS)]


def _block_rows(block, span, band):
    """Высота блока в строках. band: у таблиц группы есть строка названия."""
    kind = block["type"]
    if kind == "kpi":
        return 2 * len(_kpi_lines(block["items"], span))
    if kind == "table":
        return 1 + band + len(block["rows"]) + bool(block.get("total"))
    return CHART_ROWS if kind == "chart" else PROGRESS_ROWS


def _table_layout(ctx, block, sheet, top, left, span, band):
    """band оставляет строку названия и у таблицы без него, чтобы шапки соседей совпали."""
    band_row = top if block.get("title") else None
    header = top + 1 if band else top
    first, last = header + 1, header + len(block["rows"])
    total = last + 1 if block.get("total") else None
    cols, col = {}, left
    for column, width in zip(block["columns"], _column_spans(ctx, block, span)):
        cols[column["key"]] = (col, width)
        col += width
    return TableLayout(block, sheet, band_row, header, first, last, total, cols)


def _place_blocks(ctx, first_main_row):
    cursor = {"main": first_main_row, "data": DATA_TOP_WITH_NOTE if ctx.spec.get("demo") else 1}
    section = 0
    for sheet, group in _row_groups(ctx.spec["blocks"]):
        top = cursor[sheet]
        block = group[0][0]
        if len(group) == 1 and block.get("filter") is True and _alone_on_data_sheet(ctx.spec["blocks"], block):
            group = [(block, 1, len(block["columns"]))]  # колонка таблицы в одной ячейке: у фильтра по кнопке на колонку
        band = any(b["type"] == "table" and bool(b.get("title")) for b, _, _ in group)
        height = 0
        for block, col, span in group:
            rows = _block_rows(block, span, band)
            ctx.slots.append(Slot(block, sheet, top, col, span, rows, section % 3))
            if block["type"] in ("table", "chart"):
                section += 1
            if block["type"] == "table":
                ctx.tables[block["id"]] = _table_layout(ctx, block, sheet, top, col, span, band)
            height = max(height, rows)
        ctx.gap_rows.append((sheet, top + height))
        cursor[sheet] = top + height + 1
    # подпись стоит через строку после последнего блока; без неё лист кончается последним блоком
    ctx.footer_row = cursor["main"] if ctx.spec.get("signature") is not False else cursor["main"] - 2


def _title_lines(ctx):
    spec, c = ctx.spec, ctx.colors
    title, sub = _clean(spec.get("title") or ""), _clean(spec.get("subtitle") or "")
    kind = ctx.theme["title_style"]
    big = {"size": SIZE_TITLE}
    full = (1, GRID_COLS)
    if kind == "band":
        ink = c["band_ink"]
        lines = [TitleLine([TitlePart(title.upper(), *full, ctx.font(bold=True, color=ink, **big), "center")], c["band"])]
        if sub:
            lines.append(TitleLine([TitlePart(sub, *full, ctx.font(SIZE_SUBTITLE, color=ink), "center")], c["band"]))
    elif kind == "block":
        ink = c["band_ink"]
        strong = ctx.font(bold=True, color=ink, **big)
        if sub:
            left = 4
            parts = [TitlePart(sub, 1, left, strong, "left"),
                     TitlePart(title, left + 1, GRID_COLS - left, ctx.font(SIZE_SUBTITLE + 1, color=ink), "left")]
        else:
            parts = [TitlePart(title, *full, strong, "left")]
        lines = [TitleLine(parts, c["band"])]
    elif kind == "serif":
        lines = [TitleLine([TitlePart(title, *full, ctx.font(SIZE_TITLE + 4), "center")])]
        if sub:
            lines.append(TitleLine([TitlePart(sub.upper(), *full, ctx.font(SIZE_SMALL, color=c["muted"]), "center")]))
    else:  # plain
        lines = [TitleLine([TitlePart(title, *full, ctx.font(bold=True, color=c["band"], **big), "left")])]
        if sub:
            lines.append(TitleLine([TitlePart(sub, *full, ctx.font(SIZE_SUBTITLE, color=c["muted"]), "left")]))
    if spec.get("demo"):
        align = lines[0].parts[0].align
        note = ctx.font(SIZE_SMALL, color=c["muted"], italic=True)
        lines.append(TitleLine([TitlePart(ctx.labels["demo"], *full, note, align)]))
    return lines


# --- Ширина колонок ---

def _column_bound(table, key, total=False):
    """Верхняя оценка модуля значения в колонке или её итога.

    Формула оценивается, только если в ней одни сложения и вычитания; иначе None: значение узнает лишь таблица.
    """
    column = next(c for c in table["columns"] if c["key"] == key)
    if "formula" not in column:
        numbers = [abs(v) for v in (_row_values(table, r)[key] for r in table["rows"]) if _is_num(v)]
        return sum(numbers) if total else max(numbers, default=0)
    bound = 0
    repeats = max(len(table["rows"]), 1) if total else 1
    for kind, token in _formula_tokens(_formula_text(column["formula"])):
        if kind == "ref":
            part = _column_bound(table, token[1:-1], total)
            if part is None:
                return None
            bound += part
        elif kind == "num":
            bound += float(token) * repeats
        elif token not in ("+", "-", "(", ")"):
            return None
    return bound


def _shown_bound(table, column, total=False):
    """Оценка для ширины: у формулы результат может оказаться отрицательным, закладываем знак минус."""
    bound = _column_bound(table, column["key"], total)
    return -bound if bound is not None and "formula" in column else bound


def _kpi_estimate(ctx, value):
    """Верхняя оценка значения плашки; None значит «заранее неизвестно»."""
    if _is_num(value):
        return value
    fn, refs = _parse_kpi(value)
    tid, key = refs[0]
    table = ctx.tables[tid].block
    if fn == "count":
        return len(table["rows"])
    if fn == "ratio":
        return None
    return _column_bound(table, key, total=fn == "total")


def _kpi_places(slot):
    """Плашки блока с их местом: (плашка, колонка, ширина в колонках сетки)."""
    for line in _kpi_lines(slot.block["items"], slot.span):
        col = slot.col
        for item, span in zip(line, _split_even(slot.span, len(line))):
            yield item, col, span
            col += span


def _kpi_needs(ctx, slot, limit=LONGEST_WORD):
    for item, col, span in _kpi_places(slot):
        fmt = item.get("format", "text")
        shown = fmt if fmt in NUMERIC_FORMATS else "int"
        text = _number_text(_kpi_estimate(ctx, item["value"]), shown, ctx.currency, item.get("decimals"))
        yield _whole_need(text, SIZE_KPI, True), col, span
        yield _word_need(item["label"], SIZE_SMALL, limit=limit), col, span


def _cell_need(ctx, value, fmt, decimals=None, limit=LONGEST_WORD):
    if fmt in NUMERIC_FORMATS:
        return _whole_need(_number_text(value, fmt, ctx.currency, decimals), SIZE_BODY)
    if fmt == "date" and _as_date(value):
        return _whole_need(DATE_FORMATS[ctx.lang], SIZE_BODY)
    if fmt in ("date", "status") or not isinstance(value, str):
        return _whole_need(str(value)[:LONGEST_WORD], SIZE_BODY)
    return _word_need(value, SIZE_BODY, limit=limit)


def _filter_reserve(block):
    """Место под кнопку фильтра в шапке. Фильтр ставится только таблице со строками."""
    return FILTER_BUTTON if block.get("filter") is True and block["rows"] else 0


def _column_needs(ctx, block, column, limit=LONGEST_WORD):
    """Ширины, которые нужны содержимому колонки."""
    key, fmt, decimals = column["key"], column.get("format", "text"), column.get("decimals")
    yield _word_need(_column_title(column), SIZE_BODY, True, limit)
    if "formula" in column:
        if fmt in NUMERIC_FORMATS and block["rows"]:
            yield _cell_need(ctx, _shown_bound(block, column), fmt, decimals)
    else:
        for row in block["rows"]:
            value = _row_values(block, row)[key]
            if value is not None:
                yield _cell_need(ctx, value, fmt, decimals, limit)
    if block.get("total"):
        if fmt in SUM_FORMATS and _in_total(column):
            text = _number_text(_shown_bound(block, column, total=True), fmt, ctx.currency, decimals)
            yield _whole_need(text, SIZE_BODY, True)
        elif fmt == "percent" and _has_total(block, key):
            yield _whole_need(_number_text(None, fmt, ctx.currency, decimals), SIZE_BODY, True)
        if key == _total_label_key(block):
            yield _word_need(ctx.labels["total"], SIZE_BODY, True, limit)


def _column_weight(ctx, block, column):
    """Сколько места просит колонка при делении сетки. Длинному тексту его даём больше, чем одному слову."""
    weight = max(_column_needs(ctx, block, column))
    if column.get("format", "text") in ("text", "status") and "formula" not in column:
        texts = (_row_values(block, row)[column["key"]] for row in block["rows"])
        weight = max([weight] + [min(_whole_need(t, SIZE_BODY), COMFORT_TEXT) for t in texts if isinstance(t, str)])
    return weight


def _column_spans(ctx, block, span):
    """Обычно колонки делят сетку поровну. Если так лист не войдёт в экран, места дают по потребности."""
    columns = block["columns"]
    spans = _table_spans(len(columns), span)
    grid = max(max(_column_needs(ctx, block, c)) / s for c, s in zip(columns, spans))
    if grid * GRID_COLS > SCREEN_UNITS:
        spans = _balanced_spans([_column_weight(ctx, block, c) for c in columns], span)
    return spans


def _table_needs(ctx, table, limit=LONGEST_WORD):
    for column in table.block["columns"]:
        col, span = table.cols[column["key"]]
        for need in _column_needs(ctx, table.block, column, limit):
            yield need, col, span


def _width_needs(ctx, sheet, limit=LONGEST_WORD):
    """Тройки (нужная ширина, первая колонка сетки, сколько колонок её делят) для листа."""
    if sheet == "main":
        for line in ctx.title_lines:
            for part in line.parts:
                yield _word_need(part.text, part.font.sz, part.font.b, limit), part.col, part.span
    for slot in ctx.slots:
        if slot.sheet != sheet:
            continue
        if slot.block["type"] == "kpi":
            yield from _kpi_needs(ctx, slot, limit)
        elif slot.block["type"] == "table":
            yield from _table_needs(ctx, ctx.tables[slot.block["id"]], limit)
        elif slot.block["type"] == "chart":
            yield CHART_MIN_WIDTH, slot.col, slot.span


def _table_texts(ctx, slot):
    table = ctx.tables[slot.block["id"]]
    block = table.block
    label = f"Таблица «{block['id']}»"
    if table.band_row:
        text, font = _section_style(ctx, block["title"])
        yield f"{label}, название", text, slot.col, slot.span, font.sz, font.b
    for column in block["columns"]:
        key, fmt = column["key"], column.get("format", "text")
        col, span = table.cols[key]
        where = f"{label}, колонка «{key}»"
        yield f"{where}, название", _clean(_column_title(column)), col, span, SIZE_BODY, True
        if "formula" in column or fmt in NUMERIC_FORMATS:
            continue
        for number, row in enumerate(block["rows"], 1):
            value = _row_values(block, row)[key]
            if value is not None and not isinstance(value, (bool, int, float)):
                yield f"{where}, строка {number}", _as_text(value), col, span, SIZE_BODY, False


def _kpi_texts(slot):
    for number, (item, col, span) in enumerate(_kpi_places(slot), 1):
        yield f"Плашка {number}, подпись", _clean(item["label"]), col, span, SIZE_SMALL, False


def _wrapped_texts(ctx, sheet):
    """Переносимый текст листа: (где он стоит, текст, колонка, колонок сетки, размер шрифта, жирный)."""
    if sheet == "main":
        for line in ctx.title_lines:
            for part in line.parts:
                yield "Заголовок листа", part.text, part.col, part.span, part.font.sz, part.font.b
    for slot in ctx.slots:
        if slot.sheet != sheet:
            continue
        kind = slot.block["type"]
        if kind == "table":
            yield from _table_texts(ctx, slot)
        elif kind == "kpi":
            yield from _kpi_texts(slot)
        elif kind == "chart" and slot.block.get("title"):
            text, font = _section_style(ctx, slot.block["title"])
            yield f"График по таблице «{slot.block['table']}», название", text, slot.col, slot.span, font.sz, font.b


def _widen_for_tall_text(width, texts):
    """Расширяет равную сетку, пока каждый текст не войдёт в предельную высоту строки."""
    for _, text, _, span, size, bold in texts:
        while width < MAX_COL_WIDTH and _text_height(text, width * span, size, bold) > MAX_ROW_HEIGHT:
            width = min(width + 1, MAX_COL_WIDTH)
    return width


def _overflow_errors(widths, texts):
    """Текст, который не поместится и при итоговой ширине: его нельзя обрезать молча."""
    errors = []
    for where, text, col, span, size, bold in texts:
        room = sum(widths[col - 1:col - 1 + span])
        if len(text) > MAX_CELL_TEXT or _text_height(text, room, size, bold) > MAX_ROW_HEIGHT:
            errors.append(f"{where}: текст длиной {len(text)} знаков не помещается в ячейку "
                          f"даже при наибольшей ширине колонки. Сократите текст.")
    return errors


def _raise_lowest(widths, columns, limits, amount):
    """Раздаёт amount единиц ширины: сначала поднимает самые узкие колонки, каждую не выше её предела."""
    while amount > 1e-9:
        open_cols = [i for i in columns if widths[i] < limits[i] - 1e-9]
        if not open_cols:
            return
        level = min(widths[i] for i in open_cols)
        lowest = [i for i in open_cols if widths[i] <= level + 1e-9]
        ceiling = min([limits[i] for i in lowest] + [widths[i] for i in open_cols if widths[i] > level + 1e-9])
        step = min(ceiling - level, amount / len(lowest))
        for i in lowest:
            widths[i] += step
        amount -= step * len(lowest)


def _reach(widths, col, span, need):
    """Дотягивает колонки блока до нужной общей ширины."""
    columns = range(col - 1, col - 1 + span)
    _raise_lowest(widths, columns, [MAX_COL_WIDTH] * GRID_COLS, need - sum(widths[i] for i in columns))


def _fit_tall_text(widths, texts):
    """Текст сначала растит строку. Колонки шире, только если иначе строка превысит предел высоты."""
    for _, text, col, span, size, bold in texts:
        low = sum(widths[col - 1:col - 1 + span])
        if _text_height(text, low, size, bold) <= MAX_ROW_HEIGHT:
            continue
        high = MAX_COL_WIDTH * span
        if _text_height(text, high, size, bold) <= MAX_ROW_HEIGHT:
            while high - low > WIDTH_STEP:
                middle = (low + high) / 2
                if _text_height(text, middle, size, bold) <= MAX_ROW_HEIGHT:
                    high = middle
                else:
                    low = middle
        _reach(widths, col, span, high)


def _longest_line(text, size, bold=False):
    return max(_whole_need(line, size, bold) for line in text.split("\n"))


def _comfort_widths(ctx, sheet):
    """Сколько хотела бы каждая колонка сетки: текст одной строкой, слова шапки целиком."""
    wants = [MIN_GRID_WIDTH] * GRID_COLS
    for slot in ctx.slots:
        if slot.sheet != sheet or slot.block["type"] != "table":
            continue
        table = ctx.tables[slot.block["id"]]
        for column in table.block["columns"]:
            col, span = table.cols[column["key"]]
            want = _word_need(_column_title(column), SIZE_BODY, True, MAX_CELL_TEXT)
            if column.get("format", "text") == "text" and "formula" not in column:
                values = (_row_values(table.block, row)[column["key"]] for row in table.block["rows"])
                want = max([want] + [_longest_line(_clean(v), SIZE_BODY) for v in values if isinstance(v, str)])
            for i in range(col - 1, col - 1 + span):
                wants[i] = max(wants[i], min(want / span, MAX_COL_WIDTH))
    return wants


def _even_halves(widths):
    """Блоки рядом делаем одинаковой ширины, пока лист от этого не вылезает за экран."""
    left, right = range(HALF), range(HALF, GRID_COLS)
    gap = sum(widths[i] for i in left) - sum(widths[i] for i in right)
    room = SCREEN_UNITS - sum(widths)
    _raise_lowest(widths, right if gap > 0 else left, [MAX_COL_WIDTH] * GRID_COLS, min(abs(gap), room))


def _individual_widths(ctx, sheet, texts):
    """Своя ширина у каждой колонки: сначала обязательное, остаток экрана достаётся тексту."""
    widths = [float(MIN_COL_WIDTH)] * GRID_COLS
    for need, col, span in sorted(_width_needs(ctx, sheet, WRAP_WORD), key=lambda item: item[2]):
        _reach(widths, col, span, need)
    _fit_tall_text(widths, texts)
    paired = any(s.sheet == sheet and s.col == HALF + 1 for s in ctx.slots)
    parts = (range(HALF), range(HALF, GRID_COLS)) if paired else (range(GRID_COLS),)
    wants = _comfort_widths(ctx, sheet)
    for part in parts:
        room = SCREEN_UNITS * len(part) / GRID_COLS - sum(widths[i] for i in part)
        _raise_lowest(widths, part, wants, room)
    if paired:
        _even_halves(widths)
    return widths


def _grid_widths(ctx, sheet, texts):
    """Равная сетка, если она входит в экран: так выглядят обычные таблицы. Иначе у колонок своя ширина."""
    width = max([MIN_GRID_WIDTH] + [need / span for need, _, span in _width_needs(ctx, sheet)])
    width = _widen_for_tall_text(min(width, MAX_COL_WIDTH), texts)
    if width * GRID_COLS <= SCREEN_UNITS:
        return [width] * GRID_COLS
    return _individual_widths(ctx, sheet, texts)


def _span_sum(widths, col, span):
    return sum(widths[col - 1:col - 1 + span])


def _filter_header_needs(ctx, sheet):
    """Шапки таблиц с фильтром: слово целиком и место под кнопку справа."""
    for slot in ctx.slots:
        if slot.sheet != sheet or slot.block["type"] != "table" or not _filter_reserve(slot.block):
            continue
        table = ctx.tables[slot.block["id"]]
        for column in table.block["columns"]:
            col, span = table.cols[column["key"]]
            yield _word_need(_column_title(column), SIZE_BODY, True) + FILTER_BUTTON, col, span


def _apply_widths(ctx):
    errors = []
    for sheet, ws in ctx.sheets.items():
        texts = list(_wrapped_texts(ctx, sheet))
        widths = _grid_widths(ctx, sheet, texts)
        # Кнопкам фильтра место добавляется после раскладки, сверх экрана: у других колонок его не забираем.
        # Колонка шире не больше чем на FILTER_BUTTON, лист — не больше чем на запас всех кнопок.
        # Слово длиннее WRAP_WORD в тесной раскладке и так переносится, ему тоже только FILTER_BUTTON.
        for need, col, span in _filter_header_needs(ctx, sheet):
            _reach(widths, col, span, min(need, _span_sum(widths, col, span) + FILTER_BUTTON))
        errors += _overflow_errors(widths, texts)
        widths = [math.ceil(w * 100) / 100 for w in widths]  # вверх, иначе самое длинное слово не войдёт
        ctx.column_widths[sheet] = widths
        ctx.widths[sheet] = sum(widths) / GRID_COLS
        for col, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(col)].width = width
    if errors:
        raise SpecError(errors)


# --- Запись ячеек ---

def _set_value(cell, value):
    """Пишет значение. Формулой становится только Formula, любой текст остаётся текстом."""
    if value is None or _not_finite(value):
        return
    if isinstance(value, Formula):
        cell.value = _clean(value)
    elif isinstance(value, datetime):
        cell.value = value
    elif isinstance(value, (bool, int, float)):
        cell.value = value
    else:
        text = _as_text(value)
        cell.value = text
        cell.data_type = "s"
        if text[:1] in ("=", "+", "-", "@"):
            cell.quotePrefix = True


def _grow_row(ws, row, height):
    current = ws.row_dimensions[row].height or 0
    ws.row_dimensions[row].height = min(max(current, height), MAX_ROW_HEIGHT)


def _merge(ws, row, col, last):
    """Объединение без поиска среди уже созданных: ws.merge_cells на больших таблицах растёт квадратично."""
    merged = MergedCellRange(ws, f"{get_column_letter(col)}{row}:{get_column_letter(last)}{row}")
    ws._clean_merge_range(merged)
    ranges = ws.merged_cells.ranges  # множество с openpyxl 3.1, список в 3.0
    (ranges.add if isinstance(ranges, set) else ranges.append)(merged)


def _put(ctx, ws, row, col, span, value, font, fill=None, align="left", wrap=True, fmt=None, border=None,
         reserve=0):
    """Пишет значение в объединение из span колонок и подгоняет высоту строки.
    reserve: сколько ширины справа занято кнопкой фильтра, текст переносится в остаток."""
    last = col + span - 1
    if span > 1:
        _merge(ws, row, col, last)
    anchor = ws.cell(row, col)
    _set_value(anchor, value)
    if fmt:
        anchor.number_format = fmt
    alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap, indent=0 if align == "center" else 1)
    for c in range(col, last + 1):
        cell = ws.cell(row, c)
        cell.font = font
        cell.alignment = alignment
        if fill:
            cell.fill = _fill(fill)
        if border:
            cell.border = border
    is_text = value is not None and not isinstance(value, (Formula, bool, int, float, datetime))
    text = _as_text(value) if wrap and is_text else ""
    room = ctx.span_width(ctx.sheet_key(ws), col, span) - reserve
    _grow_row(ws, row, _text_height(text, room, font.sz, font.b))
    return anchor


def _delta_colors(ctx, ws, ref, fill=None):
    """Цвета плюса и минуса. На заливке они подбираются читаемыми; если совпадут, различит знак числа."""
    c = ctx.colors
    plus, minus = c["positive"], c["negative"]
    if fill:
        plus, minus = _readable_ink(ctx, fill, plus), _readable_ink(ctx, fill, minus)
    ws.conditional_formatting.add(ref, CellIsRule(operator="greaterThan", formula=["0"], font=Font(color=_argb(plus))))
    ws.conditional_formatting.add(ref, CellIsRule(operator="lessThan", formula=["0"], font=Font(color=_argb(minus))))


def _section_style(ctx, title):
    """Текст и шрифт полосы раздела."""
    spaced = ctx.theme.get("spaced")
    text = _clean(title.upper() if spaced else title)
    return text, ctx.font(SIZE_SMALL if spaced else SIZE_SECTION, bold=True, color=ctx.colors["section_ink"])


def _section_band(ctx, ws, row, col, span, title, section):
    text, font = _section_style(ctx, title)
    align = "center" if ctx.theme.get("spaced") else "left"
    _put(ctx, ws, row, col, span, text, font, fill=ctx.colors["section"][section], align=align)


# --- Заголовок и плашки ---

def _render_title(ctx):
    ws = ctx.sheets["main"]
    for row, line in enumerate(ctx.title_lines, 1):
        for part in line.parts:
            _put(ctx, ws, row, part.col, part.span, part.text, part.font, fill=line.fill, align=part.align)


def _qualified(ctx, table, key):
    ref = table.range(key, absolute=True)
    return f"'{ctx.sheets['data'].title}'!{ref}" if table.sheet == "data" else ref


def _kpi_formula(ctx, value):
    fn, refs = _parse_kpi(value)
    tables = [ctx.tables[tid] for tid, _ in refs]
    if not all(t.has_rows for t in tables):
        return Formula("=0")
    ranges = [_qualified(ctx, t, key) for t, (_, key) in zip(tables, refs)]
    body = {
        "total": lambda: f"=SUM({ranges[0]})",
        "avg": lambda: f"=IFERROR(AVERAGE({ranges[0]}),0)",
        "count": lambda: f"=COUNTA({ranges[0]})",
        "ratio": lambda: f"=IFERROR(SUM({ranges[0]})/SUM({ranges[1]}),0)",
    }[fn]()
    return Formula(body)


def _tile_borders(ctx):
    """Рамка плашки: белой нужна линия, цветные разделяет полоска цвета страницы."""
    c = ctx.colors
    if c["tile"].upper() == "#FFFFFF":
        side = Side(style="thin", color=_argb(c["line"]))
        return Border(left=side, right=side, top=side), Border(left=side, right=side, bottom=side)
    gap = Side(style="thick", color=_argb(c["page"]))
    border = Border(left=gap, right=gap)
    return border, border


def _render_tile(ctx, ws, row, col, span, item):
    c = ctx.colors
    label_color = c["tile_ink"] if c["tile_ink"].upper() == "#FFFFFF" else c["muted"]
    top, bottom = _tile_borders(ctx)
    _put(ctx, ws, row, col, span, item["label"], ctx.font(SIZE_SMALL, color=label_color), fill=c["tile"], border=top)
    value = item["value"]
    fmt = item.get("format", "text")
    shown = value if _is_num(value) else _kpi_formula(ctx, value)
    cell = _put(ctx, ws, row + 1, col, span, shown, ctx.font(SIZE_KPI, bold=True, color=c["tile_ink"]),
                fill=c["tile"], wrap=False, fmt=_number_format(fmt, ctx.currency, decimals=item.get("decimals")),
                border=bottom)
    if fmt == "delta":
        _delta_colors(ctx, ws, cell.coordinate, c["tile"])


def _render_kpi(ctx, slot):
    ws = ctx.sheets[slot.sheet]
    line = -1
    for item, col, span in _kpi_places(slot):
        line += col == slot.col
        _render_tile(ctx, ws, slot.row + 2 * line, col, span, item)


# --- Таблицы ---

def _formula_body(table, formula, row):
    return _FORMULA_KEY.sub(lambda m: f"{table.letter(m.group(1))}{row}", _formula_text(formula))


def _has_division(formula):
    """Есть ли деление в самой формуле: знак / внутри {ключа} или строки в кавычках не считается."""
    return "/" in _FORMULA_STRING.sub("", _FORMULA_KEY.sub("", formula))


def _row_formula(table, formula, row):
    body = _formula_body(table, formula, row)
    return Formula(f"=IFERROR({body},0)" if _has_division(formula) else f"={body}")


def _in_total(column):
    """"total": false оставляет ячейку колонки в строке итогов пустой."""
    return column.get("total") is not False


def _total_label_key(block):
    """Подпись итога стоит в первой текстовой колонке без формулы, где итог не отключён."""
    for column in block["columns"]:
        if column.get("format", "text") == "text" and "formula" not in column and _in_total(column):
            return column["key"]
    return None


def _has_total(block, key):
    """Есть ли у колонки итог: она суммируется или это формула по колонкам с итогом."""
    column = next(c for c in block["columns"] if c["key"] == key)
    if not _in_total(column):
        return False
    if "formula" in column and column.get("format", "text") in TEXT_RESULT_FORMATS:
        return False
    summed = column.get("format", "text") in SUM_FORMATS
    if "formula" not in column:
        return summed
    if summed and not _has_division(column["formula"]):
        return True
    return all(_has_total(block, ref) for ref in _FORMULA_KEY.findall(column["formula"]))


def _total_value(ctx, table, column):
    key, fmt = column["key"], column.get("format", "text")
    if not _in_total(column):
        return None
    if key == _total_label_key(table.block):
        return ctx.labels["total"]
    if fmt in SUM_FORMATS and not _has_division(column.get("formula", "")):  # сумма долей ничего не значит
        if not table.has_rows:
            return Formula("=0")
        # с фильтром итог считает только видимые строки
        total = "SUBTOTAL(109,{})" if table.block.get("filter") else "SUM({})"
        return Formula("=" + total.format(table.range(key)))
    if "formula" in column and _has_total(table.block, key):
        return _row_formula(table, column["formula"], table.total_row)
    return None


def _align_for(fmt):
    return "right" if fmt in NUMERIC_FORMATS else "left"


def _render_table_row(ctx, ws, table, row, values, font, fill=None, border=None):
    """values: key -> значение. Числа не переносятся, любой текст переносится."""
    reserve = _filter_reserve(table.block) if row == table.header_row else 0
    for column in table.block["columns"]:
        key, fmt = column["key"], column.get("format", "text")
        col, span = table.cols[key]
        value = values.get(key)
        is_text = isinstance(value, str) and not isinstance(value, Formula)
        _put(ctx, ws, row, col, span, value, font, fill=fill, align=_align_for(fmt),
             wrap=is_text or fmt not in NUMERIC_FORMATS,
             fmt=_number_format(fmt, ctx.currency, ctx.lang, column.get("decimals")),
             border=border, reserve=reserve)


def _render_table(ctx, slot):
    table = ctx.tables[slot.block["id"]]
    block, ws, c = table.block, ctx.sheets[slot.sheet], ctx.colors
    tint = c["tint"][slot.section]
    line = Border(bottom=Side(style="thin", color=_argb(c["line"])))
    if table.band_row:
        _section_band(ctx, ws, table.band_row, slot.col, slot.span, block["title"], slot.section)
    titles = {col["key"]: _column_title(col) for col in block["columns"]}
    _render_table_row(ctx, ws, table, table.header_row, titles, ctx.font(bold=True), fill=tint)
    for offset, row in enumerate(block["rows"]):
        number = table.first_row + offset
        values = _row_values(block, row)
        for col in block["columns"]:
            if "formula" in col:
                values[col["key"]] = _row_formula(table, col["formula"], number)
            elif col.get("format") == "date":
                values[col["key"]] = _as_date(values[col["key"]]) or values[col["key"]]
        _render_table_row(ctx, ws, table, number, values, ctx.font(), fill=ctx.card, border=line)
    if table.total_row:
        totals = {col["key"]: _total_value(ctx, table, col) for col in block["columns"]}
        _render_table_row(ctx, ws, table, table.total_row, totals, ctx.font(bold=True), fill=tint)
    _color_delta_columns(ctx, ws, table)
    _status_columns(ctx, ws, table, slot.section)
    _add_filter(ws, table)


def _add_filter(ws, table):
    """Фильтр по шапке таблицы, итог в него не входит. Проверка описания уже убедилась, что объединений в шапке нет."""
    if not table.block.get("filter") or not table.has_rows:
        return
    spans = sorted(table.cols.values())
    first = spans[0][0]
    last = spans[-1][0] + spans[-1][1] - 1
    ws.auto_filter.ref = f"{get_column_letter(first)}{table.header_row}:{get_column_letter(last)}{table.last_row}"


def _color_delta_columns(ctx, ws, table):
    last = table.total_row or table.last_row
    if last < table.first_row:
        return
    for column in table.block["columns"]:
        if column.get("format") == "delta":
            letter = table.letter(column["key"])
            _delta_colors(ctx, ws, f"{letter}{table.first_row}:{letter}{last}")


_contrast_of = contrast


def _readable_ink(ctx, fill, preferred):
    """Цвет текста на заливке: предпочтительный, если контраст не ниже 4,5:1, иначе первый подходящий."""
    for ink in (preferred, ctx.colors["ink"], "#FFFFFF", "#000000"):
        if _contrast_of(fill, ink) >= MIN_CONTRAST:
            return ink
    return max(("#FFFFFF", "#000000"), key=lambda ink: _contrast_of(fill, ink))


def _status_palette(ctx, options, section):
    """Заливка и цвет текста по вариантам: первый нейтральный, последний положительный, средние по кругу."""
    c = ctx.colors
    neutral = c["tint"][section]
    middle = [x for x in c["chart"] if x.upper() not in (c["positive"].upper(), neutral.upper())]
    middle = middle or [x for x in c["chart"] if x.upper() != c["positive"].upper()] or [c["muted"]]
    palette = []
    for i in range(len(options)):
        if i == 0:
            fill, ink = c["tint"][section], c["muted"]
        elif i == len(options) - 1:
            fill, ink = c["positive"], c["tile_ink"]
        else:
            fill, ink = middle[(i - 1) % len(middle)], c["tile_ink"]
        palette.append((fill, _readable_ink(ctx, fill, ink)))
    return palette


def _status_columns(ctx, ws, table, section):
    """Выпадающий список и цвета для колонок status; у таблицы без строк их нет."""
    if not table.has_rows:
        return
    for column in table.block["columns"]:
        if column.get("format") != "status" or "formula" in column:
            continue
        options = [_clean(x) for x in column["options"]]
        col, span = table.cols[column["key"]]
        letter = get_column_letter(col)
        validation = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=True,
                                    showErrorMessage=False)
        validation.add(f"{letter}{table.first_row}:{letter}{table.last_row}")
        ws.add_data_validation(validation)
        area = f"{letter}{table.first_row}:{get_column_letter(col + span - 1)}{table.last_row}"
        for option, (fill, ink) in zip(options, _status_palette(ctx, options, section)):
            ws.conditional_formatting.add(area, CellIsRule(
                operator="equal", formula=['"' + option.replace('"', '""') + '"'],
                font=Font(color=_argb(ink)), fill=PatternFill(fill_type="solid", start_color=_argb(fill),
                                                              end_color=_argb(fill))))


# --- Места под графики и прогресс (их заполняют следующие задачи) ---

CHART_INSET = 0.04  # отступ графика от краёв блока, доля ячейки
AREA_ALPHA = 25000  # непрозрачность заливки под линией, тысячные доли процента
LINE_WIDTH = 28575  # толщина линии графика, EMU
CHART_TEXT_SIZE = 900  # сотые доли пункта
AXIS_WHOLE_FROM = 1000  # от такого значения дробная часть на оси только мешает


def _rich_text(ctx, color):
    """Шрифт подписей графика: тот же, что на листе."""
    props = CharacterProperties(latin=DrawingFont(typeface=ctx.font_name()), sz=CHART_TEXT_SIZE,
                                solidFill=color.lstrip("#").upper())
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=props), endParaRPr=props)])


def _line(color, width=None):
    return LineProperties(solidFill=color.lstrip("#").upper(), w=width)


def _chart_color(ctx, index):
    palette = ctx.colors["chart"]
    return palette[index % len(palette)].lstrip("#").upper()


def _chart_series(ctx, table, key, title_key):
    """Ряд из ячеек таблицы: только строки данных, без заголовка и итога."""
    ws = ctx.sheets[table.sheet]
    col = table.cols[key][0]
    values = Reference(ws, min_col=col, min_row=table.first_row, max_row=table.last_row)
    series = Series(values)
    series.tx = SeriesLabel(v=_clean(_column_title(title_key)))
    return series


def _chart_categories(ctx, table, key):
    ws = ctx.sheets[table.sheet]
    col = table.cols[key][0]
    ref = Reference(ws, min_col=col, min_row=table.first_row, max_row=table.last_row)
    return AxDataSource(strRef=StrRef(f=str(ref)))


def _style_axes(ctx, chart, number_format):
    c = ctx.colors
    for axis in (chart.x_axis, chart.y_axis):
        axis.delete = False
        axis.txPr = _rich_text(ctx, c["muted"])
        axis.graphicalProperties = GraphicalProperties(ln=_line(c["muted"], 9525))
    chart.x_axis.tickLblPos = "low"
    chart.y_axis.numFmt = None
    chart.y_axis.number_format = number_format
    chart.y_axis.numFmt.sourceLinked = False
    chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=_line(c["line"], 9525))
    chart.y_axis.graphicalProperties = GraphicalProperties(ln=LineProperties(noFill=True))


def _axis_peak(table, key):
    """Наибольшее значение колонки; для формулы, которую нельзя оценить, наибольшее из её колонок."""
    bound = _column_bound(table, key)
    if bound is not None:
        return bound
    column = next(c for c in table["columns"] if c["key"] == key)
    return max((_axis_peak(table, ref) for ref in _FORMULA_KEY.findall(column["formula"])), default=0)


def _axis_decimals(block, table, column):
    if column.get("format") == "percent":
        return column.get("decimals")
    whole = max(_axis_peak(table.block, key) for key in block["y"]) >= AXIS_WHOLE_FROM
    return 0 if whole else column.get("decimals")


def _build_chart(ctx, block, table):
    c, kind = ctx.colors, block["chart"]
    columns = {col["key"]: col for col in table.block["columns"]}
    # Линейный график: линия и полупрозрачная заливка под ней. Google Таблицы рисуют так диаграмму с областями сами,
    # в Excel у области была бы обводка по всему контуру, поэтому там заливка и линия идут двумя диаграммами в одной.
    overlay = LineChart() if kind == "line" and ctx.spec.get("target") == "excel" else None
    chart = {"bar": BarChart, "line": AreaChart, "doughnut": DoughnutChart}[kind]()
    cats = _chart_categories(ctx, table, block["x"])
    for i, key in enumerate(block["y"]):
        series = _chart_series(ctx, table, key, columns[key])
        series.cat = cats
        color = _chart_color(ctx, i)
        if kind == "bar":
            series.graphicalProperties = GraphicalProperties(solidFill=color, ln=LineProperties(noFill=True))
            series.invertIfNegative = False
        elif kind == "line":
            edge = LineProperties(noFill=True) if overlay else _line(color, LINE_WIDTH)
            series.graphicalProperties = GraphicalProperties(solidFill=color, ln=edge)
            if overlay:
                top = _chart_series(ctx, table, key, columns[key])
                top.cat = cats
                top.graphicalProperties = GraphicalProperties(ln=_line(color, LINE_WIDTH))
                top.marker = Marker(symbol="none")
                top.smooth = False
                overlay.series.append(top)
        else:
            for n in range(len(table.block["rows"])):
                series.dPt.append(DataPoint(idx=n, spPr=GraphicalProperties(
                    solidFill=_chart_color(ctx, n), ln=_line(ctx.card or c["page"], 19050))))
        chart.series.append(series)
    if kind == "doughnut":
        chart.holeSize = 60
    else:
        first = columns[block["y"][0]]
        _style_axes(ctx, chart, _number_format(first.get("format", "text"), ctx.currency,
                                               decimals=_axis_decimals(block, table, first)))
        if kind == "bar":
            chart.gapWidth = 60
        else:
            chart.grouping = "standard"  # ряды не складываются, а лежат друг за другом
            chart.x_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=_line(c["line"], 9525)))
    if kind == "doughnut" or len(block["y"]) > 1:
        chart.legend.position = "b"
        chart.legend.txPr = _rich_text(ctx, c["ink"])
    else:
        chart.legend = None
    if overlay:
        overlay.y_axis.axId = chart.y_axis.axId
        overlay.x_axis.axId = chart.x_axis.axId
        if chart.legend:  # в подписях рядов остаются только заливки, без повторов от линий
            count = len(block["y"])
            chart.legend.legendEntry = [LegendEntry(idx=count + n, delete=True) for n in range(count)]
        chart += overlay
    chart.title = None  # название стоит в полосе над графиком, в ячейке: оно переживает Google Sheets
    chart.graphical_properties = GraphicalProperties(solidFill=(ctx.card or c["page"]).lstrip("#").upper(),
                                                     ln=LineProperties(noFill=True))
    chart.plot_area.graphicalProperties = GraphicalProperties(noFill=True, ln=LineProperties(noFill=True))
    _patch_chart_xml(chart)
    return chart


def _patch_chart_xml(chart):
    """Дописывает в XML то, чего openpyxl не пишет.

    Метка autoTitleDeleted: без неё Excel сам подпишет график именем ряда.
    Прозрачность заливки под линией: у цвета в openpyxl её нет.
    """
    write = chart._write
    c_ns = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"

    def patched():
        tree = write()
        container = tree.find("{*}chart")
        mark = Element(f"{{{c_ns}}}autoTitleDeleted", val="1")
        container.insert(0, mark)
        for color in tree.iterfind(".//{*}areaChart/{*}ser/{*}spPr/{*}solidFill/{*}srgbClr"):
            color.append(Element(f"{{{a_ns}}}alpha", val=str(AREA_ALPHA)))
        return tree

    chart._write = patched


def _anchor_chart(chart, slot):
    """Двухъячеечный якорь: график занимает ячейки блока под полосой названия и не лезет к соседу."""
    inset = int(CHART_INSET * 914400)
    first = AnchorMarker(col=slot.col - 1, colOff=inset, row=slot.row, rowOff=inset)
    last = AnchorMarker(col=slot.col - 1 + slot.span, colOff=0, row=slot.row + slot.rows - 1, rowOff=0)
    chart.anchor = TwoCellAnchor(editAs="twoCell", _from=first, to=last)


def _render_chart_slot(ctx, slot):
    block, ws = slot.block, ctx.sheets[slot.sheet]
    if block.get("title"):
        _section_band(ctx, ws, slot.row, slot.col, slot.span, block["title"], slot.section)
    if ctx.card:  # карточка под графиком: в стилях-дашбордах график стоит не на фоне страницы
        fill = _fill(ctx.card)
        for row in range(slot.row, slot.row + slot.rows):
            for col in range(slot.col, slot.col + slot.span):
                cell = ws.cell(row, col)
                if cell.fill.fill_type is None:
                    cell.fill = fill
    table = ctx.tables[block["table"]]
    if not table.has_rows:
        return
    chart = _build_chart(ctx, block, table)
    _anchor_chart(chart, slot)
    ws.add_chart(chart)


def _criteria(done):
    """Условие COUNTIF «равно done»: знаки подстановки экранированы, кавычки удвоены."""
    text = re.sub(r"([~*?])", r"~\1", done).replace('"', '""')
    return f'"={text}"'


def _progress_percent(ctx, block):
    table = ctx.tables[block["table"]]
    if not table.has_rows:
        return Formula("=0")
    rng = _qualified(ctx, table, block["column"])
    return Formula(f"=IFERROR(COUNTIF({rng},{_criteria(_clean(block['done']))})/ROWS({rng}),0)")


def _render_progress_slot(ctx, slot):
    """Подпись, процент и полоса-шкала: три строки, которые задача 4 оставила в сетке."""
    block, ws, c = slot.block, ctx.sheets[slot.sheet], ctx.colors
    top, bottom = _tile_borders(ctx)
    middle = Border(left=top.left, right=top.right)
    label = block["title"] if "title" in block else ctx.labels["progress"]
    muted = c["tile_ink"] if c["tile_ink"].upper() == "#FFFFFF" else c["muted"]
    _put(ctx, ws, slot.row, slot.col, slot.span, label, ctx.font(SIZE_SMALL, color=muted), fill=c["tile"], border=top)
    percent = _put(ctx, ws, slot.row + 1, slot.col, slot.span, _progress_percent(ctx, block),
                   ctx.font(SIZE_KPI, bold=True, color=c["tile_ink"]), fill=c["tile"], wrap=False, fmt="0%",
                   border=middle)
    ref = percent.coordinate
    length = max(BAR_MIN, int(ctx.span_width(slot.sheet, slot.col, slot.span) * BAR_PER_UNIT))
    filled = f"ROUND({ref}*{length},0)"
    bar = Formula(f'=REPT("{BAR_FULL}",{filled})&REPT("{BAR_EMPTY}",{length}-{filled})')
    _put(ctx, ws, slot.row + 2, slot.col, slot.span, bar,
         ctx.font(SIZE_BODY, color=_readable_ink(ctx, c["tile"], c["positive"])),
         fill=c["tile"], wrap=False, border=bottom)


def _separate_from_left(ctx, slot):
    """Правый блок отделён от соседа полоской цвета страницы, иначе две таблицы сольются в одну."""
    if slot.col == 1 or slot.block["type"] == "kpi":
        return
    ws = ctx.sheets[slot.sheet]
    gap = Side(style="thick", color=_argb(ctx.colors["page"]))
    for row in range(slot.row, slot.row + slot.rows):
        cell = ws.cell(row, slot.col)
        old = cell.border
        cell.border = Border(left=gap, right=old.right, top=old.top, bottom=old.bottom)


RENDERERS = {
    "kpi": _render_kpi,
    "table": _render_table,
    "chart": _render_chart_slot,
    "progress": _render_progress_slot,
}


# --- Оформление листа ---

PAGE_MARGIN_COLS = 14  # в стилях-дашбордах фон страницы уходит за сетку: вокруг карточек не остаётся белого
PAGE_MARGIN_ROWS = 30


def _fill_page(ctx, ws, last_row):
    page = ctx.colors["page"]
    if page.upper() == "#FFFFFF":
        return
    fill = _fill(page)
    margin = (PAGE_MARGIN_ROWS, PAGE_MARGIN_COLS) if ctx.card else (0, 0)
    for row in range(1, last_row + margin[0] + 1):
        for col in range(1, GRID_COLS + margin[1] + 1):
            cell = ws.cell(row, col)
            if cell.fill.fill_type is None:
                cell.fill = fill


def _setup_sheet(ctx, ws, last_row, frozen_rows):
    ws.sheet_view.showGridLines = False
    if frozen_rows:
        ws.freeze_panes = f"A{frozen_rows + 1}"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.print_area = f"A1:{get_column_letter(GRID_COLS)}{last_row}"
    _fill_page(ctx, ws, last_row)


def _row_height(ws, row):
    return (ws.row_dimensions[row].height if row in ws.row_dimensions else None) or DEFAULT_ROW_HEIGHT


def _frozen_main_rows(ctx):
    """Закрепляется всё до шапки первой таблицы главного листа: заголовок, дашборд над ней и сама шапка.

    Если шапка стоит рядом с графиком или верх выходит слишком высоким для экрана, закреплён только заголовок.
    """
    title_rows = len(ctx.title_lines)
    tables = [t for t in ctx.tables.values() if t.sheet == "main"]
    if not tables:
        return title_rows
    header = min(t.header_row for t in tables)
    for slot in ctx.slots:
        if slot.sheet == "main" and slot.block["type"] != "table" and slot.row <= header < slot.row + slot.rows:
            return title_rows
    ws = ctx.sheets["main"]
    height = sum(_row_height(ws, row) for row in range(1, header + 1))
    return header if height <= FROZEN_MAX_HEIGHT else title_rows


def _finish_sheets(ctx):
    for sheet, row in ctx.gap_rows:
        ctx.sheets[sheet].row_dimensions[row].height = GAP_HEIGHT
    main = ctx.sheets["main"]
    title_rows = len(ctx.title_lines)
    main.row_dimensions[title_rows + 1].height = GAP_HEIGHT
    if ctx.spec.get("signature") is not False:
        _put(ctx, main, ctx.footer_row, 1, GRID_COLS, FOOTER, ctx.font(SIZE_SMALL, color=ctx.colors["muted"]))
    _setup_sheet(ctx, main, ctx.footer_row, _frozen_main_rows(ctx))
    if "data" in ctx.sheets:
        ws = ctx.sheets["data"]
        if ctx.spec.get("demo"):
            note = ctx.font(SIZE_SMALL, color=ctx.colors["muted"], italic=True)
            _put(ctx, ws, 1, 1, GRID_COLS, ctx.labels["demo"], note)
            ws.row_dimensions[2].height = GAP_HEIGHT
        header = next(t.header_row for t in ctx.tables.values() if t.sheet == "data")
        last = max((row for sheet, row in ctx.gap_rows if sheet == "data"), default=1) - 1
        _setup_sheet(ctx, ws, last, header)
        ws.print_title_rows = f"1:{header}"


# --- Сборка ---

def prepare_layout(spec, themes):
    """Проверяет описание, создаёт листы и раскладывает блоки, ничего не рисуя."""
    errors = validate_spec(spec, themes)
    if errors:
        raise SpecError(errors)
    wb = Workbook()
    labels = LABELS[spec.get("lang") or "ru"]
    ctx = Context(spec, themes["themes"][spec["style"]], wb, labels)
    ctx.sheets["main"] = wb.active
    plain = not {b["type"] for b in _leaf_blocks(spec["blocks"])} & {"kpi", "progress", "chart"}
    wb.active.title = labels["table"] if plain else labels["main"]
    ctx.title_lines = _title_lines(ctx)
    _place_blocks(ctx, len(ctx.title_lines) + 2)
    if any(t.sheet == "data" for t in ctx.tables.values()):
        ctx.sheets["data"] = wb.create_sheet(labels["data"])
    _apply_widths(ctx)
    return ctx


def build_workbook(spec, themes):
    """Собирает книгу. При ошибках описания поднимает SpecError со списком ошибок."""
    ctx = prepare_layout(spec, themes)
    _render_title(ctx)
    for slot in ctx.slots:
        RENDERERS[slot.block["type"]](ctx, slot)
        _separate_from_left(ctx, slot)
    _finish_sheets(ctx)
    ctx.wb.properties.title = _clean(spec.get("title") or "")
    ctx.wb.properties.creator = "Leo Godnik Sheets Skill"
    ctx.wb.calculation.fullCalcOnLoad = True
    return ctx.wb


# --- Имя файла ---

def _keep_in_filename(ch):
    if ch in _FILE_FORBIDDEN:
        return False
    if ch == "№":
        return True
    code = ord(ch)
    if 0xFE00 <= code <= 0xFE0F or 0x1F3FB <= code <= 0x1F3FF:  # варианты эмодзи и оттенки кожи
        return False
    return unicodedata.category(ch) not in _FILE_DROP_CATEGORIES


def safe_filename(title):
    """Безопасное имя файла .xlsx из заголовка: кириллица остаётся, запрещённые символы и эмодзи уходят."""
    text = title if isinstance(title, str) else ""
    stem = " ".join("".join(ch for ch in text if _keep_in_filename(ch)).split())
    if stem.lower().endswith(SUFFIX):
        stem = stem[:-len(SUFFIX)]
    stem = stem[:MAX_FILENAME - len(SUFFIX)].strip(" .")
    if stem.upper() in _WINDOWS_RESERVED:
        stem += "_"
    return (stem or "table") + SUFFIX


# --- Командная строка ---

class _Parser(argparse.ArgumentParser):
    def error(self, message):
        raise SpecError(f"Не удалось разобрать аргументы ({message}). Запуск: build_sheet.py spec.json -o out.xlsx")


def _read_spec(path):
    try:
        text = Path(path).read_text(encoding="utf-8-sig")
    except OSError as exc:
        raise SpecError(f"Не удалось прочитать файл «{path}»: {exc.strerror or exc}.")
    except UnicodeDecodeError:
        raise SpecError(f"Файл «{path}» должен быть в кодировке UTF-8.")
    try:
        return json.loads(text)
    except json.JSONDecodeError as exc:
        raise SpecError(f"В файле «{path}» неверный JSON: строка {exc.lineno}, позиция {exc.colno}.")
    except (ValueError, RecursionError):
        raise SpecError(f"В файле «{path}» неверный JSON: слишком большое число или вложенность.")


def _output_path(option, spec):
    path = Path(option) if option else Path(safe_filename(spec.get("title")))
    return path if path.suffix.lower() == SUFFIX else path.with_name(path.name + SUFFIX)


def _save(wb, path):
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(path)
    except OSError as exc:
        raise SpecError(f"Не удалось записать файл «{path}»: {exc.strerror or exc}.")


def _run(argv):
    parser = _Parser(description="Собирает таблицу .xlsx из JSON-описания.")
    parser.add_argument("spec", help="файл JSON с описанием таблицы")
    parser.add_argument("-o", "--output", help="куда записать .xlsx (по умолчанию имя берётся из заголовка)")
    parser.add_argument("--style-file", help="файл со своим стилем: он используется вместо поля style")
    args = parser.parse_args(argv)
    spec = _read_spec(args.spec)
    try:
        themes = load_themes()
    except (OSError, ValueError) as exc:
        raise SpecError(f"Не удалось прочитать файл тем {THEMES_PATH}: {exc}.")
    if args.style_file:
        try:
            themes["themes"][CUSTOM_STYLE] = load_style(args.style_file)
        except StyleError as exc:
            raise SpecError(str(exc))
        if isinstance(spec, dict):
            spec["style"] = CUSTOM_STYLE
    wb = build_workbook(spec, themes)
    path = _output_path(args.output, spec)
    _save(wb, path)
    font = themes["themes"][spec["style"]].get("font") or FONT
    _, note = resolve_font(font, spec.get("target") or "google")
    if note:
        print(note)
    return path


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="backslashreplace")
    try:
        path = _run(argv)
    except SpecError as exc:
        print("Таблицу собрать не удалось:", file=sys.stderr)
        for error in exc.errors:
            print(f"- {error}", file=sys.stderr)
        return 2
    print(f"Готово: {path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
