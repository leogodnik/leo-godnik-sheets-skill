"""Единая проверка стиля: читаемость текста и допустимые шрифты."""
from __future__ import annotations

import argparse
import colorsys
import functools
import html
import json
import re
import sys
from collections import Counter
from pathlib import Path

MIN_TEXT_CONTRAST = 4.5
FONTS_PATH = Path(__file__).resolve().parent.parent / "references" / "fonts.json"
DEFAULT_FONT = "Inter"
TITLE_STYLES = ("band", "plain", "block", "serif")
COLOR_KEYS = ("page", "band", "band_ink", "section", "section_ink", "tint", "tile", "tile_ink", "ink",
              "muted", "line", "chart", "positive", "negative")
LIST_LENGTH = {"section": 3, "tint": 3, "chart": 4}
HEX = re.compile(r"#[0-9A-Fa-f]{6}")
TARGET_NAMES = {"google": "Google Таблиц", "excel": "Excel"}


def _channels(color):
    c = color.lstrip("#")[-6:]
    return [int(c[i:i + 2], 16) / 255 for i in (0, 2, 4)]


def _lum(color):
    out = [v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4 for v in _channels(color)]
    return 0.2126 * out[0] + 0.7152 * out[1] + 0.0722 * out[2]


def contrast(a: str, b: str) -> float:
    """Контраст двух цветов по WCAG: от 1 до 21."""
    hi, lo = sorted((_lum(a), _lum(b)), reverse=True)
    return (hi + 0.05) / (lo + 0.05)


def _hex(r, g, b):
    return "#" + "".join(f"{min(255, max(0, round(v * 255))):02X}" for v in (r, g, b))


def fit_color(color: str, against: list[str], minimum: float = MIN_TEXT_CONTRAST) -> str:
    """Сдвигает светлоту цвета (HSL) шагом 1 %, пока контраст со всеми фонами не дойдёт до minimum.

    Сначала идёт в сторону, противоположную фонам, потом в другую. Если ни один оттенок не подходит,
    поднимает ValueError."""
    def ok(c):
        return all(contrast(c, bg) >= minimum for bg in against)

    color = "#" + color.lstrip("#").upper()
    if ok(color):
        return color
    r, g, b = _channels(color)
    h, light, s = colorsys.rgb_to_hls(r, g, b)
    mean_bg = sum(_lum(bg) for bg in against) / len(against)
    first = -1 if mean_bg > _lum(color) else 1
    for direction in (first, -first):
        for step in range(1, 101):
            value = light + direction * step / 100
            candidate = _hex(*colorsys.hls_to_rgb(h, min(1, max(0, value)), s))
            if ok(candidate):
                return candidate
            if value <= 0 or value >= 1:
                break
    raise ValueError(f"Для цвета {color} нет оттенка с контрастом {minimum} на всех заданных фонах.")


def text_pairs(style: dict) -> list[tuple[str, str, str, str]]:
    """Пары «текст на фоне», которые рисует сборщик: имя и цвет текста, имя и цвет фона."""
    c = style["colors"]
    pairs = []
    kind = style.get("title_style")
    if kind in ("band", "block"):
        pairs.append(("band_ink", c["band_ink"], "band", c["band"]))
    elif kind == "plain":
        pairs.append(("band", c["band"], "page", c["page"]))
    for sec in c["section"]:
        pairs.append(("section_ink", c["section_ink"], "section", sec))
    pairs.append(("tile_ink", c["tile_ink"], "tile", c["tile"]))
    if c["tile_ink"].upper() != "#FFFFFF":
        pairs.append(("muted", c["muted"], "tile", c["tile"]))  # подпись плашки
    backgrounds = [("page", c["page"])]
    if c.get("card"):
        backgrounds.append(("card", c["card"]))
    backgrounds += [("tint", t) for t in c["tint"]]
    for ink in ("ink", "muted", "positive", "negative"):
        for bg_name, bg in backgrounds:
            pairs.append((ink, c[ink], bg_name, bg))
    seen, out = set(), []
    for pair in pairs:
        if (pair[0], pair[1], pair[2], pair[3]) not in seen:
            seen.add((pair[0], pair[1], pair[2], pair[3]))
            out.append(pair)
    return out


def check_style(style: dict) -> list[str]:
    """Ошибки стиля по-русски; пустой список значит «всё верно»."""
    errors = []
    if not isinstance(style, dict):
        return ["Стиль должен быть набором полей."]
    for key in ("description", "font_note", "font"):
        if not isinstance(style.get(key), str) or not style.get(key):
            errors.append(f"Поле «{key}» не заполнено: нужен текст.")
    if style.get("title_style") not in TITLE_STYLES:
        errors.append(f"Поле «title_style» должно быть одним из: {', '.join(TITLE_STYLES)}.")
    if not isinstance(style.get("spaced"), bool):
        errors.append("Поле «spaced» должно быть true или false.")
    colors = style.get("colors")
    if not isinstance(colors, dict):
        return errors + ["Поле «colors» не заполнено: нужен набор цветов."]
    broken = False
    for key in COLOR_KEYS:
        if key not in colors:
            errors.append(f"Нет цвета «{key}».")
            broken = True
        elif key in LIST_LENGTH:
            value = colors[key]
            if not isinstance(value, list) or len(value) != LIST_LENGTH[key] or \
                    not all(isinstance(x, str) and HEX.fullmatch(x) for x in value):
                errors.append(f"Цвет «{key}»: нужен список из {LIST_LENGTH[key]} цветов вида #RRGGBB.")
                broken = True
        elif not isinstance(colors[key], str) or not HEX.fullmatch(colors[key]):
            errors.append(f"Цвет «{key}» записан не как #RRGGBB: {colors[key]!r}.")
            broken = True
    if "card" in colors and not (isinstance(colors["card"], str) and HEX.fullmatch(colors["card"])):
        errors.append(f"Цвет «card» записан не как #RRGGBB: {colors['card']!r}.")
        broken = True
    if broken or style.get("title_style") not in TITLE_STYLES:
        return errors
    for ink_name, ink, bg_name, bg in text_pairs(style):
        ratio = contrast(ink, bg)
        if ratio < MIN_TEXT_CONTRAST:
            shown = f"{ratio:.2f}".replace(".", ",")
            errors.append(f"Текст «{ink_name}» {ink} на фоне «{bg_name}» {bg}: контраст {shown}, "
                          f"нужно не меньше 4,5.")
    return errors


@functools.lru_cache(maxsize=None)
def _default_fonts():
    return json.loads(FONTS_PATH.read_text(encoding="utf-8"))


def load_fonts(path=None):
    if path is None:
        return _default_fonts()
    return json.loads(Path(path).read_text(encoding="utf-8"))


def resolve_font(name: str | None, target: str) -> tuple[str, str | None]:
    """Шрифт для файла под target ('google' или 'excel') и фраза о замене (или None)."""
    if not name:
        return DEFAULT_FONT, None
    data = load_fonts()
    info = data["fonts"].get(name)
    where = TARGET_NAMES.get(target, target)
    if name in data.get("bad_zero", ()) or name in data.get("dropped", {}) or info is None:
        why = ("у него ноль с точкой или чертой" if name in data.get("bad_zero", ())
               else "его нет в списке проверенных шрифтов")
        return DEFAULT_FONT, f"Шрифт «{name}» не подходит ({why}): взят {DEFAULT_FONT}."
    if info.get(target):
        return name, None
    like = info["like"]
    return like, f"Шрифта «{name}» нет в {where}: взят {like}."


# --- Свой стиль по образцу ---

class StyleError(ValueError):
    """Ошибка работы со стилем; текст написан для человека."""


STYLE_DIR = ".leo-sheets"
STYLE_FILE = "style.json"
IMAGE_SUFFIXES = (".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp")
GENERIC_FAMILIES = {"serif", "sans-serif", "monospace", "cursive", "fantasy", "system-ui", "inherit", "initial",
                    "unset", "ui-sans-serif", "ui-serif", "-apple-system", "blinkmacsystemfont"}
MAX_CELLS = 20000
POSITIVE, NEGATIVE = "#2E7D4F", "#B3402E"
DARK_INK = ("#111111", "#000000")


def style_path(path: str | None = None) -> Path:
    """Где лежит сохранённый свой стиль: по умолчанию ~/.leo-sheets/style.json, вне папки навыка."""
    return Path(path).expanduser() if path else Path.home() / STYLE_DIR / STYLE_FILE


def _norm(color, what="цвет"):
    text = str(color).strip()
    if re.fullmatch(r"[0-9A-Fa-f]{6}", text):
        text = "#" + text
    if re.fullmatch(r"#[0-9A-Fa-f]{3}", text):
        text = "#" + "".join(ch * 2 for ch in text[1:])
    if not HEX.fullmatch(text):
        raise StyleError(f"Не понимаю {what} «{color}»: нужен вид #RRGGBB, например #0B5FFF.")
    return text.upper()


def _mix(top: str, base: str, share: float) -> str:
    """Цвет top с долей share поверх base."""
    a, b = _channels(top), _channels(base)
    return _hex(*(x * share + y * (1 - share) for x, y in zip(a, b)))


def _hsl(color):
    r, g, b = _channels(color)
    h, light, s = colorsys.rgb_to_hls(r, g, b)
    return h, s, light


def _from_hsl(h, s, light):
    return _hex(*colorsys.hls_to_rgb(h, light, s))


def _is_dark(color):
    return contrast(color, "#FFFFFF") > contrast(color, "#000000")


def _readable(fg, backgrounds, notes, label, minimum=MIN_TEXT_CONTRAST):
    """fit_color, который записывает фразу, если цвет пришлось менять."""
    out = fit_color(fg, backgrounds, minimum)
    if out != fg.upper():
        notes.append(f"{label} {fg.upper()} слабо читается, взят {out}.")
    return out


def make_style(main: str, accents: list[str] | None = None, page: str = "#FFFFFF", font: str | None = None,
               title_style: str | None = None, spaced: bool = False,
               description: str = "Свой стиль") -> tuple[dict, list[str]]:
    """Собирает стиль из фирменного цвета. Возвращает стиль и фразы о том, что пришлось заменить."""
    try:
        return _make_style(main, accents, page, font, title_style, spaced, description)
    except StyleError:
        raise
    except ValueError:
        raise StyleError(f"Для страницы цвета {page} не нашёлся читаемый цвет текста: "
                         "выберите страницу светлее или темнее.")


def _make_style(main: str, accents: list[str] | None = None, page: str = "#FFFFFF", font: str | None = None,
               title_style: str | None = None, spaced: bool = False,
               description: str = "Свой стиль") -> tuple[dict, list[str]]:
    notes: list[str] = []
    main = _norm(main, "основной цвет")
    page = _norm(page, "цвет страницы")
    accents = [_norm(a, "цвет-акцент") for a in (accents or [])]
    if title_style is not None and title_style not in TITLE_STYLES:
        raise StyleError(f"Вид заголовка «{title_style}» не существует. Доступны: {', '.join(TITLE_STYLES)}.")

    dark_page = _is_dark(page)
    h, s, _ = _hsl(main)
    ink = _from_hsl(h, min(s, 0.35), 0.92 if dark_page else 0.15)

    reads_on_page = contrast(main, page) >= MIN_TEXT_CONTRAST
    kind = title_style or ("plain" if reads_on_page else "band")

    band = main
    if kind == "plain" and not reads_on_page:
        band = fit_color(main, [page])
        notes.append(f"Цвет {main} плохо читается на странице {page}: для заголовка взят оттенок {band}.")
    if contrast("#FFFFFF", band) >= MIN_TEXT_CONTRAST:
        band_ink = "#FFFFFF"
    else:
        band_ink = next((d for d in DARK_INK if contrast(d, band) >= MIN_TEXT_CONTRAST), None)
        if band_ink is None:
            shaded = fit_color(band, ["#FFFFFF"])
            notes.append(f"Белый и тёмный текст на цвете {band} не читаются: заливка шапки {shaded}.")
            band, band_ink = shaded, "#FFFFFF"

    section_ink = band_ink
    section = [fit_color(c, [section_ink]) for c in (main, accents[0] if accents else main, main)]
    reported = set()
    for original, fitted in zip((main, accents[0] if accents else main, main), section):
        if original != fitted and original not in reported:
            reported.add(original)
            notes.append(f"Цвет {original} в полосе раздела слабо читается с текстом {section_ink}: взят {fitted}.")

    tint = _mix(main, page, 0.12)
    tile = _mix(main, page, 0.18)
    backgrounds = [page, tint, tile]
    ink = fit_color(ink, backgrounds)
    muted = fit_color(_mix(ink, page, 0.55), backgrounds)
    line = _mix(ink, page, 0.15)

    chart, seen = [], set()
    for color in [main, *accents]:
        if color != main and contrast(color, page) < 1.6:
            notes.append(f"Цвет {color} сливается со страницей {page}: на диаграммах он не использован.")
            continue
        if color not in seen:
            seen.add(color)
            chart.append(color)
    for share in (0.6, 0.35, 0.8, 0.2, 0.9):  # светлые оттенки основного цвета
        if len(chart) >= 4:
            break
        shade = _mix(main, "#FFFFFF", share)
        if shade not in seen:
            seen.add(shade)
            chart.append(shade)
    chart = chart[:4]

    colors = {
        "page": page, "band": band, "band_ink": band_ink, "section": section, "section_ink": section_ink,
        "tint": [tint] * 3, "tile": tile, "tile_ink": ink, "ink": ink, "muted": muted, "line": line,
        "chart": chart, "positive": fit_color(POSITIVE, [page, tint]), "negative": fit_color(NEGATIVE, [page, tint]),
    }
    chosen, why = resolve_font(font, "google")
    if why:
        notes.append(why)
    _, why_excel = resolve_font(chosen, "excel")
    if why_excel:
        notes.append(why_excel)
    font_note = f"{chosen}, заголовок {'прописными' if spaced else 'обычным начертанием'}"
    style = {"description": description, "font_note": font_note, "font": chosen, "title_style": kind,
             "spaced": bool(spaced), "colors": colors}
    errors = check_style(style)
    if errors:
        raise StyleError("Стиль не получился читаемым: " + " ".join(errors))
    return style, notes


# --- Чтение образца ---

def _rank(counter: Counter) -> list[list]:
    total = sum(counter.values()) or 1

    def neutral(color):
        return _hsl(color)[1] < 0.08

    items = sorted(counter.items(), key=lambda kv: (-kv[1], neutral(kv[0]), kv[0]))
    return [[color, round(count / total, 3)] for color, count in items]


def _font_family(value):
    for part in value.split(","):
        name = part.strip().strip("'\" ")
        if name and name.lower() not in GENERIC_FAMILIES:
            return name
    return None


def _extract_xlsx(path):
    from openpyxl import load_workbook
    try:
        wb = load_workbook(path, read_only=False)
    except Exception as exc:  # файл не читается как таблица
        raise StyleError(f"Не удалось открыть файл «{path.name}» как таблицу: {exc}.")
    colors, fonts, seen = Counter(), Counter(), 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                seen += 1
                if seen > MAX_CELLS:
                    break
                if cell.fill is not None and cell.fill.fill_type == "solid":
                    rgb = cell.fill.fgColor.rgb if cell.fill.fgColor.type == "rgb" else None
                    if isinstance(rgb, str) and re.fullmatch(r"[0-9A-Fa-f]{8}", rgb):
                        colors["#" + rgb[2:].upper()] += 1
                if cell.value is None:
                    continue
                font = cell.font
                if font is not None:
                    if font.name:
                        fonts[font.name] += 1
                    rgb = font.color.rgb if font.color is not None and font.color.type == "rgb" else None
                    if isinstance(rgb, str) and re.fullmatch(r"[0-9A-Fa-f]{8}", rgb):
                        colors["#" + rgb[2:].upper()] += 1
    return {"colors": _rank(colors), "fonts": [name for name, _ in fonts.most_common()]}


def _extract_text(path):
    try:
        text = path.read_text(encoding="utf-8-sig", errors="replace")
    except OSError as exc:
        raise StyleError(f"Не удалось прочитать файл «{path.name}»: {exc.strerror or exc}.")
    colors = Counter()
    for match in re.finditer(r"#(?:[0-9A-Fa-f]{6}|[0-9A-Fa-f]{3})\b", text):
        colors[_norm(match.group(0))] += 1
    for r, g, b in re.findall(r"rgba?\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})", text):
        colors[_hex(*(min(255, int(v)) / 255 for v in (r, g, b)))] += 1
    fonts = Counter()
    for value in re.findall(r"font-family\s*:\s*([^;}\"]+(?:'[^']*'[^;}\"]*)*)", text, re.I):
        name = _font_family(html.unescape(value))
        if name:
            fonts[name] += 1
    return {"colors": _rank(colors), "fonts": [name for name, _ in fonts.most_common()]}


def _extract_image(path):
    try:
        from PIL import Image
    except ImportError:
        raise StyleError("Чтобы взять цвета с картинки, нужен дополнительный модуль Pillow, а на этом "
                         "компьютере его нет. Пришлите образец файлом .xlsx, .css или .html "
                         "либо назовите фирменные цвета кодами.")
    try:
        with Image.open(path) as img:
            img = img.convert("RGB")
            img.thumbnail((96, 96))
            pixels = list(img.getdata())
    except Exception as exc:
        raise StyleError(f"Не удалось открыть картинку «{path.name}»: {exc}.")
    colors = Counter(_hex(*(min(255, (v // 16 * 16 + 8)) / 255 for v in px)) for px in pixels)
    return {"colors": _rank(Counter(dict(colors.most_common(12)))), "fonts": []}


def extract(path: Path) -> dict:
    """Цвета (с долей) и шрифты из образца: .xlsx, .css, .html или картинки."""
    path = Path(path)
    if not path.exists():
        raise StyleError(f"Файл «{path}» не найден.")
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        return _extract_xlsx(path)
    if suffix in (".css", ".html", ".htm", ".svg"):
        return _extract_text(path)
    if suffix in IMAGE_SUFFIXES:
        return _extract_image(path)
    raise StyleError(f"Файлы вида «{suffix or path.name}» я не читаю. Подойдут .xlsx, .css, .html и картинки.")


# --- Сохранение ---

def save_style(style: dict, path=None) -> Path:
    errors = check_style(style)
    if errors:
        raise StyleError("Такой стиль сохранить нельзя: " + " ".join(errors))
    target = style_path(path)
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(json.dumps(style, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    except OSError as exc:
        raise StyleError(f"Не удалось записать стиль в «{target}»: {exc.strerror or exc}.")
    return target


def load_style(path=None) -> dict:
    target = style_path(path)
    try:
        text = target.read_text(encoding="utf-8-sig")
    except FileNotFoundError:
        raise StyleError(f"Сохранённого стиля нет: файла «{target}» не существует.")
    except (OSError, UnicodeDecodeError) as exc:
        raise StyleError(f"Не удалось прочитать стиль «{target}»: {getattr(exc, 'strerror', None) or exc}.")
    try:
        style = json.loads(text)
    except ValueError:
        raise StyleError(f"Файл стиля «{target}» повреждён: его не получается разобрать.")
    errors = check_style(style)
    if errors:
        raise StyleError(f"Стиль в «{target}» не подходит: " + " ".join(errors))
    return style


# --- Карточка ---

CARD_FONT = "system-ui,-apple-system,'Segoe UI',Roboto,Arial,sans-serif"
CARD_TILES = (("Доход", "248"), ("Расход", "163"), ("Остаток", "85"))
CARD_BARS = (55, 80, 65, 100)  # высота столбцов, в процентах
CARD_MONTHS = ("Янв", "Фев", "Мар")
CARD_ROWS = (("Продажи", ("82", "91", "75")), ("Услуги", ("34", "28", "46")))


def card_html(style: dict, number: int | None = None) -> str:
    """Карточка стиля одним блоком HTML со встроенными стилями."""
    c = style["colors"]
    spacing = "letter-spacing:.08em;text-transform:uppercase;" if style["spaced"] else ""
    tiles = "".join(
        f'<div style="flex:1;background:{c["tile"]};color:{c["tile_ink"]};border:1px solid {c["line"]};'
        f'padding:5px 6px"><div style="font-size:9px;{spacing}">{label}</div>'
        f'<b style="font-size:15px">{value}</b></div>'
        for label, value in CARD_TILES
    )
    bars = "".join(
        f'<div style="flex:1;height:{height}%;background:{color}"></div>'
        for height, color in zip(CARD_BARS, c["chart"])
    )
    head = '<div style="flex:1.4"></div>' + "".join(
        f'<div style="flex:1;background:{color};color:{c["section_ink"]};padding:3px 0;text-align:center;'
        f'font-size:10px;{spacing}">{month}</div>'
        for month, color in zip(CARD_MONTHS, c["section"])
    )
    rows = "".join(
        f'<div style="display:flex;gap:2px;margin-top:2px;text-align:center;background:{c["tint"][0] if i else c.get("card", c["page"])}">'
        f'<div style="flex:1.4;padding:3px 4px;text-align:left">{name}</div>'
        + "".join(f'<div style="flex:1;padding:3px 0">{v}</div>' for v in values)
        + "</div>"
        for i, (name, values) in enumerate(CARD_ROWS)
    )
    title = html.escape(f'{number}. {style["description"]}' if number is not None else style["description"])
    font = html.escape(f'Шрифт: {style["font_note"]}')
    # в стилях-дашбордах заголовок стоит прямо на фоне страницы, без цветной шапки
    top, top_ink = (c["page"], c["band"]) if "card" in c else (c["band"], c["band_ink"])
    return (
        f'<div style="flex:1 1 190px;min-width:0;background:{c["page"]};color:{c["ink"]};'
        f'border:1px solid {c["line"]};border-radius:8px;overflow:hidden">'
        f'<div style="background:{top};color:{top_ink};padding:8px 10px;font-size:12px;'
        f'font-weight:700">{title}</div>'
        f'<div style="padding:8px 10px 10px">'
        f'<div style="display:flex;gap:5px">{tiles}</div>'
        f'<div style="display:flex;align-items:flex-end;gap:4px;height:40px;margin:8px 0;'
        f'border-bottom:1px solid {c["line"]}">{bars}</div>'
        f'<div style="display:flex;gap:2px">{head}</div>{rows}'
        f'<small>{font}</small>'
        f"</div></div>"
    )


# --- Образец таблицы ---

def sample_spec() -> dict:
    return {
        "title": "Образец стиля", "subtitle": "Так будут выглядеть ваши таблицы", "style": "custom",
        "target": "google", "currency": "₽", "lang": "ru",
        "blocks": [{
            "type": "table", "id": "sample", "title": "Продажи по месяцам", "total": True,
            "columns": [
                {"key": "month", "title": "Месяц", "format": "text"},
                {"key": "plan", "title": "План", "format": "money"},
                {"key": "fact", "title": "Факт", "format": "money"},
                {"key": "diff", "title": "Отклонение", "format": "delta", "formula": "{fact}-{plan}"},
            ],
            "rows": [["Январь", 100000, 112000], ["Февраль", 100000, 94000],
                     ["Март", 120000, 131000], ["Апрель", 120000, 108000]],
        }],
    }


def build_sample(style: dict, output: Path) -> Path:
    from build_sheet import SpecError, build_workbook, load_themes
    themes = load_themes()
    themes["themes"]["custom"] = style
    try:
        wb = build_workbook(sample_spec(), themes)
        output = Path(output)
        output.parent.mkdir(parents=True, exist_ok=True)
        wb.save(output)
    except SpecError as exc:
        raise StyleError("Образец собрать не удалось: " + " ".join(exc.errors))
    except OSError as exc:
        raise StyleError(f"Не удалось записать файл «{output}»: {exc.strerror or exc}.")
    return output


# --- Командная строка ---

class _Parser(argparse.ArgumentParser):
    def error(self, message):
        raise StyleError(f"Не удалось разобрать команду ({message}).")


def _parser():
    p = _Parser(description="Свой стиль таблиц: разбор образца, проверка, образец, сохранение.")
    sub = p.add_subparsers(dest="command", required=True, parser_class=_Parser)
    a = sub.add_parser("extract", help="цвета и шрифты из образца")
    a.add_argument("path")
    a = sub.add_parser("make", help="собрать стиль из фирменного цвета")
    a.add_argument("--main", required=True)
    a.add_argument("--accent", action="append", default=[])
    a.add_argument("--page", default="#FFFFFF")
    a.add_argument("--font")
    a.add_argument("--title-style", choices=TITLE_STYLES)
    a.add_argument("--spaced", action="store_true")
    a.add_argument("--description", default="Свой стиль")
    a.add_argument("-o", "--output", help="куда записать стиль (без этого ключа стиль выводится на экран)")
    a = sub.add_parser("check", help="проверить стиль")
    a.add_argument("path", nargs="?")
    a = sub.add_parser("sample", help="образец таблицы или карточка")
    a.add_argument("path", nargs="?")
    a.add_argument("-o", "--output", default="sample.xlsx")
    a.add_argument("--html", action="store_true", help="напечатать карточку вместо файла")
    a = sub.add_parser("save", help="сохранить стиль для всех будущих таблиц")
    a.add_argument("path")
    a.add_argument("--replace", action="store_true")
    a.add_argument("--to", help="куда сохранить (по умолчанию ~/.leo-sheets/style.json)")
    a = sub.add_parser("show", help="показать сохранённый стиль")
    a.add_argument("path", nargs="?")
    return p


def _show(style):
    c = style["colors"]
    lines = [style["description"], f"Шрифт: {style['font']} ({style['font_note']})", f"Заголовок: {style['title_style']}"]
    lines += [f"  {key}: {value}" for key, value in c.items()]
    return "\n".join(lines)


def _run(argv):
    args = _parser().parse_args(argv)
    if args.command == "extract":
        found = extract(Path(args.path))
        for color, share in found["colors"][:12]:
            print(f"{color}  {round(share * 100)}%")
        print("Шрифты: " + (", ".join(found["fonts"]) or "не найдены"))
    elif args.command == "make":
        style, notes = make_style(args.main, args.accent, args.page, args.font, args.title_style,
                                  args.spaced, args.description)
        if args.output:
            print(f"Готово: {save_style(style, args.output)}")
            for note in notes:
                print(note)
        else:
            print(json.dumps(style, ensure_ascii=False, indent=2))
            for note in notes:
                print(note, file=sys.stderr)
    elif args.command == "check":
        style = load_style(args.path)  # load_style уже проверяет стиль
        print(f"Стиль «{style['description']}» подходит: весь текст читается.")
    elif args.command == "sample":
        style = load_style(args.path)
        if args.html:
            print('<div style="display:flex;width:100%;box-sizing:border-box;'
                  f'font-family:{CARD_FONT};font-size:11px;line-height:1.3">{card_html(style)}</div>')
        else:
            print(f"Готово: {build_sample(style, Path(args.output))}")
    elif args.command == "save":
        style = load_style(args.path)
        target = style_path(args.to)
        if target.exists() and not args.replace:
            raise StyleError(f"Уже есть сохранённый стиль: {target}. Чтобы заменить его, добавьте --replace.")
        print(f"Сохранено: {save_style(style, target)}")
    elif args.command == "show":
        print(_show(load_style(args.path)))


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="backslashreplace")
    try:
        _run(argv)
    except StyleError as exc:
        print(f"Не получилось: {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
