"""Чтение файла .xlsx по частям и точечная правка байтов.

Файл .xlsx — это zip-архив из частей (листы, стили, диаграммы и так далее). Здесь архив
читается целиком в память, части отдаются как байты, а записывается копия, в которой
нетронутые части совпадают с исходными байт в байт и стоят в том же порядке.

Правка частей идёт только вставкой и заменой байтов по позициям тегов (`tags` + `splice`).
XML никогда не пересобирается заново: сборка заново теряет объявления пространств имён
(например, `mc:Ignorable`), и Excel после этого предлагает «восстановить» файл.

Файлы, которые оформить нельзя (пароль, .xls, .xlsm, .xlsb, цифровая подпись, пустой или
повреждённый файл), дают исключение `Unsupported` с причиной и советом для человека.
"""
import os
import posixpath
import re
import tempfile
import time
import zipfile
import zlib
from collections import namedtuple
from pathlib import Path
from urllib.parse import unquote
from xml.parsers import expat

OLE_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")
ENCRYPTED_MARK = "EncryptedPackage".encode("utf-16-le")
NS_SEP = "\x1f"

Tag = namedtuple("Tag", "name attrs start end depth")
Tag.__doc__ = """Элемент XML: имя без префикса, атрибуты, байтовые границы всего элемента [start, end), глубина (корень — 0).

Атрибуты без пространства имён лежат под своим именем (`s`, `r`), атрибуты с пространством имён —
под `{адрес}имя` (например, `{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id`)."""

SheetRef = namedtuple("SheetRef", "name part hidden")
Rel = namedtuple("Rel", "id type target external")

_TAG_END = re.compile(rb"""(?:[^>"']|"[^"]*"|'[^']*')*>""")


class Unsupported(Exception):
    """Файл нельзя оформить. `reason` — что не так, `advice` — что сделать человеку."""

    def __init__(self, reason, advice):
        super().__init__(reason + " " + advice)
        self.reason = reason
        self.advice = advice


DAMAGED_ADVICE = ("Откройте файл в Excel или Google Таблицах; если он открывается, сохраните его "
                  "заново как .xlsx и пришлите снова.")


def _damaged(detail=""):
    reason = "Файл повреждён: его не получается открыть как таблицу Excel."
    if detail:
        reason += " " + detail
    return Unsupported(reason, DAMAGED_ADVICE)


# --- байты и теги ---

def start_tag_end(data, pos):
    """Позиция сразу после `>` открывающего тега, который начинается в `pos` (кавычки учитываются)."""
    m = _TAG_END.match(data, pos)
    if not m:
        raise ValueError("незакрытый тег в позиции %d" % pos)
    return m.end()


def _local(name):
    return name.rsplit(NS_SEP, 1)[-1]


def _attr_key(name):
    if NS_SEP in name:
        uri, local = name.rsplit(NS_SEP, 1)
        return "{%s}%s" % (uri, local)
    return name


def tags(data):
    """Все элементы XML по порядку открывающих тегов. Префиксы (`x:c`) у имён снимаются.

    Позиции — байтовые смещения в `data`: `data[t.start:t.end]` — элемент целиком,
    от `<` открывающего тега до `>` закрывающего (или самого `/>`).
    """
    parser = expat.ParserCreate(namespace_separator=NS_SEP)
    found = []
    stack = []

    def start(name, attrs):
        idx = parser.CurrentByteIndex
        stack.append(len(found))
        found.append([_local(name), {_attr_key(k): v for k, v in attrs.items()}, idx, None, len(stack) - 1])

    def end(name):
        idx = parser.CurrentByteIndex
        rec = found[stack.pop()]
        head_end = start_tag_end(data, rec[2])
        if data[head_end - 2:head_end] == b"/>":  # пустой элемент <a/>
            rec[3] = head_end
        else:  # событие конца стоит на «</» закрывающего тега
            rec[3] = data.index(b">", idx) + 1

    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.Parse(data, True)
    for rec in found:
        yield Tag(*rec)


def splice(data, edits):
    """Замена байтов: edits = [(начало, конец, новые байты)], `data[начало:конец]` заменяется.

    Вставка — когда начало равно концу. Участки не должны пересекаться; вставки в одну точку
    идут в том порядке, в каком переданы.
    """
    order = sorted(range(len(edits)), key=lambda i: (edits[i][0], edits[i][1], i))
    out = []
    pos = 0
    for i in order:
        s, e, new = edits[i]
        if s < pos or e < s or e > len(data):
            raise ValueError("правки пересекаются или выходят за границы: (%d, %d)" % (s, e))
        out.append(data[pos:s])
        out.append(new)
        pos = e
    out.append(data[pos:])
    return b"".join(out)


# --- адреса ячеек ---

def col_letters(n):
    """Номер колонки → буквы: 1 → A, 28 → AB."""
    s = ""
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def col_number(letters):
    """Буквы колонки → номер: A → 1, AB → 28."""
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n


# --- пути внутри архива ---

def rels_name(part):
    """Имя части со связями для `part` ("" — сам пакет)."""
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def resolve_target(part, target):
    """Путь части, на которую ссылается связь из `part`."""
    target = unquote(target)
    if target.startswith("/"):
        return posixpath.normpath(target[1:])
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def _check_encoding(name, data):
    if not (name.endswith(".xml") or name.endswith(".rels")):
        return
    head = data[:200]
    bad = head.startswith((b"\xff\xfe", b"\xfe\xff"))
    m = re.match(rb"""\s*<\?xml[^>]*?encoding\s*=\s*["']([^"']+)["']""", head.lstrip(b"\xef\xbb\xbf"))
    if m and m.group(1).lower() not in (b"utf-8", b"utf8"):
        bad = True
    if not bad:
        try:
            data.decode("utf-8")
        except UnicodeDecodeError:
            bad = True
    if bad:
        raise Unsupported(
            "Часть файла (%s) записана в необычной кодировке, такой файл оформить нельзя без риска потерь." % name,
            "Откройте файл в Excel или Google Таблицах, сохраните его заново как .xlsx и пришлите снова.")


# --- пакет ---

class Package:
    """Открытый .xlsx: части по порядку, их байты и сведения из архива."""

    def __init__(self, path, infos, data):
        self.path = path
        self._infos = infos  # имя -> ZipInfo исходного архива (None у новых частей)
        self._order = list(infos)
        self._data = data

    def names(self):
        return list(self._order)

    def read(self, name):
        return self._data[name]

    def replace(self, name, data):
        if name not in self._data:
            raise KeyError(name)
        self._data[name] = bytes(data)

    def add(self, name, data):
        if name in self._data:
            raise ValueError("часть %s уже есть в файле" % name)
        self._order.append(name)
        self._infos[name] = None
        self._data[name] = bytes(data)

    # связи и типы

    def rels(self, part):
        """Связи части `part` ("" — пакет). Цели уже приведены к путям внутри архива."""
        rn = rels_name(part)
        if rn not in self._data:
            return []
        out = []
        for t in tags(self._data[rn]):
            if t.name == "Relationship":
                external = t.attrs.get("TargetMode") == "External"
                target = t.attrs.get("Target", "")
                out.append(Rel(t.attrs.get("Id"), t.attrs.get("Type", ""),
                               target if external else resolve_target(part, target), external))
        return out

    def content_types(self):
        """(переопределения по имени части, типы по расширению)."""
        over, default = {}, {}
        for t in tags(self._data.get("[Content_Types].xml", b"<Types/>")):
            if t.name == "Override":
                over[t.attrs.get("PartName", "").lstrip("/")] = t.attrs.get("ContentType", "")
            elif t.name == "Default":
                default[t.attrs.get("Extension", "").lower()] = t.attrs.get("ContentType", "")
        return over, default

    def content_type(self, name):
        over, default = self.content_types()
        if name in over:
            return over[name]
        return default.get(posixpath.splitext(name)[1].lstrip(".").lower(), "")

    def workbook_part(self):
        for r in self.rels(""):
            if r.type.endswith("/officeDocument") and not r.external:
                return r.target
        return None

    def sheets(self):
        wb = self.workbook_part()
        targets = {r.id: r.target for r in self.rels(wb) if not r.external}
        out = []
        for t in tags(self._data[wb]):
            if t.name == "sheet" and t.depth == 2:
                rid = next((v for k, v in t.attrs.items() if k.startswith("{") and k.endswith("}id")), None)
                out.append(SheetRef(t.attrs.get("name", ""), targets.get(rid),
                                    t.attrs.get("state", "visible") in ("hidden", "veryHidden")))
        return out

    # запись

    def save(self, path):
        """Записать копию. Поверх исходного файла не пишет никогда."""
        dst = Path(path)
        if dst.resolve() == self.path or (dst.exists() and os.path.samefile(dst, self.path)):
            raise ValueError("Копию нельзя записать поверх исходного файла: %s" % dst)
        now = time.localtime()[:6]
        fd, tmp = tempfile.mkstemp(prefix=".copy_", suffix=".xlsx", dir=str(dst.resolve().parent))
        os.close(fd)
        try:
            with zipfile.ZipFile(tmp, "w") as z:
                for name in self._order:
                    old = self._infos[name]
                    if old is None:
                        zi = zipfile.ZipInfo(name, now)
                        zi.compress_type = zipfile.ZIP_DEFLATED
                        zi.external_attr = 0o644 << 16
                    else:
                        zi = zipfile.ZipInfo(name, old.date_time)
                        zi.compress_type = old.compress_type
                        zi.external_attr = old.external_attr
                        zi.create_system = old.create_system
                        zi.comment = old.comment
                    z.writestr(zi, self._data[name])
            os.replace(tmp, dst)
        except BaseException:
            if os.path.exists(tmp):
                os.unlink(tmp)
            raise


def open_package(path):
    """Открыть .xlsx. Неподдерживаемый или повреждённый файл даёт `Unsupported`."""
    p = Path(path)
    if not p.is_file():
        raise Unsupported("Файл не найден: %s." % p.name, "Проверьте, что файл на месте, и пришлите его снова.")
    raw = p.read_bytes()
    suffix = p.suffix.lower()
    if not raw:
        raise Unsupported("Файл пустой: в нём нет ни одного байта.",
                          "Пришлите файл ещё раз: похоже, он не докачался или не сохранился.")
    if raw.startswith(OLE_SIGNATURE):
        if ENCRYPTED_MARK in raw:
            raise Unsupported("Файл защищён паролем, поэтому его нельзя открыть и оформить.",
                              "Откройте файл в Excel, снимите пароль и пришлите файл снова.")
        raise Unsupported("Это файл старого формата Excel (.xls), а оформить можно только .xlsx.",
                          "Откройте его в Excel или Google Таблицах, сохраните как .xlsx и пришлите снова.")
    _refuse_by_suffix(suffix)
    try:
        with zipfile.ZipFile(p) as z:
            infos = z.infolist()
            names = [i.filename for i in infos]
            if len(set(names)) != len(names):
                raise _damaged()
            data = {i.filename: z.read(i.filename) for i in infos}
    except Unsupported:
        raise
    except (zipfile.BadZipFile, zipfile.LargeZipFile, zlib.error, EOFError, OSError, ValueError,
            NotImplementedError, RuntimeError, LookupError, MemoryError):
        # повреждённое сжатие, неверная контрольная сумма, зашифрованная часть, неизвестный способ сжатия
        raise _damaged() from None
    _refuse_by_content(names, data)
    for n in names:
        _check_encoding(n, data[n])
    pkg = Package(p.resolve(), {i.filename: i for i in infos}, data)
    try:
        pkg.content_types()
        wb = pkg.workbook_part()
        if wb not in data:
            raise _damaged()
        pkg.sheets()
    except (expat.ExpatError, ValueError, KeyError):
        raise _damaged() from None
    return pkg


def _refuse_by_suffix(suffix):
    if suffix in (".xlsm", ".xltm"):
        raise _macros()
    if suffix == ".xlsb":
        raise _binary()


def _macros():
    return Unsupported(
        "В файле есть макросы (.xlsm), а оформить можно только обычную книгу .xlsx: макросы при этом "
        "потерялись бы или перестали работать.",
        "Сохраните копию как .xlsx («Книга Excel», без макросов) и пришлите её; макросы останутся "
        "в вашем исходном файле.")


def _binary():
    return Unsupported("Это двоичная книга Excel (.xlsb), её внутреннее устройство оформить нельзя.",
                       "Сохраните файл как .xlsx («Книга Excel») и пришлите снова.")


def _refuse_by_content(names, data):
    if any(n.startswith("_xmlsignatures/") for n in names):
        raise Unsupported(
            "Файл подписан цифровой подписью: любое изменение, даже оформление, сломает подпись.",
            "Если подпись не нужна, удалите её в Excel, сохраните файл как .xlsx и пришлите снова; "
            "если нужна, оформляйте таблицу до подписания.")
    ct = data.get("[Content_Types].xml", b"")
    if any(n.lower().endswith("vbaproject.bin") for n in names) or b"macroEnabled" in ct:
        raise _macros()
    if any(n.lower().endswith("workbook.bin") for n in names) or b"sheet.binary" in ct:
        raise _binary()
    if "[Content_Types].xml" not in data:
        raise _damaged()
