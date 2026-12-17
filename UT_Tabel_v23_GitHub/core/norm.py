"""Нормализация «грязных» значений: ФИО, табельные номера, коды, часы, репозиторий."""
import re
import datetime as dt

# Латинские буквы, похожие на кириллицу (A→А, C→С и т.д.)
LAT2CYR = str.maketrans("ABCEHKMOPTXYabcehkmoptxy", "АВСЕНКМОРТХУавсенкмортху")


def text(v) -> str:
    """Любое значение ячейки → строка без лишних пробелов."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).replace("\xa0", " ").replace("\n", " ").strip()
    return re.sub(r"\s+", " ", s)


def fio(v) -> str:
    """ФИО для сравнения: верхний регистр, ё→е, без точек и двойных пробелов."""
    s = text(v)
    s = re.split(r"[\d(]", s, maxsplit=1)[0]  # «ФИО (12.03.1985)» / «ФИО 12.03.1985г.» — дату отрезаем
    s = s.upper().replace("Ё", "Е").translate(LAT2CYR)
    s = re.sub(r"[^А-ЯA-Z\- ]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def tab(v) -> str:
    """Табельный номер к виду 00С2-XXXXX.
    Исправляет латинскую C, буквы О вместо нулей, пробелы, «12345.0».
    Номер из одних цифр оставляем как есть — его сопоставим с эталоном позже."""
    s = text(v).upper().replace(" ", "")
    if not s:
        return ""
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    s = s.translate(LAT2CYR)
    m = re.fullmatch(r"([0О]{2})([0-9А-Я]{2})-?(\d+)", s)
    if m:
        pre = m.group(1).replace("О", "0")
        if m.group(2).isdigit():  # чисто цифровой номер (0000014344) пишется без дефиса, как в табеле
            return f"{pre}{m.group(2)}{m.group(3)}"
        return f"{pre}{m.group(2)}-{m.group(3)}"
    return s


def tab_variants(t: str) -> list:
    """Варианты для поиска «старого» номера без префикса: 12345 → 00С2-XXXXX."""
    out = []
    if t.isdigit():
        out.append("00С2-" + t.zfill(5))
        out.append(t.zfill(10))
    return out


def code(v) -> str:
    """Код вида времени: верхний регистр, кириллица, без пробелов. «ДП/10» → «ДП»."""
    s = text(v).upper().translate(LAT2CYR).replace(" ", "")
    if "/" in s:
        s = s.split("/")[0]
    return s


def hours(v):
    """Часы → число или None."""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = text(v).replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


MASK_NG = re.compile(r"\d{3}-\d{7}\.\d{4}-\d{2}\.\d{3}")
MASK_SHPZ = re.compile(r"\d{2}\.\d\.\d{2}\.\d{2}\.\d{3}")


def repo(v) -> str:
    """Вытаскивает маску из ячейки репозитория: убирает пробелы и «хвосты» в скобках."""
    s = text(v)
    m = MASK_NG.search(s) or MASK_SHPZ.search(s)
    if m:
        return m.group(0)
    return s


def is_mask(s: str) -> bool:
    return bool(MASK_NG.fullmatch(s) or MASK_SHPZ.fullmatch(s))


def to_date(v):
    """Ячейка → datetime.date или None (понимает 10.11.2026, 2026-11-10, даты Excel)."""
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = text(v)
    for f in ("%d.%m.%Y", "%Y-%m-%d", "%d.%m.%y", "%Y-%m-%d %H:%M:%S", "%d.%m.%Y %H:%M:%S"):
        try:
            return dt.datetime.strptime(s[:19], f).date()
        except ValueError:
            pass
    m = re.match(r"(\d{1,2})\.(\d{1,2})\.(\d{2,4})", s)
    if m:
        d, mo, y = map(int, m.groups())
        y = y + 2000 if y < 100 else y
        try:
            return dt.date(y, mo, d)
        except ValueError:
            return None
    return None


def low(v) -> str:
    """Для сравнения заголовков: нижний регистр, ё→е, без лишних пробелов."""
    return text(v).lower().replace("ё", "е")
