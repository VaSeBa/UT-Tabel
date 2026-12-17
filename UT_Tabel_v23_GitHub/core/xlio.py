"""Открытие Excel-файлов только на чтение.

Файл сначала копируется во временную папку — оригинал (в т.ч. на сетевом диске)
не блокируется и не меняется. Зашифрованные файлы расшифровываются в памяти
перебором паролей из настроек. Чтение — python-calamine (xlsx, xlsm, xlsb, xls).
"""
import io
import os
import shutil
import tempfile
import zipfile
import xml.etree.ElementTree as ET

import msoffcrypto
import python_calamine as pc

OLE_SIGNATURE = b"\xd0\xcf\x11\xe0"
EXCEL_EXT = (".xlsx", ".xlsm", ".xlsb", ".xls")
BUILTIN_PW = []  # Passwords are entered locally.


class XlOpenError(Exception):
    """Файл не удалось открыть — причина в тексте."""


_TMP = None


def tmp_dir() -> str:
    global _TMP
    if _TMP is None:
        _TMP = tempfile.mkdtemp(prefix="UT_tabel_")
    return _TMP


def cleanup():
    global _TMP
    if _TMP and os.path.isdir(_TMP):
        shutil.rmtree(_TMP, ignore_errors=True)
    _TMP = None


def is_excel(name: str) -> bool:
    n = name.lower()
    return n.endswith(EXCEL_EXT) and not os.path.basename(n).startswith("~$")


class Book:
    """Открытая книга: имена листов и чтение листа в список строк."""

    def __init__(self, path: str, passwords=(), copy_first=True):
        self.path = path
        self.name = os.path.basename(path)
        self.password_used = None
        raw = self._read_bytes(path, copy_first)
        if raw[:4] == OLE_SIGNATURE:
            raw = self._decrypt(raw, list(dict.fromkeys([*passwords, *BUILTIN_PW])))
        self.modified = ""  # дата сохранения в свойствах книги, если есть
        try:
            with zipfile.ZipFile(io.BytesIO(raw)) as z:
                root = ET.fromstring(z.read("docProps/core.xml"))
                self.modified = root.findtext("{http://purl.org/dc/terms/}modified", "") or ""
        except (OSError, KeyError, zipfile.BadZipFile, ET.ParseError):
            pass
        try:
            self.wb = pc.CalamineWorkbook.from_filelike(io.BytesIO(raw))
        except Exception as e:  # повреждён / не Excel
            raise XlOpenError(f"не читается как Excel ({type(e).__name__}: {e})")
        self.sheets = list(self.wb.sheet_names)

    @staticmethod
    def _read_bytes(path, copy_first):
        try:
            if copy_first:
                dst = os.path.join(tmp_dir(), f"{abs(hash(path))}_{os.path.basename(path)}")
                shutil.copyfile(path, dst)  # копия: источник открывается только на чтение
                path = dst
            with open(path, "rb") as f:
                return f.read()
        except PermissionError:
            raise XlOpenError("файл занят другим пользователем или нет прав на чтение")
        except OSError as e:
            raise XlOpenError(f"ошибка чтения файла: {e}")

    def _decrypt(self, raw, passwords):
        try:
            of = msoffcrypto.OfficeFile(io.BytesIO(raw))
            if not of.is_encrypted():
                return raw  # старый .xls без пароля
        except Exception:
            return raw
        tried = []
        for p0 in passwords:  # варианты: как введён, без крайних пробелов, без пробелов, строчными
            for v in (p0, p0.strip(), p0.replace(" ", ""), p0.strip().lower()):
                if v and v not in tried:
                    tried.append(v)
        for pw in tried:
            try:
                of = msoffcrypto.OfficeFile(io.BytesIO(raw))
                of.load_key(password=pw)
                out = io.BytesIO()
                of.decrypt(out)
                self.password_used = pw
                return out.getvalue()
            except Exception:
                continue
        raise XlOpenError("защищён паролем, ни один пароль из настроек не подошёл")

    def rows(self, sheet) -> list:
        """Лист → список строк (списков значений), пустые ячейки = ''."""
        sh = self.wb.get_sheet_by_name(sheet)
        return sh.to_python(skip_empty_area=False)
