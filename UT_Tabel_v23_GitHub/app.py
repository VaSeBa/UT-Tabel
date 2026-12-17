"""Управленческий табель — окно программы.

Собирает явку из файлов подразделений и аутстаффинга (одна папка за день),
проверяет и сверяет, пишет загрузочные файлы для 1С и обратную связь.
Окно — три шага: 1 отчётная дата → 2 источники → 3 запуск; ниже результат, замечания, журнал.
"""
import datetime as dt
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import traceback

# В собранном exe подсказываем Qt, где лежат плагины (окна Windows, стили)
if getattr(sys, "frozen", False):
    os.environ.setdefault("QT_PLUGIN_PATH", os.path.join(sys._MEIPASS, "PySide6", "plugins"))

from PySide6.QtCore import QDate, QObject, QSortFilterProxyModel, Qt, QThread, Signal
from PySide6.QtGui import QColor, QPalette, QStandardItem, QStandardItemModel
from PySide6.QtWidgets import (QApplication, QComboBox, QDateEdit, QFileDialog, QFrame, QGridLayout,
                               QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMainWindow, QMessageBox,
                               QPlainTextEdit, QProgressBar, QPushButton, QScrollArea, QTableView,
                               QTabWidget, QVBoxLayout, QWidget, QSizePolicy, QSplitter)

import core
from core import sources_check as SC

APP_NAME = "Управленческий табель v23"
WEEKDAYS = ["пн", "вт", "ср", "чт", "пт", "сб", "вс"]


# ------------------------------------------------------------------ пути
def app_dir():
    """Папка программы: рядом с exe (или со скриптом при запуске из Python)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def data_dir():
    """Служебная папка программы: настройки и справочники пользователя."""
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    d = os.path.join(base, "UT_Tabel")
    os.makedirs(d, exist_ok=True)
    return d


def settings_path():
    return os.path.join(data_dir(), "settings.json")


# ------------------------------------------------------------------ встроенные справочники
def builtin_dicts():
    """Встроенный эталон; при его отсутствии — локальный эталон рядом с exe."""
    base = sys._MEIPASS if getattr(sys, "frozen", False) else app_dir()
    embedded = os.path.join(base, "dicts_default.xlsx")
    if os.path.isfile(embedded):
        return embedded
    return os.path.join(app_dir(), "dicts_default.xlsx")


def user_dicts():
    return os.path.join(data_dir(), "справочники.xlsx")


def _md5(p):
    try:
        with open(p, "rb") as f:
            return hashlib.md5(f.read()).hexdigest()
    except OSError:
        return ""


def validate_dicts(path):
    """Проверяем доступность и наличие непустого основного справочника кодов."""
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if "Виды времени" not in wb.sheetnames:
            raise ValueError("Нет листа «Виды времени»")
        if not any(row[0] is not None and str(row[0]).strip()
                   for row in wb["Виды времени"].iter_rows(min_row=2, max_col=1, values_only=True)):
            raise ValueError("Лист «Виды времени» пуст")
    finally:
        wb.close()


def install_dicts(src, dst, backup=False):
    """Проверяем источник, сохраняем резервную копию при замене, записываем атомарно."""
    validate_dicts(src)
    if os.path.exists(dst) and os.path.samefile(src, dst):
        return
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=os.path.dirname(dst))
    os.close(fd)
    try:
        shutil.copyfile(src, tmp)
        validate_dicts(tmp)
        if backup and os.path.exists(dst):
            stamp = dt.datetime.now().strftime("%Y.%m.%d_%H%M%S_%f")
            shutil.copyfile(dst, os.path.join(os.path.dirname(dst), f"справочники_до_замены_{stamp}.xlsx"))
        os.replace(tmp, dst)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def ensure_dicts(log=lambda *_: None):
    """Не заменяем пользовательский файл автоматически. При первом запуске
    пробуем файл рядом с exe, затем встроенный/локальный эталон."""
    p, std = user_dicts(), builtin_dicts()
    if not os.path.exists(p):
        old = os.path.join(app_dir(), "справочники.xlsx")
        for src in dict.fromkeys((old, std)):
            if not os.path.isfile(src):
                continue
            try:
                install_dicts(src, p)
                log("Справочники созданы из " + ("файла рядом с программой." if src == old else "стандартного комплекта."))
                break
            except Exception as e:
                log(f"Не удалось загрузить справочники: {e}")
    if not os.path.isfile(p):
        log("Справочники отсутствуют. Нажмите «Загрузить…» или положите справочники.xlsx рядом с exe.")
        return p
    try:
        validate_dicts(p)
        if not os.path.isfile(std):
            return p  # действующий пользовательский файл не зависит от наличия эталона
        validate_dicts(std)
        from openpyxl import load_workbook
        a = load_workbook(std)
        try:
            b = load_workbook(p)
            try:
                miss = [n for n in a.sheetnames if n not in b.sheetnames]
                if miss:
                    for n in miss:
                        src, dst = a[n], b.create_sheet(n)
                        for row in src.iter_rows(values_only=True):
                            dst.append(list(row))
                        for k, cd in src.column_dimensions.items():
                            dst.column_dimensions[k].width = cd.width
                    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=os.path.dirname(p))
                    os.close(fd)
                    try:
                        b.save(tmp)
                        install_dicts(tmp, p, backup=True)
                    finally:
                        os.unlink(tmp)
                    log("В справочники добавлены новые листы: " + ", ".join(miss))
            finally:
                b.close()
        finally:
            a.close()
    except PermissionError:
        log("Справочники недоступны — проверьте, не открыты ли они в Excel.")
    except Exception as e:
        log(f"Проверка справочников: {e}")
    return p


def dicts_state():
    p = user_dicts()
    if not os.path.isfile(p):
        return SC.ERR, "нет файла — нажмите «Загрузить…» или «Сбросить»"
    try:
        validate_dicts(p)
        std_hash = _md5(builtin_dicts())
        if std_hash and _md5(p) == std_hash:
            return SC.OK, "стандартные"
        m = dt.date.fromtimestamp(os.path.getmtime(p))
        return SC.OK, f"локальные · от {m:%d.%m.%Y}"
    except Exception as e:
        return SC.ERR, f"справочники недоступны или некорректны: {e}"


def open_path(p):
    if not p or not os.path.exists(p):
        return
    if sys.platform.startswith("win"):
        os.startfile(p)  # noqa
    else:
        subprocess.Popen(["xdg-open", p])


# ------------------------------------------------------------------ цвета: светлая и тёмная тема
THEMES = {
    False: dict(bg="#F4F6F7", card="#FFFFFF", text="#1C2B30", muted="#5D6D72", line="#DDE3E6", accent="#1F4E5A",
                accent_t="#FFFFFF", info="#E6EFF1", ok="#2E7D32", warn="#B26A00", err="#C62828", none="#7F8C8D",
                okbg="#E8F5E9", warnbg="#FFF4E0", errbg="#FDECEC", nonebg="#EEF1F2", sel="#CFE3E8",
                lv={"Ошибка": "#FFC7CE", "Предупреждение": "#FFEB9C", "Инфо": "#DDEBF7"}),
    True: dict(bg="#1E2328", card="#2A3036", text="#E8ECEF", muted="#9AA5AD", line="#3A4249", accent="#4FA3B5",
               accent_t="#0F1B1F", info="#24343A", ok="#66BB6A", warn="#FFB74D", err="#EF5350", none="#8A969E",
               okbg="#22342A", warnbg="#3A3020", errbg="#3E2626", nonebg="#30373D", sel="#35525A",
               lv={"Ошибка": "#5A2A2E", "Предупреждение": "#4D4321", "Инфо": "#243A4D"}),
}
SYM = {SC.OK: "✓", SC.WARN: "!", SC.ERR: "✗", SC.NONE: "–"}


def is_dark(app):
    try:
        return app.styleHints().colorScheme() == Qt.ColorScheme.Dark
    except Exception:
        return False


def apply_theme(app, T):
    """Свои цвета для всего окна — текст читается и в светлой, и в тёмной теме Windows."""
    pal = QPalette()
    for role, c in ((QPalette.Window, T["bg"]), (QPalette.WindowText, T["text"]), (QPalette.Base, T["card"]),
                    (QPalette.AlternateBase, T["bg"]), (QPalette.Text, T["text"]), (QPalette.Button, T["card"]),
                    (QPalette.ButtonText, T["text"]), (QPalette.ToolTipBase, T["card"]),
                    (QPalette.ToolTipText, T["text"]), (QPalette.Highlight, T["accent"]),
                    (QPalette.HighlightedText, T["accent_t"]), (QPalette.PlaceholderText, T["muted"])):
        pal.setColor(role, QColor(c))
    app.setPalette(pal)
    app.setStyleSheet(f"""
        QWidget {{ color:{T['text']}; }}
        QMainWindow, QScrollArea, QScrollArea > QWidget > QWidget#page {{ background:{T['bg']}; }}
        QLabel {{ background:transparent; }}
        QFrame#card {{ background:{T['card']}; border:1px solid {T['line']}; border-radius:10px; }}
        QPushButton {{ background:{T['card']}; border:1px solid {T['line']}; border-radius:6px; padding:5px 12px; }}
        QPushButton:hover {{ border-color:{T['accent']}; }}
        QPushButton:disabled {{ color:{T['muted']}; }}
        QPushButton#main {{ background:{T['accent']}; color:{T['accent_t']}; font-size:15px; font-weight:700;
                            border:none; padding:12px 16px; }}
        QPushButton#main:disabled {{ background:{T['line']}; color:{T['muted']}; }}
        QLineEdit, QComboBox, QDateEdit, QPlainTextEdit {{ background:{T['card']}; border:1px solid {T['line']};
                            border-radius:6px; padding:4px 6px; selection-background-color:{T['accent']}; }}
        QDateEdit#date {{ font-size:17px; font-weight:700; padding:6px; }}
        QTableView {{ background:{T['card']}; border:1px solid {T['line']}; gridline-color:{T['line']};
                      selection-background-color:{T['sel']}; selection-color:{T['text']}; }}
        QHeaderView::section {{ background:{T['card']}; color:{T['muted']}; border:none;
                                border-bottom:1px solid {T['line']}; padding:5px; font-weight:700; }}
        QTabWidget::pane {{ border:1px solid {T['line']}; border-radius:8px; background:{T['card']}; top:-1px; }}
        QTabBar::tab {{ background:transparent; padding:8px 18px; color:{T['muted']}; font-weight:600; border:none; }}
        QTabBar::tab:selected {{ color:{T['text']}; border-bottom:3px solid {T['accent']}; }}
        QSplitter::handle {{ background:transparent; }}
        QSplitter::handle:hover {{ background:{T['line']}; }}
        QProgressBar {{ background:{T['bg']}; border:1px solid {T['line']}; border-radius:5px; text-align:center;
                        height:16px; }}
        QProgressBar::chunk {{ background:{T['accent']}; border-radius:5px; }}
        QToolTip {{ background:{T['card']}; color:{T['text']}; border:1px solid {T['line']}; padding:6px; }}
    """)


# ------------------------------------------------------------------ фоновая обработка
class Worker(QObject):
    log = Signal(str)
    progress = Signal(int, int, str)
    done = Signal(object)
    failed = Signal(str)

    def __init__(self, stage, cfg, dicts_path):
        super().__init__()
        self.stage, self.cfg, self.dicts_path = stage, cfg, dicts_path

    def run(self):
        try:
            fn = {1: core.do_stage1, 3: core.do_templates}[self.stage]
            res = fn(self.cfg, self.dicts_path, self.log.emit, lambda a, b, t="": self.progress.emit(a, b, t))
            self.done.emit(res)
        except Exception as e:
            self.failed.emit(f"{e}\n\n{traceback.format_exc()}")


# ------------------------------------------------------------------ источники по группам
from core.xlio import BUILTIN_PW  # единый набор для окна и чтения книг

SOURCES = [
    # ключ, подпись, папка?
    ("root", "Папка к первичке", True),
    ("archive", "Архив отчётов УТ", True),
    ("staff", "Список работников 1С", False),
    ("aut_file", "Файл аутстафферов", False),
    ("tabel_cur", "Табель текущий", False),
    ("tabel_prev", "Табель прошлый", False),
    ("road_dir", "Дорога", True),
    ("train_priem", "Обучение — приём", False),
    ("train_mezh", "Обучение — межвахта", False),
    ("registry", "Реестр репозиториев", False),
    ("out_dir", "Папка результатов", True),
]
TITLES = {k: t for k, t, _ in SOURCES}
GROUPS = [("Обновлять каждый день", ["root", "archive", "staff"]),
          ("Периодически", ["tabel_cur", "tabel_prev", "road_dir", "train_priem", "train_mezh", "registry"]),
          ("Необязательно", ["aut_file"]),
          ("Настройки", ["out_dir", "dicts"])]
TABLE_COLS = [("level", "Уровень"), ("type", "Тип"), ("op", "ОП"), ("file", "Файл"), ("row", "Строка"),
              ("tab", "Таб. №"), ("fio", "ФИО"), ("code", "Код"), ("msg", "Что не так"), ("hint", "Подсказка"),
              ("ctx_yest", "Вчера"), ("ctx_last", "Конец пр. мес."), ("ctx_tabel", "Табель")]


class Filter(QSortFilterProxyModel):
    """Фильтр таблицы замечаний: уровень, тип, текст."""

    def __init__(self):
        super().__init__()
        self.level = self.type = self.text = ""

    def filterAcceptsRow(self, row, parent):
        m = self.sourceModel()
        get = lambda col: m.item(row, col).text() if m.item(row, col) else ""
        if self.level and get(0) != self.level:
            return False
        if self.type and get(1) != self.type:
            return False
        if self.text:
            t = self.text.lower()
            return any(t in get(j).lower() for j in range(m.columnCount()))
        return True


class Main(QMainWindow):
    def __init__(self, dark=False):
        super().__init__()
        self.T = THEMES[dark]
        self.setWindowTitle(APP_NAME)
        self.resize(1480, 980)
        self.cfg = self.load_settings()
        self.thread = None
        self.res = None
        self.checks = {}
        self.dicts_log = []
        ensure_dicts(self.dicts_log.append)
        self.build_ui()
        for m in self.dicts_log:
            self.logbox.appendPlainText(m)
        self.refresh_checks()

    # ================================================================ интерфейс
    def card(self, num, title):
        c = QFrame()
        c.setObjectName("card")
        v = QVBoxLayout(c)
        v.setContentsMargins(16, 12, 16, 14)
        v.setSpacing(7)
        v.addWidget(QLabel(f"<span style='color:{self.T['accent']}; font-size:22px; font-weight:800'>{num}</span>"
                           f"&nbsp;&nbsp;<span style='font-size:15px; font-weight:700'>{title}</span>"))
        return c, v

    def build_ui(self):
        T = self.T
        page = QWidget()
        page.setObjectName("page")
        L = QVBoxLayout(page)
        L.setContentsMargins(18, 14, 18, 14)
        L.setSpacing(12)
        hdr = QLabel("Управленческий табель — сбор явки")
        hdr.setStyleSheet("font-size:20px; font-weight:700;")
        L.addWidget(hdr)
        topw = QWidget()
        top = QHBoxLayout(topw)
        top.setContentsMargins(0, 0, 0, 0)
        top.setSpacing(14)

        # ---- 1. Отчётная дата
        c1, v1 = self.card("1", "Отчётная дата")
        c1.setMinimumWidth(250)
        self.date = QDateEdit(calendarPopup=True)
        self.date.setObjectName("date")
        self.date.setDisplayFormat("dd.MM.yyyy")
        y = dt.date.today() - dt.timedelta(days=1)
        self.date.setDate(QDate(y.year, y.month, y.day))
        self.date.setToolTip("День, за который собирается явка (дата первички). Обычно — вчера.<br>"
                             "В 1С документ загрузки ставится на эту же дату.")
        v1.addWidget(self.date)
        self.dinfo = {}
        for key, lab in (("yavka", "Явка (первичка) за"), ("ut", "Отчёт по УТ нужен за"), ("mon", "Табель — месяц"),
                         ("tpl", "Шаблоны «на завтра»"), ("c1", "Документ в 1С — на")):
            h = QHBoxLayout()
            a = QLabel(lab)
            a.setStyleSheet(f"color:{T['muted']}")
            b = QLabel("")
            b.setStyleSheet("font-weight:700")
            h.addWidget(a)
            h.addStretch()
            h.addWidget(b)
            v1.addLayout(h)
            self.dinfo[key] = b
        self.month_warn = QLabel("")
        self.month_warn.setWordWrap(True)
        self.month_warn.setStyleSheet(f"color:{T['err']}; background:{T['errbg']}; border-radius:6px; padding:8px;")
        v1.addWidget(self.month_warn)
        v1.addStretch()
        tip = QLabel("Собираем сегодня за вчера. Дату документа в 1С ставьте ту же, что здесь.")
        tip.setWordWrap(True)
        tip.setStyleSheet(f"background:{T['info']}; border-radius:6px; padding:8px;")
        v1.addWidget(tip)
        top.addWidget(c1, 2)

        # ---- 2. Источники
        c2, v2 = self.card("2", "Источники")
        self.paths, self.pills, self.stat = {}, {}, {}
        for gname, keys in GROUPS:
            g = QLabel(gname.upper())
            g.setStyleSheet(f"color:{T['muted']}; font-size:11px; font-weight:700; margin-top:4px")
            v2.addWidget(g)
            for k in keys:
                h = QHBoxLayout()
                h.setSpacing(10)
                pill = QLabel("")
                pill.setFixedSize(30, 24)
                pill.setAlignment(Qt.AlignCenter)
                nm = QLabel(TITLES.get(k, "Справочники"))
                nm.setFixedWidth(190)
                nm.setStyleSheet("font-weight:600")
                st = QLabel("")
                st.setWordWrap(True)
                st.setMinimumWidth(120)
                st.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.MinimumExpanding)
                tt = SC.tooltip(k)
                for wdg in (pill, nm):
                    wdg.setToolTip(tt)
                h.addWidget(pill, 0, Qt.AlignVCenter)
                h.addWidget(nm)
                h.addWidget(st, 1)
                if k == "dicts":
                    for txt, fn in (("Открыть", self.open_dicts), ("Загрузить…", self.import_dicts), ("Сбросить", self.reset_dicts)):
                        b = QPushButton(txt)
                        b.clicked.connect(fn)
                        h.addWidget(b)
                    b.setToolTip("Вернуть стандартные справочники (ваши правки сохранятся копией)")
                else:
                    is_dir = dict((x[0], x[2]) for x in SOURCES)[k]
                    b = QPushButton("Выбрать…")
                    b.clicked.connect(lambda _=False, kk=k, d=is_dir: self.browse(kk, d))
                    h.addWidget(b)
                    o = QPushButton("↗")
                    o.setFixedWidth(34)
                    o.setToolTip("Открыть")
                    o.clicked.connect(lambda _=False, kk=k: open_path(self.paths.get(kk, "")))
                    h.addWidget(o)
                    self.paths[k] = (self.cfg.get(k) or "").strip()
                v2.addLayout(h)
                self.pills[k], self.stat[k] = pill, st
        v2.addStretch()
        c2.setMinimumWidth(480)
        top.addWidget(c2, 5)

        # ---- 3. Запуск
        c3, v3 = self.card("3", "Запуск")
        c3.setMinimumWidth(240)
        self.b1 = QPushButton("Собрать явку")
        self.b1.setObjectName("main")
        self.b1.setToolTip("Файлы загрузки ГСП-2 и аутстафф, сварщики, обратная связь, шаблоны для не сдавших")
        self.b1.clicked.connect(lambda: self.start(1))
        v3.addWidget(self.b1)
        self.summary = QLabel("")
        self.summary.setWordWrap(True)
        v3.addWidget(self.summary)
        self.bar = QProgressBar()
        self.bar.setTextVisible(False)
        v3.addWidget(self.bar)
        self.status = QLabel("")
        self.status.setWordWrap(True)
        self.status.setStyleSheet(f"color:{T['muted']}")
        v3.addWidget(self.status)
        v3.addSpacing(6)
        self.b_tpl = QPushButton("Шаблоны на завтра")
        self.b_tpl.setToolTip("Предзаполненные файлы для подразделений на день после отчётной даты")
        self.b_tpl.clicked.connect(lambda: self.start(3))
        v3.addWidget(self.b_tpl)
        self.tpl_groups = QLineEdit(self.cfg.get("tpl_groups", ""))
        self.tpl_groups.setPlaceholderText("группы: пусто — все (СМУ-1; АТУ …)")
        self.tpl_groups.setToolTip("Какие группы делать (через ;): СМУ-1, АТУ, название ОП или подразделения. "
                                   "Пусто — все.")
        v3.addWidget(self.tpl_groups)
        b = QPushButton("Открыть папку результатов")
        b.clicked.connect(lambda: open_path(self.paths.get("out_dir", "")))
        v3.addWidget(b)
        b = QPushButton("Проверить источники")
        b.clicked.connect(self.refresh_checks)
        v3.addWidget(b)
        v3.addStretch()
        lp = QLabel("Пароли защищённых файлов (через ;)")
        lp.setStyleSheet(f"color:{T['muted']}; font-size:11px")
        v3.addWidget(lp)
        self.pw = QLineEdit(self.cfg.get("passwords", "; ".join(BUILTIN_PW)))
        self.pw.setToolTip("Пароли перебираются по очереди для защищённых файлов")
        v3.addWidget(self.pw)
        top.addWidget(c3, 2)

        # ---- результат / замечания / журнал
        self.tabs = QTabWidget()
        self.tabs.setMinimumHeight(250)
        res_w = QWidget()
        rv = QVBoxLayout(res_w)
        rv.setContentsMargins(14, 12, 14, 12)
        self.res_title = QLabel("Результат появится после сбора явки.")
        self.res_title.setStyleSheet("font-size:15px; font-weight:700")
        rv.addWidget(self.res_title)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.kpi = {}
        for key, lab, st in (("rows", "строк загрузки", SC.OK), ("ready", "готово к загрузке", SC.OK),
                             ("err", "ошибок — исправить", SC.ERR), ("ns", "не поданы", SC.WARN),
                             ("miss", "подразделений не сдали", SC.WARN)):
            f = QFrame()
            f.setStyleSheet(f"background:{T[st + 'bg']}; border-radius:8px;")
            f.setMinimumHeight(74)
            fv = QVBoxLayout(f)
            fv.setContentsMargins(14, 8, 14, 8)
            n = QLabel("—")
            n.setStyleSheet(f"font-size:26px; font-weight:800; color:{T[st]}")
            fv.addWidget(n)
            fv.addWidget(QLabel(lab))
            kp.addWidget(f)
            self.kpi[key] = n
        rv.addLayout(kp)
        bh = QGridLayout()
        self.res_btn = {}
        for i, (key, txt) in enumerate((("own", "Загрузка ГСП-2"), ("out", "Загрузка аутстафф"), ("weld", "Сварщики"),
                                        ("errors", "Ошибки для подразделений"), ("ns", "Не поданы подразделениями"),
                                        ("aut", "Аутстафф — карточки ЗУП"), ("fb", "Обратная связь (папка)"),
                                        ("miss", "Не сдали — шаблоны"))):
            b = QPushButton(txt)
            b.setEnabled(False)
            b.clicked.connect(lambda _=False, kk=key: open_path(self.res_files.get(kk, "")))
            bh.addWidget(b, i // 4, i % 4)
            self.res_btn[key] = b
        rv.addLayout(bh)
        hint = QLabel("Строки без ошибок можно загружать. Красные — исправить по файлу «Ошибки для подразделений». "
                      "Жёлтые — программа поправила сама, загляните в колонку «Замечания».")
        hint.setWordWrap(True)
        hint.setStyleSheet(f"color:{T['muted']}")
        rv.addWidget(hint)
        rv.addStretch()
        self.res_files = {}
        self.tabs.addTab(res_w, "Результат")

        issues_w = QWidget()
        il = QVBoxLayout(issues_w)
        il.setContentsMargins(10, 10, 10, 6)
        fl = QHBoxLayout()
        self.f_level = QComboBox()
        self.f_level.addItems(["Все уровни", "Ошибка", "Предупреждение", "Инфо"])
        self.f_type = QComboBox()
        self.f_type.addItem("Все типы")
        self.f_text = QLineEdit()
        self.f_text.setPlaceholderText("Поиск: ФИО, табельный, файл…")
        for x in (QLabel("Фильтр:"), self.f_level, self.f_type, self.f_text):
            fl.addWidget(x)
        fl.setStretch(3, 1)
        il.addLayout(fl)
        self.model = QStandardItemModel(0, len(TABLE_COLS))
        self.model.setHorizontalHeaderLabels([h for _, h in TABLE_COLS])
        self.proxy = Filter()
        self.proxy.setSourceModel(self.model)
        self.table = QTableView()
        self.table.setModel(self.proxy)
        self.table.setSortingEnabled(True)
        self.table.setSelectionBehavior(QTableView.SelectRows)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.verticalHeader().setVisible(False)
        self.table.doubleClicked.connect(self.open_source)
        self.table.setToolTip("Двойной щелчок — открыть исходный файл")
        il.addWidget(self.table)
        self.count = QLabel("")
        il.addWidget(self.count)
        self.f_level.currentTextChanged.connect(self.apply_filter)
        self.f_type.currentTextChanged.connect(self.apply_filter)
        self.f_text.textChanged.connect(self.apply_filter)
        self.tabs.addTab(issues_w, "Замечания")
        self.logbox = QPlainTextEdit(readOnly=True)
        self.tabs.addTab(self.logbox, "Журнал")
        split = QSplitter(Qt.Vertical)
        split.setChildrenCollapsible(False)
        split.setHandleWidth(10)
        split.addWidget(topw)
        split.addWidget(self.tabs)
        split.setStretchFactor(0, 3)
        split.setStretchFactor(1, 2)
        split.setToolTip("")
        L.addWidget(split, 1)

        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setFrameShape(QFrame.NoFrame)
        sc.setWidget(page)
        self.setCentralWidget(sc)
        self.date.dateChanged.connect(self.refresh_checks)

    # ================================================================ дата и источники
    def cur_date(self):
        q = self.date.date()
        return dt.date(q.year(), q.month(), q.day())

    def refresh_checks(self, *_):
        T, d = self.T, self.cur_date()
        y, t = d - dt.timedelta(days=1), d + dt.timedelta(days=1)
        self.dinfo["yavka"].setText(f"{d:%d.%m} ({WEEKDAYS[d.weekday()]})")
        self.dinfo["ut"].setText(f"{y:%d.%m}")
        self.dinfo["mon"].setText(SC.MONTHS[d.month - 1])
        self.dinfo["tpl"].setText(f"на {t:%d.%m}")
        self.dinfo["c1"].setText(f"{d:%d.%m}")
        if d.day == 1:
            self.month_warn.setText(f"<b>Начало месяца.</b> Табель текущий — за {SC.MONTHS[d.month - 1]}, прошлый — "
                                    f"за {SC.MONTHS[y.month - 1]}. Отчёт УТ за {y:%d.%m} — в папке прошлого месяца "
                                    f"архива.")
            self.month_warn.show()
        else:
            self.month_warn.hide()
        self.b1.setText(f"Собрать явку за {d:%d.%m}")
        self.b_tpl.setText(f"Шаблоны на {t:%d.%m}")
        try:
            res = SC.check(dict(self.paths), d)
        except Exception as e:  # проверка — только подсказка
            res = {}
            self.status.setText(f"Проверка источников не удалась: {e}")
        res["dicts"] = dicts_state()
        self.checks = res
        for k, pill in self.pills.items():
            st, txt = res.get(k, (SC.NONE, ""))
            pill.setText(SYM[st])
            pill.setStyleSheet(f"color:{T[st]}; background:{T[st + 'bg']}; border-radius:9px; padding:3px; "
                               f"font-weight:700;")
            lab = self.stat[k]
            lab.setText(txt)
            lab.setStyleSheet(f"color:{T[st] if st in (SC.WARN, SC.ERR) else T['muted']}")
            path = self.paths.get(k, "") if k != "dicts" else user_dicts()
            lab.setToolTip(SC.tooltip(k) + (f"<br><br><b>Путь:</b> {path}" if path else "<br><br>Путь не указан"))
        n_w = sum(1 for k in self.pills if res.get(k, ("",))[0] == SC.WARN)
        n_e = sum(1 for k in self.pills if res.get(k, ("",))[0] == SC.ERR)
        if n_e:
            self.summary.setText(f"<span style='color:{T['err']}'>✗ проблем: {n_e}</span>"
                                 + (f" · <span style='color:{T['warn']}'>! устарело: {n_w}</span>" if n_w else ""))
        elif n_w:
            self.summary.setText(f"<span style='color:{T['warn']}'>! устарело источников: {n_w}</span><br>"
                                 f"<span style='color:{T['muted']}'>можно запускать</span>")
        else:
            self.summary.setText(f"<span style='color:{T['ok']}'>✓ все источники в порядке</span>")

    # ================================================================ справочники
    def open_dicts(self):
        p = ensure_dicts(self.logbox.appendPlainText)
        self.refresh_checks()
        if dicts_state()[0] == SC.ERR:
            self.import_dicts()
            return
        open_path(p)
        self.status.setText("Справочники открыты в Excel. Сохраните и закройте — изменения подхватятся при сборе.")

    def import_dicts(self):
        src, _ = QFileDialog.getOpenFileName(self, "Выберите справочники программы", app_dir(), "Excel (*.xlsx)")
        if not src:
            return
        p = user_dicts()
        if os.path.exists(p) and QMessageBox.question(
                self, APP_NAME, "Заменить текущие справочники? Будет сохранена резервная копия.") != QMessageBox.Yes:
            return
        try:
            install_dicts(src, p, backup=True)
            ensure_dicts(self.logbox.appendPlainText)
            self.logbox.appendPlainText("Справочники загружены.")
        except Exception as e:
            QMessageBox.warning(self, APP_NAME, f"Не удалось загрузить справочники:\n{e}")
        self.refresh_checks()

    def reset_dicts(self):
        std = builtin_dicts()
        if not os.path.isfile(std):
            QMessageBox.warning(self, APP_NAME, "Стандартный комплект отсутствует. Нажмите «Загрузить…».")
            return
        q = QMessageBox.question(self, APP_NAME, "Вернуть стандартные справочники?\n"
                                 "Текущие (с вашими правками) сохранятся копией в служебной папке.")
        if q != QMessageBox.Yes:
            return
        try:
            install_dicts(std, user_dicts(), backup=True)
            self.logbox.appendPlainText("Справочники сброшены к стандартным, копия прежних — в служебной папке.")
        except Exception as e:
            QMessageBox.warning(self, APP_NAME, f"Не удалось сбросить справочники:\n{e}")
        self.refresh_checks()

    # ================================================================ настройки
    def load_settings(self):
        try:
            with open(settings_path(), encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def save_settings(self):
        d = dict(self.paths)
        d["passwords"] = self.pw.text()
        d["tpl_groups"] = self.tpl_groups.text()
        with open(settings_path(), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=1)

    def closeEvent(self, ev):
        self.save_settings()
        super().closeEvent(ev)

    def browse(self, key, is_dir):
        cur = self.paths.get(key, "")
        start = cur if os.path.isdir(cur) else os.path.dirname(cur)
        if is_dir:
            p = QFileDialog.getExistingDirectory(self, f"{TITLES[key]} — выберите папку", start)
        else:
            p, _ = QFileDialog.getOpenFileName(self, f"{TITLES[key]} — выберите файл", start,
                                               "Excel (*.xlsx *.xlsm *.xlsb *.xls);;Все файлы (*)")
        if p:
            self.paths[key] = os.path.normpath(p)
            self.save_settings()
            self.refresh_checks()

    # ================================================================ запуск
    def build_cfg(self):
        cfg = dict(self.paths)
        cfg["itog"] = ""  # отчёт УТ берётся из архива
        cfg["dicts"] = user_dicts()
        cfg["date"] = self.cur_date()
        pw = [p for p in self.pw.text().split(";") if p.strip()]
        cfg["passwords"] = pw + [p for p in BUILTIN_PW if p not in pw]  # встроенные — всегда в конце
        cfg["tpl_groups"] = self.tpl_groups.text()
        return cfg

    def start(self, stage):
        ensure_dicts(self.logbox.appendPlainText)
        self.refresh_checks()
        cfg = self.build_cfg()
        need = ["root", "out_dir", "dicts"] if stage == 1 else ["staff", "out_dir", "dicts"]
        name = lambda k: TITLES.get(k, "Справочники")
        bad = [f"• {name(k)}: {v[1]}" for k, v in self.checks.items() if v[0] == SC.ERR]
        warn = [f"• {name(k)}: {v[1]}" for k, v in self.checks.items() if v[0] == SC.WARN]
        if any(self.checks.get(k, ("",))[0] == SC.ERR for k in need):
            QMessageBox.warning(self, APP_NAME, "Нельзя запустить:\n" + "\n".join(bad))
            return
        if bad or warn:
            q = QMessageBox.question(self, APP_NAME, "Проверьте источники:\n" + "\n".join(bad + warn)
                                     + "\n\nЗапустить всё равно?")
            if q != QMessageBox.Yes:
                return
        self.save_settings()
        self.logbox.clear()
        self.model.removeRows(0, self.model.rowCount())
        self.b1.setEnabled(False)
        self.b_tpl.setEnabled(False)
        self.status.setText("Идёт обработка…")
        self.thread = QThread()
        self.worker = Worker(stage, cfg, cfg["dicts"])
        self.worker.moveToThread(self.thread)
        self.thread.started.connect(self.worker.run)
        self.worker.log.connect(self.logbox.appendPlainText)
        self.worker.progress.connect(self.on_progress)
        self.worker.done.connect(self.on_done)
        self.worker.failed.connect(self.on_failed)
        self.worker.done.connect(self.thread.quit)
        self.worker.failed.connect(self.thread.quit)
        self.thread.start()

    def on_progress(self, a, b, t):
        self.bar.setMaximum(max(b, 1))
        self.bar.setValue(a)
        self.status.setText(t)

    def on_failed(self, msg):
        self.b1.setEnabled(True)
        self.b_tpl.setEnabled(True)
        self.logbox.appendPlainText("СБОЙ: " + msg)
        self.tabs.setCurrentIndex(2)
        self.status.setText("Обработка прервана — подробности в «Журнале».")
        QMessageBox.critical(self, APP_NAME, "Обработка прервана:\n" + msg[:800])

    def on_done(self, res):
        self.b1.setEnabled(True)
        self.b_tpl.setEnabled(True)
        self.bar.setValue(self.bar.maximum())
        self.fill_table(res["issues"])
        if res.get("made") is not None:
            self.status.setText(f"Готово. Шаблонов: {len(res['made'])}.")
            open_path(res["files"][0])
            return
        d = self.cur_date()
        files = res.get("files", ())
        own, out, weld, fb = (list(files) + ["", "", "", ""])[:4]
        errs = os.path.join(fb, f"Ошибки_{d:%d.%m.%Y}.xlsx") if fb else ""
        miss = res.get("missing_groups")
        self.res_files = dict(own=own, out=out, weld=weld, fb=fb, errors=errs if os.path.exists(errs) else fb,
                              miss=miss[0] if miss else "", ns=res.get("missing_path", ""),
                              aut=res.get("aut_cards", ""))
        n_ns = len(res.get("missing", []))
        for k, b in self.res_btn.items():
            b.setEnabled(bool(self.res_files.get(k)) and os.path.exists(self.res_files.get(k, "")))
        rows = res["rows"]
        bad_rows = sum(1 for r in rows if any(i["level"] == "Ошибка" for i in r.get("issues", [])))
        n_err = sum(1 for i in res["issues"] if i["level"] == "Ошибка")
        fmt = lambda n: f"{n:,}".replace(",", " ")
        self.kpi["rows"].setText(fmt(len(rows)))
        self.kpi["ready"].setText(fmt(len(rows) - bad_rows))
        self.kpi["err"].setText(fmt(n_err))
        self.kpi["miss"].setText(str(len(miss[1])) if miss else "0")
        self.kpi["ns"].setText(fmt(n_ns))
        self.res_title.setText(f"✓  Результат за {d:%d.%m.%Y}")
        locked = [j["file"] for j in res.get("journal", []) if j.get("status") == "ПАРОЛЬ"]
        self.status.setText(f"Готово: {fmt(len(rows))} строк, ошибок {fmt(n_err)}."
                            + (f" Файл не открылся (пароль): {len(locked)} — см. «Замечания»." if locked else ""))
        self.tabs.setCurrentIndex(0)

    # ================================================================ таблица замечаний
    def fill_table(self, issues):
        self.model.removeRows(0, self.model.rowCount())
        order = {"Ошибка": 0, "Предупреждение": 1, "Инфо": 2}
        issues = sorted(issues, key=lambda i: (order.get(i["level"], 9), i["type"]))
        for it in issues:
            items = []
            for k, _ in TABLE_COLS:
                v = it.get(k, "")
                if isinstance(v, float) and v.is_integer():
                    v = int(v)
                x = QStandardItem(str(v) if v not in (None, "") else "")
                x.setEditable(False)
                items.append(x)
            items[0].setBackground(QColor(self.T["lv"].get(it["level"], self.T["card"])))
            items[0].setData(it.get("path", ""), Qt.UserRole)
            self.model.appendRow(items)
        types = sorted({i["type"] for i in issues})
        self.f_type.blockSignals(True)
        self.f_type.clear()
        self.f_type.addItem("Все типы")
        self.f_type.addItems(types)
        self.f_type.blockSignals(False)
        for j, wdt in enumerate([95, 200, 110, 220, 50, 95, 200, 45, 320, 220, 50, 60, 50]):
            self.table.setColumnWidth(j, wdt)
        self.table.sortByColumn(-1, Qt.AscendingOrder)  # исходный порядок: ошибки → предупреждения → инфо
        self.apply_filter()
        self.tabs.setTabText(1, f"Замечания ({len(issues)})")

    def apply_filter(self):
        lv = self.f_level.currentText()
        tp = self.f_type.currentText()
        self.proxy.level = "" if lv.startswith("Все") else lv
        self.proxy.type = "" if tp.startswith("Все") else tp
        self.proxy.text = self.f_text.text().strip()
        self.proxy.invalidateFilter()
        self.count.setText(f"Показано: {self.proxy.rowCount()} из {self.model.rowCount()}")

    def open_source(self, index):
        src = self.proxy.mapToSource(index)
        p = self.model.item(src.row(), 0).data(Qt.UserRole)
        if p:
            open_path(p)


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    dark = is_dark(app)
    apply_theme(app, THEMES[dark])
    w = Main(dark)
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
