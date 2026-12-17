"""Справочники программы — файл «справочники.xlsx» рядом с программой.
Меняются без правки кода: виды времени, офисные графики, наши коды репозитория,
профили форм, синонимы заголовков, направления дороги, параметры."""
import re
import fnmatch

import openpyxl

from . import norm

# Поля, которые ищем в файлах подразделений, и их возможные заголовки
DEFAULT_SYNONYMS = {
    "tab": ["табельный номер", "таб номер", "таб. номер", "таб.номер", "таб. №", "таб №", "табельный №"],
    "fio": ["сотрудник", "фио", "ф.и.о.", "ф.и.о", "ф. и. о.", "фамилия имя отчество"],
    "code": ["код", "буквенный код", "вид времени", "код вида времени"],
    "hours": ["часы", "часов", "кол-во часов", "код4"],
    "repo": ["репозиторий (номенклатурная группа)", "репозиторий", "код шпз/репозиторий",
             "статья (объект строительства)"],
    "obj": ["объект строительства", "объект"],
    "gdlr": ["категория гдлр", "категория гдтлр"],
    "ts": ["тип тс в отчетный день", "принадлежность к типу транспорта", "тип тс"],
    "weld": ["вид сварки"],
    "org": ["организация - работодатель", "организация", "ооо"],
}


def org_key(s):
    """Название организации для сравнения: без кавычек, пробелов и ООО/АО."""
    return re.sub(r"[«»\"'\s]|ооо|ао|оао", "", norm.low(s or ""))


class Dicts:
    def __init__(self, path: str):
        self.path = path
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

        def rows(sheet):
            if sheet not in wb.sheetnames:
                return []
            out = []
            for i, r in enumerate(wb[sheet].iter_rows(values_only=True)):
                if i == 0:
                    continue  # заголовок
                if r and any(v not in (None, "") for v in r):
                    out.append([norm.text(v) for v in r])
            return out

        yes = lambda v: norm.low(v) in ("да", "1", "yes", "true", "+")
        # Виды времени
        self.codes = {}
        for r in rows("Виды времени"):
            r += [""] * 6
            c = norm.code(r[0])
            if c:
                self.codes[c] = dict(name=r[1], group=r[2], take=yes(r[3]),
                                     conflict=yes(r[4]), to_nn=yes(r[5]))
        # Замена ошибочных кодов: лист «Замена кодов» (Код в файле → Правильный код)
        self.code_fix = {"ТМВ": "ТВМ"}
        for r in rows("Замена кодов"):
            r += ["", ""]
            if norm.code(r[0]) and norm.code(r[1]):
                self.code_fix[norm.code(r[0])] = norm.code(r[1])
        # Коды ШПЗ из бухгалтерской матрицы: их путают с кодами репозитория
        self.shpz = {}
        for r in rows("Коды ШПЗ (бухгалтерия)"):
            r += ["", ""]
            k = norm.text(r[0])
            if re.match(r"\d{3}-\d{7}", k):
                self.shpz[k] = norm.text(r[1])
        # Подрядчики и горячая аренда — не ведём: строки таких организаций в загрузку не берём
        self.contractors = []
        for r in rows("Подряд и аренда (не ведём)"):
            r += [""]
            k = norm.low(r[0])
            if k and not k.startswith("организац"):
                self.contractors.append(re.sub(r"[«»\"'\s]|ооо|ао|оао", "", k))
        self.office = [norm.low(r[0]) for r in rows("Офисные графики") if r[0]]
        self.our_repo = {}
        for r in rows("Наши коды репозитория"):
            r += [""] * 3
            m = norm.repo(r[0])
            if m:
                self.our_repo[m] = dict(project=r[1], ng_name=r[2])
        self.repo_by_name = {norm.low(v["ng_name"]): k for k, v in self.our_repo.items() if v["ng_name"]}
        self.profiles = [(norm.low(r[0]), [s.strip() for s in r[1].split(";") if s.strip()])
                         for r in rows("Профили форм") if r[0]]
        self.skip_sheets = [norm.low(r[0]) for r in rows("Пропуск листов") if r[0]]
        self.exclude_ops = [norm.low(r[0]) for r in rows("Исключить ОП") if r[0]]
        self.structure = {}
        if "Структура подразделений" in wb.sheetnames:
            hdr = [norm.text(x) for x in next(wb["Структура подразделений"].iter_rows(max_row=1, values_only=True))]
            ci = lambda name, dflt: hdr.index(name) if name in hdr else dflt
            io, idp, ig, ifm = ci("ОП", 0), ci("Подразделение", 1), ci("Группа (кто сдаёт явку)", 2), ci("Форма", 3)
            for r in rows("Структура подразделений"):
                r += [""] * 12
                if r[io] and r[idp]:
                    self.structure[(r[io], r[idp])] = (r[ig], r[ifm])
        self.statuses = [(norm.low(r[0]), norm.code(r[1])) for r in rows("Статусы") if r[0]] or [("явка", "ВМ")]
        self.road_dir = [(norm.low(r[0]), r[1]) for r in rows("Дорога") if r[0]]
        self.yamal = [norm.low(r[0]) for r in rows("Зона Ямала (ОП)") if r[0]]
        self.params = {r[0]: r[1] for r in rows("Параметры") if r[0]}
        self.synonyms = {k: list(v) for k, v in DEFAULT_SYNONYMS.items()}
        for r in rows("Синонимы колонок"):
            r += [""] * 2
            if r[0] in self.synonyms and r[1].strip():
                self.synonyms[r[0]] = [norm.low(x) for x in r[1].split(";") if x.strip()]
        wb.close()

    # ---- удобные методы ----
    def param(self, key, default):
        v = self.params.get(key)
        if v in (None, ""):
            return default
        try:
            return type(default)(float(v)) if isinstance(default, (int, float)) else v
        except ValueError:
            return default

    def status_code(self, status) -> str:
        """Текстовый статус («Явка (выполнение трудовой функции)») → код по листу «Статусы»; иначе ''."""
        s = norm.low(status)
        for pat, c in self.statuses:
            if s.startswith(pat):
                return c
        return ""

    def is_contractor(self, org):
        k = org_key(org)
        return bool(k) and any(c and c in k for c in self.contractors)

    def is_office(self, graph: str) -> bool:
        g = norm.low(graph)
        return bool(g) and any(p in g for p in self.office)

    def profile_sheets(self, filename: str):
        n = norm.low(filename)
        for pat, sheets in self.profiles:
            if fnmatch.fnmatch(n, pat):
                return sheets
        return None

    def skip_sheet(self, sheet: str) -> bool:
        s = norm.low(sheet)
        return any(p in s for p in self.skip_sheets)

    def road_event(self, direction: str) -> str:
        d = norm.low(direction)
        for pat, ev in self.road_dir:
            if pat in d:
                return ev
        return ""

    def in_yamal(self, op: str) -> bool:
        o = norm.low(op)
        return any(p in o for p in self.yamal)

    def code_info(self, c):
        return self.codes.get(c)
