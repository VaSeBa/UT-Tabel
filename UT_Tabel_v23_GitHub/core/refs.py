import re
"""Эталонные источники: табели 1С, итоговый файл, дорога, обучение, аутстаффинг, реестр."""
import datetime as dt
import os
from collections import defaultdict

from . import norm
from .xlio import Book, XlOpenError, is_excel


def _find_header(rows, must, limit=25):
    """Номер строки, где есть все заголовки из must (по началу текста)."""
    for i, r in enumerate(rows[:limit]):
        cells = [norm.low(x) for x in r]
        if all(any(c.startswith(m) for c in cells) for m in must):
            return i
    return None


def _col(header, *starts, exact=False):
    cells = [norm.low(x) for x in header]
    for s in starts:
        for j, c in enumerate(cells):
            if (c == s) if exact else c.startswith(s):
                return j
    return None


class Person:
    """Человек из эталона: табельный, ФИО, должность, график и т.д."""
    __slots__ = ("tab", "fio", "fio_n", "dolzh", "dept", "op", "graph", "org", "fired", "outstaff")

    def __init__(self, **kw):
        for k in self.__slots__:
            setattr(self, k, kw.get(k, ""))


# ------------------------------------------------------------------ табель 1С (Т-13)
class Tabel:
    """Табель учёта рабочего времени из 1С: строка на человека, дни месяца в колонках."""

    def __init__(self, path, passwords, log):
        self.rows = defaultdict(list)  # таб → [dict(fio, dolzh, dept, graph, days{d: значение})]
        self.month = None
        b = Book(path, passwords)
        data = b.rows(b.sheets[0])
        h = _find_header(data, ["таб", "ф.и.о"])
        if h is None:
            h = _find_header(data, ["таб", "фио"])
        if h is None:
            raise XlOpenError("не найдена строка заголовка с «Таб. №» и «Ф.И.О.»")
        hdr = data[h]
        c_tab = _col(hdr, "таб")
        c_fio = _col(hdr, "ф.и.о", "фио")
        c_dol = _col(hdr, "должн")
        c_dep = _col(hdr, "структур", "подраздел")
        c_gr = _col(hdr, "график")
        c_day1 = _col(hdr, "отметки")
        if c_day1 is None:
            c_day1 = (c_gr or 6) + 3
        for r in data[h + 1:]:
            r = list(r) + [""] * 45
            t = norm.tab(r[c_tab])
            if not t or not any(ch.isdigit() for ch in t):
                continue
            days = {d: norm.text(r[c_day1 + d - 1]) for d in range(1, 32)}
            self.rows[t].append(dict(fio=norm.text(r[c_fio]), dolzh=norm.text(r[c_dol]) if c_dol is not None else "",
                                     dept=norm.text(r[c_dep]) if c_dep is not None else "",
                                     graph=norm.text(r[c_gr]) if c_gr is not None else "", days=days))
        log(f"  {b.name}: {len(self.rows)} табельных номеров")

    def day(self, t, d: int):
        """Значения на день d по всем строкам человека (обычно одна)."""
        return [x["days"].get(d, "") for x in self.rows.get(t, [])]

    def first(self, t):
        v = self.rows.get(t)
        return v[0] if v else None


# ------------------------------------------------------------------ итоговый файл (как «09.11.2026»)
class Itog:
    """Итоговый файл за прошлый день (выгрузка 1С «Управленческий табель» + Power Query)."""

    def __init__(self, path, passwords, log, dicts=None):
        b = Book(path, passwords)
        sheet = "данные 1С" if "данные 1С" in b.sheets else b.sheets[0]
        data = b.rows(sheet)
        h = _find_header(data, ["таб номер", "сотрудник", "буквенный код"]) or 0
        hd = [norm.text(x) for x in data[h]]

        def c(name):
            return hd.index(name) if name in hd else None
        idx = {k: c(v) for k, v in dict(
            tab="Таб номер", fio="Сотрудник", code="Буквенный код", hours="Часы табель", date="Дата",
            repo="Репозиторий (Номенклатурная группа)", op="ОП", dept="Подразделение",
            dolzh="Должность по штатному расписанию", org="Организация - работодатель",
            fired="Дата увольнения", outst="Атстаффинг/собств. силы", gdlr="Категория ГДЛР",
            ts="Тип ТС в отчетный день", repo_code="Объект строительства код").items()}
        get = lambda r, k: r[idx[k]] if idx[k] is not None and idx[k] < len(r) else ""
        self.people = {}
        self.date = None
        for r in data[h + 1:]:
            t = norm.tab(get(r, "tab"))
            if not t:
                continue
            self.date = self.date or norm.to_date(get(r, "date"))
            outst = norm.low(get(r, "outst"))
            org = norm.text(get(r, "org"))
            org_key = re.sub(r"[«»\"'\s]|ооо", "", norm.low(org))
            aut = ("аут" in outst) or ("атст" in outst)
            if not outst:
                aut = bool(org_key and org_key != "гсп-2" and "кндр" not in org_key
                           and not (dicts and dicts.is_contractor(org)))
            self.people[t] = dict(
                fio=norm.text(get(r, "fio")), code=norm.code(get(r, "code")), hours=norm.hours(get(r, "hours")),
                repo_name=norm.text(get(r, "repo")), op=norm.text(get(r, "op")), dept=norm.text(get(r, "dept")),
                dolzh=norm.text(get(r, "dolzh")), org=norm.text(get(r, "org")),
                fired=norm.to_date(get(r, "fired")),
                outstaff=aut, repo_code=norm.repo(get(r, "repo_code")),
                gdlr=norm.text(get(r, "gdlr")), ts=norm.text(get(r, "ts")))
        log(f"  {b.name}: {len(self.people)} строк, дата {self.date}")


# ------------------------------------------------------------------ дорога
ROAD_SUMMARY_PREFIX = "Дорога_сводная"


class Road:
    """Все файлы дороги из папки (по месяцам). Сопоставление — по ФИО."""

    def __init__(self, folder, passwords, dicts, log):
        self.events = defaultdict(list)  # ФИО(норм) → [dict(date, event, route, dolzh, tab, dept, note, file)]
        self.count = 0
        for dp, _, files in os.walk(folder):
            for f in sorted(files):
                if not is_excel(f) or norm.low(f).startswith(norm.low(ROAD_SUMMARY_PREFIX)):
                    continue  # свой сводный файл не читаем
                p = os.path.join(dp, f)
                try:
                    b = Book(p, passwords)
                except XlOpenError as e:
                    log(f"  ! дорога {f}: {e}")
                    continue
                n = 0
                for s in b.sheets:
                    data = b.rows(s)
                    h = _find_header(data, ["ф.и.о", "направлен"]) or _find_header(data, ["фио", "направлен"])
                    if h is None:
                        continue
                    hd = data[h]
                    cd, cr, cn, cf = _col(hd, "дата"), _col(hd, "маршрут"), _col(hd, "направлен"), _col(hd, "ф.и.о", "фио")
                    ct, cp, cdl, cnote = _col(hd, "табел"), _col(hd, "подраздел"), _col(hd, "должн"), _col(hd, "примеч")
                    for r in data[h + 1:]:
                        r = list(r) + [""] * 12
                        fio = norm.fio(r[cf])
                        d = norm.to_date(r[cd]) if cd is not None else None
                        if not fio or not d:
                            continue
                        ev = dicts.road_event(norm.text(r[cn]))
                        self.events[fio].append(dict(
                            fio=norm.text(r[cf]), date=d, event=ev, route=norm.text(r[cr]) if cr is not None else "",
                            dolzh=norm.text(r[cdl]) if cdl is not None else "",
                            tab=norm.tab(r[ct]) if ct is not None else "",
                            dept=norm.text(r[cp]) if cp is not None else "",
                            note=norm.text(r[cnote]) if cnote is not None else "", file=f))
                        n += 1
                self.count += n
                log(f"  дорога {f}: {n} записей")
        for v in self.events.values():
            v.sort(key=lambda e: e["date"])

    def stay(self, fio_n, dolzh, date):
        """Последний заезд на дату и выезд после него (если был). → (заезд, выезд)"""
        ev = self.for_person(fio_n, dolzh)
        ins = [e["date"] for e in ev if e["event"] == "Заезд" and e["date"] <= date]
        last_in = ins[-1] if ins else None
        outs = [e["date"] for e in ev if e["event"] == "Выезд" and e["date"] <= date and (last_in is None or e["date"] >= last_in)]
        if last_in is None:
            outs = [e["date"] for e in ev if e["event"] == "Выезд" and e["date"] <= date]
            return None, (outs[-1] if outs else None)
        return last_in, (outs[0] if outs else None)

    def for_person(self, fio_n, dolzh=""):
        """События по ФИО; если у однофамильцев разные должности — фильтр по должности."""
        ev = self.events.get(fio_n, [])
        if dolzh and ev:
            dl = norm.low(dolzh)[:15]
            same = [e for e in ev if norm.low(e["dolzh"])[:15] == dl]
            if same:
                return same
        return ev


# ------------------------------------------------------------------ обучение
class Training:
    """Списки обучения: по колонке отчётной даты «+» → ПМ, «н/н» → НН."""

    def __init__(self, path, passwords, date, kind, log):
        self.marks = {}  # ФИО(норм) → dict(tab, mark, fio, dolzh, kind)
        b = Book(path, passwords)
        data = b.rows(b.sheets[0])
        h = _find_header(data, ["фио"]) or 0
        hd = data[h]
        cday = None
        for j, v in enumerate(hd):
            if norm.to_date(v) == date:
                cday = j
                break
        if cday is None:
            log(f"  ! {b.name}: нет колонки с датой {date:%d.%m.%Y}")
            return
        cf, ct, cdl = _col(hd, "фио"), 1, _col(hd, "должн")
        for r in data[h + 1:]:
            if cday >= len(r):
                continue
            m = norm.low(r[cday]).replace(" ", "")
            if not m:
                continue
            mark = "ПМ" if m.startswith("+") else ("НН" if m in ("н/н", "нн", "н\\н") else "")
            if not mark:
                continue
            self.marks[norm.fio(r[cf])] = dict(tab=norm.tab(r[ct]), mark=mark, fio=norm.text(r[cf]),
                                              dolzh=norm.text(r[cdl]) if cdl is not None else "", kind=kind)
        log(f"  {b.name}: на {date:%d.%m.%Y} отметок {len(self.marks)}")


# ------------------------------------------------------------------ аутстаффинг
class Outstaff:
    """Файл группы аутстафферов: лист «ФАКТ» (работают) и «Выезд» (с датой выезда).
    Приоритетный источник по аутстаффу: кто работает, организация, объект, даты, договор."""

    def __init__(self, path, passwords, log):
        self.recs = defaultdict(list)  # ФИО(норм) → [dict]
        b = Book(path, passwords)
        n_w = n_l = 0
        for s in b.sheets:
            data = b.rows(s)
            h = _find_header(data, ["фио"])
            if h is None:
                continue
            hd = data[h]
            col = lambda k: _col(hd, k)
            cf, cdl, cob, cin, cout, corg, cdog = (col("фио"), col("должн"), col("объект"), col("дата заезда"),
                                                   col("дата выезда"), col("ооо"), col("договор"))
            if corg is None:
                corg = col("организац")
            left_sheet = "выезд" in norm.low(s)
            for r in data[h + 1:]:
                r = list(r) + [""] * 14
                f = norm.fio(r[cf])
                if not f:
                    continue
                g = lambda c: norm.text(r[c]) if c is not None else ""
                org = re.sub(r"^ооо\s*гсп-2\s*/\s*", "", g(corg), flags=re.I).strip()
                rec = dict(fio=g(cf), dolzh=g(cdl), obj=g(cob), org=org, contract=g(cdog),
                           date_in=_xl_date(r[cin]) if cin is not None else None,
                           date_out=_xl_date(r[cout]) if cout is not None else None, sheet=s, left_sheet=left_sheet)
                self.recs[f].append(rec)
                n_l += left_sheet
                n_w += not left_sheet
        log(f"  {b.name}: работают {n_w}, выехали {n_l}")

    def state(self, fio_n, date):
        """(«ФАКТ» | «Выезд», запись) на дату или (None, None). Повторный заезд после выезда — «ФАКТ»."""
        recs = [r for r in self.recs.get(fio_n, []) if not r["date_in"] or r["date_in"] <= date]
        if not recs:
            return None, None
        rec = max(recs, key=lambda r: (r["date_in"] or dt.date.min, not r["left_sheet"]))
        if rec["date_out"] and rec["date_out"] < date:
            return "Выезд", rec
        if rec["left_sheet"] and not rec["date_out"]:
            return "Выезд", rec
        return "ФАКТ", rec


def _xl_date(v):
    """Дата из ячейки: обычная, текстом или числом Excel (46344)."""
    x = norm.to_date(v)
    if x:
        return x
    try:
        f = float(str(v).replace(",", "."))
        if 30000 < f < 70000:
            return dt.date(1899, 12, 30) + dt.timedelta(days=int(f))
    except ValueError:
        pass
    return None


# ------------------------------------------------------------------ реестр «Репозиторий»
class Registry:
    """Реестр объектов: статус номенклатурной группы и наименование; лист «Замены»."""

    def __init__(self, path, passwords, log):
        self.status = {}     # маска НГ → статус
        self.name = {}       # маска НГ → наименование НГ
        self.by_name = {}    # наименование (low) → маска
        self.project = {}    # маска НГ → краткое наименование проекта
        self.replace = {}    # маска НГ старая → новая
        b = Book(path, passwords)
        sheet = "Реп" if "Реп" in b.sheets else b.sheets[0]
        data = b.rows(sheet)
        h = _find_header(data, ["номенклатурная группа"]) or 0
        hd = data[h]
        cm = _col(hd, "номенклатурная группа")
        cn = _col(hd, "наименование номенклатурной")
        cs = _col(hd, "статус нг")
        cp = _col(hd, "наименование проекта краткое")
        for r in data[h + 1:]:
            m = norm.repo(r[cm])
            if not norm.is_mask(m):
                continue
            st = norm.text(r[cs]) if cs is not None else ""
            # если у объектов одной НГ разные статусы — оставляем «действующая», если она есть
            if m not in self.status or norm.low(st).startswith("действ"):
                self.status[m] = st
            if cp is not None and norm.text(r[cp]) and m not in self.project:
                self.project[m] = norm.text(r[cp])
            if cn is not None and norm.text(r[cn]):
                self.name[m] = norm.text(r[cn])
                self.by_name[norm.low(r[cn])] = m
        if "Замены" in b.sheets:
            for r in b.rows("Замены")[1:]:
                a, z = norm.text(r[0])[:23], norm.text(r[1])[:23]
                if norm.is_mask(a) and norm.is_mask(z):
                    self.replace[a] = z
        log(f"  {b.name}: {len(self.status)} номенклатурных групп, замен {len(self.replace)}")


# ------------------------------------------------------------------ общий индекс людей
class PeopleIndex:
    """Объединяет табель текущий и итоговый файл: поиск по табельному и по ФИО."""

    def __init__(self, tabel, itog, staff=None):
        self.by_tab = {}
        self.from_staff = set()
        if itog:
            for t, p in itog.people.items():
                self.by_tab[t] = Person(tab=t, fio=p["fio"], fio_n=norm.fio(p["fio"]), dolzh=p["dolzh"],
                                        dept=p["dept"], op=p["op"], org=p["org"], fired=p["fired"],
                                        outstaff=p["outstaff"])
        if tabel:
            for t, rows in tabel.rows.items():
                x = rows[0]
                if t in self.by_tab:
                    self.by_tab[t].graph = x["graph"]
                else:
                    self.by_tab[t] = Person(tab=t, fio=x["fio"], fio_n=norm.fio(x["fio"]), dolzh=x["dolzh"],
                                            dept=x["dept"], graph=x["graph"], org="ГСП-2")
        # список работников 1С: новые принятые, которых ещё нет в табеле и в отчёте
        for x in staff or []:
            t = x["tab"]
            if t in self.by_tab:
                if not self.by_tab[t].graph:
                    self.by_tab[t].graph = x.get("graph", "")
                continue
            self.by_tab[t] = Person(tab=t, fio=x["fio"], fio_n=norm.fio(x["fio"]), dolzh=x.get("dolzh", ""),
                                    dept=x.get("dept", ""), op=x.get("op", ""), graph=x.get("graph", ""),
                                    org="ГСП-2", fired=x.get("fired"))
            self.from_staff.add(t)
        self.by_fio = defaultdict(list)
        for p in self.by_tab.values():
            self.by_fio[p.fio_n].append(p)

    def resolve(self, t):
        """Табельный из файла → (табельный из эталона или '', был ли исправлен)."""
        if t in self.by_tab:
            return t, False
        for v in norm.tab_variants(t):
            if v in self.by_tab:
                return v, True
        return "", False
