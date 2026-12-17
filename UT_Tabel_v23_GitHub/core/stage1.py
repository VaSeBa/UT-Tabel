"""Этап 1 «Явка»: сбор файлов подразделений, проверки строк, сверки с эталонами."""
import datetime as dt
import re
import os
from collections import defaultdict, Counter

from . import norm
from .collect import find_files, parse_file
from .refs import Outstaff, Tabel, Itog, Road, Training, Registry, PeopleIndex
from .xlio import XlOpenError

ERR, WARN, INFO = "Ошибка", "Предупреждение", "Инфо"


class Ctx:
    """Всё, что нужно проверкам: настройки, справочники, эталоны, журнал."""

    def __init__(self, cfg, dicts, log, progress):
        self.cfg, self.d, self.log, self.progress = cfg, dicts, log, progress
        self.date = cfg["date"]
        self.pw = cfg["passwords"]
        self.issues = []
        self.journal = []
        self.locked = []  # файлы, не открытые из-за пароля
        self.tabel = self.prev = self.itog = self.road = self.outstaff = self.reg = None
        self.trainings = []
        self.road_stale = False
        self.dropped_by_file = defaultdict(Counter)
        self.carry = []
        self.road_rows = []      # строки «заезд/выезд по дороге, в первичке нет» — в загрузку с жёлтой отметкой
        self.contractor_rows = []  # подряд / горячая аренда — не берём
        self.absence_rows = []  # v23: все исходные строки неявки/спецкодов
        self.submitted_absence_tabs = set()
        self.pm_rows = []        # «ПМ» из первички (в загрузку не идёт; ошибка, если ПМ не проведён в 1С)
        self._base = None
        self.staff = []

    def issue(self, level, typ, msg, row=None, hint="", **kw):
        it = dict(level=level, type=typ, msg=msg, hint=hint, op="", file="", sheet="", row="",
                  tab="", fio="", code="", hours="", repo="")
        if row:
            it.update(op=row.get("op", ""), file=row.get("file", ""), sheet=row.get("sheet", ""),
                      row=row.get("row", ""), tab=row.get("tab", ""), fio=row.get("fio_raw", ""),
                      code=row.get("code", ""), hours=row.get("hours_raw", "") or row.get("hours", ""),
                      repo=row.get("repo_raw", ""), path=row.get("path", ""))
            if level == ERR:
                row["err"] = True
            row.setdefault("issues", []).append(it)
            it["in_row"] = True
        it.update(kw)
        self.issues.append(it)

    def load_ref(self, key, title, factory):
        p = self.cfg.get(key, "")
        if not p:
            self.log(f"{title}: не указан — сверки по нему пропущены")
            return None
        if not os.path.exists(p):
            self.log(f"{title}: путь не найден — {p}")
            return None
        try:
            self.log(f"{title}:")
            return factory(p)
        except (XlOpenError, Exception) as e:  # сбой одного источника не останавливает работу
            self.log(f"  ! {title} не загружен: {e}")
            self.issue(ERR, "Источник не загружен", f"{title}: {e}", file=os.path.basename(p))
            return None


def pick_from_archive(folder, date, log):
    """Последний отчёт по УТ в архиве (папки по месяцам) с датой в имени раньше отчётной."""
    best = None
    for dp, _, files in os.walk(folder):
        for f in files:
            if f.startswith("~$") or not f.lower().endswith((".xlsx", ".xlsm", ".xlsb", ".xls")):
                continue
            m = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", f)
            if not m:
                continue
            try:
                d = dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            except ValueError:
                continue
            if d < date and (best is None or d > best[0]):
                best = (d, os.path.join(dp, f))
    if best:
        log(f"Архив отчётов УТ: взят отчёт за {best[0]:%d.%m.%Y} — {os.path.basename(best[1])}")
        return best[1]
    log("Архив отчётов УТ: нет отчёта раньше отчётной даты")
    return ""


def load_refs(c: Ctx):
    D = c.date
    if c.cfg.get("archive") and os.path.isdir(c.cfg["archive"]):
        p = pick_from_archive(c.cfg["archive"], D, c.log)
        if p:
            c.cfg["itog"] = p
    c.tabel = c.load_ref("tabel_cur", "Табель текущий", lambda p: Tabel(p, c.pw, c.log))
    c.prev = c.load_ref("tabel_prev", "Табель прошлого месяца", lambda p: Tabel(p, c.pw, c.log))
    c.itog = c.load_ref("itog", "Отчёт по УТ (ежедневный)", lambda p: Itog(p, c.pw, c.log, c.d))
    if c.itog and c.itog.date and c.itog.date != D - dt.timedelta(days=1):
        c.issue(WARN, "Отчёт по УТ не за вчера",
                f"Отчёт по УТ за {c.itog.date:%d.%m.%Y}, а отчётная дата {D:%d.%m.%Y}. "
                "Сверка «вчера» идёт по последнему имеющемуся дню.")
    c.road = c.load_ref("road_dir", "Дорога (папка)", lambda p: Road(p, c.pw, c.d, c.log))
    c.outstaff = c.load_ref("aut_file", "Файл аутстафферов", lambda p: Outstaff(p, c.pw, c.log))
    if c.road:
        last = max((e["date"] for v in c.road.events.values() for e in v), default=None)
        if not last or last < D:
            c.issue(WARN, "Дорога: нет данных на дату",
                    f"Последняя запись в файлах дороги — {last:%d.%m.%Y}" if last else "Файлы дороги пусты",
                    hint="сверки по дороге за отчётную дату не выполнялись")
            c.log("  ! в дороге нет данных на отчётную дату — сверки по дороге пропущены")
            c.road_stale = True
    for key, title in (("train_priem", "Обучение: список приёма"), ("train_mezh", "Обучение: список межвахты")):
        t = c.load_ref(key, title, lambda p, tt=title: Training(p, c.pw, D, tt, c.log))
        if t:
            c.trainings.append(t)
    c.reg = c.load_ref("registry", "Реестр «Репозиторий»", lambda p: Registry(p, c.pw, c.log))
    c.staff = []
    if c.cfg.get("staff") and os.path.isfile(c.cfg["staff"]):
        try:
            from .templates import load_staff
            c.staff = load_staff(c.cfg["staff"], c.pw)
            c.log(f"Список работников 1С: {len(c.staff)} чел. (новые принятые, графики)")
        except Exception as e:
            c.log(f"  ! список работников не прочитан: {e}")
    c.idx = PeopleIndex(c.tabel, c.itog, c.staff)



# ------------------------------------------------------------------ вспомогательные
def tabel_day(c, t):
    """Значение табеля на отчётный день и признак «разные значения».
    У переведённых внутри месяца две строки: по старому подразделению день пустой — его не учитываем."""
    if not c.tabel:
        return "", False
    vals = [v for v in c.tabel.day(t, c.date.day) if v]
    return (vals[0] if vals else ""), len(set(vals)) > 1


def is_num(v):
    return norm.hours(v) is not None


def yest(c, t):
    """Код вчера из итогового файла и его группа."""
    if not c.itog or t not in c.itog.people:
        return "", ""
    code = c.itog.people[t]["code"]
    info = c.d.code_info(code)
    return code, (info["group"] if info else "")


def road_events(c, person, fio_n="", dolzh=""):
    if not c.road:
        return []
    f = person.fio_n if person else fio_n
    return c.road.for_person(f, person.dolzh if person else dolzh)


def near(events, kind, d0, d1):
    return [e for e in events if e["event"] == kind and d0 <= e["date"] <= d1]


def repo_mask_by_name(c, name):
    n = norm.low(name)
    return c.d.repo_by_name.get(n) or (c.reg.by_name.get(n) if c.reg else "")


# ------------------------------------------------------------------ проверки строк
TYPO = {"ПДТ": "ПТД", "ВН": "ВМ", "BM": "ВМ"}


def check_codes(c, rows):
    kept, dropped = [], Counter()
    for r in rows:
        r["primary_code"] = r["code"]
        if r["code"] in c.d.code_fix:
            new = c.d.code_fix[r["code"]]
            c.issue(INFO, "Код исправлен", f"«{r['code']}» → «{new}» (лист «Замена кодов»)", r)
            r["code"] = new
        if re.fullmatch(r"\d+([.,]\d+)?", r["code"] or ""):
            num = r["code"]
            if r.get("hours") in (None, ""):
                r["hours"] = norm.hours(num)
            c.issue(WARN, "Число вместо кода", f"В колонке кода «{num}» — это не вид времени; поставлено «ВМ»"
                    + (f", часы {r['hours']}" if r.get("hours") not in (None, "") else ""), r,
                    "В колонке кода указывайте вид времени (ВМ, Я…), часы — в колонке часов")
            r["code"] = "ВМ"
        info = c.d.code_info(r["code"])
        if info is None:
            c.issue(ERR, "Код не существует", f"Код «{r['code']}» не является видом времени 1С (нет в справочнике)", r,
                    ("возможно, " + TYPO[r["code"]]) if r["code"] in TYPO else "Исправьте код или добавьте его в справочник")
            kept.append(r)
        elif info["take"]:
            r["group"] = info["group"]
            kept.append(r)
        else:
            dropped[r["code"]] += 1
            r["primary_hours"] = r.get("hours_raw", "")
            r["primary_repo"] = r.get("repo_raw", "")
            c.absence_rows.append(r)
            if r["code"] == "ПМ":
                c.pm_rows.append(r)
    if dropped:
        c.log("Неявки и спецкоды направлены на отдельную проверку: " + ", ".join(f"{k} — {v}" for k, v in dropped.most_common()))
    return kept


NO_TAB = {"Б/Н", "БН", "Н\\Д", "Н/Д", "НД", "-", "—", "НЕТ"}


def _org_norm(raw):
    return re.sub(r"[«»\"'\s]|ооо", "", norm.low(raw or ""))


def base_tabs(c):
    """Кто есть в базе на сегодня: список работников 1С (работающие) и отчёт УТ за вчера."""
    if c._base is None:
        s = {x["tab"] for x in (c.staff or [])}
        if c.itog:
            s |= set(c.itog.people)
        c._base = s
    return c._base


def check_people(c, rows):
    base = base_tabs(c)
    for r in rows:
        if r["tab"] in NO_TAB:
            r["tab"] = ""
        ref, fixed = c.idx.resolve(r["tab"]) if r["tab"] else ("", False)
        if ref and fixed:
            p0 = c.idx.by_tab[ref]
            if r["fio_n"] and p0.fio_n and r["fio_n"] != p0.fio_n:
                # «исправленный» табельный принадлежит другому человеку — не исправляем, только ошибка
                cand = c.idx.by_fio.get(r["fio_n"], [])
                hint = f"по табельному {ref}: {p0.fio}" + (f"; по ФИО табельный: {', '.join(x.tab for x in cand)}" if cand else "")
                c.issue(ERR, "ФИО не совпадает",
                        f"Табельный «{r['tab_raw']}» похож на {ref}, но ФИО другое — табельный не исправлен", r, hint)
                r["tab"] = "?" + r["fio_n"]  # ключ для поиска дублей
                continue
            c.issue(INFO, "Табельный № исправлен", f"«{r['tab_raw']}» → «{ref}»", r)
        if not ref:
            # пустой, «б/н» или чужой номер — пробуем найти по ФИО
            cand = c.idx.by_fio.get(r["fio_n"], [])
            org = _org_norm(r.get("org", ""))
            file_out = bool(org) and org != "гсп-2"
            why = ""
            if len(cand) == 1:
                p0 = cand[0]
                if base and p0.tab not in base:
                    why = (f"по ФИО найден только {p0.tab} — его нет в списке работников 1С и в отчёте УТ за вчера "
                           "(уволен?); табельный не подставлен")
            if len(cand) == 1 and not why:
                ref = cand[0].tab
                what = "не указан" if not r["tab_raw"] or r["tab"] == "" else f"«{r['tab_raw']}» не найден"
                c.issue(WARN, "Табельный № найден по ФИО", f"Табельный {what} — подставлен по ФИО", r, ref)
            else:
                hint = why or (("по ФИО несколько: " + ", ".join(p.tab for p in cand)) if cand else "по ФИО тоже не найден")
                if file_out and (not cand or why):
                    c.issue(ERR, "Аутстафф: нет в 1С", f"Организация «{r.get('org')}»: человека нет в отчёте УТ за вчера "
                            "— завести карточку или проверить (подряд / горячая аренда?)", r,
                            hint if why else "после заведения загрузить с табельным")
                else:
                    c.issue(ERR, "Табельный № не найден", f"«{r['tab_raw']}» нет в табеле текущем и в отчёте по УТ"
                            if not why else f"Табельный не указан; {why}", r, hint)
                r["tab"] = r["tab"] or ("?" + r["fio_n"])  # ключ для поиска дублей
                continue
        r["tab"] = ref
        p = c.idx.by_tab[ref]
        r["person"] = p
        if r["fio_n"] and p.fio_n and r["fio_n"] != p.fio_n:
            cand = c.idx.by_fio.get(r["fio_n"], [])
            hint = f"по табельному: {p.fio}" + (f"; по ФИО табельный: {', '.join(x.tab for x in cand)}" if cand else "")
            c.issue(ERR, "ФИО не совпадает", "ФИО в файле не совпадает с табельным номером", r, hint)
            r["show_file_fio"] = True  # в загрузке — ФИО как в файле, чтобы расхождение было видно
        if p.fired and p.fired < c.date:
            c.issue(ERR, "Уволен", f"Дата увольнения {p.fired:%d.%m.%Y}", r)


def previous_repo(c, p):
    code = p.get("repo_code", "")
    return code if norm.MASK_NG.fullmatch(code) else guess_repo(c, p["repo_name"])[0] if p.get("repo_name") else ""


def check_aut_return(c, rows):
    """Вчера АУТ: новые сведения сохраняем, расхождения — на уточнение."""
    if not c.itog:
        return
    for r in rows:
        yp = c.itog.people.get(r.get("tab") or "")
        if not yp or yp["code"] != "АУТ":
            continue
        prev_repo = previous_repo(c, yp)
        if r["code"] != "АУТ" or r.get("repo") != prev_repo:
            c.issue(WARN, "Вчера АУТ, сегодня явка" if r["code"] != "АУТ" else "АУТ: изменение объекта",
                    f"Вчера АУТ, 10 ч, объект {prev_repo or 'не указан'}; первичка: {r['code']}, "
                    f"{r.get('hours')} ч, объект {r.get('repo') or 'не указан'} — сведения сохранены", r,
                    "уточнить у подразделения; решение принимает персучёт")


def check_k_pm(c, rows):
    for r in rows:
        if r["code"] != "К" or not r.get("person") or r.get("show_file_fio"):
            continue
        v, differ = tabel_day(c, r["tab"])
        if not differ and norm.code(v) == "ПМ":
            r["code"] = "ПМ"
            r["group"] = (c.d.code_info("ПМ") or {}).get("group", "")
            r["k_pm"] = True
            c.issue(INFO, "К → ПМ", "В первичке К, на отчётную дату в табеле ПМ — поставлено ПМ", r)


def check_graph(c, rows):
    """«Я» у работника на вахтовом графике → «ВМ» (как делает персучёт)."""
    n = 0
    for r in rows:
        p = r.get("person")
        if r["code"] == "Я" and p and "вахт" in norm.low(p.graph):
            r["code"] = "ВМ"
            r["group"] = (c.d.code_info("ВМ") or {}).get("group", r.get("group", ""))
            c.issue(INFO, "Я → ВМ", "В файле «Я», график вахтовый — поставлено «ВМ»", r, p.graph)
            n += 1
    if n:
        c.log(f"«Я» на вахтовом графике заменено на «ВМ»: {n}")


def check_hours(c, rows):
    road_codes = {norm.code(x) for x in str(c.d.param("Коды дороги (часы фиксированные)", "ДП; ДПО")).split(";") if x.strip()}
    road_h = c.d.param("Часы дороги", 8.0)
    for r in rows:
        if r["code"] == "АУТ":
            if r["hours"] != 10:
                c.issue(WARN, "АУТ: часы", f"АУТ — 10 ч; в первичке {r['hours']} — исправлено", r)
                r["hours"] = 10
            continue
        if r["code"] in road_codes:
            # часы из файла не меняем; пусто — ставим часы дороги
            if r["hours"] is None:
                r["hours"] = road_h
                c.issue(INFO, "Часы не указаны", f"Для {r['code']} поставлено {road_h:g} ч", r)
            elif r["hours"] != road_h:
                c.issue(WARN, "Часы дороги", f"Для {r['code']} обычно {road_h:g} ч, в файле {r['hours']:g} — оставлено как в файле", r)
            continue
        h = r["hours"]
        if h is None:
            v, _ = tabel_day(c, r["tab"])
            if is_num(v):
                r["hours"] = norm.hours(v)
                if r.get("no_hours_col"):
                    c.issue(INFO, "Часы из табеля", "В форме нет часов — взяты из табеля по графику", r, v)
                else:
                    c.issue(WARN, "Часы не указаны", "Часы взяты из табеля по графику", r, v)
            elif c.itog and r["tab"] in c.itog.people and c.itog.people[r["tab"]]["hours"] and \
                    (c.d.code_info(c.itog.people[r["tab"]]["code"]) or {}).get("take"):
                r["hours"] = c.itog.people[r["tab"]]["hours"]
                c.issue(INFO if r.get("no_hours_col") else WARN, "Часы из отчёта за вчера",
                        "Часов нет ни в файле, ни в табеле — взяты из отчёта по УТ за вчера", r, r["hours"])
            elif r.get("group") == "В пути":
                r["hours"] = c.d.param("Часы неявки", 8.0)
                c.issue(INFO, "Часы не указаны", "Для дня в пути поставлено 8", r)
            else:
                c.issue(ERR, "Часы не указаны", "Нет часов ни в файле, ни в табеле", r)
        elif not (0 < h <= 24):
            c.issue(ERR, "Неверные часы", f"Часы «{r['hours_raw']}»", r)


def _repo_norm_name(v):
    return re.sub(r"\s+", "", norm.low(v))


def guess_repo(c, raw):
    """Код репозитория по тому, что написали вместо него.
    1) точное наименование НГ (наше или из реестра);
    2) номер проекта и порядковый номер (2005527-0141_… → 051-2005527.0141-03.000), если среди наших
       кодов вариант один (или ровно один совпадает по наименованию).
    Возвращает (маска, '') или ('', подсказка)."""
    n = _repo_norm_name(raw)
    if not n:
        return "", ""
    ours = c.d.our_repo
    by_name = {_repo_norm_name(v["ng_name"]): k for k, v in ours.items() if v["ng_name"]}
    if n in by_name:
        return by_name[n], ""
    if c.reg:
        for nm, m in c.reg.by_name.items():
            if _repo_norm_name(nm) == n and m in ours:
                return m, ""
    m = re.search(r"(\d{7})[.\-_](\d{3,4})", raw)
    if m:
        key = f"{m.group(1)}.{m.group(2).zfill(4)}"
    else:
        m = re.search(r"(\d{7})", raw)
        if not m:
            return "", ""
        key = m.group(1)
    cand = [k for k in ours if key in k]
    if len(cand) == 1:
        return cand[0], ""
    if len(cand) > 1:
        # уточняем по началу наименования
        same = [k for k in cand if ours[k]["ng_name"] and n.startswith(_repo_norm_name(ours[k]["ng_name"])[:25])]
        if len(same) == 1:
            return same[0], ""
        return "", "варианты: " + ", ".join(cand[:5])
    return "", ""


def _shpz_of(c, raw):
    """(код ШПЗ, наименование), если в репозитории указан бухгалтерский код ШПЗ: диапазон «.0019-0034»,
    пометка «(Линейный ИТР)» / «(ИТР* …)» или код из листа «Коды ШПЗ (бухгалтерия)»."""
    raw = norm.text(raw)
    if not raw:
        return None
    m = re.search(r"\d{3}-\d{7}(?:\.\d{4}(?:-\d{2}\.\d{3}|-\d{4})?)?", raw)
    if not m:
        return None
    code = m.group(0)
    if norm.is_mask(code):
        return None  # полный код репозитория — обычная проверка
    range_ = re.search(r"\.\d{4}-\d{4}\b", code)
    itr = re.search(r"итр", raw, re.I)
    if code in c.d.shpz and not norm.is_mask(code):
        return code, c.d.shpz[code]
    if range_ or itr or len(code) <= 11:
        return code, c.d.shpz.get(code, "")
    return None


def check_repo(c, rows):
    ours = c.d.our_repo
    for r in rows:
        m = r["repo"]
        if not m:
            hint, y = "", ""
            p = c.itog.people.get(r["tab"]) if c.itog else None
            if p and p["repo_name"]:
                y, _ = guess_repo(c, p["repo_name"])
                hint = "вчера: " + (y or p["repo_name"])
            what = "В форме подразделения нет колонки репозитория" if r.get("no_repo_col") else "У явки не указан репозиторий"
            c.issue(ERR, "Репозиторий: нет кода", what, r, hint)
            continue
        shpz = _shpz_of(c, r["repo_raw"])
        if shpz and (not norm.is_mask(m) or r["repo_raw"].strip() != m):
            code, name = shpz
            g = guess_repo(c, name)[0] if name else ""
            if g:
                r["repo"] = g
                c.issue(WARN, "Код ШПЗ вместо репозитория", f"«{r['repo_raw']}» — бухгалтерский код ШПЗ; "
                        f"по матрице это «{name}» → код репозитория {g}", r, "Указывайте код репозитория объекта, а не ШПЗ")
                m = g
            else:
                c.issue(ERR, "Код ШПЗ вместо репозитория", f"«{r['repo_raw']}» — бухгалтерский код ШПЗ"
                        + (f" («{name}»)" if name else "") + ", а нужен код репозитория объекта", r,
                        "Уточните объект и укажите код репозитория (ШПЗ — диапазон или категория ИТР, для УТ не подходит)")
                continue
        if not norm.is_mask(m):
            g, hint = guess_repo(c, r["repo_raw"])
            if g:
                r["repo"] = g
                c.issue(INFO, "Репозиторий исправлен", f"Наименование/неполный код «{r['repo_raw']}» заменён на код {g}", r)
                m = g
            else:
                c.issue(ERR, "Репозиторий: код не найден", "Не удалось определить код по значению", r, hint)
                continue
        elif r["repo_raw"] != m:
            c.issue(INFO, "Репозиторий исправлен", f"Убран лишний текст: «{r['repo_raw']}» → {m}", r)
        if c.reg:
            r["repo_status"] = c.reg.status.get(m) or "нет в реестре"
        if m not in ours:
            rep = c.reg.replace.get(m) if c.reg else ""
            st = c.reg.status.get(m) if c.reg else None
            c.issue(ERR, "Репозиторий: не наш код",
                    f"Код {m} (из файла подразделения) нет в списке наших кодов" + (f"; в реестре: «{st}»" if st else "; в реестре нет"), r,
                    f"замена по реестру: {rep}" + (" (наш)" if rep in ours else "") if rep else "")
            continue


def dedup(c, rows):
    """Одинаковые по ФИО, коду, объекту и часам — одна строка; конфликт — все варианты и источники."""
    by = defaultdict(list)
    out = []
    for r in rows:
        if r["tab"]:
            by[r["tab"]].append(r)
        else:
            out.append(r)
    for t, lst in by.items():
        uniq = {}
        for x in lst:
            key = (x["code"], x["repo"], x.get("hours"), x.get("fio_n"))
            if key in uniq:
                # Не теряем предупреждения о другом источнике при свёртке одинаковых строк.
                first = uniq[key]
                for it in x.get("issues", []):
                    if it not in first.get("issues", []):
                        first.setdefault("issues", []).append(it)
            else:
                uniq[key] = x
        if len(uniq) == 1:
            out.append(lst[0])
            continue
        where = "; ".join(f"{x['file']} [{x.get('sheet', '')}] стр.{x['row']} ({x['code']}, {x.get('hours')} ч, {x['repo'] or 'без репозитория'})" for x in lst)
        for x in uniq.values():
            c.issue(ERR, "Дубль с разными данными", f"Человек в {len(lst)} строках: {where}", x)
            out.append(x)
    return out


# ------------------------------------------------------------------ обучение
def add_training(c, rows):
    present = {r["tab"] for r in rows if r["tab"]}
    by_fio = defaultdict(list)
    for r in rows:
        by_fio[r["fio_n"]].append(r)
    added = []
    for tr in c.trainings:
        for fio_n, m in tr.marks.items():
            ref, _ = c.idx.resolve(m["tab"]) if m["tab"] else ("", False)
            if not ref:
                cand = c.idx.by_fio.get(fio_n, [])
                ref = cand[0].tab if len(cand) == 1 else ""
            fake = dict(op="", file=os.path.basename(c.cfg.get("train_priem" if "приём" in m["kind"] else "train_mezh", "")),
                        sheet="", row="", tab=ref, tab_raw=m["tab"], fio_raw=m["fio"], fio_n=fio_n, code=m["mark"],
                        hours=None, hours_raw="", repo="", repo_raw="", obj="", gdlr="", ts="", weld="", org="",
                        source=m["kind"])
            if not ref:
                c.issue(ERR, "Обучение: человек не найден", f"Отметка «{m['mark']}» — табельный не найден", fake)
                continue
            if ref in present:
                if m["mark"] == "ПМ" and any(r.get("tab") == ref and r.get("k_pm") for r in by_fio.get(fio_n, [])):
                    continue  # К → ПМ уже подтверждён табелем
                c.issue(ERR, "Обучение и явка", f"В списке обучения ({m['mark']}) и в явке подразделения",
                        by_fio.get(fio_n, [fake])[0] if by_fio.get(fio_n) else fake, m["kind"])
                continue
            p = c.idx.by_tab[ref]
            fake.update(person=p, op=p.op, fio_raw=p.fio, group="")
            if m["mark"] == "ПМ":
                v, _ = tabel_day(c, ref)
                fake["hours"] = norm.hours(v) if is_num(v) else c.d.param("Часы ПМ по умолчанию", 10.0)
            else:
                fake["hours"] = c.d.param("Часы неявки", 8.0)
            yp = c.itog.people.get(ref) if c.itog else None
            if yp and yp["repo_name"]:
                fake["repo"] = guess_repo(c, yp["repo_name"])[0]
            present.add(ref)
            added.append(fake)
    if added:
        c.log(f"Из списков обучения добавлено строк: {len(added)}")
    return rows + added


# ------------------------------------------------------------------ сверки
def check_tabel(c, rows):
    for r in rows:
        if not r["tab"] or r["source"] != "Подразделение":
            continue
        v, differ = tabel_day(c, r["tab"])
        if differ:
            vals = " / ".join(f"{x['dept'][:40]}: {x['days'].get(c.date.day) or 'пусто'}" for x in c.tabel.rows.get(r["tab"], []))
            c.issue(ERR, "Табель: разные значения на дату", f"В табеле текущем несколько строк с разными значениями — {vals}", r)
        info = c.d.code_info(norm.code(v)) if v and not is_num(v) else None
        if info and info["conflict"] and not (r.get("k_pm") and norm.code(v) == "ПМ"):
            c.issue(ERR, "Явка при неявке по табелю", f"В табеле на {c.date:%d.%m} — «{v}», а подразделение дало явку", r)


def check_yesterday_and_road(c, rows):
    D, win = c.date, dt.timedelta(days=int(c.d.param("Окно поиска заезда/выезда, дней", 2)))
    present = {r["tab"] for r in rows if r["tab"]}
    present |= c.submitted_absence_tabs
    present_fio = {r["fio_n"] for r in rows} | {c.idx.by_tab[t].fio_n for t in c.submitted_absence_tabs}
    for r in rows:
        p = r.get("person")
        if not p or r["source"] != "Подразделение":
            continue
        ev = road_events(c, p)
        today = [e for e in ev if D - dt.timedelta(days=1) <= e["date"] <= D]
        if today:
            r["road"] = "; ".join(f"{e['event'] or '?'} {e['date']:%d.%m} {e['route']}" for e in today)
        yamal = c.d.in_yamal(p.op) or c.d.in_yamal(r["op"])
        ycode, ygroup = yest(c, r["tab"])
        # Факт работы сохраняется; дорога в тот же день — только замечание.
        if near(ev, "Выезд", D, D) and r["code"] not in ("ДП", "ДПЗ", "ДПО"):
            c.issue(WARN, "Дорога: выезд, а в явке работа", f"Выезд по дороге {D:%d.%m}, в явке «{r['code']}»; код и часы сохранены",
                    r, "уточнить фактические часы у подразделения")
        if c.road and r["code"] in ("ДП", "ДПЗ", "ДПО"):
            kind = {"ДПЗ": "Заезд", "ДПО": "Выезд"}.get(r["code"])
            events = [e for e in ev if e["event"] in ("Заезд", "Выезд") and (not kind or e["event"] == kind)]
            exact = [e for e in events if e["date"] == D]
            if not exact:
                other = [e for e in events if D - win <= e["date"] <= D + win]
                if other:
                    dates = "; ".join(f"{e['event']} {e['date']:%d.%m}" for e in other)
                    c.issue(ERR, "Дорога: другая дата", f"Подано {r['code']} за {D:%d.%m}, в дороге: {dates} — дата не совпадает",
                            r, "проверить дату первички; код и часы не изменены")
                elif yamal and not c.road_stale:
                    c.issue(WARN, "Дорога: нет события на дату", f"{r['code']}: нет подтверждения дороги на {D:%d.%m}", r)
        # вчера неявка — сегодня явка
        if c.itog and r["code"] not in ("ДПЗ",):
            info = c.d.code_info(ycode)
            if ycode and info and not info["take"] and ycode != "ПМ":
                has_in = near(ev, "Заезд", D - win, D)
                if yamal and c.road and not c.road_stale and not has_in:
                    c.issue(WARN, "Явка без заезда", f"Вчера «{ycode}», сегодня «{r['code']}», заезда по дороге нет", r)
                elif not yamal:
                    c.issue(INFO, "Вчера неявка, сегодня явка", f"Вчера «{ycode}», сегодня «{r['code']}»", r)
        # аутстаффер
        if p.outstaff and near(ev, "Выезд", D, D):
            c.issue(INFO, "Выезд аутстаффера", f"Аутстаффер выехал {D:%d.%m}", r)

    # «потерянные»: вчера явка — сегодня нигде нет
    if c.itog:
        covered = {r["person"].op for r in rows if r.get("person") and r["source"] == "Подразделение"}
        covered |= {c.idx.by_tab[t].op for t in c.submitted_absence_tabs}
        missing_ops, locked_ops = Counter(), Counter()
        from .templates import is_excluded_op
        for t, p in c.itog.people.items():
            if t in present or is_excluded_op(p["op"], c.d):
                continue
            if in_locked(c, p["op"]):
                locked_ops[p["op"] or "(без ОП)"] += 1
                continue
            if p["op"] not in covered:
                info = c.d.code_info(p["code"])
                if info and info["take"]:
                    missing_ops[p["op"] or "(без ОП)"] += 1
                continue
            info = c.d.code_info(p["code"])
            if not info or not info["take"] or p["code"] == "ДПО":
                continue
            person = c.idx.by_tab.get(t)
            if person and c.d.is_office(person.graph):
                continue  # пятидневка: если код не прислали — не делаем
            if p["code"] in CARRY:
                c.carry.append((t, p, person))
                continue
            ev = road_events(c, person)
            out_ev = [e for e in ev if e["event"] == "Выезд" and D - dt.timedelta(days=1) <= e["date"] <= D]
            if out_ev:
                r = road_row(c, person, "ДПО", out_ev[0], p) if person and out_ev[0]["date"] == D else None
                c.issue(WARN, "Дорога: выезд, нет в явке",
                        f"Вчера «{p['code']}», выезд по дороге {out_ev[0]['date']:%d.%m} ({out_ev[0]['route']}), "
                        f"в первичке нет" + (" — добавлен ДПО, подтвердить" if r else ""), r, op=p["op"], tab=t,
                        fio=p["fio"], file=p["dept"], hint="подтвердить и поставить ДПО", ctx_yest=p["code"])
                if r:
                    c.road_rows.append(r)
                continue
            if c.outstaff and person and person.outstaff:
                st, rec = c.outstaff.state(person.fio_n, D)
                if st == "Выезд":
                    c.issue(WARN, "Аутстафф: выехал — закрыть карточку",
                            f"Вчера «{p['code']}», по файлу аутстафферов выезд "
                            f"{rec['date_out']:%d.%m.%Y}" if rec["date_out"] else "по файлу аутстафферов выехал",
                            None, op=p["op"], tab=t, fio=p["fio"], file=p["dept"], ctx_yest=p["code"],
                            hint=f"{rec['org']} — закрыть карточку в ЗУП, в явку не ставить")
                    continue
            c.issue(WARN, "Потерянный", f"Вчера «{p['code']}», сегодня нет ни в одном файле, выезда нет",
                    None, op=p["op"], tab=t, fio=p["fio"], file=p["dept"], ctx_yest=p["code"])
        for op, n in locked_ops.items():
            c.issue(WARN, "Не проверено: файл не открылся (пароль)",
                    f"Вчера в явке {n} чел. этого ОП, сегодня их нет в открытых файлах; есть неоткрытый файл: "
                    + "; ".join(f for f in c.locked if in_locked(c, op, f)), None, op=op)
        for op, n in missing_ops.items():
            c.issue(WARN, "ОП без файлов", f"Вчера в явке {n} чел., сегодня по этому ОП нет ни одной строки", None, op=op)

    # заезд по дороге, а в явке нет
    if c.road:
        for fio_n, ev in c.road.events.items():
            hit = [e for e in ev if e["date"] == D and e["event"] == "Заезд"]
            if not hit or fio_n in present_fio:
                continue
            cand = c.idx.by_fio.get(fio_n, [])
            if len(cand) > 1:
                dl = norm.low(hit[0]["dolzh"])[:15]
                cand = [p for p in cand if norm.low(p.dolzh)[:15] == dl] or cand
            if len(cand) > 1:
                c.issue(WARN, "Дорога: однофамилец", f"Заезд {D:%d.%m}: несколько человек с таким ФИО — уточните",
                        None, fio=hit[0]["dolzh"] and f"{fio_n.title()} ({hit[0]['dolzh']})" or fio_n.title(),
                        hint=", ".join(p.tab for p in cand))
                continue
            t = cand[0].tab if cand else ""
            if t in present:
                continue
            person = cand[0] if cand else None
            yp = c.itog.people.get(t) if (c.itog and t) else None
            r = road_row(c, person, "ДПЗ", hit[0], yp) if person else None
            c.issue(WARN, "Дорога: заезд, нет в явке",
                    f"Заезд {D:%d.%m} ({hit[0]['route']}), в первичке нет"
                    + (" — добавлен ДПЗ, подтвердить" if r else " — в 1С не найден"), r, tab=t,
                    fio=person.fio if person else fio_n.title(), op=person.op if person else "",
                    file=person.dept if person and person.dept else hit[0]["file"],
                    hint="подтвердить и поставить ДПЗ / ВМ" + ("" if r else "; завести в 1С"))
            if r:
                c.road_rows.append(r)


def road_row(c, person, code, ev, yest_p=None):
    """Строка для загрузки по событию дороги (в первичке человека нет): код ДПЗ/ДПО, часы дороги."""
    hours = c.d.param("Часы дороги", 8)
    try:
        hours = float(str(hours).replace(",", "."))
    except ValueError:
        hours = 8.0
    p = yest_p or {}
    r = dict(op=person.op or p.get("op", ""), file="Дорога (нет в первичке)", path="", sheet="", row="",
             tab=person.tab, tab_raw=person.tab, fio_raw=person.fio, fio_n=person.fio_n, code=code, hours=hours,
             hours_raw="", repo="", repo_raw=p.get("repo_name", ""), obj="", gdlr=p.get("gdlr", ""),
             ts=p.get("ts", ""), weld="", org=person.org or p.get("org", ""), source="Дорога (нет в первичке)",
             person=person, group=(c.d.code_info(code) or {}).get("group", ""))
    if r["repo_raw"]:
        r["repo"] = guess_repo(c, r["repo_raw"])[0]
    return r


CARRY = ("АУТ",)  # коды, которые в первичке не бывают и переносятся со вчера


def add_carry(c, rows):
    """«АУТ» (передан на аутстаффинг) переносится из вчерашнего отчёта без ошибки."""
    for t, p, person in c.carry:
        r = dict(op=p["op"], file=f"перенос из отчёта УТ {c.itog.date:%d.%m}" if c.itog.date else "перенос из отчёта УТ",
                 path="", sheet="", row="", tab=t, tab_raw=t, fio_raw=p["fio"], fio_n=norm.fio(p["fio"]),
                 code=p["code"], hours=10, hours_raw="", repo="", repo_raw=p["repo_name"], obj="",
                 gdlr=p.get("gdlr", ""), ts=p.get("ts", ""), weld="", org=p["org"], source="Перенос со вчера",
                 person=person, group=(c.d.code_info(p["code"]) or {}).get("group", ""))
        r["repo"] = previous_repo(c, p)
        c.issue(INFO, "Перенос со вчера", f"«{p['code']}» перенесён из отчёта УТ (в первичке не бывает)", r)
        rows.append(r)
    if c.carry:
        c.log(f"Перенесено со вчера («АУТ»): {len(c.carry)}")


def _is_aut(r):
    """Аутстаффер (как в core.is_outstaff, без циклического импорта)."""
    p = r.get("person")
    raw = (p.org if p and p.org else "") or r.get("org", "")
    org = re.sub(r"[«»\"'\s]|ооо", "", norm.low(raw))
    if org:
        return org != "гсп-2" or bool(p and p.outstaff)
    return bool(p.outstaff) if p else True


def check_outstaff(c, rows):
    """Аутстафф по файлу группы аутстафферов (приоритетный источник):
    есть в «ФАКТ» → норма (нет в 1С → завести карточку); «Выезд» → проверить явку / закрыть карточку;
    нет в файле → подряд / горячая аренда? Организации из справочника «Подряд и аренда» не берём совсем."""
    keep = []
    for r in rows:
        if c.d.contractors and _is_aut(r) and c.d.is_contractor(r.get("org") or (r["person"].org if r.get("person") else "")):
            c.contractor_rows.append(r)
            continue
        keep.append(r)
    if c.contractor_rows:
        c.log(f"Подряд / горячая аренда (справочник): {len(c.contractor_rows)} строк не берём")
    if not c.outstaff:
        return keep
    D = c.date
    try:  # дата файла аутстафферов: если он старше отчётной даты, новых заездов в нём нет
        fdate = dt.date.fromtimestamp(os.path.getmtime(c.cfg["aut_file"]))
    except (OSError, KeyError):
        fdate = D
    stale = fdate < D
    if stale:
        c.log(f"  Файл аутстафферов от {fdate:%d.%m.%Y} — старше отчётной даты: «нет в файле» только для справки")
    seen = set()
    for r in keep:
        if not _is_aut(r) or (not r.get("person") and not (r.get("org") or "").strip()):
            continue  # без организации и без табельного — уже ошибка «Табельный № не найден»
        seen.add(r["fio_n"])
        st, rec = c.outstaff.state(r["fio_n"], D)
        if st == "ФАКТ":
            r["aut_file"] = "ФАКТ"
            for it in r.get("issues", []):
                if it["type"] == "Аутстафф: нет в 1С":
                    it["type"] = "Аутстафф: завести карточку"
                    it["msg"] = "Есть в файле аутстафферов, в 1С нет — завести карточку в ЗУП"
                    it["hint"] = "; ".join(x for x in (rec["org"], rec["obj"], rec["date_in"] and f"заезд {rec['date_in']:%d.%m.%Y}",
                                                      rec["contract"] and f"договор {rec['contract']}") if x)
        elif st == "Выезд":
            r["aut_file"] = f"Выезд {rec['date_out']:%d.%m}" if rec["date_out"] else "Выезд"
            c.issue(WARN, "Аутстафф: выехал по файлу аутстафферов",
                    "По файлу аутстафферов выехал" + (f" {rec['date_out']:%d.%m.%Y}" if rec["date_out"] else "")
                    + ", а в явке есть", r, "проверить явку; если выехал — закрыть карточку в ЗУП")
        else:
            r["aut_file"] = "нет"
            if not r.get("person"):  # нет и в отчёте УТ за вчера, и в файле аутстафферов — для карточек
                for it in r.get("issues", []):
                    if it["type"] == "Аутстафф: нет в 1С":
                        it["hint"] = ((it.get("hint") or "") + "; " if it.get("hint") else "") + (
                            "в файле аутстафферов тоже нет" + (f" (файл от {fdate:%d.%m} — мог заехать позже)" if stale else "")
                            + " — подряд / горячая аренда? Если не ведём — внесите организацию в лист "
                            "«Подряд и аренда (не ведём)» справочника")
    # в «ФАКТ», заехал не позже даты, нет ни в явке, ни в 1С → завести карточку
    for f, recs in c.outstaff.recs.items():
        if f in seen:
            continue
        st, rec = c.outstaff.state(f, D)
        if st != "ФАКТ" or (rec["date_in"] and rec["date_in"] > D) or c.idx.by_fio.get(f):
            continue
        c.issue(WARN, "Аутстафф: в файле аутстафферов, нет в 1С и в явке",
                "По файлу аутстафферов работает, в 1С и в первичке нет", None, fio=rec["fio"], file=rec["obj"],
                hint="; ".join(x for x in (rec["org"], rec["dolzh"], rec["date_in"] and f"заезд {rec['date_in']:%d.%m.%Y}",
                                          rec["contract"] and f"договор {rec['contract']}") if x) + " — завести карточку в ЗУП",
                op="")
    return keep


def _training_tabs(c):
    """Табельные с отметкой в списках обучения на отчётную дату: табельный → отметка."""
    out = {}
    for tr in c.trainings:
        for fio_n, m in tr.marks.items():
            ref, _ = c.idx.resolve(m["tab"]) if m["tab"] else ("", False)
            if not ref:
                cand = c.idx.by_fio.get(fio_n, [])
                ref = cand[0].tab if len(cand) == 1 else ""
            if ref:
                out[ref] = m["mark"]
    return out


def check_pm(c, rows):
    """ПМ, поданный подразделением. В 1С его учтут, только если ПМ уже проведён (есть в списках обучения
    или вчера у человека ПМ). Иначе 1С его исключит — ошибка; персучёт проставит НН."""
    if not c.pm_rows:
        return []
    tr = _training_tabs(c)
    present = {r["tab"] for r in rows if r.get("tab")}
    out, ok = [], 0
    for r in c.pm_rows:
        t = r.get("tab", "")
        if t in NO_TAB:
            t = ""
        ref, _ = c.idx.resolve(t) if t else ("", False)
        if not ref:
            cand = c.idx.by_fio.get(r["fio_n"], [])
            ref = cand[0].tab if len(cand) == 1 else ""
        if ref and ref in present:
            continue  # у человека есть строка явки — разбирается там
        yp = c.itog.people.get(ref) if (ref and c.itog) else None
        if ref and (tr.get(ref) == "ПМ" or (yp and yp["code"] == "ПМ")):
            ok += 1
            continue
        r["tab"] = ref or ("?" + r["fio_n"])
        if ref:
            r["person"] = c.idx.by_tab[ref]
        r["group"] = ""
        r["repo"] = r.get("repo") or ""
        who = "" if ref else "человек в базе не найден; "
        c.issue(ERR, "ПМ без основания",
                f"{who}В первичке подано ПМ, но в списках обучения на {c.date:%d.%m} и в отчёте УТ за вчера ПМ нет — "
                "1С такую строку исключит (будет НН)", r,
                "проверьте приказ на обучение: проведите ПМ в 1С или проставьте НН")
        out.append(r)
    c.log(f"ПМ из первички: {len(c.pm_rows)}; подтверждены (обучение / ПМ вчера): {ok}; ошибок «ПМ без основания»: {len(out)}")
    return out


def add_context(c):
    """В каждую строку отчёта — картина: вчера, 15-е и последний день прошлого месяца, табель, дорога."""
    last = None
    if c.prev:
        some = next(iter(c.prev.rows.values()), None)
        last = max((d for d in range(28, 32) if some and some[0]["days"].get(d)), default=31) if some else 31
    for it in c.issues:
        t = it.get("tab", "")
        it["ctx_yest"] = yest(c, t)[0] if t else ""
        it["ctx_15"] = (c.prev.day(t, 15) or [""])[0] if (t and c.prev) else ""
        it["ctx_last"] = (c.prev.day(t, last) or [""])[0] if (t and c.prev) else ""
        it["ctx_tabel"] = tabel_day(c, t)[0] if t else ""
        p = c.idx.by_tab.get(t) if t else None
        ev = road_events(c, p) if p else []
        ins = [e for e in ev if e["event"] == "Заезд" and e["date"] <= c.date]
        outs = [e for e in ev if e["event"] == "Выезд" and e["date"] <= c.date]
        it["ctx_road"] = "; ".join(x for x in (
            f"заезд {ins[-1]['date']:%d.%m}" if ins else "", f"выезд {outs[-1]['date']:%d.%m}" if outs else "") if x)


def add_stay(c, rows):
    """Даты заезда и выезда по накопленным файлам дороги — в каждую строку явки."""
    if not c.road:
        return
    for r in rows:
        p = r.get("person")
        f, dl = (p.fio_n, p.dolzh) if p else (r["fio_n"], "")
        din, dout = c.road.stay(f, dl, c.date)
        r["road_in"], r["road_out"] = din, dout
        if din and (not dout or dout > c.date):
            r["road_days"] = (c.date - din).days + 1


def prev_month_last_day(date):
    return date.replace(day=1) - dt.timedelta(days=1)


def add_history(c, rows):
    """Вид времени по последнему отчёту УТ и по табелю на последний день прошлого месяца."""
    last = prev_month_last_day(c.date)
    for r in rows:
        t = r.get("tab", "")
        if not t or t.startswith("?"):
            continue
        if c.itog and t in c.itog.people:
            r["yest_code"] = c.itog.people[t]["code"] or "не заполнено"
        if c.prev:
            v = c.prev.day(t, last.day)
            r["prev_last"] = v[0] if v else ""


def road_analytics(c, rows):
    """Для аналитики: последний заезд/выезд и дни на вахте у всех, кто сегодня в явке."""
    out = []
    if not c.road:
        return out
    for r in rows:
        p = r.get("person")
        if not p:
            continue
        ev = road_events(c, p)
        if not ev:
            continue
        ins = [e for e in ev if e["event"] == "Заезд" and e["date"] <= c.date]
        outs = [e for e in ev if e["event"] == "Выезд" and e["date"] <= c.date]
        li = ins[-1]["date"] if ins else None
        lo = outs[-1]["date"] if outs else None
        on_site = (c.date - li).days + 1 if li and (not lo or lo < li) else ""
        out.append(dict(op=r["op"], tab=r["tab"], fio=p.fio, dolzh=p.dolzh, code=r["code"],
                        last_in=li, last_out=lo, days=on_site, route=ins[-1]["route"] if ins else ""))
    return out


def in_locked(c, op, only=None):
    """ОП упоминается в имени неоткрытого (пароль) файла — людей ОП не считаем не сдавшими."""
    if not c.locked or not op:
        return False
    stem = norm.low(re.sub(r"^ОП\s+", "", op).replace('"', ""))[:6]
    if len(stem) < 4:
        return False
    return any(stem in norm.low(f) for f in ([only] if only else c.locked))


# ------------------------------------------------------------------ запуск
MISSING_SOURCE = "Не подан подразделением"


def _repl_table(c):
    """Замена кода табеля для тех, кого нет в явке: «ВВ=В; В=В». Остальное: часы и коды «→ НН» (вахта) — НН."""
    raw = str(c.d.param("Замена кода табеля при неявке", "ВВ=В; В=В"))
    out = {}
    for part in re.split(r"[;,]", raw):
        if "=" in part:
            a, b = (x.strip() for x in part.split("=", 1))
            if a and b:
                out[norm.code(a) or a] = norm.code(b) or b
    return out


def _mk(level, typ, msg, hint=""):
    return dict(level=level, type=typ, msg=msg, hint=hint)


def build_missing(c, rows):
    """Остаточный файл: работники без принятой строки и без идентифицированной поданной неявки.
    Вид времени — из нашего табеля: по графику вахта (часы) → НН, ВВ → В, остальное как в табеле (отпуск, межвахта…).
    Репозиторий — последний из отчёта УТ. Если вчера у человека была явка (любой вид) — замечание: проверить,
    не из тех ли он, кого сегодня не дали в явку."""
    from .templates import is_excluded_op
    D = c.date
    present = {r["tab"] for r in rows if r.get("tab") and not r["tab"].startswith("?")} | c.submitted_absence_tabs
    tabs = set(c.itog.people) if c.itog else set()
    tabs |= {x["tab"] for x in (c.staff or [])}
    try:
        h_abs = float(str(c.d.param("Часы неявки", 8.0)).replace(",", "."))
    except ValueError:
        h_abs = 8.0
    repl = _repl_table(c)
    out, n_prev, n_err = [], 0, 0
    for t in sorted(tabs):
        if t in present:
            continue
        person = c.idx.by_tab.get(t)
        if not person:
            continue
        yp = c.itog.people.get(t) if c.itog else None
        op = person.op or (yp["op"] if yp else "")
        if is_excluded_op(op, c.d) or c.d.is_office(person.graph):
            continue  # офисные графики и исключённые ОП не заполняем
        if person.fired and person.fired < D:
            continue
        ycode = yp["code"] if yp else ""
        yinfo = c.d.code_info(ycode) if ycode else None
        yes_work = bool(yinfo and ycode != "ДПО" and (  # вчера явка (любой вид)
            yinfo["take"] or "выполнение трудовой функции" in norm.low(yinfo["name"])))
        org = person.org or (yp or {}).get("org", "")
        if "кндр" in norm.low(org) or c.d.is_contractor(org):
            continue
        aut = bool(person.outstaff or (yp and yp.get("outstaff")))
        if aut and not yes_work:
            continue  # у аутстаффера нет нашего табеля: берём только тех, у кого вчера была явка
        issues, g_code, g_hours, code = [], "", None, ""
        if aut:
            issues.append(_mk(WARN, "Аутстафф: нет в табеле", "Аутстаффер, табеля нет — вид времени не определён"))
        else:
            tv, differ = tabel_day(c, t)
            if differ:
                issues.append(_mk(ERR, "Табель: разные значения на дату", "В табеле текущем несколько строк с разными значениями"))
            if tv:
                g_code, g_hours = ("ВМ", norm.hours(tv)) if is_num(tv) else (norm.code(tv) or str(tv), None)
            ginfo = c.d.code_info(g_code) if g_code else None
            if not tv:
                issues.append(_mk(ERR, "Нет в табеле", f"В табеле текущем нет значения на {D:%d.%m} — вид времени не определён",
                                  "проверьте табель или поставьте код вручную"))
            elif g_code in repl:
                code = repl[g_code]
            elif is_num(tv) or (ginfo and ginfo["to_nn"]):
                code = "НН"
            else:
                code = g_code
                if ginfo is None:
                    issues.append(_mk(ERR, "Неизвестный код", f"Код табеля «{g_code}» нет в справочнике"))
        if yes_work:
            n_prev += 1
            ev = road_events(c, person)
            left = near(ev, "Выезд", D - dt.timedelta(days=1), D)
            if left:
                issues.append(_mk(INFO, "Выехал", f"Вчера «{ycode}», выезд по дороге {left[0]['date']:%d.%m}",
                                  "по табелю: " + (code or "—")))
            else:
                issues.append(_mk(WARN, "Вчера явка — сегодня не попал в явку",
                                  f"Вчера «{ycode}», сегодня нет ни в одном файле"
                                  + (f"; по табелю «{g_code}» → {code}" if code else ""),
                                  "проверьте: возможно, подразделение не подало его в явку"))
        n_err += any(i["level"] == ERR for i in issues)
        rn = yp["repo_name"] if yp else ""
        repo = guess_repo(c, rn)[0] if rn else ""
        yd = yp or {}
        out.append(dict(op=op, file=MISSING_SOURCE, path="", sheet="", row="", tab=t, tab_raw=t, fio_raw=person.fio,
                        fio_n=person.fio_n, code=code, hours=h_abs if code else None, hours_raw="", repo=repo,
                        repo_raw=rn, repo_status=(c.reg.status.get(repo, "") if (c.reg and repo) else ""), obj="",
                        gdlr=yd.get("gdlr", ""), ts=yd.get("ts", ""), weld="", org=person.org or yd.get("org", ""),
                        source=MISSING_SOURCE, person=person,
                        group=(c.d.code_info(code) or {}).get("group", "") if code else "",
                        g_code=g_code, g_hours=g_hours, issues=issues))
    out.sort(key=lambda r: (r["op"], r["person"].dept, r["fio_raw"]))
    add_history(c, out)
    add_stay(c, out)
    by = Counter(r["code"] or "(нет кода)" for r in out)
    c.log(f"Не поданы подразделениями (остаток): {len(out)} (вчера была явка: {n_prev}; ошибок в строках: {n_err}); по видам: "
          + ", ".join(f"{k} {v}" for k, v in by.most_common(8)))
    return out


def run(cfg, dicts, log=print, progress=lambda a, b, t="": None):
    c = Ctx(cfg, dicts, log, progress)
    log(f"=== Этап 1. Явка за {c.date:%d.%m.%Y} ===")
    progress(0, 100, "Загрузка эталонов")
    load_refs(c)
    files = find_files(cfg["root"], log) if cfg.get("root") else []
    rows = []
    for i, (op, path) in enumerate(files, 1):
        progress(10 + int(70 * i / max(len(files), 1)), 100, f"Файл {i} из {len(files)}")
        try:
            got, j = parse_file(op, path, c.date, c.pw, dicts, log)
        except Exception as e:  # сбой одного файла не останавливает остальные
            got, j = [], dict(op=op, file=os.path.basename(path), path=path, status="СБОЙ", sheets="",
                              rows=0, taken=0, note=f"{type(e).__name__}: {e}")
        rows += got
        c.journal.append(j)
        for note in j.get("date_notes", []):
            c.issue(WARN, "Дата первички", note, None, op=op, file=j["file"], path=path)
            for r in got:
                c.issue(WARN, "Дата первички", note, r)
        if j["status"] == "ПАРОЛЬ":
            c.locked.append(j["file"])
            c.issue(ERR, "Файл не открылся (пароль)", f"{j['file']}: {j['note']}. Люди из этого файла не считаются "
                    "не сдавшими — пришлите пароль или файл без пароля", None, op=op, file=j["file"], path=path,
                    hint="добавить пароль в настройках (поле «Пароли») или попросить файл без пароля")
        elif j["status"] != "OK":
            c.issue(ERR if j["status"] != "НЕТ ДАННЫХ" else WARN, "Файл не обработан",
                    f"{j['status']}: {j['note']}", None, op=op, file=j["file"], path=path)
    log(f"Строк с кодом из файлов: {len(rows)}")
    kndr = [r for r in rows if "кндр" in norm.low(r.get("org") or "")]
    if kndr:
        rows = [r for r in rows if "кндр" not in norm.low(r.get("org") or "")]
        log(f"КНДР: {len(kndr)} строк не берём (не работники ГСП-2 и не аутстафф)")
    c.kndr = len(kndr)
    progress(82, 100, "Проверки")
    rows = check_codes(c, rows)
    check_people(c, rows)
    check_k_pm(c, rows)
    check_graph(c, rows)
    check_hours(c, rows)
    check_repo(c, rows)
    check_aut_return(c, rows)
    rows = check_outstaff(c, rows)
    rows = dedup(c, rows)
    rows = add_training(c, rows)
    pm_err = check_pm(c, rows)
    from .absence import reconcile
    accepted_abs, c.submitted_absence_tabs = reconcile(c, rows + pm_err)
    progress(90, 100, "Сверки")
    check_tabel(c, rows)
    check_yesterday_and_road(c, rows)
    add_carry(c, rows)
    rows.extend(pm_err)
    rows.extend(accepted_abs)
    if c.road_rows:
        rows.extend(c.road_rows)
        c.log(f"Добавлено по дороге (нет в первичке, жёлтые): {len(c.road_rows)}")
    add_context(c)
    add_stay(c, rows)
    add_history(c, rows)
    c.hist_labels = (f"Отчёт УТ {c.itog.date:%d.%m}" if c.itog and c.itog.date else "Отчёт УТ (последний)",
                     f"Табель {prev_month_last_day(c.date):%d.%m} (пр. мес.)")
    rows.sort(key=lambda r: (r["op"], r["file"], str(r["sheet"]), r["row"] if isinstance(r["row"], int) else 0))
    ra = road_analytics(c, rows)
    n_err = sum(1 for i in c.issues if i["level"] == ERR)
    log(f"Итого строк загрузки (явка и неявка): {len(rows)}; замечаний: {len(c.issues)} (ошибок {n_err})")
    missing = build_missing(c, rows)
    return dict(ctx=c, rows=rows, issues=c.issues, journal=c.journal, road=ra, missing=missing)

