"""Шаблон явки (новая логика, с 20.11.2026).

Участок вставляет ФИО и виды времени в белые колонки листа «Явка» (можно блоком из своего файла).
Табельный, организация, должность, где числится и вчерашние данные подставляются формулами
по всей организации (скрытый лист «Вся организация»). Ошибки — красная строка и текст в «Проверке».
Вчерашний объект и вид работ — только подсказка, в ввод не подставляются.
"""
from collections import Counter, defaultdict

from openpyxl import Workbook
from openpyxl.formatting.rule import Rule
from openpyxl.utils import get_column_letter as CL
from openpyxl.styles import Alignment, Border, Font, GradientFill, PatternFill, Protection, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.worksheet.datavalidation import DataValidation

from . import norm

SHEET = "Явка"
MARK_SHEET = "Кто числится"       # по нему программа узнаёт новый шаблон при чтении
HEAD_ROW = 4
INPUT = ["ФИО (вставить)", "Вид времени", "Часы", "Объект (код репозитория)", "Вид работ (тип ТС в отчётный день)",
         "Вид сварки", "Категория ГДЛР", "Комментарий", "Табельный (если однофамилец)"]
AUTO = ["ФИО в 1С (как записан)", "Проект (по коду объекта)", "Наименование НГ (по коду объекта)", "Табельный", "Организация", "Должность",
        "Где числится (ОП / подразделение)", "Вчера код", "Вчера объект", "Вчера объект — расшифровка",
        "Вчера вид работ", "Вчера ГДЛР", "ПРОВЕРКА"]
# номера колонок серой части листа «Явка» (с J)
C_FIO, C_PROJ, C_NAME, C_TAB, C_ORG, C_DOLZH, C_WHERE, C_YC, C_YR, C_YRD, C_YTS, C_YGD, C_CHK = range(10, 23)
LF, LP, LN, LT, LO, LD, LW, LYC, LYR, LYD, LYT, LYG, LCK = (CL(i) for i in range(10, 23))
# служебные скрытые колонки листа «Явка» (поиск человека и тёзки)
C_KA, C_KB, C_NF, C_NB, C_NG = range(23, 28)
LKA, LKB, LNF, LNB, LNG = (CL(i) for i in range(23, 28))
NO_HOURS = ("АУТ", "ДПЗ", "ДПО")   # явочные коды без обязательных часов
NEED_REPO = ("ВМ", "ВМИ", "ДПЗ")   # без объекта — ошибка

H = Font(bold=True, color="FFFFFF")
HF = PatternFill("solid", fgColor="1F4E5A")
GR = PatternFill("solid", fgColor="5D6D72")
AUTO_FILL = PatternFill("solid", fgColor="EEF3F4")
THIN = Side(style="thin", color="BFBFBF")
B = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WR = Alignment(wrap_text=True, vertical="center")
UNLOCK = Protection(locked=False, hidden=False)
HIDE = Protection(locked=False, hidden=True)  # формула не видна, сортировка не блокируется


def solid(c):  # в условном формате нужны оба цвета, иначе Excel заливку не показывает
    return PatternFill(fill_type="solid", start_color=c, end_color=c)


def grad(a, b):
    return GradientFill(type="linear", degree=0, stop=(a, b))


def cf(ws, rng, formula, fill=None, font=None, stop=False):
    r = Rule(type="expression", dxf=DifferentialStyle(fill=fill, font=font), stopIfTrue=stop)
    r.formula = [formula]
    ws.conditional_formatting.add(rng, r)


def fio_key(f):
    """Ключ без дополнений (дата рождения, год, «*»): ФИО для поиска человека."""
    return norm.fio(f).replace("Ё", "Е")


def full_key(f):
    """Ключ с дополнениями, как записано в 1С: тёзок в базе различают по дате рождения, году или «*»."""
    return " ".join(str(f).replace("\xa0", " ").upper().replace("Ё", "Е").split())


def build_objects(d, reg=None):
    """Все объекты: наши (список для явки) + весь реестр: (код, проект, наименование НГ, статус, «да»/«нет» — наш ли)."""
    objs = {}
    for m, v in d.our_repo.items():
        objs[m] = dict(project=v.get("project") or "", name=v.get("ng_name") or "", status="", ours=True)
    if reg:
        for m, st in reg.status.items():
            o = objs.setdefault(m, dict(project="", name="", status="", ours=False))
            o["status"] = st
            o["name"] = o["name"] or reg.name.get(m, "")
            o["project"] = o["project"] or getattr(reg, "project", {}).get(m, "")
    for o in objs.values():
        if not o["status"] and reg:
            o["status"] = "нет в реестре"
    return sorted(((m, o["project"], o["name"], o["status"], "да" if o["ours"] else "нет")
                   for m, o in objs.items()),
                  key=lambda x: (x[4] != "да", (x[1] or x[2]).lower(), x[0]))


def object_decode_map(d, reg=None):
    """Код репозитория → «проект · наименование НГ» (расшифровка для людей)."""
    return {m: " · ".join(x for x in (p, n) if x) for m, p, n, _s, _o in build_objects(d, reg)}


# ------------------------------------------------------------------ общие данные (один раз на запуск)
class Common:
    """Вся организация + списки — готовятся один раз и используются во всех шаблонах."""

    def __init__(self, staff, itog, d, date, guess_repo, reg=None):
        self.d, self.date = d, date
        ip = itog.people if itog else {}
        cache = {}

        def repo(raw):
            if raw not in cache:
                cache[raw] = guess_repo(raw) if raw else ""
            return cache[raw]
        org = {}
        for p in staff:
            y = ip.get(p["tab"], {})
            fired = p.get("fired")
            if fired and fired < date - norm_days(60):
                continue  # давно уволенных не тащим
            aut = bool(y.get("outstaff"))  # карточка в 1С есть, но по отчёту УТ — аутстафф
            org[p["tab"]] = dict(tab=p["tab"], fio=p["fio"], dolzh=p["dolzh"], op=p["op"], dept=p["dept"],
                                 org=(y.get("org") if y.get("org") and y.get("org") != "ГСП-2" else "аутстафф") if aut else "ГСП-2",
                                 graph=p["graph"], weld=p.get("weld", ""), yc=y.get("code", ""),
                                 yr=repo(y.get("repo_name", "")), yts=y.get("ts", ""), ygd=y.get("gdlr", ""),
                                 st=(f"уволен {fired:%d.%m.%Y}" if fired and fired < date else ""), aut=aut)
        for t, y in ip.items():
            if t not in org:
                org[t] = dict(tab=t, fio=y["fio"], dolzh=y.get("dolzh", ""), op=y["op"], dept=y["dept"],
                              org=y.get("org") or "", graph="", weld="", yc=y["code"], yr=repo(y["repo_name"]),
                              yts=y.get("ts", ""), ygd=y.get("gdlr", ""), st="аутстафф" if y.get("outstaff") else "",
                              aut=True)
        self.rows = sorted(org.values(), key=lambda x: (x["fio"], x["tab"]))
        for x in self.rows:
            x["key"] = fio_key(x["fio"])
            x["full"] = full_key(x["fio"])
        by = defaultdict(list)
        for x in self.rows:
            by[x["key"]].append(x)
        self.same = {k: v for k, v in by.items() if k and len(v) > 1}   # тёзки: одинаковое ФИО без дополнения
        self.codes = sorted((k, v["name"]) for k, v in d.codes.items())  # все виды времени, и неявки
        take = {k for k, v in d.codes.items() if v["take"]}
        self.take = take
        self.hrs = [k for k, _ in self.codes if k in take and k not in NO_HOURS]
        self.repos = sorted((m, v.get("ng_name") or v.get("project") or "") for m, v in d.our_repo.items())
        self.objects = build_objects(d, reg)
        self.ts = sorted({y.get("ts", "") for y in ip.values() if y.get("ts")})
        self.gdlr = sorted({y.get("gdlr", "") for y in ip.values() if y.get("gdlr")})
        self.weld = sorted({p.get("weld", "") for p in staff if p.get("weld")})
        self.yest = itog.date if itog else None


def norm_days(n):
    import datetime as dt
    return dt.timedelta(days=n)


# ------------------------------------------------------------------ один шаблон
def write(path, title, group_tabs, cm: Common):
    """group_tabs — табельные группы (свои и аутстафф по вчерашнему отчёту)."""
    d, D = cm.d, cm.date
    grp = [x for x in cm.rows if x["tab"] in group_tabs and not x["st"].startswith("уволен")]
    R0 = HEAD_ROW + 1
    R1 = R0 + max(200, (3 * len(grp) + 1) // 2) - 1
    wb = Workbook()

    # --- как заполнять
    ws = wb.active
    ws.title = "Как заполнять"
    for t, bold in [(f"Явка на {D:%d.%m.%Y} — {title}", True), ("", False),
                    ("1. Лист «Явка», белые колонки A–I. ФИО — вставьте из своего файла (можно столбцом).", False),
                    ("   Человек ищется по всей организации: табельный, организация, должность, где числится и вчерашние", False),
                    ("   данные подставятся сами (серые колонки).", False),
                    ("   Колонка J «ФИО в 1С» — как человек записан в базе. Колонки K–L — расшифровка кода объекта из D (проект, наименование НГ).", False),
                    ("   ТЁЗКИ: если в организации есть люди с одинаковым ФИО, в 1С к ФИО добавлены дата рождения, год или «*». Пишите ФИО ровно", False),
                    ("   как в 1С (берите из листа «Кто числится», колонка B) — вместе с датой, годом или «*». Тёзка подсвечивается ФИОЛЕТОВЫМ:", False),
                    ("   проверьте в «ФИО в 1С», что это именно он. Если ФИО без дополнения неоднозначно — ошибка, впишите ФИО с дополнением.", False),
                    ("   «Вчера объект — расшифровка» — что за объект стоял у человека вчера (только подсказка).", False),
                    ("2. Вид времени, часы, объект (код репозитория), вид работ (тип ТС), вид сварки, категория ГДЛР —", False),
                    ("   из выпадающих списков или вставкой блоком из своего файла.", False),
                    ("   Указывайте фактический вид времени всех работников, в том числе неявку (МН, НН, В, Б, ОТ…).", False),
                    ("   Часы обязательны для видов явки (кроме дороги ДПЗ/ДПО и АУТ); для неявок (МН, Б, ОТ…) не нужны.", False),
                    ("   Объект обязателен для ВМ, ВМИ, ДПЗ. «Вчера объект» — только подсказка, сам не подставляется.", False),
                    ("3. Ошибки: строка заливается красным, вверху счётчик «ОШИБОК: N», в колонке «Проверка» — что не так.", False),
                    ("   Жёлтым — числится в другом подразделении (проверьте, ваш ли). Голубым — аутстафф. Зелёным — всё в порядке.", False),
                    ("   Однофамильцы — впишите табельный в колонку I.", False),
                    ("4. Колонки сортируются и фильтруются (стрелки в заголовках).", False),
                    ("5. «Кто числится» — работники группы по 1С и аутстафф по вчерашнему отчёту:", False),
                    ("   «НЕТ» — вчера работал, сегодня сведений по нему нет.", False),
                    ("6. «Коды и объекты» — виды времени и все коды репозитория с проектом, наименованием и статусом в реестре", False),
                    ("   (Ctrl+F или фильтр). В последней колонке отмечены объекты, разрешённые для загрузки.", False),
                    ("", False), ("Серые колонки — подсказки, не трогайте. Названия листов и колонок не меняйте, пароль не ставьте.", True)]:
        ws.append([t])
        ws.cell(ws.max_row, 1).font = Font(bold=bold, size=13 if ws.max_row == 1 else 11)
    ws.column_dimensions["A"].width = 115

    # --- вся организация (скрыт полностью)
    vo = wb.create_sheet("Вся организация")
    vo.append(["Табельный", "ФИО", "Должность", "ОП", "Подразделение", "Организация", "", "Вчера код", "Вчера объект",
               "Статус", "_ключ", "_ключ|группа", "Вчера ТС", "Вчера ГДЛР", "_полное"])
    for x in cm.rows:
        vo.append([x["tab"], x["fio"], x["dolzh"], x["op"], x["dept"], x["org"], None, x["yc"] or None, x["yr"] or None,
                   x["st"] or None, x["key"], f"{x['key']}|{1 if x['tab'] in group_tabs else 0}",
                   x["yts"] or None, x["ygd"] or None, x["full"]])
    NV = vo.max_row
    vo.protection.sheet = True
    vo.sheet_state = "veryHidden"
    V = lambda col: f"'Вся организация'!${col}$2:${col}${NV}"

    # --- списки (скрыт)
    sl = wb.create_sheet("Списки")
    sl.append(["Код", "Вид времени", "Репозиторий", "Наименование", "Вид работ (тип ТС)", "Категория ГДЛР", "Вид сварки",
               "Нужны часы", "", "Код объекта (все)", "Проект", "Наименование НГ"])
    L = (cm.codes, cm.repos, cm.ts, cm.gdlr, cm.weld, cm.hrs, cm.objects)
    for i in range(max(len(x) for x in L)):
        at = lambda lst, j=None: (lst[i][j] if j is not None else lst[i]) if i < len(lst) else None
        sl.append([at(cm.codes, 0), at(cm.codes, 1), at(cm.repos, 0), at(cm.repos, 1), at(cm.ts), at(cm.gdlr),
                   at(cm.weld), at(cm.hrs), None, at(cm.objects, 0), at(cm.objects, 1) or None, at(cm.objects, 2) or None])
    nC, nR, nT, nG, nW, nH, nA = (max(len(x), 1) + 1 for x in L)
    sl.protection.sheet = True
    sl.sheet_state = "veryHidden"
    obj_c, obj_p, obj_n = (f"Списки!${c}$2:${c}${nA}" for c in "JKL")

    objmap = {m: (p, n) for m, p, n, _s, _o in cm.objects}

    def decode(m):  # «проект · наименование НГ» по коду репозитория
        p, n = objmap.get(m, ("", ""))
        return " · ".join(x for x in (p, n) if x)

    # --- коды и объекты (видимый справочник)
    vk = wb.create_sheet("Коды и объекты")
    vk.append(["Код", "Вид времени", "", "Объекты группы (вчера): код", "Проект · наименование НГ", "Человек вчера", "",
               "ВСЕ ОБЪЕКТЫ: код репозитория", "Проект", "Наименование номенклатурной группы", "Статус в реестре",
               "Можно указывать в явке"])
    for c in vk[1]:
        if c.value:
            c.font, c.fill, c.alignment = H, HF, WR
    vk.row_dimensions[1].height = 32
    gr = Counter(x["yr"] for x in grp if x["yr"]).most_common()
    for i in range(max(len(cm.codes), len(gr), len(cm.objects))):
        a = cm.codes[i] if i < len(cm.codes) else (None, None)
        b = gr[i] if i < len(gr) else (None, None)
        o = cm.objects[i] if i < len(cm.objects) else (None,) * 5
        vk.append([a[0], a[1], None, b[0], decode(b[0]) if b[0] else None, b[1], None,
                   o[0], o[1] or None, o[2] or None, o[3] or None, o[4]])
    for k, w in zip("ABCDEFGHIJKL", (8, 46, 3, 26, 60, 12, 3, 26, 32, 60, 24, 16)):
        vk.column_dimensions[k].width = w
    NK = max(vk.max_row, 2)
    vk.freeze_panes = "A2"
    vk.auto_filter.ref = f"H1:L{NK}"
    cf(vk, f"K2:L{NK}", 'OR(LEFT(LOWER($K2),6)="закрыт",LEFT(LOWER($K2),7)="аннулир")', solid("FFC7CE"), Font(color="9C0006"))
    vk.protection.sheet = True
    vk.protection.autoFilter = False
    vk.protection.formatColumns = False

    # --- кто числится
    sp = wb.create_sheet(MARK_SHEET, 1)
    yl = f" «Вчера» — отчёт УТ за {cm.yest:%d.%m}." if cm.yest else ""
    sp.append([f"Кто числится: {title} на {D:%d.%m.%Y} — {len(grp)} чел. (1С и аутстафф по вчерашнему отчёту).{yl}"])
    sp["A1"].font = Font(bold=True, size=12)
    sp.append(["Табельный", "ФИО (как в 1С — вписывайте в явку так же)", "Тёзки (другие с таким же ФИО)", "Должность",
               "Организация", "Подразделение", "График", "Вид сварки", "Вчера код", "Вчера объект",
               "Вчера объект — расшифровка", "Вчера вид работ", "Вчера ГДЛР", "В явке сегодня"])
    for c in sp[2]:
        c.font, c.fill, c.alignment, c.border = H, HF, WR, B
    work = cm.take - {"ДПО"}
    twin_fill = PatternFill("solid", fgColor="E4DFEC")
    for i, x in enumerate(sorted(grp, key=lambda z: (z["aut"], z["dept"], z["fio"])), 3):
        yw = "TRUE" if x["yc"] in work else "FALSE"
        others = [y for y in cm.same.get(x["key"], []) if y["tab"] != x["tab"]]
        twins = "; ".join(f'{y["fio"]} · {y["dept"] or y["op"]}' for y in others) if others else None
        sp.append([x["tab"], x["fio"], twins, x["dolzh"], x["org"], x["dept"], x["graph"], x["weld"], x["yc"], x["yr"],
                   decode(x["yr"]) if x["yr"] else None, x["yts"], x["ygd"],
                   f'=IF(COUNTIF(Явка!${LT}${R0}:${LT}${R1},A{i})>0,"да",IF({yw},"НЕТ","нет"))'])
        for j in range(1, 15):
            sp.cell(i, j).protection = HIDE if j == 14 else UNLOCK
            sp.cell(i, j).border = B
            if others and j in (2, 3):
                sp.cell(i, j).fill = twin_fill
    NS = max(sp.max_row, 3)
    for k, w in zip("ABCDEFGHIJKLMN", (13, 40, 52, 28, 16, 40, 28, 12, 10, 26, 60, 22, 28, 12)):
        sp.column_dimensions[k].width = w
    sp.freeze_panes = "C3"
    sp.auto_filter.ref = f"A2:N{NS}"
    cf(sp, f"N3:N{NS}", 'N3="НЕТ"', grad("FF0000", "FFC7CE"), Font(color="FFFFFF", bold=True))
    cf(sp, f"N3:N{NS}", 'N3="да"', solid("C6EFCE"), Font(color="006100", bold=True))
    _protect(sp)

    # --- явка
    ya = wb.create_sheet(SHEET, 1)
    ya["A1"] = f"Явка на {D:%d.%m.%Y} — {title}"
    ya["A1"].font = Font(bold=True, size=14)
    ya["A3"] = "ЗАПОЛНЯЕТЕ ВЫ — белые колонки A–I (можно вставлять блоком из своего файла)"
    ya["J3"] = "ПОДСТАВЛЯЕТСЯ САМО — серые колонки, не трогать"
    ya["A3"].font = Font(bold=True, color="1F4E5A")
    ya["J3"].font = Font(bold=True, color="5D6D72")
    for j, h in enumerate(INPUT + AUTO, 1):
        c = ya.cell(HEAD_ROW, j, h)
        c.font, c.alignment, c.border = H, WR, B
        c.fill = HF if j <= len(INPUT) else GR
    ya.cell(HEAD_ROW, C_CHK).fill = PatternFill("solid", fgColor="C00000")
    for j, h in zip((C_KA, C_KB, C_NF, C_NB, C_NG), ("_ФИО полное", "_ФИО без доп.", "_совп. полное", "_совп. без доп.", "_совп. в группе")):
        ya.cell(HEAD_ROW, j, h).font = Font(color="808080")
    nk = f'Списки!$A$2:$A${nC}'
    for r in range(R0, R1 + 1):
        a = f'SUBSTITUTE(A{r},CHAR(160)," ")'
        # служебные колонки: ФИО как в 1С (с дополнением) и без дополнения (до даты, года, «*») и число совпадений
        ya.cell(r, C_KA, f'=IF(A{r}="","",UPPER(TRIM(SUBSTITUTE(SUBSTITUTE({a},"ё","е"),"Ё","Е"))))')
        ya.cell(r, C_KB, (
            f'=IF(A{r}="","",UPPER(TRIM(SUBSTITUTE(SUBSTITUTE(IFERROR(LEFT({a},MIN(IFERROR(FIND({{"0","1","2","3","4","5","6","7","8","9","(","*"}},'
            f'{a}&"0123456789(*"),LEN({a})+1))-1),{a}),"ё","е"),"Ё","Е"))))'))
        KA, KB = f"{LKA}{r}", f"{LKB}{r}"
        ka_esc = f'SUBSTITUTE({KA},"*","~*")'   # «*» в критерии COUNTIF/MATCH — подстановочный знак
        ya.cell(r, C_NF, f'=IF({KA}="","",COUNTIF({V("O")},{ka_esc}))')
        ya.cell(r, C_NB, f'=IF({KB}="","",COUNTIF({V("K")},{KB}))')
        ya.cell(r, C_NG, f'=IF({KB}="","",COUNTIF({V("L")},{KB}&"|1"))')
        NF, NB, NG = f"{LNF}{r}", f"{LNB}{r}", f"{LNG}{r}"
        T, O, J = f"{LT}{r}", f"{LO}{r}", f"{LF}{r}"
        tab = (f'IF(I{r}<>"",TRIM(I{r}),IF({NF}=1,INDEX({V("A")},MATCH({ka_esc},{V("O")},0)),'
               f'IF(AND({NF}=0,{NB}=1),INDEX({V("A")},MATCH({KB},{V("K")},0)),"")))')
        ya.cell(r, C_TAB, f'=IF(A{r}="","",{tab})')
        pos = f'MATCH({T},{V("A")},0)'
        ya.cell(r, C_FIO, f'=IF({T}="","",IFERROR(INDEX({V("B")},{pos})&"",""))')
        for col, src in ((C_ORG, "F"), (C_DOLZH, "C"), (C_YC, "H"), (C_YR, "I"), (C_YTS, "M"), (C_YGD, "N")):
            ya.cell(r, col, f'=IF({T}="","",IFERROR(INDEX({V(src)},{pos})&"",""))')
        ya.cell(r, C_WHERE, f'=IF({T}="","",IFERROR(INDEX({V("D")},{pos})&" / "&INDEX({V("E")},{pos}),""))')
        # расшифровка кода объекта из колонки D (проект и наименование НГ)
        mt = f'MATCH(TRIM(D{r}),{obj_c},0)'
        ya.cell(r, C_PROJ, f'=IF(TRIM(D{r})="","",IFERROR(INDEX({obj_p},{mt})&"",""))')
        ya.cell(r, C_NAME, f'=IF(TRIM(D{r})="","",IFERROR(INDEX({obj_n},{mt})&"",""))')
        # расшифровка вчерашнего объекта
        my = f'MATCH({LYR}{r},{obj_c},0)'
        pp, nn = f'INDEX({obj_p},{my})&""', f'INDEX({obj_n},{my})&""'
        ya.cell(r, C_YRD, f'=IF({LYR}{r}="","",IFERROR({pp}&IF(AND({pp}<>"",{nn}<>"")," · ","")&{nn},""))')
        need_repo = "OR(" + ",".join(f'B{r}="{x}"' for x in NEED_REPO) + ")"
        hint = f'IF({NG}=1,": «"&INDEX({V("B")},MATCH({KB}&"|1",{V("L")},0))&"»","")'
        ya.cell(r, C_CHK, (
            f'=IF(A{r}="","",IF({T}="",IF({NF}>1,"ОШИБКА: полные тёзки без отличий в ФИО — впишите табельный в I",'
            f'IF({NB}>1,"ОШИБКА: тёзки ("&{NB}&" чел.) — впишите ФИО с дополнением как в 1С"&{hint},'
            f'"ОШИБКА: нет в 1С — проверьте ФИО")),'
            f'IF(ISNA({pos}),"ОШИБКА: табельного нет в 1С",'
            f'IF(COUNTIF(${LT}${R0}:${LT}${R1},{T})>1,"ОШИБКА: человек указан дважды",'
            f'IF(LEFT(INDEX({V("J")},{pos}),6)="уволе","ОШИБКА: "&INDEX({V("J")},{pos}),'
            f'IF(B{r}="","ОШИБКА: не указан вид времени",'
            f'IF(COUNTIF({nk},B{r})=0,"ОШИБКА: неизвестный вид времени «"&B{r}&"»",'
            f'IF(AND(C{r}="",COUNTIF(Списки!$H$2:$H${nH},B{r})>0),"ОШИБКА: не указаны часы",'
            f'IF(AND(C{r}<>"",OR(NOT(ISNUMBER(C{r})),C{r}<=0,C{r}>24)),"ОШИБКА: часы — число от 1 до 24",'
            f'IF(AND(D{r}<>"",COUNTIF(Списки!$C$2:$C${nR},D{r})=0),"ОШИБКА: код объекта не наш / неверный: «"&D{r}&"»",'
            f'IF(AND(D{r}="",{need_repo}),"ОШИБКА: не указан объект (код репозитория)",'
            f'IF(AND(E{r}<>"",COUNTIF(Списки!$E$2:$E${nT},E{r})=0),"ОШИБКА: вид работ не из списка",'
            f'IF(AND(G{r}<>"",COUNTIF(Списки!$F$2:$F${nG},G{r})=0),"ОШИБКА: категория ГДЛР не из списка",'
            f'IF(AND(I{r}="",{NB}>1),"ТЁЗКА: в организации "&{NB}&" чел. с таким ФИО — проверьте, что это он (в 1С: «"&{J}&"»)"'
            f'&IF({O}<>"ГСП-2"," · аутстафф: "&{O},"")&IF(RIGHT(INDEX({V("L")},{pos}),1)="0"," · числится в другом подразделении",""),'
            f'IF({O}<>"ГСП-2","аутстафф: "&{O},'
            f'IF(RIGHT(INDEX({V("L")},{pos}),1)="0","внимание: числится в другом подразделении","ok"))))))))))))))))'))
        for j in range(1, C_CHK + 1):
            cell = ya.cell(r, j)
            cell.border = B
            if j <= 9:
                cell.protection = UNLOCK
            else:
                cell.protection, cell.fill = HIDE, AUTO_FILL
        for j in (C_KA, C_KB, C_NF, C_NB, C_NG):
            ya.cell(r, j).protection = HIDE
    for k, w in zip([CL(i) for i in range(1, C_CHK + 1)],
                    (34, 10, 7, 26, 22, 12, 24, 20, 14, 36, 30, 52, 13, 20, 24, 40, 9, 24, 52, 18, 22, 52)):
        ya.column_dimensions[k].width = w
    for j in (C_KA, C_KB, C_NF, C_NB, C_NG):   # служебные колонки скрыты
        ya.column_dimensions[CL(j)].hidden = True
    ya.row_dimensions[HEAD_ROW].height = 44
    ya.freeze_panes = f"B{R0}"
    ya.auto_filter.ref = f"A{HEAD_ROW}:{LCK}{R1}"
    for col, src, t in (("B", nk, "Вид времени"), ("D", f"Списки!$C$2:$C${nR}", "Код репозитория"),
                        ("E", f"Списки!$E$2:$E${nT}", "Вид работ"), ("F", f"Списки!$G$2:$G${nW}", "Вид сварки"),
                        ("G", f"Списки!$F$2:$F${nG}", "Категория ГДЛР")):
        dv = DataValidation(type="list", formula1=f"={src}", allow_blank=True, errorStyle="information",
                            showErrorMessage=True, errorTitle=t, error="Значения нет в списке — проверьте.")
        ya.add_data_validation(dv)
        dv.add(f"{col}{R0}:{col}{R1}")
    err = f'LEFT(${LCK}{R0},6)="ОШИБКА"'
    twin = f'LEFT(${LCK}{R0},5)="ТЁЗКА"'
    cf(ya, f"A{R0}:{CL(C_CHK - 1)}{R1}", err, grad("FF7C80", "FFE1E1"), Font(color="9C0006", bold=True))
    # тёзка — фиолетовым: ФИО (A), «ФИО в 1С», табельный и сама проверка
    cf(ya, f"A{R0}:A{R1} {LF}{R0}:{LF}{R1} {LT}{R0}:{LT}{R1}", twin, grad("B084CC", "E9DDF5"), Font(color="3F1D66", bold=True))
    cf(ya, f"{LCK}{R0}:{LCK}{R1}", err, grad("C00000", "FF4040"), Font(color="FFFFFF", bold=True), stop=True)
    cf(ya, f"{LCK}{R0}:{LCK}{R1}", twin, grad("7030A0", "B084CC"), Font(color="FFFFFF", bold=True), stop=True)
    cf(ya, f"{LCK}{R0}:{LCK}{R1}", f'LEFT(${LCK}{R0},8)="внимание"', grad("FFC000", "FFF2CC"), Font(color="7F4F00", bold=True), stop=True)
    cf(ya, f"{LCK}{R0}:{LCK}{R1}", f'LEFT(${LCK}{R0},8)="аутстафф"', grad("9DC3E6", "DDEBF7"), Font(color="1F4E79", bold=True), stop=True)
    cf(ya, f"{LCK}{R0}:{LCK}{R1}", f'${LCK}{R0}="ok"', grad("70AD47", "E2EFDA"), Font(color="FFFFFF", bold=True), stop=True)
    red, wf = solid("FF0000"), Font(color="FFFFFF", bold=True)
    cf(ya, f"C{R0}:C{R1}", f'OR(AND(C{R0}="",COUNTIF(Списки!$H$2:$H${nH},B{R0})>0),'
                           f'AND(C{R0}<>"",OR(NOT(ISNUMBER(C{R0})),C{R0}<=0,C{R0}>24)))', red, wf, True)
    cf(ya, f"D{R0}:D{R1}", f'OR(AND(D{R0}<>"",COUNTIF(Списки!$C$2:$C${nR},D{R0})=0),'
                           f'AND(D{R0}="",OR({",".join(f"$B{R0}=" + chr(34) + x + chr(34) for x in NEED_REPO)})))', red, wf, True)
    for col, rng in (("B", nk), ("E", f"Списки!$E$2:$E${nT}"), ("G", f"Списки!$F$2:$F${nG}")):
        cf(ya, f"{col}{R0}:{col}{R1}", f'AND({col}{R0}<>"",COUNTIF({rng},{col}{R0})=0)', red, wf, True)
    n_err = f'COUNTIF(${LCK}${R0}:${LCK}${R1},"ОШИБКА*")'
    ya["J1"] = f'=IF({n_err}>0,"ОШИБОК: "&{n_err}&" — исправьте красные строки","✓ Ошибок нет")'
    ya["N1"] = (f'="тёзки: "&COUNTIF(${LCK}${R0}:${LCK}${R1},"ТЁЗКА*")&" · внимание: "&COUNTIF(${LCK}${R0}:${LCK}${R1},"внимание*")'
                f'&" · аутстафф: "&COUNTIF(${LCK}${R0}:${LCK}${R1},"аутстафф*")'
                f'&" · ok: "&COUNTIF(${LCK}${R0}:${LCK}${R1},"ok")&" · всего строк: "&COUNTA($A${R0}:$A${R1})')
    ya.merge_cells("J1:M2")
    ya.merge_cells(f"N1:{LCK}2")
    ya["J1"].font = Font(bold=True, size=14)
    ya["J1"].alignment = Alignment(horizontal="center", vertical="center")
    ya["N1"].font = Font(size=10, color="5D6D72")
    ya["N1"].alignment = Alignment(vertical="center")
    cf(ya, "J1:M2", 'LEFT($J$1,6)="ОШИБОК"', grad("C00000", "FF4040"), Font(color="FFFFFF", bold=True, size=14))
    cf(ya, "J1:M2", 'LEFT($J$1,1)="✓"', grad("70AD47", "C6EFCE"), Font(color="FFFFFF", bold=True, size=14))
    for a in ("J1", "N1"):
        ya[a].protection = Protection(locked=True, hidden=True)
    _protect(ya)
    ya.protection.formatCells = False
    wb.security = WorkbookProtection(lockStructure=True)
    wb.active = 1
    wb.save(path)
    return len(grp)


def _protect(ws):
    ws.protection.sheet = True
    ws.protection.sort = False
    ws.protection.autoFilter = False
    ws.protection.formatColumns = False
    ws.protection.formatRows = False


# ------------------------------------------------------------------ чтение заполненного шаблона
def is_new(sheets):
    low = [norm.low(s) for s in sheets]
    return norm.low(SHEET) in low and norm.low(MARK_SHEET) in low


def read(data):
    """Лист «Явка» → (номер строки Excel, dict полей). Табельный: введённый (I) или подставленный (J)."""
    hd = [norm.low(x) for x in (data[HEAD_ROW - 1] if len(data) >= HEAD_ROW else [])]
    pos = {h: hd.index(norm.low(h)) for h in INPUT + AUTO if norm.low(h) in hd}
    g = lambda r, h: norm.text(r[pos[h]]) if h in pos and pos[h] < len(r) else ""
    for k, r in enumerate(data[HEAD_ROW:], start=HEAD_ROW + 1):
        fio = g(r, "ФИО (вставить)")
        if not fio:
            continue
        tab = g(r, "Табельный (если однофамилец)") or g(r, "Табельный")
        yield k, dict(tab=tab, fio=fio, code=r[pos["Вид времени"]] if "Вид времени" in pos else "",
                      hours=r[pos["Часы"]] if "Часы" in pos and pos["Часы"] < len(r) else "",
                      repo=g(r, "Объект (код репозитория)"), ts=g(r, "Вид работ (тип ТС в отчётный день)"),
                      weld=g(r, "Вид сварки"), gdlr=g(r, "Категория ГДЛР"), org=g(r, "Организация"),
                      note=g(r, "Комментарий"), check=g(r, "ПРОВЕРКА"))
