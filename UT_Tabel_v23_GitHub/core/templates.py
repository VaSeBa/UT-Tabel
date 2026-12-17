"""Предзаполненные шаблоны явки для подразделений.

Источники: «Список работников» на дату (1С), последний отчёт по УТ (вчерашние код, часы, объект),
табель текущий (часы по графику), справочники (явочные коды, наши коды репозитория).
Группировка: ОП + укрупнённое подразделение (СМУ-1, АТУ, …) по правилам листа «Группы подразделений».
Форма: «СМУ-1» (Ямал: СМУ и АТУ), «ЛИТР» (СМУ-5, СМУ-6: листы Рабочие и ИТР), «Стандарт» (остальные).
"""
import datetime as dt
import os
import re
from collections import Counter, defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from . import norm
from .xlio import Book

HEAD_FILL = PatternFill("solid", fgColor="305496")
HEAD_FONT = Font(bold=True, color="FFFFFF")
EDIT_FILL = PatternFill("solid", fgColor="FFFFFF")
LOCK_FILL = PatternFill("solid", fgColor="F2F2F2")
HINT_FILL = PatternFill("solid", fgColor="E7E6E6")
NEW_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
UNLOCK = Protection(locked=False)
FREE_ROWS = 30  # пустые строки внизу — для людей, которых нет в списке

DEFAULT_GROUPS = [(r"СМУ-(\d+)", r"СМУ-\1"), (r"Строительно-монтажное управление №\s*(\d+)", r"СМУ-\1"),
                  (r"Автотранспортн|Колонна|эксплуатации транспорта", "АТУ")]
DEFAULT_FORMS = [(r"СМУ-[56]$", "", "ЛИТР"),
                 (r"СМУ-\d+$|АТУ$", "бованенк;харасав;тамбей", "СМУ-1"),
                 (r".*", "", "Стандарт")]
ITR_SUBCATS = ("специалист", "руководител", "служащ")


# ------------------------------------------------------------------ исходные данные
def load_staff(path, passwords):
    """«Список работников» (1С): табельный, ФИО, должность, подкатегория, сварка, график, подразделение, ОП."""
    b = Book(path, passwords)
    data, h = None, None
    for sh in b.sheets:  # список может быть не на первом листе (рядом сводные)
        rows = b.rows(sh)
        hh = next((i for i, r in enumerate(rows[:30]) if any(norm.low(x).startswith("табельный номер") for x in r)
                   and any(norm.low(x) in ("фио", "сотрудник") for x in r)), None)
        if hh is not None:
            data, h = rows, hh
            break
    if data is None:
        raise ValueError("в файле не найден лист со списком (колонки «Табельный номер» и «ФИО» / «Сотрудник»)")
    hd = [norm.low(x) for x in data[h]]
    if h > 0:  # в новой форме часть заголовков (подразделение, ОП, функциональный блок) — строкой выше; «1», «2» — нумерация
        prev = [norm.low(x) for x in data[h - 1]]
        hd = [x or (prev[j] if j < len(prev) and not prev[j].isdigit() else "") for j, x in enumerate(hd)]

    def col(*starts):
        for s in starts:
            for j, c in enumerate(hd):
                if c.startswith(s):
                    return j
        return None
    fio_col = next((j for j, x in enumerate(hd) if x in ("фио", "сотрудник")), None)  # точное имя: «Сотрудник.…» — другие колонки
    c = dict(tab=col("табельный номер"), fio=fio_col, dolzh=col("должность"), sub=col("должность по штатному расписанию.подкатегория"),
             weld=col("сотрудник.принадлежность к способу сварки"), graph=col("график работы"),
             dept=col("подразделение"), op=col("подразделение.подразделение верхнего уровня"),
             func=col("подразделение.функциональное подчинение"), birth=col("дата рождения"),
             fired=col("дата увольнения"))
    out = []
    for r in data[h + 1:]:
        t = norm.tab(r[c["tab"]])
        if not t:
            continue
        g = lambda k: norm.text(r[c[k]]) if c[k] is not None and c[k] < len(r) else ""
        bd = norm.to_date(r[c["birth"]]) if c["birth"] is not None and c["birth"] < len(r) else None
        fd = norm.to_date(r[c["fired"]]) if c["fired"] is not None and c["fired"] < len(r) else None
        out.append(dict(tab=t, fio=g("fio"), dolzh=g("dolzh"), sub=g("sub"), weld=g("weld"), graph=g("graph"),
                        dept=g("dept"), op=g("op"), func=g("func"), birth=bd, fired=fd))
    return out


YAMAL = ("бованенк", "харасав", "тамбей", "ямал")
DEFAULT_EXCLUDE_OP = ("новый уренгой - основное", "основное подразделение", "учебный центр", "уфимское",
                      "центр корпоративного")


def is_excluded_op(op, d=None):
    pats = (d.exclude_ops if d is not None and d.exclude_ops else DEFAULT_EXCLUDE_OP)
    o = norm.low(op)
    return any(p in o for p in pats)


def region_of(op):
    """Ямал — одна зона (Бованенковское, Харасавэйское, Тамбейское, ЯМАЛ, АТУ ЯМАЛ): файлы сдаются по зоне."""
    return "Ямал" if any(y in norm.low(op) for y in YAMAL) else op_short(op)


ZONE_FUNCS = ("Департамент безопасности",)  # на Ямале сдаются одним файлом на всю зону (как СМУ и АТУ)


def rule_group(p):
    """Группа «кто сдаёт явку» по правилу (как сдают на практике):
    Ямал (все ОП зоны вместе): СМУ-N, АТУ (Департамент главного механика), Департамент безопасности;
    остальное — по ОП: «ОП Производство» / «ОП департамент»."""
    reg = region_of(p["op"])
    opn = op_short(p["op"])
    func = p.get("func", "")
    m = re.search(r"СМУ-(\d+)", p["dept"]) or re.search(r"Строительно-монтажное управление №\s*(\d+)", p["dept"])
    if m:
        return f"{reg} СМУ-{m.group(1)}"
    if func == "Департамент главного механика" or re.search(r"Автотранспортн|Колонна|эксплуатации транспорта", p["dept"], re.I):
        return f"{reg} АТУ"
    if func in ZONE_FUNCS:
        return f"{reg} {func}"
    if func == "Производство" or (not func and re.search(r"участ|цех|узел|поток", p["dept"], re.I)):
        return f"{opn} Производство"
    return f"{opn} {func or p['dept']}"


def rule_form(group):
    g = group.lower()
    if re.search(r"сму-[56]$", g):
        return "ЛИТР"
    if g.startswith("ямал ") and (re.search(r"сму-\d+$", g) or g.endswith(" ату")):  # СМУ и АТУ Ямала
        return "СМУ-1"
    return "Стандарт"


def group_of(dept, rules):
    for pat, repl in rules:
        m = re.search(pat, dept, re.I)
        if m:
            return m.expand(repl) if "\\" in repl else repl
    return dept


def form_of(op, group, rules):
    for gpat, ops, form in rules:
        if re.search(gpat, group, re.I) and (not ops or any(o.strip() in norm.low(op) for o in ops.split(";") if o.strip())):
            return form
    return "Стандарт"


def op_short(op):
    s = re.sub(r"^ОП\s+", "", op).replace('"', "").strip()
    return s or op


def safe_name(s):
    return re.sub(r'[\\/:*?"<>|]', "_", s).strip()


# ------------------------------------------------------------------ предзаполнение
def prefill(person, itog, tabel, d, date, guess_repo):
    """Код/часы/репозиторий на завтра по вчерашнему отчёту:
    вчера явка → тот же код; ДПЗ → ВМ (заехал); ДПО и неявки → пусто (подразделение отметит само)."""
    y = itog.people.get(person["tab"]) if itog else None
    code = hours = repo = ""
    gdlr = ts = ""
    if y:
        gdlr, ts = y.get("gdlr", ""), y.get("ts", "")
        info = d.code_info(y["code"]) if y["code"] else None
        if info and info["take"] and y["code"] != "ДПО":
            code = "ВМ" if y["code"] == "ДПЗ" else y["code"]
            hours = y["hours"] if y["code"] not in ("ДПЗ", "ДП") else ""
            repo = guess_repo(y["repo_name"]) if y["repo_name"] else ""
        if not repo and y["repo_name"]:
            repo = guess_repo(y["repo_name"])
    if code and tabel is not None:
        v = [x for x in tabel.day(person["tab"], date.day) if x] if date.month == (tabel.month or date.month) else []
        if v and norm.hours(v[0]) is not None:
            hours = norm.hours(v[0])
    if code in ("ДП", "ДПО", "ДПЗ"):
        hours = float(d.param("Часы дороги", 8.0))
    if code and not hours:
        hours = 10.0
    yest = (y["code"] or "не заполнено") if y else "нет в отчёте"
    return dict(code=code, hours=hours, repo=repo, gdlr=gdlr, ts=ts, yest=yest,
                yest_repo=y["repo_name"] if y else "")


# ------------------------------------------------------------------ оформление
def _head(ws, row, heads, widths, start_col=1):
    for j, (h, w) in enumerate(zip(heads, widths), start_col):
        c = ws.cell(row, j, h)
        c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BORDER
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 45


def _lists_sheet(wb, d):
    """Скрытый лист «Списки»: явочные коды и наши коды репозитория (для выпадающих списков и ВПР)."""
    ws = wb.create_sheet("Списки")
    ws.append(["Код", "Наименование вида времени", "Группа явки", "Репозиторий (маска)", "Наименование проекта", "Наименование НГ"])
    codes = sorted((c, v["name"], v["group"]) for c, v in d.codes.items() if v["take"] or c in {"МН", "МВ", "НН", "В", "ВВ", "Б", "ОТ", "ДО", "ОЖ", "ПТД"} or v.get("conflict"))
    repos = sorted((m, v["project"], v["ng_name"]) for m, v in d.our_repo.items())
    for i in range(max(len(codes), len(repos))):
        a = codes[i] if i < len(codes) else ("", "", "")
        b = repos[i] if i < len(repos) else ("", "", "")
        ws.append([a[0], a[1], a[2], b[0], b[1], b[2]])
    ws.sheet_state = "hidden"
    ws.protection.sheet = True
    return len(codes) + 1, len(repos) + 1


def fio_key(v):
    """Ключ ФИО — так же, как формула Excel: ПОДСТАВИТЬ(ПРОПИСН(СЖПРОБЕЛЫ(x));"Ё";"Е")."""
    return re.sub(r"\s+", " ", str(v or "").strip()).upper().replace("Ё", "Е")


def _staff_sheet(wb, allstaff):
    """Скрытый лист «Сотрудники»: весь список 1С — для поиска табельного/ОП/подразделения по ФИО."""
    ws = wb.create_sheet("Сотрудники")
    ws.append(["Табельный", "ФИО", "Ключ ФИО", "ОП", "Подразделение", "Должность", "Ключ ФИО|дата рождения"])
    for p in allstaff:
        k = fio_key(p["fio"])
        ws.append([p["tab"], p["fio"], k, p["op"], p["dept"], p["dolzh"],
                   f"{k}|{p['birth']:%d.%m.%Y}" if p.get("birth") else ""])
    ws.sheet_state = "hidden"
    ws.protection.sheet = True
    return len(allstaff) + 1


def f_tab(fio_cell):
    """Формула табельного по ФИО (жёлтые строки). ФИО может быть с датой рождения, как в 1С:
    «Иванов Иван Иванович (01.02.1980)» — дата отрезается, а у однофамильцев используется для выбора
    (если в списке 1С есть дата рождения). Иначе — просьба вписать табельный вручную."""
    F = fio_cell
    cut = f'MIN(FIND({{0,1,2,3,4,5,6,7,8,9}},{F}&"0123456789"),FIND("(",{F}&"("))'
    k = f'SUBSTITUTE(UPPER(TRIM(LEFT({F},{cut}-1))),"Ё","Е")'
    dt_ = f'MID({F},MIN(FIND({{0,1,2,3,4,5,6,7,8,9}},{F}&"0123456789")),10)'
    return (f'=IF({F}="","",IFERROR(IF(COUNTIF(Сотрудники!$C:$C,{k})>1,'
            f'IFERROR(INDEX(Сотрудники!$A:$A,MATCH({k}&"|"&{dt_},Сотрудники!$G:$G,0)),'
            f'"несколько с таким ФИО — впишите табельный"),'
            f'INDEX(Сотрудники!$A:$A,MATCH({k},Сотрудники!$C:$C,0))),"нет в списке 1С"))')


def f_by_tab(tab_cell, col):
    """ОП / подразделение / должность по табельному (col: D, E, F листа «Сотрудники»)."""
    return f'=IFERROR(INDEX(Сотрудники!${col}:${col},MATCH({tab_cell},Сотрудники!$A:$A,0)),"")'


def _fio_validation(ws, col, first, last, n_staff):
    dv = DataValidation(type="custom", formula1="TRUE", allow_blank=True, showErrorMessage=False)
    dv.promptTitle = "Новый человек"
    dv.prompt = ("Впишите ФИО (можно с датой рождения, как в 1С) — табельный, ОП и подразделение подтянутся. "
                 "Если однофамильцы — впишите табельный вручную.")
    dv.showInputMessage = True
    L = get_column_letter(col)
    dv.add(f"{L}{first}:{L}{last}")
    ws.add_data_validation(dv)


def _validations(ws, n_codes, n_repos, code_col, hours_col, repo_col, first, last):
    dv_code = DataValidation(type="list", formula1=f"=Списки!$A$2:$A${n_codes}", allow_blank=True,
                             showErrorMessage=True, errorTitle="Код вида времени",
                             error="Выберите код из списка. Указывайте фактическую явку или неявку.")
    dv_code.promptTitle, dv_code.prompt = "Код", "Укажите фактический вид времени."
    dv_code.showInputMessage = True
    dv_hours = DataValidation(type="decimal", operator="between", formula1="0", formula2="24", allow_blank=True,
                              showErrorMessage=True, errorTitle="Часы", error="Часы — число от 0 до 24")
    dv_repo = DataValidation(type="list", formula1=f"=Списки!$D$2:$D${n_repos}", allow_blank=True,
                             showErrorMessage=True, errorTitle="Репозиторий",
                             error="Выберите код репозитория из списка. Наименование объекта вместо кода не допускается.")
    dv_repo.promptTitle, dv_repo.prompt = "Репозиторий", "Код из списка (маска вида 051-2000796.0153-03.000)"
    dv_repo.showInputMessage = True
    for dv, col in ((dv_code, code_col), (dv_hours, hours_col), (dv_repo, repo_col)):
        L = get_column_letter(col)
        dv.add(f"{L}{first}:{L}{last}")
        ws.add_data_validation(dv)


def _protect(ws):
    ws.protection.sheet = True
    ws.protection.autoFilter = False
    ws.protection.sort = False
    ws.protection.formatColumns = False
    ws.protection.formatRows = False


def _instruction(wb, title, form, date, n_pref, n_all):
    ws = wb.create_sheet("Как заполнять", 0)
    ws.column_dimensions["A"].width = 110
    lines = [
        (f"{title} — явка за {date:%d.%m.%Y}", Font(bold=True, size=14)),
        (f"Форма: {form}. В списке {n_all} чел. (на основании списка работников 1С), "
         f"у {n_pref} код и объект заполнены по вчерашнему отчёту.", None),
        ("", None),
        ("1. Проверьте предзаполненные строки: если человек работает так же, как вчера, — ничего не меняйте.", None),
        ("2. Если человек не вышел — укажите фактическую неявку; часы не обязательны.", None),
        ("3. Если человек приехал — выберите код из списка (ДПЗ в день заезда) и объект (репозиторий).", None),
        ("4. Табельный номер и ФИО менять нельзя — они из 1С. Человека из другого подразделения или ОП (ещё не "
         "переведён) впишите в жёлтые строки внизу: напишите ФИО — табельный, ОП и подразделение подтянутся сами. "
         "Если «несколько с таким ФИО» — впишите табельный вручную.", None),
        ("5. Код и репозиторий — только из выпадающего списка. Наименование объекта подставится само.", None),
        ("6. Не меняйте заголовки, не добавляйте и не удаляйте столбцы, не ставьте пароль.", None),
        (f"7. Имя файла не меняйте. Срок — до 12:00 {date + dt.timedelta(days=1):%d.%m.%Y}.", None),
        ("", None),
        ("Серые столбцы справа — подсказка (что было вчера), их не заполнять.", Font(italic=True, color="808080")),
    ]
    for i, (t, f) in enumerate(lines, 1):
        c = ws.cell(i, 1, t)
        c.alignment = Alignment(wrap_text=True)
        if f:
            c.font = f
    ws.protection.sheet = True


# ------------------------------------------------------------------ формы
def write_standard(path, title, people, d, date, allstaff):
    """Форма загрузки 1С: № | Сотрудник | Таб | По графику Код/Часы | Факт Код/Часы | Репозиторий | Сварка."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Лист_1"
    nc, nr = _lists_sheet(wb, d)
    ns = _staff_sheet(wb, allstaff)
    ws.cell(2, 5, "По графику").font = Font(bold=True)
    ws.cell(2, 7, "Фактически").font = Font(bold=True)
    ws.merge_cells("E2:F2")
    ws.merge_cells("G2:H2")
    heads = ["№ п/п", "Сотрудник", "Табельный номер", "Код", "Часы", "Код", "Часы", "Репозиторий",
             "Принадлежность к способу сварки", "Наименование объекта (подставится)", "Должность",
             "Вчера: код", "Вчера: объект", "ОП (1С)", "Подразделение (1С)"]
    _head(ws, 3, heads, [7, 38, 16, 7, 7, 9, 8, 28, 18, 40, 34, 10, 40, 20, 40], start_col=2)
    r0 = 4
    for i, p in enumerate(people):
        r = r0 + i
        pf = p["pf"]
        vals = [i + 1, p["fio"], p["tab"], "", "", pf["code"], pf["hours"] or None, pf["repo"], p["weld"],
                f'=IFERROR(VLOOKUP(I{r},Списки!$D:$F,3,0),"")', p["dolzh"], pf["yest"], pf["yest_repo"],
                p["op"], p["dept"]]
        for j, v in enumerate(vals, 2):
            c = ws.cell(r, j, v)
            c.border = BORDER
            if j in (7, 8, 9, 10):
                c.protection, c.fill = UNLOCK, EDIT_FILL
            elif j >= 11:
                c.fill = HINT_FILL
            else:
                c.fill = LOCK_FILL
    first_free = r0 + len(people)
    last = _free_rows(ws, first_free, 2, 16, unlock_cols=(3, 4, 7, 8, 9, 10), formulas={
        2: lambda r: f'=IF(C{r}="","",ROW()-3)', 4: lambda r: f_tab(f"C{r}"),
        11: lambda r: f'=IFERROR(VLOOKUP(I{r},Списки!$D:$F,3,0),"")', 12: lambda r: f_by_tab(f"D{r}", "F"),
        15: lambda r: f_by_tab(f"D{r}", "D"), 16: lambda r: f_by_tab(f"D{r}", "E")})
    _validations(ws, nc, nr, 7, 8, 9, r0, last)
    _fio_validation(ws, 3, first_free, last, ns)
    ws.freeze_panes = "D4"
    ws.auto_filter.ref = f"B3:P{last}"
    _protect(ws)
    _instruction(wb, title, "Стандарт (форма загрузки 1С)", date, sum(1 for p in people if p["pf"]["code"]), len(people))
    wb.active = 1
    wb.save(path)


def write_smu1(path, title, people, d, date, allstaff):
    """Форма СМУ-1 (Ямал, СМУ и АТУ): Организация | Таб | Сотрудник | Код | Часы | Тип ТС | Сварка | ГДЛР | Репозиторий…"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Для заполнения"
    nc, nr = _lists_sheet(wb, d)
    ns = _staff_sheet(wb, allstaff)
    heads = ["Организация", "Таб номер", "Сотрудник", "Код", "Часы", "Тип ТС в отчетный день", "Вид сварки",
             "Категория ГДЛР", "Репозиторий (Номенклатурная группа)", "Репозиторий (Проект)",
             "Явка с выделением ДПЗ", "Должность", "Вчера: код", "Вчера: объект", "ОП (1С)", "Подразделение (1С)"]
    _head(ws, 1, heads, [12, 16, 38, 8, 7, 30, 12, 28, 28, 26, 22, 34, 10, 40, 20, 40])
    r0 = 2
    for i, p in enumerate(people):
        r = r0 + i
        pf = p["pf"]
        vals = ["ГСП-2", p["tab"], p["fio"], pf["code"], pf["hours"] or None, pf["ts"], p["weld"], pf["gdlr"],
                pf["repo"], f'=IFERROR(VLOOKUP(I{r},Списки!$D:$E,2,0),"")',
                f'=IFERROR(VLOOKUP(D{r},Списки!$A:$C,3,0),"")', p["dolzh"], pf["yest"], pf["yest_repo"],
                p["op"], p["dept"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = BORDER
            if j in (4, 5, 6, 7, 8, 9):
                c.protection, c.fill = UNLOCK, EDIT_FILL
            elif j >= 12:
                c.fill = HINT_FILL
            else:
                c.fill = LOCK_FILL
    first_free = r0 + len(people)
    last = _free_rows(ws, first_free, 1, 16, unlock_cols=(1, 2, 3, 4, 5, 6, 7, 8, 9), formulas={
        1: lambda r: f'=IF(C{r}="","","ГСП-2")', 2: lambda r: f_tab(f"C{r}"),
        10: lambda r: f'=IFERROR(VLOOKUP(I{r},Списки!$D:$E,2,0),"")',
        11: lambda r: f'=IFERROR(VLOOKUP(D{r},Списки!$A:$C,3,0),"")', 12: lambda r: f_by_tab(f"B{r}", "F"),
        15: lambda r: f_by_tab(f"B{r}", "D"), 16: lambda r: f_by_tab(f"B{r}", "E")})
    _validations(ws, nc, nr, 4, 5, 9, r0, last)
    _fio_validation(ws, 3, first_free, last, ns)
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:P{last}"
    _protect(ws)
    _instruction(wb, title, "СМУ-1 (Ямал: СМУ и АТУ)", date, sum(1 for p in people if p["pf"]["code"]), len(people))
    wb.active = 1
    wb.save(path)


def write_litr(path, title, people, d, date, allstaff):
    """Форма СМУ-5 ЛИТР: листы «Рабочие» и «ИТР» с одинаковыми колонками."""
    wb = Workbook()
    wb.remove(wb.active)
    heads = ["Табельный номер", "ФИО", "Должность ГДЛР", "Примечание (кем работает)", "Организация", "Код", "Часы",
             "Объект", "Подобъект", "Код ШПЗ/Репозиторий (Номенклатурная группа)", "Подразделение/Название компании",
             "Участок", "Позиция", "Вид работ", "Должность фактическая", "Вид сварки", "Дата заезда",
             "Количество дней", "Смена", "Выезд", "ИТР", "Примечания", "Наименование объекта (подставится)",
             "Вчера: код", "Вчера: объект", "ОП (1С)", "Подразделение (1С)"]
    widths = [16, 36, 26, 30, 16, 8, 7, 26, 14, 28, 22, 34, 12, 16, 26, 12, 12, 9, 9, 10, 6, 20, 40, 10, 40, 20, 40]
    edit = set(range(4, 23)) - {5}
    split = {"Рабочие": [p for p in people if not any(s in norm.low(p["sub"]) for s in ITR_SUBCATS)],
             "ИТР": [p for p in people if any(s in norm.low(p["sub"]) for s in ITR_SUBCATS)]}
    sheets = []
    for name, lst in split.items():
        ws = wb.create_sheet(name)
        sheets.append(ws)
        _head(ws, 1, heads, widths)
        for i, p in enumerate(lst):
            r = 2 + i
            pf = p["pf"]
            vals = [p["tab"], p["fio"], pf["gdlr"], p["dolzh"], 'ООО "ГСП-2"', pf["code"], pf["hours"] or None, "", "",
                    pf["repo"], "", p["dept"], "", "", "", p["weld"], None, None, "", "", "+" if name == "ИТР" else "", "",
                    f'=IFERROR(VLOOKUP(J{r},Списки!$D:$F,3,0),"")', pf["yest"], pf["yest_repo"], p["op"], p["dept"]]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.border = BORDER
                if j in edit:
                    c.protection, c.fill = UNLOCK, EDIT_FILL
                elif j >= 23:
                    c.fill = HINT_FILL
                else:
                    c.fill = LOCK_FILL
        ws._first_free = 2 + len(lst)
        ws._litr_last = _free_rows(ws, ws._first_free, 1, 27, unlock_cols=tuple(range(1, 23)), formulas={
            1: lambda r: f_tab(f"B{r}"), 5: lambda r: f'=IF(B{r}="","","ООО ""ГСП-2""")',
            23: lambda r: f'=IFERROR(VLOOKUP(J{r},Списки!$D:$F,3,0),"")',
            26: lambda r: f_by_tab(f"A{r}", "D"), 27: lambda r: f_by_tab(f"A{r}", "E")})
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = f"A1:AA{ws._litr_last}"
    nc, nr = _lists_sheet(wb, d)
    ns = _staff_sheet(wb, allstaff)
    for ws in sheets:
        _validations(ws, nc, nr, 6, 7, 10, 2, ws._litr_last)
        _fio_validation(ws, 2, ws._first_free, ws._litr_last, ns)
        _protect(ws)
    _instruction(wb, title, "СМУ-5 ЛИТР (листы «Рабочие» и «ИТР»)", date,
                 sum(1 for p in people if p["pf"]["code"]), len(people))
    wb.active = 1
    wb.save(path)


def _free_rows(ws, start, c1, c2, unlock_cols, formulas=None):
    """Жёлтые строки для людей не из этого подразделения: пишете ФИО — остальное подтягивается.
    formulas: {номер колонки: функция(строка) → формула}."""
    for r in range(start, start + FREE_ROWS):
        for j in range(c1, c2 + 1):
            c = ws.cell(r, j)
            c.border = BORDER
            c.fill = NEW_FILL
            if j in unlock_cols:
                c.protection = UNLOCK
        for col, fn in (formulas or {}).items():
            ws.cell(r, col, fn(r))
    return start + FREE_ROWS - 1


WRITERS = {"Стандарт": write_standard, "СМУ-1": write_smu1, "ЛИТР": write_litr}


# ------------------------------------------------------------------ запуск
def group_of(p, d):
    """Группа «кто сдаёт явку» и форма для работника из списка."""
    st = d.structure.get((p["op"], p["dept"]))
    if st and st[0]:
        return st[0], st[1] or rule_form(st[0])
    key = rule_group(p)
    return key, rule_form(key)


def missing_groups(staff, rows, itog, d, date, min_people=1):
    """Подразделения (ОП, подразделение), от которых за дату нет ни одной строки явки,
    хотя вчера (по отчёту УТ) кто-то из них был в явке."""
    seen = {r["tab"] for r in rows if r.get("source") == "Подразделение" and r.get("tab")}
    stat = defaultdict(lambda: [0, 0])  # (ОП, подразделение) → [вчера с явкой, сегодня в файлах]
    for p in staff:
        if (p.get("fired") and p["fired"] < date) or is_excluded_op(p["op"], d) or d.is_office(p["graph"]):
            continue
        key = (p["op"], p["dept"])
        y = itog.people.get(p["tab"]) if itog else None
        info = d.code_info(y["code"]) if y else None
        if info and info["take"] and y["code"] != "ДПО":
            stat[key][0] += 1
        if p["tab"] in seen:
            stat[key][1] += 1
    return sorted(k for k, (yes, today) in stat.items() if yes >= min_people and today == 0)


def aut_groups(rows, staff, itog, d):
    """Аутстафф → группа по вчерашней явке: группа файла = группа большинства своих работников в этом файле."""
    if not rows or not itog:
        return {}
    by_tab = {p["tab"]: p for p in staff}
    aut = {t: y for t, y in itog.people.items() if y.get("outstaff")}
    aut_fio = defaultdict(list)
    for t, y in aut.items():
        aut_fio[norm.fio(y["fio"])].append(t)
    files = defaultdict(list)
    for r in rows:
        files[(r["op"], r["file"])].append(r)
    out = {}
    for rr in files.values():
        cnt = Counter(group_of(by_tab[r["tab"]], d)[0] for r in rr if r.get("tab") in by_tab and r["tab"] not in aut)
        if not cnt:
            continue
        g = cnt.most_common(1)[0][0]
        for r in rr:
            t = r.get("tab") if r.get("tab") in aut else None
            if not t and len(aut_fio.get(r.get("fio_n"), [])) == 1:
                t = aut_fio[r["fio_n"]][0]
            if t:
                out[t] = g
    return out


def build(staff, itog, tabel, d, date, out_dir, guess_repo, only=None, only_groups=None, log=print, exact=None, prefix="",
          depts=None, aut_map=None, reg=None):
    """Шаблоны по группам «кто сдаёт явку» (новая форма, core/tpl2): лист «Структура подразделений» справочника
    (если ОП+подразделение там есть), иначе правило «зона + СМУ / АТУ / департамент».
    В группу входят свои по списку 1С и аутстафф по вчерашнему отчёту УТ (по его подразделению).
    Исключённые ОП и офис не включаются. only_groups — части названий групп (через ;); пусто — все."""
    from . import tpl2
    groups = defaultdict(set)
    dept_key = {}
    act = [p for p in staff if not (p.get("fired") and p["fired"] < date)]  # уволенных не включаем
    for p in act:
        if is_excluded_op(p["op"], d) or d.is_office(p["graph"]):
            continue
        if depts is not None:  # шаблон на каждое не сдавшее подразделение
            if (p["op"], p["dept"]) not in depts:
                continue
            key = f"{op_short(p['op'])} {p['dept']}"
        else:
            key = group_of(p, d)[0]
        groups[key].add(p["tab"])
        dept_key[(p["op"], p["dept"])] = key
    in_staff = {p["tab"] for p in staff}
    n_aut = 0
    if itog:
        for t, y in itog.people.items():  # аутстафф — по подразделению из вчерашнего отчёта
            if t in in_staff and not y.get("outstaff"):
                continue
            if is_excluded_op(y["op"], d):
                continue
            key = (aut_map or {}).get(t) if depts is None else None
            key = key or dept_key.get((y["op"], y["dept"]))
            if key is None:  # подразделения нет среди своих (напр. указан только ОП) — найдётся поиском по организации
                continue
            groups[key].add(t)
            n_aut += 1
    os.makedirs(out_dir, exist_ok=True)
    keys = [k for k in sorted(groups) if not (only_groups and not any(g in k.lower() for g in only_groups))
            and not (exact is not None and k not in exact)]
    if not keys:
        return []
    cm = tpl2.Common(staff, itog, d, date, guess_repo, reg)
    log(f"Шаблоны: групп {len(keys)}, в организации {len(cm.rows)} чел., аутстафф по отчёту УТ {n_aut}")
    made = []
    for key in keys:
        path = os.path.join(out_dir, safe_name(f"{prefix}{key}_{date:%d.%m.%Y}.xlsx"))
        ops = sorted({op_short(x["op"]) for x in cm.rows if x["tab"] in groups[key] and x["op"]})
        n = tpl2.write(path, key, groups[key], cm)
        made.append((path, ", ".join(ops), key, "Новая", n, 0))
        log(f"  {os.path.basename(path)}: людей {n}")
    return made
