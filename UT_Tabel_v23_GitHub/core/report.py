"""Запись результатов: загрузочный файл (форма 1С) и файл ошибок с подсветкой."""
import datetime as dt
import os
import re
from collections import Counter, defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FILL = {
    "Ошибка": PatternFill("solid", fgColor="FFC7CE"),
    "Предупреждение": PatternFill("solid", fgColor="FFEB9C"),
    "Инфо": PatternFill("solid", fgColor="DDEBF7"),
}
FILL_OUTSTAFF = PatternFill("solid", fgColor="E4DFEC")
HEAD_FILL = PatternFill("solid", fgColor="305496")
HEAD_FONT = Font(bold=True, color="FFFFFF")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
LEVEL_ORDER = {"Ошибка": 0, "Предупреждение": 1, "Инфо": 2}


def _head(ws, row, headers, widths):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row, j, h)
        c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BORDER
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(j)].width = widths[j - 1] if j - 1 < len(widths) else 15


def _safe_sheet(name, used):
    s = re.sub(r"[\[\]:*?/\\]", "", name)[:31]
    base, k = s, 2
    while s in used:
        s = f"{base[:28]} {k}"
        k += 1
    used.add(s)
    return s


# ------------------------------------------------------------------ загрузочный файл
# Колонки A–L — форма загрузки 1С; справа — доп. информация программы
LOAD_HEAD = ["", "№ п/п", "Сотрудник", "Табельный номер", "Код", "Часы", "Код", "Часы", "Репозиторий",
             "Расшифровка объекта", "Принадлежность к типу транспорта", "Этапы", "Объект строительства", "Организация",
             "Статус объекта (репозиторий)", "Категория ГДТЛР", "Вид сварки", "Ошибка", "Замечания",
             "Отчёт УТ (последний)", "Табель посл. день пр. мес.",
             "Дата заезда (дорога)", "Дата выезда (дорога)", "Дней на вахте", "Дорога сегодня", "Источник",
             "Файл аутстафферов"]
LOAD_W = [3, 7, 38, 16, 8, 7, 8, 7, 26, 50, 30, 10, 30, 26, 20, 28, 18, 34, 60, 11, 11, 12, 12, 9, 26, 45, 14]
C_ERR, C_NOTE = LOAD_HEAD.index("Ошибка") + 1, LOAD_HEAD.index("Замечания") + 1
C_DATES = (LOAD_HEAD.index("Дата заезда (дорога)") + 1, LOAD_HEAD.index("Дата выезда (дорога)") + 1)


def row_marks(r):
    """Колонка «Ошибка» — категории ошибок; «Замечания» — предупреждения и что исправлено."""
    errs, notes = [], []
    for it in r.get("issues", []):
        if it["level"] == "Ошибка":
            if it["type"] not in errs:
                errs.append(it["type"])
            notes.append(f"{it['type']}: {it['msg']}" + (f" ({it['hint']})" if it.get("hint") else ""))
        else:
            notes.append(f"{it['type']}: {it['msg']}" + (f" ({it['hint']})" if it.get("hint") else ""))
    return "; ".join(errs), " | ".join(notes)


def org_of(r):
    p = r.get("person")
    return (p.org if p and p.org else "") or r.get("org", "")


def write_load(path, rows, extra=None, journal=None, hist_labels=None, objmap=None, absence=None):
    """Форма загрузки 1С (строка 2 — «По графику»/«Фактически», строка 3 — заголовки).
    Строки с ошибками — красные, с предупреждениями — жёлтые (1С подсветку не читает).
    extra — замечания без строки явки (потерянные и т.п.), journal — журнал файлов: отдельные листы."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Лист_1"
    ws.cell(2, 5, "По графику").font = Font(bold=True)
    ws.cell(2, 7, "Фактически").font = Font(bold=True)
    ws.merge_cells(start_row=2, start_column=5, end_row=2, end_column=6)
    ws.merge_cells(start_row=2, start_column=7, end_row=2, end_column=8)
    head = list(LOAD_HEAD)
    if hist_labels:  # в заголовке — конкретные даты: «Отчёт УТ 10.11», «Табель 31.10 (пр. мес.)»
        head[head.index("Отчёт УТ (последний)")] = hist_labels[0]
        head[head.index("Табель посл. день пр. мес.")] = hist_labels[1]
    _head(ws, 3, head, LOAD_W)
    ws.cell(3, 1).fill = PatternFill(None)
    for i, r in enumerate(rows, 1):
        p = r.get("person")
        fio = r.get("fio_raw", "") if (r.get("show_file_fio") or not p) else p.fio
        err, note = row_marks(r)
        tab = r.get("tab") or r.get("tab_raw", "")
        if tab.startswith("?"):
            tab = r.get("tab_raw", "")
        repo = r.get("repo", "")
        vals = ["", i, fio, tab, r.get("g_code", ""), r.get("g_hours"), r.get("code", ""), r.get("hours"), repo,
                (objmap or {}).get(repo, ""), r.get("ts", ""), "",
                r.get("obj", ""), org_of(r), r.get("repo_status", ""), r.get("gdlr", ""), r.get("weld", ""), err, note,
                r.get("yest_code", ""), r.get("prev_last", ""), r.get("road_in"), r.get("road_out"), r.get("road_days", ""), r.get("road", ""),
                f"{r.get('file', '')} [{r.get('sheet', '')}] стр.{r.get('row', '')}" if r.get("sheet") else r.get("source", ""),
                r.get("aut_file", "")]
        ws.append(vals)
        for j in C_DATES:
            ws.cell(ws.max_row, j).number_format = "DD.MM.YYYY"
        fill = FILL["Ошибка"] if err else (FILL["Предупреждение"] if any(
            it["level"] == "Предупреждение" for it in r.get("issues", [])) else None)
        if fill:
            for j in (C_ERR, C_NOTE):
                ws.cell(ws.max_row, j).fill = fill
            ws.cell(ws.max_row, 3).fill = fill
    ws.freeze_panes = "C4"
    ws.auto_filter.ref = f"B3:{get_column_letter(len(LOAD_HEAD))}{max(ws.max_row, 4)}"
    if extra:
        we = wb.create_sheet("Замечания вне явки")
        cols = [("level", "Уровень", 14), ("type", "Тип", 28), ("op", "ОП / подразделение", 22), ("tab", "Таб. №", 14),
                ("fio", "ФИО", 32), ("file", "Файл / подразделение", 40), ("msg", "Что не так", 60),
                ("hint", "Подсказка", 40), ("ctx_yest", "Вчера", 8), ("ctx_tabel", "Табель на дату", 9),
                ("ctx_road", "Дорога (последнее)", 24)]
        _head(we, 1, [h for _, h, _ in cols], [w for _, _, w in cols])
        for it in sorted(extra, key=lambda i: (LEVEL_ORDER.get(i["level"], 9), i["type"], i.get("op", ""))):
            we.append([it.get(k, "") for k, _, _ in cols])
            we.cell(we.max_row, 1).fill = FILL.get(it["level"])
        we.freeze_panes = "C2"
        we.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(we.max_row, 2)}"
    if journal:
        wj = wb.create_sheet("Журнал файлов")
        cols = [("op", "Папка", 14), ("file", "Файл", 55), ("status", "Статус", 14), ("sheets", "Листы", 30),
                ("rows", "Строк с людьми", 12), ("taken", "Строк с кодом", 12),
                ("loaded", "В загрузке (всего)", 12), ("not_loaded", "Не в загрузке (вкл. пустые)", 14),
                ("absence_read", "Неявки / спецкоды", 14), ("absence_loaded", "Неявки в загрузке", 14),
                ("absence_control", "Неявки / спецкоды: решения", 65),
                ("name_dates", "Дата в имени", 22), ("fs_modified", "Изменён (ФС)", 24),
                ("excel_modified", "Сохранён (Excel, метаданные)", 30), ("note", "Примечание", 55),
                ("file_notes", "Замечания к файлу", 90)]
        _head(wj, 1, [h for _, h, _ in cols], [w for _, _, w in cols])
        for j in journal:
            wj.append([j.get(k, "") for k, _, _ in cols])
            if j["status"] != "OK":
                wj.cell(wj.max_row, 3).fill = FILL["Ошибка"] if j["status"] != "НЕТ ДАННЫХ" else FILL["Предупреждение"]
            elif j.get("date_notes") or not j.get("loaded"):
                wj.cell(wj.max_row, 3).fill = FILL["Предупреждение"]
        wj.freeze_panes = "B2"
        wj.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(wj.max_row, 2)}"
    if absence is not None:
        wa = wb.create_sheet("Контроль неявок")
        cols = ["ОП / папка", "Табельный исходный", "Табельный 1С", "ФИО из файла", "Организация", "Исходный код", "Исходные часы", "Исходный объект", "Табель на дату", "Расчётный код", "Решение", "В загрузке", "Файл", "Лист", "Строка", "Пояснение", "Ошибки / замечания"]
        _head(wa, 1, cols, [20,17,17,34,26,12,13,26,14,14,29,12,50,22,9,75,80])
        wa.row_dimensions[1].height = 32
        for r in absence:
            e, n = row_marks(r)
            wa.append([r.get("op", ""), r.get("tab_raw", ""), r.get("tab", ""), r.get("fio_raw", ""), org_of(r),
                       r.get("primary_code", ""), r.get("primary_hours", ""), r.get("primary_repo", ""),
                       r.get("absence_tabel", ""), r.get("absence_result", ""), r.get("absence_status", ""),
                       "Да" if r.get("absence_loaded") else "Нет", r.get("file", ""), r.get("sheet", ""),
                       r.get("row", ""), r.get("absence_note", ""), n])
            level = "Ошибка" if e else "Предупреждение" if any(i["level"] == "Предупреждение" for i in r.get("issues", [])) else "Инфо"
            wa.cell(wa.max_row, 11).fill = FILL[level]
        wa.freeze_panes = "E2"
        wa.auto_filter.ref = f"A1:Q{max(wa.max_row, 2)}"
    wb.save(path)


# ------------------------------------------------------------------ файл ошибок
ISSUE_COLS = [("level", "Уровень", 14), ("type", "Тип", 30), ("op", "ОП / папка", 18), ("file", "Файл", 40),
              ("sheet", "Лист", 16), ("row", "Строка", 7), ("tab", "Таб. №", 14), ("fio", "ФИО", 32),
              ("code", "Код", 7), ("hours", "Часы", 6), ("repo", "Репозиторий (как в файле)", 26),
              ("msg", "Что не так", 50), ("hint", "Подсказка", 40), ("ctx_yest", "Вчера", 8),
              ("ctx_15", "15-е пр. мес.", 9), ("ctx_last", "Посл. день пр. мес.", 9),
              ("ctx_tabel", "Табель на дату", 9), ("ctx_road", "Дорога (последнее)", 24)]


def _issue_rows(ws, items, start):
    for k, it in enumerate(items):
        r = start + k
        for j, (key, _, _) in enumerate(ISSUE_COLS, 1):
            v = it.get(key, "")
            if isinstance(v, float) and v.is_integer():
                v = int(v)
            c = ws.cell(r, j, v)
            c.border = BORDER
        fill = FILL_OUTSTAFF if it["type"] == "Выезд аутстаффера" else FILL.get(it["level"])
        for j in (1, 2, 12):
            ws.cell(r, j).fill = fill


def write_errors(path, date, issues, journal, road=None, title="Явка"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Свод"
    ws["A1"] = f"Управленческий табель — {title} за {date:%d.%m.%Y}"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"Сформировано: {dt.datetime.now():%d.%m.%Y %H:%M}"
    if journal:
        st = Counter(j["status"] for j in journal)
        ws["A3"] = (f"Файлов найдено: {len(journal)}; обработано: {st.get('OK', 0)}; "
                    f"не открыто: {st.get('НЕ ОТКРЫТ', 0) + st.get('СБОЙ', 0)}; не открыто (пароль): {st.get('ПАРОЛЬ', 0)}; без данных: {st.get('НЕТ ДАННЫХ', 0)}")
    _head(ws, 5, ["Уровень", "Тип замечания", "Количество", "Лист"], [16, 40, 12, 30])
    issues = sorted(issues, key=lambda i: (LEVEL_ORDER.get(i["level"], 9), i["type"], i["op"], i["file"]))
    cnt = Counter((i["level"], i["type"]) for i in issues)
    used = {"Свод", "Все замечания", "Журнал файлов", "Дорога (аналитика)"}
    sheet_of = {}
    for (lvl, typ) in sorted(cnt, key=lambda k: (LEVEL_ORDER.get(k[0], 9), k[1])):
        sheet_of.setdefault(typ, _safe_sheet(typ, used))
    r = 6
    for (lvl, typ), n in sorted(cnt.items(), key=lambda kv: (LEVEL_ORDER.get(kv[0][0], 9), kv[0][1])):
        ws.cell(r, 1, lvl).fill = FILL.get(lvl)
        ws.cell(r, 2, typ)
        ws.cell(r, 3, n)
        c = ws.cell(r, 4, sheet_of[typ])
        c.hyperlink = f"#'{sheet_of[typ]}'!A1"
        c.font = Font(color="0563C1", underline="single")
        r += 1
    ws.cell(r + 1, 1, "Цвета: красный — ошибка, жёлтый — предупреждение, голубой — информация, "
                      "сиреневый — выезд аутстаффера.").font = Font(italic=True, color="808080")
    # все замечания
    ws2 = wb.create_sheet("Все замечания")
    _head(ws2, 1, [h for _, h, _ in ISSUE_COLS], [w for _, _, w in ISSUE_COLS])
    _issue_rows(ws2, issues, 2)
    ws2.freeze_panes = "C2"
    ws2.auto_filter.ref = f"A1:{get_column_letter(len(ISSUE_COLS))}{max(ws2.max_row, 2)}"
    # по типам
    by_type = {}
    for it in issues:
        by_type.setdefault(it["type"], []).append(it)
    for typ, items in by_type.items():
        w = wb.create_sheet(sheet_of[typ])
        _head(w, 1, [h for _, h, _ in ISSUE_COLS], [w_ for _, _, w_ in ISSUE_COLS])
        _issue_rows(w, items, 2)
        w.freeze_panes = "C2"
        w.auto_filter.ref = f"A1:{get_column_letter(len(ISSUE_COLS))}{max(w.max_row, 2)}"
    # журнал
    if journal:
        wj = wb.create_sheet("Журнал файлов")
        cols = [("op", "ОП / папка", 18), ("file", "Файл", 50), ("status", "Статус", 14), ("sheets", "Листы", 30),
                ("rows", "Строк с людьми", 10), ("taken", "Взято строк с кодом", 10), ("note", "Примечание", 60),
                ("path", "Путь", 80)]
        _head(wj, 1, [h for _, h, _ in cols], [w for _, _, w in cols])
        for j in journal:
            wj.append([j.get(k, "") for k, _, _ in cols])
            if j["status"] != "OK":
                wj.cell(wj.max_row, 3).fill = FILL["Ошибка"] if j["status"] != "НЕТ ДАННЫХ" else FILL["Предупреждение"]
        wj.freeze_panes = "B2"
        wj.auto_filter.ref = f"A1:H{max(wj.max_row, 2)}"
    if road:
        wr = wb.create_sheet("Дорога (аналитика)")
        cols = [("op", "ОП / папка", 18), ("tab", "Таб. №", 14), ("fio", "ФИО", 32), ("dolzh", "Должность", 30),
                ("code", "Код сегодня", 8), ("last_in", "Последний заезд", 12), ("last_out", "Последний выезд", 12),
                ("days", "Дней на вахте", 9), ("route", "Маршрут заезда", 16)]
        _head(wr, 1, [h for _, h, _ in cols], [w for _, _, w in cols])
        for x in road:
            wr.append([x.get(k, "") for k, _, _ in cols])
            for j in (6, 7):
                wr.cell(wr.max_row, j).number_format = "DD.MM.YYYY"
        wr.freeze_panes = "D2"
        wr.auto_filter.ref = f"A1:I{max(wr.max_row, 2)}"
    wb.save(path)


def write_weld(path, rows):
    """Отдельный файл: кто в явке с принадлежностью к сварке."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Сварщики"
    head = ["№", "Сотрудник", "Табельный номер", "Принадлежность к сварке (вид сварки)", "Категория ГДТЛР",
            "Организация", "Код", "Репозиторий", "Источник"]
    _head(ws, 1, head, [6, 38, 16, 30, 28, 26, 7, 26, 50])
    n = 0
    for r in rows:
        if not r.get("weld"):
            continue
        n += 1
        p = r.get("person")
        tab = r.get("tab") or r.get("tab_raw", "")
        ws.append([n, p.fio if p else r.get("fio_raw", ""), "" if tab.startswith("?") else tab, r["weld"],
                   r.get("gdlr", ""), org_of(r), r.get("code", ""), r.get("repo", ""),
                   f"{r.get('file', '')} [{r.get('sheet', '')}] стр.{r.get('row', '')}"])
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:I{max(ws.max_row, 2)}"
    wb.save(path)
    return n


def write_road_summary(path, road, idx, date):
    """Накопительный сводный файл дороги: все записи из месячных файлов + свод по людям."""
    from openpyxl.cell import WriteOnlyCell
    wb = Workbook(write_only=True)
    allev = [e for v in road.events.values() for e in v]
    allev.sort(key=lambda e: (e["date"], e["fio"]))
    ws = wb.create_sheet("По людям")
    head = ["ФИО", "Табельный (найден)", "Должность", "Подразделение", "Последний заезд", "Выезд после заезда",
            f"Статус на {date:%d.%m.%Y}", "Дней с заезда", "Заездов всего", "Выездов всего"]
    ws.column_dimensions["A"].width = 36
    for col, w in zip("BCDEFGHIJ", [16, 30, 30, 13, 13, 16, 10, 10, 10]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B2"

    def hrow(ws_, h):
        out = []
        for v in h:
            c = WriteOnlyCell(ws_, value=v)
            c.font, c.fill = HEAD_FONT, HEAD_FILL
            c.alignment = Alignment(wrap_text=True, vertical="center")
            out.append(c)
        ws_.append(out)
    hrow(ws, head)
    for fio_n, ev in sorted(road.events.items()):
        last = ev[-1]
        cand = idx.by_fio.get(fio_n, [])
        tab = cand[0].tab if len(cand) == 1 else (", ".join(p.tab for p in cand) if cand else "")
        din, dout = road.stay(fio_n, "", date)
        if din and (not dout or dout > date):
            st, days = "на объекте", (date - din).days + 1
        elif dout and dout <= date:
            st, days = "выехал", ""
        else:
            st, days = "", ""
        row = [last["fio"], tab, last["dolzh"], last["dept"], din, dout, st, days,
               sum(1 for e in ev if e["event"] == "Заезд"), sum(1 for e in ev if e["event"] == "Выезд")]
        cells = []
        for j, v in enumerate(row):
            c = WriteOnlyCell(ws, value=v)
            if j in (4, 5):
                c.number_format = "DD.MM.YYYY"
            cells.append(c)
        ws.append(cells)
    ws2 = wb.create_sheet("Все записи")
    for col, w in zip("ABCDEFGHIJ", [12, 9, 16, 36, 16, 30, 30, 30, 40, 1]):
        ws2.column_dimensions[col].width = w
    ws2.freeze_panes = "A2"
    hrow(ws2, ["Дата", "Событие", "Маршрут", "ФИО", "Табельный (в файле)", "Должность", "Подразделение",
               "Примечание", "Файл"])
    for e in allev:
        c = WriteOnlyCell(ws2, value=e["date"])
        c.number_format = "DD.MM.YYYY"
        ws2.append([c, e["event"], e["route"], e["fio"], e["tab"], e["dolzh"], e["dept"], e["note"], e["file"]])
    wb.save(path)
    return len(allev)


def out_names(out_dir, date):
    d = f"{date:%d.%m.%Y}"
    return (os.path.join(out_dir, f"УТ_загрузка_ЯВКА_ГСП-2_{d}.xlsx"),
            os.path.join(out_dir, f"УТ_загрузка_ЯВКА_АУТСТАФФ_{d}.xlsx"),
            os.path.join(out_dir, f"УТ_Сварщики_{d}.xlsx"))


# ------------------------------------------------------------------ не поданы в явке
NOT_SUBMITTED = ("Потерянный", "Дорога: выезд, нет в явке", "Дорога: заезд, нет в явке", "ОП без файлов",
                 "Не проверено: файл не открылся (пароль)")
AUT_CARDS = {"Аутстафф: завести карточку": "Завести", "Аутстафф: в файле аутстафферов, нет в 1С и в явке": "Завести",
             "Аутстафф: выехал по файлу аутстафферов": "Закрыть", "Аутстафф: выехал — закрыть карточку": "Закрыть",
             "Аутстафф: нет в 1С": "Нет в итоге за вчера"}
NS_TODO = {"Потерянный": "Вчера был в явке — запросить у подразделения: работает / выехал / неявка",
           "Дорога: выезд, нет в явке": "По дороге выезд — подтвердить и поставить ДПО",
           "Дорога: заезд, нет в явке": "По дороге заезд — подтвердить и поставить ДПЗ / ВМ",
           "ОП без файлов": "От ОП нет ни одного файла — запросить явку",
           "Не проверено: файл не открылся (пароль)": "Не «не сдали»: файл есть, но не открылся — запросить пароль "
                                                      "или файл без пароля и перезапустить"}


NO_DEPT = ("ОП без файлов", "Не проверено: файл не открылся (пароль)")


def _case(types, op, dept, whole):
    if "Не проверено: файл не открылся (пароль)" in types:
        return "Файл не открылся (пароль)"
    if (op, dept) in whole:
        return "Не сдали целиком"
    return "ОП без файлов" if not dept else "Отдельные люди"


def write_not_submitted(path, issues, itog, date, whole=None):
    """Люди, которых вчера/по дороге ждали в явке, а подразделения их не подали. Свод + список."""
    rows = [i for i in issues if i["type"] in NOT_SUBMITTED]
    if not rows:
        return 0
    people = itog.people if itog else {}
    wb = Workbook()
    ws = wb.active
    ws.title = "Свод"
    hdr_font, hdr_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E5A")
    ws.append([f"Не поданы в явке за {date:%d.%m.%Y}: вчера (по отчёту УТ) или по дороге ждали, в файлах подразделений нет"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([])
    types = list(NOT_SUBMITTED)
    whole = whole or set()
    ws.append(["ОП", "Подразделение", "Случай", "Всего"] + types)
    for c in ws[3]:
        c.font, c.fill = hdr_font, hdr_fill
        c.alignment = Alignment(wrap_text=True, vertical="top")
    grp = defaultdict(Counter)
    for i in rows:
        grp[(i.get("op", ""), i.get("file", "") if i["type"] not in NO_DEPT else "")][i["type"]] += 1
    for (op, dept), cnt in sorted(grp.items(), key=lambda x: (x[0][0], -sum(x[1].values()))):
        case = _case(cnt, op, dept, whole)
        ws.append([op, dept, case, sum(cnt.values())] + [cnt.get(t, 0) or "" for t in types])
        if case == "Не сдали целиком":
            ws.cell(ws.max_row, 3).fill = PatternFill("solid", fgColor="F8CBAD")
    for col, w in zip("ABCDEFGH", (26, 60, 18, 8, 14, 16, 16, 12)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"
    s = wb.create_sheet("Список")
    cols = ["ОП", "Подразделение", "Случай", "ФИО", "Табельный", "Организация", "Вчера код", "Что не так",
            "Что сделать", "Ответ подразделения"]
    s.append(cols)
    for c in s[1]:
        c.font, c.fill = hdr_font, hdr_fill
    yel = PatternFill("solid", fgColor="FFF2CC")
    order = {t: k for k, t in enumerate(NOT_SUBMITTED)}
    for i in sorted(rows, key=lambda x: (x.get("op", ""), x.get("file", ""), order[x["type"]], x.get("fio", ""))):
        p = people.get(i.get("tab", ""), {})
        org = p.get("org", "") if p else ""
        dept = i.get("file", "") if i["type"] not in NO_DEPT else ""
        case = _case({i["type"]: 1}, i.get("op", ""), dept, whole)
        s.append([i.get("op", ""), dept, case, i.get("fio", ""),
                  i.get("tab", ""), org, i.get("ctx_yest", "") or (p.get("code", "") if p else ""), i["msg"],
                  NS_TODO.get(i["type"], ""), ""])
        s.cell(s.max_row, 10).fill = yel
    for col, w in zip("ABCDEFGHIJ", (22, 44, 17, 32, 13, 22, 9, 60, 48, 26)):
        s.column_dimensions[col].width = w
    s.freeze_panes = "A2"
    s.auto_filter.ref = f"A1:J{s.max_row}"
    wb.save(path)
    return len(rows)


def write_aut_cards(path, issues, contractor_rows, date):
    """Аутстафф — что сделать с карточками в ЗУП: завести / закрыть / нет в файле аутстафферов / подряд и аренда."""
    groups = defaultdict(list)
    for i in issues:
        if i["type"] in AUT_CARDS:
            groups[AUT_CARDS[i["type"]]].append(i)
    if not groups and not contractor_rows:
        return 0
    wb = Workbook()
    wb.remove(wb.active)
    hdr_font, hdr_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E5A")
    yel = PatternFill("solid", fgColor="FFF2CC")
    titles = {"Завести": "Завести карточку в ЗУП (есть в файле аутстафферов, в отчёте УТ за вчера нет)",
              "Закрыть": "Выехал по файлу аутстафферов — проверить явку, закрыть карточку",
              "Нет в итоге за вчера": "Подан в первичке как аутстафф, в отчёте УТ за вчера его нет (в загрузку не включён) — "
                                      "завести карточку или проверить: подряд / горячая аренда?"}
    for name in ("Нет в итоге за вчера", "Завести", "Закрыть"):
        L = groups.get(name, [])
        ws = wb.create_sheet(f"{name} ({len(L)})"[:31])
        ws.append([titles[name] + f" — {date:%d.%m.%Y}"])
        ws["A1"].font = Font(bold=True, size=12)
        ws.append(["ОП", "Подразделение / файл / объект", "ФИО", "Табельный", "Что не так", "Данные файла аутстафферов",
                   "Отметка персучёта"])
        for c in ws[2]:
            c.font, c.fill = hdr_font, hdr_fill
        for i in sorted(L, key=lambda x: (x.get("op", ""), x.get("fio", ""))):
            ws.append([i.get("op", ""), i.get("file", ""), i.get("fio", ""), i.get("tab", ""), i["msg"], i.get("hint", ""), ""])
            ws.cell(ws.max_row, 7).fill = yel
        for col, w in zip("ABCDEFG", (20, 40, 32, 13, 55, 60, 22)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A3"
    ws = wb.create_sheet(f"Подряд и аренда ({len(contractor_rows)})"[:31])
    ws.append(["Организации из листа справочника «Подряд и аренда (не ведём)» — в загрузку не взяты"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["ОП", "Файл", "ФИО", "Организация", "Код"])
    for c in ws[2]:
        c.font, c.fill = hdr_font, hdr_fill
    for r in contractor_rows:
        ws.append([r.get("op", ""), r.get("file", ""), r.get("fio_raw", ""), r.get("org", ""), r.get("code", "")])
    for col, w in zip("ABCDE", (20, 45, 32, 30, 8)):
        ws.column_dimensions[col].width = w
    wb.save(path)
    return sum(len(v) for v in groups.values())
