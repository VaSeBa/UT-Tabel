"""Обратная связь подразделениям: файл замечаний на каждый присланный файл + рейтинг качества."""
import datetime as dt
import os
import re
from collections import Counter, defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEAD_FILL = PatternFill("solid", fgColor="305496")
HEAD_FONT = Font(bold=True, color="FFFFFF")
F_ERR = PatternFill("solid", fgColor="FFC7CE")
F_FIX = PatternFill("solid", fgColor="DDEBF7")
F_CHK = PatternFill("solid", fgColor="FFEB9C")
F_OK = PatternFill("solid", fgColor="C6EFCE")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# Не ошибки подразделения — в обратную связь не идут
SKIP_TYPES = {"Вчера неявка, сегодня явка", "Выезд аутстаффера"}

ADVICE = {
    "Код ШПЗ вместо репозитория": "Код ШПЗ — бухгалтерский (диапазон или категория ИТР). В явке указывайте код репозитория объекта.",
    "Аутстафф: нет в 1С": "Новый аутстаффер: заранее передайте данные для заведения в 1С, после заведения указывайте табельный.",
    "Код исправлен": "Проверяйте код по списку видов времени (например, ТВМ, а не ТМВ).",
    "Я → ВМ": "Для работников на вахтовом графике ставьте «ВМ», а не «Я».",
    "Табельный № найден по ФИО": "Указывайте табельный номер из 1С (вид 00С2-XXXXX). «б/н» и пустая ячейка не допускаются.",
    "Табельный № не найден": "Проверьте табельный и ФИО по 1С. Если это аутстаффер — укажите его организацию.",
    "Вчера АУТ, сегодня явка": "Уточните новые сведения по работнику с АУТ; код и объект первички не заменены автоматически.",
    "ПМ без основания": "ПМ ставится по приказу на обучение. Если ПМ в 1С не проведён, в явке ПМ не подавайте — будет НН.",
    "Табельный № исправлен": "Табельный — как в 1С: 00С2-XXXXX (С русская, без пробелов), старые номера — 10 цифр без дефиса.",
    "ФИО не совпадает": "ФИО и табельный относятся к разным людям — сверьте с 1С.",
    "Репозиторий исправлен": "Указывайте код репозитория (маску), а не наименование объекта, без лишнего текста.",
    "Репозиторий: не наш код": "Код выбирайте только из списка кодов ГСП-2 (выпадающий список в шаблоне).",
    "Репозиторий: нет кода": "Для каждого человека в явке объект (репозиторий) обязателен.",
    "Репозиторий: код не найден": "Указывайте код репозитория (маску) из списка, а не произвольный текст.",
    "Код не существует": "Используйте только коды видов времени 1С (выпадающий список в шаблоне).",
    "ВВ в файле подразделения": "ВВ в явке не ставится.",
    "Часы дороги": "Для ДП и ДПО обычно 8 часов — проверьте.",
    "Часы не указаны": "Указывайте часы для каждой строки явки.",
    "Часы из табеля": "Указывайте часы для каждой строки явки.",
    "Часы из отчёта за вчера": "Указывайте часы для каждой строки явки.",
    "Неверные часы": "Часы — число от 0 до 24.",
    "Дубль с разными данными": "Один человек — одна строка. Если человек перешёл в другое подразделение, согласуйте, кто его указывает.",
    "Уволен": "Уволенных в явку не включайте.",
    "Обучение и явка": "Человек на обучении в Уфе — в явке подразделения его быть не должно.",
    "Дорога: выезд, а в явке работа": "Уточните факт работы и выезда; поданные код и часы сохранены.",
    "Дорога: ДПЗ без заезда": "ДПЗ ставится только в день фактического заезда.",
    "Дорога: ДПО без выезда": "ДПО ставится только в день фактического выезда.",
    "Явка без заезда": "Вчера человек был на межвахте — проверьте дату заезда (ДПЗ).",
    "Табельный № пуст": "Указывайте табельный номер из 1С.",
    "Табель: разные значения на дату": "Проверьте, в каком подразделении человек числится на дату.",
    "Явка при неявке по табелю": "У человека по 1С отпуск/больничный и т.п. — проверьте, действительно ли он работает.",
}
FILE_ADVICE = {
    "файл защищён паролем": "Не ставьте пароль на файл.",
    "нет колонки «Табельный номер»": "Используйте шаблон с колонкой «Табельный номер».",
    "у колонки ФИО нет заголовка": "Не удаляйте и не меняйте заголовки колонок.",
    "нет колонки «Репозиторий»": "Используйте шаблон с колонкой «Репозиторий».",
    "нет колонки «Часы»": "Используйте шаблон с колонкой «Часы».",
}


AUTOFIX = {"Табельный № найден по ФИО", "Табельный № исправлен", "Репозиторий исправлен",
           "Часы из табеля", "Часы не указаны", "Часы из отчёта за вчера", "Табельный № пуст", "Код исправлен", "Я → ВМ"}


def level_of(it):
    if it["level"] == "Ошибка":
        return "Ошибка — нужно исправить"
    if it["type"] in AUTOFIX or it["level"] == "Инфо":
        return "Исправлено программой"
    return "Проверить"


def explain(it, r):
    """(поле, в файле, правильно) для строки замечания."""
    t = it["type"]
    p = r.get("person")
    hint = it.get("hint", "") or ""
    if t.startswith("Табельный"):
        right = r.get("tab", "") if not str(r.get("tab", "")).startswith("?") else ""
        if t == "Табельный № не найден":
            right = hint
        return "Табельный номер", r.get("tab_raw", "") or "пусто", right
    if t == "ФИО не совпадает":
        return "ФИО", r.get("fio_raw", ""), p.fio if p else hint
    if t.startswith("Репозиторий"):
        raw = r.get("repo_raw", "") or "пусто"
        right = r.get("repo", "") if t == "Репозиторий исправлен" else hint
        return "Репозиторий", raw, right
    if t in ("Код не существует", "ВВ в файле подразделения"):
        return "Код", r.get("code", ""), hint
    if t.startswith("Часы") or t == "Неверные часы":
        return "Часы", r.get("hours_raw", "") or "пусто", r.get("hours", "")
    if t == "Дубль с разными данными":
        return "Строка целиком", f"{r.get('code', '')} / {r.get('repo', '')}", "одна строка на человека"
    if t == "Явка при неявке по табелю":
        return "Код", r.get("code", ""), f"по табелю: {it.get('ctx_tabel', '')}"
    if t.startswith("Дорога") or t == "Явка без заезда":
        return "Код", r.get("code", ""), hint or "см. пояснение"
    return "", "", hint


def fio_short(fio):
    parts = str(fio).split()
    if len(parts) >= 2:
        return parts[0] + " " + "".join(x[0] + "." for x in parts[1:3] if x)
    return str(fio)


def collect(res, date, deadline_hour=12):
    """Сводка по каждому файлу: строки с замечаниями, замечания к файлу, своевременность."""
    c = res["ctx"]
    by_file = defaultdict(list)
    for r in {id(r): r for r in res["rows"] + c.absence_rows}.values():
        if r.get("source") == "Подразделение":
            for it in r.get("issues", []):
                if it["type"] not in SKIP_TYPES and not (it["level"] == "Инфо" and it["type"].startswith("Контроль неявки:")):
                    by_file[r["file"]].append((it, r))
    deadline = dt.datetime.combine(date + dt.timedelta(days=1), dt.time(deadline_hour))
    out = []
    for j in res["journal"]:
        items = by_file.get(j["file"], [])
        rows_bad = {id(r) for it, r in items}
        err_rows = {id(r) for it, r in items if it["level"] == "Ошибка"}
        fix_rows = {id(r) for it, r in items if level_of(it).startswith("Исправлено")} - err_rows
        mt = dt.datetime.fromtimestamp(j["mtime"]) if j.get("mtime") else None
        file_notes = list(j.get("flags", []))
        if j["status"] != "OK":
            file_notes.insert(0, f"{j['status']}: {j['note']}")
        if j.get("form") == "своя форма подразделения":
            file_notes.append("форма не стандартная (не шаблон загрузки 1С)")
        if j.get("absence_read"):
            file_notes.append(f"Неявки и спецкоды: {j['absence_read']}; в загрузке: {j['absence_loaded']}; " + j.get("absence_control", ""))
        out.append(dict(file=j["file"], path=j["path"], status=j["status"], rows=j["taken"],
                        bad=len(rows_bad), err=len(err_rows), fixed=len(fix_rows), items=items,
                        notes=file_notes, form=j.get("form", ""), mtime=mt,
                        late=(mt > deadline) if mt else None, deadline=deadline))
    for x in out:
        x["share"] = x["bad"] / x["rows"] if x["rows"] else (1.0 if x["notes"] else 0.0)
    return out


def _head(ws, row, heads, widths):
    for j, (h, w) in enumerate(zip(heads, widths), 1):
        c = ws.cell(row, j, h)
        c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BORDER
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(j)].width = w


def write_file_feedback(path, x, date):
    wb = Workbook()
    ws = wb.active
    ws.title = "Итог"
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 90
    ws["A1"] = f"Замечания по файлу явки за {date:%d.%m.%Y}"
    ws["A1"].font = Font(bold=True, size=14)
    ok = "вовремя" if x["late"] is False else ("ПОЗЖЕ СРОКА" if x["late"] else "нет данных")
    info = [("Файл", x["file"]),
            ("Получен", f"{x['mtime']:%d.%m.%Y %H:%M} — {ok} (срок {x['deadline']:%d.%m.%Y %H:%M})" if x["mtime"] else "нет данных"),
            ("Форма", x["form"] or "не распознана"),
            ("Строк явки в файле", x["rows"]),
            ("Строк с замечаниями", f"{x['bad']} ({x['share']:.0%})"),
            ("  из них ошибок (нужно исправить)", x["err"]),
            ("  исправлено программой (в следующий раз заполните правильно)", x["fixed"])]
    for i, (a, b) in enumerate(info, 3):
        ws.cell(i, 1, a).font = Font(bold=True)
        ws.cell(i, 2, b)
    r = 3 + len(info) + 1
    if x["late"]:
        ws.cell(3, 2).fill = F_ERR
    ws.cell(r, 1, "Замечания к файлу").font = Font(bold=True, size=12)
    r += 1
    if not x["notes"]:
        ws.cell(r, 1, "нет").fill = F_OK
        r += 1
    for n in x["notes"]:
        ws.cell(r, 1, n).fill = F_CHK
        ws.cell(r, 2, next((v for k, v in FILE_ADVICE.items() if k in n), ""))
        r += 1
    r += 1
    ws.cell(r, 1, "Что чаще всего не так").font = Font(bold=True, size=12)
    r += 1
    cnt = Counter(it["type"] for it, _ in x["items"])
    for t, n in cnt.most_common():
        ws.cell(r, 1, f"{t} — {n}")
        ws.cell(r, 2, ADVICE.get(t, ""))
        ws.cell(r, 2).alignment = Alignment(wrap_text=True)
        r += 1
    # построчно
    w2 = wb.create_sheet("Построчно")
    heads = ["Строка в файле", "Лист", "ФИО", "Табельный (в файле)", "Что не так", "Поле", "В файле",
             "Правильно", "Пояснение", "Как избежать", "Статус"]
    _head(w2, 1, heads, [9, 16, 32, 16, 28, 14, 30, 30, 50, 50, 22])
    items = sorted(x["items"], key=lambda ir: (str(ir[1].get("sheet")), ir[1].get("row") or 0))
    for it, row in items:
        fld, was, right = explain(it, row)
        lv = level_of(it)
        w2.append([row.get("row"), row.get("sheet"), row.get("fio_raw"), row.get("tab_raw"), it["type"], fld,
                   str(was), str(right), it["msg"], ADVICE.get(it["type"], ""), lv])
        f = F_ERR if lv.startswith("Ошибка") else (F_FIX if lv.startswith("Исправлено") else F_CHK)
        for j in (5, 11):
            w2.cell(w2.max_row, j).fill = f
        for j in (9, 10):
            w2.cell(w2.max_row, j).alignment = Alignment(wrap_text=True, vertical="top")
    w2.freeze_panes = "D2"
    w2.auto_filter.ref = f"A1:K{max(w2.max_row, 2)}"
    wb.save(path)


def write_rating(path, stats, date):
    wb = Workbook()
    ws = wb.active
    ws.title = "Рейтинг"
    heads = ["Место", "Файл", "Строк явки", "Строк с замечаниями", "Доля", "Ошибок", "Исправлено программой",
             "Замечаний к файлу", "Форма", "Получен", "Вовремя"]
    _head(ws, 1, heads, [7, 60, 10, 12, 8, 9, 12, 12, 26, 16, 10])
    for i, x in enumerate(sorted(stats, key=lambda x: (-x["bad"], -x["share"])), 1):
        ws.append([i, x["file"], x["rows"], x["bad"], x["share"], x["err"], x["fixed"], len(x["notes"]), x["form"],
                   x["mtime"].strftime("%d.%m %H:%M") if x["mtime"] else "", {True: "нет", False: "да"}.get(x["late"], "")])
        ws.cell(ws.max_row, 5).number_format = "0%"
        ws.cell(ws.max_row, 5).fill = F_ERR if x["share"] >= 0.2 else (F_CHK if x["share"] > 0 else F_OK)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:K{ws.max_row}"
    wb.save(path)


def write_errors(path, stats, date):
    """Один файл: только ошибки (без предупреждений и автоисправлений) по всем подразделениям."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Ошибки"
    ws.cell(1, 1, f"Ошибки в явке за {date:%d.%m.%Y} — только то, что нужно исправить").font = Font(bold=True, size=13)
    heads = ["ОП", "Файл подразделения", "Лист", "Строка", "Таб. №", "ФИО", "Код", "Ошибка", "Что не так", "Как исправить"]
    _head(ws, 3, heads, [18, 40, 14, 8, 13, 30, 7, 26, 60, 50])
    n = 0
    for x in sorted(stats, key=lambda z: z["file"]):
        for it, r in x["items"]:
            if it["level"] != "Ошибка":
                continue
            ws.append([r.get("op", ""), r.get("file", ""), r.get("sheet", ""), r.get("row", ""), r.get("tab_raw") or r.get("tab", ""),
                       r.get("fio_raw", ""), r.get("code", ""), it["type"], it.get("msg", ""), it.get("hint") or ADVICE.get(it["type"], "")])
            n += 1
        for note in x["notes"]:
            if note.split(":")[0] in ("СБОЙ", "НЕ ОТКРЫТ", "ПАРОЛЬ", "НЕ РАСПОЗНАН", "ЗАЩИЩЁН"):
                ws.append(["", x["file"], "", "", "", "", "", "Файл не обработан", note, "Проверьте файл / пароль"])
                n += 1
    for row in ws.iter_rows(min_row=4):
        for cc in row:
            cc.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:J{max(ws.max_row, 4)}"
    wb.save(path)
    return n


def write_all(res, date, out_dir, log=print):
    stats = collect(res, date)
    folder = os.path.join(out_dir, f"Обратная связь_{date:%d.%m.%Y}")
    os.makedirs(folder, exist_ok=True)
    n = 0
    for x in stats:
        if not x["err"] and x["status"] == "OK":
            continue  # файл без ошибок — отдельный файл замечаний не нужен
        base = re.sub(r"\.(xlsx|xlsm|xlsb|xls)$", "", x["file"], flags=re.I)
        write_file_feedback(os.path.join(folder, f"Замечания_{base}.xlsx"[:200]), x, date)
        n += 1
    write_rating(os.path.join(folder, f"Рейтинг_подразделений_{date:%d.%m.%Y}.xlsx"), stats, date)
    ne = write_errors(os.path.join(folder, f"Ошибки_{date:%d.%m.%Y}.xlsx"), stats, date)
    log(f"Файл только с ошибками: {ne} строк")
    log(f"Обратная связь: {n} файлов замечаний + рейтинг → {folder}")
    return folder, stats
