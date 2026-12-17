"""Сбор файлов явки из одной папки и извлечение строк.
Все файлы за отчётный день (подразделения и аутстаффинг) складываются в одну папку."""
import datetime as dt
import os
import re

from . import norm, tpl2
from .xlio import Book, XlOpenError, is_excel

def find_files(root, log):
    """Все Excel-файлы из папки явки (включая вложенные папки).
    «ОП» в отчёте = имя вложенной папки, если файл лежит не в корне."""
    out = []
    for dp, dirs, files in os.walk(root):
        dirs.sort()  # одинаковый порядок обхода на любом ПК
        rel = os.path.relpath(dp, root)
        op = "" if rel == "." else rel.split(os.sep)[0]
        for f in sorted(files):
            if is_excel(f):
                out.append((op, os.path.join(dp, f)))
    log(f"Найдено файлов в папке явки: {len(out)}")
    return out


# ------------------------------------------------------------------ распознавание формы
def _match(cell, variants):
    c = norm.low(cell)
    return any(c == v or c.startswith(v + " ") or c.startswith(v + "(") for v in variants)


def _looks_like_names(rows, col):
    """Доля строк, где в колонке похоже на ФИО (2+ слова из букв)."""
    vals = [norm.text(r[col]) for r in rows if col < len(r) and norm.text(r[col])][:30]
    if not vals:
        return 0
    ok = sum(1 for v in vals if re.fullmatch(r"[A-Za-zА-Яа-яЁё\-\.\* ]+", v) and len(v.split()) >= 2)
    return ok / len(vals)


def detect_header(rows, syn, limit=20):
    """Ищет строку заголовка и колонки. Нужны: код (или «Статус сотрудника») и табельный и/или ФИО.
    Понимает: два «Код» (берёт под «Фактически»), код без заголовка под «ФАКТ» («Столбец1»),
    пустой заголовок у ФИО (определяет по данным), форму без табельных (аутстафф)."""
    for i, r in enumerate(rows[:limit]):
        cells = [norm.low(x) for x in r]
        above = [norm.low(x) for x in rows[i - 1]] if i > 0 else []
        tab = [j for j, c in enumerate(cells) if _match(c, syn["tab"])]
        fio = [j for j, c in enumerate(cells) if _match(c, syn["fio"])]
        code = [j for j, c in enumerate(cells) if c in syn["code"]]
        fact = [j for j, c in enumerate(above) if c.startswith("факт")]
        status = [j for j, c in enumerate(cells) if c.startswith("статус сотрудника")]
        cols, mode = {}, "code"
        if code:
            c_code = code[-1]
            if len(code) > 1 and fact:
                after = [j for j in code if j >= fact[0]]
                c_code = after[0] if after else code[-1]
        flags = []
        if code:
            pass
        elif fact and (tab or fio):
            c_code = fact[0]  # колонка под «ФАКТ» без своего заголовка
            flags.append("у колонки кода нет заголовка «Код» (стоит «%s»)" % (norm.text(r[c_code]) or "пусто"))
        elif status and (tab or fio):
            c_code, mode = status[0], "status"
            flags.append("вместо кода вида времени — текстовый «Статус сотрудника»")
        else:
            continue
        if not (tab or fio):
            # ни табельного, ни ФИО в заголовке — пробуем ФИО по данным рядом с кодом
            continue
        if tab:
            cols["tab"] = tab[0]
        else:
            flags.append("нет колонки «Табельный номер»")
        if fio:
            cols["fio"] = fio[0]
        else:
            flags.append("у колонки ФИО нет заголовка")
            best = max(((_looks_like_names(rows[i + 1:], j), j) for j in (tab[0] - 1, tab[0] + 1) if j >= 0),
                       default=(0, None))
            if best[0] < 0.5:
                continue
            cols["fio"] = best[1]
        cols["code"] = c_code
        if mode == "code":
            nxt = cells[c_code + 1] if c_code + 1 < len(cells) else ""
            if "час" in nxt or nxt.startswith("код") or nxt.startswith("столбец") or nxt == "":
                cols["hours"] = c_code + 1
            else:
                h = [j for j, c in enumerate(cells) if j > c_code and _match(c, syn["hours"])]
                if h:
                    cols["hours"] = h[0]
        rep = [j for j, c in enumerate(cells) if any(c.startswith(v) for v in syn["repo"]) and "проект" not in c]
        if rep:
            best = [j for j in rep if "номенклатур" in cells[j]]
            cols["repo"] = (best or rep)[0]
        for f in ("obj", "gdlr", "ts", "weld", "org"):
            hits = [j for j, c in enumerate(cells) if any(c.startswith(v) for v in syn[f])]
            if f == "obj":
                hits = [j for j in hits if j != cols.get("repo")]
            if hits:
                cols[f] = hits[0]
        if "repo" not in cols:
            flags.append("нет колонки «Репозиторий»")
        if "hours" not in cols:
            flags.append("нет колонки «Часы»")
        std = len(code) >= 2 and fact  # стандартная форма 1С: «По графику» / «Фактически»
        cols["form"] = "стандартная форма 1С" if std else "своя форма подразделения"
        cols["mode"] = mode
        cols["flags"] = flags
        return i, cols
    return None, None


MONTHS = {m: i for i, m in enumerate(("января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа", "сентября", "октября", "ноября", "декабря"), 1)}


def file_dates(name, date):
    """Даты из имени — признак для контроля, а не основание отклонять файл."""
    found = []
    def add(day, month, year):
        try:
            y = int(year or date.year)
            d = dt.date(y + 2000 if y < 100 else y, int(month), int(day))
        except ValueError:
            return
        if d not in found:
            found.append(d)
    for d, m, y in re.findall(r"(?<!\d)(\d{1,2})[._-](\d{1,2})[._-](\d{4}|\d{2})(?!\d)", name):
        add(d, m, y)
    for d, m, y in re.findall(r"(?<!\d)(\d{1,2})\s+(" + "|".join(MONTHS) + r")(?:\s+(\d{4}|\d{2})(?!\d))?", name.lower()):
        add(d, MONTHS[m], y)
    if not found:
        for d, m in re.findall(r"(?<!\d)(\d{1,2})[.,](\d{1,2})(?![\d.])", name):
            add(d, m, date.year)
    return found


def file_date_mismatch(name, date):
    found = file_dates(name, date)
    if not found or date in found:
        return None
    if len(found) >= 2 and min(found) <= date <= max(found):
        return None
    return found[0]


def date_notes(j, date):
    """Файловые даты — только предупреждения; не подтверждают фактическую явку."""
    found = file_dates(j["file"], date)
    j["name_dates"] = "; ".join(x.strftime("%d.%m.%Y") for x in found)
    notes = []
    other = file_date_mismatch(j["file"], date)
    if other:
        notes.append(f"Дата в имени {other:%d.%m.%Y}, отчётная {date:%d.%m.%Y} — уточнить")
    elif not found:
        notes.append("В имени файла нет распознанной даты — уточнить отчётный день")
    if j.get("mtime") is not None:
        m = dt.datetime.fromtimestamp(j["mtime"])
        j["fs_modified"] = m.strftime("%d.%m.%Y %H:%M")
        if m.date() < date:
            notes.append(f"Файл изменён {m:%d.%m.%Y} (раньше отчётной даты) — уточнить")
    raw = j.get("excel_modified", "")
    if raw:
        try:
            m = dt.datetime.fromisoformat(raw.replace("Z", "+00:00"))
            if m.date() < date:
                notes.append(f"В свойствах Excel сохранение {m:%d.%m.%Y} (раньше отчётной даты; метаданные могут быть устаревшими)")
        except ValueError:
            pass
    j["date_notes"] = notes
    j["flags"].extend(notes)


def read_tpl2(op, name, path, b, j):
    sh = next(x for x in b.sheets if norm.low(x) == norm.low(tpl2.SHEET))
    out = []
    for k, f in tpl2.read(b.rows(sh)):
        j["rows"] += 1
        c = norm.code(f["code"])
        if not c:
            continue
        out.append(dict(op=op, file=name, path=path, sheet=sh, row=k, tab_raw=f["tab"], tab=norm.tab(f["tab"]),
                        fio_raw=f["fio"], fio_n=norm.fio(f["fio"]), code=c, hours=norm.hours(f["hours"]),
                        hours_raw=norm.text(f["hours"]), repo_raw=f["repo"], repo=norm.repo(f["repo"]), obj="",
                        gdlr=f["gdlr"], ts=f["ts"], weld=f["weld"], org=f["org"], source="Подразделение",
                        no_repo_col=False, no_hours_col=False, status_raw=""))
    j["sheets"], j["form"], j["status"], j["taken"] = sh, "шаблон (новая форма)", "OK", len(out)
    return out, j


def parse_file(op, path, date, passwords, dicts, log):
    """Читает файл подразделения. Возвращает (строки, запись журнала)."""
    name = os.path.basename(path)
    j = dict(op=op, file=name, path=path, status="", sheets="", rows=0, taken=0, note="", flags=[], dropped={},
             form="", mtime=os.path.getmtime(path) if os.path.exists(path) else None)
    try:
        b = Book(path, passwords)
    except XlOpenError as e:
        j["status"] = "ПАРОЛЬ" if "парол" in str(e) else "НЕ ОТКРЫТ"
        j["note"] = str(e)
        return [], j
    j["excel_modified"] = getattr(b, "modified", "")
    date_notes(j, date)
    if b.password_used:
        j["note"] = "открыт с паролем"
        j["flags"].append("файл защищён паролем")
    if tpl2.is_new(b.sheets):  # наш новый шаблон: только лист «Явка», колонки по названиям
        return read_tpl2(op, name, path, b, j)
    prof = dicts.profile_sheets(name)
    if prof:
        sheets = [s for s in b.sheets if norm.low(s) in [norm.low(p) for p in prof]]
    else:
        sheets = [s for s in b.sheets if not dicts.skip_sheet(s)]
        sdate = {s: norm.to_date(s.replace("г.", "").replace("г", "").strip()) for s in sheets}
        if any(d == date for d in sdate.values()):
            # недельный файл: лист на каждый день — берём лист отчётной даты и листы без даты
            sheets = [s for s in sheets if sdate[s] in (None, date)]
        elif len({d for d in sdate.values() if d is not None}) > 1:
            j["flags"].append("Несколько листов с разными датами, отчётного дня нет — прочитаны только листы без даты; уточнить лист")
            j["date_notes"].append(j["flags"][-1])
            sheets = [s for s in sheets if sdate[s] is None]
    out, used = [], []
    for s in sheets:
        try:
            data = b.rows(s)
        except Exception as e:
            j["note"] += f"; лист «{s}» не прочитан: {e}"
            continue
        h, cols = detect_header(data, dicts.synonyms)
        if h is None:
            continue
        used.append(s)
        for f in cols["flags"]:
            if f not in j["flags"]:
                j["flags"].append(f)
        j["form"] = cols["form"]
        if norm.to_date(s.replace("г.", "").replace("г", "").strip()) not in (None, date):
            j["flags"].append(f"лист назван другой датой («{s}»)")
        for k, r in enumerate(data[h + 1:], start=h + 2):
            r = list(r) + [""] * 40
            t_raw = norm.text(r[cols["tab"]]) if "tab" in cols else ""
            f_raw = norm.text(r[cols["fio"]])
            if not t_raw and not f_raw:
                continue
            if norm.low(t_raw).startswith(("табел", "итог", "всего")):
                continue
            if cols["mode"] == "status":
                c = dicts.status_code(r[cols["code"]])  # «Явка (выполнение…)» → ВМ
            else:
                c = norm.code(r[cols["code"]])
            j["rows"] += 1
            if not c:
                continue  # человек без кода — подразделение не отметило
            g = lambda f: norm.text(r[cols[f]]) if f in cols else ""
            out.append(dict(
                op=op, file=name, path=path, sheet=s, row=k,
                tab_raw=t_raw, tab=norm.tab(t_raw), fio_raw=f_raw, fio_n=norm.fio(f_raw),
                code=c, hours=norm.hours(r[cols["hours"]]) if "hours" in cols else None,
                hours_raw=g("hours"), repo_raw=g("repo"), repo=norm.repo(g("repo")),
                obj=g("obj"), gdlr=g("gdlr"), ts=g("ts"), weld=g("weld"), org=g("org"), source="Подразделение",
                no_repo_col="repo" not in cols, no_hours_col="hours" not in cols,
                status_raw=norm.text(r[cols["code"]]) if cols["mode"] == "status" else ""))
    j["sheets"] = "; ".join(used)
    if not used:
        j["status"] = "НЕТ ДАННЫХ"
        j["note"] = (j["note"] + "; " if j["note"] else "") + \
            "не найден лист с колонками «Сотрудник»/«Табельный номер» и «Код» — пришлите файл на разбор или задайте профиль формы"
    else:
        j["status"] = "OK"
        if len(used) > 1 and not prof:
            j["note"] = (j["note"] + "; " if j["note"] else "") + \
                f"данные на {len(used)} листах — взяты все, при необходимости задайте профиль формы"
    j["taken"] = len(out)
    return out, j
