"""Структура «кто сдаёт явку за кого»: по табельным из файлов явки и «Списку работников» 1С
определяем, какой файл (группа) отчитывается за каждое ОП + подразделение."""
import re
from collections import Counter, defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEAD_FILL = PatternFill("solid", fgColor="305496")
HEAD_FONT = Font(bold=True, color="FFFFFF")
F_WARN = PatternFill("solid", fgColor="FFEB9C")
F_NONE = PatternFill("solid", fgColor="F2F2F2")

COLS = ["ОП", "Подразделение", "Функциональное подчинение", "Группа (кто сдаёт явку)", "Форма", "Людей в списке",
        "Найдено в явке", "Доля основного файла", "Основной файл", "Другие файлы", "Группа по правилу", "Примечание"]


def group_name(fn):
    """Имя группы из имени файла: без даты, расширения и слов «Управленческий табель», «УТ» и т.п."""
    s = re.sub(r"\.(xlsx|xlsb|xls|xlsm)$", "", fn, flags=re.I)
    s = re.sub(r"\d{1,2}[.,]\d{1,2}([.,]\d{2,4})?(\s*г\.?)?(-\d{1,2}[.,]\d{1,2}[.,]\d{2,4})?", " ", s)
    s = re.sub(r"\b\d{8}\b|\b\d{6}\b", " ", s)
    s = re.sub(r"(?i)управленческий табель|управленческий|ежедневный табельный учет|табель|отч[её]т лр( и тр|итр)?|"
               r"\bУТ\b|\bот\b|\bза\b|\bна\b|\(новая форма\)|\bг\.|\b20\d\d\b", " ", s)
    s = re.sub(r"[_\-–]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip(" .,;")
    return s or "Без названия (" + re.sub(r"\.(xlsx|xlsb|xls|xlsm)$", "", fn, flags=re.I) + ")"


YAMAL = ("бованенк", "харасав", "тамбей")


def form_rule(group, ops, file_form):
    """Форма по правилу: СМУ-5/6 — ЛИТР; СМУ и АТУ на Ямале — СМУ-1; остальные — Стандарт."""
    g = group.lower()
    if re.search(r"сму\s*-?\s*[56]\b|строительно.монтажное управление\s*№?\s*[56]\b", g):
        return "ЛИТР"
    yamal = any(y in o.lower() for o in ops for y in YAMAL)
    if yamal and (re.search(r"сму|ату|строительно.монтажн|форма по лр|колонн", g) or file_form == "СМУ-1"):
        return "СМУ-1"
    return "Стандарт"


def form_of_file(j):
    sh = (j.get("sheets") or "").lower()
    if "рабочие" in sh or "итр" in sh:
        return "ЛИТР"
    if "для заполнения" in sh:
        return "СМУ-1"
    return "Стандарт"


def build(res, staff, d=None):
    """Структура по всем ОП + подразделениям списка. Группа — по правилу (зона + СМУ/АТУ/департамент);
    если подразделения одной группы по факту сдают разные файлы — группа делится по файлам."""
    from .templates import rule_group, rule_form, is_excluded_op
    by_tab = {p["tab"]: p for p in staff}
    cnt = defaultdict(Counter)
    for r in res["rows"]:
        if r.get("source") == "Подразделение" and r.get("tab") in by_tab:
            p = by_tab[r["tab"]]
            cnt[(p["op"], p["dept"])][r["file"]] += 1
    units = {}
    for p in staff:
        u = units.setdefault((p["op"], p["dept"]), dict(n=0, func=p.get("func", ""), rule=rule_group(p)))
        u["n"] += 1
    # основная группа каждого файла (за кого он сдаёт больше всего людей)
    file_groups = defaultdict(Counter)
    for key, u in units.items():
        for f, k in cnt.get(key, Counter()).items():
            file_groups[f][u["rule"]] += k
    file_main = {f: c.most_common(1)[0][0] for f, c in file_groups.items()}
    out = []
    for (op, dep), u in sorted(units.items()):
        c = cnt.get((op, dep), Counter())
        found = sum(c.values())
        row = {"ОП": op, "Подразделение": dep, "Функциональное подчинение": u["func"], "Людей в списке": u["n"],
               "Найдено в явке": found, "Доля основного файла": None, "Основной файл": "", "Другие файлы": "",
               "Группа по правилу": u["rule"], "Примечание": ""}
        if is_excluded_op(op, d):
            row.update({"Группа (кто сдаёт явку)": "", "Форма": "", "Примечание": "ОП исключено — шаблон не делается"})
            out.append(row)
            continue
        group = u["rule"]
        if c:
            f, k = c.most_common(1)[0]
            row.update({"Доля основного файла": round(k / found, 2), "Основной файл": f,
                        "Другие файлы": "; ".join(f"{x} ({v})" for x, v in c.most_common()[1:5])})
            if file_main.get(f) != u["rule"]:
                row["Примечание"] = (f"по факту сдаёт файл группы «{file_main.get(f)}» — если так и должно быть, "
                                     f"впишите эту группу в колонку «Группа»")
        else:
            row["Примечание"] = "в явке за день не найдено — по правилу"
        row.update({"Группа (кто сдаёт явку)": group, "Форма": rule_form(u["rule"])})
        out.append(row)
    return out


def write(path, rows, date):
    wb = Workbook()
    ws = wb.active
    ws.title = "Структура подразделений"
    ws.append(COLS)
    for r in rows:
        ws.append([r[c] for c in COLS])
        if not r["Найдено в явке"]:
            for j in range(1, len(COLS) + 1):
                ws.cell(ws.max_row, j).fill = F_NONE
        elif r["Доля основного файла"] is not None and r["Доля основного файла"] < 0.8:
            ws.cell(ws.max_row, 8).fill = F_WARN
            ws.cell(ws.max_row, 10).fill = F_WARN
        if r["Примечание"].startswith("по факту сдаёт"):
            ws.cell(ws.max_row, 4).fill = F_WARN
    for j, w in enumerate([22, 44, 30, 40, 10, 9, 9, 9, 50, 60, 30, 36], 1):
        c = ws.cell(1, j)
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:L{ws.max_row}"
    # сводка по группам
    g = defaultdict(lambda: dict(ops=set(), n=0, units=0, form=""))
    for r in rows:
        k = r["Группа (кто сдаёт явку)"]
        if k and not r["Примечание"].startswith("ОП исключено"):
            g[k]["ops"].add(r["ОП"])
            g[k]["n"] += r["Людей в списке"]
            g[k]["units"] += 1
            g[k]["form"] = r["Форма"]
    w2 = wb.create_sheet("Группы")
    w2.append(["Группа (кто сдаёт явку)", "Форма", "Подразделений", "Людей в списке", "ОП"])
    for k, v in sorted(g.items(), key=lambda kv: -kv[1]["n"]):
        w2.append([k, v["form"], v["units"], v["n"], ", ".join(sorted(v["ops"]))])
    for j, w in enumerate([45, 10, 13, 13, 70], 1):
        c = w2.cell(1, j)
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        w2.column_dimensions[get_column_letter(j)].width = w
    w3 = wb.create_sheet("Пояснение")
    w3.column_dimensions["A"].width = 120
    for i, t in enumerate([
        "Группа (кто сдаёт явку) = один шаблон. Правило: Ямал (Бованенковское, Харасавэйское, Тамбейское, ЯМАЛ, "
        "АТУ ЯМАЛ) — одна зона; Производство — по СМУ-N; Департамент главного механика — АТУ; остальные — по "
        "функциональному подчинению (департаменту). Вне Ямала — то же, но по каждому ОП.",
        f"Проверка по файлам явки за {date:%d.%m.%Y}: жёлтым — подразделения, людей которых по факту сдаёт файл другой "
        "группы (например, СМУ-5 в файле СМУ-4). Решите: перенести подразделение в ту группу (впишите её название) "
        "или оставить — тогда сдающий добавит людей в жёлтые строки шаблона. Одинаковое название = один шаблон.",
        "Серые строки — людей подразделения не было ни в одном файле (офис, или файл подразделения не пришёл в этот день).",
        "Жёлтая доля < 0,8 — людей подразделения сдают несколько файлов (переводы, «ещё не переведён»).",
        "Чтобы шаблоны строились по этой структуре, скопируйте лист «Структура подразделений» в справочники.xlsx "
        "(лист с тем же названием) — заменив старый.",
    ], 1):
        w3.cell(i, 1, t).alignment = Alignment(wrap_text=True)
    wb.save(path)
