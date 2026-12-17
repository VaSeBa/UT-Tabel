"""Этап 2 «Неявка»: заполнение шаблона неявок из 1С (люди, оставшиеся после загрузки явки)."""
import datetime as dt

from . import norm
from .refs import _find_header
from .stage1 import Ctx, load_refs, tabel_day, is_num, yest, road_events, near, add_context, ERR, WARN, INFO
from .xlio import Book


def read_template(path, passwords):
    b = Book(path, passwords)
    data = b.rows(b.sheets[0])
    h = _find_header(data, ["табельный"]) or _find_header(data, ["таб"])
    if h is None:
        raise ValueError("в шаблоне неявок не найдена строка заголовка")
    hd = [norm.low(x) for x in data[h]]
    ct = next(j for j, c in enumerate(hd) if c.startswith("таб"))
    cf = next(j for j, c in enumerate(hd) if c.startswith("сотрудник") or c.startswith("фио"))
    codes = [j for j, c in enumerate(hd) if c == "код"]
    cg = codes[0] if codes else None
    rows = []
    for k, r in enumerate(data[h + 1:], start=h + 2):
        r = list(r) + [""] * 15
        t = norm.tab(r[ct])
        if not t:
            continue
        rows.append(dict(row=k, tab=t, tab_raw=norm.text(r[ct]), fio_raw=norm.text(r[cf]), fio_n=norm.fio(r[cf]),
                         g_code=norm.code(r[cg]) if cg is not None else "",
                         g_hours=norm.hours(r[cg + 1]) if cg is not None else None,
                         file=b.name, sheet=b.sheets[0], op="", source="Шаблон неявок"))
    return rows


def run(cfg, dicts, state, log=print, progress=lambda a, b, t="": None):
    cfg = dict(cfg)
    cfg["registry"] = cfg["train_priem"] = cfg["train_mezh"] = cfg["outstaff"] = ""  # не нужны на этапе 2
    c = Ctx(cfg, dicts, log, progress)
    D = c.date
    log(f"=== Этап 2. Неявка за {D:%d.%m.%Y} ===")
    progress(0, 100, "Загрузка эталонов")
    load_refs(c)
    present = state["tabs"] if state else set()
    if not state:
        c.issue(WARN, "Нет результата этапа 1", "Явка за эту дату в программе не собиралась — "
                "проверка «уже в явке» не выполнена")
    progress(40, 100, "Шаблон неявок")
    rows = read_template(cfg["template_neyavki"], c.pw)
    log(f"Строк в шаблоне неявок: {len(rows)}")
    h_abs = c.d.param("Часы неявки", 8.0)
    n_office = 0
    for i, r in enumerate(rows):
        if i % 200 == 0:
            progress(40 + int(55 * i / max(len(rows), 1)), 100, "Заполнение")
        p = c.idx.by_tab.get(r["tab"])
        r["person"] = p
        r["op"] = p.op if p else ""
        if p and r["fio_n"] and p.fio_n and r["fio_n"] != p.fio_n:
            c.issue(ERR, "ФИО не совпадает", "ФИО в шаблоне не совпадает с табельным", r, p.fio)
        if r["tab"] in present:
            c.issue(ERR, "Уже в явке", "Человек есть в явке этапа 1 — проверьте загрузку", r)
            continue
        graph = p.graph if p else ""
        if dicts.is_office(graph):
            n_office += 1
            continue  # офис не заполняем
        tv, differ = tabel_day(c, r["tab"])
        if differ:
            c.issue(ERR, "Две разные строки в табеле", "У человека несколько разных строк в табеле", r)
        g = r["g_code"] or norm.code(tv) or (tv if is_num(tv) else "")
        info = dicts.code_info(norm.code(g)) if g and not is_num(g) else None
        ycode, _ = yest(c, r["tab"])
        yinfo = dicts.code_info(ycode)
        ev = road_events(c, p) if p else []
        left = near(ev, "Выезд", D - dt.timedelta(days=1), D) or ycode == "ДПО"
        if not g:
            c.issue(ERR, "Нет графика", "Нет кода по графику ни в шаблоне, ни в табеле", r)
            continue
        if is_num(g) or (info and info["to_nn"]):
            r["code"], r["hours"] = "НН", h_abs
            if yinfo and yinfo["take"] and not left:
                c.issue(ERR, "Потерянный", f"Вчера «{ycode}», по графику «{g}», в явке нет, выезда нет", r,
                        "проверьте файлы подразделений")
            elif left:
                c.issue(WARN, "Выехал — по графику явка", f"Выезд вчера/сегодня, по графику «{g}» → поставлено НН", r,
                        "возможно, МН или ДП")
            else:
                c.issue(INFO, "НН по графику", f"По графику «{g}», в явке нет → НН", r)
        else:
            r["code"], r["hours"] = norm.code(g), h_abs
            if info is None:
                c.issue(ERR, "Неизвестный код", f"Код графика «{g}» нет в справочнике", r)
            if yinfo and yinfo["take"] and not left and ycode != "ДПО":
                c.issue(WARN, "Вчера явка, сегодня неявка", f"Вчера «{ycode}», сегодня «{r['code']}», выезда нет", r)
    log(f"Офисных (не заполняются): {n_office}")
    add_context(c)
    n_err = sum(1 for i in c.issues if i["level"] == ERR)
    log(f"Заполнено строк: {sum(1 for r in rows if r.get('code'))}; замечаний: {len(c.issues)} (ошибок {n_err})")
    progress(100, 100, "Готово")
    return dict(ctx=c, rows=rows, issues=c.issues)
