"""Ядро программы «Управленческий табель» (без интерфейса)."""
import datetime as dt
import os
import re

from . import stage1, report, norm, feedback, templates, tpl2, structure
from .refs import Itog, Tabel, Registry
from .dicts import Dicts
from .refs import ROAD_SUMMARY_PREFIX
from .xlio import cleanup


def is_outstaff(r):
    """Аутстаффер: так отмечен в итоговом файле, или организация не ровно «ГСП-2»
    («ООО ГСП-2 / КНДР», «ГСП Ремонт» и т.п.), или табельный не найден и организация не указана."""
    p = r.get("person")
    raw = (p.org if p and p.org else "") or r.get("org", "")
    org = re.sub(r"[«»\"'\s]|ооо", "", norm.low(raw))
    if org:
        if org != "гсп-2":
            return True
        return bool(p.outstaff) if p else False
    return bool(p.outstaff) if p else True


def is_unknown_aut(r):
    """Аутстаффер из первички, которого нет в базе (в отчёте УТ за вчера): в загрузку не идёт,
    уходит в файл «Аутстафф — карточки» (завести карточку / проверить: подряд, горячая аренда)."""
    if r.get("person"):
        return False
    return any(i["type"] in ("Аутстафф: нет в 1С", "Аутстафф: завести карточку") for i in r.get("issues", []))


def do_stage1(cfg, dicts_path, log=print, progress=lambda a, b, t="": None):
    d = Dicts(dicts_path)
    os.makedirs(cfg["out_dir"], exist_ok=True)
    try:
        res = stage1.run(cfg, d, log, progress)
    finally:
        cleanup()
    own_p, out_p, weld_p = report.out_names(cfg["out_dir"], cfg["date"])
    progress(96, 100, "Запись файлов")
    # пятидневка и дистанционка (офис) в файлы загрузки не идут — их ведут по своему графику
    office = [r for r in res["rows"] if r.get("person") and d.is_office(r["person"].graph)]
    if office:
        ids = {id(r) for r in office}
        res["rows"] = [r for r in res["rows"] if id(r) not in ids]
        log(f"Офис (пятидневка / дистанционка): {len(office)} строк в загрузку не берём")
    res["office_rows"] = len(office)
    own = [r for r in res["rows"] if not is_outstaff(r)]
    out = [r for r in res["rows"] if is_outstaff(r)]
    unknown = [r for r in out if is_unknown_aut(r)]
    uid = {id(r) for r in unknown}
    load_rows = [r for r in res["rows"] if id(r) not in uid]   # свои + аутстафф, известный по отчёту УТ за вчера
    c = res["ctx"]
    # замечания вне явки — только по тем, кто есть в списке работников или в управленческом табеле
    ours = set(c.idx.from_staff) | {x["tab"] for x in (c.staff or [])} | (set(c.tabel.rows) if c.tabel else set())
    extra = [i for i in res["issues"] if not i.get("in_row") and i.get("tab") in ours]
    hl = getattr(c, "hist_labels", None)
    objmap = tpl2.object_decode_map(d, c.reg)   # расшифровка кода объекта справа от репозитория
    from collections import Counter
    included = Counter(r.get("path") for r in load_rows if r.get("source") == "Подразделение")
    abs_by_path = {}
    for r in c.absence_rows:
        abs_by_path.setdefault(r.get("path"), []).append(r)
    load_ids = {id(r) for r in load_rows}
    for r in c.absence_rows:
        r["absence_loaded"] = id(r) in load_ids
    for j in res["journal"]:
        aa = abs_by_path.get(j["path"], [])
        j["absence_read"] = len(aa)
        j["absence_loaded"] = sum(bool(r.get("absence_loaded")) for r in aa)
        j["absence_control"] = "; ".join(f"{k}: {v}" for k,v in Counter(r.get("absence_status", "") for r in aa).items())
        j["loaded"] = included[j["path"]]
        j["not_loaded"] = max(0, j.get("rows", 0) - j["loaded"])
        j["file_notes"] = "; ".join(j.get("flags", []))
        log(f"Файл: {j['file']} | {j['status']} | прочитано {j['rows']}, с кодом {j['taken']}, в загрузке {j['loaded']}")
    report.write_load(own_p, load_rows, extra, res["journal"], hl, objmap, absence=c.absence_rows)
    miss = res.get("missing", [])
    miss_p = os.path.join(cfg["out_dir"], f"Не поданы подразделениями_{cfg['date']:%d.%m.%Y}.xlsx")
    report.write_load(miss_p, miss, None, None, hl, objmap)
    res["missing_path"] = miss_p
    out_p = ""   # отдельного файла аутстаффа больше нет: аутстафф из отчёта УТ — в общем файле
    nw = report.write_weld(weld_p, [r for r in own + out if not r.get("submitted_absence")])
    log(f"В загрузке: {len(load_rows)} (своих {len(own)}, аутстафф из отчёта УТ и без организации {len(out) - len(unknown)}); "
        f"аутстафф, которого нет в отчёте УТ за вчера: {len(unknown)} → «Аутстафф — карточки»; сварщиков: {nw}")
    if c.road and cfg.get("road_dir"):
        rp = os.path.join(cfg["road_dir"], f"{ROAD_SUMMARY_PREFIX}.xlsx")
        try:
            n = report.write_road_summary(rp, c.road, c.idx, cfg["date"])
            log(f"Сводный файл дороги обновлён ({n} записей): {rp}")
        except Exception as e:  # файл открыт у кого-то или нет прав — не страшно
            log(f"! Сводный файл дороги не записан: {e}")
    try:
        fb_dir, stats = feedback.write_all(res, cfg["date"], cfg["out_dir"], log)
    except Exception as e:
        fb_dir = ""
        log(f"! Обратная связь не сформирована: {e}")
    # шаблоны для групп, которые не сдали явку (по вчерашнему отчёту у них была явка)
    if c.staff:
        try:
            miss = templates.missing_groups(c.staff, res["rows"] + [r for r in c.absence_rows if r.get("tab") in c.submitted_absence_tabs and r.get("person") and not r.get("show_file_fio")], c.itog, d, cfg["date"])
            locked = [k for k in miss if stage1.in_locked(c, k[0])]
            if locked:
                miss = [k for k in miss if k not in locked]
                res["locked_groups"] = locked
                log(f"Не считаем не сдавшими ({len(locked)} подразделений): файл не открылся (пароль) — "
                    + "; ".join(c.locked))
            res["whole"] = set(miss)
            if miss:
                md = os.path.join(cfg["out_dir"], f"Не сдали явку_{cfg['date']:%d.%m.%Y}")
                names = [f"{templates.op_short(op)} {dept}" for op, dept in miss]
                log(f"Не сдали явку целиком ({len(miss)} подразделений): " + "; ".join(names))
                made = templates.build(c.staff, c.itog, c.tabel, d, cfg["date"], md,
                                       lambda raw: stage1.guess_repo(c, raw)[0], depts=set(miss), prefix="НЕ СДАЛИ_", log=log, reg=c.reg)
                res["missing_groups"] = (md, names, made)
            else:
                log("Все подразделения с явкой вчера сдали файлы")
        except Exception as e:
            log(f"! Шаблоны для не сдавших не сформированы: {e}")
    if cfg.get("staff") and os.path.exists(cfg["staff"]) and str(d.param("Формировать структуру по явке", "нет")).lower().startswith("д"):
        try:
            st_rows = structure.build(res, res["ctx"].staff or templates.load_staff(cfg["staff"], cfg["passwords"]), d)
            st_p = os.path.join(cfg["out_dir"], f"Структура_по_явке_{cfg['date']:%d.%m.%Y}.xlsx")
            structure.write(st_p, st_rows, cfg["date"])
            log(f"Структура подразделений по явке: {st_p}")
        except Exception as e:
            log(f"! Структура не построена: {e}")
    ac_p = os.path.join(cfg["out_dir"], f"Аутстафф — карточки ЗУП_{cfg['date']:%d.%m.%Y}.xlsx")
    try:
        n_ac = report.write_aut_cards(ac_p, res["issues"], c.contractor_rows, cfg["date"])
        if n_ac or c.contractor_rows:
            log(f"Аутстафф — карточки ЗУП: {n_ac} → {ac_p}")
        else:
            ac_p = ""
    except Exception as e:
        ac_p = ""
        log(f"! Файл «Аутстафф — карточки ЗУП» не записан: {e}")
    res["aut_cards"] = ac_p
    log(f"Сохранено:\n  {own_p}\n  {miss_p}\n  {weld_p}")
    progress(100, 100, "Готово")
    res["files"] = (own_p, out_p, weld_p, fb_dir)
    return res


def do_templates(cfg, dicts_path, log=print, progress=lambda a, b, t="": None):
    """Предзаполненные шаблоны явки на день после отчётной даты (по списку работников и последнему отчёту УТ)."""
    d = Dicts(dicts_path)
    pw = cfg["passwords"]
    date = cfg["date"] + dt.timedelta(days=1)
    try:
        progress(5, 100, "Список работников")
        staff = templates.load_staff(cfg["staff"], pw)
        log(f"Список работников: {len(staff)} чел.")
        itog_path = cfg.get("itog", "")
        if cfg.get("archive") and os.path.isdir(cfg["archive"]):
            itog_path = stage1.pick_from_archive(cfg["archive"], date, log) or itog_path
        itog = Itog(itog_path, pw, log, d) if itog_path else None
        progress(40, 100, "Табель и реестр")
        tabel = Tabel(cfg["tabel_cur"], pw, log) if cfg.get("tabel_cur") else None
        reg = Registry(cfg["registry"], pw, log) if cfg.get("registry") else None

        class _C:
            pass
        c = _C()
        c.d, c.reg = d, reg
        only_groups = [g.strip().lower() for g in cfg.get("tpl_groups", "").split(";") if g.strip()]
        progress(60, 100, "Шаблоны")
        out = os.path.join(cfg["out_dir"], f"Шаблоны_{date:%d.%m.%Y}")
        aut_map = {}
        if cfg.get("root") and os.path.isdir(cfg["root"]) and itog:  # аутстафф по группам — по вчерашним файлам явки
            progress(50, 100, "Аутстафф по вчерашней явке")
            from .collect import find_files, parse_file
            rows = []
            for op, p in find_files(cfg["root"], lambda *a: None):
                try:
                    rows += parse_file(op, p, cfg["date"], pw, d, lambda *a: None)[0]
                except Exception:
                    pass
            aut_map = templates.aut_groups(rows, staff, itog, d)
            log(f"Аутстафф по вчерашней явке: {len(aut_map)} чел. разнесены по группам")
        made = templates.build(staff, itog, tabel, d, date, out, lambda raw: stage1.guess_repo(c, raw)[0],
                               only=None, only_groups=only_groups, log=log, aut_map=aut_map, reg=reg)
    finally:
        cleanup()
    log(f"Шаблонов: {len(made)} → {out}")
    progress(100, 100, "Готово")
    return dict(rows=[], issues=[], files=(out,), made=made)
