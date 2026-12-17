"""Запуск без окна (для проверки): python cli.py settings.json [1|2]"""
import datetime as dt
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core  # noqa: E402

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

cfg = json.load(open(sys.argv[1], encoding="utf-8"))
cfg["date"] = dt.datetime.strptime(cfg["date"], "%d.%m.%Y").date()
cfg["passwords"] = [p.strip() for p in cfg.get("passwords", "").split(";") if p.strip()]
cfg["exclude"] = [p.strip() for p in cfg.get("exclude", "").split(";") if p.strip()]
here = os.path.dirname(os.path.abspath(__file__))
dpath = cfg.get("dicts") or os.path.join(here, "справочники.xlsx")
mode = sys.argv[2] if len(sys.argv) > 2 else "1"
if mode == "3":
    core.do_templates(cfg, dpath)
else:
    core.do_stage1(cfg, dpath)
