"""Проверка источников перед запуском: какие файлы есть, за какую дату, не устарели ли.

Ничего не открывает и не читает внутри файлов — только имена, даты изменения и даты в именах,
поэтому работает мгновенно. Результат — для подсказок в окне программы.
"""
import datetime as dt
import os
import re

OK, WARN, ERR, NONE = "ok", "warn", "err", "none"
MONTHS = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь",
          "ноябрь", "декабрь"]
EXCEL = (".xlsx", ".xlsm", ".xlsb", ".xls")

# Что это за файл, откуда взять, как часто обновлять — для всплывающих подсказок
HELP = {
    "root": ("Папка к первичке",
             "Все файлы явки от подразделений и аутстаффинга <b>за отчётную дату</b> — в одной папке.",
             "Почта / сетевая папка, куда участки присылают явку.",
             "Каждый раз: перед сбором положить файлы за отчётный день. Файлы с другой датой в имени тоже берутся — "
             "лишние лучше убрать."),
    "tabel_cur": ("Табель текущий (1С)",
                  "Табель учёта рабочего времени 1С ЗУП <b>за месяц отчётной даты</b>.",
                  "1С ЗУП → отчёт «Табель учёта рабочего времени» за текущий месяц, выгрузка в Excel.",
                  "Раз в неделю и перед закрытием месяца. 1-го числа — обязательно новый месяц."),
    "tabel_prev": ("Табель за прошлый месяц (1С)",
                   "Закрытый табель прошлого месяца — для сравнения с последним днём.",
                   "1С ЗУП → «Табель учёта рабочего времени» за прошлый месяц.",
                   "Раз в месяц, после закрытия месяца."),
    "archive": ("Архив отчётов УТ",
                "Папки по месяцам с ежедневными «Отчётами по управленческому табелю». Программа сама берёт "
                "<b>последний отчёт до отчётной даты</b> (нужен за отчётную дату − 1).",
                "Каждый день сохранять отчёт персучёта в папку месяца, дата в имени файла (ДД.ММ.ГГГГ).",
                "Каждый день: отчёт за вчера — в папку месяца."),
    "itog": ("Отчёт по УТ — ежедневный",
             "Отчёт персучёта за <b>отчётную дату − 1</b> («вчера»): эталон для аутстафферов, переноса АУТ, "
             "«потерянных», подсказок репозитория.",
             "Файл персучёта «Отчёт по управленческому табелю» (дата в имени).",
             "Каждый день. Не нужен, если указан архив."),
    "road_dir": ("Дорога",
                 "Файлы заездов и выездов по месяцам (зона Ямала). Сводный файл программа ведёт в этой же папке.",
                 "Файлы дороги от транспортного отдела, по одному на месяц.",
                 "При каждом обновлении файла дороги (обычно ежедневно)."),
    "train_priem": ("Обучение — приём", "Список обучения при приёме: ПМ/НН на дату.",
                    "Файл учебного центра.", "При новом списке."),
    "train_mezh": ("Обучение — межвахта", "Список обучения в межвахту: ПМ на дату.",
                   "Файл учебного центра.", "При новом списке."),
    "registry": ("Реестр «Репозиторий»", "Статусы номенклатурных групп (объектов) и замены кодов.",
                 "Реестр репозиториев (xlsb).", "Раз в неделю или при изменениях."),
    "staff": ("Список работников 1С (на дату)",
              "Новые принятые, уволенные, графики (пятидневка/вахта). Нужен и для сбора явки, и для шаблонов.",
              "1С ЗУП → «Список работников» на дату (с колонками график, подразделение, функциональное подчинение).",
              "Каждый день, минимум 2–3 раза в неделю."),
    "aut_file": ("Файл аутстафферов",
                 "Файл группы аутстафферов: лист «ФАКТ» (кто работает: организация, объект, дата заезда, договор) и "
                 "«Выезд». Приоритетный источник по аутстаффу: кого завести в ЗУП, кому закрыть карточку, "
                 "кто подряд / горячая аренда.",
                 "Группа аутстафферов (файл «Фактическая численность аутстаффинга …»).",
                 "Не обязателен. Когда группа присылает новый — укажите последний. Если файл старше отчётной даты, "
                 "«нет в файле аутстафферов» — только справка: новых заездов в нём ещё нет."),
    "out_dir": ("Папка для результатов", "Сюда пишутся файлы загрузки, сварщики, обратная связь, шаблоны.",
                "Любая папка.", "—"),
    "dicts": ("Справочники программы", "Правила программы: виды времени, замены кодов, коды ШПЗ, офисные графики, "
              "структура групп, исключённые ОП, параметры. Встроены в программу.",
              "Кнопка «Открыть» — правка в Excel; после сохранения программа сама подхватит изменения.",
              "Когда меняются правила или программа чего-то не знает (новая опечатка кода, новый ШПЗ, новый график)."),
}


def tooltip(key):
    h = HELP.get(key)
    if not h:
        return ""
    title, what, where, how = h
    return (f"<b>{title}</b><br>{what}<br><br><b>Откуда:</b> {where}<br><b>Обновлять:</b> {how}")


def date_line(d):
    """Строка-подсказка рядом с отчётной датой."""
    y, t = d - dt.timedelta(days=1), d + dt.timedelta(days=1)
    s = (f"Явка за <b>{d:%d.%m.%Y}</b> (первичка за {d:%d.%m}) · отчёт по УТ нужен за <b>{y:%d.%m}</b> · "
         f"табель — {MONTHS[d.month - 1]} · шаблоны «на завтра» — на {t:%d.%m}. "
         f"В 1С документ загрузки — тоже на {d:%d.%m}.")
    if d.day == 1:
        s += (f"<br><span style='color:#B23A3A'><b>Начало месяца:</b> табель текущий — за {MONTHS[d.month - 1]}, "
              f"прошлый — за {MONTHS[y.month - 1]}; отчёт УТ за {y:%d.%m} — в папке прошлого месяца архива.</span>")
    return s


def _name_date(fn):
    m = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{4}|\d{2})(?!\d)", fn)
    if not m:
        return None
    y = int(m.group(3))
    y = y + 2000 if y < 100 else y
    try:
        return dt.date(y, int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


def _mdate(p):
    try:
        return dt.date.fromtimestamp(os.path.getmtime(p))
    except OSError:
        return None


def _files(folder):
    out = []
    for dp, _, fs in os.walk(folder):
        for f in fs:
            if f.lower().endswith(EXCEL) and not f.startswith("~$"):
                out.append(os.path.join(dp, f))
    return out


def _age(p, today, warn_days, what="файл"):
    m = _mdate(p)
    if m is None:
        return ERR, "нет доступа к файлу"
    age = (today - m).days
    if age > warn_days:
        return WARN, f"{what} выгружен {m:%d.%m} ({age} дн. назад) — обновите"
    return OK, f"выгружен {m:%d.%m}"


def check(cfg, d, today=None):
    """{ключ: (статус, короткий текст)} для каждого источника. d — отчётная дата."""
    today = today or dt.date.today()
    y = d - dt.timedelta(days=1)
    res = {}
    g = lambda k: (cfg.get(k) or "").strip()

    # первичка
    p = g("root")
    if not p:
        res["root"] = (ERR, "не указана")
    elif not os.path.isdir(p):
        res["root"] = (ERR, "папка не найдена")
    else:
        fs = _files(p)
        if not fs:
            res["root"] = (ERR, "в папке нет файлов Excel")
        else:
            named = [_name_date(os.path.basename(f)) for f in fs]
            same = sum(1 for x in named if x == d)
            other = sorted({x for x in named if x and x != d})
            txt = f"{len(fs)} файл. · {same} с датой {d:%d.%m} в имени"
            if other:
                txt += " · другие даты: " + ", ".join((f"{x:%d.%m.%Y}" if (x.day, x.month) == (d.day, d.month) else f"{x:%d.%m}") for x in other[:4]) + ("…" if len(other) > 4 else "")
            st = OK if same >= len(fs) / 2 else WARN
            if st == WARN:
                txt += " — проверьте, та ли отчётная дата"
            res["root"] = (st, txt)

    # отчёт УТ: архив важнее ручного поля
    a = g("archive")
    if a:
        if not os.path.isdir(a):
            res["archive"] = (ERR, "папка не найдена")
        else:
            best = None
            for f in _files(a):
                x = _name_date(os.path.basename(f))
                if x and x < d and (best is None or x > best):
                    best = x
            if best is None:
                res["archive"] = (ERR, f"нет отчёта раньше {d:%d.%m}")
            elif best == y:
                res["archive"] = (OK, f"возьмётся отчёт за {best:%d.%m}")
            else:
                res["archive"] = (WARN, f"последний — за {best:%d.%m}, а нужен за {y:%d.%m}")
        res["itog"] = (NONE, "не используется — берётся из архива") if g("itog") else (NONE, "не нужен — указан архив")
    elif not g("itog"):
        res["archive"] = (WARN, "не указан — сверки со «вчера» не будет")
    else:
        res["archive"] = (NONE, "не указан — берётся файл из поля ниже")
        p = g("itog")
        if not p:
            res["itog"] = (WARN, "не указан — без сверки со «вчера»")
        elif not os.path.isfile(p):
            res["itog"] = (ERR, "файл не найден")
        else:
            x = _name_date(os.path.basename(p))
            if x == y:
                res["itog"] = (OK, f"за {x:%d.%m}")
            elif x:
                res["itog"] = (WARN, f"за {x:%d.%m}, а нужен за {y:%d.%m}")
            else:
                res["itog"] = (WARN, "дата в имени не найдена — нужен за " + f"{y:%d.%m}")

    # табели
    first = d.replace(day=1)
    p = g("tabel_cur")
    if not p:
        res["tabel_cur"] = (WARN, "не указан — часы и неявки не проверятся")
    elif not os.path.isfile(p):
        res["tabel_cur"] = (ERR, "файл не найден")
    else:
        m = _mdate(p)
        if m and m < first:
            res["tabel_cur"] = (ERR, f"выгружен {m:%d.%m} — это прошлый месяц, нужен {MONTHS[d.month - 1]}")
        else:
            st, txt = _age(p, today, 7)
            res["tabel_cur"] = (st, f"нужен {MONTHS[d.month - 1]} · {txt}")
    p = g("tabel_prev")
    if not p:
        res["tabel_prev"] = (WARN, "не указан")
    elif not os.path.isfile(p):
        res["tabel_prev"] = (ERR, "файл не найден")
    else:
        m = _mdate(p)
        pm = MONTHS[(first - dt.timedelta(days=1)).month - 1]
        if m and m < (first - dt.timedelta(days=1)).replace(day=1):
            res["tabel_prev"] = (WARN, f"выгружен {m:%d.%m} — похоже, старше нужного ({pm})")
        else:
            res["tabel_prev"] = (OK, f"нужен {pm} · выгружен {m:%d.%m}" if m else "")

    # прочие файлы — по свежести
    p = g("aut_file")
    if not p:
        res["aut_file"] = (NONE, "не обязателен — аутстафф проверяется по 1С")
    elif not os.path.isfile(p):
        res["aut_file"] = (ERR, "файл не найден")
    else:
        m = _mdate(p)
        age = (today - m).days if m else 0
        if age > 14:
            res["aut_file"] = (WARN, f"выгружен {m:%d.%m} ({age} дн. назад) — заезды позже не видны")
        else:
            res["aut_file"] = (OK, f"выгружен {m:%d.%m}" + (f" ({age} дн. назад)" if age > 1 else ""))
    for k, days, need in (("staff", 3, WARN), ("registry", 30, NONE), ("train_priem", 14, NONE),
                          ("train_mezh", 14, NONE)):
        p = g(k)
        if not p:
            res[k] = (need, "не указан" + {"staff": " — новые принятые и графики не проверятся",
                                            }.get(k, ""))
        elif not os.path.isfile(p):
            res[k] = (ERR, "файл не найден")
        else:
            res[k] = _age(p, today, days)
    p = g("road_dir")
    if not p:
        res["road_dir"] = (NONE, "не указана — дорога не проверяется")
    elif not os.path.isdir(p):
        res["road_dir"] = (ERR, "папка не найдена")
    else:
        fs = [f for f in _files(p) if not os.path.basename(f).lower().startswith("дорога_сводная")]
        if not fs:
            res["road_dir"] = (WARN, "нет файлов дороги")
        else:
            newest = max(fs, key=lambda f: os.path.getmtime(f))
            st, txt = _age(newest, today, 3, "последний файл")
            res["road_dir"] = (st, txt if txt.startswith("последний") else "последний файл " + txt)
    p = g("out_dir")
    res["out_dir"] = (OK, "есть") if p and os.path.isdir(p) else ((WARN, "будет создана") if p else (ERR, "не указана"))
    p = g("dicts")
    res["dicts"] = (OK, "есть") if p and os.path.isfile(p) else (ERR, "файл не найден")
    return res
