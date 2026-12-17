"""v23: контроль неявок первички. Не изменяет действующую обработку явки."""
from collections import defaultdict, Counter
from . import norm

# Только расчётные виды времени, согласованные для автоматической загрузки.
CALC = {"МН", "МВ", "НН", "В", "ВВ"}
DOC = {"Б", "БВМ", "Г", "ДБ", "ДО", "ОД", "ОЖ", "ОЗ", "ОТ", "ПТД", "Р", "У", "УД", "ПМ"}

def _where(r):
    return f"{r['file']} [{r.get('sheet', '')}] стр.{r.get('row', '')} ({r.get('primary_code', r['code'])})"

def _valid(r):
    return bool(r.get('person') and r.get('tab') and not r['tab'].startswith('?')
                and not r.get('show_file_fio') and not any(i['type'] in ('ФИО не совпадает', 'Уволен') for i in r.get('issues', [])))

def reconcile(c, attendance):
    """Сохранить все исходные неявки, определить только безопасные расчётные коды.
    Возвращает принятые строки и табельные идентифицированных дневных статусов.
    Документы/спорные строки — только контроль, не повторная загрузка в 1С.
    """
    from .stage1 import (ERR, WARN, INFO, check_people, tabel_day, is_num,
                         _repl_table, previous_repo, road_events, _is_aut, guess_repo)
    from .templates import is_excluded_op
    rows = c.absence_rows
    check_people(c, rows)
    by, accepted, submitted = defaultdict(list), [], set()
    daily = lambda code: code in CALC or code in DOC or bool((c.d.code_info(code) or {}).get('conflict'))
    aw = defaultdict(list)
    for r in attendance:
        if r.get("tab") and r["tab"] in c.idx.by_tab:
            aw[r['tab']].append(r)
    def mark(rr, status, message, level=INFO, code='', value=''):
        for r in rr:
            r['absence_status'] = status
            r['absence_result'] = code
            r['absence_tabel'] = value
            r['absence_note'] = message
            c.issue(level, 'Контроль неявки: ' + status, message, r)
    for r in rows:
        # Неявка сама по себе не доказывает необходимость завести карточку аутстаффера.
        for it in r.get('issues', []):
            if it['type'] == 'Аутстафф: нет в 1С':
                it['type'] = 'Неявка: человек отсутствует в базе'
                it['hint'] = 'Проверить ФИО, организацию и карточку; не заводить только по неявке'
        p = r.get('person')
        org = r.get('org') or (p.org if p else '')
        if c.d.is_contractor(org) or 'кндр' in norm.low(org):
            mark([r], 'Исключённая организация', 'Подряд / горячая аренда / КНДР — не загружаем')
        elif not _valid(r):
            mark([r], 'Уточнить личность', 'Нет однозначного действующего работника — не загружаем', ERR)
        elif c.d.is_office(p.graph) or is_excluded_op(p.op, c.d):
            mark([r], 'Отдельный учёт', 'Офисный график или исключённое ОП — действующее исключение')
        else:
            by[r['tab']].append(r)
    for t, rr in by.items():
        p = rr[0]['person']
        vv, differ = tabel_day(c, t)
        value = str(vv or '')
        daily_rows = [r for r in rr if daily(r['code'])]
        special = [r for r in rr if not daily(r['code'])]
        if daily_rows:
            submitted.add(t)
        if special:
            mark(special, 'Спецкод', 'Не самостоятельный расчётный вид неявки — проверить отдельно, автоматически не загружаем', WARN, value=value)
        if not daily_rows:
            continue
        rr = daily_rows
        where = '; '.join(_where(r) for r in rr)
        if t in aw:
            sources = '; '.join(_where(r) for r in aw[t])
            # Неизвестный/ошибочный код не считается подтверждённой явкой, но второй код не загружаем.
            valid_work = any(_valid(r) and ((c.d.code_info(r['code']) or {}).get('take') or r.get('k_pm') or (r['code'] == 'ПМ' and not r.get("err"))) for r in aw[t])
            status = 'Приоритет явки / обучения' if valid_work else 'Конфликт с другой строкой'
            mark(rr, status, f'Другие строки: {sources}; неявка: {where}', WARN, value=value)
            for a in aw[t]:
                c.issue(WARN, 'Неявка и явка в первичке', f'Подана неявка: {where}. Существующая строка сохранена; проверить расхождение', a)
            continue
        yp = c.itog.people.get(t) if c.itog else None
        if yp and yp['code'] == 'АУТ':
            mark(rr, 'Уточнить АУТ', 'Вчера АУТ, сегодня подана неявка — не переносить АУТ автоматически; решение персучёта', WARN, value=value)
            continue
        if _is_aut(rr[0]):
            if c.outstaff:
                st, rec = c.outstaff.state(p.fio_n, c.date)
                if st == 'Выезд':
                    c.issue(WARN, 'Аутстафф: выехал — закрыть карточку', 'В первичке неявка, по сверке выехал — проверить закрытие карточки', rr[0])
            mark(rr, 'Уточнить аутстафф', 'Нет подтверждённого собственного графика; проверить сверку и карточку', WARN, value=value)
            continue
        # Не перезаписываем поездку на дату, если подразделение подало неявку.
        if any(e['date'] == c.date and e['event'] in ('Заезд', 'Выезд') for e in road_events(c, p)):
            mark(rr, 'Уточнить дорогу', 'На отчётную дату есть событие дороги и подана неявка — требуется решение персучёта', WARN, value=value)
            continue
        if differ or not vv:
            mark(rr, 'Уточнить табель', 'Разные значения табеля на дату' if differ else 'Нет значения табеля на дату', ERR, value=value)
            continue
        gcode = 'ВМ' if is_num(vv) else norm.code(vv)
        gi = c.d.code_info(gcode) or {}
        input_docs = {r['code'] for r in rr if r['code'] not in CALC}
        if input_docs and input_docs != {gcode}:
            mark(rr, 'Уточнить документ', 'Документальная неявка первички не подтверждена однозначно табелем: ' + where, ERR, value=value)
            continue
        if gcode in DOC or gi.get('conflict'):
            mark(rr, 'Документ в табеле', f'В табеле {gcode}; повторно не загружаем, проверить проведённый документ 1С', INFO, gcode, value)
            continue
        repl = _repl_table(c)
        target = repl.get(gcode) or ('НН' if is_num(vv) or gi.get('to_nn') else gcode)
        if target == 'МВ':
            target = 'МН'
        if target not in {'МН','НН','В'} or not c.d.code_info(target):
            mark(rr, 'Уточнить код табеля', f'Код табеля {gcode} не разрешён для автоматической загрузки неявки', WARN, value=value)
            continue
        # Не заменяем объект предположением при конфликтующих репозиториях.
        repos = set()
        unresolved_repo = False
        for x in rr:
            raw = x.get('repo_raw', '')
            if raw:
                resolved = x.get('repo', '')
                if not norm.MASK_NG.fullmatch(resolved):
                    resolved = guess_repo(c, raw)[0]
                if resolved in c.d.our_repo:
                    repos.add(resolved)
                else:
                    unresolved_repo = True
        if unresolved_repo:
            mark(rr, 'Уточнить объект', 'В первичке указан объект, который не удалось подтвердить: ' + where, ERR, target, value)
            continue
        if len(repos) > 1:
            mark(rr, 'Уточнить объект', 'В первичке разные коды объекта: ' + where, ERR, target, value)
            continue
        r = rr[0]
        repo = next(iter(repos), '') or (previous_repo(c, yp) if yp else '')
        if not repo or repo not in c.d.our_repo:
            mark(rr, 'Уточнить объект', 'Нет подтверждённого кода объекта для загрузки', ERR, target, value)
            continue
        # Неявка 8 ч — существующее правило параметров программы.
        hours = c.d.param('Часы неявки', 8.0)
        if not 0 < hours <= 24:
            mark(rr, 'Уточнить часы', 'Некорректный параметр Часы неявки', ERR, target, value)
            continue
        msg = f'Первичка: {where}; табель {value} → {target}, {hours:g} ч; объект {repo}'
        mark(rr, 'В загрузку' if len(rr)==1 else 'Объединено', msg, WARN if any(x['code'] != target for x in rr) else INFO, target, value)
        r['absence_status'] = 'В загрузку'
        r['absence_loaded'] = True
        # Исходные реквизиты сохраняются для листа контроля.
        r.update(code=target, hours=hours, repo=repo, g_code=gcode, g_hours=norm.hours(vv) if is_num(vv) else None,
                 group=c.d.code_info(target)['group'], submitted_absence=True,
                 repo_status=(c.reg.status.get(repo, '') if c.reg else ''))
        accepted.append(r)
    c.log('Контроль неявок: ' + '; '.join(f'{k}: {v}' for k,v in Counter(r.get('absence_status','') for r in rows).items()))
    return accepted, submitted
