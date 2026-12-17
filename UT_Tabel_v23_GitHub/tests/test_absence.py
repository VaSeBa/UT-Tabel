"""Regression cases for v23; synthetic employees only. python -m unittest discover -s tests -v"""
import datetime as dt
import unittest
from collections import defaultdict
from pathlib import Path
from types import SimpleNamespace

from core import norm, stage1
from core.absence import reconcile
from core.dicts import Dicts
from core.refs import Person, PeopleIndex

D = dt.date(2026, 12, 7)


class AbsenceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.d = Dicts(str(Path(__file__).resolve().parents[1] / 'dicts_default.xlsx'))
        cls.repo = next(k for k in cls.d.our_repo if norm.MASK_NG.fullmatch(k))

    def ctx(self, values=('11',), yesterday='ВМ', org='ГСП-2', office=False):
        c = stage1.Ctx({'date': D, 'passwords': []}, self.d, lambda *a: None, lambda *a: None)
        p = Person(tab='0099-12345', fio='Тестовый Работник Первый', fio_n=norm.fio('Тестовый Работник Первый'),
                   op='ОП Тестовое', dept='Тест', org=org, graph='Пятидневная рабочая неделя' if office else 'Вахтовый график',
                   outstaff=org != 'ГСП-2')
        c.idx = PeopleIndex(None, None)
        c.idx.by_tab[p.tab] = p
        c.idx.by_fio[p.fio_n] = [p]
        c.tabel = SimpleNamespace(day=lambda t, d: list(values))
        c.itog = SimpleNamespace(people={p.tab: {'code': yesterday, 'repo_code': self.repo, 'repo_name': ''}})
        c.staff = [{'tab': p.tab}]
        return c, p

    def row(self, p, code, f='test.xlsx', repo='', hours=None):
        return dict(tab=p.tab, tab_raw=p.tab, fio_n=p.fio_n, fio_raw=p.fio, code=code, hours=hours,
                    hours_raw='' if hours is None else str(hours), repo=repo, repo_raw=repo, org=p.org,
                    op=p.op, file=f, path=f, sheet='Лист', row=5, source='Подразделение')

    def decide(self, c, raw, attendance=()):
        self.assertEqual(stage1.check_codes(c, raw), [])
        for r in attendance:
            stage1.check_people(c, [r])
        accepted, submitted = reconcile(c, list(attendance))
        self.assertTrue(all(r.get('absence_status') for r in raw))
        return accepted, submitted

    def test_scheduled_work_becomes_nn(self):
        c,p=self.ctx(('11',)); a,s=self.decide(c,[self.row(p,'МН')]); self.assertEqual([(r['code'],r['hours']) for r in a],[('НН',8)]);self.assertIn(p.tab,s)

    def test_intershift_becomes_mn(self):
        c,p=self.ctx(('МН',));a,_=self.decide(c,[self.row(p,'НН')]);self.assertEqual(a[0]['code'],'МН')

    def test_weekly_rest_becomes_v(self):
        c,p=self.ctx(('ВВ',));a,_=self.decide(c,[self.row(p,'НН')]);self.assertEqual(a[0]['code'],'В')

    def test_attendance_wins(self):
        c,p=self.ctx();r=self.row(p,'ВМ','work.xlsx',self.repo,11);a,_=self.decide(c,[self.row(p,'МН')],[r]);self.assertEqual(a,[]);self.assertEqual((r['code'],r['hours']),('ВМ',11));self.assertTrue(r['issues'])

    def test_duplicate_absences_resolved_once(self):
        c,p=self.ctx();r=[self.row(p,'МН'),self.row(p,'НН','other.xlsx')];a,_=self.decide(c,r);self.assertEqual(len(a),1);self.assertEqual(a[0]['code'],'НН');self.assertEqual(r[1]['absence_status'],'Объединено')

    def test_document_on_tabel_not_reloaded(self):
        c,p=self.ctx(('ОТ',));r=self.row(p,'МН');a,s=self.decide(c,[r]);self.assertEqual(a,[]);self.assertEqual(r['absence_status'],'Документ в табеле');self.assertIn(p.tab,s)

    def test_document_not_confirmed(self):
        c,p=self.ctx();r=self.row(p,'Б');a,s=self.decide(c,[r]);self.assertEqual(a,[]);self.assertEqual(r['absence_status'],'Уточнить документ');self.assertIn(p.tab,s)

    def test_missing_tabel(self):
        c,p=self.ctx(('',));r=self.row(p,'МН');a,_=self.decide(c,[r]);self.assertEqual(a,[]);self.assertEqual(r['absence_status'],'Уточнить табель')

    def test_conflicting_tabel(self):
        c,p=self.ctx(('11','МН'));r=self.row(p,'НН');a,_=self.decide(c,[r]);self.assertEqual(a,[]);self.assertEqual(r['absence_status'],'Уточнить табель')

    def test_aut_yesterday_not_overwritten(self):
        c,p=self.ctx(yesterday='АУТ');r=self.row(p,'МН');a,s=self.decide(c,[r]);self.assertEqual(a,[]);self.assertEqual(r['absence_status'],'Уточнить АУТ');self.assertIn(p.tab,s)

    def test_outstaff_not_guessed(self):
        c,p=self.ctx(org='Тестовый подрядчик');r=self.row(p,'МН');a,_=self.decide(c,[r]);self.assertEqual(a,[]);self.assertEqual(r['absence_status'],'Уточнить аутстафф')

    def test_conflicting_repo(self):
        c,p=self.ctx();other=next(k for k in self.d.our_repo if k!=self.repo and norm.MASK_NG.fullmatch(k));r=[self.row(p,'МН',repo=self.repo),self.row(p,'НН','other.xlsx',repo=other)];a,_=self.decide(c,r);self.assertEqual(a,[]);self.assertTrue(all(x['absence_status']=='Уточнить объект' for x in r))

    def test_bad_identity(self):
        c,p=self.ctx();r=self.row(p,'МН');r['fio_raw']='Другой Тестовый Работник';r['fio_n']=norm.fio(r['fio_raw']);a,s=self.decide(c,[r]);self.assertEqual(a,[]);self.assertNotIn(p.tab,s)

    def test_extra_hours_not_daily_status(self):
        # Choose an actual non-take special code in the current dictionary.
        c,p=self.ctx();r=self.row(p,'С');a,s=self.decide(c,[r]);self.assertEqual(a,[]);self.assertNotIn(p.tab,s);self.assertEqual(r['absence_status'],'Спецкод')

if __name__ == '__main__':
    unittest.main()
