"""ТЗ v3 §6: остаток считается по исходным строкам, а не по группам."""
from copy import deepcopy
from http.client import HTTPConnection
from http.server import ThreadingHTTPServer
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import threading
import unittest

from openpyxl import load_workbook

from ou_processor.full_run import aggregate, save
from ou_processor.letter_links import pending_letter_links, apply_letter_link
from ou_processor.manual_review import ManualReviewError, load_result
from ou_processor.school_identity import school_id
from ou_processor.web import Application, Handler


SCHOOL = 'Муниципальное бюджетное общеобразовательное учреждение «Школа № 15»'
COLLEGE = ('Государственное бюджетное профессиональное образовательное учреждение города Москвы '
           'полиграфический колледж имени Ивана Федорова с отделением профессиональной подготовки')


def fixture(name=SCHOOL, pending=2, before=1, source_name=None, city='Москва'):
    candidate = dict(candidate_name=name, address=f'119019, г. {city}, ул. Примерная, д. 1',
                     postal_code='119019', region='Москва', city=city, legal_status='Действующее',
                     branch_type='MAIN', source='Реестр лицензий', source_url='https://example.test/registry',
                     certificate_id='test-license', score=95, eligible=True, reasons=[])
    candidate['school_id'] = school_id(candidate)
    records, groups, candidates, bases = [], [], [], []
    for gid, size, selected in [('g0', before, True), ('g1', pending, False)]:
        ids = []
        for _ in range(size):
            rid = f'r{len(records)}'; ids.append(rid)
            records.append(dict(record_id=rid, group_id=gid, name=name if selected else source_name or name,
                region='Москва', city=city, year='2026', flags=[] if selected or not source_name else ['ПОДОЗРЕНИЕ_НА_ОБРЕЗКУ'],
                education_kind='среднее профессиональное' if 'колледж' in name else 'среднее общее',
                school_address_raw=candidate['address'], student_name='Иванов Иван',
                personal_file_number=f'00{len(records):03}', source_file='Контроль.xlsx', source_sheet='Поступившие',
                source_row=len(records)+2))
        c = dict(deepcopy(candidate), group_id=gid)
        groups.append(dict(group_id=gid, record_ids=ids, source_name=records[-1]['name'], selected=c if selected else None,
            status='АВТО' if selected else 'ВРУЧНАЯ', registry_used=False, registry_truncated=False, candidate_count=1))
        candidates.append(c)
        bases.append(dict(group_id=gid, record_ids=ids[:], name=records[-1]['name'], row_count=size))
    return dict(identity='school', created_at_utc='2026-12-14T10:00:00Z', sources=[], records=records, groups=bases,
        summary=dict(selected_rows=len(records), selection_review_rows=0),
        resolution=dict(groups=groups, candidates=candidates, requests=[], actual_requests=0, registry={}, license={}))


class LetterLinkTests(unittest.TestCase):
    def test_appendix_scenarios_find_plausible_rows_without_including_them(self):
        cases = [
            (362, COLLEGE, COLLEGE[:150], 1, 22, 'Москва'),
            (805, 'Муниципальная гимназия Павловского Посада', None, 1, 2, 'Павловский Посад'),
            (381, 'Государственное профессиональное учреждение «Щелковский колледж»', None, 1, 1, 'Долгое Ледово'),
            (903, 'Государственное профессиональное учреждение «Владимирский политехнический колледж»', None, 6, 1, 'Владимир'),
            (938, 'Государственное профессиональное учреждение «Колледж имени И. А. Лихачёва»',
                  'Государственное профессиональное учреждение «Коледж имени И. А. Лихач', 6, 1, 'Москва'),
            (1150, 'Муниципальное общеобразовательное учреждение Хотьковская средняя школа № 1',
                   'МОУ Хотьковская СОШ №1', 1, 1, 'Хотьково'),
        ]
        for number, name, source, before, pending, city in cases:
            with self.subTest(letter=number):
                result = fixture(name, pending, before, source, city)
                if number == 805:
                    result['resolution']['candidates'] = []  # Кандидат пропал из повторной выдачи.
                if number == 381:
                    recipient = deepcopy(result['resolution']['groups'][0]['selected'])
                    recipient.update(address='141100, г. Щелково, ул. Примерная, д. 5', city='Щелково')
                    recipient['school_id'] = school_id(recipient)
                    for candidate in result['resolution']['candidates']:
                        candidate['postal_recipient'] = recipient
                    result['resolution']['groups'][0]['selected']['postal_recipient'] = recipient
                links = pending_letter_links(result)
                code, rows = next(iter(links.items()))
                self.assertEqual(len(rows), pending)
                self.assertTrue(all(row['reason'] for row in rows))
                for rid in [row['record_id'] for row in rows]:
                    result, _ = apply_letter_link(result, {}, rid, code, 'confirmed', 'Карточка и адресат проверены')
                aggregate(result)
                with TemporaryDirectory() as tmp:
                    save(result, tmp)
                letter = next(row for row in result['letters_ready'] + result['letters_review'] if row['school_id'] == code)
                self.assertEqual(letter['student_count'], before + pending)

    def test_163_historical_name_requires_evidence_and_period(self):
        result = fixture(SCHOOL.replace('15', '1515'), pending=1)
        result['records'][1]['name'] = 'Гимназия №1515'
        self.assertFalse(pending_letter_links(result))
        result['records'][0]['name'] = 'Гимназия №1515'
        result['resolution']['groups'][0].update(manual_decision=True,
            manual_evidence={'basis':'Приказ о переименовании', 'historical_period':['2020','2026']})
        links = pending_letter_links(result)
        code, rows = next(iter(links.items()))
        self.assertEqual(len(rows), 1)
        changed, _ = apply_letter_link(result, {}, 'r1', code, 'confirmed', 'Проверен приказ о переименовании')
        self.assertEqual(changed['resolution']['groups'][1]['status'], 'ПРОВЕРЕНО')
        result['records'][1]['year'] = '1996'
        self.assertFalse(pending_letter_links(result))

    def test_569_number_12_is_not_assumed_to_be_lyceum_15(self):
        result = fixture(SCHOOL.replace('Школа', 'Лицей'), pending=1, before=2)
        result['records'][-1]['name'] = 'Средняя общеобразовательная школа №12'
        self.assertFalse(pending_letter_links(result))
        code = result['resolution']['groups'][0]['selected']['school_id']
        with self.assertRaises(ManualReviewError):
            apply_letter_link(result, {}, 'r2', code, 'confirmed', 'Недоказанное предположение')

    def test_362_counts_22_rows_in_one_group_and_23_after_confirmation(self):
        result = fixture(COLLEGE, pending=22, source_name=COLLEGE[:150])
        code = result['resolution']['groups'][0]['selected']['school_id']
        with TemporaryDirectory() as tmp:
            aggregate(result); save(result, tmp)
            letter = next(row for row in result['letters_review'] if row.get('pending_count'))
            self.assertEqual(letter['pending_count'], 22)
            self.assertEqual(letter['pending_groups'], ['g1'])
            self.assertIn('Возможны пропуски — 22', letter['checks'])
            entries = {}
            for rid in [f'r{i}' for i in range(1, 23)]:
                result, entries = apply_letter_link(result, entries, rid, code, 'confirmed', 'Карточка и площадка проверены')
                self.assertEqual(sum(rid in g['record_ids'] for g in result['resolution']['groups']), 1)
            aggregate(result); save(result, tmp)
            letters = [r for r in result['letters_ready'] + result['letters_review'] if r.get('school_id') == code]
            self.assertEqual(len(letters), 1)
            self.assertEqual(letters[0]['student_count'], 23)
            self.assertEqual(len(set(letters[0]['source_record_ids'].splitlines())), 23)
            self.assertFalse(letters[0].get('pending_count'))
            self.assertEqual(pending_letter_links(load_result(Path(tmp) / 'result.json')), {})
            with self.assertRaises(ManualReviewError):
                apply_letter_link(result, entries, 'r1', code, 'confirmed', 'Повтор')

    def test_partial_choice_preserves_other_rows_and_group_membership(self):
        result = fixture(pending=3)
        code = result['resolution']['groups'][0]['selected']['school_id']
        changed, entries = apply_letter_link(result, {}, 'r1', code, 'confirmed', 'Проверены реквизиты')
        self.assertEqual([r['record_id'] for r in pending_letter_links(changed)[code]], ['r2', 'r3'])
        self.assertFalse(any(not key.startswith('card:') for key in entries))
        for collection in (changed['groups'], changed['resolution']['groups']):
            self.assertEqual(sorted(rid for g in collection for rid in g['record_ids']), ['r0', 'r1', 'r2', 'r3'])
        self.assertIsNone(result['resolution']['groups'][1]['selected'])

    def test_competing_recipients_rejection_is_scoped_and_durable(self):
        result = fixture(pending=2)
        c = dict(result['resolution']['groups'][0]['selected'], address='119019, г. Москва, ул. Другая, д. 2')
        c['school_id'] = school_id(c)
        other = deepcopy(result['resolution']['groups'][0]); other.update(group_id='g2', record_ids=['r3'], selected=c)
        record = dict(result['records'][0], record_id='r3', group_id='g2')
        result['records'].append(record); result['resolution']['groups'].append(other)
        first = result['resolution']['groups'][0]['selected']['school_id']
        self.assertEqual(set(pending_letter_links(result)), {first, c['school_id']})
        with self.assertRaises(ManualReviewError):
            apply_letter_link(result, {}, 'r1', first, 'rejected', ' ')
        rejected, _ = apply_letter_link(result, {}, 'r1', first, 'rejected', 'Это другая площадка')
        self.assertEqual([r['record_id'] for r in pending_letter_links(rejected)[first]], ['r2'])
        self.assertEqual(len(pending_letter_links(rejected)[c['school_id']]), 2)
        with TemporaryDirectory() as tmp:
            aggregate(rejected); save(rejected, tmp)
            restored = load_result(Path(tmp) / 'result.json')
            self.assertEqual(pending_letter_links(restored), pending_letter_links(rejected))
            journal = json.loads((Path(tmp) / 'processing_log.json').read_text())
            self.assertEqual(journal['letter_link_decisions'][0]['basis'], 'Это другая площадка')
        confirmed, _ = apply_letter_link(rejected, {}, 'r1', c['school_id'], 'confirmed', 'Выбрана вторая площадка')
        self.assertTrue(all('r1' not in [r['record_id'] for r in links] for links in pending_letter_links(confirmed).values()))

    def test_number_city_type_and_expired_candidate_do_not_make_links(self):
        for field, value in [('name', SCHOOL.replace('15', '1515')), ('city', 'Тула'),
                             ('name', 'Муниципальный детский сад № 15')]:
            with self.subTest(field=field, value=value):
                result = fixture(pending=1); result['records'][1][field] = value
                self.assertFalse(pending_letter_links(result))
        result = fixture(pending=1)
        for c in result['resolution']['candidates']:
            c['legal_status'] = 'LIQUIDATED'
        result['resolution']['groups'][0]['selected']['legal_status'] = 'LIQUIDATED'
        self.assertFalse(pending_letter_links(result))

    def test_full_numbers_with_or_without_number_sign_remain_distinct(self):
        for left, right in [('Школа 15', 'Школа 1515'), ('Школа №15/1', 'Школа №15-1'),
                            ('Школа №15А', 'Школа №15Б')]:
            with self.subTest(left=left, right=right):
                result = fixture(right, pending=1)
                result['records'][1]['name'] = left
                self.assertFalse(pending_letter_links(result))

    def test_several_sites_of_same_recipient_require_explicit_site_choice(self):
        result = fixture(pending=1)
        recipient = result['resolution']['groups'][0]['selected']
        code = recipient['school_id']
        site = dict(deepcopy(recipient), address='119019, г. Москва, ул. Другая, д. 2', group_id='g1')
        site['school_id'] = school_id(site)
        site['postal_recipient'] = deepcopy(recipient)
        result['resolution']['candidates'].append(site)
        row = pending_letter_links(result)[code][0]
        self.assertEqual(len(row['options']), 2)
        with self.assertRaises(ManualReviewError):
            apply_letter_link(result, {}, 'r1', code, 'confirmed', 'Выбран только получатель')
        updated, _ = apply_letter_link(result, {}, 'r1', code, 'confirmed',
                                       'Площадка и общий адресат проверены', site['school_id'])
        self.assertEqual(updated['resolution']['groups'][1]['selected']['school_id'], site['school_id'])

    def test_excel_each_link_reaches_its_source_row_and_preserves_leading_zero(self):
        result = fixture(pending=2); aggregate(result)
        with TemporaryDirectory() as tmp:
            save(result, tmp)
            w = load_workbook(Path(tmp) / 'schools.xlsx')
            try:
                links = w['Связи писем']
                self.assertEqual(links.max_row, 3)
                self.assertEqual(links['A2'].hyperlink.location, "'Исходные записи'!A3")
                self.assertEqual(links['A3'].hyperlink.location, "'Исходные записи'!A4")
                h = {cell.value: cell.column for cell in w['Письма'][1]}
                self.assertEqual(w['Письма'].cell(2, h['Возможны пропуски — исходных строк']).value, 2)
                self.assertEqual(w['Письма'].cell(2, h['Строки с возможными пропусками']).hyperlink.location, "'Связи писем'!A2")
                h = {cell.value: cell.column for cell in w['Исходные записи'][1]}
                self.assertEqual(w['Исходные записи'].cell(3, h['Номер личного дела']).value, '00001')
            finally:
                w.close()

    def test_http_reject_then_restore_job_and_confirm_another_row(self):
        with TemporaryDirectory() as tmp:
            root=Path(tmp); job='a'*32; result=fixture(pending=2); aggregate(result)
            app=Application(root/'runs', root/'registry', root/'cache', decisions_store=root/'store.json')
            save(result, app.storage/job/'result'); app.snapshot(job)
            code=result['resolution']['groups'][0]['selected']['school_id']
            server=ThreadingHTTPServer(('127.0.0.1',0),Handler); server.app=app
            thread=threading.Thread(target=server.serve_forever,daemon=True); thread.start()
            try:
                def post(rid, action, csrf=True):
                    conn=HTTPConnection(*server.server_address)
                    headers={'Content-Type':'application/json'}
                    if csrf: headers['X-CSRF-Token']=app.csrf
                    conn.request('POST',f'/api/jobs/{job}/letter-link',json.dumps(dict(record_id=rid,
                        recipient_code=code,action=action,basis='Проверены исходные документы')),headers)
                    response=conn.getresponse(); value=json.loads(response.read()); conn.close()
                    return response.status,value
                self.assertEqual(post('r1','rejected',False)[0],403)
                status, body=post('r1','rejected'); self.assertEqual(status,200,body)
                self.assertEqual(body['job']['incomplete_letters'][0]['count'],1)
                self.assertEqual(post('r1','rejected')[0],400)
                status, body=post('r2','confirmed'); self.assertEqual(status,200,body)
                self.assertFalse(body['job']['incomplete_letters'])
                app.jobs.clear()
                self.assertFalse(app.snapshot(job)['incomplete_letters'])
            finally:
                server.shutdown();server.server_close();thread.join()


if __name__ == '__main__':
    unittest.main()
