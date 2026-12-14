import json
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import load_workbook

from ou_processor.dadata import DaDataError
from ou_processor.full_run import aggregate, save
from ou_processor.geography import extract_geography
from ou_processor.letters import genitive_official_name
from ou_processor.manual_review import confirmed_for, load_store, manual_key, review_rows, save_store
from ou_processor.pipeline import process
from ou_processor.resolution import resolve_source
from ou_processor.school_identity import school_id
from ou_processor.workflow import search


CONFIG = json.loads((Path(__file__).resolve().parents[1] / 'config.json').read_text(encoding='utf-8'))
NAME = 'Муниципальное бюджетное общеобразовательное учреждение «Школа № 1515»'
ADDRESS = '119019, г. Москва, ул. Примерная, д. 1'


def school(**changes):
    return dict(candidate_name=NAME, postal_code='119019', address=ADDRESS, region='Москва',
                legal_status='Действующее', branch_type='MAIN', source='Реестр лицензий') | changes


def students():
    result = process([
        dict(record_id=str(index), name=NAME, school_address_raw=ADDRESS, region_raw='Москва',
             education='Среднее общее', year=year, formula_fields=[], personal_file_number=str(index),
             student_name=f'Ученик {index}')
        for index, year in enumerate(('2026', '1996'), 1)
    ], CONFIG, by_name=True)
    result.update(sources=[], created_at_utc='2026-11-30T10:00:00+00:00')
    return result


class AnalystFeedbackTests(unittest.TestCase):
    def test_explicit_city_in_address_and_genitive_keep_named_parts(self):
        geo = extract_geography({'school_address_raw': '143000, г. Голицыно, ул. Примерная, д. 5'}, CONFIG)
        self.assertEqual(geo['city'].casefold(), 'голицыно')
        name = 'Муниципальное бюджетное общеобразовательное учреждение Хотьковская средняя школа № 1'
        self.assertEqual(genitive_official_name(name),
                         ('Муниципального бюджетного общеобразовательного учреждения Хотьковской средней школы № 1', True))

    def test_inn_cannot_merge_campuses_and_mismatches_cannot_be_confirmed(self):
        self.assertEqual(school_id(school(candidate_inn='123')), school_id(school(candidate_inn='456')))
        self.assertNotEqual(school_id(school()), school_id(school(address='г. Москва, ул. Другая, д. 5')))
        result = students()
        kindergarten = school(candidate_name='Муниципальный детский сад № 1515')
        another_number = school(candidate_name=NAME.replace('1515', '1516'))
        another_city = school(address='г. Тула, ул. Примерная, д. 1', region='Тульская область')
        resolve_source(result, 'registry',
                       lambda *_: ([school(candidate_inn='123'), kindergarten, another_number, another_city], False),
                       CONFIG)
        pending = review_rows(result)
        self.assertEqual(len(pending), 1)
        self.assertEqual([option['candidate_name'] for option in pending[0]['options']], [NAME])
        self.assertNotIn('candidate_inn', pending[0]['options'][0])
        self.assertFalse(any('детский сад' in row['candidate_name'] for row in result['resolution']['candidates']))
        aggregate(result)
        self.assertNotIn('1516', result['review'][0]['top_candidates'])
        self.assertNotIn('Тула', result['review'][0]['top_candidates'])

    def test_pending_only_search_and_letter_link(self):
        result = students()
        resolve_source(result, 'registry', lambda *_: ([school()], False), CONFIG)
        confirmed = next(group for group in result['resolution']['groups'] if group['selected'])
        pending = next(group for group in result['resolution']['groups'] if not group['selected'])
        requests = []

        def dadata(record, group_id):
            requests.append(group_id)
            return [school(source='DaData')], False

        resolve_source(result, 'dadata', dadata, CONFIG, pending_only=True)
        self.assertEqual(requests, [pending['group_id']])
        self.assertEqual(next(group for group in result['resolution']['groups'] if group['selected']), confirmed)
        aggregate(result)
        with TemporaryDirectory() as directory:
            save(result, directory)
            self.assertFalse((Path(directory) / 'filled_sources').exists())
            book = load_workbook(Path(directory) / 'schools.xlsx')
            try:
                sheet = book['Письма']
                letter = next(row for row in sheet.iter_rows(min_row=2) if row[-1].hyperlink)
                link = letter[-1].hyperlink
                self.assertIsNone(link.target)
                self.assertEqual(link.location, "'Ручная проверка'!A2")
                self.assertEqual(letter[-1].value, pending['group_id'])
                self.assertEqual(result['letters_review'][0]['status'], 'Проверить')
                self.assertEqual(sum(bool(row['found_official_name']) for row in result['records']), 1)
            finally:
                book.close()

    def test_dadata_limit_preserves_last_candidates_and_confirmed_group(self):
        calculated = students()
        resolve_source(calculated, 'registry', lambda *_: ([school()], False), CONFIG)
        confirmed = next(group for group in calculated['resolution']['groups'] if group['selected'])
        pending = next(group for group in calculated['resolution']['groups'] if not group['selected'])
        confirmed_before = deepcopy(confirmed)
        alternatives = [
            school(source='DaData'),
            school(source='DaData', address='119019, г. Москва, ул. Примерная, д. 2'),
        ]
        resolve_source(calculated, 'dadata', lambda *_: (alternatives, False), CONFIG, pending_only=True)
        candidates_before = [candidate for candidate in calculated['resolution']['candidates']
                             if candidate['group_id'] == pending['group_id'] and candidate['source'] == 'DaData']
        self.assertEqual(len(candidates_before), 2)

        class LimitedClient:
            def __init__(self):
                self.calls = 0

            def suggest(self, query):
                self.calls += 1
                if self.calls > 1:
                    raise DaDataError('ЛИМИТ_ЗАПРОСОВ')
                return [{'value': NAME, 'data': {
                    'inn': '1111111111', 'name': {'full_with_opf': NAME},
                    'state': {'status': 'ACTIVE'}, 'branch_type': 'MAIN',
                    'address': {'unrestricted_value': ADDRESS, 'data': {
                        'postal_code': '119019', 'region_with_type': 'г Москва',
                        'city_with_type': 'г Москва'}}}}]

        with TemporaryDirectory() as directory:
            search(calculated, 'unused', CONFIG, source='dadata', licenses_path=directory,
                   cache=Path(directory) / 'cache.json', client=LimitedClient(), pending_only=True)

        groups = {group['group_id']: group for group in calculated['resolution']['groups']}
        self.assertEqual(groups[confirmed['group_id']], confirmed_before)
        preserved = [candidate for candidate in calculated['resolution']['candidates']
                     if candidate['group_id'] == pending['group_id'] and candidate['source'] == 'DaData']
        self.assertEqual(preserved, candidates_before)
        failed = groups[pending['group_id']]
        self.assertEqual(failed['processing_source'], 'DaData')
        self.assertEqual(failed['processing_error'], 'ЛИМИТ_ЗАПРОСОВ')
        self.assertTrue(failed['unprocessed_rows'])
        self.assertNotEqual(failed['status'], 'НЕ_НАЙДЕНО')

        resolve_source(calculated, 'dadata', lambda *_: (alternatives, False), CONFIG, pending_only=True)
        retried = next(group for group in calculated['resolution']['groups']
                       if group['group_id'] == pending['group_id'])
        self.assertNotIn('processing_error', retried)
        self.assertEqual(len([candidate for candidate in calculated['resolution']['candidates']
                              if candidate['group_id'] == pending['group_id']
                              and candidate['source'] == 'DaData']), 2)

    def test_old_manual_choice_with_conflicting_city_is_not_reused(self):
        record = students()['records'][0]
        candidate = school(reasons=['CITY_НЕ_СОВПАЛ'])
        candidate['school_id'] = school_id(candidate)
        entry = {'school_id': candidate['school_id'], 'candidate': candidate, 'comment': '',
                 'reviewed_at': '2026-11-30T10:00:00+00:00'}
        with TemporaryDirectory() as directory:
            path = Path(directory) / 'choices.json'
            save_store(path, {manual_key(record, by_name=True): entry})
            entries = load_store(path)
        self.assertIsNone(confirmed_for([record], entries, by_name=True))
