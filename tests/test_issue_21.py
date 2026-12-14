import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from ou_processor.license_registry import update
from ou_processor.manual_review import review_rows
from ou_processor.pipeline import process
from ou_processor.resolution import LicenseSearch, choose, resolve_source, school_numbers


CONFIG = json.loads((Path(__file__).resolve().parents[1] / 'config.json').read_text(encoding='utf-8'))
ADDRESS = '119019, г. Москва, ул. Примерная, д. 1'


def school(name='Школа № 15/1', **changes):
    return dict(candidate_name=name, region='Москва', city='Москва',
                address=ADDRESS, legal_status='Действующее', source='Реестр лицензий') | changes


def student(name='Школа № 15/1', **changes):
    return dict(record_id='1', name=name, region='Москва', city='Москва', flags=[],
                education='Среднее общее', formula_fields=[], personal_file_number='0001') | changes


class Issue21Tests(unittest.TestCase):
    def test_entire_number_is_required(self):
        self.assertEqual(school_numbers('Школа № 15 / 1А'), ('15/1а',))
        for left, right in [('15/1', '15/2'), ('15', '1515'), ('15А', '15Б'), ('15/1', '15-1')]:
            with self.subTest(left=left, right=right):
                selected, ranked = choose(student(f'Школа № {left}'), [school(f'Школа № {right}')],
                                          CONFIG, by_name=True)
                self.assertIsNone(selected)
                self.assertIn('НОМЕР_НЕ_СОВПАЛ', ranked[0]['reasons'])

    def test_preliminary_groups_do_not_collapse_number_separators(self):
        source = {'region_raw': 'Москва', 'city_raw': 'Москва'}
        result = process([student(**source), student('Школа № 15-1', record_id='2', **source)],
                         CONFIG, by_name=True)
        self.assertEqual(len(result['groups']), 2)

    def test_all_automatic_requirements(self):
        selected, _ = choose(student(), [school('МБОУ «Средняя школа № 15 / 1»')],
                             CONFIG, by_name=True)
        self.assertIsNotNone(selected)
        selected, _ = choose(student('Центр «Примерный»'),
                             [school('Центр «Примерный»', education_levels=['Среднее общее образование'])],
                             CONFIG, by_name=True)
        self.assertIsNotNone(selected)
        for candidate, source, reason in [
            (school(), student(city=''), 'НАСЕЛЁННЫЙ_ПУНКТ_НЕ_ОПРЕДЕЛЁН'),
            (school(), student(region=''), 'РЕГИОН_НЕ_ОПРЕДЕЛЕН'),
            (school(), student(flags=['КОНФЛИКТ_ГОРОДА']), 'ПРОТИВОРЕЧИЕ_В_ИСТОЧНИКЕ'),
            (school(address='г. Тула, ул. Примерная, д. 1'), student(), 'CITY_НЕ_СОВПАЛ'),
            (school(region='Тульская область'), student(), 'REGION_НЕ_СОВПАЛ'),
            (school(legal_status='Не действует'), student(), 'НЕДЕЙСТВУЮЩАЯ_ЗАПИСЬ'),
            (school('Центр «Примерный»'), student('Центр «Примерный»'), 'ТИП_ИЛИ_ПРОГРАММА_НЕ_ПОДТВЕРЖДЕНЫ'),
            (school('Школа № 15/1 имени Пушкина'), student(), 'ВАРИАНТ_НАЗВАНИЯ_НЕ_ПОДТВЕРЖДЁН'),
            (school(address='г. Москва'), student(), 'ПОЧТОВЫЙ_АДРЕСАТ_НЕ_ПОДТВЕРЖДЁН'),
            (school(address='г. Москва, ул. Примерная, д. 1, д. 2'), student(), 'ПОЧТОВЫЙ_АДРЕСАТ_НЕ_ПОДТВЕРЖДЁН'),
        ]:
            with self.subTest(reason=reason):
                selected, ranked = choose(source, [candidate], CONFIG, by_name=True)
                self.assertIsNone(selected)
                self.assertIn(reason, ranked[0]['reasons'])

    def test_two_plausible_recipients_override_score_and_visible_in_review(self):
        result = process([student(region_raw='Москва', city_raw='Москва')], CONFIG, by_name=True)
        upper = school()
        lower = school('Школа № 15/1 имени Пушкина', address=ADDRESS.replace('д. 1', 'д. 2'))
        config = {**CONFIG, 'scoring': {**CONFIG['scoring'], 'weights': {'number_match': 10}}}
        selected, ranked = choose(result['records'][0], [upper, lower], config, by_name=True)
        self.assertIsNone(selected)
        self.assertGreater(ranked[0]['score'] - ranked[1]['score'], 15)
        resolve_source(result, 'registry', lambda *_: ([upper, lower], False), config)
        card = review_rows(result)[0]
        self.assertEqual(card['status'], 'ВРУЧНАЯ')
        self.assertIn('несколько возможных почтовых адресатов', card['reason'])
        self.assertEqual(len(card['options']), 2)

    def test_truncated_registry_keeps_the_reason_after_follow_up(self):
        result = process([student(region_raw='Москва', city_raw='Москва')], CONFIG, by_name=True)
        resolve_source(result, 'registry', lambda *_: ([school()], True), CONFIG)
        resolve_source(result, 'dadata', lambda *_: ([], False), CONFIG, pending_only=True)
        card = review_rows(result)[0]
        self.assertEqual(card['status'], 'ВРУЧНАЯ')
        self.assertIn('неполный список', card['reason'])
        self.assertIsNone(result['resolution']['groups'][0]['selected'])

    def test_sqlite_search_returns_the_compound_number(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / 'licenses.xml'
            source.write_text('<licenses>' + ''.join(
                f'<license><schoolName>Школа № {n}</schoolName><regNum>Л035-{i}</regNum>'
                f'<statusName>Действующая</statusName><lawAddress>{ADDRESS}</lawAddress></license>'
                for i, n in enumerate(('15/1', '15/2', '1515'))) + '</licenses>', encoding='utf-8')
            update(root / 'snapshot', settings={'source_page': '', 'source_file': str(source)})
            index = LicenseSearch(root / 'snapshot', CONFIG, by_name=True)
            try:
                options, truncated = index.search(student())
                self.assertFalse(truncated)
                self.assertEqual(len(options), 2)
                selected, _ = choose(student(), options, CONFIG, by_name=True)
                self.assertEqual(selected['candidate_name'], 'Школа № 15/1')
            finally:
                index.connection.close()
