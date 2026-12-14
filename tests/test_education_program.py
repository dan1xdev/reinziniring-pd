import unittest
import json
from pathlib import Path
from unittest.mock import Mock

from ou_processor.manual_review import review_rows
from ou_processor.pipeline import process
from ou_processor.resolution import resolve_source
from ou_processor.resolution import incompatible_candidate
from ou_processor.manual_review import ManualReviewError, apply_import, template_bytes
from ou_processor.school_identity import school_id
from ou_processor.manual_review import manual_key
from ou_processor.manual_review import apply_choice

from io import BytesIO
from openpyxl import load_workbook


class EducationProgramTests(unittest.TestCase):
    def setUp(self):
        self.record = {
            'name': 'Гимназия № 15',
            'education_kind': 'Среднее общее',
        }

    def test_mixed_institution_with_school_program_is_not_excluded(self):
        candidate = {
            'candidate_name': 'Детский сад — гимназия № 15',
            'education_levels': [
                'Дошкольное образование',
                'Среднее общее образование',
            ],
        }
        self.assertFalse(incompatible_candidate(self.record, candidate))

    def test_school_name_with_only_preschool_program_is_excluded(self):
        candidate = {
            'candidate_name': 'Гимназия № 15',
            'education_levels': ['Дошкольное образование'],
        }
        self.assertTrue(incompatible_candidate(self.record, candidate))

    def test_unknown_level_reaches_manual_review(self):
        config_path = Path(__file__).resolve().parents[1] / 'config.json'
        config = json.loads(config_path.read_text(encoding='utf-8'))
        name = 'Гимназия № 15'
        address = '119019, г. Москва, ул. Примерная, д. 1'
        record = {
            'record_id': 'test-unknown',
            'name': name,
            'education': '',
            'document': '',
            'formula_fields': [],
            'region_raw': 'Москва',
            'school_address_raw': address,
        }
        candidate = {
            'candidate_name': name,
            'education_levels': ['Среднее общее образование'],
            'legal_status': 'Действующее',
            'source': 'Реестр лицензий',
            'address': address,
            'postal_code': '119019',
            'region': 'Москва',
            'branch_type': '',
        }
        search = Mock(return_value=([candidate], False))
        result = process([record], config, by_name=True)
        resolve_source(result, 'registry', search, config)

        search.assert_called_once()
        group, = result['resolution']['groups']
        self.assertIsNone(group['selected'])
        row, = review_rows(result)
        self.assertEqual([c['candidate_name'] for c in row['options']], [name])

    def test_rejected_kindergarten_is_logged_but_not_selectable(self):
        config_path = Path(__file__).resolve().parents[1] / 'config.json'
        config = json.loads(config_path.read_text(encoding='utf-8'))
        address = '119019, г. Москва, ул. Примерная, д. 1'
        record = {
            'record_id': 'test-kindergarten',
            'name': 'Гимназия № 35',
            'education': 'Среднее общее',
            'formula_fields': [],
            'region_raw': 'Москва',
            'school_address_raw': address,
        }
        candidate = {
            'candidate_name': 'Детский сад № 35',
            'education_levels': ['Дошкольное образование'],
            'legal_status': 'Действующее',
            'source': 'Реестр лицензий',
            'address': address,
            'postal_code': '119019',
            'region': 'Москва',
            'branch_type': '',
        }
        result = process([record], config, by_name=True)
        resolve_source(result, 'registry', Mock(return_value=([candidate], False)), config)

        row, = review_rows(result)
        self.assertEqual(row['options'], [])
        excluded = result['resolution'].get('excluded_candidates', [])
        self.assertEqual([c['candidate_name'] for c in excluded], ['Детский сад № 35'])
        self.assertTrue(excluded[0]['reasons'])

        book = load_workbook(BytesIO(template_bytes(result)))
        output = BytesIO()
        try:
            sheet = book.active
            sheet['A2'] = row['group_id']
            sheet['B2'] = row['source_name']
            sheet['C2'] = row['region']
            sheet['D2'] = row['city']
            sheet['E2'] = school_id(candidate)
            sheet['F2'] = 'Попытка выбрать исключённого кандидата'
            sheet['G2'] = row['candidates']
            sheet['H2'] = row['reason']
            sheet['I2'] = row['result_id']
            book.save(output)
        finally:
            book.close()

        with self.assertRaisesRegex(ManualReviewError, 'кандидата из списка этой группы'):
            apply_import(result, output.getvalue(), {})

        saved_decisions = {
            manual_key(result['records'][0], by_name=True): {
                'school_id': school_id(candidate),
                'candidate': {**candidate, 'school_id': school_id(candidate)},
                'comment': 'Старое решение',
                'reviewed_at': '2026-11-23T12:00:00+00:00',
            },
        }
        search = Mock(return_value=([candidate], False))
        resolve_source(result, 'registry', search, config, manual_decisions=saved_decisions)

        search.assert_called_once()
        group, = result['resolution']['groups']
        self.assertIsNone(group['selected'])


    def test_university_college_needs_confirmed_campus_and_recipient(self):
        config_path = Path(__file__).resolve().parents[1] / 'config.json'
        config = json.loads(config_path.read_text(encoding='utf-8'))
        name = 'Колледж № 15 при университете'
        address = '119019, г. Москва, ул. Примерная, д. 1'
        record = {
            'record_id': 'test-university-college',
            'name': name,
            'education': 'Среднее профессиональное',
            'formula_fields': [],
            'region_raw': 'Москва',
            'school_address_raw': address,
        }
        candidate = {
            'candidate_name': name,
            'education_levels': ['Среднее профессиональное образование'],
            'legal_status': 'Действующее',
            'source': 'Реестр лицензий',
            'address': address,
            'postal_code': '119019',
            'region': 'Москва',
            'branch_type': '',
        }
        result = process([record], config, by_name=True)
        resolve_source(result, 'registry', Mock(return_value=([candidate], False)), config)

        option, = result['resolution']['candidates']
        self.assertIn('ПОДРАЗДЕЛЕНИЕ_ВУЗА_ТРЕБУЕТ_ПРОВЕРКИ', option['reasons'])
        self.assertFalse(option['eligible'])
        group, = result['resolution']['groups']
        self.assertIsNone(group['selected'])
        row, = review_rows(result)
        self.assertIn(option['school_id'], [c['school_id'] for c in row['options']])
        with self.assertRaisesRegex(ManualReviewError, 'площадку и почтового адресата'):
            apply_choice(result, {}, row['group_id'], option['school_id'], 'Проверено')

    def test_control_cases_h54_and_h80(self):
        config_path = Path(__file__).resolve().parents[1] / 'config.json'
        config = json.loads(config_path.read_text(encoding='utf-8'))
        address = '119019, г. Москва, ул. Примерная, д. 1'
        school_level = 'Среднее общее образование'
        preschool_level = 'Дошкольное образование'

        def run(name, candidates):
            record = {
                'record_id': 'control-case', 'name': name,
                'education': 'Среднее общее', 'formula_fields': [],
                'region_raw': 'Москва', 'school_address_raw': address,
            }
            found = [
                {'candidate_name': candidate_name, 'education_levels': levels,
                 'address': address, 'region': 'Москва', 'postal_code': '119019',
                 'legal_status': 'Действующее', 'branch_type': '',
                 'source': 'Реестр лицензий'}
                for candidate_name, levels in candidates
            ]
            result = process([record], config, by_name=True)
            resolve_source(result, 'registry', Mock(return_value=(found, False)), config)
            return result['resolution']

        with self.subTest(case='H54'):
            resolution = run('Школа № 19', [
                ('Школа № 19', [school_level]),
                ('Детский сад № 19', [preschool_level]),
            ])
            self.assertEqual([c['candidate_name'] for c in resolution['candidates']], ['Школа № 19'])
            self.assertEqual([c['candidate_name'] for c in resolution['excluded_candidates']],
                             ['Детский сад № 19'])

        mixed = 'Учебно-воспитательный комплекс № 1 «Детский сад — гимназия»'
        with self.subTest(case='H80, no school program'):
            resolution = run('Лицей № 1', [(mixed, [preschool_level])])
            self.assertEqual(resolution['candidates'], [])

        with self.subTest(case='H80, school program but identity unconfirmed'):
            resolution = run('Лицей № 1', [(mixed, [preschool_level, school_level])])
            self.assertEqual([c['candidate_name'] for c in resolution['candidates']], [mixed])
            self.assertIsNone(resolution['groups'][0]['selected'])
