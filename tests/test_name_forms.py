"""Приёмочные сценарии задачи №26 на синтетических загрузках."""

from contextlib import redirect_stdout
from io import BytesIO, StringIO
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from ou_processor.full_run import main
from ou_processor.letters import _prepare_one
from ou_processor.manual_review import load_result, manual_key, save_store
from ou_processor.resolution import LicenseSearch
from ou_processor.school_identity import school_id
from ou_processor.web import Application, UserError


OFFICIAL = 'Муниципальное учреждение «Школа № 15 „Царицыно“»'
GENITIVE = 'Муниципального учреждения «Школа № 15 „Царицыно“»'
UPPER = OFFICIAL.upper()
ADDRESS = '119019, г. Москва, ул. Примерная, д. 1'


def school(name, **changes):
    return dict(candidate_name=name, postal_code='119019', address=ADDRESS,
                region='Москва', legal_status='Действующее', source='Реестр лицензий',
                license_status='Действующая', certificate_id='Л035-01234-77/00000123',
                education_levels=['Среднее общее образование']) | changes


def workbook(name):
    book = Workbook()
    book.active.append(['Образовательное учреждение', 'Вид образования', 'ФИО',
                        'Номер личного дела', 'Регион', 'Город'])
    book.active.append([name, 'Среднее общее', 'Иванов Иван', '0001', 'Москва', 'Москва'])
    stream = BytesIO()
    book.save(stream)
    return stream.getvalue()


def report_row(sheet):
    rows = sheet.values
    return dict(zip(next(rows), next(rows)))


class NameFormTests(unittest.TestCase):
    def run_upload(self, app, job_id, name, candidate):
        class Registry:
            metadata = {}
            current_name = LicenseSearch.current_name

            def __init__(self, *_args, **_kwargs):
                self.connection = sqlite3.connect(':memory:')
                self.connection.execute('CREATE TABLE licenses (license_number, full_name, address, status)')
                self.connection.execute('INSERT INTO licenses VALUES (?, ?, ?, ?)',
                                        (candidate['certificate_id'], candidate['candidate_name'],
                                         candidate['address'], candidate['license_status']))
                self.names_by_certificate = {}

            def search(self, _record):
                return [candidate], False

        app.jobs[job_id] = {'status': 'running'}
        with patch('ou_processor.workflow.LicenseSearch', Registry):
            app.run(job_id, [('test.xlsx', workbook(name))])
        job = app.snapshot(job_id)
        self.assertEqual(job['status'], 'done', job.get('error'))
        return job, app.storage / job_id / 'result'

    def test_confirm_then_reupload_and_reopen_from_cli(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            args = root / 'runs', root / 'registry', root / 'cache.json'
            app = Application(*args)
            first, folder = self.run_upload(app, 'first', UPPER, school(UPPER))
            pending, = first['form_review']
            self.assertIn('Регистр', pending['form_checks'])
            self.assertIn('кавычки', pending['form_checks'])
            self.assertTrue(pending['suggested_genitive_name'])
            self.assertEqual(load_result(folder / 'result.json')['letters_ready'], [])

            confirmation = dict(school_id=pending['school_id'], name_version=pending['name_version'],
                                official_name=OFFICIAL, genitive_name=GENITIVE)
            with self.assertRaisesRegex(UserError, 'изменилось'):
                app.confirm_form('first', {**confirmation, 'name_version': 'outdated'})
            with self.assertRaisesRegex(UserError, 'парность'):
                app.confirm_form('first', {**confirmation, 'genitive_name': 'Учреждения «Школа'})
            self.assertFalse(app.forms_store.exists())
            self.assertFalse(app.confirm_form('first', confirmation)['job']['form_review'])

            # Результат первой обработки не нужен для повторного применения решения.
            (folder / 'result.json').unlink()
            reopened = Application(*args)
            repeated, folder = self.run_upload(reopened, 'repeated', UPPER, school(UPPER))
            self.assertFalse(repeated['form_review'])
            card, = repeated['preview']
            self.assertEqual((card['school_name'], card['genitive_name']), (OFFICIAL, GENITIVE))
            report = load_workbook(folder / 'schools.xlsx', read_only=True)
            try:
                letter = report_row(report['Письма'])
                details = report_row(report['Исходные записи'])
                self.assertEqual(letter['Официальное название'], OFFICIAL)
                self.assertEqual(letter['Название в родительном падеже'], GENITIVE)
                self.assertEqual(letter['Готовность'], 'Готово к печати')
                self.assertEqual(details['Найденное полное название в именительном падеже'], OFFICIAL)
                self.assertEqual(details['Найденное полное название в родительном падеже'], GENITIVE)
            finally:
                report.close()

            # Подтверждение из CLI замещает прежнее решение для этой версии и доступно UI.
            cli_official = 'Муниципальное учреждение «Школа № 15 „ЦАРИЦЫНО“»'
            cli_genitive = 'Муниципального учреждения «Школа № 15 „ЦАРИЦЫНО“»'
            with redirect_stdout(StringIO()):
                status = main(['--result', str(folder / 'result.json'), '--output', str(root / 'cli'),
                               '--decisions-store', str(app.decisions_store), '--confirm-form',
                               pending['school_id'], cli_official, cli_genitive])
            self.assertEqual(status, 0)
            last, _ = self.run_upload(reopened, 'last', UPPER, school(UPPER))
            self.assertEqual(last['preview'][0]['genitive_name'], cli_genitive)

    def test_changed_name_requires_review_even_when_declension_is_recognized(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            app = Application(root / 'runs', root / 'registry', root / 'cache.json')
            job, _ = self.run_upload(app, 'original', UPPER, school(UPPER))
            pending, = job['form_review']
            app.confirm_form('original', dict(school_id=pending['school_id'], name_version=pending['name_version'],
                                              official_name=OFFICIAL, genitive_name=GENITIVE))

            plain = 'Муниципальное учреждение «Школа № 15 „Царицыно“»'
            renamed = 'Муниципальное учреждение «Школа № 15 имени И. А. Лихачёва»'
            self.assertEqual(school_id(school(plain)), school_id(school(UPPER)))
            self.assertNotEqual(school_id(school(renamed)), school_id(school(UPPER)))
            for index, name in enumerate((plain, renamed)):
                with self.subTest(name=name):
                    job, folder = self.run_upload(app, f'renamed-{index}', name, school(name))
                    pending, = job['form_review']
                    self.assertIn('Официальное название изменилось', pending['form_checks'])
                    self.assertEqual(load_result(folder / 'result.json')['letters_ready'], [])

            other = school(UPPER, address='119019, г. Москва, ул. Другая, д. 4')
            job, _ = self.run_upload(app, 'other-school', UPPER, other)
            self.assertTrue(job['form_review'])
            self.assertNotIn('изменилось', job['form_review'][0]['form_checks'])

    def test_saved_recipient_choice_uses_the_current_registry_name(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            app = Application(root / 'runs', root / 'registry', root / 'cache.json')
            job, folder = self.run_upload(app, 'original', UPPER, school(UPPER))
            pending, = job['form_review']
            app.confirm_form('original', dict(school_id=pending['school_id'], name_version=pending['name_version'],
                                              official_name=OFFICIAL, genitive_name=GENITIVE))
            result = load_result(folder / 'result.json')
            selected = result['resolution']['groups'][0]['selected']
            entry = dict(school_id=selected['school_id'], candidate=selected,
                         comment='Подтверждена площадка', reviewed_at='2026-12-01')
            save_store(app.decisions_store, {manual_key(result['records'][0], by_name=True): entry})

            renamed = 'Муниципальное учреждение «Школа № 15 имени И. А. Лихачёва»'
            job, folder = self.run_upload(app, 'renamed', UPPER, school(renamed))
            self.assertEqual(job['summary']['verified'], 1)
            pending, = job['form_review']
            self.assertEqual(pending['official_name'], renamed)
            self.assertIn('Официальное название изменилось', pending['form_checks'])
            self.assertEqual(load_result(folder / 'result.json')['letters_ready'], [])

    def test_examples_and_print_readiness(self):
        students = [{'student': 'Иванов Иван', 'file': '0001', 'record_ids': '1'}]
        cases = [
            ('Школа №15', 'Школы № 15'),
            ('Хотьковская средняя школа №1', 'Хотьковской средней школы № 1'),
            ('Щелковский колледж', 'Щелковского колледжа'),
            ('Колледж имени И. А. Лихачёва', 'Колледжа имени И. А. Лихачёва'),
            ('Колледж им. И. А. Лихачёва', 'Колледжа имени И. А. Лихачёва'),
            ('МБОУ «Школа №15»', 'Муниципального бюджетного общеобразовательного учреждения «Школа № 15»'),
        ]
        for name, expected in cases:
            with self.subTest(name=name):
                row = _prepare_one('OU-example', [{'selected': school(name)}], students, by_name=True)
                self.assertEqual(row['genitive_name'], expected)
                self.assertEqual(row['status'], 'Готово к печати')

        for name in ('Хорошая школа №15', 'ГБПОУ МО «Щелковский колледж»'):
            with self.subTest(name=name):
                row = _prepare_one('OU-example', [{'selected': school(name)}], students, by_name=True)
                self.assertTrue(row['suggested_genitive_name'])
                self.assertEqual(row['genitive_name'], '')
                self.assertEqual(row['letter_fragment'], '')
                self.assertEqual(row['status'], 'Проверить')

        for address, index in (('', '119019'), ('г. Москва, ул. Примерная, д. 1', '')):
            candidate = school(UPPER, address=address, postal_code=index)
            row = _prepare_one('OU-example', [{'selected': candidate}], students, by_name=True,
                               confirmed_forms=dict(official_name=OFFICIAL, genitive_name=GENITIVE))
            self.assertEqual(row['genitive_name'], GENITIVE)
            self.assertEqual(row['status'], 'Проверить')