"""Общий сценарий UI/CLI на Python 3.12, синтетические данные, без внешней сети."""

import base64
from contextlib import redirect_stderr, redirect_stdout
from io import BytesIO, StringIO
import json
import os
from pathlib import Path
import sqlite3
import tempfile
import time
import unittest
import zipfile
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from ou_processor.dadata import DaDataError
from ou_processor.full_run import aggregate, main, save
from ou_processor.input import read_records
from ou_processor.license_registry import update as update_licenses
from ou_processor.manual_review import review_rows
from ou_processor.pipeline import process
from ou_processor.resolution import resolve_source
from ou_processor.web import Application, UserError
from ou_processor.workflow import search, write_log


CONFIG = json.loads((Path(__file__).resolve().parents[1] / 'config.json').read_text(encoding='utf-8'))
# Старый резерв проверяется отдельно и включается только явно.
CONFIG['allow_accreditation_fallback'] = True


def upload(name='input.xlsx'):
    book = Workbook()
    book.active.title = 'Первый'
    for sheet in (book.active, book.create_sheet('Рабочий')):
        sheet.append(['Образовательное учреждение', 'Вид образования', 'ФИО', 'Личное дело.Номер'])
        sheet.append(['ГБОУ г. Москвы «Школа № 1»', 'Среднее общее', 'Синтетический Ученик', '0001'])
    stream = BytesIO()
    book.save(stream)
    return {'name': name, 'data': base64.b64encode(stream.getvalue()).decode()}


def result():
    return process([dict(record_id='s:Рабочий:2', source_file='input.xlsx', source_sheet='Рабочий',
                         source_row=2, name='ГБОУ г. Москвы «Школа № 1»', education='Среднее общее',
                         formula_fields=[], student_name='Синтетический Ученик', personal_file_number='0001')], CONFIG)


def candidate(inn='1111111111', source='Реестр аккредитации'):
    return dict(candidate_inn=inn, candidate_ogrn='1111111111111',
                candidate_name='ГБОУ г. Москвы «Школа № 1»', address='123456, г Москва, ул А, д 1',
                postal_code='123456', region='Москва', city='Москва', legal_status='ACTIVE',
                branch_type='MAIN', source=source)


class Registry:
    metadata = {'snapshot_date': '20261108', 'source_kind': 'accreditation_registry'}
    def __init__(self, *args, **kwargs):
        self.connection = self
    def close(self):
        pass
    def search(self, record):
        return [candidate()], False


class Licenses(Registry):
    metadata = {'snapshot_date': '20261109', 'source_kind': 'license_registry'}
    def search(self, record):
        return [candidate('2222222222', 'Реестр лицензий')], False


def school_review_result():
    name = 'Муниципальное бюджетное общеобразовательное учреждение «Школа № 1515»'
    address = '119019, г. Москва, ул. Примерная, д. 1'
    records = [dict(record_id=str(index), source_file='input.xlsx', source_sheet='Рабочий',
                    source_row=index + 1, name=name, school_address_raw=address,
                    region_raw='Москва', city_raw='Москва', education='Среднее общее', year=year,
                    formula_fields=[], personal_file_number=str(index), student_name=f'Ученик {index}')
               for index, year in enumerate(('2026', '1996'), 1)]
    calculated = process(records, CONFIG, by_name=True)
    calculated.update(sources=[], created_at_utc='2026-11-30T10:00:00+00:00')
    base = candidate('1111111111', 'Реестр лицензий')
    base.update(candidate_name=name, address=address, postal_code='119019', legal_status='Действующее')
    resolve_source(calculated, 'registry', lambda *_: ([base], False), CONFIG)
    confirmed = next(group for group in calculated['resolution']['groups'] if group['selected'])
    pending = next(group for group in calculated['resolution']['groups'] if not group['selected'])
    alternatives = [
        {**base, 'source': 'DaData'},
        {**base, 'source': 'DaData', 'address': '119019, г. Москва, ул. Примерная, д. 2'},
    ]
    resolve_source(calculated, 'dadata', lambda *_: (alternatives, False), CONFIG, pending_only=True)
    aggregate(calculated)
    return calculated, confirmed['group_id'], pending['group_id']


def dadata_suggestion():
    name = 'Муниципальное бюджетное общеобразовательное учреждение «Школа № 1515»'
    return {'value': name, 'data': {
        'inn': '1111111111', 'kpp': '111111111', 'ogrn': '1111111111111',
        'name': {'full_with_opf': name}, 'state': {'status': 'ACTIVE'}, 'branch_type': 'MAIN',
        'address': {'unrestricted_value': '119019, г. Москва, ул. Примерная, д. 3',
                    'data': {'postal_code': '119019', 'region_with_type': 'г Москва',
                             'city_with_type': 'г Москва'}}}}


def wait_job(app, job_id):
    for _ in range(500):
        job = app.snapshot(job_id)
        if job['status'] not in {'running', 'cancelling'}:
            return job
        time.sleep(.01)
    raise AssertionError('Обработка не завершилась за 5 секунд')


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        # Локальный секрет окружения не должен запускать сеть в синтетических тестах.
        environment = patch.dict(os.environ, {'DADATA_API_KEY': ''})
        environment.start()
        self.addCleanup(environment.stop)

    def test_license_is_primary_and_does_not_read_dadata(self):
        with patch('ou_processor.workflow.LicenseSearch', Licenses), patch(
                'ou_processor.workflow.RegistrySearch', Registry), patch(
                'ou_processor.workflow.SearchCache', side_effect=AssertionError('Кэш DaData не нужен')):
            calculated = search(result(), 'accreditation', CONFIG, licenses_path='licenses')
        group = calculated['resolution']['groups'][0]
        self.assertIsNone(group['selected'])
        self.assertEqual(group['status'], 'ПРОВЕРИТЬ')
        chosen = group['review_candidate']
        self.assertEqual(chosen['candidate_inn'], '2222222222')
        self.assertEqual(chosen['source'], 'Реестр лицензий')
        self.assertEqual(calculated['resolution']['requests'], [])
        self.assertEqual(calculated['resolution']['license']['snapshot_date'], '20261109')

    def test_broken_backup_does_not_erase_license_matches(self):
        records = [dict(record_id=f's:Рабочий:{number}', source_file='input.xlsx',
                        source_sheet='Рабочий', source_row=number, name=name,
                        education='Среднее общее', formula_fields=[], student_name='Ученик',
                        personal_file_number=str(number))
                   for number, name in ((2, 'ГБОУ г. Москвы «Школа № 1»'),
                                        (3, 'ГБОУ г. Москвы «Школа № 2»'))]

        class PartialLicenses(Licenses):
            def search(self, record):
                return super().search(record) if '№ 1' in record['name'] else ([], False)

        class BrokenBackup(Registry):
            def search(self, record):
                raise sqlite3.DatabaseError('broken backup')

        with patch('ou_processor.workflow.LicenseSearch', PartialLicenses), patch(
                'ou_processor.workflow.RegistrySearch', BrokenBackup):
            calculated = search(process(records, CONFIG), 'accreditation', CONFIG, licenses_path='licenses')

        groups = calculated['resolution']['groups']
        self.assertTrue(all(group['selected'] is None for group in groups))
        selected = [group['review_candidate'] for group in groups]
        self.assertEqual([item['candidate_inn'] if item else '' for item in selected],
                         ['2222222222', ''])
        self.assertTrue(any('резервного реестра' in warning for warning in calculated['warnings']))

    def test_registry_does_not_read_dadata_cache_or_create_client(self):
        with patch('ou_processor.workflow.RegistrySearch', Registry), patch(
                'ou_processor.workflow.SearchCache', side_effect=AssertionError('Кэш DaData не нужен')):
            calculated = search(result(), 'unused', CONFIG)
        group = calculated['resolution']['groups'][0]
        self.assertIsNone(group['selected'])
        self.assertEqual(group['status'], 'ПРОВЕРИТЬ')
        self.assertEqual(group['review_candidate']['candidate_inn'], '1111111111')
        self.assertEqual(calculated['resolution']['requests'], [])
        self.assertEqual(calculated['resolution']['actual_requests'], 0)

    def test_default_cascade_does_not_consult_accreditation_backup(self):
        config = {key: value for key, value in CONFIG.items() if key != 'allow_accreditation_fallback'}
        with patch('ou_processor.workflow.RegistrySearch', side_effect=AssertionError('Резерв не включён')):
            calculated = search(result(), 'unused', config)
        group = calculated['resolution']['groups'][0]
        self.assertEqual(group['status'], 'НЕ_НАЙДЕНО')
        self.assertFalse(group['registry_used'])
        self.assertIsNone(group['selected'])

    def test_missing_registry_keeps_case_for_operator_without_dadata(self):
        with patch('ou_processor.workflow.RegistrySearch', side_effect=ValueError('нет снимка')), patch(
                'ou_processor.workflow.SearchCache', side_effect=AssertionError('Без автоматического перехода')):
            calculated = search(result(), 'missing', CONFIG)
        self.assertIsNone(calculated['resolution']['groups'][0]['selected'])
        self.assertTrue(calculated['warnings'])

    def test_corrupt_registry_keeps_case_for_operator(self):
        class Broken(Registry):
            def search(self, record):
                raise sqlite3.DatabaseError('broken')
        with patch('ou_processor.workflow.RegistrySearch', Broken):
            calculated = search(result(), 'broken', CONFIG)
        self.assertIsNone(calculated['resolution']['groups'][0]['selected'])
        self.assertIn('индекс', calculated['warnings'][0])

    def test_empty_registry_never_uses_dadata(self):
        class Empty(Registry):
            def search(self, record):
                return [], False
        with patch('ou_processor.workflow.RegistrySearch', Empty), patch(
                'ou_processor.workflow.SearchCache', side_effect=AssertionError('Нет резервного DaData')):
            calculated = search(result(), 'empty', CONFIG)
        self.assertEqual(calculated['resolution']['groups'][0]['status'], 'НЕ_НАЙДЕНО')

    def test_explicit_conflicting_check_revokes_registry_selection(self):
        class Cache:
            actual_requests, requests = 1, []
            def __init__(self, *args):
                pass
            def search(self, query, group):
                if 'Синтетический' in query or '0001' in query:
                    raise AssertionError('Персональные данные попали в запрос')
                return [candidate('2222222222', 'DaData')]
        with patch('ou_processor.workflow.RegistrySearch', Registry), patch('ou_processor.workflow.SearchCache', Cache):
            calculated = search(result(), 'unused', CONFIG, cache='unused', client=object())
        self.assertIsNone(calculated['resolution']['groups'][0]['selected'])
        self.assertEqual(calculated['resolution']['groups'][0]['status'], 'ВРУЧНАЯ')
        self.assertEqual(calculated['dadata_checks'][0]['registry_inn'], '1111111111')
        self.assertEqual(calculated['dadata_checks'][0]['status'], 'КОНФЛИКТ_ИНН')
        self.assertEqual(calculated['dadata_checks'][0]['dadata_inn'], '2222222222')

    def test_explicit_check_cannot_confirm_unmatched_case(self):
        with tempfile.TemporaryDirectory() as tmp:
            cache = Path(tmp) / 'dadata.json'
            cache.write_text(json.dumps({'ГБОУ г. Москвы «Школа № 1» Москва': {
                'status': 'OK', 'candidates': [candidate(source='DaData')]}}), encoding='utf-8')
            with patch('ou_processor.workflow.RegistrySearch', side_effect=ValueError('нет снимка')):
                calculated = search(result(), 'missing', CONFIG, cache=cache, client=object())
        self.assertIsNone(calculated['resolution']['groups'][0]['selected'])
        self.assertEqual(calculated['dadata_checks'][0]['dadata_inn'], '1111111111')
        self.assertEqual(calculated['dadata_checks'][0]['status'], 'ТРЕБУЕТ_ПРОВЕРКИ')

    def test_ui_saved_token_runs_dadata_and_reports_corrupt_cache_without_secrets(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / 'dadata.json').write_text('broken', encoding='utf-8')
            class Client:
                def suggest(self, query):
                    return []
            app = Application(root / 'runs', root / 'registry', root / 'dadata.json', token='secret',
                              client_factory=lambda _: Client())
            data = upload()
            info = app.inspect({'files': [data]})[0]
            job_id = app.start({'files': [data], 'sheets': ['Рабочий'], 'mode': 'dadata'})
            job = wait_job(app, job_id)
            self.assertEqual(job['status'], 'done', job.get('error'))
            log = json.loads((root / 'runs' / job_id / 'result' / 'processing_log.json').read_text())
            self.assertEqual(log['mode'], 'dadata')
            self.assertGreater(log['dadata_actual_requests'], 0)
            self.assertTrue(any('Кэш DaData' in warning for warning in log['warnings']))
            self.assertEqual(log['sources'][0]['selected_sheet'], 'Рабочий')
            self.assertEqual(log['selection'][0]['source_sheet'], 'Рабочий')
            self.assertNotIn('secret', json.dumps(log))
            self.assertNotIn('Синтетический Ученик', json.dumps(log, ensure_ascii=False))

    def test_sheet_inspection_keeps_duplicate_names_and_contents_in_order(self):
        with tempfile.TemporaryDirectory() as tmp:
            app = Application(tmp, tmp, Path(tmp) / 'cache.json')
            data = upload()
            inspected = app.inspect({'files': [data, data, {**data, 'name': 'copy.xlsx'}]})
        self.assertEqual(len(inspected), 3)
        self.assertEqual(inspected[0]['sheets'], ['Первый', 'Рабочий'])
        self.assertEqual(inspected[2]['name'], 'copy.xlsx')

    def test_per_file_sheet_selection(self):
        with tempfile.TemporaryDirectory() as tmp:
            paths = [Path(tmp) / 'a.xlsx', Path(tmp) / 'b.xlsx']
            for index, path in enumerate(paths):
                path.write_bytes(base64.b64decode(upload()['data']))
                book = load_workbook(path)
                book['Рабочий']['D2'] = f'000{index + 2}'
                book.save(path)
                book.close()
            records, _ = read_records(paths, sheet_names={str(paths[0]): 'Первый', str(paths[1]): 'Рабочий'})
        self.assertEqual({r['source_sheet'] for r in records}, {'Первый', 'Рабочий'})

    def test_ui_keeps_identical_books_with_different_selected_sheets(self):
        book = Workbook()
        book.active.title = 'Первый'
        for sheet, school, file_number in (
                (book.active, 'Школа 1', '0001'),
                (book.create_sheet('Второй'), 'Школа 2', '0002')):
            sheet.append(['Образовательное учреждение', 'Вид образования', 'ФИО', 'Личное дело.Номер'])
            sheet.append([school, 'Среднее общее', 'Ученик', file_number])
        stream = BytesIO()
        book.save(stream)
        content = base64.b64encode(stream.getvalue()).decode()
        files = [{'name': 'a.xlsx', 'data': content}, {'name': 'b.xlsx', 'data': content}]

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            app = Application(root / 'runs', root / 'registry', root / 'cache.json')
            job_id = app.start({'files': files, 'sheets': ['Первый', 'Второй']})
            job = wait_job(app, job_id)
            self.assertEqual(job['status'], 'done', job.get('error'))
            result = json.loads((root / 'runs' / job_id / 'result' / 'result.json').read_text())

        self.assertEqual([(source['file'], source['selected_sheet']) for source in result['sources']],
                         [('a.xlsx', 'Первый'), ('b.xlsx', 'Второй')])
        self.assertEqual({record['name'] for record in result['records']}, {'Школа 1', 'Школа 2'})

    def test_invalid_mode_and_sheet_selection_are_explained(self):
        with tempfile.TemporaryDirectory() as tmp:
            app = Application(tmp, tmp, Path(tmp) / 'cache.json')
            for extra in ({'mode': []}, {'sheets': ['Рабочий', 'Лишний']}):
                with self.assertRaises(UserError):
                    app.start({'files': [upload()], **extra})

    def test_cli_lists_sheets_without_output_or_key(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'input.xlsx'
            path.write_bytes(base64.b64decode(upload()['data']))
            stream = StringIO()
            with redirect_stdout(stream):
                code = main([str(path), '--list-sheets'])
        self.assertEqual(code, 0)
        self.assertEqual(json.loads(stream.getvalue())['sheets'], ['Первый', 'Рабочий'])

    def test_cli_corrupt_excel_is_explained_in_both_commands(self):
        for listing in (True, False):
            with self.subTest(listing=listing), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                path = root / 'broken.xlsx'
                raw = BytesIO(base64.b64decode(upload()['data']))
                with zipfile.ZipFile(raw) as original, zipfile.ZipFile(path, 'w') as broken:
                    for member in original.namelist():
                        broken.writestr(member, b'<broken>' if member == 'xl/workbook.xml' else original.read(member))
                args = [str(path), '--list-sheets'] if listing else [str(path), '--output', str(root / 'result')]
                errors = StringIO()
                with redirect_stdout(StringIO()), redirect_stderr(errors):
                    code = main(args)
                self.assertEqual(code, 1)
                self.assertNotIn('Traceback', errors.getvalue())

    def test_cli_default_exports_review_and_journal_without_key(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            path = root / 'input.xlsx'
            path.write_bytes(base64.b64decode(upload()['data']))
            with patch.dict(os.environ, {'DADATA_API_KEY': ''}), patch(
                    'ou_processor.full_run.DaDataClient', side_effect=AssertionError('No API')), redirect_stdout(StringIO()), redirect_stderr(StringIO()):
                code = main([str(path), '--sheet', 'Рабочий', '--registry', str(root / 'missing'), '--output', str(root / 'result')])
            self.assertEqual(code, 2)
            self.assertTrue((root / 'result' / 'processing_log.json').is_file())
            book = load_workbook(root / 'result' / 'schools.xlsx', read_only=True)
            try:
                self.assertEqual(book['Проверить'].max_row, 2)
                self.assertEqual(book['Запросы DaData'].max_row, 1)
            finally:
                book.close()

    def test_cli_uses_environment_token_for_explicit_dadata_without_logging_secret(self):
        class Client:
            def __init__(self, token):
                if token != 'synthetic-token':
                    raise AssertionError('CLI не передал ключ окружения')
            def suggest(self, query):
                return []
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            path = root / 'input.xlsx'
            path.write_bytes(base64.b64decode(upload()['data']))
            with patch.dict(os.environ, {'DADATA_API_KEY': 'synthetic-token'}), patch(
                    'ou_processor.full_run.DaDataClient', Client), redirect_stdout(StringIO()), redirect_stderr(StringIO()):
                code = main([str(path), '--sheet', 'Рабочий', '--licenses', str(root / 'licenses'),
                             '--registry', str(root / 'registry'), '--cache', str(root / 'cache.json'),
                             '--source', 'dadata', '--output', str(root / 'result')])
            self.assertEqual(code, 0)
            log = json.loads((root / 'result' / 'processing_log.json').read_text())
            self.assertEqual(log['mode'], 'dadata')
            self.assertGreater(log['dadata_actual_requests'], 0)
            self.assertNotIn('synthetic-token', json.dumps(log))

    def test_cli_uses_license_registry_without_dadata(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            path = root / 'input.xlsx'
            path.write_bytes(base64.b64decode(upload()['data']))
            with patch('ou_processor.workflow.LicenseSearch', Licenses), patch(
                    'ou_processor.workflow.RegistrySearch', side_effect=ValueError('нет резерва')), patch(
                    'ou_processor.workflow.SearchCache', side_effect=AssertionError('DaData не нужен')), redirect_stdout(StringIO()), redirect_stderr(StringIO()):
                code = main([str(path), '--sheet', 'Рабочий', '--licenses', str(root / 'licenses'),
                             '--registry', str(root / 'missing'), '--output', str(root / 'result')])
            result = json.loads((root / 'result' / 'result.json').read_text())
        self.assertEqual(code, 0)
        group = result['resolution']['groups'][0]
        self.assertEqual(group['status'], 'АВТО')
        self.assertTrue(group['selected']['school_id'].startswith('OU-'))
        self.assertNotIn('candidate_inn', group['selected'])
        self.assertEqual(group['selected']['source'], 'Реестр лицензий')

    def test_ui_uses_license_registry_without_dadata(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            app = Application(root / 'runs', root / 'registry', root / 'cache.json',
                              licenses=root / 'licenses', client_factory=lambda _: self.fail('DaData не нужен'))
            with patch('ou_processor.workflow.LicenseSearch', Licenses), patch(
                    'ou_processor.workflow.RegistrySearch', side_effect=ValueError('нет резерва')):
                job_id = app.start({'files': [upload()], 'sheets': ['Рабочий']})
                job = wait_job(app, job_id)
            self.assertEqual(job['status'], 'done', job.get('error'))
            result = json.loads((root / 'runs' / job_id / 'result' / 'result.json').read_text())
        group = result['resolution']['groups'][0]
        self.assertEqual(group['status'], 'АВТО')
        self.assertTrue(group['selected']['school_id'].startswith('OU-'))
        self.assertNotIn('candidate_inn', group['selected'])

    def test_real_license_snapshot_is_used_by_cli_and_ui(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            export = root / 'licenses.zip'
            xml = ('<licenses><license><regNum>Л035-1</regNum>'
                   '<schoolName>Тестовая школа № 1</schoolName>'
                   '<Ogrn>0000000000001</Ogrn><dateLicDoc>15.01.2026</dateLicDoc>'
                   '<statusName>Действующая</statusName>'
                   '<lawAddress>г Москва, улица Тестовая, д 1</lawAddress>'
                   '<supplements><supplement><licensedPrograms><licensedProgram>'
                   '<eduLevelName>Среднее общее образование</eduLevelName>'
                   '</licensedProgram></licensedPrograms></supplement></supplements>'
                   '</license></licenses>')
            with zipfile.ZipFile(export, 'w') as archive:
                archive.writestr('licenses.xml', xml)
            licenses = root / 'licenses'
            update_licenses(licenses, settings={'source_file': str(export), 'source_page': '', 'update_days': 0})
            book = Workbook()
            book.active.title = 'Рабочий'
            book.active.append(['Образовательное учреждение', 'Вид образования', 'Регион', 'Город', 'ФИО'])
            book.active.append(['Тестовая школа № 1', 'Среднее общее', 'Москва', 'Москва', 'Синтетический Ученик'])
            path = root / 'input.xlsx'
            book.save(path)
            with redirect_stdout(StringIO()), redirect_stderr(StringIO()):
                code = main([str(path), '--licenses', str(licenses), '--registry', str(root / 'missing'),
                             '--output', str(root / 'cli-result')])
            cli_result = json.loads((root / 'cli-result' / 'result.json').read_text())
            self.assertEqual(code, 0)
            self.assertEqual(cli_result['resolution']['license']['source_kind'], 'license_registry')

            app = Application(root / 'ui-runs', root / 'missing', root / 'cache.json',
                              licenses=licenses, client_factory=lambda _: self.fail('DaData не нужен'))
            uploaded = {'name': 'input.xlsx', 'data': base64.b64encode(path.read_bytes()).decode()}
            job_id = app.start({'files': [uploaded], 'sheets': ['Рабочий']})
            job = wait_job(app, job_id)
            self.assertEqual(job['status'], 'done', job.get('error'))
            ui_result = json.loads((root / 'ui-runs' / job_id / 'result' / 'result.json').read_text())
            for calculated in (cli_result, ui_result):
                group = calculated['resolution']['groups'][0]
                self.assertEqual(group['status'], 'АВТО')
                proposed = group['selected']
                self.assertNotIn('candidate_inn', proposed)
                self.assertEqual(proposed['source'], 'Реестр лицензий')
                self.assertEqual(proposed['education_levels'], ['Среднее общее образование'])
                self.assertTrue(any(c['school_id'] == proposed['school_id']
                                    for c in calculated['resolution']['candidates']))

    def test_cli_missing_sheet_returns_clear_error_without_traceback(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            path = root / 'input.xlsx'
            path.write_bytes(base64.b64decode(upload()['data']))
            errors = StringIO()
            with redirect_stdout(StringIO()), redirect_stderr(errors):
                code = main([str(path), '--sheet', 'Нет такого', '--output', str(root / 'result')])
        self.assertEqual(code, 1)
        self.assertIn('Доступные листы', errors.getvalue())
        self.assertNotIn('Traceback', errors.getvalue())


    def test_check_pending_limit_preserves_candidates_and_success_clears_error(self):
        class LimitedClient:
            def suggest(self, query):
                raise DaDataError('ЛИМИТ_ЗАПРОСОВ')

        class SuccessfulClient:
            def suggest(self, query):
                return [dadata_suggestion()]

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            calculated, confirmed_id, pending_id = school_review_result()
            folder = root / 'runs' / ('a' * 32) / 'result'
            folder.mkdir(parents=True)
            save(calculated, folder)
            before = json.loads((folder / 'result.json').read_text(encoding='utf-8'))
            candidates_before = [c for c in before['resolution']['candidates']
                                 if c['group_id'] == pending_id and c['source'] == 'DaData']
            self.assertEqual(len(candidates_before), 2)
            confirmed_before = next(g for g in before['resolution']['groups'] if g['group_id'] == confirmed_id)

            app = Application(root / 'runs', root / 'registry', root / 'cache.json',
                              client_factory=lambda token: LimitedClient())
            job_id = 'a' * 32
            app.jobs[job_id] = {'id': job_id, 'status': 'running'}
            app.publish(job_id, calculated)
            limited = app.check_pending(job_id, {'source': 'dadata', 'token': 'secret'})
            after_limit = json.loads((folder / 'result.json').read_text(encoding='utf-8'))

            preserved = [c for c in after_limit['resolution']['candidates']
                         if c['group_id'] == pending_id and c['source'] == 'DaData']
            self.assertEqual(preserved, candidates_before)
            self.assertEqual(next(g for g in after_limit['resolution']['groups']
                                  if g['group_id'] == confirmed_id), confirmed_before)
            failed = next(g for g in after_limit['resolution']['groups'] if g['group_id'] == pending_id)
            self.assertEqual(failed['processing_error'], 'ЛИМИТ_ЗАПРОСОВ')
            self.assertEqual(failed['unprocessed_rows'][0]['source_file'], 'input.xlsx')
            self.assertEqual(failed['unprocessed_rows'][0]['source_row'], 3)
            self.assertIn('ЛИМИТ_ЗАПРОСОВ', limited['job']['review'][0]['reason'])
            self.assertTrue(any('DaData' in warning and 'ЛИМИТ_ЗАПРОСОВ' in warning
                                for warning in limited['job']['warnings']))

            app.client_factory = lambda token: SuccessfulClient()
            succeeded = app.check_pending(job_id, {'source': 'dadata', 'token': 'secret'})
            after_success = json.loads((folder / 'result.json').read_text(encoding='utf-8'))

        retried = next(g for g in after_success['resolution']['groups'] if g['group_id'] == pending_id)
        self.assertNotIn('processing_error', retried)
        self.assertEqual(next(g for g in after_success['resolution']['groups']
                              if g['group_id'] == confirmed_id), confirmed_before)
        self.assertFalse(any('ЛИМИТ_ЗАПРОСОВ' in warning for warning in succeeded['job']['warnings']))
        self.assertEqual(after_success['full_summary']['Ошибка или пропуск запроса'], 0)
        keys = [(c['group_id'], c['source'], c['school_id'], c['legal_status'])
                for c in after_success['resolution']['candidates']]
        self.assertEqual(len(keys), len(set(keys)))
        self.assertTrue(any(request['status'] == 'ЛИМИТ_ЗАПРОСОВ'
                            for request in after_success['resolution']['requests']))
        self.assertTrue(any(request['status'] == 'OK'
                            for request in after_success['resolution']['requests']))

    def test_registry_ui_result_is_identical_with_saved_dadata_token_and_without(self):
        def run(root, token):
            app = Application(root / 'runs', root / 'registry', root / 'cache.json', token=token,
                              client_factory=lambda _: self.fail('DaData не нужен в режиме реестра'))
            with patch('ou_processor.workflow.LicenseSearch', Licenses):
                job_id = app.start({'files': [upload()], 'sheets': ['Рабочий']})
                job = wait_job(app, job_id)
                self.assertEqual(job['status'], 'done', job.get('error'))
                calculated = json.loads((root / 'runs' / job_id / 'result' / 'result.json').read_text(encoding='utf-8'))
                log = json.loads((root / 'runs' / job_id / 'result' / 'processing_log.json').read_text(encoding='utf-8'))
            return calculated, log

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            without_token, without_log = run(root / 'without', '')
            with_token, with_log = run(root / 'with', 'secret')

        def comparable_resolution(calculated):
            resolution = calculated['resolution']
            return {**resolution,
                    'groups': [{key: value for key, value in group.items()
                                if key not in {'group_id', 'record_ids'}}
                               for group in resolution['groups']],
                    'candidates': [{key: value for key, value in item.items() if key != 'group_id'}
                                   for item in resolution['candidates']]}

        self.assertEqual(comparable_resolution(with_token), comparable_resolution(without_token))
        self.assertEqual(with_token['warnings'], without_token['warnings'])
        self.assertEqual(with_token['resolution']['requests'], [])
        self.assertEqual(with_token['resolution']['actual_requests'], 0)
        self.assertEqual(with_log['dadata_actual_requests'], 0)
        self.assertNotIn('secret', json.dumps(with_token))
        self.assertNotIn('secret', json.dumps(with_log))

    def test_explicit_missing_registry_marks_source_rows_unprocessed(self):
        calculated = search(result(), 'unused', CONFIG, source='registry', licenses_path='missing')
        group = calculated['resolution']['groups'][0]
        self.assertEqual(group['status'], 'НЕ_ОБРАБОТАНО')
        self.assertEqual(group['processing_source'], 'Реестр лицензий')
        self.assertEqual(group['processing_error'], 'СНИМОК_НЕДОСТУПЕН')
        self.assertEqual(group['unprocessed_rows'], [{
            'record_id': 's:Рабочий:2', 'source_file': 'input.xlsx',
            'source_sheet': 'Рабочий', 'source_row': 2,
        }])
        self.assertEqual(calculated['resolution']['actual_requests'], 0)
        review = review_rows(calculated)[0]
        self.assertIn('Реестр лицензий', review['reason'])
        self.assertIn('СНИМОК_НЕДОСТУПЕН', review['reason'])
        self.assertIn('input.xlsx', review['reason'])
        aggregate(calculated)
        self.assertIn('СНИМОК_НЕДОСТУПЕН', calculated['review'][0]['reason'])
        with tempfile.TemporaryDirectory() as directory:
            write_log(calculated, directory)
            log = json.loads((Path(directory) / 'processing_log.json').read_text(encoding='utf-8'))
        logged = log['groups'][0]
        self.assertEqual(logged['processing_error'], 'СНИМОК_НЕДОСТУПЕН')
        self.assertEqual(logged['unprocessed_rows'], group['unprocessed_rows'])
        self.assertNotIn('Синтетический Ученик', json.dumps(log, ensure_ascii=False))

    def test_explicit_broken_registry_marks_group_unprocessed(self):
        class Broken(Registry):
            def search(self, record):
                raise sqlite3.DatabaseError('broken')

        with patch('ou_processor.workflow.LicenseSearch', Broken):
            calculated = search(result(), 'unused', CONFIG, source='registry',
                                licenses_path='licenses')
        group = calculated['resolution']['groups'][0]
        self.assertEqual(group['status'], 'НЕ_ОБРАБОТАНО')
        self.assertEqual(group['processing_error'], 'ОШИБКА_ЧТЕНИЯ_РЕЕСТРА')

    def test_dadata_journal_distinguishes_empty_success_and_limit(self):
        class EmptyClient:
            def suggest(self, query):
                return []

        class LimitedClient:
            def suggest(self, query):
                raise DaDataError('ЛИМИТ_ЗАПРОСОВ')

        with tempfile.TemporaryDirectory() as directory:
            empty = search(result(), 'unused', CONFIG, source='dadata', licenses_path='unused',
                           cache=Path(directory) / 'empty-cache.json', client=EmptyClient())
            limited = search(result(), 'unused', CONFIG, source='dadata', licenses_path='unused',
                             cache=Path(directory) / 'limited-cache.json', client=LimitedClient())
            (Path(directory) / 'empty').mkdir()
            (Path(directory) / 'limited').mkdir()
            write_log(empty, Path(directory) / 'empty')
            write_log(limited, Path(directory) / 'limited')
            empty_log = json.loads((Path(directory) / 'empty' / 'processing_log.json').read_text(encoding='utf-8'))
            limited_log = json.loads((Path(directory) / 'limited' / 'processing_log.json').read_text(encoding='utf-8'))

        self.assertEqual(empty_log['dadata_requests'][0]['status'], 'OK')
        self.assertEqual(empty_log['dadata_requests'][0]['candidate_count'], 0)
        self.assertEqual(empty_log['groups'][0]['status'], 'НЕ_НАЙДЕНО')
        self.assertNotIn('processing_error', empty_log['groups'][0])
        self.assertEqual(limited_log['dadata_requests'][0]['status'], 'ЛИМИТ_ЗАПРОСОВ')
        self.assertEqual(limited_log['groups'][0]['processing_error'], 'ЛИМИТ_ЗАПРОСОВ')
        self.assertTrue(limited_log['groups'][0]['unprocessed_rows'])

    def test_explicit_empty_registry_is_successful_not_found(self):
        class Empty(Registry):
            def search(self, record):
                return [], False

        with patch('ou_processor.workflow.LicenseSearch', Empty):
            calculated = search(result(), 'unused', CONFIG, source='registry',
                                licenses_path='licenses')
        group = calculated['resolution']['groups'][0]
        self.assertEqual(group['status'], 'НЕ_НАЙДЕНО')
        self.assertNotIn('processing_error', group)


if __name__ == '__main__':
    unittest.main()
