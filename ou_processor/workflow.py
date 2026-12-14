"""Общий сценарий UI и CLI: каскад официального реестра и DaData."""

from datetime import datetime, timezone
import json
from pathlib import Path
import sqlite3

from .dadata import SUGGESTION_LIMIT
from .resolution import LicenseSearch, RegistrySearch, SearchCache, queries, resolve, resolve_source


class _AvailableIndex:
    """Ошибка одного индекса не отменяет уже найденные группы."""
    def __init__(self, index, warnings, name):
        self.index, self.warnings, self.name = index, warnings, name
        self.metadata = index.metadata
        self.failed = False

    def search(self, record):
        if self.failed:
            return [], False
        try:
            return self.index.search(record)
        except sqlite3.Error:
            self._mark_failed()
            return [], False

    def current_name(self, candidate):
        if not self.failed:
            try:
                return self.index.current_name(candidate)
            except sqlite3.Error:
                self._mark_failed()
        # Сбой чтения не доказывает, что лицензия отозвана или адрес изменился.
        return candidate.get('candidate_name')

    def _mark_failed(self):
        self.failed = True
        self.warnings.append(f'Не удалось прочитать индекс {self.name}; продолжен поиск в остальных источниках.')


def search(result, registry_path, config, *, licenses_path=None, cache=None, client=None,
           on_progress=None, check_cancel=None, manual_decisions=None, source=None,
           pending_only=False):
    if source is not None:
        return search_source(result, config, source, licenses_path=licenses_path, cache=cache, client=client,
                             on_progress=on_progress, check_cancel=check_cancel,
                             manual_decisions=manual_decisions, pending_only=pending_only)
    warnings, opened = [], []
    registry = licenses = None
    result['processing_mode'] = 'cascade' if client is not None else 'registry'

    def open_index(factory, path, label):
        try:
            index = factory(path, config=config)
            opened.append(index)
            return _AvailableIndex(index, warnings, label)
        except (ValueError, OSError, KeyError, sqlite3.Error):
            warnings.append(f'Локальный реестр недоступен: {label}. Обновите снимок реестра.')
            return None

    try:
        if licenses_path is not None:
            licenses = open_index(LicenseSearch, licenses_path, 'реестра лицензий')
        # Резерв первого семестра доступен явно, но не входит в стандартный каскад ТЗ v2.
        if config.get('allow_accreditation_fallback', False):
            registry = open_index(RegistrySearch, registry_path, 'резервного реестра аккредитации')
        api = SearchCache(cache, client) if client is not None else None
        if api is not None:
            api.max_requests = config.get('dadata_max_requests', 10000)
            if getattr(api, 'warning', ''):
                warnings.append(api.warning)
        resolve(result, api, registry, progress=False, config=config, licenses=licenses,
                on_progress=on_progress, check_cancel=check_cancel, manual_decisions=manual_decisions)
        if client is None:
            warnings.append('Ключ DaData не настроен: проверка ограничена локальными источниками; адрес и юридический статус не уточнены через DaData.')
        elif any(g['decision_reason'] == 'КОНФЛИКТ_ИНН' for g in result['resolution']['groups']):
            warnings.append('Конфликт ИНН между источниками: автоматический выбор отменён, требуется ручная проверка.')
        errors = sorted({r['status'] for r in result['resolution']['requests'] if r['status'] != 'OK'})
        if errors:
            warnings.append('DaData выполнен не полностью: ' + ', '.join(errors))
    finally:
        for index in opened:
            index.connection.close()
    result['warnings'] = warnings
    return result


def search_source(result, config, source, *, licenses_path, cache, client, on_progress=None,
                  check_cancel=None, manual_decisions=None, pending_only=False):
    warnings = list(result.get('warnings', [])) if pending_only else []
    if pending_only:
        warnings = [warning for warning in warnings
                    if 'Не обработано групп:' not in warning
                    and not warning.startswith('DaData выполнен не полностью:')]
    index = api = None
    if source == 'registry':
        try:
            index = LicenseSearch(licenses_path, config=config, by_name=True)
        except (ValueError, OSError, KeyError, sqlite3.Error):
            warnings.append('Локальный реестр недоступен: реестр лицензий. Загрузите снимок и повторите обработку.')
        search_index = _AvailableIndex(index, warnings, 'реестра лицензий') if index else None
    elif source == 'dadata':
        if client is None:
            raise ValueError('Для режима DaData нужен API-ключ.')
        api = SearchCache(cache, client)
        api.max_requests = config.get('dadata_max_requests', 10000)
        search_index = None
    else:
        raise ValueError('Неизвестный источник поиска.')

    def lookup(record, group_id):
        if search_index:
            found, truncated = search_index.search(record)
            return found, truncated, 'ОШИБКА_ЧТЕНИЯ_РЕЕСТРА' if search_index.failed else None
        if api is None:
            return [], False, 'СНИМОК_НЕДОСТУПЕН'
        found = []
        truncated = False
        for query in queries(record, config):
            if check_cancel:
                check_cancel()
            batch = api.search(query, group_id)
            found.extend(batch)
            status = api.requests[-1]['status']
            if status != 'OK':
                return found, False, status
            truncated = truncated or len(batch) >= SUGGESTION_LIMIT
        return found, truncated, None

    try:
        resolve_source(result, source, lookup, config, on_progress=on_progress, check_cancel=check_cancel,
                       manual_decisions=manual_decisions, pending_only=pending_only,
                       source_available=lambda: source != 'registry' or search_index is not None,
                       current_name=search_index.current_name if search_index else None)
    finally:
        if index is not None:
            index.connection.close()
    resolution = result['resolution']
    if index is not None:
        resolution['license'] = index.metadata
    if source == 'registry':
        result['license_unavailable'] = search_index is None or search_index.failed
        resolution['latest_requests'] = []
        resolution['latest_actual_requests'] = 0
    if api is not None:
        resolution['requests'].extend(api.requests)
        resolution['actual_requests'] += api.actual_requests
        resolution['latest_requests'] = api.requests
        resolution['latest_actual_requests'] = api.actual_requests
        if api.warning:
            warnings.append(api.warning)
        errors = sorted({request['status'] for request in api.requests if request['status'] != 'OK'})
        if errors and not any(group.get('processing_source') == 'DaData'
                              for group in resolution['groups']):
            warnings.append('DaData выполнен не полностью: ' + ', '.join(errors))
    processing = {}
    for group in resolution['groups']:
        if group.get('processing_error'):
            key = group['processing_source'], group['processing_error']
            groups_count, rows_count = processing.get(key, (0, 0))
            processing[key] = groups_count + 1, rows_count + len(group.get('unprocessed_rows', []))
    for (source_label, error), (groups_count, rows_count) in sorted(processing.items()):
        warnings.append(f'{source_label}: {error}. Не обработано групп: {groups_count}, исходных строк: {rows_count}. '
                        'Файлы, листы и номера строк указаны в карточках ручной проверки и журнале.')
    result['processing_mode'] = source
    result['warnings'] = list(dict.fromkeys(warnings))
    return result


def write_log(result, destination):
    """Сохранять причины и происхождение решений отдельно от персональных данных."""
    by_name = result.get('identity') == 'school'
    candidate_id_field = 'school_id' if by_name else 'candidate_inn'
    candidates = {}
    for candidate in result['resolution'].get('candidates', []):
        candidates.setdefault(candidate['group_id'], []).append(candidate)
    groups = []
    for group in result['resolution']['groups']:
        selected = group['selected'] or {}
        entry = {
            'group_id': group['group_id'], 'record_ids': group['record_ids'],
            'status': group['status'], 'decision_reason': group.get('decision_reason', ''),
            'school_id' if by_name else 'selected_inn': selected.get(candidate_id_field, ''),
            'source': selected.get('source', ''), 'source_url': selected.get('source_url', ''),
            'score': selected.get('score'), 'license_used': group.get('license_used', False),
            'license_truncated': group.get('license_truncated', False),
            'registry_used': group['registry_used'],
            'registry_truncated': group.get('registry_truncated', False),
            'manual_decision': group.get('manual_decision', False),
            'manual_comment': group.get('manual_comment', ''),
            'manual_reviewed_at': group.get('manual_reviewed_at', ''),
            **({'manual_evidence': group.get('manual_evidence', {}),
                'recipient_code': selected.get('postal_recipient', selected).get('school_id', '')} if by_name else {}),
            'candidates': [{k: c.get(k) for k in (candidate_id_field, 'source', 'source_url', 'score', 'eligible', 'reasons')}
                           for c in candidates.get(group['group_id'], [])],
        }
        if group.get('processing_error'):
            entry.update({key: group[key] for key in
                          ('processing_source', 'processing_error', 'unprocessed_rows')})
        groups.append(entry)
    log = {
        'created_at_utc': result.get('created_at_utc', ''),
        'finished_at_utc': datetime.now(timezone.utc).isoformat(),
        'mode': result.get('processing_mode', 'registry'),
        'registry': result['resolution'].get('registry', {}),
        'license': result['resolution'].get('license', {}),
        'sources': result.get('sources', []), 'summary': result.get('full_summary', {}),
        'warnings': result.get('warnings', []), 'groups': groups,
        'selection': [{k: r.get(k) for k in ('record_id', 'source_file', 'source_sheet', 'source_row',
                                            'selection', 'selection_reason', 'flags', 'region_evidence', 'city_evidence')}
                      for r in result['records']],
        'excluded_candidates': result['resolution'].get('excluded_candidates', []),
        'letter_link_decisions': result.get('letter_link_decisions', []),
        'manual_dadata_checks': result.get('manual_dadata_checks', []),
        'dadata_checks': result.get('dadata_checks', []),
        'dadata_requests': result['resolution']['requests'],
        'dadata_actual_requests': result['resolution']['actual_requests'],
    }
    path = Path(destination) / 'processing_log.json'
    temporary = path.with_suffix('.tmp')
    temporary.write_text(json.dumps(log, ensure_ascii=False, indent=2), encoding='utf-8')
    temporary.replace(path)
    return path
