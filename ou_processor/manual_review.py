"""Общий импорт решений UI/CLI; формат первых колонок адаптирован из PR #4 Ивана."""

from copy import deepcopy
from collections import defaultdict
from datetime import datetime, timezone
import hashlib
import io
import json
from pathlib import Path
import zipfile

from openpyxl import Workbook, load_workbook

from .education_program import incompatible_candidate, university_unit, unit_confirmed
from .export import add_table
from .letters import valid_inn, version_result_overrides
from .normalization import normalize, institution_type, numbers
from .school_identity import candidate_key, INCOMPATIBLE_REASONS, school_name_key, address_key, describe_review_reasons
from .geography import address_localities, locality_key


DEFAULT_STORE = Path(__file__).resolve().parents[2] / 'manual_decisions.json'
MAX_DECISION_BYTES = 6 * 1024 * 1024
COLUMNS = [
    ('group_id', 'Группа'), ('source_name', 'Исходное название'), ('region', 'Регион'),
    ('city', 'Город'), ('inn', 'ИНН (выбор оператора)'), ('comment', 'Комментарий'),
    ('candidates', 'Кандидаты (ИНН | название | адрес | балл | источник)'),
    ('reason', 'Причина проверки'), ('result_id', 'Идентификатор результата'),
]
SCHOOL_COLUMNS = [
    (key, 'Код кандидата (выбор оператора)' if key == 'inn' else
     'Кандидаты (код | название | тип/программа | номер | регион | город | адрес | балл | источник)' if key == 'candidates' else label)
    for key, label in COLUMNS
] + [('recipient_code', 'Код получателя (необязательно; САМОСТОЯТЕЛЬНО — отдельное письмо)'),
     ('alias_code', 'Код прежней карточки (необязательно)'),
     ('historical_code', 'Известная карточка для исторического названия (вместо E)'),
     ('period', 'Период исторического названия (ГГГГ или ГГГГ-ГГГГ)')]


def candidate_details(candidate):
    name = candidate.get('candidate_name', '')
    levels = candidate.get('education_levels') or []
    if isinstance(levels, str):
        levels = [levels]
    return {
        'institution_type': institution_type(name) or '',
        'education_program': ', '.join(map(str, levels)),
        'institution_number': ', '.join(map(str, numbers(name))),
        'source_record_id': str(candidate.get('certificate_id') or candidate.get('source_record_id') or ''),
    }


def candidate_description(candidate, by_name):
    values = [candidate_key(candidate, by_name), candidate.get('candidate_name', '')]
    if by_name:
        details = candidate_details(candidate)
        values.extend([' / '.join(filter(None, (details['institution_type'], details['education_program']))),
                       details['institution_number'], candidate.get('region', ''), candidate.get('city', '')])
    values.extend([candidate.get('address', ''), candidate.get('score', ''), candidate.get('source', '')])
    return ' | '.join(str(value or '') for value in values)


def decision_evidence(candidate, comment):
    details = candidate_details(candidate)
    return {
        'basis': comment or 'Ручной выбор оператором кандидата из списка; дополнительное основание не указано',
        'source': candidate.get('source', ''),
        'source_record_id': details['source_record_id'],
        'source_url': candidate.get('source_url', ''),
        'candidate_name': candidate.get('candidate_name', ''),
        'region': candidate.get('region', ''),
        'city': candidate.get('city', ''),
        'address': candidate.get('address', ''),
        **details,
    }


class ManualReviewError(ValueError):
    pass


def _hash(value):
    return hashlib.sha256(json.dumps(value, ensure_ascii=False, sort_keys=True).encode()).hexdigest()


def manual_key(record, by_name=False):
    # Год, вид образования и риски не позволяют переносить решение на другой контекст.
    keys = ('name', 'region', 'city', 'education_kind', 'year', 'inn_raw',
            'school_address_raw', 'postal_code_raw')
    fields = [normalize(record.get(key, '')) for key in keys if not by_name or key != 'inn_raw']
    if by_name:
        compound_numbers = [number for number in numbers(record.get('name'), implied=True)
                            if '/' in number or '-' in number]
        if compound_numbers:
            fields.append(compound_numbers)
        address = address_key(record.get('school_address_raw'))
        if '/' in address or '-' in address:
            fields.append(address)
    return _hash(fields + [sorted(record.get('flags', []))] + (['school'] if by_name else []))


def result_id(result):
    return _hash([result.get('created_at_utc'),
                  [(r['record_id'], r.get('name'), r.get('region'), r.get('city')) for r in result['records']],
                  [(s.get('sha256'), s.get('selected_sheet')) for s in result.get('sources', [])]])


def load_result(path):
    try:
        result = json.loads(Path(path).read_text(encoding='utf-8'))
        if (not isinstance(result, dict) or not isinstance(result.get('records'), list)
                or not isinstance(result.get('summary'), dict)
                or not isinstance(result.get('resolution'), dict)
                or not isinstance(result['resolution'].get('groups'), list)
                or not isinstance(result['resolution'].get('candidates'), list)):
            raise ValueError()
        ids = {r['record_id'] for r in result['records']}
        if any(not isinstance(c, dict) for c in result['resolution']['candidates']):
            raise ValueError()
        if any(not group['record_ids'] or any(rid not in ids for rid in group['record_ids'])
               for group in result['resolution']['groups']):
            raise ValueError()
        overrides = result.get('form_overrides', {})
        if not isinstance(overrides, dict) or any(not isinstance(form, dict) for form in overrides.values()):
            raise ValueError()
        if overrides:
            version_result_overrides(result)
        return result
    except (OSError, ValueError, KeyError, TypeError):
        raise ManualReviewError('Не удалось прочитать result.json указанного запуска. Выберите исходный файл результата, созданный программой.') from None


def _valid_candidate(candidate, code, by_name=False, *, require_compatible=True):
    return (isinstance(candidate, dict) and isinstance(code, str)
            and (bool(candidate.get('school_id')) if by_name else valid_inn(code) and set(code) != {'0'})
            and candidate_key(candidate, by_name) == code
            and bool(candidate.get('candidate_name'))
            and (not by_name or not require_compatible
                 or not INCOMPATIBLE_REASONS.intersection(candidate.get('reasons', [])))
            and candidate.get('legal_status') in {'ACTIVE', 'Действующее'})


def load_store(path):
    path = Path(path)
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding='utf-8'))
        entries = data['decisions']
        if data['version'] != 1 or not isinstance(entries, dict):
            raise ValueError()
        for key, item in entries.items():
            if (not isinstance(key, str) or not isinstance(item, dict)
                    or not _valid_candidate(item.get('candidate'), item.get('school_id', item.get('inn')),
                                            'school_id' in item, require_compatible=False)
                    or not isinstance(item.get('comment'), str) or not isinstance(item.get('reviewed_at'), str)):
                raise ValueError()
            if 'school_id' in item:
                recipient = item['candidate'].get('postal_recipient')
                if recipient is not None and (not isinstance(recipient, dict) or recipient.get('postal_recipient')
                        or recipient.get('school_id') == item['school_id']
                        or not _valid_candidate(recipient, recipient.get('school_id'), True, require_compatible=False)):
                    raise ValueError()
                for field in ('site_aliases', 'source_aliases'):
                    if field in item and (not isinstance(item[field], list) or not all(isinstance(a, dict) for a in item[field])):
                        raise ValueError()
        return entries
    except (OSError, ValueError, KeyError, TypeError):
        raise ManualReviewError('Не удалось прочитать справочник ручных решений. Проверьте файл --decisions-store; он не перезаписан.') from None


def save_store(path, entries):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(path.suffix + '.tmp')
    try:
        temporary.write_text(json.dumps({'version': 1, 'decisions': entries}, ensure_ascii=False, indent=2), encoding='utf-8')
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)


def confirmed_for(records, entries, by_name=False):
    if not entries:
        return None
    if by_name:
        historical = historical_for(records, entries)
        if historical:
            return historical
    if any(not r.get('region') or not r.get('city') or any(
            'КОНФЛИКТ' in flag or flag in {'ПОДОЗРЕНИЕ_НА_ОБРЕЗКУ', 'СТАРЫЙ_ВЫПУСК'}
            for flag in r.get('flags', [])) for r in records):
        # В изолированных строках одинаковый текст не доказывает тождество учреждений.
        return None
    decisions = [entries.get(manual_key(record, by_name)) for record in records]
    if not decisions or not all(decisions):
        return None
    first = decisions[0]
    field = 'school_id' if by_name else 'inn'
    if not _valid_candidate(first.get('candidate'), first.get(field), by_name):
        return None
    if by_name and normalize(first['candidate'].get('branch_type', '')) not in ('', 'main') and not (first['candidate'].get('postal_recipient') or first['candidate'].get('recipient_confirmed')):
        return None
    if any(d.get(field) != first[field] or d['candidate'] != first['candidate'] for d in decisions):
        return None
    if by_name and any((d.get('evidence') or {}).get('historical_period') for d in decisions):
        # Историческое решение можно использовать только по однозначной записи за этот период.
        return None
    result = deepcopy(first)
    if by_name and not result.get('evidence'):
        result['evidence'] = decision_evidence(result['candidate'], result['comment'])
    return result


# Catalog records use a separate namespace in the existing version-1 JSON store.
# Old manual-decision keys and their import format stay readable.
CARD_PREFIX = 'card:'
SELF_RECIPIENT = 'САМОСТОЯТЕЛЬНО'


def site_signature(candidate):
    cities = address_localities(candidate.get('address', ''))
    city = next(iter(cities)) if len(cities) == 1 else locality_key(candidate.get('city', ''))
    branch = normalize(candidate.get('branch_type', ''))
    name = candidate.get('candidate_name', '')
    name_key = (school_name_key(name), numbers(name, implied=True)) if name else ''
    return (name_key,
            normalize(candidate.get('region', '')), city, address_key(candidate.get('address', '')),
            '' if branch == 'main' else branch)


def same_site(left, right):
    a, b = site_signature(left), site_signature(right)
    return bool(all(a[:4]) and a == b)


def clean_candidate(candidate):
    copy = deepcopy(candidate)
    for key in ('group_id', 'candidate_inn', 'candidate_ogrn', 'institution_type',
                'education_program', 'institution_number', 'previous_site'):
        copy.pop(key, None)
    if copy.get('postal_recipient'):
        copy['postal_recipient'] = clean_candidate(copy['postal_recipient'])
    return copy


def known_cards(result, entries):
    cards = {c['school_id']: c for group in result.get('resolution', {}).get('groups', [])
             if (c := group.get('selected')) and c.get('school_id')}
    for item in entries.values():
        if item.get('school_id'):
            cards[item['school_id']] = item['candidate']
    for key, item in entries.items():
        if key.startswith(CARD_PREFIX) and item.get('school_id'):
            cards[item['school_id']] = item['candidate']
    return cards


def card_rows(result, entries=None):
    return [dict(code=code, name=c.get('candidate_name', ''), address=c.get('address', ''),
                 region=c.get('region', ''), city=c.get('city', ''),
                 recipient=c.get('postal_recipient', {}).get('school_id', code),
                 independent=not c.get('postal_recipient') and
                 (normalize(c.get('branch_type', '')) in ('', 'main') or c.get('recipient_confirmed', False)))
            for code, c in sorted(known_cards(result, entries or {}).items())]


def _card_entry(entries, code):
    if CARD_PREFIX + code in entries:
        return entries[CARD_PREFIX + code]
    return next((item for item in entries.values() if item.get('school_id') == code), {})


def _alias(candidate, record, comment):
    return {**{k: candidate.get(k, '') for k in ('candidate_name', 'region', 'city', 'address', 'branch_type')},
            'source': candidate.get('source', ''), 'source_record_id': candidate_details(candidate)['source_record_id'],
            'source_url': candidate.get('source_url', ''), 'basis': decision_evidence(candidate, comment)['basis'],
            'year': str(record.get('year') or ''),
            'valid_from_year': str(record.get('year') or ''), 'valid_to_year': str(record.get('year') or '')}


def _append_unique(items, item):
    if item not in items:
        items.append(item)


def historical_for(records, entries):
    """Reuse only a unique explicit historical mapping within its recorded period."""
    if not records or any(not r.get('region') or not r.get('city') or not str(r.get('year') or '').isdigit()
                          or any('КОНФЛИКТ' in f or f == 'ПОДОЗРЕНИЕ_НА_ОБРЕЗКУ' for f in r.get('flags', []))
                          for r in records):
        return None
    matching = []
    cards = {key: item for key, item in entries.items() if key.startswith(CARD_PREFIX) and item.get('school_id')}
    for r in records:
        year = str(r['year'])
        found = {}
        for entry in cards.values():
            c = entry['candidate']
            if not _valid_candidate(c, entry['school_id'], True, require_compatible=False):
                continue
            for a in entry.get('source_aliases', []):
                if (a.get('historical') and a.get('valid_from_year', '') <= year <= a.get('valid_to_year', '')
                    and normalize(a.get('candidate_name')) == normalize(r.get('name'))
                    and numbers(a.get('candidate_name'), implied=True) == numbers(r.get('name'), implied=True)
                    and normalize(a.get('region')) == normalize(r.get('region'))
                    and locality_key(a.get('city')) == locality_key(r.get('city'))
                    and normalize(a.get('education_kind')) == normalize(r.get('education_kind'))
                    and address_key(a.get('input_address')) == address_key(r.get('school_address_raw'))):
                    found[entry['school_id']] = (entry, a)
        if len(found) != 1:
            return None
        matching.append(next(iter(found.values())))
    entry, alias = matching[0]
    if any(e['school_id'] != entry['school_id'] for e, _ in matching):
        return None
    result = deepcopy(entry)
    result['comment'] = alias['basis']
    result['reviewed_at'] = alias.get('reviewed_at', entry['reviewed_at'])
    result['evidence'] = {**(alias.get('evidence') or decision_evidence(alias, alias['basis'])),
                          'historical_period': [alias['valid_from_year'], alias['valid_to_year']]}
    return result


class CardIndex:
    def __init__(self, entries):
        self.cards = known_cards({}, entries)
        self.exact = defaultdict(set)
        self.names = defaultdict(set)
        self.addresses = defaultdict(set)
        self.sources = defaultdict(set)
        for code, candidate in self.cards.items():
            entry = _card_entry(entries, code)
            for variant in [candidate, *entry.get('site_aliases', [])]:
                sig = site_signature(variant)
                if all(sig[:4]):
                    self.exact[sig].add(code)
                    self.names[sig[:3]].add(code)
                    self.addresses[sig[1:4]].add(code)
                identifier = candidate_details(variant)['source_record_id']
                if identifier and sig[1] and sig[2]:
                    self.sources[(variant.get('source', ''), identifier, sig[1], sig[2])].add(code)

    def resolve(self, candidate, *, suggest_previous=True):
        sig = site_signature(candidate)
        exact = self.exact.get(sig, set()) if all(sig[:4]) else set()
        if len(exact) == 1:
            code = next(iter(exact))
            old = self.cards[code]
            # Preserve the approved current name/address when an old alias is returned.
            if not same_site(candidate, old):
                fields = ('candidate_name', 'short_name', 'address', 'postal_code', 'region', 'city', 'branch_type')
                candidate = {**candidate, **{k: old[k] for k in fields if k in old}}
            candidate = {**candidate, 'school_id': code}
            # В открытом результате может оставаться прежний получатель площадки.
            candidate.pop('postal_recipient', None)
            candidate.pop('recipient_confirmed', None)
            candidate.pop('recipient_basis', None)
            if old.get('postal_recipient'):
                recipient = old['postal_recipient']
                candidate['postal_recipient'] = clean_candidate(self.cards.get(recipient['school_id'], recipient))
            if old.get('recipient_confirmed'):
                candidate['recipient_confirmed'] = True
                if old.get('recipient_basis'):
                    candidate['recipient_basis'] = old['recipient_basis']
            return candidate
        if not suggest_previous:
            return candidate
        identifier = candidate_details(candidate)['source_record_id']
        possible = set(exact)
        if all(sig[:3]):
            possible.update(self.names.get(sig[:3], ()))
        if all(sig[1:4]):
            possible.update(self.addresses.get(sig[1:4], ()))
        if identifier and sig[1] and sig[2]:
            possible.update(self.sources.get((candidate.get('source', ''), identifier, sig[1], sig[2]), ()))
        possible.discard(candidate_key(candidate, True))
        if possible:
            return {**candidate, 'eligible': False, 'previous_card_codes': sorted(possible),
                    'reasons': sorted(set(candidate.get('reasons', [])) | {'КАРТОЧКА_ИЛИ_ПЛОЩАДКА_ТРЕБУЕТ_ПОДТВЕРЖДЕНИЯ'})}
        return candidate


def stable_candidate(candidate, entries):
    return CardIndex(entries).resolve(candidate)


def migrate_legacy(records, candidates, entries):
    """Use old decision hashes only to recover evidence; compare schools without INN."""
    if not records or any(not r.get('city') or not r.get('region') or any(
            'КОНФЛИКТ' in flag or flag in {'ПОДОЗРЕНИЕ_НА_ОБРЕЗКУ', 'СТАРЫЙ_ВЫПУСК'}
            for flag in r.get('flags', [])) for r in records):
        return None
    old = []
    for record in records:
        matches = [item for key, item in entries.items() if not item.get('school_id') and item.get('inn')
                   and key in {manual_key(dict(record, inn_raw=item['inn']), False),
                               manual_key(dict(record, inn_raw=''), False)}]
        if len(matches) != 1:
            return None
        old.append(matches[0])
    if any(not same_site(old[0]['candidate'], item['candidate']) for item in old):
        return None
    options = {candidate_key(c, True): c for c in candidates if same_site(c, old[0]['candidate'])
               and _valid_candidate(c, candidate_key(c, True), True) and not c.get('previous_card_codes')
               and normalize(c.get('branch_type', '')) in ('', 'main')}
    if len(options) != 1:
        return None
    candidate = clean_candidate(next(iter(options.values())))
    comment = old[0]['comment']
    evidence = decision_evidence(candidate, comment)
    evidence['legacy_confirmation'] = decision_evidence(old[0]['candidate'], comment)
    evidence['basis'] = 'Перенос прежнего подтверждения после однозначной сверки названия и площадки. ' + evidence['basis']
    return dict(school_id=candidate_key(candidate, True), candidate=candidate, comment=comment,
                reviewed_at=old[0]['reviewed_at'], evidence=evidence, migrated=True)


def remember_cards(result, entries):
    """Persist selected cards, including automatic ones, and safe legacy migrations."""
    if result.get('identity') != 'school':
        return entries
    saved = deepcopy(entries)
    index = CardIndex(entries)
    records = {r['record_id']: r for r in result['records']}
    now = datetime.now(timezone.utc).isoformat()
    for group in result['resolution']['groups']:
        candidate = group.get('selected')
        if not candidate:
            continue
        group['selected'] = index.resolve(candidate, suggest_previous=False)
        candidate = clean_candidate(group['selected'])
        code = candidate_key(candidate, True)
        previous = saved.get(CARD_PREFIX + code) or (_card_entry(entries, code) if code in index.cards else {})
        decision = {**previous, 'school_id': code, 'candidate': candidate,
                    'comment': group.get('manual_comment', previous.get('comment', '')),
                    'reviewed_at': group.get('manual_reviewed_at') or previous.get('reviewed_at') or now}
        if group.get('manual_evidence'):
            decision['evidence'] = deepcopy(group['manual_evidence'])
        saved[CARD_PREFIX + code] = decision
        if group.get('migrated_legacy'):
            for rid in group['record_ids']:
                saved[manual_key(records[rid], True)] = deepcopy(decision)
    result['known_cards'] = card_rows(result, saved)
    return saved


def review_rows(result):
    by_name = result.get('identity') == 'school'
    records = {r['record_id']: r for r in result['records']}
    candidates = defaultdict(list)
    for candidate in result['resolution'].get('candidates', []) + result.get('dadata_candidates', []):
        candidates[candidate['group_id']].append(candidate)
    identity = result_id(result)
    rows = []
    for group in result['resolution']['groups']:
        if group.get('selected'):
            continue
        member = records[group['record_ids'][0]]
        options = sorted(candidates[group['group_id']],
                         key=lambda c: (bool(c.get('eligible')), c.get('score', 0)), reverse=True)
        distinct = {}
        for option in options:
            code = candidate_key(option, by_name)
            if by_name and any(incompatible_candidate(records[rid], option) for rid in group['record_ids']):
                continue
            if code and (not by_name or _valid_candidate(option, code, True)):
                distinct.setdefault(code, {**clean_candidate(option), 'group_id': option['group_id']} if by_name else option)
        top = list(distinct.values())[:3]
        reasons = sorted({reason for c in top for reason in c.get('reasons', [])})
        if by_name:
            reasons = [*group.get('review_blockers', []), *reasons]
            if group.get('license_truncated') or group.get('registry_truncated') or group.get('dadata_truncated'):
                reasons.insert(0, 'НЕПОЛНАЯ_ВЫДАЧА')
            if not top:
                reasons.extend(reason for candidate in options[:3] for reason in candidate.get('reasons', []))
        reason_text = describe_review_reasons(reasons) if by_name else '\n'.join(reasons)
        empty_reason = 'Нет кандидатов для подтверждения' if by_name else 'Кандидаты не найдены'
        candidate_reason = reason_text or ('Нужен выбор оператора' if top else empty_reason)
        reason = '\n'.join(filter(None, (group.get('processing_message', ''), candidate_reason)))
        rows.append({'group_id': group['group_id'], 'source_name': member.get('name', ''),
                     'source_rows': [{key: records[rid].get(key, '') for key in
                                      ('record_id', 'source_file', 'source_sheet', 'source_row',
                                       'student_name', 'personal_file_number')}
                                     for rid in dict.fromkeys(group['record_ids'])],
                     'region': member.get('region', ''), 'city': member.get('city', ''),
                     'status': group['status'], 'options': [dict(c, **candidate_details(c)) for c in top] if by_name else top,
                     'reason': reason,
                     'candidates': '\n'.join(candidate_description(c, by_name) if by_name else f"{candidate_key(c, by_name)} | {c['candidate_name']} | {c.get('address', '')} | {c.get('score', '')} | {c.get('source', '')}" for c in top),
                     'result_id': identity})
    return rows


def template_bytes(result):
    book = Workbook()
    book.remove(book.active)
    by_name = result.get('identity') == 'school'
    add_table(book, 'Решения', review_rows(result), SCHOOL_COLUMNS if by_name else COLUMNS)
    if by_name:
        add_table(book, 'Карточки', result.get('known_cards', card_rows(result)),
                  [('code', 'Код карточки'), ('name', 'Название'), ('address', 'Адрес'),
                   ('region', 'Регион'), ('city', 'Город'), ('recipient', 'Код получателя'),
                   ('independent', 'Самостоятельный получатель')])
    stream = io.BytesIO()
    book.save(stream)
    return stream.getvalue()


def _read_rows(content, columns=COLUMNS):
    if not content or len(content) > MAX_DECISION_BYTES:
        raise ManualReviewError('Файл решений должен быть .xlsx размером до 6 МБ.')
    try:
        with zipfile.ZipFile(io.BytesIO(content)) as archive:
            if sum(i.file_size for i in archive.infolist()) > 32 * 1024 * 1024:
                raise ManualReviewError('Файл решений слишком большой после распаковки.')
        book = load_workbook(io.BytesIO(content), read_only=True, data_only=False)
        try:
            sheet = book['Решения']
            if sheet.max_row > 5001 or sheet.max_column != len(columns):
                raise ManualReviewError('Нужен неизменённый шаблон решений, не более 5 000 строк.')
            rows = list(sheet.iter_rows(max_col=len(columns)))
            if not rows or [c.value for c in rows[0]] != [label for _, label in columns]:
                raise ManualReviewError('Заголовки файла решений изменены. Скачайте новый шаблон.')
            return [[(c.value, c.data_type) for c in row] for row in rows[1:]]
        finally:
            book.close()
    except ManualReviewError:
        raise
    except Exception:
        raise ManualReviewError('Не удалось прочитать .xlsx с листом «Решения». Скачайте шаблон из результата обработки.') from None


def apply_import(result, content, entries):
    """Сначала проверить весь файл, затем вернуть новые данные без изменения аргументов."""
    available = {row['group_id']: row for row in review_rows(result)}
    staged, seen = [], set()
    by_name = result.get('identity') == 'school'
    for number, cells in enumerate(_read_rows(content, SCHOOL_COLUMNS if by_name else COLUMNS), 2):
        row = [cell[0] for cell in cells]
        historical = str(row[11] or '').strip() if by_name else ''
        period = str(row[12] or '').strip() if by_name else ''
        if not str(row[4] or '').strip() and not historical:
            continue
        if any(kind == 'f' for _, kind in cells):
            raise ManualReviewError(f'Строка {number}: формулы в файле решений не допускаются.')
        group_id = str(row[0] or '')
        current = available.get(group_id)
        if group_id in seen or current is None:
            raise ManualReviewError(f'Строка {number}: неизвестная, повторная или уже подтверждённая группа.')
        seen.add(group_id)
        if (row[8] != current['result_id'] or any((row[i] or '') != current[key]
                for i, key in ((1, 'source_name'), (2, 'region'), (3, 'city'), (6, 'candidates'), (7, 'reason')))):
            raise ManualReviewError(f'Строка {number}: файл относится к другому запуску или изменены исходные данные.')
        inn = str(row[4] or '').strip()
        if historical and inn:
            raise ManualReviewError(f'Строка {number}: заполните либо код кандидата, либо историческую карточку.')
        comment = str(row[5] or '').strip()
        if historical:
            candidate = historical_candidate(result, entries, group_id, historical, comment, period)
            staged.append((group_id, candidate, comment, None, None))
            if row[9] or row[10]:
                raise ManualReviewError(f'Строка {number}: историческую связь подтверждайте отдельно от изменения площадки.')
            continue
        options = [c for c in current['options'] if candidate_key(c, by_name) == inn]
        if not options or not _valid_candidate(options[0], inn, by_name):
            label = 'код' if by_name else 'ИНН'
            raise ManualReviewError(f'Строка {number}: нужен {label} действующего кандидата из списка этой группы.')
        comment = str(row[5] or '').strip()
        if len(comment) > 1000:
            raise ManualReviewError(f'Строка {number}: комментарий длиннее 1 000 символов.')
        recipient = str(row[9] or '').strip() if by_name else None
        alias = str(row[10] or '').strip() if by_name else None
        staged.append((group_id, options[0], comment, recipient, alias))
    if not staged:
        raise ManualReviewError('В файле нет заполненных решений.')
    return apply_choices(result, entries, staged)


def _prepare_choice(result, entries, candidate, comment, recipient_code, alias_code):
    candidate = clean_candidate(candidate)
    old_code = candidate['school_id']
    known = known_cards(result, entries)
    if any(value is not None and not isinstance(value, str) for value in (recipient_code, alias_code)):
        raise ManualReviewError('Коды карточек должны быть строками.')
    if (recipient_code or alias_code) and not comment.strip():
        raise ManualReviewError('Укажите основание связи площадки или изменения карточки.')
    if alias_code and alias_code != old_code:
        old = known.get(alias_code)
        if not old or not all(site_signature(old)[1:3]) or site_signature(old)[1:3] != site_signature(candidate)[1:3]:
            raise ManualReviewError('Прежняя карточка должна находиться в том же регионе и населённом пункте.')
        if old.get('postal_recipient') and candidate.get('postal_recipient') and old['postal_recipient']['school_id'] != candidate['postal_recipient']['school_id'] and not recipient_code:
            raise ManualReviewError('У карточек разные получатели; сначала явно выберите нужного.')
        if old.get('postal_recipient') and not recipient_code:
            candidate['postal_recipient'] = clean_candidate(old['postal_recipient'])
        if old.get('recipient_confirmed'):
            candidate['recipient_confirmed'] = True
            if old.get('recipient_basis'):
                candidate['recipient_basis'] = old['recipient_basis']
        candidate['school_id'] = alias_code
    if recipient_code:
        if recipient_code in {SELF_RECIPIENT, candidate['school_id']}:
            candidate.pop('postal_recipient', None)
        else:
            recipient = known.get(recipient_code)
            if (not recipient or recipient.get('postal_recipient') or recipient_code in {old_code, alias_code}
                    or (normalize(recipient.get('branch_type', '')) not in ('', 'main') and not recipient.get('recipient_confirmed'))
                    or not _valid_candidate(recipient, recipient_code, True, require_compatible=False)):
                raise ManualReviewError('Выберите самостоятельного подтверждённого почтового получателя.')
            if any(c.get('postal_recipient', {}).get('school_id') in {old_code, candidate['school_id']} for c in known.values()):
                raise ManualReviewError('Эта карточка уже является получателем других площадок. Сначала измените их связи.')
            candidate['postal_recipient'] = clean_candidate(recipient)
        candidate['recipient_confirmed'] = True
        candidate['recipient_basis'] = comment
    if normalize(candidate.get('branch_type', '')) not in ('', 'main') and not (candidate.get('postal_recipient') or candidate.get('recipient_confirmed')):
        raise ManualReviewError('Укажите почтового получателя филиала или явно подтвердите самостоятельное письмо.')
    if candidate.get('postal_recipient') and any(c.get('postal_recipient', {}).get('school_id') in {old_code, candidate['school_id']} for c in known.values()):
        raise ManualReviewError('Нельзя создать цепочку почтовых получателей.')
    if candidate.get('postal_recipient', {}).get('school_id') in {old_code, candidate['school_id']}:
        raise ManualReviewError('Карточка не может быть собственным связанным получателем.')
    return candidate, old_code


def historical_candidate(result, entries, group_id, code, comment, period):
    """Explicit operator decision for a historical name with no current candidate."""
    import re
    if not isinstance(comment, str) or not comment.strip() or len(comment) > 1000:
        raise ManualReviewError('Укажите документ или иной источник и основание исторической связи.')
    group = next((g for g in result['resolution']['groups'] if g['group_id'] == group_id and not g.get('selected')), None)
    candidate = known_cards(result, entries).get(code) if isinstance(code, str) else None
    if not group or not candidate or not _valid_candidate(candidate, code, True, require_compatible=False):
        raise ManualReviewError('Выберите известную действующую карточку и неподтверждённую группу.')
    records = {r['record_id']: r for r in result['records']}
    members = [records[rid] for rid in group['record_ids']]
    sig = site_signature(candidate)
    if not all(sig[1:3]) or any((normalize(r.get('region', '')), locality_key(r.get('city', ''))) != sig[1:3] for r in members):
        raise ManualReviewError('Для исторической связи должны совпадать установленные регион и населённый пункт.')
    years = {str(r.get('year') or '') for r in members}
    period = str(period or '').strip().replace('–', '-')
    if not period and len(years) == 1:
        period = next(iter(years))
    match = re.fullmatch(r'(\d{4})(?:-(\d{4}))?', period)
    if not match:
        raise ManualReviewError('Укажите период исторического названия: ГГГГ или ГГГГ-ГГГГ.')
    start, end = match[1], match[2] or match[1]
    if start > end or any(not re.fullmatch(r'\d{4}', y) or not start <= y <= end for y in years):
        raise ManualReviewError('Период должен включать год окончания обучения каждой строки группы.')
    return {**clean_candidate(candidate), 'historical_period': [start, end]}


def apply_historical_choice(result, entries, group_id, code, comment, period=''):
    if result.get('identity') != 'school':
        raise ManualReviewError('Исторические связи доступны в режиме карточек.')
    candidate = historical_candidate(result, entries, group_id, code, comment, period)
    return apply_choices(result, entries, [(group_id, candidate, comment, None, None)])


def apply_choice(result, entries, group_id, inn, comment, recipient_code=None, alias_code=None):
    row = next((row for row in review_rows(result) if row['group_id'] == group_id), None)
    by_name = result.get('identity') == 'school'
    candidate = next((c for c in row['options'] if _valid_candidate(c, inn, by_name)), None) if row else None
    if not candidate:
        raise ManualReviewError('Выберите действующего кандидата из списка этой группы.')
    return apply_choices(result, entries, [(group_id, candidate, comment, recipient_code, alias_code)])


def apply_card_relation(result, entries, site_code, recipient_code, alias_code, comment):
    if result.get('identity') != 'school' or not (recipient_code or alias_code):
        raise ManualReviewError('Выберите площадку и тип связи.')
    group = next((g for g in result['resolution']['groups'] if g.get('selected') and
                  g['selected'].get('school_id') == site_code), None)
    if not group:
        raise ManualReviewError('Выберите подтверждённую площадку текущего запуска.')
    return apply_choices(result, entries, [(group['group_id'], group['selected'], comment, recipient_code, alias_code)])


def apply_choices(result, entries, staged):
    updated, saved = deepcopy(result), deepcopy(entries)
    groups = {g['group_id']: g for g in updated['resolution']['groups']}
    records = {r['record_id']: r for r in updated['records']}
    now = datetime.now(timezone.utc).isoformat()
    by_name = result.get('identity') == 'school'
    index = None
    for choice in staged:
        group_id, candidate, comment = choice[:3]
        recipient_code, alias_code = choice[3:] if len(choice) > 3 else (None, None)
        if not isinstance(comment, str) or len(comment) > 1000:
            raise ManualReviewError('Комментарий должен содержать не более 1 000 символов.')
        comment = comment.strip()
        group = groups[group_id]
        original = deepcopy(candidate)
        historical_period = original.pop('historical_period', None)
        if historical_period:
            candidate = deepcopy(original)
        if by_name:
            if index is None:
                index = CardIndex(saved)
            candidate = index.resolve(candidate)
            candidate, old_code = _prepare_choice(updated, saved, candidate, comment, recipient_code, alias_code)
        historical_name = bool(historical_period or
                               (group.get('selected') and (group.get('manual_evidence') or {}).get('historical_period')))
        if by_name and any(incompatible_candidate(records[rid], candidate, historical_name=historical_name)
                           for rid in group['record_ids']):
            raise ManualReviewError('У выбранной организации несовместимый тип или программа.')
        if by_name and not unit_confirmed(candidate) and any(
            university_unit(records[rid], candidate) for rid in group['record_ids']
        ):
            raise ManualReviewError(
                'Сначала подтвердите площадку и почтового адресата подразделения вуза.'
            )
        decision = {('school_id' if by_name else 'inn'): candidate_key(candidate, by_name), 'candidate': deepcopy(candidate),
                    'comment': comment, 'reviewed_at': now}
        targets = [group]
        if by_name:
            code = decision['school_id']
            old_entries = [_card_entry(saved, c) for c in {old_code, code}]
            aliases, source_aliases = [], []
            for entry in old_entries:
                for item in entry.get('site_aliases', []):
                    _append_unique(aliases, deepcopy(item))
                for item in entry.get('source_aliases', []):
                    _append_unique(source_aliases, deepcopy(item))
                if entry.get('candidate') and not same_site(entry['candidate'], candidate):
                    _append_unique(aliases, _alias(entry['candidate'], {}, comment))
            if alias_code and alias_code != old_code:
                previous = known_cards(updated, saved)[alias_code]
                previous_years = {str(r.get('year') or '') for g in groups.values() if g.get('selected') and g['selected'].get('school_id') == alias_code for r in (records[rid] for rid in g['record_ids'])}
                previous_years.update(str(item.get('year') or '') for item in _card_entry(saved, alias_code).get('source_aliases', []))
                for year in sorted(previous_years - {''}) or ['']:
                    _append_unique(aliases, _alias(previous, {'year': year}, comment))
            # Update every selected group for this same card, including a card explicitly superseded by an alias.
            if recipient_code or alias_code:
                targets += [g for g in groups.values() if g is not group and g.get('selected') and
                            g['selected'].get('school_id') in {old_code, code}]
            for target in targets:
                for rid in target['record_ids']:
                    record = records[rid]
                    variant = _alias({**original, 'candidate_name': record.get('name', ''),
                                      'region': record.get('region', ''), 'city': record.get('city', ''),
                                      'address': record.get('school_address_raw') or original.get('address', '')}, record, comment)
                    if historical_period:
                        variant.update(valid_from_year=historical_period[0], valid_to_year=historical_period[1],
                                       historical=True, input_address=record.get('school_address_raw', ''),
                                       education_kind=record.get('education_kind', ''), reviewed_at=now,
                                       evidence=decision_evidence(candidate, comment))
                    _append_unique(source_aliases, variant)
            decision.update(evidence=decision_evidence(candidate, comment), site_aliases=aliases, source_aliases=source_aliases)
            if historical_period:
                decision['evidence']['historical_period'] = historical_period
            if recipient_code:
                decision['evidence']['recipient_code'] = candidate.get('postal_recipient', {}).get('school_id', code)
            if alias_code:
                decision['evidence']['previous_card_code'] = alias_code
            if recipient_code or alias_code:
                index = None
            # Preserve evidence attached to older source decisions; update only the canonical card and link.
            for key, item in list(saved.items()):
                if item.get('school_id') in {old_code, code}:
                    if key.startswith(CARD_PREFIX):
                        del saved[key]
                    else:
                        saved[key] = {**item, 'school_id': code, 'candidate': deepcopy(candidate)}
                elif item.get('candidate', {}).get('postal_recipient', {}).get('school_id') in {old_code, code}:
                    item['candidate']['postal_recipient'] = deepcopy(candidate)
            saved[CARD_PREFIX + code] = deepcopy(decision)
            decision.pop('site_aliases')
            decision.pop('source_aliases')
            for other in groups.values():
                selected = other.get('selected') or {}
                if selected.get('postal_recipient', {}).get('school_id') in {old_code, code}:
                    selected['postal_recipient'] = deepcopy(candidate)
        decision['candidate'].pop('group_id', None)
        for target in targets:
            target_decision = decision
            if by_name and target.get('manual_decision') and (alias_code or recipient_code):
                # Изменение адресата не заменяет основание выбора учреждения или период его названия.
                prior = target.get('manual_evidence') or decision_evidence(
                    target['selected'], target.get('manual_comment', ''))
                target_decision = {**decision, 'evidence': {**prior, 'card_relation': decision['evidence']},
                                   'comment': target.get('manual_comment', ''),
                                   'reviewed_at': target.get('manual_reviewed_at') or now}
            for rid in target['record_ids']:
                saved[manual_key(records[rid], by_name)] = deepcopy(target_decision)
            selected = dict(deepcopy(candidate), group_id=target['group_id']) if by_name else deepcopy(candidate)
            target.update(selected=selected, status='ПРОВЕРЕНО', decision_reason='ПРОВЕРЕНО',
                          review_candidate=None, manual_decision=True,
                          manual_comment=target_decision['comment'], manual_reviewed_at=target_decision['reviewed_at'])
            for field in ('processing_source', 'processing_error', 'unprocessed_rows', 'processing_message', 'stale_school_id', 'review_blockers'):
                target.pop(field, None)
            if by_name:
                target['manual_evidence'] = deepcopy(target_decision['evidence'])
            if selected not in updated['resolution']['candidates']:
                updated['resolution']['candidates'].append(deepcopy(selected))
    updated['manual_import'] = {'imported': len(staged), 'reviewed_at': now}
    if by_name:
        updated['known_cards'] = card_rows(updated, saved)
    return updated, saved
