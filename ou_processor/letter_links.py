"""Обоснованные связи нерешённых исходных строк с подтверждёнными письмами."""

from collections import defaultdict
from copy import deepcopy
from datetime import datetime, timezone
from difflib import SequenceMatcher
import hashlib

from .education_program import incompatible_candidate
from .geography import address_localities, locality_key
from .normalization import institution_type, normalize, numbers
from .school_identity import candidate_key, postal_candidate, school_name_key, INCOMPATIBLE_REASONS


def _geography(candidate):
    places = address_localities(candidate.get('address', candidate.get('school_address_raw', '')))
    city = locality_key(candidate.get('city', ''))
    if len(places) > 1 or (places and city and city not in places):
        return '', ''
    return locality_key(candidate.get('region', '')), next(iter(places), city)


def _name_key(name):
    return school_name_key(name), numbers(name, implied=True)


def _reason(record, candidate, *, in_pool=False, variant=None):
    if candidate.get('legal_status') not in {'ACTIVE', 'Действующее'}:
        return ''
    if any('КОНФЛИКТ' in flag for flag in record.get('flags', [])):
        return ''
    geo = _geography(record)
    if not all(geo) or geo != _geography(candidate):
        return ''
    historical = bool(variant and variant.get('historical_period'))
    if historical:
        start, end = variant['historical_period']
        if not start <= str(record.get('year', '')) <= end:
            return ''
    if incompatible_candidate(record, candidate, historical_name=historical):
        return ''
    if not variant and INCOMPATIBLE_REASONS.intersection(candidate.get('reasons', [])):
        return ''
    source, official = school_name_key(record.get('name', '')), school_name_key(candidate.get('candidate_name', ''))
    source_numbers = numbers(record.get('name', ''), implied=True)
    if source_numbers and source_numbers != numbers(candidate.get('candidate_name', ''), implied=True) and not variant:
        return ''
    if variant:
        return 'Подтверждённый вариант названия; ' + variant['basis']
    if source and source == official:
        return 'Совпали полное название, тип, регион и населённый пункт'
    if source_numbers and institution_type(record.get('name', '')) == 'ШКОЛА':
        return 'Совпали полный номер школы, совместимый тип, регион и населённый пункт'
    prefix = normalize(record.get('name', ''))
    full = normalize(candidate.get('candidate_name', ''))
    if ('ПОДОЗРЕНИЕ_НА_ОБРЕЗКУ' in record.get('flags', []) and len(prefix) >= 100
            and len(prefix.split()) >= 11 and full.startswith(prefix) and len(full) > len(prefix)):
        return 'Длинный обрезанный префикс, совместимый тип и география совпали'
    if in_pool and source and SequenceMatcher(None, source, official, autojunk=False).ratio() >= .8:
        return 'Адресат есть среди кандидатов; близкое название, тип и география совпали'
    return ''


def pending_letter_links(result):
    """Одна связь на пару исходная строка/получатель, включая конкурирующих адресатов."""
    if result.get('identity') != 'school':
        return {}
    records = {r['record_id']: r for r in result['records']}
    groups = result['resolution']['groups']
    confirmed, variants = {}, defaultdict(list)
    for group in groups:
        candidate = group.get('selected')
        if not candidate:
            continue
        recipient = candidate_key(postal_candidate(candidate), True)
        confirmed[candidate_key(candidate, True)] = (recipient, candidate)
        evidence = group.get('manual_evidence') or {}
        if group.get('manual_decision') and evidence.get('basis'):
            for rid in group['record_ids']:
                variants[_name_key(records[rid]['name'])].append((recipient, candidate, evidence))
    confirmed_recipients = {value[0] for value in confirmed.values()}
    by_geo = defaultdict(list)
    by_number = defaultdict(list)
    for recipient, candidate in confirmed.values():
        geo = _geography(candidate)
        by_geo[geo].append((recipient, candidate))
        by_number[geo, numbers(candidate.get('candidate_name', ''), implied=True)].append((recipient, candidate))
    pools = defaultdict(list)
    for candidate in result['resolution'].get('candidates', []):
        pools[candidate['group_id']].append(candidate)
    rejected = {(d['record_id'], d['recipient_code']) for d in result.get('letter_link_decisions', [])
                if d.get('action') == 'rejected'}
    related = defaultdict(dict)
    for group in groups:
        if group.get('selected'):
            continue
        pool = pools[group['group_id']]
        for rid in dict.fromkeys(group['record_ids']):
            record = records[rid]
            name_key = _name_key(record['name'])
            known = (by_number.get((_geography(record), name_key[1]), []) if name_key[1]
                     else by_geo.get(_geography(record), []))
            options = [(recipient, candidate, False, None)
                       for recipient, candidate in known]
            for candidate in pool:
                recipient = candidate_key(postal_candidate(candidate), True)
                if recipient in confirmed_recipients:
                    options.append((recipient, candidate, True, None))
            for recipient, candidate, evidence in variants.get(name_key, []):
                options.append((recipient, candidate, False, evidence))
            for recipient, candidate, in_pool, variant in options:
                if (rid, recipient) in rejected:
                    continue
                reason = _reason(record, candidate, in_pool=in_pool, variant=variant)
                if not reason:
                    continue
                choice = deepcopy(candidate)
                if variant and variant.get('historical_period'):
                    choice['historical_period'] = variant['historical_period']
                code = candidate_key(candidate, True)
                option = {'candidate_code': code, 'name': candidate.get('candidate_name', ''),
                          'address': candidate.get('address', ''), 'source': candidate.get('source', '')}
                if rid in related[recipient]:
                    row = related[recipient][rid]
                    if code not in row['choices']:
                        row['choices'][code] = choice
                        row['options'].append(option)
                    continue
                related[recipient][rid] = {
                    'record_id': rid, 'group_id': group['group_id'], 'recipient_code': recipient,
                    'candidate_code': candidate_key(candidate, True), 'reason': reason, 'candidate': choice,
                    'choices': {code: choice}, 'options': [option],
                    **{key: record.get(key, '') for key in ('name', 'source_file', 'source_sheet', 'source_row',
                                                           'student_name', 'personal_file_number')},
                }
    return {code: list(rows.values()) for code, rows in related.items() if rows}


def apply_letter_link(result, entries, record_id, recipient_code, action, basis, candidate_code=None):
    """Подтверждение относится только к выбранной строке, отказ — только к одной связи."""
    from .manual_review import apply_choices, manual_key, ManualReviewError

    if not isinstance(basis, str) or not basis.strip() or len(basis) > 1000:
        raise ManualReviewError('Укажите основание решения (от 1 до 1 000 символов).')
    if (not isinstance(record_id, str) or not isinstance(recipient_code, str)
            or not isinstance(action, str) or action not in {'confirmed', 'rejected'}):
        raise ManualReviewError('Выберите исходную строку, адресата и действие.')
    link = next((link for link in pending_letter_links(result).get(recipient_code, [])
                 if link['record_id'] == record_id), None)
    if not link:
        raise ManualReviewError('Связь уже разобрана или отсутствует. Обновите результат.')
    if action == 'confirmed':
        if candidate_code is None and len(link['choices']) == 1:
            candidate_code = link['candidate_code']
        if not isinstance(candidate_code, str) or candidate_code not in link['choices']:
            raise ManualReviewError('Выберите подтверждаемую площадку из вариантов этой строки.')
    updated = deepcopy(result)
    group = next(g for g in updated['resolution']['groups'] if g['group_id'] == link['group_id'])
    if action == 'confirmed':
        if len(group['record_ids']) > 1:
            old_id = group['group_id']
            new_id = old_id + '-R-' + hashlib.sha256(record_id.encode()).hexdigest()[:12]
            group['record_ids'].remove(record_id)
            split = dict(deepcopy(group), group_id=new_id, record_ids=[record_id])
            updated['resolution']['groups'].append(split)
            updated['resolution']['candidates'].extend(
                [dict(deepcopy(c), group_id=new_id) for c in updated['resolution']['candidates'] if c['group_id'] == old_id])
            for base in updated.get('groups', []):
                if base['group_id'] == old_id:
                    base['record_ids'].remove(record_id)
                    base['row_count'] = len(base['record_ids'])
                    updated['groups'].append(dict(deepcopy(base), group_id=new_id, record_ids=[record_id], row_count=1))
                    break
            record = next(r for r in updated['records'] if r['record_id'] == record_id)
            record['group_id'] = new_id
            group = split
        candidate = dict(link['choices'][candidate_code], group_id=group['group_id'])
        updated, saved = apply_choices(updated, entries, [(group['group_id'], candidate, basis.strip(), None, None)])
        selected = next(g['selected'] for g in updated['resolution']['groups'] if g['group_id'] == group['group_id'])
        if candidate_key(postal_candidate(selected), True) != recipient_code:
            raise ManualReviewError('Почтовый получатель изменился. Сначала обновите связь площадки и повторите проверку.')
        # Это решение по исходной строке; не превращать его в подтверждение всех
        # остальных строк с тем же текстом при следующем поиске по остатку.
        record = next(r for r in updated['records'] if r['record_id'] == record_id)
        key = manual_key(record, True)
        if key in entries:
            saved[key] = deepcopy(entries[key])
        else:
            saved.pop(key, None)
    else:
        saved = None
    updated.setdefault('letter_link_decisions', []).append({
        'record_id': record_id, 'recipient_code': recipient_code, 'action': action,
        'candidate_code': candidate_code or '', 'basis': basis.strip(), 'reason': link['reason'],
        'recipient_name': postal_candidate(link['candidate']).get('candidate_name', ''),
        **{key: link[key] for key in ('source_file', 'source_sheet', 'source_row')},
        'reviewed_at': datetime.now(timezone.utc).isoformat(),
    })
    return updated, saved
