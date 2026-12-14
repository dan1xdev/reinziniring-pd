"""Проверка совместимости образовательной программы в поиске и ручной сверке."""
import re

from .normalization import institution_type, normalize


VOCATIONAL = {'начальное профессиональное', 'среднее профессиональное'}
KNOWN_LEVELS = VOCATIONAL | {'основное общее', 'среднее общее'}


def program_matches(record, candidate):
    level = normalize(record.get('education_kind') or record.get('education')).removesuffix(' образование')
    return level in KNOWN_LEVELS and any(
        normalize(value).removesuffix(' образование') == level
        for value in (candidate.get('education_levels') or []) if isinstance(value, str)
    )


def university_unit(record, candidate):
    if normalize(record.get('education_kind')) not in VOCATIONAL:
        return False
    name = normalize(candidate.get('candidate_name'))
    return (bool({'ПОДРАЗДЕЛЕНИЕ_ВУЗА', 'ВОЗМОЖНОЕ_ПОДРАЗДЕЛЕНИЕ_ВУЗА'} & set(record.get('flags', [])))
            or bool(re.search(r'университет|институт|высшего образова|академи', name)))


def unit_confirmed(candidate):
    return bool(candidate.get('address') and
                (candidate.get('recipient_confirmed') or candidate.get('postal_recipient')))


def school_kind(name):
    value = normalize(name)
    if re.search(r'\bдошкольн\w*\b|\bдетск\w*\s+сад\w*\b', value):
        return 'ДОШКОЛЬНОЕ'
    for kind, pattern in (('ГИМНАЗИЯ', r'\bгимнази\w*\b'),
                          ('ЛИЦЕЙ', r'\bлице\w*\b'),
                          ('ШКОЛА', r'\b(?:школ\w*|сош|сш|оош)\b')):
        if re.search(pattern, value):
            return kind
    return ''


def incompatible_candidate(record, candidate, config=None, *, historical_name=False):
    name = candidate.get('candidate_name') or ''
    short = candidate.get('short_name') or ''
    target = normalize(name + ' ' + short)

    if re.search(r'профсоюз|местная общественная организация', target):
        return True

    level = normalize(record.get('education_kind') or '')
    licensed_levels = candidate.get('education_levels') or []
    matches_level = program_matches(record, candidate)
    if level in KNOWN_LEVELS and licensed_levels and not matches_level:
        return True

    preschool = re.search(
        r'\b(?:детск\w*\s+сад\w*|дошкольн\w*|мбдоу|мадоу|гбдоу|гадоу|мкдоу|доу)\b',
        target,
    )
    additional = re.search(
        r'дополнительного образования|музыкальн|школа искусств|спортивн|художественн',
        target,
    )
    source_type = institution_type(record['name'], config)
    source_kind = school_kind(record['name'])
    school_input = source_type == 'ШКОЛА' or level in {'основное общее', 'среднее общее'}

    if university_unit(record, candidate) and not matches_level:
        return True
    if preschool or (school_input and additional):
        return not matches_level

    general_schools = {'ШКОЛА', 'ГИМНАЗИЯ', 'ЛИЦЕЙ'}
    for label in (name, short):
        target_type = institution_type(label, config)
        target_kind = school_kind(label)
        renamed_school = historical_name and source_kind in general_schools and target_kind in general_schools
        if source_type and target_type and source_type != target_type:
            return True
        if source_type == 'ШКОЛА' and source_kind and target_kind and source_kind != target_kind and not renamed_school:
            return True
    return False
