"""Ключи организаций по названию, типу, номеру и географии."""

import hashlib
import re

from .geography import address_localities, locality_key
from .normalization import expanded_key, institution_type, normalize, numbers


INCOMPATIBLE_REASONS = frozenset({
    'НОМЕР_НЕ_СОВПАЛ', 'REGION_НЕ_СОВПАЛ', 'CITY_НЕ_СОВПАЛ',
    'ТИП_НЕ_СОВПАЛ', 'НЕСОВМЕСТИМЫЙ_ТИП',
})


def school_name_key(name, config=None):
    name = expanded_key(name, config)
    return re.sub(r"\bсредняя общеобразовательная школа\b", "школа", name)


_REVIEW_REASONS = {
    'НОМЕР_НЕ_СОВПАЛ': 'Полный номер учреждения не совпадает.',
    'НАСЕЛЁННЫЙ_ПУНКТ_НЕ_ОПРЕДЕЛЁН': 'У исходной записи не определён населённый пункт.',
    'РЕГИОН_НЕ_ОПРЕДЕЛЕН': 'У исходной записи не определён регион.',
    'CITY_НЕ_СОВПАЛ': 'Населённые пункты в источниках расходятся.',
    'REGION_НЕ_СОВПАЛ': 'Регионы в источниках расходятся.',
    'CITY_НЕ_ПОДТВЕРЖДЁН': 'У кандидата не подтверждён населённый пункт.',
    'REGION_НЕ_ПОДТВЕРЖДЁН': 'У кандидата не подтверждён регион.',
    'НЕПОЛНАЯ_ВЫДАЧА': 'Источник вернул неполный список кандидатов.',
    'РАСХОЖДЕНИЕ_СТАТУСОВ': 'Источники указывают разные статусы учреждения.',
    'АДРЕС_КОРПУСА_ТРЕБУЕТ_ПРОВЕРКИ': 'Адрес или индекс в источниках расходятся либо требуют уточнения.',
    'НЕСКОЛЬКО_ПЛОЩАДОК': 'Почтовый адресат общий, но исходная запись подходит нескольким площадкам.',
    'НЕСКОЛЬКО_ПОЧТОВЫХ_АДРЕСАТОВ': 'Найдено несколько возможных почтовых адресатов.',
    'ПОЧТОВЫЙ_АДРЕСАТ_НЕ_ПОДТВЕРЖДЁН': 'У кандидата нет одного подтверждённого адреса доставки.',
    'ВАРИАНТ_НАЗВАНИЯ_НЕ_ПОДТВЕРЖДЁН': 'Название не подтверждено полным или сокращённым названием из источника.',
    'ТИП_ИЛИ_ПРОГРАММА_НЕ_ПОДТВЕРЖДЕНЫ': 'Тип учреждения или образовательная программа не подтверждены.',
    'НЕСОВМЕСТИМЫЙ_ТИП': 'Тип найденных учреждений не подходит.',
    'НЕДЕЙСТВУЮЩАЯ_ЗАПИСЬ': 'Запись источника не действует.',
    'ПРОТИВОРЕЧИЕ_В_ИСТОЧНИКЕ': 'В исходной записи есть противоречивые сведения.',
}


def describe_review_reasons(reasons):
    return "\n".join(_REVIEW_REASONS.get(reason, reason) for reason in dict.fromkeys(reasons))


def address_key(value):
    parts = re.split(r"(?<=\d)\s*([/–—-])\s*(?=\d)", str(value or ""))
    separators = {"/": "/", "-": "-", "–": "-", "—": "-"}
    key = "".join(separators[part] if part in separators else normalize(part) for part in parts)
    return re.sub(r"^\d{6}\s+", "", key)


def school_id(candidate):
    name = candidate.get("candidate_name", "")
    regions = normalize(candidate.get("region", ""))
    address = address_key(candidate.get("address", ""))
    cities = address_localities(candidate.get("address", ""))
    city = next(iter(cities)) if len(cities) == 1 else locality_key(candidate.get("city", ""))
    branch = normalize(candidate.get("branch_type", ""))
    school_numbers = numbers(name)
    if not school_numbers:
        school_numbers = tuple(n for n in numbers(name, implied=True) if "/" in n or "-" in n)
    parts = (school_name_key(name), institution_type(name), " ".join(school_numbers),
             regions, city, address, "" if branch == "main" else branch)
    return "OU-" + hashlib.sha256("\x1f".join(parts).encode()).hexdigest()[:16]


def candidate_key(candidate, by_name):
    return (candidate.get("school_id") or school_id(candidate)) if by_name else candidate.get("candidate_inn", "")


def postal_candidate(candidate, by_name=True):
    return candidate.get('postal_recipient', candidate) if by_name and candidate else candidate
