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
    'НЕПОЛНАЯ_ВЫДАЧА': 'Реестр вернул неполный список кандидатов.',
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
    return re.sub(r"^\d{6}\s+", "", normalize(value))


def school_id(candidate):
    name = candidate.get("candidate_name", "")
    regions = normalize(candidate.get("region", ""))
    address = address_key(candidate.get("address", ""))
    cities = address_localities(candidate.get("address", ""))
    city = next(iter(cities)) if len(cities) == 1 else locality_key(candidate.get("city", ""))
    branch = normalize(candidate.get("branch_type", ""))
    parts = (school_name_key(name), institution_type(name), " ".join(numbers(name)),
             regions, city, address, "" if branch == "main" else branch)
    return "OU-" + hashlib.sha256("\x1f".join(parts).encode()).hexdigest()[:16]


def candidate_key(candidate, by_name):
    return (candidate.get("school_id") or school_id(candidate)) if by_name else candidate.get("candidate_inn", "")
