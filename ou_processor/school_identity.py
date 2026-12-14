"""Ключи организаций по названию, типу, номеру и географии."""

import hashlib
import re

from .geography import address_localities, locality_key
from .normalization import expanded_key, institution_type, normalize, numbers


INCOMPATIBLE_REASONS = frozenset({
    'НОМЕР_НЕ_СОВПАЛ', 'REGION_НЕ_СОВПАЛ', 'CITY_НЕ_СОВПАЛ',
    'ТИП_НЕ_СОВПАЛ', 'НЕСОВМЕСТИМЫЙ_ТИП',
})


def school_name_key(name):
    name = expanded_key(name)
    return re.sub(r"\bсредняя общеобразовательная школа\b", "школа", name)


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


def postal_candidate(candidate, by_name=True):
    return candidate.get('postal_recipient', candidate) if by_name and candidate else candidate
