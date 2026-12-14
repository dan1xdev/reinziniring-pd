"""Консервативная география: явные названия и расширяемый справочник регионов и городов."""

import re

from .normalization import normalize, text


_LOCALITY = re.compile(
    r"^(?:г\.|г\s+|город\s+|пос(?:[её]лок|\.)\s*|пгт\.?\s+|село\s+|с\.\s*|деревня\s+|д\.\s*|станица\s+|ст-ца\s+)"
    r"\s*([а-яё][а-яё\- ]*?)\s*$", re.IGNORECASE
)


def address_localities(value):
    """Населённые пункты из явно размеченных частей адреса."""
    found = set()
    for part in re.split(r"[,;\n]", text(value)):
        part = re.sub(r"^\s*\d{6}\s+", "", part).strip()
        match = _LOCALITY.fullmatch(part)
        if match:
            found.add(normalize(match[1]))
    return found


def locality_key(value):
    match = _LOCALITY.fullmatch(text(value))
    return normalize(match[1] if match else value)


def matching_cities(value, cities):
    key = locality_key(value)
    return {city for city, details in cities.items() if key and any(
        key == locality_key(alias) for alias in (city, *details.get("explicit_aliases", [])))}


def address_cities(value, cities):
    localities = address_localities(value)
    for part in re.split(r"[,;\n]", text(value)):
        part = re.sub(r"^\s*\d{6}\s+", "", part).strip()
        localities.update(locality_key(city) for city in matching_cities(part, cities))
    return localities


def matches(value, entries):
    value = " " + normalize(value) + " "
    return {name for name, aliases in entries.items()
            if any(" " + normalize(alias) + " " in value for alias in [name, *aliases])}


def extract_geography(record, config):
    region_evidence, city_evidence = [], []
    regions = config.get("regions", {})
    cities = config.get("cities", {})

    unknown_region = False
    fields_to_check = [
        ("region_raw", "поле"),
        ("location_raw", "местонахождение"),
        ("school_address_raw", "адрес"),
        ("name", "название")
    ]

    for field, source in fields_to_check:
        raw = record.get(field, "")
        if not raw:
            continue
        if field == "region_raw":
            expected = locality_key(raw)
            known = {region for region, aliases in regions.items()
                     if any(expected == locality_key(alias) for alias in (region, *aliases))}
            unknown_region = not known
            for region in sorted(known or {text(raw)}):
                region_evidence.append({"value": region, "source": source})
            continue
        locality = address_localities(raw) if field in {"location_raw", "school_address_raw"} else set()
        for region in sorted(matches(raw, regions)):
            region_evidence.append({"value": region, "source": source})
        for value in sorted(locality):
            known = matching_cities(value, cities)
            resolved = next(iter(known)) if len(known) == 1 else value
            city_evidence.append({"value": resolved, "source": source})
        if field == "name":
            known_cities = {city for city, details in cities.items()
                            if matches(raw, {city: details.get("explicit_aliases", [])}) and any(
                                re.search(pattern, normalize(raw)) for pattern in details.get("name_patterns", []))}
        else:
            parts = locality or {part.strip() for part in re.split(r"[,;\n]", raw)}
            known_cities = {city for part in parts for city in matching_cities(part, cities)}
        for city in known_cities:
            details = cities[city]
            city_evidence.append({"value": city, "source": source})
            if details.get("region"):
                region_evidence.append({"value": details["region"],
                                        "source": source + ":город из словаря"})

    explicit_city = text(record.get("city_raw"))
    if explicit_city:
        matched = matching_cities(explicit_city, cities)
        if len(matched) == 1:
            matched_city = next(iter(matched))
            city_evidence.append({"value": matched_city, "source": "поле"})
            if cities[matched_city].get("region"):
                region_evidence.append({"value": cities[matched_city]["region"],
                                        "source": "поле:город из словаря"})
        else:
            city_evidence.append({"value": normalize(explicit_city), "source": "поле"})

    region_values = {item["value"] for item in region_evidence}
    city_values = {item["value"] for item in city_evidence}
    flags = []
    if len(region_values) > 1:
        flags.append("КОНФЛИКТ_РЕГИОНА")
    if len(city_values) > 1:
        flags.append("КОНФЛИКТ_ГОРОДА")

    region = next(iter(region_values)) if len(region_values) == 1 and not unknown_region else ""
    city = next(iter(city_values)) if len(city_values) == 1 else ""
    if not region:
        flags.append("РЕГИОН_НЕ_ОПРЕДЕЛЕН")
    if not city:
        flags.append("ГОРОД_НЕ_ОПРЕДЕЛЕН")

    return {
        "region": region,
        "city": city,
        "region_evidence": region_evidence,
        "city_evidence": city_evidence,
        "geo_flags": flags
    }
