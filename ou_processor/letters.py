
from collections import defaultdict
import re
import unicodedata

from .name_forms import name_version, source_recipient
from .normalization import ABBREVIATIONS, normalize
from .school_identity import candidate_key, school_name_key, INCOMPATIBLE_REASONS, postal_candidate


LETTER_COLUMNS = [
    ("letter_number", "Номер письма"),
    ("official_name", "Официальное название"),
    ("genitive_name", "Название в родительном падеже"),
    ("postal_code", "Почтовый индекс"),
    ("address", "Адрес без индекса"),
    ("region", "Регион"),
    ("students", "Поступившие"),
    ("student_count", "Количество поступивших"),
    ("match_status", "Статус сопоставления"),
    ("status", "Готовность"),
    ("inn", "ИНН"),
    ("ogrn", "ОГРН"),
    ("source_names", "Варианты исходного названия"),
    ("flags", "Признаки риска"),
    ("operator_comment", "Комментарий оператора"),
    ("letter_type", "Вид письма"),
    ("mailing_address", "Адрес для письма"),
    ("source", "Источник"),
    ("source_url", "Ссылка на источник"),
    ("letter_fragment", "Текст для письма"),
    ("checks", "Причины проверки"),
    ("source_record_ids", "Исходные записи"),
    ("files", "Номера личных дел"),
]


def _value(value):
    return "" if value is None else " ".join(str(value).split())


def _normalized(value):
    return " ".join(
        re.findall(r"\w+", _value(value).casefold().replace("ё", "е"))
    )


def valid_inn(value):
    inn = _value(value)

    if not inn.isascii() or not inn.isdecimal():
        return False

    if len(inn) not in (10, 12):
        return False

    digits = list(map(int, inn))

    def check_digit(weights):
        return sum(
            digit * weight
            for digit, weight in zip(digits, weights)
        ) % 11 % 10

    if len(inn) == 10:
        return check_digit(
            (2, 4, 10, 3, 5, 9, 4, 6, 8)
        ) == digits[9]

    return (
        check_digit(
            (7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
        ) == digits[10]
        and check_digit(
            (3, 7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
        ) == digits[11]
    )


def valid_postal_code(value):
    code = _value(value)
    return bool(re.fullmatch(r"[0-9]{6}", code))


def postal_details(candidate):
    address = _value(candidate.get("address"))
    explicit = _value(candidate.get("postal_code"))
    notes = []

    indices = re.findall(
        r"(?<!\d)[0-9]{6}(?!\d)", address
    )
    unique_indices = set(indices)

    if explicit and not valid_postal_code(explicit):
        notes.append("Некорректный индекс в источнике")

    if len(unique_indices) > 1:
        notes.append("В адресе обнаружены разные индексы")

    if (
        valid_postal_code(explicit)
        and unique_indices
        and unique_indices != {explicit}
    ):
        notes.append("Индексы в источниках не совпадают")

    code = ""

    if valid_postal_code(explicit):
        code = explicit
    elif len(unique_indices) == 1:
        code = next(iter(unique_indices))

    if notes:
        code = ""

    cleaned = re.sub(
        r"^\s*(?:Россия|Российская Федерация)\s*,?\s*",
        "",
        address,
        flags=re.I,
    )

    cleaned = re.sub(
        r"^\s*[0-9]{6}\s*,?\s*",
        "",
        cleaned,
    )

    cleaned = re.sub(
        r"^\s*(?:Россия|Российская Федерация)\s*,?\s*",
        "",
        cleaned,
        flags=re.I,
    )

    cleaned = re.sub(r"\s*,\s*", ", ", cleaned)
    cleaned = cleaned.strip(" ,")

    if re.match(r"^[0-9]{6}(?:\s|,|$)", cleaned):
        cleaned = re.sub(
            r"^[0-9]{6}\s*,?\s*",
            "",
            cleaned,
        )

    if not cleaned:
        notes.append("Отсутствует адрес организации")

    if not valid_postal_code(code):
        notes.append("Нет подтверждённого шестизначного индекса")

    return code, cleaned, sorted(set(notes))


_ABBREVIATIONS = {
    "ГБОУ", "ГБПОУ", "МБОУ", "МАОУ",
    "МКОУ", "МОУ", "ФГБОУ", "ФГАОУ",
    "АНО", "НОУ", "ОУ", "СПО",
    "РФ", "РАН", "МГУ", "СПБГУ",
} | {word.upper() for word in ABBREVIATIONS if word not in {"им", "им."}}

_GEOGRAPHY = {
    "москвы": "Москвы",
    "москва": "Москва",
    "россии": "России",
    "российской": "Российской",
    "федерации": "Федерации",
    "санкт-петербурга": "Санкт-Петербурга",
    "тверской": "Тверской",
    "орловской": "Орловской",
    "свердловской": "Свердловской",
}


def _repair_uppercase(name):
    words = re.findall(
        r"[А-Яа-яЁёA-Za-z]+(?:-[А-Яа-яЁёA-Za-z]+)*",
        name,
    )

    ordinary = [
        word for word in words
        if word.upper() not in _ABBREVIATIONS
    ]

    all_caps = (
        any(len(word) > 1 for word in ordinary)
        and all(word.isupper() for word in words)
    )

    if not all_caps:
        return name, False

    name = name.lower()
    name = name[0].upper() + name[1:]

    for word, replacement in _GEOGRAPHY.items():
        name = re.sub(
            rf"(?<!\w){word}(?!\w)",
            replacement,
            name,
            flags=re.I,
        )

    for abbr in _ABBREVIATIONS:
        name = re.sub(
            rf"(?<!\w){abbr.casefold()}(?!\w)",
            abbr,
            name,
            flags=re.I,
        )

    name = re.sub(
        r"«\s*([а-яёa-z])",
        lambda match: "«" + match.group(1).upper(),
        name,
    )

    name = re.sub(
        r"(\b(?:имени|им\.)\s+)((?:[а-яё]\.\s*)+)([а-яё-]+)",
        lambda match: match[1] + match[2].upper() + match[3].title(),
        name,
    )
    return name, True


def _quote_details(name):
    # Внешние кавычки — ёлочки, вложенные — лапки; незакрытые пары закрываем в конце.
    result, opened = [], []
    nested = unbalanced = False
    for index, char in enumerate(name):
        if char not in '«»„“”"':
            result.append(char)
            continue
        if char in '«„':
            opening = True
        elif char in '»”' or (char == '“' and opened and opened[-1] == '„'):
            opening = False
        else:
            following = name[index + 1:index + 2]
            opening = not opened or (index > 0 and name[index - 1].isspace()
                                     and bool(following) and following.isalnum())
        if opening:
            nested = nested or bool(opened)
            result.append('«' if len(opened) % 2 == 0 else '„')
            opened.append(char)
        elif opened:
            opened.pop()
            result.append('»' if len(opened) % 2 == 0 else '“')
        else:
            unbalanced = True
            result.append(char)
    unbalanced = unbalanced or bool(opened)
    while opened:
        opened.pop()
        result.append('»' if len(opened) % 2 == 0 else '“')
    return ''.join(result), nested, unbalanced


def official_typography(value):
    name = unicodedata.normalize("NFC", _value(value))

    name, _, _ = _quote_details(name)

    name = re.sub(r"\s*№\s*(?=\d)", " № ", name)
    name = re.sub(r"\s+([,.;:»“])", r"\1", name)
    name = re.sub(r"([«„])\s+", r"\1", name)
    name = re.sub(r"\s+", " ", name).strip()

    name, adjusted = _repair_uppercase(name)

    if name and name[0].islower():
        name = name[0].upper() + name[1:]

    name = re.sub(
        r"«([а-яё])",
        lambda match: "«" + match.group(1).upper(),
        name,
    )

    return name, adjusted


# Совпадение окончания не подтверждает склонение: например, «хорошая» → «хорошей».
# Автоматически используем только проверенные формы типовых названий.
_GENITIVE_ADJECTIVES = {
    "муниципальное": "муниципального",
    "государственное": "государственного",
    "федеральное": "федерального",
    "бюджетное": "бюджетного",
    "автономное": "автономного",
    "казенное": "казенного",
    "казённое": "казённого",
    "частное": "частного",
    "негосударственное": "негосударственного",
    "образовательное": "образовательного",
    "общеобразовательное": "общеобразовательного",
    "профессиональное": "профессионального",
    "дошкольное": "дошкольного",
    "государственная": "государственной",
    "автономная": "автономной",
    "муниципальная": "муниципальной",
    "бюджетная": "бюджетной",
    "образовательная": "образовательной",
    "некоммерческая": "некоммерческой",
    "нетиповая": "нетиповой",
    "нетиповое": "нетипового",
    "многопрофильный": "многопрофильного",
    "образовательный": "образовательного",
    "краевое": "краевого",
    "областное": "областного",
    "частная": "частной",
    "средняя": "средней",
    "основная": "основной",
    "начальная": "начальной",
    "общеобразовательная": "общеобразовательной",
    "казенная": "казенной",
    "казённая": "казённой",
    "коррекционное": "коррекционного",
    "республиканское": "республиканского",
    "общеобразовательный": "общеобразовательного",
    "профессиональный": "профессионального",
    "политехнический": "политехнического",
    "педагогический": "педагогического",
    "технологический": "технологического",
    "медицинский": "медицинского",
    "городское": "городского",
    "региональное": "регионального",
    "специальное": "специального",
    "специальная": "специальной",
    "коррекционная": "коррекционной",
    "профессиональная": "профессиональной",
}

_NOUNS = {
    "центр": "центра",
    "учреждение": "учреждения",
    "организация": "организации",
    "школа": "школы",
    "школа-интернат": "школы-интерната",
    "лицей-интернат": "лицея-интерната",
    "гимназия": "гимназии",
    "академия": "академии",
    "университет": "университета",
    "институт": "института",
    "колледж": "колледжа",
    "техникум": "техникума",
    "лицей": "лицея",
    "училище": "училища",
    "комплекс": "комплекса",
    "школа-гимназия": "школы-гимназии",
}


_GENITIVE_FORMS = {**_GENITIVE_ADJECTIVES, **_NOUNS}
_PROPER_WORD = r"[А-ЯЁ][а-яё]+(?:-[А-ЯЁа-яё]+)*"
_PRESERVED_GENITIVE_TAIL = re.compile(
    rf"(?:города|[Рр]еспублики)\s+{_PROPER_WORD}(?:\s+{_PROPER_WORD})*"
    r"|(?i:[а-яё-]+(?:ой|ого|его)\s+(?:(?:автономного|муниципального)\s+)?(?:области|края|района|округа|республики))"
    rf"|(?i:[а-яё-]+(?:ого|его) района)\s+{_PROPER_WORD}"
    r"|(?i:муниципального образования|городского округа|муниципального округа)"
    r"|(?:(?:среднего|основного|начального|высшего|дополнительного|"
    r"профессионального|общего|дошкольного)\s+)*образования"
    r"|(?i:г\.\s*[а-яё-]+|(?:городского округа|г\.о\.|муниципального образования город)\s+[а-яё-]+)"
    r"|(?i:республики марий эл|с углубл[её]нным изучением отдельных предметов)"
    r"|(?i:города\s+[а-яё-]+|республики\s+[а-яё-]+|[а-яё-]+\s+народной\s+республики)"
    r"|(?i:[а-яё-]+(?:ого|его)\s+городского\s+округа)"
    r"|(?i:ханты-мансийского автономного округа\s*[-–—]\s*югры)"
    r"|(?i:имени|им\.)\s+(?:[А-ЯЁ]\.\s*)*[А-ЯЁ][а-яё-]+(?:\s+[А-ЯЁ][а-яё-]+){0,2}"
    r"|[-–—]|№\s*\d+"
)


def _preserved_tail_length(words, start):
    # Не захватываем следующую именную часть, даже если она начинается с прописной буквы.
    for length in range(min(5, len(words) - start), 0, -1):
        tail = words[start:start + length]
        if any(word.casefold() in _GENITIVE_FORMS for word in tail):
            continue
        if _PRESERVED_GENITIVE_TAIL.fullmatch(' '.join(tail)):
            return length
    return 0


def _initial_case(form, original):
    return form[0].upper() + form[1:] if original[0].isupper() else form


def genitive_official_name(name, *, suggest=False):
    if not name:
        return "", False

    outside, separator, inside = name.partition("«")
    outside = re.sub(r"(?i)\b(?:no|n)\s*(?=\d)", "№ ", outside)
    words = outside.strip().split()
    converted = list(words)
    index, has_head = 0, False
    uncertain = False

    while index < len(words):
        if has_head and words[index].casefold() in {"имени", "им."}:
            break
        preserved = _preserved_tail_length(words, index) if has_head else 0
        if preserved:
            index += preserved
            continue
        # Склоняем только полную именную часть: известные определения и головное существительное.
        while index < len(words) and (words[index] in _ABBREVIATIONS
                                      or words[index].casefold() in _GENITIVE_ADJECTIVES):
            word = words[index]
            if word not in _ABBREVIATIONS:
                if word.isupper():
                    return "", False
                converted[index] = _initial_case(_GENITIVE_FORMS[word.casefold()], word)
            index += 1
        # Топонимическое определение перед «средняя школа» или «гимназия».
        word = words[index] if index < len(words) else ''
        topo = re.fullmatch(r"[а-яё-]+(?:ск|цк)(ая|ий|ое)", word, re.IGNORECASE)
        following = words[index + 1].casefold() if index + 1 < len(words) else ''
        if topo and not word.isupper() and following in {*_GENITIVE_ADJECTIVES, *_NOUNS}:
            converted[index] = word[:-2] + ("ой" if topo[1].lower() == "ая" else "ого")
            if not has_head and word[0].islower() and index == 0:
                converted[index] = converted[index].capitalize()
            index += 1
            continue
        compound = re.fullmatch(r"[а-яё]+-[а-яё]+(ский|ческий|ический)", word, re.IGNORECASE)
        if compound and not word.isupper() and following in _NOUNS:
            converted[index] = word[:-2] + "ого"
            index += 1
            continue
        if index == len(words):
            if not suggest:
                return "", False
            uncertain = True
            break
        if word.casefold() not in _NOUNS or word.isupper():
            if not suggest:
                return "", False
            uncertain = True
            index += 1
            continue
        converted[index] = _initial_case(_NOUNS[words[index].casefold()], words[index])
        has_head = True
        index += 1

    if not has_head:
        return "", False
    result = ' '.join(converted)
    if separator:
        result += " «" + inside
    return result, not uncertain


def _person_ok(name):
    parts = _value(name).split()

    return (
        2 <= len(parts) <= 4
        and all(
            re.fullmatch(
                r"[А-Яа-яЁёA-Za-z-]+", part
            )
            for part in parts
        )
    )


def _students(students):
    pairs = {}
    names = defaultdict(set)
    names_per_file = defaultdict(set)
    records = set()
    notes = []

    for entry in students:
        full = _value(entry.get("student"))
        personal_file = _value(entry.get("file"))
        source_ids = entry.get("record_ids") or ""

        records.update(str(source_ids).splitlines())

        if not full:
            notes.append("Отсутствует ФИО")
            continue

        if not _person_ok(full):
            notes.append(
                f"Некорректное или неполное ФИО: {full}"
            )

        normalized_name = _normalized(full)
        names[normalized_name].add(personal_file)
        pairs.setdefault((normalized_name, personal_file), full)

        if personal_file:
            names_per_file[personal_file].add(normalized_name)

    if not names:
        notes.append("Нет сведений о поступивших")

    if any(len(file_names) > 1 for file_names in names_per_file.values()):
        notes.append("Один номер дела связан с разными ФИО")

    if any(
        len(files - {""}) > 1
        for files in names.values()
    ):
        notes.append(
            "Одно ФИО связано с разными личными делами"
        )

    counters = defaultdict(int)

    for entry in students:
        name = _value(entry.get("student"))
        personal_file = _value(entry.get("file"))

        if name and not personal_file:
            counters[name] += 1

    if any(count > 1 for count in counters.values()):
        notes.append("Повтор ФИО без номера личного дела")

    ordered = sorted(
        pairs.items(),
        key=lambda name: (
            name[1].casefold().replace("ё", "е"),
            name[0][1],
        ),
    )

    return [{"name": full, "file": key[1]} for key, full in ordered], sorted(records), sorted(set(notes))


def _preferred_candidates(groups):
    candidates = [
        group.get("selected")
        for group in groups
        if group.get("selected")
    ]

    primary = [
        candidate for candidate in candidates
        if candidate.get("source") == "DaData"
    ]

    return primary or candidates


def _expanded_official_name(name):
    outside, quote, inside = name.partition('«')
    outside = re.sub(r'\bим\.(?=\s|$)', 'имени', outside, flags=re.I)
    outside = re.sub(r'\b[а-яё]{2,}\b',
                     lambda match: ABBREVIATIONS.get(match[0].casefold(), match[0]),
                     outside, flags=re.I)
    return outside[:1].upper() + outside[1:] + quote + inside


def _validated_forms(forms, version):
    if not version:
        raise ValueError('Для подтверждения нужно официальное название из карточки учреждения.')
    if forms.get('name_version', version) != version:
        raise ValueError('Официальное название изменилось. Обновите результат и проверьте формы.')
    validated = {}
    for field in ('official_name', 'genitive_name'):
        value = forms.get(field)
        if not isinstance(value, str) or not value.strip() or len(value) > 2000:
            raise ValueError('Введите оба названия длиной до 2 000 символов.')
        formatted, _, unbalanced = _quote_details(_value(value))
        if unbalanced:
            raise ValueError('Проверьте парность кавычек.')
        if re.search(r'[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]', formatted):
            raise ValueError('Название содержит символ, который нельзя записать в Excel.')
        validated[field] = formatted
    return {**validated, 'verified': True, 'name_version': version}


def _prepare_one(recipient, groups, students, override=None, *, by_name=False,
                 approvals=None, confirmed_forms=None):
    checks = []
    candidates = _preferred_candidates(groups)
    chosen = candidates[0] if candidates else {}

    version = name_version(chosen)
    lineage = source_recipient(chosen) if by_name else ''
    saved, known_codes, known_sources = approvals or ({}, set(), set())
    form_checks = []
    if confirmed_forms is not None:
        override = _validated_forms(confirmed_forms, version)
    elif (recipient, version) in saved:
        override = {**saved[recipient, version], 'name_version': version}
    elif override and override.get('name_version') != version:
        form_checks.append('Официальное название изменилось — проверьте обе формы')
        override = None

    if not override and (recipient in known_codes or lineage in known_sources) and not form_checks:
        form_checks.append('Официальное название изменилось — проверьте обе формы')

    if not by_name and not valid_inn(recipient):
        checks.append("ИНН не прошёл проверку контрольной суммы")

    if not candidates:
        checks.append(
            "Учреждение не подтверждено" if by_name else "Нет выбранной записи с подтверждённым ИНН"
        )

    official_names = {
        _normalized(candidate.get("candidate_name"))
        for candidate in candidates
        if candidate.get("candidate_name")
    }

    if len(official_names) != 1:
        checks.append("Официальные названия не совпадают")

    official_name, restored = official_typography(
        chosen.get("candidate_name", "")
    )

    if restored:
        # Используем регистр исходной записи только при полном совпадении текста с реестром.
        registry_name = _value(chosen.get("candidate_name")).casefold()
        spellings = {g["source_name"] for g in groups if g.get("source_name")
                     and _value(g["source_name"]).casefold() == registry_name
                     and not g["source_name"].isupper() and not g["source_name"].islower()}
        if len(spellings) == 1:
            official_name, restored = official_typography(spellings.pop())

    if by_name and official_name:
        _, nested, unbalanced = _quote_details(_value(chosen.get('candidate_name')))
        if nested or unbalanced:
            form_checks.append('Сложные или непарные кавычки — проверьте обе формы')
        official_name = _expanded_official_name(official_name)
        outside = official_name.partition('«')[0]
        if any(word.isupper() and len(word) > 1 for word in re.findall(r'[А-ЯЁа-яёA-Za-z]+', outside)):
            form_checks.append('Аббревиатура в официальном названии требует проверки')

    if not official_name:
        form_checks.append("Отсутствует официальное название")

    if restored:
        form_checks.append("Регистр восстановлен автоматически — проверить")

    if any(len(word) > 3 and word.isupper() and word not in _ABBREVIATIONS
           for word in re.findall(r"[А-Яа-яЁёA-Za-z]+", official_name)):
        form_checks.append("Регистр отдельных слов требует проверки")

    genitive, template_ok = genitive_official_name(official_name)
    suggested_genitive = genitive
    if not template_ok:
        form_checks.append("Родительный падеж требует проверки")
        if by_name:
            suggested_genitive, _ = genitive_official_name(official_name, suggest=True)

    approval = None
    if override and override.get("verified") is True:
        try:
            approval = _validated_forms(override, version)
        except ValueError:
            form_checks.append("Подтверждённые исправления заполнены неверно")
        else:
            official_name = approval['official_name']
            genitive = suggested_genitive = approval['genitive_name']
            form_checks.clear()
            approval['source_recipient'] = lineage

    checks.extend(form_checks)
    addresses = {
        _normalized(candidate.get("address"))
        for candidate in candidates
        if candidate.get("address")
    }

    postcodes = {
        _value(candidate.get("postal_code"))
        for candidate in candidates
        if candidate.get("postal_code")
    }

    if len(addresses) > 1:
        checks.append("Адреса в источниках не совпадают")

    if len(postcodes) > 1:
        checks.append("Индексы в источниках не совпадают")

    code, address, postal_notes = postal_details(chosen)
    checks.extend(postal_notes)

    people, source_ids, person_notes = _students(students)
    checks.extend(person_notes)
    people_names = list({_normalized(person["name"]): person["name"] for person in people}.values())

    if len(people_names) == 1:
        kind = "Для одного поступившего"
    elif len(people_names) > 1:
        kind = "Для нескольких поступивших"
    else:
        kind = "Не определён"

    fragment = ""

    if people and genitive and (not by_name or not form_checks):
        if len(people_names) == 1:
            fragment = (
                f"Благодарим коллектив {genitive} "
                "за подготовку к поступлению.\n"
                f"ФИО: {people_names[0]}."
            )
        else:
            fragment = (
                f"Благодарим коллектив {genitive} "
                "за подготовку поступивших:\n"
                + "\n".join(people_names)
                + "."
            )

    checks = sorted(set(checks))

    return {
        "status": (
            "Готово к печати"
            if not checks else "Проверить"
        ),
        "letter_type": kind,
        ("school_id" if by_name else "inn"): recipient,
        "official_name": official_name,
        "genitive_name": genitive,
        "suggested_genitive_name": suggested_genitive,
        "name_version": version,
        "form_checks": "\n".join(sorted(set(form_checks))),
        "name_form_approval": approval,
        "students": ", ".join(people_names),
        "files": "\n".join(person["file"] for person in people),
        "student_count": len(people_names),
        "postal_code": code,
        "address": address,
        "mailing_address": (
            f"{code}, {address}"
            if code and address else ""
        ),
        "source": chosen.get("source", ""),
        "source_url": chosen.get("source_url", ""),
        "letter_fragment": fragment,
        "checks": "\n".join(checks),
        "source_record_ids": "\n".join(source_ids),
    }


def pending_school_groups(result):
    groups = {group['group_id']: group for group in result['resolution']['groups']}
    selected = {gid: candidate_key(postal_candidate(group['selected']), True) for gid, group in groups.items()
                if group.get('selected')}
    confirmed_codes = set(selected.values())
    related = defaultdict(set)
    for candidate in result['resolution']['candidates']:
        gid, code = candidate['group_id'], candidate_key(postal_candidate(candidate), True)
        if gid not in selected and gid in groups and code in confirmed_codes and not (
                INCOMPATIBLE_REASONS.intersection(candidate.get('reasons', []))):
            related[code].add(gid)
    for pair in result.get('possible_matches', []):
        left, right = pair['left_group'], pair['right_group']
        for confirmed, pending in ((left, right), (right, left)):
            if confirmed in selected and pending in groups and pending not in selected:
                related[selected[confirmed]].add(pending)
    # Даже если источник не вернул кандидата повторно, полное совпадение
    # одного из вариантов названия с известной географией даёт повод проверить.
    records = {record['record_id']: record for record in result['records']}
    by_name = defaultdict(set)
    for gid, code in selected.items():
        group = groups[gid]
        first = records[group['record_ids'][0]]
        for name in (group['source_name'], group['selected']['candidate_name'], group['selected'].get('short_name', '')):
            if name and first.get('region') and first.get('city'):
                by_name[(school_name_key(name), normalize(first['region']), normalize(first['city']))].add(code)
    for gid in groups.keys() - selected.keys():
        group = groups[gid]
        first = records[group['record_ids'][0]]
        key = (school_name_key(group['source_name']), normalize(first.get('region')), normalize(first.get('city')))
        for code in by_name.get(key, ()):
            related[code].add(gid)
    return related


def version_result_overrides(result):
    by_name = result.get('identity') == 'school'
    groups = defaultdict(list)
    for group in result['resolution']['groups']:
        if group.get('selected'):
            recipient = postal_candidate(group['selected'], by_name)
            groups[candidate_key(recipient, by_name)].append({**group, 'selected': recipient})
    for code, form in result.get('form_overrides', {}).items():
        candidates = _preferred_candidates(groups.get(code, []))
        if candidates:
            form.setdefault('name_version', name_version(candidates[0]))


def prepare_letters(result, overrides=None, *, approvals=None):
    overrides = overrides or {}
    previous_forms = result.get("form_overrides", {})

    by_name = result.get("identity") == "school"
    id_field = "school_id" if by_name else "inn"
    groups_by_inn = defaultdict(list)
    unresolved = []

    for group in result.get(
        "resolution", {}
    ).get("groups", []):

        selected = postal_candidate(group.get("selected"), by_name)

        if selected and candidate_key(selected, by_name):
            inn = candidate_key(selected, by_name)
            groups_by_inn[inn].append({**group, "selected": selected})
        else:
            unresolved.append(group)

    if overrides.keys() - groups_by_inn.keys():
        raise ValueError('Для подтверждения форм выберите подтверждённое учреждение.')

    by_id = {
        record.get("record_id"): record
        for record in result.get("records", [])
    }

    students_by_inn = defaultdict(list)

    for entry in result.get("students", []):
        inn = _value(entry.get(id_field))
        students_by_inn[inn].append(entry)

    rows = []
    related = pending_school_groups(result) if by_name else {}

    for inn, groups in sorted(groups_by_inn.items()):
        row = _prepare_one(
            inn,
            groups,
            students_by_inn.get(inn, []),
            previous_forms.get(inn),
            by_name=by_name,
            approvals=approvals,
            confirmed_forms=overrides.get(inn),
        )

        member_ids = {
            record_id
            for group in groups
            for record_id in group.get("record_ids", [])
        }

        if any(
            not _value(by_id[record_id].get("student_name"))
            for record_id in member_ids
            if record_id in by_id
        ):
            row["status"] = "Проверить"
            row["checks"] += (
                "\n" if row["checks"] else ""
            ) + "В исходных записях отсутствует ФИО"

        if related.get(inn):
            row["status"] = "Проверить"
            row["pending_groups"] = sorted(related[inn])
            row["checks"] = "\n".join(filter(None, (row["checks"],
                f"Возможно, список поступивших неполный. Связанных групп на проверке: {len(related[inn])}.")))
        rows.append(row)

    options_by_group = defaultdict(dict)
    if by_name:
        for option in result['resolution'].get('candidates', []):
            options_by_group[option['group_id']][candidate_key(option, True)] = option

    for group in unresolved:
        members = [
            by_id[record_id]
            for record_id in group.get("record_ids", [])
            if record_id in by_id
        ]

        students = [
            {
                "student": member.get("student_name", ""),
                "file": member.get(
                    "personal_file_number", ""
                ),
                "record_ids": member.get("record_id", ""),
            }
            for member in members
        ]

        proposal = group.get('review_candidate')
        options = options_by_group.get(group.get('group_id'), {})
        pending_site = None
        if not proposal and len(options) == 1:
            option = next(iter(options.values()))
            if option.get('previous_card_codes'):
                pending_site = option
                proposal = postal_candidate(option)
        proposed_group = {**group, 'selected': proposal} if proposal else group
        row = _prepare_one(candidate_key(proposal, by_name) if proposal else '', [proposed_group], students,
                           by_name=by_name, approvals=approvals if pending_site else None)
        if pending_site:
            row['awaiting_site_choice'] = True
            row['name_form_approval'] = None
            row['letter_fragment'] = ''
        row['status'] = 'Проверить'
        if not proposal:
            row['official_name'] = _value(group.get('source_name'))
        row['checks'] += '\n' + group.get('decision_reason', 'Учреждение требует подтверждения')

        row["checks"] += (
            "\nУчреждение нужно подтвердить перед объединением." if by_name else
            "\nНельзя объединять записи без подтверждённого ИНН"
        )

        rows.append(row)

    ready = [
        row for row in rows
        if row["status"] == "Готово к печати"
    ]

    review = [
        row for row in rows
        if row["status"] != "Готово к печати"
    ]

    def sort_key(row):
        return (
            row["official_name"].casefold(),
            row[id_field],
        )

    ready.sort(key=sort_key)
    review.sort(key=sort_key)

    groups_by_record = {
        record_id: group for group in result.get('resolution', {}).get('groups', [])
        for record_id in group.get('record_ids', [])
    }
    for number, row in enumerate(ready + review, 1):
        ids = row['source_record_ids'].splitlines()
        members = [by_id[i] for i in ids if i in by_id]
        groups = [groups_by_record[i] for i in ids if i in groups_by_record]
        selected = [postal_candidate(g.get('selected') or g.get('review_candidate'), by_name) for g in groups if g.get('selected') or g.get('review_candidate')]
        regions = {c.get('region') for c in selected if c.get('region')}
        ogrns = {c.get('candidate_ogrn') for c in selected if c.get('candidate_ogrn')}
        statuses = {g.get('status', '') for g in groups}
        comments = sorted({g['manual_comment'] for g in groups if g.get('manual_comment')})
        match_status = ('ПРОВЕРЕНО' if row[id_field] and 'ПРОВЕРЕНО' in statuses
                        else 'АВТО' if row[id_field] and statuses <= {'АВТО', 'СОПОСТАВЛЕНО'}
                        else 'ПРОВЕРИТЬ' if statuses == {'ПРОВЕРИТЬ'} else 'ВРУЧНАЯ')
        flags = {flag for r in members for flag in r.get('flags', [])}
        if not row['postal_code']:
            flags.add('НЕТ_ИНДЕКСА')
        if 'Регистр восстановлен' in row['checks']:
            flags.add('РЕГИСТР_ВОССТАНОВЛЕН')
        row.update(letter_number=number, region=next(iter(regions)) if len(regions) == 1 else '',
                   ogrn=next(iter(ogrns)) if len(ogrns) == 1 else '',
                   match_status=match_status,
                   source_names=' || '.join(sorted({r['name'] for r in members})),
                   flags='; '.join(sorted(flags)),
                   operator_comment='\n'.join(comments))

    result["form_overrides"] = {}
    for row in rows:
        approval = row.pop("name_form_approval")
        if approval:
            result["form_overrides"][row[id_field]] = approval
    result["letters_ready"] = ready
    result["letters_review"] = review

    if "full_summary" in result:
        result["full_summary"].update({
            "Благодарственных писем готово к печати":
                len(ready),
            "Благодарственных писем требуют проверки":
                len(review),
            "Писем для одного поступившего":
                sum(
                    row["letter_type"] == "Для одного поступившего"
                    for row in rows
                ),
            "Писем для нескольких поступивших":
                sum(
                    row["letter_type"] == "Для нескольких поступивших"
                    for row in rows
                ),
        })

    return ready, review
