"""Каскад реестра лицензий и DaData с проверкой согласованности ИНН."""

from collections import defaultdict
from datetime import datetime, timezone
import json
from pathlib import Path
import re
import sqlite3
import time

from .education_program import incompatible_candidate, program_matches, school_kind, university_unit, unit_confirmed
from .dadata import DaDataError, candidate_row
from .letters import postal_details, valid_inn
from .license_registry import SOURCE_PAGE as LICENSE_SOURCE_PAGE
from .license_registry import current_snapshot as current_license_snapshot
from .normalization import expanded_key, institution_type, normalize, numbers
from .geography import address_cities, address_localities, locality_key, matches
from .school_identity import address_key, candidate_key, postal_candidate, school_name_key
from .registry import current_snapshot
from .manual_review import confirmed_for, CardIndex, migrate_legacy

DEFAULT_CONFIG_PATH = Path(__file__).resolve().parents[1] / "config.json"


def _load_default_config():
    if DEFAULT_CONFIG_PATH.exists():
        try:
            return json.loads(DEFAULT_CONFIG_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


_DEFAULT_CONFIG = _load_default_config()


def get_stop_words(config=None):
    cfg = config or _DEFAULT_CONFIG
    stop_list = cfg.get("stop_words")
    if stop_list:
        return set(stop_list)
    return set('государственное государственный государственная бюджетное бюджетный бюджетная автономное автономная автономный муниципальное муниципальный муниципальная казенное казённое общеобразовательное образовательное профессиональное учреждение учреждения федеральное федерального государственногo государственного бюджетного образовательного профессионального среднего образования высшего некоммерческая организация краевое областное нетиповое средняя среднее общая общеобразовательная общеобразовательный основная основное школа школы школой лицей лицея гимназия гимназии колледж колледжа техникум техникума училище училища сош сш оош гбоу гбпоу гапоу мбоу моу маоу мкоу спо ноу ано оу фгбоу фгаоу г город города городского городской округа округ муниципального образования район района муниципальное область области обл республика республики респ край края имени им номер с и в на по при для об о д а к н п у гп оо лет углубленным изучением отдельных предметов'.split())


STOP = get_stop_words()


def terms(name, config=None):
    stop = get_stop_words(config)
    return {w for w in expanded_key(name, config).split() if w not in stop and len(w) > 1 and not w.isdigit()}


def school_numbers(name):
    return tuple(sorted(set(numbers(name, implied=True))))


_LEGAL_PREFIX = re.compile(
    r'^(?:(?:муниципальное|государственное|федеральное|областное|краевое|частное|'
    r'негосударственное|бюджетное|автономное|каз[её]нное|автономная|некоммерческая|'
    r'профессиональное) )*(?:общеобразовательное учреждение|образовательное учреждение|'
    r'общеобразовательная организация|образовательная организация) '
)


def name_forms(name, config, city):
    """Сохраняем все именные части. Сокращать можно только организационно-правовую форму."""
    key = school_name_key(name, config)
    key = re.sub(r'\bномер\s+(?=[0-9])', '', key)
    key = re.sub(r'\bсредняя школа\b', 'школа', key)
    core = _LEGAL_PREFIX.sub('', key)
    if core != key and city:
        aliases = config.get('cities', {}).get(city, {}).get('explicit_aliases', [])
        for alias in (city, *aliases):
            prefix = normalize(alias) + ' '
            if core.startswith(prefix):
                key = key.removesuffix(core) + core.removeprefix(prefix)
                core = core.removeprefix(prefix)
                break
    return key, core


def names_match(source, candidate, config, city):
    if not candidate or school_numbers(source) != school_numbers(candidate):
        return False
    source_full, source_core = name_forms(source, config, city)
    target_full, target_core = name_forms(candidate, config, city)
    return bool(source_full and (source_full in (target_full, target_core) or source_core == target_full))


def meaningful(record, config=None):
    words = terms(record['name'], config)

    def geo_stem(word):
        word = re.sub(r'ск(?:ая|ой|ую|ий|ого|ом|ие|их)$', 'ск', word)
        return re.sub(r'[аыуыeе]$', '', word)

    for field in ('region', 'city'):
        geo = {geo_stem(w) for w in terms(record.get(field, ''), config)}
        words = {w for w in words if geo_stem(w) not in geo}
    return words


def queries(record, config=None):
    original = ' '.join(record['name'].split())
    geography = ' '.join(dict.fromkeys(x for x in [record['region'], record['city']] if x))
    primary = original + (' ' + geography if geography else '')
    key = expanded_key(record['name'], config)
    stop = get_stop_words(config)
    shortened = ' '.join(w for w in key.split() if w not in stop or w in {'школа', 'лицей', 'гимназия', 'колледж', 'техникум'})
    reduced = shortened + (' ' + geography if geography else '')
    variants = [primary, reduced]
    quoted = re.findall(r'[«"]([^»"]+)[»"]', original)
    if quoted:
        variants.append(max(quoted, key=len) + ' ' + geography)
    nums = school_numbers(original)
    kind = institution_type(original, config)
    if nums and record['city'] and kind in {'ШКОЛА', 'СПО'}:
        variants.append(('школа' if kind == 'ШКОЛА' else 'колледж') + ' ' + ' '.join(nums) + ' ' + record['city'])
    return list(dict.fromkeys(q.strip() for q in variants if q.strip()))


def convert(suggestion, query):
    row = candidate_row({'group_id': '', 'query': query}, suggestion, 1, {'name': ''})
    data = suggestion['data']
    row['short_name'] = (data.get('name') or {}).get('short_with_opf') or ''
    row['source'] = 'DaData'
    row['source_url'] = 'https://dadata.ru/api/suggest/party/'
    if data.get('hid'):
        row['source_record_id'] = data['hid']
    row['flags'] = []
    return row


class SearchCache:
    def __init__(self, path, client=None):
        self.path = Path(path)
        self.max_requests = 10000
        self.client = client
        self.warning = ''
        try:
            self.entries = json.loads(self.path.read_text(encoding='utf-8')) if self.path.exists() else {}
            if not isinstance(self.entries, dict):
                raise ValueError('Ожидался словарь')
        except (OSError, ValueError):
            self.entries = {}
            self.warning = 'Кэш DaData повреждён или недоступен; результаты запрашиваются повторно.'
        self.requests = []
        self.actual_requests = 0
        self.stopped = ''

    def search(self, query, group_id):
        cached = query in self.entries
        entry = self.entries.get(query)
        if entry is None:
            if not self.client:
                entry = {'status': 'НЕТ_В_КЭШЕ', 'candidates': []}
            elif self.actual_requests >= self.max_requests:
                entry = {'status': 'ЛИМИТ_ПРОГОНА', 'candidates': []}
            elif self.stopped:
                entry = {'status': 'ПРОПУЩЕНО_' + self.stopped, 'candidates': []}
            else:
                time.sleep(0.2)
                self.actual_requests += 1
                try:
                    found = self.client.suggest(query)
                    entry = {'status': 'OK', 'candidates': [convert(x, query) for x in found]}
                except DaDataError as error:
                    entry = {'status': error.code, 'candidates': []}
                    if error.code in {'ОШИБКА_АВТОРИЗАЦИИ', 'ДОСТУП_ЗАПРЕЩЕН', 'ЛИМИТ_ЗАПРОСОВ'}:
                        self.stopped = error.code
                entry['timestamp_utc'] = datetime.now(timezone.utc).isoformat()
                if entry['status'] == 'OK':
                    self.entries[query] = entry
                    self.path.parent.mkdir(parents=True, exist_ok=True)
                    temporary = self.path.with_suffix('.tmp')
                    temporary.write_text(json.dumps(self.entries, ensure_ascii=False, indent=2), encoding="utf-8")
                    temporary.replace(self.path)
        self.requests.append({'group_id': group_id, 'query': query, 'cached': cached,
                              'status': entry['status'], 'candidate_count': len(entry['candidates']),
                              'timestamp_utc': entry.get('timestamp_utc', '')})
        return entry['candidates']


def geography_matches(expected, candidate):
    tokens = set(normalize(expected).split()) - {'г', 'область', 'обл', 'республика', 'респ', 'край', 'город', 'ао'}
    actual = set(normalize(candidate).split())
    return bool(tokens) and tokens <= actual


def region_key(value):
    return tuple(word for word in normalize(value).split()
                 if word not in {'г', 'город', 'обл', 'область', 'республика', 'респ', 'край', 'ао'})


def regions_match(expected, actual, config):
    def keys(region):
        key = region_key(region)
        return {name for name, aliases in config.get('regions', {}).items()
                if key and any(key == region_key(alias) for alias in (name, *aliases))}
    return bool(region_key(expected)) and (
        region_key(expected) == region_key(actual) or bool(keys(expected) & keys(actual))
    )


def has_one_postal_address(candidate):
    raw = candidate.get('address', '')
    _, address, notes = postal_details(candidate)
    if not address or len(address_localities(raw)) > 1 or re.search(r'[;\n]', raw.strip()):
        return False
    if any(note != 'Нет подтверждённого шестизначного индекса' for note in notes):
        return False
    # Адресат должен иметь адрес доставки. Запись только с городом или улицей
    # не отличает одноимённые организации и корпуса.
    houses = re.findall(r'(?<!\w)(?:д\.?|дом|владение|вл\.?)\s*\d+[а-яa-z]?(?:[/\-]\d+[а-яa-z]?)?',
                        address, re.I)
    if houses:
        return len(houses) == 1 and not re.search(r'\d[а-яa-z]?\s*(?:,|\bи\b)\s*\d', address, re.I)
    parts = [part.strip() for part in address.split(',')]
    bare_house = r'\d{1,5}[а-яa-z]?(?:[/\-]\d+[а-яa-z]?)?'
    return bool(len(parts) >= 2 and re.fullmatch(bare_house, parts[-1], re.I)
                and not any(re.fullmatch(bare_house, part, re.I) for part in parts[:-1]))


def inn_matches(source, candidate):
    source, candidate = str(source or '').strip(), str(candidate or '').strip()
    return bool(source and candidate) and (source == candidate or
        source.isascii() and candidate.isascii() and source.isdecimal() and candidate.isdecimal()
        and len(source) < len(candidate) and not valid_inn(source) and valid_inn(candidate)
        and source.zfill(len(candidate)) == candidate)


def assess(record, candidate, config=None, *, by_name=False):
    candidate = {key: '' if value is None else value for key, value in candidate.items()}
    if by_name:
        candidate.pop('candidate_inn', None)
    else:
        candidate['candidate_inn'] = str(candidate.get('candidate_inn') or '').strip()
    cfg = config or _DEFAULT_CONFIG
    scoring_cfg = cfg.get("scoring", {})
    weights = scoring_cfg.get("weights", {
        "exact_inn": 100.0,
        "number_match": 35.0,
        "name_overlap_max": 40.0,
        "institution_type_match": 15.0,
        "city_match": 20.0,
        "region_match": 10.0,
        "quoted_match": 20.0,
        "active_status": 10.0
    })
    penalties = scoring_cfg.get("penalties", {
        "number_mismatch": 50.0,
        "type_mismatch": 35.0,
        "city_mismatch": 40.0,
        "region_mismatch": 40.0,
        "inactive_status": 30.0,
        "branch_risk": 20.0
    })
    thresholds = scoring_cfg.get("thresholds", {
        "auto_match_min_score": 90.0,
        "candidate_margin": 15.0,
        "numbered_city_min_score": 95.0,
        "distinctive_overlap_threshold": 0.85
    })

    reasons = []
    name = candidate['candidate_name']
    combined = name + ' ' + candidate.get('short_name', '')
    source_num = school_numbers(record['name'])
    short_num = school_numbers(candidate.get('short_name', '')) if by_name else ()
    target_num = school_numbers(name) or short_num

    if source_num and (source_num != target_num or (short_num and source_num != short_num)):
        reasons.append('НОМЕР_НЕ_СОВПАЛ')

    source_type = institution_type(record['name'], cfg)
    target_type = institution_type(name, cfg)
    source_kind = school_kind(record['name'])
    target_kind = school_kind(name)
    if by_name:
        target_type = target_type or institution_type(candidate.get('short_name', ''), cfg)
        target_kind = target_kind or school_kind(candidate.get('short_name', ''))

    if not by_name:
        if source_type and target_type and source_type != target_type:
            reasons.append('ТИП_НЕ_СОВПАЛ')

        if source_type == 'ШКОЛА' and (
            target_kind == 'ДОШКОЛЬНОЕ' or source_kind and source_kind != target_kind
        ):
            reasons.append('ТИП_НЕ_СОВПАЛ')
        if source_type == 'ШКОЛА' and re.search(
            r'дополнительного образования|музыкальн|школа искусств|спортивн|художественн',
            normalize(name),
        ):
            reasons.append('ДОПОЛНИТЕЛЬНОЕ_ОБРАЗОВАНИЕ_ВМЕСТО_ШКОЛЫ')
        if re.search(r'профсоюз|местная общественная организация', normalize(name)):
            reasons.append('ОБЩЕСТВЕННАЯ_ОРГАНИЗАЦИЯ_ВМЕСТО_УЧРЕЖДЕНИЯ')

    if not by_name and record.get('inn_raw') and not inn_matches(record['inn_raw'], candidate['candidate_inn']):
        reasons.append('ИНН_НЕ_СОВПАЛ')
    if not by_name and not candidate['candidate_inn']:
        reasons.append('НЕТ_ИНН')
    if by_name and incompatible_candidate(record, candidate, cfg):
        reasons.append('НЕСОВМЕСТИМЫЙ_ТИП')
    if by_name:
        if 'УРОВЕНЬ_ОБРАЗОВАНИЯ_НЕИЗВЕСТЕН' in record.get('flags', []):
            reasons.append('УРОВЕНЬ_ОБРАЗОВАНИЯ_НЕИЗВЕСТЕН')
        if not (source_type and source_type == target_type or program_matches(record, candidate)):
            reasons.append('ТИП_ИЛИ_ПРОГРАММА_НЕ_ПОДТВЕРЖДЕНЫ')
        if not has_one_postal_address(candidate):
            reasons.append('ПОЧТОВЫЙ_АДРЕСАТ_НЕ_ПОДТВЕРЖДЁН')
        source_address = record.get('school_address_raw') or ''
        source_postal = postal_details({'address': source_address, 'postal_code': record.get('postal_code_raw')})[0]
        target_postal = postal_details(candidate)[0]
        compare_address = ('РАЗНЫЕ_АДРЕСА_ОДНОИМЁННЫХ_ОУ' in record.get('flags', [])
                           or has_one_postal_address({'address': source_address}))
        if (compare_address and (not source_address or address_key(source_address) != address_key(candidate.get('address')))
                or source_postal and target_postal and source_postal != target_postal):
            reasons.append('АДРЕС_КОРПУСА_ТРЕБУЕТ_ПРОВЕРКИ')

    # Проверка правопреемства и ликвидации
    if candidate['legal_status'] not in {'ACTIVE', 'Действующее'}:
        reasons.append('НЕДЕЙСТВУЮЩАЯ_ЗАПИСЬ')
        reasons.append('НЕПОДТВЕРЖДЕННОЕ_ПРАВОПРЕЕМСТВО')
    if re.search(r'ликвидирован|в стадии ликвидации|в стадии реорганизации|правопреемник', normalize(name)):
        reasons.append('НЕПОДТВЕРЖДЕННОЕ_ПРАВОПРЕЕМСТВО')

    # Филиалы
    if candidate.get('branch_type') not in {'MAIN', '', None} and not (by_name and unit_confirmed(candidate)):
        reasons.append('ФИЛИАЛ_ТРЕБУЕТ_ПРОВЕРКИ')

    for flag in ('РЕГИОН_НЕ_ОПРЕДЕЛЕН', 'УСТАРЕВШЕЕ_НАИМЕНОВАНИЕ', 'НЕИЗВЕСТНАЯ_АББРЕВИАТУРА'):
        if flag in record.get('flags', []):
            reasons.append(flag)

    # Географическое соответствие
    geo_matches = {}
    for field in ('region', 'city'):
        actual_geo = candidate.get(field, '')
        if by_name:
            expected = record.get(field, '')
            if field == 'city':
                localities = address_cities(candidate.get('address', ''), cfg.get('cities', {}))
                if not actual_geo and len(localities) == 1:
                    actual_geo = next(iter(localities))
                aliases = cfg.get('cities', {}).get(expected, {}).get('explicit_aliases', [])
                options = {locality_key(value) for value in (expected, *aliases) if value}
                geo_matches[field] = locality_key(actual_geo) in options and localities <= options
            else:
                regions = matches(candidate.get('address', ''), cfg.get('regions', {}))
                if len(regions) == 1:
                    actual_geo = actual_geo or next(iter(regions))
                geo_matches[field] = regions_match(expected, actual_geo, cfg) and all(
                    regions_match(expected, region, cfg) for region in regions)
            candidate[field] = expected if geo_matches[field] else actual_geo
            if not expected:
                reasons.append('РЕГИОН_НЕ_ОПРЕДЕЛЕН' if field == 'region' else 'НАСЕЛЁННЫЙ_ПУНКТ_НЕ_ОПРЕДЕЛЁН')
            elif not geo_matches[field]:
                reasons.append(field.upper() + ('_НЕ_СОВПАЛ' if actual_geo else '_НЕ_ПОДТВЕРЖДЁН'))
        else:
            if field == 'city' or not actual_geo:
                actual_geo += ' ' + candidate.get('address', '')
            if record[field] and not geography_matches(record[field], actual_geo):
                reasons.append(field.upper() + '_НЕ_СОВПАЛ')
    if by_name:
        candidate['school_id'] = candidate_key(candidate, True)

    # Противоречия и флаги риска из источника
    if any('КОНФЛИКТ' in f for f in record.get('flags', [])):
        reasons.append('ПРОТИВОРЕЧИЕ_В_ИСТОЧНИКЕ')
    if 'КОНФЛИКТ_РЕГИОНА' in record.get('flags', []):
        reasons.append('КОНФЛИКТ_РЕГИОНА')
    if 'КОНФЛИКТ_ГОРОДА' in record.get('flags', []):
        reasons.append('КОНФЛИКТ_ГОРОДА')
    if (university_unit(record, candidate) or
            {'ВОЗМОЖНОЕ_ПОДРАЗДЕЛЕНИЕ_ВУЗА', 'ПОДРАЗДЕЛЕНИЕ_ВУЗА'} & set(record.get('flags', []))) and not (
                by_name and program_matches(record, candidate) and unit_confirmed(candidate)):
        reasons.append('ПОДРАЗДЕЛЕНИЕ_ВУЗА_ТРЕБУЕТ_ПРОВЕРКИ')
    if 'ПОДОЗРЕНИЕ_НА_ОБРЕЗКУ' in record.get('flags', []):
        reasons.append('ОБРЕЗАННОЕ_НАЗВАНИЕ')
    if 'СТАРЫЙ_ВЫПУСК' in record.get('flags', []):
        reasons.append('СТАРЫЙ_ВЫПУСК_ТРЕБУЕТ_ПРОВЕРКИ')
        reasons.append('НЕПОДТВЕРЖДЕННОЕ_ПРАВОПРЕЕМСТВО')

    key = meaningful(record, cfg)
    target = terms(combined, cfg)
    overlap = sum(w in target for w in key) / len(key) if key else 0

    numbered_city = bool(source_num and record['city'] and source_type)
    distinctive_thresh = thresholds.get("distinctive_overlap_threshold", 0.85)
    distinctive = bool(key) and overlap >= distinctive_thresh and (
        len(key) >= 2 or max(map(len, key)) >= 8 or
        bool(record['city']) and max(map(len, key)) >= 4)
    exact_inn = not by_name and inn_matches(record.get('inn_raw'), candidate['candidate_inn'])
    normalized_name = normalize(name)
    exact_name = bool(normalized_name == normalize(record['name']) and re.search(
        r'\b(?:учреждени\w*|организаци\w*)\b', normalized_name))
    if by_name:
        exact_name = bool((source_num or key) and any(names_match(record['name'], variant, cfg, record.get('city'))
                          for variant in (name, candidate.get('short_name'))))
        if not exact_name:
            reasons.append('ВАРИАНТ_НАЗВАНИЯ_НЕ_ПОДТВЕРЖДЁН')
    if by_name and normalized_name != normalize(record['name']) and re.search(
        r'\b(?:детск\w*\s+сад\w*|дошкольн\w*|мбдоу|мадоу|гбдоу|гадоу|мкдоу|доу)\b',
        normalize(combined),
    ):
        reasons.append('СМЕШАННОЕ_ОУ_ТРЕБУЕТ_ПОДТВЕРЖДЕНИЯ_ИДЕНТИЧНОСТИ')
    identity = exact_name if by_name else exact_inn or exact_name or numbered_city or distinctive
    if not identity:
        reasons.append('НЕДОСТАТОЧНО_ПРИЗНАКОВ')

    # Расчёт баллов
    if (exact_inn or exact_name) and not reasons:
        score = 100.0
    else:
        raw_score = 0.0
        # 1. Смысловое совпадение
        raw_score += overlap * weights.get("name_overlap_max", 40.0)

        # 2. Название внутри кавычек
        quoted = re.findall(r'[«"]([^»"]+)[»"]', record['name'])
        if quoted:
            q_text = normalize(max(quoted, key=len))
            if q_text and q_text in normalize(candidate['candidate_name']):
                raw_score += weights.get("quoted_match", 20.0)

        # 3. Номер
        if source_num and target_num:
            if source_num == target_num:
                raw_score += weights.get("number_match", 35.0)
            else:
                raw_score -= penalties.get("number_mismatch", 50.0)

        # 4. Тип
        if source_type and target_type:
            if source_type == target_type:
                raw_score += weights.get("institution_type_match", 15.0)
            else:
                raw_score -= penalties.get("type_mismatch", 35.0)
        if source_kind and source_kind == target_kind:
            raw_score += weights.get("school_kind_match", 10.0)

        # 5. Город
        if record['city']:
            actual_city = candidate.get('city', '') or candidate.get('address', '')
            if geo_matches.get('city', geography_matches(record['city'], actual_city)):
                raw_score += weights.get("city_match", 20.0)
            else:
                raw_score -= penalties.get("city_mismatch", 40.0)

        # 6. Регион
        if record['region']:
            actual_reg = candidate.get('region', '') or candidate.get('address', '')
            if geo_matches.get('region', geography_matches(record['region'], actual_reg)):
                raw_score += weights.get("region_match", 10.0)
            else:
                raw_score -= penalties.get("region_mismatch", 40.0)

        # 7. Действующий юридический статус
        if candidate['legal_status'] in {'ACTIVE', 'Действующее'}:
            raw_score += weights.get("active_status", 10.0)
        else:
            raw_score -= penalties.get("inactive_status", 30.0)

        if not by_name and numbered_city and not reasons:
            raw_score = max(raw_score, thresholds.get("numbered_city_min_score", 95.0))

        score = round(max(0.0, min(100.0, raw_score)), 1)

    auto_min = thresholds.get("auto_match_min_score", 90.0)
    eligible = bool(identity and not reasons and score >= auto_min)

    if by_name:
        # Недоказанное написание и отсутствующий адрес не исключают
        # возможного адресата. Они лишь запрещают подтвердить его автоматически.
        uncertain = {'ПОЧТОВЫЙ_АДРЕСАТ_НЕ_ПОДТВЕРЖДЁН', 'ВАРИАНТ_НАЗВАНИЯ_НЕ_ПОДТВЕРЖДЁН',
                     'НЕДОСТАТОЧНО_ПРИЗНАКОВ', 'CITY_НЕ_ПОДТВЕРЖДЁН', 'REGION_НЕ_ПОДТВЕРЖДЁН',
                     'ТИП_ИЛИ_ПРОГРАММА_НЕ_ПОДТВЕРЖДЕНЫ', 'ФИЛИАЛ_ТРЕБУЕТ_ПРОВЕРКИ'}
        candidate['plausible'] = bool((exact_name or source_num and source_num == target_num or not source_num and distinctive)
                                      and not set(reasons) - uncertain)
    return {**candidate, 'score': score, 'reasons': sorted(set(reasons)), 'eligible': eligible}


def choose(record, candidates, config=None, *, by_name=False, excluded=None, cards=None):
    cfg = config or _DEFAULT_CONFIG
    thresholds = cfg.get("scoring", {}).get("thresholds", {
        "auto_match_min_score": 90.0,
        "candidate_margin": 15.0
    })
    ranked = []
    for candidate in candidates:
        if by_name and incompatible_candidate(record, candidate, cfg):
            if excluded is not None:
                excluded.append({
                    'candidate_name': candidate.get('candidate_name') or '',
                    'address': candidate.get('address') or '',
                    'source': candidate.get('source') or '',
                    'education_kind': record.get('education_kind') or '',
                    'education_levels': candidate.get('education_levels') or [],
                    'reasons': ['НЕСОВМЕСТИМЫЙ_ТИП_ИЛИ_ПРОГРАММА'],
                })
            continue
        assessed = assess(record, candidate, cfg, by_name=by_name)
        if cards:
            assessed.pop('previous_card_codes', None)
            resolved = cards.resolve(assessed)
            if unit_confirmed(resolved) != unit_confirmed(assessed):
                resolved = assess(record, resolved, cfg, by_name=by_name)
            assessed = resolved
        ranked.append(assessed)
    ranked.sort(key=lambda c: (c['eligible'], c['score'], c['legal_status'] in {'ACTIVE', 'Действующее'}), reverse=True)

    if by_name:
        destinations = [postal_candidate(c) for c in ranked if c['plausible']]
        recipients = {(candidate_key(c, True), address_key(c.get('address')), postal_details(c)[0]) for c in destinations}
        eligible_sites = {c['school_id'] for c in ranked if c['eligible']}

        inactive_sources = defaultdict(set)
        for candidate in ranked:
            if 'НЕДЕЙСТВУЮЩАЯ_ЗАПИСЬ' in candidate['reasons']:
                inactive_sources[candidate['school_id']].add(candidate['source'])
        for candidate in ranked:
            if candidate['plausible'] and len(recipients) > 1:
                candidate['eligible'] = False
                candidate['reasons'].append('НЕСКОЛЬКО_ПОЧТОВЫХ_АДРЕСАТОВ')
            elif candidate['plausible'] and len(eligible_sites) > 1:
                candidate['eligible'] = False
                candidate['reasons'].append('НЕСКОЛЬКО_ПЛОЩАДОК')
            if candidate['plausible'] and inactive_sources[candidate['school_id']] - {candidate['source']}:
                candidate['eligible'] = False
                candidate['reasons'].append('РАСХОЖДЕНИЕ_СТАТУСОВ')
        return next((candidate for candidate in ranked if candidate['eligible']), None), ranked

    key_for = lambda c: candidate_key(c, by_name)
    eligible_inns = {key_for(c) for c in ranked if c['eligible']}

    # Проверка отрыва кандидатов (margin)
    margin_threshold = thresholds.get("candidate_margin", 15.0)
    best_by_inn = {}
    for c in ranked:
        inn = key_for(c)
        # Несовместимое учреждение не создаёт ложную конкуренцию подходящему ИНН.
        if inn and not c['reasons'] and c['score'] >= thresholds.get('auto_match_min_score', 90.0) - margin_threshold:
            if inn not in best_by_inn or c['score'] > best_by_inn[inn]['score']:
                best_by_inn[inn] = c

    sorted_distinct = sorted(best_by_inn.values(), key=lambda c: (c['eligible'], c['score']), reverse=True)
    if len(sorted_distinct) >= 2:
        top1 = sorted_distinct[0]
        top2 = sorted_distinct[1]
        if top1['score'] - top2['score'] < margin_threshold:
            # Неясность между лидерами запрещает выбирать и любого следующего кандидата.
            for c in ranked:
                if c['eligible'] or c is top1 or c is top2:
                    if 'НЕДОСТАТОЧНЫЙ_ОТРЫВ_КАНДИДАТОВ' not in c['reasons']:
                        c['reasons'].append('НЕДОСТАТОЧНЫЙ_ОТРЫВ_КАНДИДАТОВ')
                    c['eligible'] = False
            eligible_inns = {key_for(c) for c in ranked if c['eligible']}

    # Географически и организационно совместимые одноимённые записи требуют проверки правопреемства.
    exact_name = normalize(record['name'])
    plausible_reasons = {'ИНН_НЕ_СОВПАЛ', 'НЕДЕЙСТВУЮЩАЯ_ЗАПИСЬ',
                         'НЕПОДТВЕРЖДЕННОЕ_ПРАВОПРЕЕМСТВО'}
    same_name = [c for c in ranked if key_for(c) and
                 normalize(c['candidate_name']) == exact_name and
                 set(c['reasons']) <= plausible_reasons]
    if len({key_for(c) for c in same_name}) > 1:
        for c in ranked:
            if c['eligible'] or c in same_name:
                c['reasons'].append('ОДНОИМЁННЫЕ_ОРГАНИЗАЦИИ' if by_name
                                    else 'НЕОДНОЗНАЧНЫЙ_ИНН_ПРИ_СОВПАДЕНИИ_НАЗВАНИЯ')
                c['eligible'] = False
        eligible_inns.clear()

    if len(eligible_inns) == 1:
        selected = next((c for c in ranked if c['eligible']), None)
    else:
        selected = None

    if selected and selected['source'] == 'Реестр аккредитации':
        same = [c for c in ranked if c['eligible'] and key_for(c) == key_for(selected)]
        current = [c for c in same if c.get('scope') == 'actual_organization'] or same
        selected = dict(current[0])
        addresses = {normalize(c['address']) for c in current if c['address']}
        if len(addresses) > 1:
            selected['address'] = ''
            selected['postal_code'] = ''
            selected['address_note'] = 'Несколько адресов в действующих записях реестра'

    return selected, ranked


_ACTIVE_LICENSE_STATUSES = frozenset({'действующая', 'действует', 'действующее'})


class LicenseSearch:
    """Поиск по локальному индексу реестра лицензий Рособрнадзора."""

    def __init__(self, cache, config=None, *, by_name=False):
        self.config = config or _DEFAULT_CONFIG
        self.by_name = by_name
        snapshot = current_license_snapshot(Path(cache))
        if not snapshot:
            raise ValueError('Нет скачанного реестра лицензий')
        directory, self.metadata = snapshot
        self.connection = sqlite3.connect(f'file:{directory / "index.sqlite"}?mode=ro', uri=True)
        self.connection.row_factory = sqlite3.Row
        self.cache = {}
        self.names_by_certificate = {}
        self.regions = [row[0] for row in self.connection.execute('SELECT DISTINCT region FROM licenses') if row[0]]
        self.region_options = {}

    def current_name(self, candidate):
        certificate = candidate.get('certificate_id')
        address = address_key(candidate.get('address'))
        if not certificate or not address:
            return None
        if certificate not in self.names_by_certificate:
            rows = self.connection.execute(
                'SELECT full_name, address, status FROM licenses WHERE license_number = ?', (certificate,),
            )
            names = defaultdict(set)
            for name, location, status in rows:
                if name and (status or '').strip().casefold() in _ACTIVE_LICENSE_STATUSES:
                    names[address_key(location)].add(name)
            self.names_by_certificate[certificate] = names
        names = self.names_by_certificate[certificate].get(address, ())
        return next(iter(names)) if len(names) == 1 else None

    def search(self, record):
        significant = meaningful(record, self.config)
        nums = school_numbers(record['name'])
        tokens = [max(significant, key=lambda w: (len(w), w))] if significant else []
        if nums:
            # В индексе разделители номера нормализованы как пробелы.
            # По базовой части собираем также возможных тёзок. Полный номер
            # и вариант названия проверяются после чтения выдачи.
            number_token = normalize(nums[0]).split()[0]
            tokens = [re.match(r'[0-9]+', nums[0])[0]] if self.by_name else [*tokens, number_token]
        if not tokens:
            return [], False
        region = record['region']
        if region not in self.region_options:
            if self.by_name:
                options = [r for r in self.regions if regions_match(region, r, self.config)]
            else:
                options = [r for r in self.regions if geography_matches(region, r)]
            self.region_options[region] = tuple(options)
        region_options = self.region_options[region]
        key = (tuple(tokens), region_options, bool(nums))
        if key not in self.cache:
            if self.by_name and nums:
                condition = "(' ' || search_name || ' ') GLOB ?"
                parameters = [f"* {tokens[0]}[^0-9]*"]
            else:
                condition = ' AND '.join('instr(search_name, ?) > 0' for _ in tokens)
                parameters = list(tokens)
            if region_options:
                region_condition = 'region IN (' + ','.join('?' for _ in region_options) + ')'
                if self.by_name:
                    region_condition = f"({region_condition} OR COALESCE(region, '') = '')"
                condition += ' AND ' + region_condition
                parameters += region_options
            identifiers = '' if self.by_name else 'inn, ogrn, '
            rows = self.connection.execute('SELECT DISTINCT ' + identifiers + 'full_name, short_name, license_number, '
                'status, date_start, region, address, education_levels FROM licenses WHERE ' + condition +
                ' ORDER BY date_start DESC LIMIT 2001', parameters).fetchall()
            self.cache[key] = [dict(row) for row in rows]
        found = self.cache[key]
        result = []
        seen = set()
        for row in found[:2000]:
            duplicate = (row['full_name'], row['license_number'], row['status'], row['address'])
            if not self.by_name:
                duplicate += (row['inn'],)
            if duplicate in seen:
                continue
            seen.add(duplicate)
            active = (row['status'] or '').strip().casefold() in _ACTIVE_LICENSE_STATUSES
            identifiers = {} if self.by_name else {'candidate_inn': row['inn'], 'candidate_ogrn': row['ogrn']}
            address = row['address'] or ''
            branch = bool(re.search(r'\bфилиал\w*\b', normalize(row['full_name'])))
            result.append({**identifiers,
                'candidate_name': row['full_name'], 'short_name': row['short_name'],
                'address': address, 'region': row['region'] or '', 'city': '',
                'postal_code': (re.search(r'\b\d{6}\b', address) or [''])[0],
                'legal_status': 'Действующее' if active else (row['status'] or 'статус неизвестен'),
                'branch_type': 'BRANCH' if self.by_name and branch else '', 'source': 'Реестр лицензий', 'source_url': LICENSE_SOURCE_PAGE,
                'certificate_id': row['license_number'], 'issue_date': row['date_start'],
                'license_status': row['status'], 'legal_status_source': 'Статус лицензии', 'education_levels': json.loads(row['education_levels'] or '[]')})
        return result, len(found) > 2000


class RegistrySearch:
    def __init__(self, cache, config=None):
        self.config = config or _DEFAULT_CONFIG
        current = current_snapshot(Path(cache))
        if not current:
            raise ValueError('Нет скачанного резервного реестра')
        directory, self.metadata = current
        self.connection = sqlite3.connect(f'file:{directory / "index.sqlite"}?mode=ro', uri=True)
        self.connection.row_factory = sqlite3.Row
        self.cache = {}
        self.regions = [row[0] for row in self.connection.execute('SELECT DISTINCT region FROM organizations')]

    def search(self, record):
        significant = meaningful(record, self.config)
        nums = school_numbers(record['name'])
        tokens = [max(significant, key=lambda w: (len(w), w))] if significant else []
        if nums:
            tokens.append(nums[0])
        if not tokens:
            return [], False
        region_options = [r for r in self.regions if geography_matches(record['region'], r)] if record['region'] else []
        key = (tuple(tokens), tuple(region_options))
        if key not in self.cache:
            condition = ' AND '.join('instr(search_name, ?) > 0' for _ in tokens)
            parameters = list(tokens)
            if region_options:
                condition += ' AND region IN (' + ','.join('?' for _ in region_options) + ')'
                parameters += region_options
            rows = self.connection.execute('SELECT DISTINCT inn, ogrn, full_name, short_name, post_address, '
                'region, certificate_status, record_status, is_branch, scope, issue_date, certificate_id '
                f'FROM organizations WHERE {condition} ORDER BY issue_date DESC LIMIT 2001', parameters).fetchall()
            self.cache[key] = [dict(row) for row in rows]
        found = self.cache[key]
        result = []
        seen = set()
        for r in found[:2000]:
            duplicate = (r['inn'], r['full_name'], r['post_address'], r['certificate_status'], r['record_status'], r['scope'])
            if duplicate in seen:
                continue
            seen.add(duplicate)
            address = r['post_address'] or ''
            active = r['certificate_status'] == 'Действующее' and r['record_status'] in {'Действующее', ''}
            result.append({'candidate_inn': r['inn'], 'candidate_ogrn': r['ogrn'], 'candidate_name': r['full_name'],
                'short_name': r['short_name'], 'address': address, 'region': r['region'], 'city': '',
                'postal_code': (re.search(r'\b\d{6}\b', address) or [''])[0],
                'legal_status': 'Действующее' if active else r['certificate_status'] + '/' + r['record_status'],
                'branch_type': 'BRANCH' if str(r['is_branch']).lower() == 'true' else '',
                'source': 'Реестр аккредитации', 'source_url': 'https://isga.obrnadzor.gov.ru/accredreestr/opendata/',
                'certificate_id': r['certificate_id'], 'scope': r['scope'], 'issue_date': r['issue_date']})
        return result, len(found) > 2000


def acceptance_status(selected, ranked, record, config):
    """Предложение оператору не считается подтверждённым сопоставлением."""
    if selected:
        return 'АВТО'
    if not ranked:
        return 'НЕ_НАЙДЕНО'
    thresholds = config.get('scoring', {}).get('thresholds', {})
    best = {}
    for candidate in ranked:
        inn = candidate.get('candidate_inn')
        if inn and (inn not in best or candidate['score'] > best[inn]['score']):
            best[inn] = candidate
    ordered = sorted(best.values(), key=lambda c: c['score'], reverse=True)
    if not ordered:
        return 'ВРУЧНАЯ'
    first = ordered[0]
    margin = first['score'] - ordered[1]['score'] if len(ordered) > 1 else first['score']
    if (not set(first.get('reasons', [])) - {'НЕДОСТАТОЧНЫЙ_ОТРЫВ_КАНДИДАТОВ'}
            and not set(record.get('flags', [])) & {'ПОДОЗРЕНИЕ_НА_ОБРЕЗКУ', 'КОНФЛИКТ_РЕГИОНА', 'ПОДРАЗДЕЛЕНИЕ_ВУЗА', 'УСТАРЕВШЕЕ_НАИМЕНОВАНИЕ', 'СТАРЫЙ_ВЫПУСК', 'РЕГИОН_НЕ_ОПРЕДЕЛЕН', 'НЕИЗВЕСТНАЯ_АББРЕВИАТУРА'}
            and first['score'] >= thresholds.get('review_match_min_score', 75)
            and margin >= thresholds.get('review_candidate_margin', 10)):
        return 'ПРОВЕРИТЬ'
    return 'ВРУЧНАЯ'


def clear_processing_error(group):
    for field in ('processing_source', 'processing_error', 'unprocessed_rows', 'processing_message'):
        group.pop(field, None)


def update_pending_group(group, candidates):
    proposal = max((candidate for candidate in candidates if candidate['eligible']),
                   key=lambda candidate: candidate['score'], default=None)
    clear_processing_error(group)
    blockers = list(group.get('review_blockers', []))
    if any('НЕСКОЛЬКО_ПОЧТОВЫХ_АДРЕСАТОВ' in candidate['reasons'] for candidate in candidates):
        blockers.append('НЕСКОЛЬКО_ПОЧТОВЫХ_АДРЕСАТОВ')
    if blockers:
        proposal = None
    status = 'ПРОВЕРИТЬ' if proposal else 'ВРУЧНАЯ' if candidates or blockers else 'НЕ_НАЙДЕНО'
    group.update(review_candidate=proposal, status=status, decision_reason=blockers[0] if blockers else status)


def with_processing_error(group, source_label, error, members):
    rows = [{key: record.get(key, '') for key in
             ('record_id', 'source_file', 'source_sheet', 'source_row')}
            for record in members]
    locations = defaultdict(list)
    for row in rows:
        label = ' / '.join(str(row[key]) for key in ('source_file', 'source_sheet') if row[key])
        locations[label or row['record_id']].append(str(row['source_row']) if row['source_row'] else row['record_id'])
    details = '; '.join(f"{location}: {', '.join(numbers_)}" for location, numbers_ in locations.items())
    return {**group, 'processing_source': source_label, 'processing_error': error,
            'unprocessed_rows': rows,
            'processing_message': f'{source_label}: {error}. Необработанные строки: {details}.'}


def resolve_source(result, source, search_candidates, config, *, on_progress=None, check_cancel=None,
                   manual_decisions=None, pending_only=False, source_available=lambda: True, current_name=None,
                   only_group=None):
    """Один источник за проход. Заменяем решение и кандидатов только после успешного поиска."""
    by_id = {record['record_id']: record for record in result['records']}
    previous = result.get('resolution', {})
    resolutions = {group['group_id']: group for group in previous.get('groups', [])}
    groups = [group for group in result['groups']
              if (only_group is None or group['group_id'] == only_group)
              and (not pending_only or not resolutions.get(group['group_id'], {}).get('selected'))]
    source_label = {'registry': 'Реестр лицензий', 'dadata': 'DaData'}[source]
    successful = set()
    updated_candidates = []
    new_exclusions = []
    cards = CardIndex(manual_decisions or {})
    retained = defaultdict(list)
    for candidate in previous.get('candidates', []):
        if candidate['source'] != source_label:
            retained[candidate['group_id']].append(candidate)
    for index, group in enumerate(groups, 1):
        if check_cancel:
            check_cancel()
        group_id = group['group_id']
        members = [by_id[rid] for rid in group['record_ids']]
        previous_group = resolutions.get(group_id, {})
        stale_choice = previous_group.get('stale_school_id') if pending_only or only_group is not None else None
        decision = confirmed_for(members, manual_decisions or {}, by_name=True)
        if decision and decision['school_id'] == stale_choice:
            decision = None
        if 'УРОВЕНЬ_ОБРАЗОВАНИЯ_НЕИЗВЕСТЕН' in members[0]['flags']:
            decision = None
        if decision and any(
            incompatible_candidate(member, decision['candidate'], config,
                                   historical_name=bool((decision.get('evidence') or {}).get('historical_period')))
            or (university_unit(member, decision['candidate']) and not unit_confirmed(decision['candidate']))
            for member in members
        ):
            decision = None
        blockers = [code for field, code in (
            ('region', 'РЕГИОН_НЕ_ОПРЕДЕЛЕН'), ('city', 'НАСЕЛЁННЫЙ_ПУНКТ_НЕ_ОПРЕДЕЛЁН')
        ) if not members[0].get(field)]
        if any('КОНФЛИКТ' in flag for flag in members[0].get('flags', [])):
            blockers.insert(0, 'ПРОТИВОРЕЧИЕ_В_ИСТОЧНИКЕ')
        truncated = {
            'registry': previous_group.get('license_truncated', False),
            'dadata': previous_group.get('dadata_truncated', False),
        }
        error = None
        if decision:
            selected = decision['candidate']
            # Сверяем название карточки, уже выбранной оператором, по номеру лицензии и площадке.
            if (current_name and selected.get('source') == 'Реестр лицензий'
                    and selected.get('certificate_id') and address_key(selected.get('address'))):
                official_name = current_name(selected)
                if not official_name and source_available():
                    # Лицензия на этой площадке отсутствует, недействительна или неоднозначна.
                    stale_choice = decision['school_id']
                    decision = None
                elif official_name and official_name != selected['candidate_name']:
                    selected['candidate_name'] = official_name
        if decision:
            ranked = retained[group_id]
        else:
            if not source_available():
                found, truncated[source], error = [], False, 'СНИМОК_НЕДОСТУПЕН'
            else:
                outcome = search_candidates(members[0], group_id)
                found, truncated[source] = outcome[:2]
                error = outcome[2] if len(outcome) > 2 else None
            if error:
                if not previous_group:
                    previous_group = {
                        'group_id': group_id, 'record_ids': group['record_ids'],
                        'source_name': members[0]['name'], 'selected': None,
                        'status': 'НЕ_ОБРАБОТАНО', 'decision_reason': error,
                        'review_candidate': None, 'license_used': False,
                        'license_truncated': False, 'registry_used': False,
                        'registry_truncated': False, 'candidate_count': 0,
                    }
                resolutions[group_id] = with_processing_error(previous_group, source_label, error, members)
                if on_progress:
                    on_progress(index, len(groups))
                continue
            excluded = []
            combined = [*found, *retained[group_id]]
            selected, ranked = choose(members[0], combined, config, by_name=True, excluded=excluded, cards=cards)
            new_exclusions.extend({**candidate, 'group_id': group_id} for candidate in excluded)
            if combined and not ranked:
                blockers.append('НЕСОВМЕСТИМЫЙ_ТИП')
            if any(truncated.values()):
                blockers.append('НЕПОЛНАЯ_ВЫДАЧА')
            if selected and source == 'registry':
                selected = next((c for c in ranked if c['eligible'] and c['source'] == source_label), None)
            if selected:
                for member in members[1:]:
                    checked = assess(member, selected, config, by_name=True)
                    blockers.extend(reason for reason in checked['reasons'] if reason not in blockers)
            if stale_choice or blockers or source != 'registry':
                selected = None
            if (not blockers and not stale_choice and not any(
                    'УРОВЕНЬ_ОБРАЗОВАНИЯ_НЕИЗВЕСТЕН' in member['flags'] for member in members)):
                decision = migrate_legacy(members, ranked, manual_decisions or {})
                if decision:
                    conflicts = {'РАСХОЖДЕНИЕ_СТАТУСОВ', 'НЕСКОЛЬКО_ПОЧТОВЫХ_АДРЕСАТОВ',
                                 'НЕСКОЛЬКО_ПЛОЩАДОК', 'АДРЕС_КОРПУСА_ТРЕБУЕТ_ПРОВЕРКИ'}
                    disputed = any(c['school_id'] == decision['school_id'] and conflicts.intersection(c['reasons'])
                                   for c in ranked)
                    if disputed or any(university_unit(member, decision['candidate']) and
                                       not unit_confirmed(decision['candidate']) for member in members):
                        decision = None
                if decision:
                    selected = decision['candidate']
        status = 'ПРОВЕРЕНО' if decision else 'АВТО' if selected else 'НЕ_НАЙДЕНО'
        resolutions[group_id] = {
            'group_id': group_id, 'record_ids': group['record_ids'], 'source_name': members[0]['name'],
            'selected': selected, 'status': status, 'decision_reason': status,
            'review_blockers': blockers,
            'review_candidate': None,
            'license_used': (source == 'registry' and not decision and source_available())
                            or previous_group.get('license_used', False),
            'license_truncated': truncated['registry'], 'dadata_truncated': truncated['dadata'],
            'registry_used': False, 'registry_truncated': False, 'candidate_count': len(ranked),
        }
        if stale_choice and not decision:
            resolutions[group_id]['stale_school_id'] = stale_choice
        if decision:
            resolutions[group_id].update(manual_decision=True, manual_comment=decision['comment'],
                                         manual_reviewed_at=decision['reviewed_at'],
                                         manual_evidence=decision.get('evidence', {}),
                                         migrated_legacy=decision.get('migrated', False))
        successful.add(group_id)
        updated_candidates.extend({**candidate, 'group_id': group_id} for candidate in ranked)
        if on_progress:
            on_progress(index, len(groups))
    candidates = [candidate for candidate in previous.get('candidates', [])
                  if candidate['group_id'] not in successful]
    excluded_candidates = [c for c in previous.get('excluded_candidates', [])
                           if c['group_id'] not in successful or c['source'] != source_label]
    excluded_candidates.extend(new_exclusions)
    candidates.extend(updated_candidates)
    deduped = {}
    for candidate in candidates:
        key = (candidate['group_id'], candidate['source'], candidate['school_id'],
               candidate['legal_status'], postal_details(candidate)[0])
        deduped.setdefault(key, candidate)
    by_group = {}
    for candidate in deduped.values():
        group_id = candidate['group_id']
        by_group.setdefault(group_id, []).append(candidate)
    for group_id in successful:
        group = resolutions[group_id]
        options = by_group.get(group_id, [])
        group['candidate_count'] = len(options)
        if not group['selected']:
            update_pending_group(group, options)
    result['resolution'] = {
        'license': {}, 'registry': {}, 'requests': [], 'actual_requests': 0, **previous,
        'groups': list(resolutions.values()),
        'candidates': list(deduped.values()),
        'excluded_candidates': excluded_candidates,
    }
    return result


def resolve(result, api, registry, progress=True, on_progress=None, check_cancel=None, config=None, licenses=None,
            manual_decisions=None):
    cfg = config or _DEFAULT_CONFIG
    by_id = {r['record_id']: r for r in result['records']}
    resolutions, candidates = [], []
    for index, group in enumerate(result['groups'], 1):
        if check_cancel:
            check_cancel()
        record = by_id[group['record_ids'][0]]
        found = []
        decision = confirmed_for([by_id[rid] for rid in group['record_ids']], manual_decisions or {})
        selected = decision['candidate'] if decision else None
        ranked = [dict(selected, eligible=True, reasons=[])] if decision else []
        license_used, license_truncated = False, False
        license_inns = set()
        if not selected and licenses is not None:
            if check_cancel:
                check_cancel()
            license_used = True
            licensed, license_truncated = licenses.search(record)
            chosen, license_ranked = choose(record, licensed, cfg)
            if chosen and not license_truncated:
                selected = chosen
            license_inns = {c['candidate_inn'] for c in license_ranked if c['candidate_inn'] and
                            (c['eligible'] or 'НЕДОСТАТОЧНЫЙ_ОТРЫВ_КАНДИДАТОВ' in c['reasons'])}
            ranked.extend(license_ranked)
        registry_used, truncated = False, False
        if not selected and registry is not None:
            if check_cancel:
                check_cancel()
            registry_used = True
            reserve, truncated = registry.search(record)
            chosen, reserve_ranked = choose(record, reserve, cfg)
            # Недостаточный отрыв сохраняет возможные ИНН основного поиска.
            primary_inns = {c['candidate_inn'] for c in ranked if c['eligible'] or
                            c['reasons'] == ['НЕДОСТАТОЧНЫЙ_ОТРЫВ_КАНДИДАТОВ']}
            if chosen and not truncated and (not primary_inns or chosen['candidate_inn'] in primary_inns) \
                    and (not license_inns or chosen['candidate_inn'] in license_inns):
                selected = chosen
            ranked.extend(reserve_ranked)

        conflict = ''
        unverified = None
        dadata_check = None
        if api is not None and not decision:
            if selected:
                # По ИНН уточняем адрес и статус, не заменяя образовательные атрибуты.
                if check_cancel:
                    check_cancel()
                auxiliary = api.search(selected['candidate_inn'], group['group_id'])
                matching = [c for c in auxiliary if c['candidate_inn'] == selected['candidate_inn']]
                primary_inn = selected['candidate_inn']
                if auxiliary and not matching:
                    conflict = 'КОНФЛИКТ_ИНН'
                elif matching:
                    active = [c for c in matching if c['legal_status'] == 'ACTIVE' and c.get('branch_type') in ('MAIN', '', None)]
                    if not active:
                        conflict = 'РЕОРГАНИЗАЦИЯ'
                    else:
                        extra = active[0]
                        enriched = {**selected, **{k: extra.get(k, '') for k in
                            ('address', 'postal_code', 'region', 'city', 'candidate_ogrn', 'candidate_kpp', 'legal_status')},
                            'address_source': 'DaData', 'legal_status_source': 'DaData'}
                        checked = assess(record, enriched, cfg)
                        if checked['eligible'] and len({c.get('address', '') for c in active}) == 1:
                            selected = checked
                        else:
                            conflict = 'ПРОТИВОРЕЧИЕ_РЕКВИЗИТОВ'
                            ranked.append(checked)
                dadata_check = {'group_id': group['group_id'], 'registry_inn': primary_inn,
                                'dadata_inn': (matching or auxiliary)[0]['candidate_inn'] if auxiliary else '',
                                'status': conflict or ('СОВПАДАЕТ' if matching else 'ТРЕБУЕТ_ПРОВЕРКИ')}
                ranked.extend(assess(record, c, cfg) for c in auxiliary)
                if conflict:
                    selected = None
                elif not matching:
                    unverified, selected = selected, None
            else:
                found = []
                da_ranked = []
                proposed = None
                for query in queries(record, cfg):
                    if check_cancel:
                        check_cancel()
                    found.extend(api.search(query, group['group_id']))
                    proposed, da_ranked = choose(record, found, cfg)
                    if proposed:
                        # DaData без подтверждения реестром остаётся предложением оператору.
                        if license_inns and proposed['candidate_inn'] not in license_inns:
                            conflict = 'КОНФЛИКТ_ИНН'
                        break
                ranked.extend(da_ranked)
                dadata_check = {'group_id': group['group_id'], 'registry_inn': '',
                                'dadata_inn': proposed['candidate_inn'] if proposed else '',
                                'status': conflict or 'ТРЕБУЕТ_ПРОВЕРКИ'}
            if check_cancel:
                check_cancel()

        if selected and api is None and not decision:
            unverified, selected = selected, None
        if license_truncated or truncated:
            selected = unverified = None

        unique = {}
        for c in ranked:
            key = (c['source'], c['candidate_inn'], c['candidate_name'], c['address'], c['legal_status'])
            unique[key] = c
        candidates.extend({**c, 'group_id': group['group_id']} for c in unique.values())

        if conflict:
            status = conflict
        elif unverified:
            status = 'ЮРИДИЧЕСКИЙ_СТАТУС_НЕ_ПОДТВЕРЖДЁН'
        elif selected:
            status = 'ПРОВЕРЕНО' if decision else 'СОПОСТАВЛЕНО'
        elif any('ОБРЕЗАННОЕ_НАЗВАНИЕ' in c['reasons'] for c in ranked) or 'ПОДОЗРЕНИЕ_НА_ОБРЕЗКУ' in record.get('flags', []):
            status = 'ПРОВЕРИТЬ_ОБРЕЗКА'
        elif any('КОНФЛИКТ_РЕГИОНА' in c['reasons'] or 'REGION_НЕ_СОВПАЛ' in c['reasons'] for c in ranked) or 'КОНФЛИКТ_РЕГИОНА' in record.get('flags', []):
            status = 'ПРОВЕРИТЬ_КОНФЛИКТ_РЕГИОНА'
        elif any('НЕПОДТВЕРЖДЕННОЕ_ПРАВОПРЕЕМСТВО' in c['reasons'] or 'СТАРЫЙ_ВЫПУСК_ТРЕБУЕТ_ПРОВЕРКИ' in c['reasons'] for c in ranked) or 'СТАРЫЙ_ВЫПУСК' in record.get('flags', []):
            status = 'ПРОВЕРИТЬ_ПРАВОПРЕЕМСТВО'
        elif any('НЕДОСТАТОЧНЫЙ_ОТРЫВ_КАНДИДАТОВ' in c['reasons'] for c in ranked):
            status = 'ПРОВЕРИТЬ_ОТРЫВ'
        elif any(c['eligible'] for c in ranked):
            status = 'НЕОДНОЗНАЧНО'
        elif not ranked:
            status = 'НЕ_НАЙДЕНО'
        else:
            status = 'НЕ_СОПОСТАВЛЕНО'

        final_status = 'ВРУЧНАЯ' if conflict or license_truncated or truncated else acceptance_status(selected, ranked, record, cfg)
        if decision:
            final_status = 'ПРОВЕРЕНО'
        elif unverified:
            final_status = 'ПРОВЕРИТЬ'
        review_candidate = (unverified or max(ranked, key=lambda c: c['score'])) if final_status == 'ПРОВЕРИТЬ' else None
        resolutions.append({'group_id': group['group_id'], 'record_ids': group['record_ids'],
            'source_name': record['name'], 'selected': selected, 'status': final_status, 'review_candidate': review_candidate,
            'dadata_check': dadata_check,
            'decision_reason': status,
            'license_used': license_used, 'license_truncated': license_truncated,
            'registry_used': registry_used, 'registry_truncated': truncated,
            'candidate_count': len(unique)})
        if decision:
            resolutions[-1].update(manual_decision=True, manual_comment=decision['comment'],
                                   manual_reviewed_at=decision['reviewed_at'])
        if progress:
            requests_count = api.actual_requests if api is not None else 0
            print(f"{index}/{len(result['groups'])}: {status}; DaData={requests_count}", flush=True)
        if on_progress:
            on_progress(index, len(result['groups']))
    result['dadata_checks'] = [g['dadata_check'] for g in resolutions if g['dadata_check']]
    result['dadata_candidates'] = [c for c in candidates if c['source'] == 'DaData']
    result['resolution'] = {'groups': resolutions, 'candidates': candidates,
                            'requests': api.requests if api is not None else [],
                            'actual_requests': api.actual_requests if api is not None else 0,
                            'license': licenses.metadata if licenses is not None else {},
                            'registry': registry.metadata if registry is not None else {}}
    return result
