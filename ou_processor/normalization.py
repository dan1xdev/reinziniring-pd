"""Поисковая нормализация без изменения исходных и официальных названий."""

import json
from pathlib import Path
import re
import unicodedata

DEFAULT_CONFIG_PATH = Path(__file__).resolve().parents[1] / "config.json"


def _load_default_config():
    if DEFAULT_CONFIG_PATH.exists():
        try:
            return json.loads(DEFAULT_CONFIG_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


_DEFAULT_CONFIG = _load_default_config()

ABBREVIATIONS = _DEFAULT_CONFIG.get("abbreviations", {
    "гбоу": "государственное бюджетное общеобразовательное учреждение",
    "гбпоу": "государственное бюджетное профессиональное образовательное учреждение",
    "гапоу": "государственное автономное профессиональное образовательное учреждение",
    "мбоу": "муниципальное бюджетное общеобразовательное учреждение",
    "маоу": "муниципальное автономное общеобразовательное учреждение",
    "мкоу": "муниципальное казенное общеобразовательное учреждение",
    "моу": "муниципальное общеобразовательное учреждение",
    "гоу": "государственное общеобразовательное учреждение",
    "гаоу": "государственное автономное общеобразовательное учреждение",
    "чоу": "частное общеобразовательное учреждение",
    "чпоу": "частное профессиональное образовательное учреждение",
    "аноо": "автономная некоммерческая общеобразовательная организация",
    "ано": "автономная некоммерческая организация",
    "ноу": "негосударственное образовательное учреждение",
    "сош": "средняя общеобразовательная школа",
    "сш": "средняя школа",
    "оош": "основная общеобразовательная школа",
    "цо": "центр образования",
    "оц": "образовательный центр",
    "сп": "структурное подразделение",
    "им": "имени",
    "им.": "имени",
})

INSTITUTION_TYPES = _DEFAULT_CONFIG.get("institution_types", [
    {"type": "СПО", "pattern": r"\b(?:колледж\w*|техникум\w*|училищ\w*)"},
    {"type": "ВУЗ", "pattern": r"\b(?:университет\w*|институт\w*|академи\w*)"},
    {"type": "ШКОЛА", "pattern": r"\b(?:школ\w*|лицей\w*|лицея|гимнази\w*|цо\b|центр(?:а)?\s+образования|образовательн\w*\s+центр\w*)"},
])


def text(value):
    return "" if value is None else str(value).strip()


def normalize(value):
    val = text(value)
    # Разделяем склеенные инициалы (например "А.А." -> "А. А.")
    val = re.sub(r"(?<=[а-яa-zА-ЯA-Z])\.(?=[а-яa-zА-ЯA-Z]\.)", ". ", val)
    # NFKC превращает № в No, поэтому защищаем обозначение до преобразования.
    val = unicodedata.normalize("NFKC", val.replace("№", " номер "))
    val = val.casefold()
    val = re.sub(r"\b(?:no\.?|n[°º])\s*(?=\d)", "номер ", val)
    val = re.sub(r"[\W_]+", " ", val, flags=re.UNICODE)
    return " ".join(val.split())


def expanded_key(value, config=None):
    abbr_map = config.get("abbreviations", ABBREVIATIONS) if config else ABBREVIATIONS
    words = normalize(value).split()
    words = [abbr_map.get(word, "имени" if word == "им" else word) for word in words]
    return " ".join(words)


_NUMBER_PART = r'[0-9]+(?:[а-яёa-z]|\s+[а-яёa-z](?=\s*(?:$|[»"/–—-])))?'
_SCHOOL_NUMBER = rf"{_NUMBER_PART}(?:\s*[/\-–—]\s*(?:{_NUMBER_PART}|[а-яёa-z]))*"
_NUMBER_PATTERN = re.compile(rf"(?:№|\b(?:номер|no\.?|n[°º]))\s*({_SCHOOL_NUMBER})(?!\w)")
_BARE_SCHOOL_NUMBER = re.compile(
    rf"\b(?:школа|сош|сш|оош|лицей|гимназия|колледж|техникум)\s+({_SCHOOL_NUMBER})(?!\w)"
)
_NUMBER_SEPARATORS = str.maketrans({"–": "-", "—": "-"})


def numbers(value, *, implied=False):
    raw = unicodedata.normalize("NFKC", text(value).casefold().replace("№", " номер "))
    found = _NUMBER_PATTERN.findall(raw)
    if not found and implied:
        found = _BARE_SCHOOL_NUMBER.findall(raw)
    return tuple(re.sub(r"\s+", "", number).translate(_NUMBER_SEPARATORS) for number in found)


def institution_type(value, config=None):
    types_list = config.get("institution_types", INSTITUTION_TYPES) if config else INSTITUTION_TYPES
    val = expanded_key(value, config=config)
    for item in types_list:
        label = item["type"] if isinstance(item, dict) else item[1]
        pattern = item["pattern"] if isinstance(item, dict) else item[0]
        if re.search(pattern, val):
            return label
    return ""


def abbreviation_flags(value, config=None):
    cfg = config if config is not None else _DEFAULT_CONFIG
    abbr_map = cfg.get("abbreviations", ABBREVIATIONS)
    key = normalize(value)
    flags = []
    if any(word in abbr_map for word in key.split()):
        flags.append("СОКРАЩЕНИЯ")
    if not institution_type(value, config=config) and len(key.split()) <= 5:
        flags.append("НЕЯСНОЕ_НАЗВАНИЕ")

    words = re.findall(r"[a-zа-яё]+", text(value), flags=re.IGNORECASE)
    known = {normalize(word) for word in abbr_map}
    known.update(normalize(word) for word in cfg.get("abbreviation_exceptions", []))
    known.update(normalize(word) for word in cfg.get("stop_words", []))
    # Сплошной верхний регистр — оформление названия, а не признак каждого сокращения.
    # Отдельное короткое слово или сокращение среди обычных слов проверяем по словарю.
    all_upper_title = len(words) > 1 and all(word.isupper() for word in words)
    if not all_upper_title and any(
            2 <= len(word) <= 6 and word.isupper() and normalize(word) not in known
            for word in words):
        flags.append("НЕИЗВЕСТНАЯ_АББРЕВИАТУРА")
    return flags
