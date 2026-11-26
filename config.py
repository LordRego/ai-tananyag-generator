# -*- coding: utf-8 -*-
r"""
config.py  -  közös beállítások és nyelvkezelés (ÚJ FÁJL, minden szkript ezt használja)

Itt dől el:
  - a projekt mappái (mindig a szkriptek melletti mappa, így minden szkript ugyanazt látja),
  - a célnyelv (alapértelmezés: magyar),
  - az adott nyelvhez tartozó Edge TTS hang,
  - a settings.json beolvasása.

A célnyelv kiválasztásának sorrendje (az első talált érték nyer):
    1. parancssor:            python generate_content.py --lang en
    2. környezeti változó:    TANANYAG_LANG=en
    3. settings.json:         "target_language": "en"
    4. alapértelmezés:        hu (magyar)

A generate_content.py a választott nyelvet beleírja a content.json-ba ("language" mező),
a további lépések (PPT, hang, videó) onnan olvassák, így nem kell mindenhol újra megadni.
"""

import json
import os
from pathlib import Path

# ----------------------------------------------------------------------------
# MAPPÁK
# ----------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "input"
PROMPTS_DIR = BASE_DIR / "prompts"
OUTPUT_DIR = BASE_DIR / "output"
SETTINGS_FILE = BASE_DIR / "settings.json"
CONTENT_JSON = OUTPUT_DIR / "content.json"

DEFAULT_LANGUAGE = "hu"

# ----------------------------------------------------------------------------
# TÁMOGATOTT CÉLNYELVEK:  kód -> (angol név, saját név, alapértelmezett Edge TTS hang)
# Új nyelv felvétele: egy új sor. A hangok listája:  python -m edge_tts --list-voices
# ----------------------------------------------------------------------------
LANGUAGES = {
    "hu": ("Hungarian", "magyar", "hu-HU-NoemiNeural"),
    "en": ("English", "English", "en-US-AriaNeural"),
    "en-GB": ("English (UK)", "English (UK)", "en-GB-SoniaNeural"),
    "de": ("German", "Deutsch", "de-DE-KatjaNeural"),
    "fr": ("French", "français", "fr-FR-DeniseNeural"),
    "es": ("Spanish", "español", "es-ES-ElviraNeural"),
    "es-MX": ("Spanish (Mexico)", "español (México)", "es-MX-DaliaNeural"),
    "it": ("Italian", "italiano", "it-IT-ElsaNeural"),
    "pt": ("Portuguese (Brazil)", "português (Brasil)", "pt-BR-FranciscaNeural"),
    "pt-PT": ("Portuguese (Portugal)", "português (Portugal)", "pt-PT-RaquelNeural"),
    "nl": ("Dutch", "Nederlands", "nl-NL-ColetteNeural"),
    "pl": ("Polish", "polski", "pl-PL-ZofiaNeural"),
    "cs": ("Czech", "čeština", "cs-CZ-VlastaNeural"),
    "sk": ("Slovak", "slovenčina", "sk-SK-ViktoriaNeural"),
    "ro": ("Romanian", "română", "ro-RO-AlinaNeural"),
    "hr": ("Croatian", "hrvatski", "hr-HR-GabrijelaNeural"),
    "sl": ("Slovenian", "slovenščina", "sl-SI-PetraNeural"),
    "sr": ("Serbian", "српски", "sr-RS-SophieNeural"),
    "bg": ("Bulgarian", "български", "bg-BG-KalinaNeural"),
    "el": ("Greek", "Ελληνικά", "el-GR-AthinaNeural"),
    "ru": ("Russian", "русский", "ru-RU-SvetlanaNeural"),
    "uk": ("Ukrainian", "українська", "uk-UA-PolinaNeural"),
    "tr": ("Turkish", "Türkçe", "tr-TR-EmelNeural"),
    "sv": ("Swedish", "svenska", "sv-SE-SofieNeural"),
    "da": ("Danish", "dansk", "da-DK-ChristelNeural"),
    "nb": ("Norwegian", "norsk", "nb-NO-PernilleNeural"),
    "fi": ("Finnish", "suomi", "fi-FI-NooraNeural"),
    "ja": ("Japanese", "日本語", "ja-JP-NanamiNeural"),
    "zh": ("Chinese (Mandarin)", "中文", "zh-CN-XiaoxiaoNeural"),
    "ko": ("Korean", "한국어", "ko-KR-SunHiNeural"),
    "ar": ("Arabic", "العربية", "ar-SA-ZariyahNeural"),
    "he": ("Hebrew", "עברית", "he-IL-HilaNeural"),
    "hi": ("Hindi", "हिन्दी", "hi-IN-SwaraNeural"),
    "id": ("Indonesian", "Bahasa Indonesia", "id-ID-GadisNeural"),
    "vi": ("Vietnamese", "Tiếng Việt", "vi-VN-HoaiMyNeural"),
    "th": ("Thai", "ไทย", "th-TH-PremwadeeNeural"),
}

# ----------------------------------------------------------------------------
# SETTINGS.JSON  (minden kulcs elhagyható, ilyenkor az alábbi alapértékek élnek)
# ----------------------------------------------------------------------------
DEFAULT_SETTINGS = {
    "target_language": DEFAULT_LANGUAGE,
    "model": "qwen3:4b-instruct",
    "num_ctx": 16384,
    "num_predict": 6000,
    "rate": "+1%",
    "voices": {},            # pl. {"hu": "hu-HU-TamasNeural"}
    "course_line": "",       # a címdia alsó sora (üresen hagyva nem jelenik meg)
    "author_line": "",       # a címdia alsó sora (üresen hagyva nem jelenik meg)
    "pronunciation": {},     # pl. {"en": {"GPU": "G P U"}}
}


def load_settings():
    settings = dict(DEFAULT_SETTINGS)
    if SETTINGS_FILE.exists():
        try:
            user = json.loads(SETTINGS_FILE.read_text(encoding="utf-8-sig"))
        except json.JSONDecodeError as error:
            raise ValueError("A settings.json hibás JSON: %s" % error)
        settings.update({k: v for k, v in user.items() if not k.startswith("_")})
    return settings


# ----------------------------------------------------------------------------
# NYELVFELOLDÁS
# ----------------------------------------------------------------------------
def _aliases():
    table = {}
    for code, (english, native, _voice) in LANGUAGES.items():
        table[code.lower()] = code
        table[english.lower()] = code
        table[native.lower()] = code
    return table


def resolve_language(value):
    """'hu', 'Hungarian', 'magyar', 'pt-BR' ... -> a LANGUAGES kulcsa."""
    key = str(value).strip().lower().replace("_", "-")
    table = _aliases()
    if key in table:
        return table[key]
    base = key.split("-")[0]          # pl. de-AT -> de
    if base in table:
        return table[base]
    raise ValueError("Ismeretlen nyelv: '%s'. Támogatott kódok: %s"
                     % (value, ", ".join(LANGUAGES)))


def get_language(cli_value=None):
    """Célnyelv: parancssor > TANANYAG_LANG > settings.json > magyar."""
    for source in (cli_value, os.environ.get("TANANYAG_LANG"), load_settings().get("target_language")):
        if source and str(source).strip():
            return resolve_language(source)
    return DEFAULT_LANGUAGE


def language_of_content(data):
    """A content.json-ban rögzített nyelv (régi fájloknál: a beállított/alapértelmezett)."""
    value = data.get("language") if isinstance(data, dict) else None
    if value:
        try:
            return resolve_language(value)
        except ValueError:
            pass
    return get_language()


def language_names(code):
    english, native, _ = LANGUAGES[code]
    return english, native


def get_voice(code, override=None):
    if override:
        return override
    custom = load_settings().get("voices") or {}
    if custom.get(code):
        return custom[code]
    return LANGUAGES[code][2]


# ----------------------------------------------------------------------------
# NYELVFÜGGŐ SZÖVEGJAVÍTÁSOK
# ----------------------------------------------------------------------------
# A magyar mintatartalomban talált elírások (csak magyarnál futnak le).
HU_TYPO_FIXES = {
    "speciálizáció": "specializáció",
    "Speciálizáció": "Specializáció",
    "speciálizációval": "specializációval",
    "megszerése": "megszerzése",
}

# Kiejtési javítások a gépi hangnak (csak magyarnál; más nyelvhez a settings.json-ban adhatsz meg).
HU_PRONUNCIATION = {
    "HPC": "h p c",
    "MI-": "em i ",
    "MI ": "em i ",
    "e-learning": "í-lörning",
    "Dr.": "doktor",
    "computer science": "kompjúter szájensz",
}


def _base(code):
    return code.split("-")[0]


def fix_text(text, code):
    if _base(code) == "hu":
        for wrong, right in HU_TYPO_FIXES.items():
            text = text.replace(wrong, right)
    return text


def pronunciation_map(code):
    table = dict(HU_PRONUNCIATION) if _base(code) == "hu" else {}
    custom = (load_settings().get("pronunciation") or {}).get(code, {})
    table.update(custom)
    return table
