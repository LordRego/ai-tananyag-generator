# -*- coding: utf-8 -*-
r"""
generate_audio.py  -  3. lépés: content.json narrációk -> jelenetenkénti MP3 fájlok (Edge TTS)

Elhelyezés:  TananyagKeszito\generate_audio.py   (a generate_ppt.py mellé)
Bemenet:     TananyagKeszito\output\content.json   (a nyelvet a "language" mezőből olvassa)
Kimenet:     TananyagKeszito\output\audio\scene_1.mp3, scene_2.mp3, ...

Telepítés (egyszer):  pip install edge-tts
Internetkapcsolat kell hozzá (a Microsoft Edge hangszolgáltatását használja, ingyenes).

A hang a célnyelvhez igazodik (magyar: hu-HU-NoemiNeural). Más hang:
    python generate_audio.py --voice hu-HU-TamasNeural
    vagy a settings.json "voices" részében nyelvenként megadva.
Az elérhető hangok listája:  python -m edge_tts --list-voices

Használat:
    python generate_audio.py            -> az összes jelenet
    python generate_audio.py 3          -> csak a 3. jelenet (ha újra akarod csinálni)
"""

import argparse
import asyncio
import json
import os
import re
import sys

import edge_tts

import config

# ----------------------------------------------------------------------------
# BEÁLLÍTÁSOK
# ----------------------------------------------------------------------------
BASE = os.path.dirname(os.path.abspath(__file__))
JSON_PATH = os.path.join(BASE, "output", "content.json")
AUDIO_DIR = os.path.join(BASE, "output", "audio")


def prepare_text(text, lang):
    text = config.fix_text(text, lang)
    for original, spoken in config.pronunciation_map(lang).items():
        text = text.replace(original, spoken)
    text = re.sub(r"[*_#`]+", "", text)      # markdown maradványok ne hangozzanak el
    return text.strip()


async def make_one(number, text, lang, voice, rate):
    os.makedirs(AUDIO_DIR, exist_ok=True)
    path = os.path.join(AUDIO_DIR, "scene_%d.mp3" % number)
    communicate = edge_tts.Communicate(prepare_text(text, lang), voice, rate=rate)
    await communicate.save(path)
    print("  kész: " + path)


async def main(only, voice_override):
    if not os.path.exists(JSON_PATH):
        print("HIBA: nem találom a fájlt: " + JSON_PATH)
        sys.exit(1)

    with open(JSON_PATH, encoding="utf-8") as f:
        data = json.load(f)

    lang = config.language_of_content(data)
    voice = config.get_voice(lang, voice_override)
    rate = config.load_settings()["rate"]
    scenes = data["video"]["scenes"]

    print("Hang készítése (nyelv: %s, hang: %s)..." % (lang, voice))
    try:
        for scene in scenes:
            number = scene["scene_number"]
            if only is not None and number != only:
                continue
            await make_one(number, scene["narration"], lang, voice, rate)
    except Exception as error:
        print("HIBA a hangkészítéskor: %s" % error)
        print("Ellenőrizd az internetkapcsolatot és a hang nevét (%s). "
              "Elérhető hangok:  python -m edge_tts --list-voices" % voice)
        sys.exit(1)

    print("Kész! A hangfájlok itt vannak: " + AUDIO_DIR)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Narrációs MP3-ak készítése a content.json alapján.")
    parser.add_argument("scene", nargs="?", type=int, help="csak ez a jelenetsorszám")
    parser.add_argument("--voice", help="Edge TTS hang neve (felülírja a nyelv alapértelmezett hangját)")
    args = parser.parse_args()

    # Windowson ez megelőzi a leálláskor megjelenő "Event loop is closed" hibaüzenetet.
    if sys.platform.startswith("win"):
        asyncio.set_event_loop_policy(asyncio.WindowsSelectorEventLoopPolicy())
    asyncio.run(main(args.scene, args.voice))
