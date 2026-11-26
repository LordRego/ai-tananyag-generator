# -*- coding: utf-8 -*-
r"""
generate_content.py  -  1. lépés: transzkript (BÁRMELY nyelven) -> content.json (a KIVÁLASZTOTT célnyelven)

Bemenet:   input\transkript.txt      (bármilyen nyelvű szöveg)
           prompts\master_prompt.txt (nyelvfüggetlen utasítások)
Kimenet:   output\content.json       (kizárólag a célnyelven + "language" mező)

Használat:
    python generate_content.py                  -> magyar tananyag (alapértelmezés)
    python generate_content.py --lang en        -> angol tananyag
    python generate_content.py --lang de --input input\masik.txt
    python generate_content.py --list-languages
"""

import argparse
import json
import sys
from pathlib import Path
import traceback

from ollama import chat
from pydantic import BaseModel, Field, ValidationError

import config

# --------------------------------------------------
# 1. JSON ADATSZERKEZETEK
# --------------------------------------------------


class Project(BaseModel):
    title: str
    summary: str
    learning_objectives: list[str]


class DiagramItem(BaseModel):
    icon: str = Field(description="exactly one emoji")
    label: str = Field(description="2-4 words")
    sub: str = Field(description="optional short caption, max 6 words, may be empty")


class Slide(BaseModel):
    slide_number: int
    title: str
    key_message: str
    bullet_points: list[str]
    visual_direction: str
    diagram_type: str = Field(default="chain", description="one of: chain, flow, hub, cards")
    diagram_center: str = Field(description="1-2 words for the center of a 'hub' diagram, otherwise empty")
    diagram_items: list[DiagramItem]


class Presentation(BaseModel):
    slides: list[Slide]


class Scene(BaseModel):
    scene_number: int
    slide_number: int
    duration_seconds: int
    narration: str
    visual_description: str
    on_screen_text: str


class Video(BaseModel):
    scenes: list[Scene]


class LearningMaterial(BaseModel):
    project: Project
    presentation: Presentation
    video: Video


# --------------------------------------------------
# 1/b. KÉZI JSON-SÉMA az Ollama-nak (nem függ a Pydantic sémagenerálásától)
# --------------------------------------------------

def _obj(props):
    return {"type": "object", "required": list(props), "additionalProperties": False, "properties": props}


def _arr(items):
    return {"type": "array", "items": items}


_STR = {"type": "string"}
_INT = {"type": "integer"}

SCHEMA = _obj({
    "project": _obj({
        "title": _STR,
        "summary": _STR,
        "learning_objectives": _arr(_STR),
    }),
    "presentation": _obj({
        "slides": _arr(_obj({
            "slide_number": _INT,
            "title": _STR,
            "key_message": _STR,
            "bullet_points": _arr(_STR),
            "visual_direction": _STR,
            "diagram_type": {"type": "string", "enum": ["chain", "flow", "hub", "cards"]},
            "diagram_center": _STR,
            "diagram_items": _arr(_obj({"icon": _STR, "label": _STR, "sub": _STR})),
        })),
    }),
    "video": _obj({
        "scenes": _arr(_obj({
            "scene_number": _INT,
            "slide_number": _INT,
            "duration_seconds": _INT,
            "narration": _STR,
            "visual_description": _STR,
            "on_screen_text": _STR,
        })),
    }),
})


# --------------------------------------------------
# 2. SEGÉDFÜGGVÉNYEK
# --------------------------------------------------

def read_file(path: Path) -> str:
    if not path.exists():
        raise FileNotFoundError("A fájl nem található: %s" % path)
    return path.read_text(encoding="utf-8-sig")


def build_system_prompt(master_prompt: str, code: str) -> str:
    """A nyelvfüggetlen master prompt + határozott célnyelvi utasítás a végén."""
    english, native = config.language_names(code)
    target = "%s (%s)" % (english, native)

    prompt = master_prompt.replace("{target_language}", target)

    prompt += (
        "\n\n=== OUTPUT LANGUAGE (MANDATORY) ===\n"
        "The source transcript may be written in ANY language; detect it yourself and understand it fully.\n"
        "Write EVERY text value of the JSON (titles, summary, objectives, key messages, bullet points, "
        "diagram labels, narration, on-screen text, visual descriptions) EXCLUSIVELY in %s.\n"
        "Do NOT output parallel or bilingual text. Do NOT copy sentences in the source language. "
        "Keep proper names, product names and widely used acronyms as they are.\n"
        "The narration must be natural spoken %s that a text-to-speech voice can read aloud."
        % (target, english)
    )
    return prompt


def build_user_message(transcript: str, code: str) -> str:
    english, native = config.language_names(code)
    return (
        "Create the learning material from the transcript below. "
        "The transcript can be in any language. "
        "Write all output exclusively in %s (%s).\n\nTRANSCRIPT:\n%s"
        % (english, native, transcript)
    )


# --------------------------------------------------
# 3. AI TARTALOMGENERÁLÁS
# --------------------------------------------------

def generate_content(lang_arg=None, input_path=None):
    settings = config.load_settings()
    code = config.get_language(lang_arg)
    english, native = config.language_names(code)

    input_file = Path(input_path) if input_path else config.INPUT_DIR / "transkript.txt"
    prompt_file = config.PROMPTS_DIR / "master_prompt.txt"

    print("Tananyagkészítés elindult...")
    print("Célnyelv: %s (%s) [%s]" % (english, native, code))

    transcript = read_file(input_file)
    master_prompt = read_file(prompt_file)

    if not transcript.strip():
        raise ValueError("A transzkript fájl üres!")

    system_prompt = build_system_prompt(master_prompt, code)
    user_message = build_user_message(transcript, code)

    num_ctx = int(settings["num_ctx"])
    num_predict = int(settings["num_predict"])

    # Durva becslés: ~3 karakter / token. A kontextusablak a bemenetet ÉS a kimenetet együtt tartalmazza.
    est_input_tokens = (len(system_prompt) + len(user_message)) // 3
    if est_input_tokens + num_predict > num_ctx:
        print("FIGYELEM: a transzkript valószínűleg túl hosszú a beállított kontextusablakhoz "
              "(becslés: ~%d bemeneti token + %d kimeneti token > num_ctx=%d)."
              % (est_input_tokens, num_predict, num_ctx))
        print("          Emeld a settings.json \"num_ctx\" értékét, vagy rövidítsd/darabold a transzkriptet.")

    print("Transzkript beolvasva (%d karakter)." % len(transcript))
    print("AI modell betöltése és feldolgozás (%s)..." % settings["model"])

    response = chat(
        model=settings["model"],
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_message},
        ],
        format=SCHEMA,
        options={
            "temperature": 0,
            "num_ctx": num_ctx,
            "num_predict": num_predict,
        },
        stream=False,
    )

    print("AI válasz megérkezett.")

    try:
        material = LearningMaterial.model_validate_json(response.message.content)
    except ValidationError as error:
        raise ValueError(
            "A modell válasza nem felelt meg a sémának (valószínűleg levágta a num_predict határ). "
            "Emeld a settings.json \"num_predict\" értékét és futtasd újra.\n%s" % error
        )

    # PPT és videó jeleneteinek ellenőrzése
    slide_numbers = {s.slide_number for s in material.presentation.slides}
    if not slide_numbers:
        raise ValueError("A modell nem készített diákat!")

    for scene in material.video.scenes:
        if scene.slide_number not in slide_numbers:
            raise ValueError("A(z) %d. jelenet nem létező diához kapcsolódik." % scene.scene_number)
        if not scene.narration.strip():
            raise ValueError("A(z) %d. jelenet narrációja üres." % scene.scene_number)

    # A nyelvet a content.json-ba írjuk, a többi lépés onnan olvassa.
    data = {"language": code, "language_name": english}
    data.update(material.model_dump())

    config.CONTENT_JSON.parent.mkdir(parents=True, exist_ok=True)
    config.CONTENT_JSON.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    print("--------------------------------")
    print("A TANANYAG SIKERESEN ELKÉSZÜLT!")
    print("--------------------------------")
    print("Nyelv: %s (%s)" % (english, code))
    print("Diák száma: %d" % len(material.presentation.slides))
    print("Videójelenetek száma: %d" % len(material.video.scenes))
    print("Mentés helye: %s" % config.CONTENT_JSON)


# --------------------------------------------------
# 4. PROGRAM INDÍTÁSA
# --------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Tananyag generálása transzkriptből (bármely bemeneti nyelv -> célnyelv).")
    parser.add_argument("--lang", help="célnyelv kódja vagy neve (alapértelmezés: magyar / hu)")
    parser.add_argument("--input", help="a transzkript fájl útvonala (alapértelmezés: input/transkript.txt)")
    parser.add_argument("--list-languages", action="store_true", help="támogatott célnyelvek listája")
    parser.add_argument("--debug", action="store_true", help="részletes hibakiírás (traceback)")
    parser.add_argument("--no-pause", action="store_true", help="ne várjon Enterre a végén")
    args = parser.parse_args()

    if args.list_languages:
        for code, (english, native, voice) in config.LANGUAGES.items():
            print("%-6s %-24s %-22s %s" % (code, english, native, voice))
        return

    exit_code = 0
    try:
        generate_content(args.lang, args.input)
    except Exception as error:
        print("\nHIBA TÖRTÉNT:")
        print(error)
        if args.debug:
            traceback.print_exc()
        exit_code = 1

    if not args.no_pause and sys.stdin.isatty():
        input("\nNyomj Entert a kilépéshez...")
    sys.exit(exit_code)


if __name__ == "__main__":
    main()
