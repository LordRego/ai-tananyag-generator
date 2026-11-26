# -*- coding: utf-8 -*-
r"""
transcribe.py  -  0. lépés (OPCIONÁLIS, ÚJ FÁJL): videó/hang -> input\transkript.txt

Ha nincs kész leiratod, ez a szkript készít egyet a videó vagy hangfájl beszédéből.
A beszéd nyelvét automatikusan felismeri (bármilyen nyelv lehet), és az ORIGINÁL
nyelven írja le (nem fordít) – a fordítást a generate_content.py végzi a célnyelvre.

Telepítés (egyszer):  pip install faster-whisper

Használat:
    python transcribe.py input\eloadas.mp4
    python transcribe.py input\eloadas.mp4 --model medium
    python transcribe.py input\eloadas.mp4 --input-lang de      (ha az automatikus felismerés téved)
"""

import argparse
import sys
from pathlib import Path

import config


def main():
    parser = argparse.ArgumentParser(description="Videó/hang leiratozása (a nyelv automatikusan felismerve).")
    parser.add_argument("media", help="videó vagy hangfájl útvonala")
    parser.add_argument("--model", default="small", help="Whisper modell: tiny, base, small, medium, large-v3 (alap: small)")
    parser.add_argument("--input-lang", default=None, help="a beszéd nyelve (pl. hu, en, de); üresen: automatikus felismerés")
    parser.add_argument("--out", default=str(config.INPUT_DIR / "transkript.txt"), help="kimeneti szövegfájl")
    args = parser.parse_args()

    media = Path(args.media)
    if not media.exists():
        print("HIBA: nem találom a fájlt: %s" % media)
        sys.exit(1)

    try:
        from faster_whisper import WhisperModel
    except ImportError:
        print("HIBA: hiányzik a faster-whisper.  Telepítsd:  pip install faster-whisper")
        sys.exit(1)

    print("Modell betöltése (%s)... (első futáskor letölti)" % args.model)
    model = WhisperModel(args.model, device="cpu", compute_type="int8")

    print("Leiratozás...")
    segments, info = model.transcribe(str(media), language=args.input_lang, task="transcribe", vad_filter=True)
    print("Felismert nyelv: %s (valószínűség: %.0f%%)" % (info.language, info.language_probability * 100))

    lines = [seg.text.strip() for seg in segments if seg.text.strip()]
    text = "\n".join(lines)
    if not text:
        print("HIBA: nem sikerült beszédet felismerni.")
        sys.exit(1)

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(text, encoding="utf-8")
    print("Kész! A leirat (%d karakter) itt van: %s" % (len(text), out))


if __name__ == "__main__":
    main()
