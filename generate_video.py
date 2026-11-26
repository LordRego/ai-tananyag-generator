# -*- coding: utf-8 -*-
r"""
generate_video.py  -  4. lépés: dia-képek + narráció MP3-ak -> oktatóvideó (MP4)

Elhelyezés:  TananyagKeszito\generate_video.py   (a többi script mellé)

Bemenet:
    TananyagKeszito\output\content.json
    TananyagKeszito\output\audio\scene_1.mp3 ...      (generate_audio.py készíti)
    TananyagKeszito\output\slides_png\*.png           (a PowerPointból exportált diák)
Kimenet:
    TananyagKeszito\output\tananyag.mp4

Telepítés (egyszer):  pip install imageio-ffmpeg
(Ez hozza a videókészítő ffmpeg programot, külön telepíteni nem kell semmit.)

A diákat Windowson + PowerPointtal a szkript AUTOMATIKUSAN exportálja (pywin32),
ha nincs kép, vagy a tananyag.pptx újabb náluk. Más gépen kézzel (és --no-export kapcsolóval):
    Fájl -> Exportálás -> Fájltípus módosítása -> PNG -> "Az összes dia"
    és az így létrejött mappa tartalmát másold ide:  output\slides_png
(A fájlnevekben szereplő sorszám számít: Dia1.PNG, Dia2.PNG ... vagy Slide1.PNG ...)

A videó nyelve a diák és a hangfájlok nyelve (a content.json "language" mezője) –
ez a szkript maga nem tartalmaz szöveget, így a kimenet egynyelvű marad.
"""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys

import config

# ----------------------------------------------------------------------------
# BEÁLLÍTÁSOK
# ----------------------------------------------------------------------------
BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "output")
JSON_PATH = os.path.join(OUT, "content.json")
AUDIO_DIR = os.path.join(OUT, "audio")
SLIDES_DIR = os.path.join(OUT, "slides_png")
WORK_DIR = os.path.join(OUT, "_video_tmp")
VIDEO_PATH = os.path.join(OUT, "tananyag.mp4")
PPTX_PATH = os.path.join(OUT, "tananyag.pptx")

WIDTH, HEIGHT, FPS = 1920, 1080, 25
TITLE_SECONDS = 4.0     # a címdia hossza (ehhez nincs narráció)
PAD_SECONDS = 0.8       # kis szünet minden jelenet végén a beszéd után


def find_ffmpeg():
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception:
        pass
    path = shutil.which("ffmpeg")
    if path:
        return path
    print("HIBA: nem találom az ffmpeg programot.")
    print("Telepítsd ezzel:  pip install imageio-ffmpeg")
    sys.exit(1)


FFMPEG = find_ffmpeg()


def run(args):
    result = subprocess.run([FFMPEG, "-y", "-hide_banner", "-loglevel", "error"] + args,
                            capture_output=True, text=True, encoding="utf-8", errors="replace")
    if result.returncode != 0:
        print("HIBA az ffmpeg futtatásakor:")
        print(result.stderr)
        sys.exit(1)


def audio_duration(path):
    """Hangfájl hossza másodpercben (az ffmpeg kiírásából olvassuk ki)."""
    result = subprocess.run([FFMPEG, "-hide_banner", "-i", path],
                            capture_output=True, text=True, encoding="utf-8", errors="replace")
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", result.stderr)
    if not m:
        print("HIBA: nem tudom kiolvasni a hang hosszát: " + path)
        sys.exit(1)
    h, mi, s = m.groups()
    return int(h) * 3600 + int(mi) * 60 + float(s)


def slide_images():
    """A slides_png mappa képei a fájlnévben lévő sorszám szerint rendezve."""
    if not os.path.isdir(SLIDES_DIR):
        print("HIBA: hiányzik a mappa: " + SLIDES_DIR)
        print("Exportáld a diákat PNG-ként a PowerPointból (lásd a fájl tetején a leírást).")
        sys.exit(1)
    items = []
    # Almappákban is keres (a PowerPoint export gyakran külön mappát hoz létre).
    for folder, _, names in os.walk(SLIDES_DIR):
        for name in names:
            if name.lower().endswith((".png", ".jpg", ".jpeg")):
                m = re.search(r"(\d+)", name)
                if m:
                    items.append((int(m.group(1)), os.path.join(folder, name)))
    items.sort()
    if not items:
        print("A(z) %s mappában nincs egyetlen PNG/JPG kép sem." % SLIDES_DIR)
    return [path for _, path in items]


def _image_files():
    found = []
    if os.path.isdir(SLIDES_DIR):
        for folder, _, names in os.walk(SLIDES_DIR):
            for name in names:
                if name.lower().endswith((".png", ".jpg", ".jpeg")):
                    found.append(os.path.join(folder, name))
    return found


def export_pptx_to_png(pptx_path, out_dir, width=WIDTH, height=HEIGHT):
    """PowerPoint (COM) segítségével PNG-be exportálja a diákat. False, ha ez a gépen nem lehetséges."""
    try:
        import win32com.client          # csak Windowson, pywin32 telepítve
    except ImportError:
        return False
    shutil.rmtree(out_dir, ignore_errors=True)   # a régi (esetleg másik nyelvű) képek ne maradjanak
    os.makedirs(out_dir, exist_ok=True)
    app = win32com.client.Dispatch("PowerPoint.Application")
    pres = app.Presentations.Open(os.path.abspath(pptx_path), True, False, False)  # ReadOnly, Untitled, WithWindow
    try:
        pres.Export(os.path.abspath(out_dir), "PNG", width, height)
    finally:
        pres.Close()
        if app.Presentations.Count == 0:   # ne zárjuk be a felhasználó más megnyitott prezentációit
            app.Quit()
    return True


def ensure_slide_images(no_export):
    """Ha nincs dia-kép, vagy a tananyag.pptx újabb náluk, újraexportálja a diákat."""
    if no_export:
        return
    files = _image_files()
    have_pptx = os.path.exists(PPTX_PATH)
    stale = (not files) or (have_pptx and os.path.getmtime(PPTX_PATH) > max(os.path.getmtime(f) for f in files))
    if not stale:
        return
    if not have_pptx:
        print("HIBA: nincs dia-kép és nincs tananyag.pptx sem. Futtasd előbb a generate_ppt.py-t.")
        sys.exit(1)
    print("Diák exportálása PNG-be a PowerPointtal...")
    try:
        ok = export_pptx_to_png(PPTX_PATH, SLIDES_DIR)
    except Exception as error:
        print("HIBA a PowerPoint exportálásakor: %s" % error)
        print("(Zárd be a tananyag.pptx fájlt, ha meg van nyitva szerkesztésre.)")
        ok = False
    if not ok:
        print("Az automatikus export ezen a gépen nem érhető el (Windows + PowerPoint + pywin32 kell).")
        print("Exportáld kézzel PNG-ként a diákat az output\\slides_png mappába (törölve a régieket), "
              "majd futtasd újra a szkriptet --no-export kapcsolóval.")
        sys.exit(1)


VIDEO_FILTER = ("scale=%d:%d:force_original_aspect_ratio=decrease,"
                "pad=%d:%d:(ow-iw)/2:(oh-ih)/2:color=white,setsar=1,format=yuv420p"
                % (WIDTH, HEIGHT, WIDTH, HEIGHT))
CODEC_ARGS = ["-c:v", "libx264", "-tune", "stillimage", "-r", str(FPS),
              "-c:a", "aac", "-b:a", "192k", "-ar", "44100", "-ac", "2"]


def make_segment(image, audio, seconds, out_path):
    """Egy dia + a hozzá tartozó hang = egy rövid videószelet."""
    if audio:
        args = ["-loop", "1", "-i", image, "-i", audio,
                "-af", "apad=pad_dur=%s" % PAD_SECONDS,
                "-vf", VIDEO_FILTER] + CODEC_ARGS + ["-shortest", out_path]
    else:  # csendes címdia
        args = ["-loop", "1", "-i", image,
                "-f", "lavfi", "-i", "anullsrc=r=44100:cl=stereo",
                "-t", "%.2f" % seconds,
                "-vf", VIDEO_FILTER] + CODEC_ARGS + ["-shortest", out_path]
    run(args)


def main(no_export=False):
    if not os.path.exists(JSON_PATH):
        print("HIBA: nem találom a fájlt: " + JSON_PATH)
        sys.exit(1)
    with open(JSON_PATH, encoding="utf-8") as f:
        data = json.load(f)

    print("Nyelv: %s" % config.language_of_content(data))

    ensure_slide_images(no_export)
    images = slide_images()
    scenes = data["video"]["scenes"]
    # A PowerPoint 1. diája a címdia, utána jönnek a tartalmi diák.
    needed = len(scenes) + 1
    if len(images) < needed:
        print("HIBA: %d képet várok (címdia + %d dia), de csak %d van a mappában."
              % (needed, len(scenes), len(images)))
        sys.exit(1)

    os.makedirs(WORK_DIR, exist_ok=True)
    segments = []

    print("Címdia...")
    seg = os.path.join(WORK_DIR, "seg_0.mp4")
    make_segment(images[0], None, TITLE_SECONDS, seg)
    segments.append(seg)

    for scene in scenes:
        n = scene["scene_number"]
        audio = os.path.join(AUDIO_DIR, "scene_%d.mp3" % n)
        if not os.path.exists(audio):
            print("HIBA: hiányzik a hangfájl: " + audio)
            print("Futtasd előbb a generate_audio.py-t.")
            sys.exit(1)
        slide_no = scene["slide_number"]
        if not 1 <= slide_no < len(images):   # 0. index = címdia
            print("HIBA: a(z) %d. jelenet a(z) %d. diára hivatkozik, de a mappában csak %d tartalmi dia-kép van."
                  % (n, slide_no, len(images) - 1))
            sys.exit(1)
        image = images[slide_no]
        seconds = audio_duration(audio) + PAD_SECONDS
        print("%d. jelenet (%.1f mp)..." % (n, seconds))
        seg = os.path.join(WORK_DIR, "seg_%d.mp4" % n)
        make_segment(image, audio, seconds, seg)
        segments.append(seg)

    list_path = os.path.join(WORK_DIR, "list.txt")
    with open(list_path, "w", encoding="utf-8") as f:
        for seg in segments:
            f.write("file '%s'\n" % seg.replace("\\", "/"))

    print("Összefűzés...")
    run(["-f", "concat", "-safe", "0", "-i", list_path, "-c", "copy",
         "-movflags", "+faststart", VIDEO_PATH])

    shutil.rmtree(WORK_DIR, ignore_errors=True)
    total = audio_duration(VIDEO_PATH)
    print("Kész! A videó (%d perc %02d mp) itt van: %s" % (total // 60, total % 60, VIDEO_PATH))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Oktatóvideó készítése a diákból és a narrációból.")
    parser.add_argument("--no-export", action="store_true",
                        help="ne exportáljon PowerPointtal, használja az output\\slides_png jelenlegi tartalmát")
    main(parser.parse_args().no_export)
