# AI Tananyagkészítő Projekt

Ez a projekt egy automatizált munkafolyamat, ami egy nyers videó- vagy hangleiratból kiindulva, mesterséges intelligencia segítségével készít egy strukturált oktatási prezentációt, majd végül egy narrációval ellátott oktatóvideót.

**Többnyelvű:** a bemenet (leirat vagy videó) **bármilyen nyelvű** lehet, a kimenet pedig **kizárólag egyetlen, a felhasználó által választott célnyelven** készül el (diák, narráció, hang, videó). Alapértelmezett célnyelv: **magyar**.

## A működés logikája

A folyamat négy különálló Python szkriptből áll, amiket egymás után kell lefuttatni (egy opcionális 0. lépéssel kiegészítve):

0. *(opcionális)* A `transcribe.py` a videó vagy hangfájl beszédét a faster-whisper segítségével leírja az `input/transkript.txt` fájlba. A beszéd nyelvét automatikusan felismeri, és az eredeti nyelven írja le, nem fordít.
1. A `generate_content.py` egy lokális nyelvi modell (Ollama) segítségével feldolgozza a nyers szöveget (bármilyen nyelven), és a kiválasztott célnyelven egy JSON fájlt készít belőle. Ez tartalmazza a diák címét, a vázlatpontokat, az ábrák elemeit és a narrációt (Pydantic validációval biztosítva a hibátlan formátumot). A választott nyelvet a `content.json` `language` mezője rögzíti.
2. A `generate_ppt.py` ezt a JSON fájlt olvassa be, és a python-pptx könyvtár segítségével automatikusan felépít egy formázott PowerPoint prezentációt. Az ábrák a JSON-ból készülnek, így azok is célnyelvűek.
3. A `generate_audio.py` a szöveges narrációból az edge-tts segítségével természetes hangzású MP3 fájlokat generál az egyes jelenetekhez, a célnyelvnek megfelelő hanggal (magyarul: `hu-HU-NoemiNeural`).
4. Végül a `generate_video.py` az exportált diaképeket és a hangfájlokat fűzi össze egyetlen MP4 oktatóvideóvá az imageio-ffmpeg használatával.

## Célnyelv kiválasztása

A célnyelv sorrendben a következő helyekről kerül meghatározásra (az első megadott érték számít):

1. parancssor: `python generate_content.py --lang en`
2. környezeti változó: `TANANYAG_LANG=en`
3. `settings.json`: `"target_language": "en"`
4. alapértelmezés: `hu` (magyar)

Elég az 1. lépésnél megadni: a nyelv bekerül a `content.json`-ba, a 2–4. lépés onnan olvassa. Elfogadott érték a nyelvkód (`hu`, `en`, `de`, `pt-PT`...) vagy a nyelv neve is (`magyar`, `German`). A támogatott nyelvek listája: `python generate_content.py --list-languages`. Új nyelv felvétele a `config.py` `LANGUAGES` táblájába egy új sor.

## Beállítások (`settings.json`)

Minden kulcs elhagyható.

| Kulcs | Jelentés | Alapérték |
|---|---|---|
| `target_language` | célnyelv | `hu` |
| `model` | Ollama modell | `qwen3:4b-instruct` |
| `num_ctx` | kontextusablak (bemenet + kimenet együtt) | `16384` |
| `num_predict` | max. generált token | `6000` |
| `rate` | beszédtempó (pl. `+10%`) | `+1%` |
| `voices` | hang nyelvenként, pl. `{"hu": "hu-HU-TamasNeural"}` | – |
| `course_line`, `author_line` | a címdia alsó két sora (üresen nem jelenik meg) | üres |
| `pronunciation` | kiejtési javítások nyelvenként, pl. `{"en": {"GPU": "G P U"}}` | – |

## Telepítés

```
pip install -r requirements.txt
ollama pull qwen3:4b-instruct
```

Az `edge-tts` internetkapcsolatot igényel. A `faster-whisper` csak a 0. lépéshez kell.

## Futtatás

**Egy paranccsal (Windows):**

```
run_all.bat                        # input\transkript.txt alapján, célnyelv: settings.json (alap: magyar)
run_all.bat "" en                  # ugyanez angolul
run_all.bat input\eloadas.mp4 hu   # előbb leiratozás a videóból, utána minden lépés
```

Bármelyik lépés hibájánál megáll. A `generate_video.py` a diákat a PowerPointtal (pywin32) automatikusan PNG-be exportálja, ha nincs kép, vagy a `tananyag.pptx` újabb náluk, így nem maradhat a videóban régi (másik nyelvű) dia.

**Lépésenként:**

```
python transcribe.py input\eloadas.mp4        # opcionális: videó -> leirat
python generate_content.py --lang en          # nélküle: magyar
python generate_ppt.py
python generate_audio.py
python generate_video.py                      # --no-export: kézi PNG-export esetén
```

Ha nincs Windows/PowerPoint, exportáld kézzel a diákat PNG-ként az `output\slides_png` mappába, és futtasd a `generate_video.py --no-export` parancsot. Egy jelenetet külön is újragenerálhatsz: `python generate_audio.py 3`. Más hang: `python generate_audio.py --voice hu-HU-TamasNeural` (lista: `python -m edge_tts --list-voices`).

## Mappaszerkezet

```
TananyagKeszito/
│
├── input/
│   └── transkript.txt         # A bemeneti nyers szöveg (bármely nyelven)
├── prompts/
│   └── master_prompt.txt      # Az LLM-nek szóló, nyelvfüggetlen utasítások
├── output/                    # A generált fájlok helye (Git-ből kizárva)
│   ├── audio/                 # Ide kerülnek a jelenetek MP3 fájljai
│   ├── slides_png/            # Ide kell exportálni a PPTX diákat PNG formátumban
│   ├── content.json           # A generált adatstruktúra (célnyelven, "language" mezővel)
│   ├── tananyag.pptx          # A generált prezentáció
│   └── tananyag.mp4           # A végső videó
│
├── config.py                  # ÚJ: közös beállítások, nyelvtábla, hangok
├── settings.json              # ÚJ: felhasználói beállítások
├── requirements.txt           # ÚJ: függőségek
├── transcribe.py              # ÚJ, opcionális: videó -> leirat
├── generate_content.py
├── generate_ppt.py
├── generate_audio.py
├── generate_video.py
├── run_all.bat                # ÚJ: az egész folyamat egy paranccsal
└── README.md
```

## Tudnivalók és korlátok

- A modell minősége befolyásolja, mennyire marad tisztán célnyelvű a kimenet; kisebb modelleknél (pl. 4B) ritka nyelveknél érdemes átnézni a `content.json`-t.
- A `num_ctx` a bemenetet és a kimenetet együtt tartalmazza; hosszú leiratnál emeld, vagy darabold a szöveget. A szkript figyelmeztet, ha a leirat valószínűleg nem fér el.
- A diákon Calibri betűtípus van; CJK és más írásrendszereknél a PowerPoint automatikusan tartalék betűtípust használ. Jobbról balra író nyelveknél (arab, héber) a szövegirány nincs külön kezelve.
- A régi, fixen magyar `diagram_1..7` ábrák helyét általános, a `content.json`-ból rajzoló ábrák vették át. A korábbi `content.json` fájlok is használhatók, ilyenkor az ábra a vázlatpontokból készül.
- Az automatikus PNG-export Windowst, telepített PowerPointot és pywin32-t igényel; a `tananyag.pptx` közben ne legyen megnyitva szerkesztésre.
