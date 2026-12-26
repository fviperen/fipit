import os, re, csv, math, json
import urllib.request, urllib.parse
from datetime import datetime

MAX_KANALEN = 192
EIGEN_PROFIELEN_PAD = "eigen_profielen.json"
GEMINI_KEY_PAD = "gemini_key.txt"

PROFIELEN = {
    "b6": {
        "naam": "Ayra TDC Burst 6",
        "trefwoorden": ("burst 6", "burst6", "tdc burst", "b6"),
        "kanalen": 8,
        "indeling": (
            "CH1: Master Dimmer (0 = Blackout, 1-255 = Dimmer)",
            "CH2: Rood Dimmer (0 = Blackout, 1-255 = Dimmer)",
            "CH3: Groen Dimmer (0 = Blackout, 1-255 = Dimmer)",
            "CH4: Blauw Dimmer (0 = Blackout, 1-255 = Dimmer)",
            "CH5: Strobe (0-15 = Uit, 16-255 = Langzaam -> Snel)",
            "CH6: RGB Kleurenmix (0 = Uit, 1-255 = RGB color mixation)",
            "CH7: Motor / Rotatie (0-127 = Positie, 128-255 = Heen/weer langzaam -> snel)",
            "CH8: Sound Active (0-127 = Geluid uit, 128-255 = Geluid aan)",
        ),
    },
    "derby": {
        "naam": "Ayra TDC LED Derby",
        "trefwoorden": ("tdc led derby", "tdc derby", "ayra derby", "derby"),
        "kanalen": 5,
        "indeling": (
            "CH1: Functie / Dimmer (0-7 = Uit, 8-190 = Dimmer 1-100%, 191-200 = 100%, 201-247 = Strobe, 248-255 = Stand alone)",
            "CH2: Rood (0-255 = 0-100%)",
            "CH3: Groen (0-255 = 0-100%)",
            "CH4: Blauw (0-255 = 0-100%)",
            "CH5: Motor (0-255 = 0° ~ 360°)",
        ),
    },
    "dmf4": {
        "naam": "Eurolite LED DMF-4 Hybrid Flower",
        "trefwoorden": ("dmf-4", "dmf4", "hybrid flower", "eurolite led dmf"),
        "kanalen": 7,
        "indeling": (
            "CH1 (Flower 1): 0-9 = Uit, 10-19 = R, 20-29 = G, 30-39 = B, 40-49 = RG, 50-59 = RB, 60-69 = GB, 70-255 = RGB",
            "CH2 (Flower 2): 0-9 = Uit, 10-19 = R, 20-29 = G, 30-39 = B, 40-49 = RG, 50-59 = RB, 60-69 = GB, 70-255 = RGB",
            "CH3 (RGB Strobe): 0-9 = Uit, 10-255 = Strobe langzaam -> snel (0-100%)",
            "CH4 (SMD 1): 0-255 = Dimmer wit SMD 1 (0-100%)",
            "CH5 (SMD 2): 0-255 = Dimmer wit SMD 2 (0-100%)",
            "CH6 (SMD Strobe): 0-9 = Uit, 10-255 = SMD Strobe langzaam -> snel (0-100%)",
            "CH7 (Auto/Sound): 0-9 = Uit, 10-129 = Auto 1-4, 130-255 = Sound 1-4 (oplopende snelheid)",
        ),
    },
    "energetic": {
        "naam": "Showtec Energetic",
        "trefwoorden": ("energetic", "showtec energetic"),
        "kanalen": 9,
        "indeling": (
            "CH1 (Programma's): 0-9 = Uit, 10-44 = All, 45-79 = LED/Strobe, 80-114 = LED/Laser, 115-149 = Laser/Strobe, 150-255 = Los",
            "CH2 (Programmasnelheid, CH1 10-255): 0-250 = Langzaam -> snel, 251-255 = Geluidgestuurd",
            "CH3 (Statische kleuren, CH1 0-9): 0-5 = Uit, 6-255 = Kleurencombinaties",
            "CH4 (Stroboscoop, CH3 6-255): 0-5 = Uit, 6-255 = Flitsfrequentie laag -> hoog",
            "CH5 (Motorrotatie): 0 = Uit, 1-127 = Motorindexering, 128-255 = Schudeffect langzaam -> snel",
            "CH6 (Stroboscooppatronen): 0-9 = Uit, 10-255 = Patronen (langzaam -> snel)",
            "CH7 (Laserkleuren): 0-9 = Uit, 10-49 = Rood, 50-89 = Groen, 90-129 = R+G, 130-255 = Knipper-/wisselstanden",
            "CH8 (Stroboscooplaser): 0-9 = Uit, 10-254 = Flitsfrequentie laag -> hoog, 255 = Geluidgestuurd",
            "CH9 (Laserrotatie, CH7 10-255): Rotatiesnelheid / richting laser",
        ),
    },
    "bbp90": {
        "naam": "BeamZ BBP90",
        "trefwoorden": ("bbp90", "bbp 90", "beamz bbp"),
        "kanalen": 7,
        "indeling": (
            "CH1: Hoofddimmer (000-255 = Uit -> vol aan)",
            "CH2: Rood (000-255 = Rode LED-intensiteit)",
            "CH3: Groen (000-255 = Groene LED-intensiteit)",
            "CH4: Blauw (000-255 = Blauwe LED-intensiteit)",
            "CH5: UV (000-255 = UV-kanaal)",
            "CH6: Stroboscoop (000-009 = Uit, 010-255 = Flitssnelheid traag -> rap)",
            "CH7: Modus / Functie (000-050 = Uit, 051-250 = Vaste kleuren/sprongen/fades/pulsen, 251-255 = Muzieksturing)",
        ),
    },
    "uvbrick": {
        "naam": "Ayra UV LED Brick",
        "trefwoorden": ("uv led brick", "uv brick", "ayra uv"),
        "kanalen": 2,
        "indeling": (
            "CH1: Dimmer 0-100% (000-255)",
            "CH2: Strobe snelheid (000-255 = langzaam -> snel)",
        ),
    },
}
PROFIELEN.update({
    "cube1": {
        "naam": "Cube1 Laser",
        "trefwoorden": ("cube1", "cube 1", "cube1 laser"),
        "kanalen": 16,
        "indeling": (
            "CH1: Intensiteit (0 = Uit, 1-255 = 1-100% intensiteit)",
            "CH2: Auto-snelheid / Audio (0-26 = Standaard auto, 27-127 = Langzaam -> snel, 128-255 = Audio-gevoeligheid)",
            "CH3: Patroon- / Effectgroep (0-127 = Patroongroep 16/stap, 128-255 = Effectgroep 16/stap)",
            "CH4: Patroon- / Effectselectie (0-4 = Blackout, 5-255 = Patroonkeuze 5/stap; Effectgroep: 0-1 alles, 2-255 effect)",
            "CH5: Kleur (0-3 = Origineel, 4-31 = Vast, 32-43 = Kleurwissels, 44-239 = Flow-effecten, 240-255 = Geleidelijk tekenen)",
            "CH6: Kleursnelheid (0-3 = Uit, 4-127 = Met de klok mee, 128-255 = Tegen de klok in)",
            "CH7: Lijn- / Puntmodus (0-63 = Highlight lijnsnelheid, 64-127 = Lijnsnelheid, 128-255 = Puntsnelheid)",
            "CH8: Patroongrootte (0-255 = Groot -> klein)",
            "CH9: Rotatie Z (1-127 = Hoekselectie, 128-255 = Rotatiesnelheid)",
            "CH10: Rotatie X (1-127 = Hoekselectie, 128-255 = Rotatiesnelheid)",
            "CH11: Rotatie Y (1-127 = Hoekselectie, 128-255 = Rotatiesnelheid)",
            "CH12: Horizontale beweging (1-127 = Positie, 128-255 = Bewegingssnelheid)",
            "CH13: Verticale beweging (1-127 = Positie, 128-255 = Bewegingssnelheid)",
            "CH14: Zoom (1-127 = Schaalgrootte, 128-255 = Zoomsnelheid)",
            "CH15: Geleidelijk tekenen (1-255 = Tekensnelheid / scanlimiet)",
            "CH16: X- / Y-golven (1-127 = X-golfsnelheid, 128-255 = Y-golfsnelheid)",
        ),
    },
    "microspot": {
        "naam": "Ayra ERO Micro Spot",
        "trefwoorden": ("micro spot", "microspot", "ero micro"),
        "kanalen": 8,
        "indeling": (
            "CH1: Pan-positie (000-255 = Min -> max)",
            "CH2: Tilt-positie (000-255 = Min -> max)",
            "CH3: Kleurenwiel (0-7 Wit, 16-23 R, 32-39 O, 48-55 Y, 64-71 G, 80-87 DB, 96-103 LB, 112-127 M, 128-255 Rainbow; SPLC tussenwaarden)",
            "CH4: Gobowiel (0-7 Open, 8-63 Gobo 1-7, 64-127 Open/Gobo 1-7 shake, 128-255 Gobo scroll langzaam -> snel)",
            "CH5: Shutter (0-7 Blackout, 8-15 Open, 16-131 Strobe, 140-181 Slow open/close fast, 190-231 Slow close/open fast, 240-247 Random)",
            "CH6: LED Dimmer (000-255 = 0-100%)",
            "CH7: Bewegingssnelheid (000-255 = Snelle beweging -> langzame beweging)",
            "CH8: Diverse functies (0-199 Geen, 200-209 Reset na 3 sec, 210-239 Geen, 240-255 Geluidsgestuurd)",
        ),
    },
    "laser1": {
        "naam": "Laser1",
        "trefwoorden": ("laser1", "laser 1"),
        "kanalen": 11,
        "indeling": (
            "CH1 (Special / Mode): 0-30 = Uit/NO, 31-70 = AUTO, 71-110 = LED fade, 111-150 = Flash AUTO, 151-190 = DJ Sound, 191-230 = LED DJ Sound, 231-255 = Uit/NO",
            "CH2 (Red laser 1): 000-255 = Dimmen / aansturing rode laser 1",
            "CH3 (Red laser 2): 000-255 = Dimmen / aansturing rode laser 2",
            "CH4 (Green laser): 000-255 = Dimmen / aansturing groene laser",
            "CH5 (Blue laser): 000-255 = Dimmen / aansturing blauwe laser",
            "CH6 (Motor speed): 000-255 = Snelheid van de scanmotor",
            "CH7 (UV): 000-255 = UV-ledsterkte",
            "CH8 (LED Red): 000-255 = Rood RGB-led",
            "CH9 (LED Green): 000-255 = Groen RGB-led",
            "CH10 (LED Blue): 000-255 = Blauw RGB-led",
            "CH11 (Flash / Strobe): 000 = Uit (OFF), 001-004 = Aan (ON), 005-029 = Random flash, 030-255 = Flitssnelheid (langzaam -> snel)",
        ),
    },
    "laser2": {
        "naam": "Laser2",
        "trefwoorden": ("laser2", "laser 2"),
        "kanalen": 7,
        "indeling": (
            "CH1 (Special channel): 000-100 = Null, 101-150 = Sound mode, 151-200 = AUTO, 201-255 = Null",
            "CH2 (Red 1): 000-255 = Rode laser 1",
            "CH3 (Red 2): 000-255 = Rode laser 2",
            "CH4 (Green): 000-255 = Groene laser",
            "CH5 (Blue): 000-255 = Blauwe laser",
            "CH6 (Strobe): 001-004 = Strobe aan, 005-029 = Random flicker, 030-255 = Flitssnelheid langzaam -> snel",
            "CH7 (Pattern rotation speed): 000-255 = Rotatiesnelheid langzaam -> snel",
        ),
    },
    "bar1": {
        "naam": "Bar1",
        "trefwoorden": ("bar1", "bar 1"),
        "kanalen": 11,
        "indeling": (
            "CH1 (Moon Light): 0-255 = Master dimmer (moet open staan voor Moon kleuren)",
            "CH2 (Moon Light): 0-255 = Rode intensiteit",
            "CH3 (Moon Light): 0-255 = Groene intensiteit",
            "CH4 (Moon Light): 0-255 = Blauwe intensiteit",
            "CH5 (Moon Light): 0-255 = Witte intensiteit",
            "CH6 (PAR Lights): 0-255 = Rode intensiteit",
            "CH7 (PAR Lights): 0-255 = Groene intensiteit",
            "CH8 (PAR Lights): 0-255 = Blauwe intensiteit",
            "CH9 (PAR Lights): 0-255 = Witte intensiteit",
            "CH10 (Laser): 0-63 = Uit, 64-127 = Rood + Motor, 128-197 = Groen + Motor, 198-255 = Rood & Groen + Motor",
            "CH11 (White Strobe): 0-255 = Witte stroboscoop",
        ),
    },
    "rook": {
        "naam": "Rookmachine",
        "trefwoorden": ("rookmachine", "rook", "smoke", "fog"),
        "kanalen": 2,
        "indeling": (
            "CH1: Spray Fog (0-255 = Rookoutput)",
            "CH2: Red LED (0-255 = Rode LED-intensiteit)",
        ),
    },
})
def laad_eigen_profielen():
    if os.path.exists(EIGEN_PROFIELEN_PAD):
        try:
            with open(EIGEN_PROFIELEN_PAD, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                PROFIELEN.update(data)
        except Exception:
            pass

def bewaar_eigen_profiel(code, profiel_dict):
    PROFIELEN[code] = profiel_dict
    bestaand = dict()
    if os.path.exists(EIGEN_PROFIELEN_PAD):
        try:
            with open(EIGEN_PROFIELEN_PAD, "r", encoding="utf-8") as f:
                bestaand = json.load(f)
        except Exception:
            bestaand = dict()
    bestaand[code] = profiel_dict
    with open(EIGEN_PROFIELEN_PAD, "w", encoding="utf-8") as f:
        json.dump(bestaand, f, indent=2, ensure_ascii=False)

def verwijder_eigen_profiel(apparaten):
    if not os.path.exists(EIGEN_PROFIELEN_PAD):
        print("\n-> Er zijn nog geen zelf opgeslagen profielen gevonden.")
        return
    try:
        with open(EIGEN_PROFIELEN_PAD, "r", encoding="utf-8") as f:
            bestaand = json.load(f)
    except Exception:
        bestaand = dict()
    if not bestaand:
        print("\n-> Er zijn geen zelf opgeslagen profielen om te verwijderen.")
        return
    codes = list(bestaand.keys())
    print("\n=== Opgeslagen eigen profielen ===")
    for idx, c in enumerate(codes, 1):
        p = bestaand.get(c, dict())
        print(f"  {idx}. [{c.upper()}] {p.get('naam')} ({p.get('kanalen')} kan.)")
    print("  0. Annuleren")
    keuze = input("Kies het nummer van het profiel om te verwijderen: ").strip()
    if not keuze.isdigit() or int(keuze) == 0 or int(keuze) > len(codes):
        print("-> Geannuleerd.")
        return
    gekozen_code = codes[int(keuze) - 1]
    verwijderd_naam = bestaand.get(gekozen_code, dict()).get("naam", gekozen_code)
    del bestaand[gekozen_code]
    with open(EIGEN_PROFIELEN_PAD, "w", encoding="utf-8") as f:
        json.dump(bestaand, f, indent=2, ensure_ascii=False)
    PROFIELEN.pop(gekozen_code, None)
    for app in apparaten:
        if app.get("profiel") == gekozen_code:
            app["profiel"] = None
    print(f"-> Profiel '{verwijderd_naam}' ([{gekozen_code.upper()}]) is verwijderd.")

def lees_pdf_tekst(pad):
    for mod_naam in ("pypdf", "PyPDF2"):
        try:
            mod = __import__(mod_naam)
            reader = mod.PdfReader(pad)
            return "\n".join(page.extract_text() or "" for page in reader.pages)
        except ImportError:
            continue
        except Exception as e:
            print(f"-> Fout bij lezen PDF met {mod_naam}: {e}")
            return ""
    try:
        import pdfplumber
        with pdfplumber.open(pad) as pdf:
            return "\n".join(page.extract_text() or "" for page in pdf.pages)
    except ImportError:
        print("-> Geen PDF-bibliotheek gevonden. Installeer eenmalig via terminal: pip install pypdf")
    except Exception as e:
        print(f"-> Fout bij lezen PDF met pdfplumber: {e}")
    return ""

def extraheer_chart_via_ai(ruwe_tekst, device_naam):
    key = haal_gemini_key(vraag_indien_leeg=False)
    if not key:
        return list()
    print("-> Google AI analyseert de PDF-tekst op DMX-kanalen...")
    try:
        endpoint, _ = vind_werkend_gemini_model(key)
        modus_hint = input("Welke DMX-modus zoek je in de PDF? (bijv. '8CH' of Enter = standaard): ").strip()
        prompt = (
            f"Haal de DMX512 kanaalindeling voor '{device_naam}' {('(' + modus_hint + ')') if modus_hint else ''} uit onderstaande handleidingtekst. "
            'Geef uitsluitend geldige JSON terug (geen markdown): {"indeling": ["CH1: functie (waarden)", "CH2: ..."]}.\n\n'
            f"TEKST:\n{ruwe_tekst[:25000]}"
        )
        tekst = roep_gemini_aan(endpoint, key, prompt, timeout=20)
        tekst = re.sub(r"^```json\s*|\s*```$", "", tekst).strip()
        data = json.loads(tekst)
        return list(str(x) for x in data.get("indeling", list()))
    except Exception as e:
        print(f"-> AI-analyse van PDF overgeslagen ({e}), terugvallen op tekstparser...")
        return list()
def parse_dmx_chart_tekst(ruwe_tekst):
    lijnen = list(l.strip() for l in ruwe_tekst.splitlines() if l.strip())
    if not lijnen:
        return list()

    # Controleer of het een CSV-tabel is (komma- of puntkomma-gescheiden: Ch, waarde, functie)
    sep = "," if lijnen[0].count(",") >= 1 else (";" if lijnen[0].count(";") >= 1 else None)
    if sep:
        kaart = dict()
        for rij in csv.reader(lijnen, delimiter=sep):
            kolommen = list(k.strip() for k in rij)
            if not kolommen or not kolommen[0]:
                continue
            m_ch = re.match(r"^(?:ch(?:annel|\.?)?\s*)?(\d+)$", kolommen[0], re.IGNORECASE)
            if not m_ch:
                continue  # Sla kopregel (bijv. "Ch, waarde, functie") over
            ch_nr = int(m_ch.group(1))
            if len(kolommen) >= 3:
                waarde, functie = kolommen[1], ", ".join(k for k in kolommen[2:] if k)
                stuk = f"{functie} ({waarde})" if (waarde and functie) else (functie or waarde)
            elif len(kolommen) == 2:
                stuk = kolommen[1]
            else:
                continue
            kaart.setdefault(ch_nr, list()).append(stuk)

        if kaart:
            max_ch = max(kaart.keys())
            return list(
                f"CH{i}: {', '.join(kaart[i])}" if i in kaart else f"CH{i}: Reserved / No function"
                for i in range(1, max_ch + 1)
            )

    # Fallback voor gewone tekstregels (bijv. "CH1: Dimmer" of "1 - Pan")
    regels = list()
    for s in lijnen:
        m = re.match(r"^(?:ch(?:annel|\.?)?\s*)?(\d+)\s*[:\-\|\t;\.\)]+\s*(.+)$", s, re.IGNORECASE)
        if m:
            regels.append((int(m.group(1)), re.sub(r"\s+", " ", m.group(2)).strip()))
        else:
            m2 = re.match(r"^(?:ch(?:annel|\.?)?\s*)?(\d+)\s+(.+)$", s, re.IGNORECASE)
            if m2:
                regels.append((int(m2.group(1)), re.sub(r"\s+", " ", m2.group(2)).strip()))
    if not regels:
        return list()
    regels.sort(key=lambda x: x[0])
    max_ch = regels[-1][0]
    kaart_txt = {nr: omschr for nr, omschr in regels}
    return list(f"CH{i}: {kaart_txt.get(i, 'Reserved / No function')}" for i in range(1, max_ch + 1))

def importeer_dmx_chart_voor_device(apparaten, blok8=False):
    if not apparaten:
        print("\n-> Geen devices in de lijst om een DMX chart aan te koppelen.")
        return
    idx = vraag_getal(f"\nAan welk device wil je een DMX chart koppelen (1 t/m {len(apparaten)})? ", len(apparaten)) - 1
    app = apparaten[idx]
    print(f"\n=== DMX Chart importeren voor: {app.get('naam')} ===")
    keuze = input("Bron kiezen:\n  1. Tekst plakken in terminal\n  2. Bestand inlezen (.pdf / .txt / .csv / .json)\nKeuze (Enter = 1): ").strip() or "1"
    ruwe_tekst, is_pdf = "", False
    if keuze == "2":
        pad = input("Bestandsnaam of pad (bijv. handleiding.pdf of chart.txt): ").strip().strip('"').strip("'")
        if not os.path.exists(pad):
            print(f"-> Bestand '{pad}' niet gevonden.")
            return
        if pad.lower().endswith(".pdf"):
            is_pdf = True
            ruwe_tekst = lees_pdf_tekst(pad)
            if not ruwe_tekst.strip():
                print("-> Kon geen tekst uit de PDF lezen (mogelijk een gescande afbeelding-PDF of pypdf ontbreekt).")
                return
        else:
            with open(pad, "r", encoding="utf-8", errors="ignore") as f:
                ruwe_tekst = f.read()
    else:
        print("Plak de DMX-kanaaltabel hieronder. Typ 'KLAAR' op een nieuwe regel als je klaar bent:")
        lijnen = list()
        while True:
            regel = input()
            if regel.strip().upper() == "KLAAR":
                break
            lijnen.append(regel)
        ruwe_tekst = "\n".join(lijnen)

    indeling = list()
    if is_pdf:
        indeling = extraheer_chart_via_ai(ruwe_tekst, app.get("naam"))
    if not indeling:
        try:
            json_data = json.loads(ruwe_tekst)
            if isinstance(json_data, dict) and "indeling" in json_data:
                indeling = list(str(x) for x in json_data["indeling"])
            elif isinstance(json_data, list):
                indeling = list(str(x) for x in json_data)
        except Exception:
            indeling = parse_dmx_chart_tekst(ruwe_tekst)

    if not indeling:
        print("-> Kon geen geldige kanalen herkennen uit het bestand of de tekst.")
        return

    print(f"\n-> {len(indeling)} kanalen herkend:")
    for r in indeling:
        print(f"   {r}")

    if input("\nDit profiel opslaan en koppelen aan het device? (j/n): ").strip().lower() not in ("j", "ja"):
        print("-> Geannuleerd.")
        return

    prof_naam = input(f"Naam voor dit profiel (Enter = '{app.get('naam')}'): ").strip() or app.get("naam")
    code = re.sub(r"[^a-z0-9]", "", prof_naam.lower())[:16] or "chart_dev"
    profiel = {"naam": prof_naam, "trefwoorden": list((prof_naam.lower(), app.get("naam").lower())), "kanalen": len(indeling), "indeling": indeling}
    bewaar_eigen_profiel(code, profiel)

    app["profiel"] = code
    if app.get("kopie_van") is None:
        app["kanalen"] = len(indeling)
    for volger in apparaten:
        if volger.get("kopie_van") is app:
            volger["profiel"] = code
            volger["kanalen"] = len(indeling)

    if herbereken(apparaten, blok8) - 1 > MAX_KANALEN:
        print(f"WAARSCHUWING: Totaal overschrijdt {MAX_KANALEN} kanalen!")
    print(f"-> Profiel '{prof_naam}' ({len(indeling)} kan.) opgeslagen en gekoppeld aan '{app.get('naam')}'!")
def haal_gemini_key(vraag_indien_leeg=True):
    key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not key and os.path.exists(GEMINI_KEY_PAD):
        try:
            with open(GEMINI_KEY_PAD, "r", encoding="utf-8") as f:
                key = f.read().strip()
        except Exception:
            key = ""
    if not key and vraag_indien_leeg:
        key = input("Voer je Google AI (Gemini) API-key in (Enter = overslaan): ").strip()
        if key:
            try:
                with open(GEMINI_KEY_PAD, "w", encoding="utf-8") as f:
                    f.write(key)
            except Exception:
                pass
    return key

def vind_werkend_gemini_model(key):
    host = "generativelanguage" + "." + "googleapis.com"
    lijst_url = "https://" + host + "/v1beta/models"
    req = urllib.request.Request(lijst_url, headers={"x-goog-api-key": key})
    with urllib.request.urlopen(req, timeout=10) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    uitsluiten = ("embedding", "imagen", "veo", "tts", "audio", "image", "robotics", "computer", "aqa", "bisheng", "gemini-1.", "gemini-2.")
    kandidaten = list()
    for m in data.get("models", list()):
        naam = m.get("name", "")
        laag = naam.lower()
        methodes = m.get("supportedGenerationMethods", list())
        if "generateContent" in methodes and "gemini" in laag and not any(u in laag for u in uitsluiten):
            kandidaten.append(naam)
    voorkeuren = ("gemini-3.5-flash-lite", "gemini-3.5-flash", "gemini-3", "flash", "pro")
    for voorkeur in voorkeuren:
        for k in kandidaten:
            if voorkeur in k.lower():
                return "https://" + host + "/v1beta/" + k + ":generateContent", k
    if kandidaten:
        return "https://" + host + "/v1beta/" + kandidaten[0] + ":generateContent", kandidaten[0]
    raise RuntimeError("Geen geschikt Gemini-model gevonden voor deze API-key.")

def roep_gemini_aan(endpoint, key, prompt_tekst, timeout=15):
    body = json.dumps({"contents": [{"parts": [{"text": prompt_tekst}]}]}).encode("utf-8")
    req = urllib.request.Request(endpoint, data=body, headers={"Content-Type": "application/json", "x-goog-api-key": key})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            res = json.loads(resp.read().decode("utf-8"))
        return res["candidates"][0]["content"]["parts"][0]["text"].strip()
    except urllib.error.HTTPError as he:
        detail = he.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"HTTP {he.code}: {detail}")

def test_google_ai():
    print("\n=== Google AI (Gemini) Verbindingstest ===")
    key = haal_gemini_key(vraag_indien_leeg=True)
    if not key:
        print("-> Geen API-key ingevoerd. Test geannuleerd.")
        return
    if input(f"Huidige key gebruiken ({key[:6]}...{key[-4:]}) of nieuwe invoeren? (Enter = huidige / n = nieuw): ").strip().lower() == "n":
        if os.path.exists(GEMINI_KEY_PAD):
            os.remove(GEMINI_KEY_PAD)
        os.environ.pop("GEMINI_API_KEY", None)
        key = haal_gemini_key(vraag_indien_leeg=True)
        if not key:
            return
    print("-> Beschikbare modellen ophalen en verbinding testen...")
    try:
        endpoint, model_naam = vind_werkend_gemini_model(key)
        antwoord = roep_gemini_aan(endpoint, key, "Antwoord met exact 1 woord: OK", timeout=10)
        print(f"-> SUCCES! Verbonden met '{model_naam}'. Antwoord: '{antwoord}'")
        print(f"-> Key is opgeslagen in '{GEMINI_KEY_PAD}'.")
    except Exception as e:
        print(f"-> FOUT bij verbinden met Google AI:\n   {e}")

def vraag_google_ai_profiel(zoekterm):
    key = haal_gemini_key(vraag_indien_leeg=True)
    if not key:
        return None
    print(f"-> Google AI raadplegen voor DMX-indeling van '{zoekterm}'...")
    try:
        endpoint, model_naam = vind_werkend_gemini_model(key)
        prompt = (
            f"Geef uitsluitend geldige JSON terug (geen markdown of uitleg) met de DMX512 kanaalindeling voor '{zoekterm}'. "
            'Formaat: {"naam": "Volledige modelnaam", "kanalen": aantal_int, "indeling": ["CH1: functie (waarden)", "CH2: ..."]}. '
            "Als het apparaat meerdere DMX-modi heeft, kies de meest gangbare standaardmodus."
        )
        tekst = roep_gemini_aan(endpoint, key, prompt, timeout=15)
        tekst = re.sub(r"^```json\s*|\s*```$", "", tekst).strip()
        data = json.loads(tekst)
        indeling = data.get("indeling", list())
        if not indeling:
            return None
        vol_naam = data.get("naam", zoekterm)
        code = re.sub(r"[^a-z0-9]", "", vol_naam.lower())[:16] or "ai_dev"
        profiel = {"naam": vol_naam, "trefwoorden": list((vol_naam.lower(), zoekterm.lower())), "kanalen": len(indeling), "indeling": indeling}
        bewaar_eigen_profiel(code, profiel)
        print(f"-> Google AI ({model_naam}) vond '{vol_naam}' ({len(indeling)} kan.) en sloeg dit lokaal op!")
        return code
    except Exception as e:
        print(f"-> Google AI zoeken niet gelukt:\n   {e}")
        return None

def zoek_online_profiel(zoekterm):
    print(f"-> Zoeken naar '{zoekterm}' in Open Fixture Library...")
    try:
        ofl_host = "open-fixture-library" + "." + "org"
        url = "https://" + ofl_host + "/api/v1/fixtures/search"
        payload = json.dumps({"searchQuery": zoekterm}).encode("utf-8")
        req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json", "User-Agent": "DMX-Patchlijst/1.0"})
        with urllib.request.urlopen(req, timeout=8) as resp:
            sleutels = json.loads(resp.read().decode("utf-8"))
        if sleutels:
            kandidaten = sleutels[:5]
            print("\nGevonden modellen in Open Fixture Library:")
            for idx, k in enumerate(kandidaten, 1):
                print(f"  {idx}. {k}")
            print("  0. Verder zoeken via Google AI")
            keuze = input("Kies een modelnummer: ").strip()
            if keuze.isdigit() and 1 <= int(keuze) <= len(kandidaten):
                gekozen_slug = kandidaten[int(keuze) - 1]
                fix_url = "https://" + ofl_host + "/" + gekozen_slug + ".json"
                req2 = urllib.request.Request(fix_url, headers={"User-Agent": "DMX-Patchlijst/1.0"})
                with urllib.request.urlopen(req2, timeout=8) as resp2:
                    fix_data = json.loads(resp2.read().decode("utf-8"))
                modi = fix_data.get("modes", list())
                if modi:
                    modus = modi[0] if len(modi) == 1 else modi[vraag_getal("Kies modus-nummer: ", len(modi)) - 1]
                    kanalen_lijst = modus.get("channels", list())
                    avail_ch = fix_data.get("availableChannels", dict())
                    indeling = list()
                    for ch_idx, ch_key in enumerate(kanalen_lijst, 1):
                        if ch_key is None:
                            indeling.append(f"CH{ch_idx}: Niet gebruikt")
                            continue
                        ch_naam = avail_ch.get(ch_key, dict()).get("name", ch_key)
                        indeling.append(f"CH{ch_idx}: {ch_naam}")
                    vol_naam = fix_data.get("name", zoekterm)
                    code = re.sub(r"[^a-z0-9]", "", vol_naam.lower())[:16] or "online_dev"
                    profiel = {"naam": vol_naam, "trefwoorden": list((vol_naam.lower(), zoekterm.lower())), "kanalen": len(kanalen_lijst), "indeling": indeling}
                    bewaar_eigen_profiel(code, profiel)
                    print(f"-> Profiel '{vol_naam}' ({len(kanalen_lijst)} kan.) geladen en lokaal opgeslagen!")
                    return code
    except Exception:
        pass
    return vraag_google_ai_profiel(zoekterm)
def vind_profiel_code(naam):
    laag = naam.lower().strip()
    if laag in PROFIELEN: return laag
    for code, p in PROFIELEN.items():
        if p.get("naam").lower() in laag or any(t in laag for t in p.get("trefwoorden", ())):
            return code
    return None

def haal_kanaal_regels(item):
    code = item.get("profiel") or vind_profiel_code(item.get("naam"))
    if code in PROFIELEN:
        regels = list(PROFIELEN.get(code).get("indeling"))
        kan = item.get("kanalen")
        if kan != len(regels):
            regels = list(regels[i] if i < len(regels) else f"CH{i+1}: Extra kanaal (modus {kan} kan.)" for i in range(kan))
        return regels
    naam_l = item.get("naam").lower()
    kan = item.get("kanalen")
    if any(w in naam_l for w in ("rook", "smoke", "fog")):
        if kan == 1: return list(("CH1: Rookoutput / Volume (0-10 = Uit, 11-255 = Rook 1-100%)",))
        if kan == 2: return list(("CH1: Spray Fog (0-255 = Rookoutput)", "CH2: Red LED (0-255 = Rode LED-intensiteit)"))
    return list(f"CH{i+1}: DMX Kanaal {i+1} (geen merkspecifiek profiel gekoppeld)" for i in range(kan))

def kanaal_naar_schuif(kanaal, schuiven=8):
    return ((kanaal - 1) // schuiven) + 1, ((kanaal - 1) % schuiven) + 1

def formatteer_posities(start, eind, schuiven=8):
    ps, ss = kanaal_naar_schuif(start, schuiven)
    pe, se = kanaal_naar_schuif(eind, schuiven)
    if start == eind: return f"Pag {ps}: Schuif {ss}"
    if ps == pe: return f"Pag {ps}: Schuif {ss} t/m {se}"
    return f"Pag {ps} (Schuif {ss}) t/m Pag {pe} (Schuif {se})"

def naar_blok_van_8(adres):
    return (((adres - 1) // 8) * 8 + 1) if (adres - 1) % 8 == 0 else ((((adres - 1) // 8) + 1) * 8 + 1)

def herbereken(apparaten, blok8=False):
    adres = 1
    for app in apparaten:
        if app.get("kopie_van") is None:
            start = app.get("vast_start") if app.get("vast_start") else (naar_blok_van_8(adres) if blok8 else adres)
            kan = app.get("kanalen")
            app["start"] = start
            app["eind"] = start + kan - 1
            app["kopie_naam"] = None
            adres = naar_blok_van_8(app["eind"] + 1) if blok8 else app["eind"] + 1
    for app in apparaten:
        bron = app.get("kopie_van")
        if bron is not None:
            if bron in apparaten and bron is not app:
                app["start"] = bron.get("start")
                app["kanalen"] = bron.get("kanalen")
                app["eind"] = bron.get("eind")
                app["kopie_naam"] = bron.get("naam")
            else:
                app["kopie_van"] = None
                app["kopie_naam"] = None
                start = naar_blok_van_8(adres) if blok8 else adres
                app["start"] = start
                app["eind"] = start + app.get("kanalen") - 1
                adres = naar_blok_van_8(app["eind"] + 1) if blok8 else app["eind"] + 1
    apparaten.sort(key=lambda a: (a.get("start"), a.get("kopie_van") is not None))
    return adres

def bouw_kanaal_uitleg(overzicht):
    regels = list(("", "KANAALINDELING & SCHUIFREGELAARS PER DEVICE:", "-" * 95))
    for idx, app in enumerate(overzicht, 1):
        kopie_txt = f" (Zelfde als {app.get('kopie_naam')})" if app.get("kopie_naam") else ""
        regels.append(f"Device {idx}: {app.get('naam')} (Start: {app.get('start')} | {app.get('kanalen')} kanalen){kopie_txt}:")
        for ch_offset, lijn in enumerate(haal_kanaal_regels(app)):
            dmx_ch = app.get("start") + ch_offset
            pag, schuif = kanaal_naar_schuif(dmx_ch)
            regels.append(f"  - DMX {dmx_ch:<3} | Pag {pag:<2}: Schuif {schuif} -> {lijn}")
    return regels

def bouw_tabel(overzicht, met_header=True, blok8=False):
    modus = "BLOKKEN VAN 8 (SCHUIF 1)" if blok8 else "AANSLUITEND DOORTELLEN"
    regels = list((f"DMX PATCHLIJST - UNIVERSE 1 ({modus})\nGegenereerd op: {datetime.now():%d-%m-%Y %H:%M}",)) if met_header else list()
    regels.extend(("=" * 102, f"{'NR':<3} | {'APPARAAT':<32} | {'KAN':<3} | {'START':<5} | {'BEREIK':<11} | CONTROLLER (PAGINA & SCHUIF)", "-" * 102))
    for i, item in enumerate(overzicht, 1):
        st, ei = item.get("start"), item.get("eind")
        bereik = f"{st}" if st == ei else f"{st} t/m {ei}"
        info = formatteer_posities(st, ei)
        if item.get("kopie_naam"): info += f" (Zelfde als {item.get('kopie_naam')})"
        elif item.get("vast_start"): info += " (Vast adres)"
        regels.append(f"{i:<3} | {item.get('naam'):<32} | {item.get('kanalen'):<3} | {st:<5} | {bereik:<11} | {info}")
        for ch_offset, lijn in enumerate(haal_kanaal_regels(item)):
            dmx_ch = st + ch_offset
            pag, schuif = kanaal_naar_schuif(dmx_ch)
            regels.append(f"    |   -> DMX {dmx_ch:<3} | Pag {pag:<2}: Schuif {schuif} | {lijn}")
    regels.append("=" * 102)
    return "\n".join(regels)

def toon_overzicht(overzicht, blok8=False):
    print(f"\nModus: {'Blokken van 8 (Schuif 1)' if blok8 else 'Aansluitend doortellen'}")
    print(bouw_tabel(overzicht, met_header=False, blok8=blok8))

def maak_rijen(overzicht):
    rijen = list()
    for i, item in enumerate(overzicht, 1):
        st, ei = item.get("start"), item.get("eind")
        bereik = f"{st}" if st == ei else f"{st} t/m {ei}"
        info = formatteer_posities(st, ei)
        if item.get("kopie_naam"): info += f" (Zelfde als {item.get('kopie_naam')})"
        rijen.append(list((i, item.get("naam"), item.get("kanalen"), st, bereik, info)))
    return rijen

def sla_op(overzicht, basis, keuzes, blok8=False):
    opgeslagen = list()
    if "1" in keuzes:
        pad = basis + ".txt"
        with open(pad, "w", encoding="utf-8") as f:
            f.write(bouw_tabel(overzicht, True, blok8) + "\n")
        opgeslagen.append(pad)
    if "2" in keuzes:
        pad = basis + "_dymo.csv"
        with open(pad, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=chr(59))
            w.writerow(("Device", "Startadres", "Kanalen", "Controller"))
            for it in overzicht:
                w.writerow((it.get("naam"), f"DMX {it.get('start'):03d}", f"{it.get('kanalen')} kan.", formatteer_posities(it.get("start"), it.get("eind"))))
        opgeslagen.append(pad)
    if "3" in keuzes:
        try:
            import openpyxl
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "DMX Patchlijst"
            ws.append(("NR", "Apparaat", "Kanalen", "Startadres", "Bereik", "Controller (Pagina & Schuif)"))
            for r in maak_rijen(overzicht):
                ws.append(r)
            for lijn in bouw_kanaal_uitleg(overzicht):
                ws.append((lijn,))
            pad = basis + ".xlsx"
            wb.save(pad)
            opgeslagen.append(pad)
        except ImportError:
            print("Let op: openpyxl is niet geinstalleerd. Excel overgeslagen.")
    if "4" in keuzes:
        pad = basis + ".html"
        lt, gt = chr(60), chr(62)
        tr = "".join(f"{lt}tr{gt}{''.join(f'{lt}td{gt}{c}{lt}/td{gt}' for c in r)}{lt}/tr{gt}" for r in maak_rijen(overzicht))
        uitleg = "".join(f"{lt}p{gt}{l}{lt}/p{gt}" for l in bouw_kanaal_uitleg(overzicht))
        html = f"{lt}html{gt}{lt}head{gt}{lt}meta charset='utf-8'{gt}{lt}/head{gt}{lt}body{gt}{lt}h2{gt}DMX Patchlijst{lt}/h2{gt}{lt}table border='1'{gt}{tr}{lt}/table{gt}{uitleg}{lt}/body{gt}{lt}/html{gt}"
        with open(pad, "w", encoding="utf-8") as f:
            f.write(html)
        opgeslagen.append(pad)
    return opgeslagen
def importeer_bestand(pad):
    if not pad.endswith(".txt"): pad += ".txt"
    if not os.path.exists(pad):
        print(f"Bestand '{pad}' niet gevonden.")
        return None, 0, False
    apparaten, rook_kan, ruwe_rijen, blok8 = list(), 0, list(), False
    with open(pad, "r", encoding="utf-8") as f:
        for regel in f:
            if "BLOKKEN VAN 8" in regel: blok8 = True
            delen = list(d.strip() for d in regel.split("|"))
            if len(delen) == 6 and delen[0].isdigit():
                naam, kan, start, info = delen[1], int(delen[2]), int(delen[3]), delen[5]
                if naam.lower() == "rookmachine" and start + kan - 1 in (MAX_KANALEN, 512): rook_kan = kan
                else:
                    match = re.search(r"\(Zelfde als (.+?)\)", info)
                    vast = start if "(Vast adres)" in info else None
                    ruwe_rijen.append({"naam": naam, "kanalen": kan, "bron_naam": match.group(1) if match else None, "vast_start": vast, "profiel": vind_profiel_code(naam)})
    for rij in ruwe_rijen:
        bron = next((a for a in apparaten if a.get("naam") == rij.get("bron_naam") and a.get("kopie_van") is None), None)
        apparaten.append({"naam": rij.get("naam"), "kanalen": rij.get("kanalen"), "kopie_van": bron, "vast_start": rij.get("vast_start"), "profiel": rij.get("profiel")})
    herbereken(apparaten, blok8)
    return apparaten, rook_kan, blok8

def vraag_getal(prompt, max_val=None):
    while True:
        try:
            val = int(input(prompt))
            if val <= 0: print("Voer een getal groter dan 0 in.")
            elif max_val and val > max_val: print(f"Maximaal {max_val} mogelijk.")
            else: return val
        except ValueError: print("Ongeldige invoer. Voer een heel getal in.")

def voeg_toe(apparaten, blok8=False):
    adres = herbereken(apparaten, blok8)
    keuzes_txt = ", ".join(k.upper() for k in PROFIELEN)
    invoer = input(f"\nSoort lamp / exact model (sneltoetsen: {keuzes_txt}): ").strip()
    prof_code = vind_profiel_code(invoer) if invoer else None

    if prof_code and invoer.lower() != prof_code:
        p = PROFIELEN.get(prof_code)
        bevestig = input(f"-> Lokaal profiel gevonden: {p.get('naam')} ({p.get('kanalen')} kan.). Is dit het juiste profiel? (j/n): ").strip().lower()
        if bevestig not in ("j", "ja"):
            prof_code = None

    if not prof_code and invoer:
        if input(f"'{invoer}' online zoeken via OFL / Google AI? (j/n): ").strip().lower() in ("j", "ja"):
            prof_code = zoek_online_profiel(invoer)

    if prof_code:
        profiel = PROFIELEN.get(prof_code)
        if invoer.lower() == prof_code:
            extra = input(f"-> Gekozen: {profiel.get('naam')} ({profiel.get('kanalen')} kan.). Optioneel nummer/label (Enter = geen): ").strip()
            naam = f"{profiel.get('naam')} {extra}".strip() if extra else profiel.get("naam")
        else:
            naam = invoer
            print(f"-> Profiel gekoppeld: {profiel.get('naam')} ({profiel.get('kanalen')} kan.)")
        kanalen = profiel.get("kanalen")
    else:
        naam, kanalen = invoer or f"Apparaat {len(apparaten) + 1}", None

    bronnen = list((i, a) for i, a in enumerate(apparaten) if a.get("kopie_van") is None)
    bron_obj, vast_start = None, None
    if bronnen and input("Zelfde startadres als een eerder device? (j/n): ").strip().lower() in ("j", "ja"):
        for idx, a in bronnen: print(f"  {idx + 1}. {a.get('naam')} (Start: {a.get('start')}, {a.get('kanalen')} kan.)")
        geldig = list(idx + 1 for idx, _ in bronnen)
        while True:
            keuze = vraag_getal("Kies device-nummer: ")
            if keuze in geldig:
                bron_obj = apparaten[keuze - 1]
                kanalen = bron_obj.get("kanalen")
                break
            print(f"Kies uit: {geldig}")
    else:
        if kanalen is None: kanalen = vraag_getal(f"Aantal kanalen voor '{naam}': ", MAX_KANALEN)
        eigen = input(f"Startadres (Enter = automatisch {adres}): ").strip()
        if eigen.isdigit() and 1 <= int(eigen) <= MAX_KANALEN: vast_start = int(eigen)
    apparaten.append({"naam": naam, "kanalen": kanalen, "kopie_van": bron_obj, "vast_start": vast_start, "profiel": prof_code})
    if herbereken(apparaten, blok8) - 1 > MAX_KANALEN:
        print(f"WAARSCHUWING: Totaal overschrijdt {MAX_KANALEN} kanalen!")

def wijzig(apparaten, blok8=False):
    if not apparaten: return
    idx = vraag_getal(f"\nWelk device aanpassen (1 t/m {len(apparaten)})? ", len(apparaten)) - 1
    app = apparaten[idx]
    keuzes_txt = "/".join(k.upper() for k in PROFIELEN)
    nieuwe_naam = input(f"Nieuwe naam (of {keuzes_txt}, Enter = '{app.get('naam')}'): ").strip()
    if nieuwe_naam:
        code = vind_profiel_code(nieuwe_naam)
        if code and nieuwe_naam.lower() != code:
            p = PROFIELEN.get(code)
            if input(f"-> Lokaal profiel gevonden: {p.get('naam')} ({p.get('kanalen')} kan.). Juist profiel? (j/n): ").strip().lower() not in ("j", "ja"):
                code = None
        if not code and input(f"'{nieuwe_naam}' online zoeken via OFL / Google AI? (j/n): ").strip().lower() in ("j", "ja"):
            code = zoek_online_profiel(nieuwe_naam)
        if code:
            p = PROFIELEN.get(code)
            naam_def = p.get("naam") if nieuwe_naam.lower() == code else nieuwe_naam
            app.update({"naam": naam_def, "kanalen": p.get("kanalen"), "profiel": code})
        else:
            app["naam"] = nieuwe_naam
            app["profiel"] = None
    if app.get("kopie_van") is not None:
        if input("Adres loskoppelen en eigen adres geven? (j/n): ").strip().lower() in ("j", "ja"):
            app["kopie_van"], app["kanalen"] = None, vraag_getal("Aantal kanalen: ", MAX_KANALEN)
    else:
        kan = input(f"Nieuw aantal kanalen (Enter = {app.get('kanalen')}): ").strip()
        if kan.isdigit() and 1 <= int(kan) <= MAX_KANALEN: app["kanalen"] = int(kan)
    if app.get("kopie_van") is None:
        nieuw_start = input(f"Nieuw startadres (nu {app.get('start')}, getal = vast adres, 'auto' = automatisch, Enter = ongewijzigd): ").strip().lower()
        if nieuw_start == "auto": app["vast_start"] = None
        elif nieuw_start.isdigit() and 1 <= int(nieuw_start) <= MAX_KANALEN: app["vast_start"] = int(nieuw_start)
    if herbereken(apparaten, blok8) - 1 > MAX_KANALEN: print(f"WAARSCHUWING: Totaal overschrijdt {MAX_KANALEN} kanalen!")
def verwijder(apparaten, blok8=False):
    if not apparaten: return
    idx = vraag_getal(f"\nWelk device verwijderen (1 t/m {len(apparaten)})? ", len(apparaten)) - 1
    verwijderd = apparaten.pop(idx)
    volgers = list(a for a in apparaten if a.get("kopie_van") is verwijderd)
    if volgers:
        volgers[0]["kopie_van"], volgers[0]["vast_start"] = None, verwijderd.get("vast_start")
        for v in volgers[1:]: v["kopie_van"] = volgers[0]
    herbereken(apparaten, blok8)
    print(f"-> '{verwijderd.get('naam')}' verwijderd, lijst gesorteerd en doorgenummerd.")

def verplaats(apparaten, blok8=False):
    if len(apparaten) < 2:
        print("Er zijn minimaal 2 devices nodig om de volgorde te wijzigen.")
        return
    oud_idx = vraag_getal(f"\nWelk device wil je verplaatsen (1 t/m {len(apparaten)})? ", len(apparaten)) - 1
    app = apparaten[oud_idx]
    nieuw_idx = vraag_getal(f"Naar welke positie moet '{app.get('naam')}' (1 t/m {len(apparaten)})? ", len(apparaten)) - 1
    if oud_idx == nieuw_idx:
        print("Positie is ongewijzigd.")
        return
    if app.get("vast_start"):
        print(f"Let op: '{app.get('naam')}' heeft een vast startadres ({app.get('vast_start')}); dit wordt vrijgegeven zodat hij meebeweegt.")
        app["vast_start"] = None
    item = apparaten.pop(oud_idx)
    apparaten.insert(nieuw_idx, item)
    herbereken(apparaten, blok8)
    print(f"-> '{item.get('naam')}' verplaatst naar positie {nieuw_idx + 1} en adressen herberekend.")

def kies_en_opslaan(overzicht, blok8=False):
    basis = os.path.splitext(input("\nBasis-bestandsnaam (Enter = dmx_patchlijst): ").strip() or "dmx_patchlijst")[0]
    print("\nKies bestandsformaten (bijv. '1,2' of '5' voor alles):\n  1. TXT  2. CSV (DYMO)  3. Excel (.xlsx)  4. HTML  5. Alle formaten")
    keuze_invoer = input("Keuze (Enter = 1): ").strip() or "1"
    keuzes = {"1", "2", "3", "4"} if "5" in keuze_invoer else set(re.findall(r"1|2|3|4", keuze_invoer))
    bestanden = sla_op(overzicht, basis, keuzes, blok8)
    print("\nOpgeslagen bestanden:", ", ".join(bestanden) if bestanden else "Geen")

def main():
    laad_eigen_profielen()
    apparaten, rook_kan, blok8 = list(), 0, False
    print(f"=== DMX Patchlijst Generator (Max {MAX_KANALEN} kanalen / 8-kanaals Controller) ===")
    if input("Wil je een bestaande patchlijst (.txt) importeren? (j/n): ").strip().lower() in ("j", "ja"):
        pad = input("Bestandsnaam (Enter = dmx_patchlijst.txt): ").strip() or "dmx_patchlijst.txt"
        ingeladen, rook_kan, blok8 = importeer_bestand(pad)
        if ingeladen is not None:
            apparaten = ingeladen
            print(f"-> {len(apparaten)} device(s) ingeladen uit '{pad}'!")
    if not apparaten:
        keuze_m = input("\nKanaaltelling:\n  1. Aansluitend doortellen (1, 10, 19...)\n  2. Blokken van 8 / veelvoud van 8 (1, 9, 17, 25...)\nKeuze (Enter = 1): ").strip()
        blok8 = (keuze_m == "2")
        while True:
            voeg_toe(apparaten, blok8)
            if input("\nNog een device toevoegen? (j/n): ").strip().lower() not in ("j", "ja"): break
        if input(f"\nRookmachine achteraan plaatsen (eindigend op {MAX_KANALEN})? (j/n): ").strip().lower() in ("j", "ja"):
            rook_kan = vraag_getal("Aantal kanalen rookmachine: ", MAX_KANALEN)
    while True:
        adres = herbereken(apparaten, blok8)
        overzicht = list(apparaten)
        if rook_kan > 0:
            r_start = MAX_KANALEN - rook_kan + 1
            if r_start < adres: print(f"\nWAARSCHUWING: Geen ruimte voor rookmachine (overlap vanaf {r_start} binnen max {MAX_KANALEN})!")
            else: overzicht.append({"naam": "Rookmachine", "kanalen": rook_kan, "start": r_start, "eind": MAX_KANALEN})
        toon_overzicht(overzicht, blok8)
        actie = input("\n1. Toevoegen  2. Aanpassen  3. Verwijderen  4. Rookmachine  5. Opslaan  6. Wissel 8-blok  7. Lijst weergeven  8. Import DMX chart  9. Volgorde wijzigen  10. Test Google AI  11. Profiel verwijderen  12. Verlaten\nKeuze: ").strip()
        if actie == "5":
            kies_en_opslaan(overzicht, blok8)
            break
        elif actie == "12":
            keuze_exit = input("Wil je eerst opslaan voor je afsluit? (j = ja / n = nee / a = annuleren): ").strip().lower()
            if keuze_exit in ("j", "ja"):
                kies_en_opslaan(overzicht, blok8)
                break
            elif keuze_exit in ("n", "nee"):
                print("Programma afgesloten zonder op te slaan.")
                break
        elif actie == "1":
            voeg_toe(apparaten, blok8)
        elif actie == "2":
            wijzig(apparaten, blok8)
        elif actie == "3":
            verwijder(apparaten, blok8)
        elif actie == "4":
            rook_kan = vraag_getal("Aantal kanalen rookmachine: ", MAX_KANALEN) if input("Rookmachine gebruiken? (j/n): ").strip().lower() in ("j", "ja") else 0
        elif actie == "6":
            blok8 = not blok8
        elif actie == "7":
            toon_overzicht(overzicht, blok8)
            input("\nDruk op Enter om terug te gaan naar het menu...")
        elif actie == "9":
            verplaats(apparaten, blok8)
        elif actie == "10":
            test_google_ai()
            input("\nDruk op Enter om terug te gaan naar het menu...")
        elif actie == "11":
            verwijder_eigen_profiel(apparaten)
            input("\nDruk op Enter om terug te gaan naar het menu...")
        elif actie == "8":
            importeer_dmx_chart_voor_device(apparaten, blok8)
            input("\nDruk op Enter om terug te gaan naar het menu...")

main()

