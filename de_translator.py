"""
English -> German translation of SAP material descriptions (max. 40 characters).

Order of use, nothing leaves AT&S:
  1. Learned pairs   - descriptions confirmed earlier (exact match)            -> reused 1:1
  2. Glossary        - AT&S technical terms (Glossary_EN_DE.xlsx)             -> word/phrase level
  3. Local AI model  - Ollama on an AT&S machine (optional, Defaults sheet)   -> for unknown words,
                       gets the glossary hits and similar learned examples so the style stays consistent
Codes, numbers and abbreviations (2xPt100, L=200, SS, M6x20, 320-A247 ...) are never translated.
Every suggestion is only a proposal - the tool marks it yellow and a person confirms it.
"""
from __future__ import annotations

import json
import re
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

MAX_LEN = 40

# Built-in starter glossary (EN -> DE). The Excel glossary overrides / extends it.
SEED_GLOSSARY: dict[str, str] = {
    # added 14.10.2026 (AT&S spare part list Hirata - standard machine parts)
    "timing belt": "Zahnriemen", "timing pulley": "Zahnriemenscheibe", "circuit breaker": "Leitungsschutzschalter",
    "circuit protector": "Geräteschutzschalter", "ball screw": "Kugelgewindetrieb", "cam follower": "Kurvenrolle",
    "roller follower": "Stützrolle", "stepping motor": "Schrittmotor", "2 phase stepping motor": "2-Phasen-Schrittmotor",
    "servo motor": "Servomotor", "servo amplifier": "Servoverstärker", "gear motor": "Getriebemotor",
    "angular bearing": "Schrägkugellager", "planetary gear reducer": "Planetengetriebe", "reducer": "Getriebe",
    "speed reducer": "Getriebe", "spur gears": "Stirnräder", "spur gear": "Stirnrad", "rack and pinion": "Zahnstange mit Ritzel",
    "belt clamp": "Riemenklemme", "slide rail": "Laufschiene", "lm guide": "Linearführung", "energy chain": "Energiekette",
    "door switch": "Türschalter", "proximity sensor": "Näherungsschalter", "laser sensor": "Lasersensor",
    "photoelectric sensor": "Lichtschranke", "fiber sensor": "Lichtleitersensor", "pressure sensor": "Drucksensor",
    "amplifier": "Verstärker", "inverter": "Frequenzumrichter", "brake": "Bremse", "resistor": "Widerstand",
    "noise filter": "Entstörfilter", "surge protector": "Überspannungsschutz", "solid state relay": "Halbleiterrelais",
    "push button": "Drucktaster", "charger": "Ladegerät", "handy scanner": "Handscanner", "collar": "Stellring",
    "caster": "Lenkrolle", "fan": "Lüfter", "hepa filter": "HEPA-Filter", "transformer": "Transformator",
    "tranceformer": "Transformator", "converter": "Wandler", "driver": "Treiber", "indicator": "Anzeige",
    # added 12.10.2026 (Hirata magazine parts test)
    "center guide": "Mittelführung", "centre guide": "Mittelführung", "actuator bracket": "Antriebshalter",
    "frame support bracket": "Rahmenstützhalter", "frame joint bracket": "Rahmenverbindungshalter",
    "actuator": "Antrieb", "joint": "Verbindung", "side frame": "Seitenrahmen", "side cover": "Seitenabdeckung",
    # frames, covers, structure
    "bottom frame": "unterer Rahmen", "top frame": "oberer Rahmen", "base frame": "Grundrahmen",
    "frame": "Rahmen", "cover": "Abdeckung", "protective cover": "Schutzabdeckung", "lid": "Deckel",
    "cap": "Kappe", "housing": "Gehäuse", "panel": "Verkleidung", "sheet metal": "Blech", "sheet": "Blech",
    "plate": "Platte", "base plate": "Grundplatte", "mounting plate": "Montageplatte", "bracket": "Halter",
    "holder": "Halter", "mount": "Halterung", "support": "Stütze", "carrier": "Träger", "profile": "Profil",
    "strip": "Leiste", "block": "Block", "spacer": "Distanzstück", "shim": "Passscheibe", "flange": "Flansch",
    "adapter": "Adapter", "rack": "Gestell", "basket": "Korb", "tray": "Schale", "tank": "Tank",
    "container": "Behälter", "door": "Tür", "window": "Fenster", "hinge": "Scharnier", "handle": "Griff",
    "lock": "Schloss", "stopper": "Anschlag", "stop": "Anschlag", "guide": "Führung", "pad": "Pad",
    # motion
    "shaft": "Welle", "axle": "Achse", "axis": "Achse", "bearing": "Lager", "ball bearing": "Kugellager",
    "roller bearing": "Rollenlager", "linear bearing": "Linearlager", "linear guide": "Linearführung",
    "guide rail": "Führungsschiene", "rail": "Schiene", "carriage": "Führungswagen", "belt": "Riemen",
    "timing belt": "Zahnriemen", "toothed belt": "Zahnriemen", "v-belt": "Keilriemen",
    "conveyor belt": "Förderband", "pulley": "Riemenscheibe", "chain": "Kette", "chain wheel": "Kettenrad",
    "sprocket": "Kettenrad", "gear": "Zahnrad", "gear wheel": "Zahnrad", "gearbox": "Getriebe",
    "gear motor": "Getriebemotor", "motor": "Motor", "servo motor": "Servomotor",
    "stepper motor": "Schrittmotor", "drive": "Antrieb", "coupling": "Kupplung", "spring": "Feder",
    "roller": "Rolle", "transport roller": "Transportrolle", "conveyor roller": "Förderrolle",
    "wheel": "Rad", "conveyor wheel": "Förderrad", "conveyor": "Förderer", "cylinder": "Zylinder",
    "pneumatic cylinder": "Pneumatikzylinder", "piston": "Kolben", "damper": "Dämpfer",
    "shock absorber": "Stoßdämpfer", "vibration absorber": "Schwingungsdämpfer",
    "gripper": "Greifer", "gripper finger": "Greiferfinger", "finger": "Finger",
    "suction cup": "Sauger", "vacuum pad": "Vakuumsauger", "vacuum": "Vakuum",
    # fasteners, seals
    "screw": "Schraube", "nut": "Mutter", "washer": "Unterlegscheibe", "bolt": "Bolzen", "pin": "Stift",
    "dowel pin": "Passstift", "clip": "Klammer", "clamp": "Klemme", "sleeve": "Hülse", "bushing": "Buchse",
    "ring": "Ring", "retaining ring": "Sicherungsring", "disc": "Scheibe", "disk": "Scheibe",
    "seal": "Dichtung", "gasket": "Dichtung", "sealing ring": "Dichtring", "o-ring": "O-Ring",
    "membrane": "Membran", "diaphragm": "Membran", "magnet": "Magnet",
    # fluid
    "valve": "Ventil", "solenoid valve": "Magnetventil", "check valve": "Rückschlagventil",
    "ball valve": "Kugelhahn", "pressure regulator": "Druckregler", "filter": "Filter",
    "filter cartridge": "Filterkartusche", "air filter": "Luftfilter", "hose": "Schlauch", "tube": "Rohr",
    "pipe": "Rohr", "fitting": "Verschraubung", "nozzle": "Düse", "spray nozzle": "Sprühdüse",
    "pump": "Pumpe", "fan": "Lüfter", "pressure gauge": "Manometer", "manometer": "Manometer",
    "flow meter": "Durchflussmesser",
    # electrical
    "sensor": "Sensor", "proximity sensor": "Näherungsschalter", "proximity switch": "Näherungsschalter",
    "light barrier": "Lichtschranke", "photoelectric sensor": "Lichtschranke",
    "temperature sensor": "Temperatursensor", "temperature probe": "Temperaturfühler",
    "temp.probe": "Temperaturfühler", "pressure sensor": "Drucksensor", "level sensor": "Füllstandssensor",
    "encoder": "Drehgeber", "switch": "Schalter", "limit switch": "Endschalter", "push button": "Taster",
    "relay": "Relais", "contactor": "Schütz", "fuse": "Sicherung", "circuit breaker": "Leitungsschutzschalter",
    "power supply": "Netzteil", "transformer": "Transformator", "frequency inverter": "Frequenzumrichter",
    "controller": "Steuerung", "control unit": "Steuergerät", "display": "Anzeige", "board": "Platine",
    "circuit board": "Leiterplatte", "pcb": "Leiterplatte", "cable": "Kabel", "wire": "Draht",
    "connector": "Steckverbinder", "plug": "Stecker", "socket": "Buchse", "terminal": "Klemme",
    "heater": "Heizung", "heating element": "Heizelement", "thermocouple": "Thermoelement",
    "lamp": "Lampe", "light": "Leuchte", "camera": "Kamera", "lens": "Objektiv", "mirror": "Spiegel",
    "battery": "Batterie", "electrode": "Elektrode", "anode": "Anode", "cathode": "Kathode",
    # misc
    "brush": "Bürste", "anti-static brush": "Antistatikbürste", "blade": "Klinge", "knife": "Messer",
    "glass": "Glas", "kit": "Satz", "set": "Satz", "spare part": "Ersatzteil", "assembly": "Baugruppe",
    "unit": "Einheit", "complete": "komplett", "stainless steel": "Edelstahl", "steel": "Stahl",
    "aluminium": "Aluminium", "aluminum": "Aluminium", "plastic": "Kunststoff", "rubber": "Gummi",
    "brass": "Messing", "copper": "Kupfer", "titanium": "Titan", "silicone": "Silikon", "ceramic": "Keramik",
    "for": "für", "with": "mit", "and": "und", "without": "ohne", "size": "Gr.",
    # common compounds (better than word-by-word)
    "seal ring": "Dichtring", "cover plate": "Abdeckplatte", "pump housing": "Pumpengehäuse",
    "motor housing": "Motorgehäuse", "bearing housing": "Lagergehäuse", "support bar": "Stützstange",
    "bar": "Stange", "rod": "Stange", "guide roller": "Führungsrolle", "drive belt": "Antriebsriemen",
    "drive shaft": "Antriebswelle", "drive wheel": "Antriebsrad", "tension spring": "Zugfeder",
    "compression spring": "Druckfeder", "cable tie": "Kabelbinder", "cable chain": "Energiekette",
    "energy chain": "Energiekette", "safety switch": "Sicherheitsschalter", "emergency stop": "Not-Halt",
    "set screw": "Gewindestift", "hex nut": "Sechskantmutter", "lock nut": "Sicherungsmutter",
    "spring washer": "Federring", "wear part": "Verschleißteil", "wear strip": "Verschleißleiste",
    "sight glass": "Schauglas", "cooling water": "Kühlwasser", "water": "Wasser", "air": "Luft",
    "compressed air": "Druckluft", "oil": "Öl", "grease": "Fett", "filter element": "Filterelement",
    "fan filter": "Lüfterfilter", "suction": "Saug", "spray": "Sprüh", "robot": "Roboter",
    "wafer": "Wafer", "substrate": "Substrat", "panel holder": "Panelhalter",
    # SCHMID / wet process terms
    "screen printing cylinder": "Siebdruckzylinder", "screen printing cylin.": "Siebdruckzylinder",
    "screen printing": "Siebdruck", "screen": "Sieb", "distributor": "Verteiler", "connection": "Anschluss",
    "inlet": "Einlass", "outlet": "Auslass", "oscillation": "Oszillation", "ring nut": "Ringmutter",
    "cpl": "kpl.", "cpl.": "kpl.", "mesh": "Mesh",
    # colours
    "black": "schwarz", "white": "weiß", "red": "rot", "blue": "blau", "green": "grün", "yellow": "gelb",
    "grey": "grau", "gray": "grau", "transparent": "transparent", "orange": "orange",
}
# position words go to the end, like typical SAP short texts: "LEFT GRIPPER" -> "GREIFER LINKS"
POSITION_WORDS = {"left": "links", "right": "rechts", "upper": "oben", "lower": "unten", "top": "oben",
                  "bottom": "unten", "front": "vorne", "rear": "hinten", "inner": "innen", "outer": "außen",
                  "inside": "innen", "outside": "außen"}


def is_code(tok: str) -> bool:
    """Tokens that must stay unchanged: numbers, part numbers, units, short abbreviations."""
    t = tok.strip()
    if not t:
        return True
    if re.search(r"\d", t):                       # 2xPt100, L=200, M6x20, 320-A247, D40x6
        return True
    if re.fullmatch(r"[^A-Za-zÄÖÜäöüß]+", t):     # / - = , etc.
        return True
    if t.isupper() and len(t) <= 3:               # SS, MAZ, AC, DC
        return True
    if t.upper().strip(",;:()") in ABBREVIATIONS:  # EPDM, PVC, PTFE ...
        return True
    parts = [p for p in re.split(r"[-/]", t) if p]
    if len(parts) > 1 and all(is_code(p) for p in parts):   # PVC-DG, SUS-304
        return True
    return False


ABBREVIATIONS = {"EPDM", "PVC", "PVDF", "PP", "PE", "HDPE", "PTFE", "FKM", "FPM", "NBR", "VITON", "POM", "PEEK",
                 "PA", "PU", "PUR", "SUS", "VA", "DG", "ID", "AD", "OD", "BAR", "MM", "CPL", "RFID", "LED", "USB",
                 "PLC", "SPS", "HMI", "DC", "AC", "UV", "IR", "CCD", "PCB", "SMD", "IC"}


@dataclass
class Translation:
    text: str
    source: str                       # learned | glossary | ai | glossary+partial
    note: str = ""
    unknown: list[str] = field(default_factory=list)


class Translator:
    def __init__(self, glossary_path: Path | None = None, ollama_url: str = "", model: str = "",
                 timeout: float = 30.0, log=None):
        self.glossary = {k.lower(): v for k, v in SEED_GLOSSARY.items()}
        self.learned: dict[str, str] = {}
        self.path = glossary_path
        self.ollama_url = (ollama_url or "").rstrip("/")
        self.model = model or "qwen2.5:14b-instruct"
        self.timeout = timeout
        self.log = log
        self.ai_ok: bool | None = None
        if glossary_path and glossary_path.exists():
            self._load(glossary_path)

    # ---------------------------------------------------------------- files
    def _load(self, path: Path):
        wb = openpyxl.load_workbook(path, data_only=True)
        if "Glossary" in wb.sheetnames:
            for row in wb["Glossary"].iter_rows(min_row=2, values_only=True):
                if row and row[0] and row[1]:
                    self.glossary[str(row[0]).strip().lower()] = str(row[1]).strip()
        if "Learned" in wb.sheetnames:
            for row in wb["Learned"].iter_rows(min_row=2, values_only=True):
                if row and row[0] and row[1]:
                    self.learned[self._key(row[0])] = str(row[1]).strip()

    @staticmethod
    def _key(s) -> str:
        return re.sub(r"\s+", " ", str(s).strip().upper())

    @staticmethod
    def create_file(path: Path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Glossary"
        ws.append(["English", "German", "Note"])
        for en, de in sorted(SEED_GLOSSARY.items()):
            ws.append([en, de, "starter"])
        ws.column_dimensions["A"].width = 30
        ws.column_dimensions["B"].width = 30
        ws.column_dimensions["C"].width = 30
        lw = wb.create_sheet("Learned")
        lw.append(["Description EN", "Description DE (confirmed)", "SAP number", "Date"])
        for c in "ABCD":
            lw.column_dimensions[c].width = 42 if c in "AB" else 14
        info = wb.create_sheet("How it works")
        for line in ["Glossary: one term per row, English -> German. Longer phrases win over single words",
                     "(e.g. 'chain wheel' -> Kettenrad before 'chain' -> Kette). Add your own terms at the end.",
                     "Learned: filled automatically. Every German description that was confirmed and saved in SAP",
                     "is stored here and reused 1:1 next time the same English text appears.",
                     "Codes, numbers and short abbreviations (2xPt100, L=200, SS, M6x20) are never translated."]:
            info.append([line])
        info.column_dimensions["A"].width = 110
        wb.save(path)

    def learn(self, en: str, de: str, matnr: str = ""):
        """Store a confirmed pair (called after the part was created in SAP)."""
        if not (self.path and en and de):
            return
        key = self._key(en)
        if self.learned.get(key) == de:
            return
        self.learned[key] = de
        import datetime as dt
        wb = openpyxl.load_workbook(self.path)
        ws = wb["Learned"] if "Learned" in wb.sheetnames else wb.create_sheet("Learned")
        for row in ws.iter_rows(min_row=2):
            if row[0].value and self._key(row[0].value) == key:
                row[1].value, row[2].value, row[3].value = de, matnr, dt.date.today().isoformat()
                break
        else:
            ws.append([en.strip(), de, matnr, dt.date.today().isoformat()])
        wb.save(self.path)

    # ------------------------------------------------------------ translate
    def translate(self, en: str) -> Translation:
        en = (en or "").strip()
        if not en:
            return Translation("", "none", "no English description")
        hit = self.learned.get(self._key(en))
        if hit:
            return Translation(hit, "learned", "same text was confirmed before")
        gloss, unknown, used = self._glossary(en)
        if not unknown:
            return self._finish(Translation(gloss, "glossary"), en)
        ai = self._ai(en, used)
        if ai and len(ai) > MAX_LEN:                      # ask once more for a shorter version
            shorter = self._ai(en, used, too_long=ai)
            if shorter and len(shorter) < len(ai):
                ai = shorter
        if ai:
            return self._finish(Translation(ai, "ai"), en)
        t = Translation(gloss, "glossary+partial", f"not translated: {', '.join(unknown)}", unknown)
        return self._finish(t, en)

    def _finish(self, t: Translation, en: str) -> Translation:
        letters = [c for c in re.sub(r"\d+[xX]\d+", "", en) if c.isalpha()]
        if letters and sum(c.isupper() for c in letters) / len(letters) >= 0.8:   # source in capitals -> keep
            t.text = re.sub(r"(?<![\w.])[^\W\d_]+(?![\w])", lambda m: m.group(0).upper(), t.text)
        t.text = re.sub(r"\s+", " ", t.text).strip()
        if len(t.text) > MAX_LEN:
            short = self._shorten(t.text)
            if len(short) <= MAX_LEN:
                t.text = short
            t.note = (t.note + "; " if t.note else "") + (
                f"shortened to {len(t.text)} characters" if len(t.text) <= MAX_LEN
                else f"TOO LONG ({len(t.text)} > {MAX_LEN}) - please shorten")
        return t

    @staticmethod
    def _shorten(text: str) -> str:
        abbrev = {"Temperatur": "Temp.", "TEMPERATUR": "TEMP.", "Edelstahl": "VA", "EDELSTAHL": "VA",
                  "komplett": "kpl.", "KOMPLETT": "KPL.", "Schutz": "Sch.", " und ": " u. ", " UND ": " U. "}
        for a, b in abbrev.items():
            if len(text) <= MAX_LEN:
                break
            text = text.replace(a, b)
        return text

    def _glossary(self, en: str) -> tuple[str, list[str], dict[str, str]]:
        """Phrase-level glossary translation. Returns (text, unknown words, glossary hits used)."""
        parts = re.split(r"(/)", en)                   # keep SAP slash style: TEMP.PROBE/MAZ/SS/...
        out, unknown, used = [], [], {}
        for part in parts:
            if part == "/" or not part.strip():
                out.append(part)
                continue
            words = part.split()
            i, res, tail = 0, [], []
            kinds: list[str] = []                     # noun / code / other - to build compounds
            while i < len(words):
                for n in range(min(4, len(words) - i), 0, -1):     # longest phrase first
                    phrase = " ".join(words[i:i + n]).lower()
                    core = phrase.strip(",;:()")
                    if core in self.glossary:
                        res.append(self.glossary[core])
                        kinds.append(self._kind(self.glossary[core]))
                        used[core] = self.glossary[core]
                        i += n
                        break
                    if n == 1 and core.endswith("s") and core[:-1] in self.glossary:   # simple plural
                        res.append(self.glossary[core[:-1]])
                        kinds.append(self._kind(self.glossary[core[:-1]]))
                        used[core[:-1]] = self.glossary[core[:-1]]
                        i += 1
                        break
                else:
                    w = words[i]
                    lw = w.lower().strip(",;:()")
                    if lw in POSITION_WORDS:
                        tail.append(POSITION_WORDS[lw])
                    elif is_code(w):
                        res.append(w)
                        kinds.append("code")
                    elif "-" in w and all(is_code(p) or p.lower() in self.glossary for p in w.split("-") if p):
                        res.append("-".join(p if is_code(p) else self.glossary[p.lower()] for p in w.split("-")))
                        kinds.append("other")
                    else:
                        res.append(w)
                        kinds.append("other")
                        unknown.append(w)
                    i += 1
            joined: list[str] = []                    # "Pad" + "Abdeckung" -> "Pad-Abdeckung"
            for word, kind, prev in zip(res, kinds, [None] + kinds[:-1]):
                if kind == "noun" and prev == "noun" and joined:
                    first = joined[-1]
                    joined[-1] = first + "-" + (word if first.isupper() else word)
                else:
                    joined.append(word)
            out.append(" ".join(joined + tail))
        return "".join(out), unknown, used

    @staticmethod
    def _kind(german: str) -> str:
        return "noun" if german[:1].isupper() and "." not in german and " " not in german else "other"

    # ---------------------------------------------------------------- AI
    def _similar_examples(self, en: str, n: int = 5) -> list[tuple[str, str]]:
        words = set(re.findall(r"[a-z]{3,}", en.lower()))
        scored = []
        for k, v in self.learned.items():
            s = len(words & set(re.findall(r"[a-z]{3,}", k.lower())))
            if s:
                scored.append((s, k, v))
        return [(k, v) for _, k, v in sorted(scored, reverse=True)[:n]]

    def _ai(self, en: str, used: dict[str, str], too_long: str = "") -> str | None:
        if not self.ollama_url or self.ai_ok is False:
            return None
        terms = "\n".join(f"- {k} = {v}" for k, v in used.items()) or "- (none)"
        examples = "\n".join(f"EN: {a}\nDE: {b}" for a, b in self._similar_examples(en)) or "(none)"
        prompt = (
            "Translate this SAP spare-part short text from English to German.\n"
            f"Rules: maximum {MAX_LEN} characters. Keep part numbers, codes, numbers, units and abbreviations "
            "exactly as they are (e.g. 2xPt100, L=200, SS, M6x20). Keep '/' separators. Use technical German as used "
            "in maintenance. Position words (left/right/upper/lower) go at the end. Answer with the German text ONLY.\n"
            f"Use these company terms:\n{terms}\n"
            f"Examples of confirmed company translations:\n{examples}\n"
            + (f"Your first answer '{too_long}' has {len(too_long)} characters - too long. Abbreviate "
               f"(e.g. Temp., kpl., VA) to at most {MAX_LEN} characters.\n" if too_long else "")
            + f"EN: {en}\nDE:")
        body = json.dumps({"model": self.model, "prompt": prompt, "stream": False,
                           "options": {"temperature": 0, "num_predict": 60}}).encode()
        req = urllib.request.Request(f"{self.ollama_url}/api/generate", data=body,
                                     headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                answer = json.loads(resp.read().decode("utf-8")).get("response", "")
            self.ai_ok = True
        except Exception as exc:
            self.ai_ok = False                       # don't retry for every row
            if self.log:
                self.log.warning("Local AI translation not reachable (%s) - using glossary only", exc)
            return None
        answer = answer.strip().splitlines()[0].strip() if answer.strip() else ""
        answer = re.sub(r"^(DE|German|Deutsch)\s*:\s*", "", answer, flags=re.I).strip(' "\'')
        return answer or None
