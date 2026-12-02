"""
Supplier quotation extractor - PDF offers -> one Excel overview.

    python quote_extractor.py  <PDF files or folders ...>  [-o Quotes_extracted.xlsx]
                               [--rate JPY=0.0061] [--classes Material_Code.xlsx] [--ai http://host:11434]

What it reads per document : supplier, quotation no./date, validity, delivery time, currency,
                             discount, document total
What it reads per line     : item, supplier part no., manufacturer part no., description, qty, unit,
                             unit price, price unit, line value, MOQ, AT&S material no. (if the
                             supplier already knows one)
Checks                     : qty x price = line value, sum of lines = document total, missing data
Known layouts (exact)      : SCHMID SAP quotations, Stepan offers, Hirata parts price lists
Any other layout           : general reader - finds the table header (DE/EN) and reads the columns by position;
                             lines marked 'CHECK - new supplier layout'. Optional local AI as last resort.

Requirements: pip install pdfplumber openpyxl
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
import urllib.request
from dataclasses import dataclass, field, asdict
from pathlib import Path

try:
    import pdfplumber
except ImportError:  # pragma: no cover
    sys.exit("pdfplumber is missing:  pip install pdfplumber")
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# ----------------------------------------------------------------------------- data model
@dataclass
class Line:
    item: str = ""
    supplier_part_no: str = ""
    manufacturer_part_no: str = ""
    description: str = ""
    long_text: str = ""
    qty: float | None = None
    unit: str = ""
    unit_price: float | None = None
    price_per: float = 1.0             # price is per this many units
    line_value: float | None = None
    moq: float | None = None
    customer_material_no: str = ""     # AT&S material number printed by the supplier
    category: str = ""
    delivery_days: int | None = None   # per line (spare part lists); else the document's
    discount_pct: float | None = None  # per line (general reader); else the document's
    country: str = ""                  # country of origin (2 letters), if the supplier prints it
    hs_code: str = ""                  # customs tariff / HS code, if printed
    notes: list[str] = field(default_factory=list)


@dataclass
class Document:
    file: str
    supplier: str = ""
    layout: str = ""
    doc_no: str = ""
    doc_date: str = ""
    valid_until: str = ""
    delivery_text: str = ""
    delivery_days: int | None = None
    currency: str = ""
    discount_pct: float = 0.0
    items_total: float | None = None
    final_amount: float | None = None
    lines: list[Line] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    text: str = ""


# ----------------------------------------------------------------------------- helpers
def num(s: str | None, style: str = "de") -> float | None:
    """'1.930,00' (de) / '43,400' (en thousands) / '0,13' -> float."""
    if s is None:
        return None
    s = str(s).strip().replace(" ", "").rstrip("*").rstrip("-")
    if not s or not re.search(r"\d", s):
        return None
    if style == "de":
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def delivery_to_days(text: str) -> int | None:
    t = (text or "").lower()
    m = re.search(r"(\d+)\s*(?:-\s*(\d+))?\s*(week|woche|wk|day|tag|working day|arbeitstag|month|monat)", t)
    if not m:
        return None
    n = int(m.group(2) or m.group(1))           # ranges: take the upper value
    unit = m.group(3)
    if unit.startswith(("week", "woche", "wk")):
        return n * 7
    if unit.startswith(("month", "monat")):
        return n * 30
    if "working" in unit or "arbeits" in unit:
        return round(n * 7 / 5)
    return n


def pdf_text(path: Path) -> tuple[str, list]:
    with pdfplumber.open(path) as pdf:
        pages = list(pdf.pages)
        text = "\n".join((p.extract_text() or "") for p in pages)
        words = [p.extract_words(keep_blank_chars=False) for p in pages]
    return text, words


# ----------------------------------------------------------------------------- SCHMID (SAP quotation)
def parse_schmid(doc: Document, text: str, words) -> None:
    doc.supplier, doc.layout = "SCHMID Group (Gebr. SCHMID GmbH)", "SCHMID SAP quotation"
    m = re.search(r"Doc\.No\./Date.*?\n\s*(\d+)\s*/\s*(\d{2}\.\d{2}\.\d{4})\s+(.*?)\s+"
                  r"(\d{2}\.\d{2}\.\d{4})\s+to\s+(\d{2}\.\d{2}\.\d{4})", text, re.S)
    if m:
        doc.doc_no, doc.doc_date, doc.delivery_text, doc.valid_until = m.group(1), m.group(2), m.group(3), m.group(5)
    m = re.search(r"Value in ([A-Z]{3})", text)
    doc.currency = m.group(1) if m else "EUR"
    m = re.search(r"Cust\. discount\s+([\d.,]+)-?\s*%", text)
    if m:
        doc.discount_pct = num(m.group(1)) or 0.0
    m = re.search(r"Items total\s+([\d.,]+)", text)
    doc.items_total = num(m.group(1)) if m else None
    m = re.search(r"Final amount\s+([\d.,]+)", text)
    doc.final_amount = num(m.group(1)) if m else None

    lines = text.splitlines()
    head_re = re.compile(r"^(\d{6})\s+(\S+)\s+(.+)$")
    qty_re = re.compile(r"^([\d.,]+)\s+([A-Za-z]{1,4})\s+([\d.,]+)\s+([A-Z]{3})\s+ea\.\s+([\d.,]+)\s+([A-Za-z]{1,4})\s+([\d.,]+)$")
    cur: Line | None = None
    for raw in lines:
        s = raw.strip()
        mh = head_re.match(s)
        if mh:
            cur = Line(item=mh.group(1).lstrip("0") or mh.group(1), supplier_part_no=mh.group(2),
                       description=mh.group(3).strip())
            doc.lines.append(cur)
            continue
        mq = qty_re.match(s)
        if mq and cur is not None and cur.qty is None:
            cur.qty, cur.unit = num(mq.group(1)), mq.group(2).upper()
            cur.unit_price, cur.price_per = num(mq.group(3)), num(mq.group(5)) or 1.0
            cur.line_value = num(mq.group(7))
            if mq.group(4) != doc.currency:
                cur.notes.append(f"line currency {mq.group(4)}")
            continue
        mc = re.search(r"Customer material no\.\s*(\d+)", s)
        if mc and cur is not None:
            cur.customer_material_no = mc.group(1)
    for ln in doc.lines:
        ln.manufacturer_part_no = ln.supplier_part_no      # SCHMID is the manufacturer


# ----------------------------------------------------------------------------- Stepan offer
def parse_stepan(doc: Document, text: str, words) -> None:
    doc.supplier, doc.layout = "Stepan GmbH", "Stepan offer"
    m = re.search(r"^Offer\s+(\S+)", text, re.M)
    doc.doc_no = m.group(1) if m else ""
    m = re.search(r"Vienna,\s*(\d{2}\.\d{2}\.\d{4})", text)
    doc.doc_date = m.group(1) if m else ""
    m = re.search(r"Offer validity:\s*(.+)", text)
    if m:
        doc.valid_until = m.group(1).strip()
        days = delivery_to_days(doc.valid_until)
        if days and doc.doc_date:
            d0 = dt.datetime.strptime(doc.doc_date, "%d.%m.%Y")
            doc.valid_until = (d0 + dt.timedelta(days=days)).strftime("%d.%m.%Y") + f" ({m.group(1).strip()})"
    m = re.search(r"Delivery time:\s*(.+)", text, re.I)
    if m:
        doc.delivery_text = m.group(1).strip()
    m = re.search(r"Item\s+Art\.No\.\s+Description\s+Quantity\s+([A-Z]{3})", text)
    doc.currency = m.group(1) if m else "EUR"
    m = re.search(r"^Net\s+([\d.,]+)", text, re.M)
    doc.items_total = num(m.group(1)) if m else None
    m = re.search(r"Offer amount [A-Z]{3}\s+([\d.,]+)", text)
    doc.final_amount = num(m.group(1)) if m else None

    item_re = re.compile(r"^(\d{1,3})\s+(\S+)\s+(.+?)\s+([\d.,]+)\s+(pcs\.?|pc\.?|stk\.?|st\.?|m|kg|set)\s+([\d.,]+)\s+([\d.,]+)$",
                         re.I)
    stop_re = re.compile(r"^(Net|Total|Subtotal|\+ \d+ ?% VAT|Shipment|Terms of)", re.I)
    cur: Line | None = None
    extra: list[str] = []

    def close():
        if cur is None:
            return
        desc_lines = [cur.description]
        for x in extra:
            if not cur.manufacturer_part_no and re.fullmatch(r"[A-Z0-9][A-Z0-9\-./]{4,}", x) \
                    and re.search(r"\d", x) and re.search(r"[A-Z]", x):
                cur.manufacturer_part_no = x            # e.g. KQG2L12-02S
            elif not cur.manufacturer_part_no:
                desc_lines.append(x)                    # continuation of the short description
        cur.description = " ".join(desc_lines)
        cur.long_text = " | ".join([cur.description] + [x for x in extra if x not in desc_lines])

    for raw in text.splitlines():
        s = raw.strip()
        mi = item_re.match(s)
        if mi:
            close()
            cur, extra = Line(item=mi.group(1), supplier_part_no=mi.group(2), description=mi.group(3).strip(),
                              qty=num(mi.group(4)), unit=mi.group(5).rstrip(".").upper().replace("PCS", "PC"),
                              unit_price=num(mi.group(6)), line_value=num(mi.group(7))), []
            doc.lines.append(cur)
            continue
        if cur is not None:
            if stop_re.match(s):
                close()
                cur = None
            elif s:
                extra.append(s)
    close()
    for ln in doc.lines:
        ln.notes.append("description is German")


# ----------------------------------------------------------------------------- Hirata parts price list
def parse_hirata(doc: Document, text: str, words) -> None:
    doc.supplier, doc.layout = "Hirata Corporation", "Hirata parts price list"
    m = re.search(r"Ref\.\s*No:\s*(\S+)", text)
    doc.doc_no = m.group(1) if m else ""
    m = re.search(r"Date:\s*(\d{4})/(\d{2})/(\d{2})", text)
    doc.doc_date = f"{m.group(3)}.{m.group(2)}.{m.group(1)}" if m else ""
    doc.currency = "JPY" if re.search(r"Japanese Yen|JPY", text, re.I) else ""
    if not doc.currency:
        doc.notes.append("currency not stated - check")
    m = re.search(r"shipping term is ([^.]+)", text, re.I)
    if m:
        doc.notes.append("Incoterm: " + m.group(1).strip())
    doc.notes.append("price list: no quantities - MOQ given instead")

    no_x = None
    for page_words in words:
        hdr = [w for w in page_words if w["text"] == "No."]
        if hdr:
            no_x = hdr[0]["x0"]
        if no_x is None:
            continue
        stars = [w for w in page_words if w["text"] == "*"]          # MOQ footnote markers between rows
        clustered: list[list] = []
        for w in sorted((w for w in page_words if w["text"] != "*"), key=lambda w: w["top"]):
            if clustered and abs(w["top"] - clustered[-1][0]["top"]) <= 3:
                clustered[-1].append(w)
            else:
                clustered.append([w])
        for row_words in clustered:
            ws = sorted(row_words, key=lambda w: w["x0"])
            cat = [w for w in ws if w["x1"] < no_x - 2]
            rest = [w for w in ws if w["x1"] >= no_x - 2]
            if not cat or len(rest) < 4:
                continue
            if not re.fullmatch(r"[0-9A-Z]{2}", rest[0]["text"]):
                continue
            no = rest[0]["text"]
            moq_w, price_w = rest[-1], rest[-2]
            if not re.fullmatch(r"[\d,]+\*?", moq_w["text"]) or not re.fullmatch(r"[\d,]+", price_w["text"]):
                continue
            mid = rest[1:-2]
            gaps = [(mid[i + 1]["x0"] - mid[i]["x1"], i) for i in range(len(mid) - 1)]
            g, split = max(gaps) if gaps else (0, -1)
            if g < 8:                                         # no clear gap - last word is the model
                split = len(mid) - 2
            name = " ".join(w["text"] for w in mid[:split + 1])
            model = " ".join(w["text"] for w in mid[split + 1:])
            ln = Line(item=no, category=" ".join(w["text"] for w in cat), description=name,
                      supplier_part_no=model, manufacturer_part_no=model,
                      unit_price=num(price_w["text"], "en"), moq=num(moq_w["text"], "en"), unit="PC")
            if moq_w["text"].endswith("*") or any(abs(w["x0"] - moq_w["x1"]) < 30 and 0 < w["top"] - moq_w["top"] < 14
                                                   for w in stars):
                ln.notes.append("MOQ set by manufacturer (*)")
            if re.search(r"[^\x00-\x7F]", model):
                ln.notes.append("model number contains Japanese characters - ask supplier for the Latin part number")
            doc.lines.append(ln)


# ----------------------------------------------------------------------------- unknown layout: local AI
AI_PROMPT = """Extract all quoted spare-part lines from this supplier quotation text.
Answer ONLY with JSON: {"supplier": "", "doc_no": "", "doc_date": "DD.MM.YYYY", "currency": "EUR",
"delivery_text": "", "valid_until": "", "discount_pct": 0, "items_total": null,
"lines": [{"item": "", "supplier_part_no": "", "manufacturer_part_no": "", "description": "",
"qty": null, "unit": "PC", "unit_price": null, "price_per": 1, "line_value": null, "moq": null}]}
Numbers as plain numbers with a dot as decimal separator. Do not invent values - use null if missing.
TEXT:
"""


def parse_with_ai(doc: Document, text: str, url: str, model: str) -> None:
    doc.layout = f"unknown layout - read by local AI ({model})"
    body = json.dumps({"model": model, "prompt": AI_PROMPT + text[:12000], "stream": False, "format": "json",
                       "options": {"temperature": 0}}).encode()
    req = urllib.request.Request(url.rstrip("/") + "/api/generate", data=body,
                                 headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=180) as resp:
        data = json.loads(json.loads(resp.read().decode("utf-8"))["response"])
    for k in ("supplier", "doc_no", "doc_date", "currency", "delivery_text", "valid_until"):
        setattr(doc, k, str(data.get(k) or ""))
    doc.discount_pct = float(data.get("discount_pct") or 0)
    doc.items_total = data.get("items_total")
    for d in data.get("lines", []):
        ln = Line(**{k: d.get(k) for k in ("item", "supplier_part_no", "manufacturer_part_no", "description",
                                           "qty", "unit", "unit_price", "line_value", "moq") if k in d})
        ln.price_per = float(d.get("price_per") or 1)
        for k in ("item", "supplier_part_no", "manufacturer_part_no", "description", "unit"):
            setattr(ln, k, str(getattr(ln, k) or ""))
        ln.notes.append("read by AI - check every value against the PDF")
        doc.lines.append(ln)



# ----------------------------------------------------------------------------- any other layout: general reader
# Works without a supplier-specific parser: finds the table header of the quote (Pos / Menge / Art.-Nr. /
# Beschreibung / Einzelpreis / Gesamtpreis ... in German or English), takes the column positions from it and
# reads every item line below. Extra lines under an item (Country of origin, HS code, manufacturer part no.,
# delivery time, ...) are recognised by their labels. Every line is marked 'CHECK - new layout'.
GEN_ROLES = {
    "item": ["pos", "pos.", "position", "item", "itm", "line", "lfd.", "lfd", "nr", "nr.", "no", "no.", "#"],
    "qty": ["menge", "qty", "qty.", "quantity", "anzahl", "stück", "stk", "stk.", "quant.", "amount ordered"],
    "unit": ["me", "einheit", "unit", "uom", "u/m", "eh"],
    "part": ["art.-nr.", "art.-nr", "art.nr.", "artikel", "artikelnr.", "artikel-nr.", "artikelnummer", "material",
             "materialnr.", "part", "part no.", "part no", "p/n", "item no.", "teilenummer", "teile-nr.", "bestellnr.",
             "bestell-nr.", "order no.", "art.no.", "art. no.", "sachnummer", "model", "model no.", "product", "code",
             "ref.", "reference", "typ", "type"],
    "desc": ["beschreibung", "bezeichnung", "description", "benennung", "text", "artikelbezeichnung", "designation",
             "leistung", "name"],
    "price": ["einzelpreis", "e-preis", "ep", "unit price", "price", "preis", "stückpreis", "preis/einheit",
              "price/unit", "listenpreis", "list price", "unit"],
    "disc": ["rabatt", "discount", "rab.", "nachlass", "disc."],
    "total": ["gesamtpreis", "gesamt", "total", "amount", "betrag", "line total", "wert", "gp", "summe", "net value",
              "netto", "net", "extended", "value"],
}
GEN_STOP = re.compile(r"^(gesamtbetrag|gesamtsumme|nettobetrag|netto ?summe|summe|zwischensumme|angebotssumme|"
                      r"total amount|grand total|net total|total net|subtotal|sub-total|items total|offer amount|"
                      r"mwst|ust\.|vat|zzgl|plus vat|endbetrag|rechnungsbetrag)", re.I)
GEN_FOOTER = re.compile(r"^(tel\.?|fax|web|e-?mail|iban|swift|bic|bank|geschäftsführer|managing director|"
                        r"handelsregister|registered|ust-?id|vat (id|no)|steuernummer|seite \d|page \d|fortsetzung|"
                        r"übertrag|carried forward|continued)", re.I)
GEN_KV = [
    ("country", re.compile(r"(country of origin|ursprungsland|herkunftsland|origin|coo|made in)\s*[:.]?\s*(.+)", re.I)),
    ("hs", re.compile(r"(hs[- ]?code|hs|zolltarif(?:nummer|nr\.?)?|customs tariff(?: no\.?| number)?|taric|"
                      r"warennummer|statistische warennummer|tariff code|commodity code)\s*[:.]?\s*([\d .]{6,14})", re.I)),
    ("mfr_part", re.compile(r"(herst(?:eller)?\.?[- ]?(?:art\.?-?)?nr\.?|manufacturer(?:'s)? part(?: no\.?| number)?|"
                            r"mfr\.? part(?: no\.?)?|mpn|herstellerteilenummer)\s*[:.]?\s*(\S+)", re.I)),
    ("mfr", re.compile(r"(hersteller|manufacturer|fabrikat|make|brand|marke)\s*[:]\s*(.+)", re.I)),
    ("delivery", re.compile(r"(lieferzeit|delivery time|lead time|liefertermin|delivery)\s*[:]\s*(.+)", re.I)),
    ("customer_no", re.compile(r"(ihre (?:material|art(?:ikel)?)\.?-?nr\.?|your (?:material|part|article) no\.?|"
                               r"customer material(?: no\.?)?|kundenmaterial(?:nummer)?|ihre sachnummer)\s*[:.]?\s*(\d{6,8})", re.I)),
]
COUNTRY_NAMES = {"japan": "JP", "deutschland": "DE", "germany": "DE", "österreich": "AT", "oesterreich": "AT",
                 "austria": "AT", "china": "CN", "taiwan": "TW", "korea": "KR", "südkorea": "KR", "south korea": "KR",
                 "usa": "US", "united states": "US", "vereinigte staaten": "US", "schweiz": "CH", "switzerland": "CH",
                 "italien": "IT", "italy": "IT", "frankreich": "FR", "france": "FR", "niederlande": "NL",
                 "netherlands": "NL", "england": "GB", "großbritannien": "GB", "united kingdom": "GB", "uk": "GB",
                 "tschechien": "CZ", "czech republic": "CZ", "czechia": "CZ", "schweden": "SE", "sweden": "SE",
                 "ungarn": "HU", "hungary": "HU", "polen": "PL", "poland": "PL", "spanien": "ES", "spain": "ES",
                 "belgien": "BE", "belgium": "BE", "dänemark": "DK", "denmark": "DK", "singapur": "SG",
                 "singapore": "SG", "malaysia": "MY", "indien": "IN", "india": "IN", "israel": "IL", "kanada": "CA",
                 "canada": "CA", "mexiko": "MX", "mexico": "MX", "thailand": "TH", "vietnam": "VN",
                 "philippinen": "PH", "philippines": "PH", "slowakei": "SK", "slovakia": "SK", "slowenien": "SI",
                 "slovenia": "SI", "finnland": "FI", "finland": "FI", "norwegen": "NO", "norway": "NO",
                 "portugal": "PT", "irland": "IE", "ireland": "IE", "türkei": "TR", "turkey": "TR", "rumänien": "RO",
                 "romania": "RO", "hongkong": "HK", "hong kong": "HK", "indonesien": "ID", "indonesia": "ID"}
_NUM_RE = re.compile(r"^-?\d{1,3}(?:[.,' ]\d{3})*(?:[.,]\d{1,4})?-?$|^-?\d+(?:[.,]\d{1,4})?-?$")


def num_auto(s: str) -> float | None:
    """Number in German or English format: 1.002,00 / 1,002.00 / 721,44 / 721.44 / 1'002.00"""
    s = (s or "").strip().replace(" ", "").replace("'", "").rstrip("-").rstrip("*")
    s = re.sub(r"^(EUR|USD|JPY|CHF|GBP|€|\$|¥|£)", "", s).strip()
    if not s or not re.search(r"\d", s):
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        head, _, tail = s.rpartition(",")
        s = s.replace(",", "") if len(tail) == 3 and head.replace(".", "").isdigit() and len(head) <= 3 \
            and s.count(",") >= 1 and not re.search(r",\d{2}$", s) else s.replace(",", ".")
    elif s.count(".") > 1 or re.fullmatch(r"\d{1,3}\.\d{3}", s):
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


def _is_num(t: str) -> bool:
    return bool(_NUM_RE.match(t.strip().replace(" ", "")))


def _rows(page_words, tol: float = 3.0) -> list[list[dict]]:
    rows: list[list[dict]] = []
    for w in sorted(page_words, key=lambda w: (round(w["top"]), w["x0"])):
        if rows and abs(w["top"] - rows[-1][0]["top"]) <= tol:
            rows[-1].append(w)
        else:
            rows.append([w])
    return [sorted(r, key=lambda w: w["x0"]) for r in rows]


def _role_of(token: str, nxt: str = "") -> tuple[str | None, int]:
    t = token.lower().strip(":")
    two = f"{t} {nxt.lower().strip(':')}" if nxt else ""
    for role, names in GEN_ROLES.items():
        if two and two in names:
            return role, 2
    for role in ("item", "qty", "part", "desc", "disc", "price", "total", "unit"):
        if t in GEN_ROLES[role]:
            return role, 1
    return None, 1


def _header(row) -> list[tuple[str, float, float]] | None:
    """-> [(role, x0, x1)] if this row looks like a table header (>= 3 roles, incl. a price/total column)."""
    cols, i = [], 0
    while i < len(row):
        role, used = _role_of(row[i]["text"], row[i + 1]["text"] if i + 1 < len(row) else "")
        if role:
            x0, x1 = row[i]["x0"], row[i + used - 1]["x1"]
            if role == "price" and any(c[0] == "price" for c in cols):
                role = "total"
            if role == "total" and any(c[0] == "total" for c in cols):
                role = "total"                                 # several totals: the rightmost wins (net)
            if role == "unit" and any(c[0] == "price" for c in cols) and row[i]["text"].lower() == "unit":
                role = None                                    # 'Unit price' split in two words
            if role:
                cols.append((role, x0, x1))
        i += used
    roles = {c[0] for c in cols}
    if len(roles) >= 3 and roles & {"price", "total"} and roles & {"desc", "part"}:
        return cols
    return None


def _assign(row, cols) -> dict[str, list[str]]:
    """Distributes the words of one row to the header columns (text by left edge, numbers by right edge)."""
    out: dict[str, list[str]] = {}
    lefts = sorted(cols, key=lambda c: c[1])
    numeric_roles = [c for c in cols if c[0] in ("qty", "price", "disc", "total")]
    for w in row:
        t = w["text"]
        if _is_num(t) and numeric_roles and w["x0"] > lefts[0][1] + 5:
            cx = w["x1"]
            role = min(numeric_roles, key=lambda c: min(abs(cx - c[2]), abs((w["x0"] + w["x1"]) / 2 - (c[1] + c[2]) / 2)))[0]
            # a number that sits under a text column (e.g. part no. '2200825') stays text
            text_cols = [c for c in lefts if c[0] in ("part", "desc", "item")]
            best_text = max((c for c in text_cols if c[1] - 4 <= w["x0"]), key=lambda c: c[1], default=None)
            nearest_num = min(numeric_roles, key=lambda c: abs(cx - c[2]))
            if best_text and abs(cx - nearest_num[2]) > 60 and best_text[1] > lefts[0][1]:
                role = best_text[0]
        else:
            cands = [c for c in lefts if c[1] - 6 <= w["x0"]]
            role = (cands[-1] if cands else lefts[0])[0]
            if role in ("price", "disc", "total") and not _is_num(t):
                role = "unit" if re.fullmatch(r"[A-Za-zäöü.]{1,6}", t) else "desc"
        out.setdefault(role, []).append(t)
    return out


def _doc_fields(doc: Document, text: str) -> None:
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    legal = re.compile(r"\b(GmbH|AG|KG|Ltd\.?|Limited|Inc\.?|Corp\.?|Corporation|Co\.,? ?Ltd|S\.?r\.?l\.?|S\.?A\.?|"
                       r"B\.?V\.?|SE|e\.K\.|OG|Kft\.?|s\.r\.o\.?|Sp\. z o\.o\.)\b")
    for l in lines[:15]:
        mm = legal.search(l)
        if mm and "AT&S" not in l and "Austria Technologie" not in l:
            doc.supplier = re.split(r"\s{2,}|\s[-|•]\s", l[:mm.end()])[0].strip()
            break
    m = re.search(r"(?:angebot(?:s-?nr\.?|snummer)?|quotation(?: no\.?)?|quote(?: no\.?)?|offer(?: no\.?)?|offerte|"
                  r"proposal(?: no\.?)?)\s*[:#]?\s*((?=[A-Z0-9\-/]*\d)[A-Z0-9][A-Z0-9\-/.]{3,})", text, re.I)
    doc.doc_no = m.group(1) if m else ""
    if not doc.doc_no:                                     # label on one line, value on the next
        m = re.search(r"(?:doc\.?\s*no\.?|document no\.?|beleg-?nr\.?|angebots?-?nr\.?|quotation no\.?|offer no\.?)"
                      r"[^\n]*\n\s*([A-Z0-9][A-Z0-9\-/]{3,})", text, re.I)
        doc.doc_no = m.group(1) if m else ""
    d = r"(\d{1,2}[./]\d{1,2}[./]\d{2,4}|\d{4}[-/]\d{2}[-/]\d{2})"
    m = re.search(r"(?:datum|date|vom|dated)\s*:?\s*" + d, text, re.I) or re.search(d, text)
    doc.doc_date = _norm_date(m.group(1)) if m else ""
    m = re.search(r"(?:gültig bis|valid until|valid till|validity|gültigkeit|angebot gilt bis|offer valid)\D{0,25}" + d,
                  text, re.I)
    doc.valid_until = _norm_date(m.group(1)) if m else ""
    if not doc.valid_until:
        m = re.search(r"(?:validity|gültigkeit)[^\n]*\n[^\n]*?(?:\bto\b|\bbis\b)\s*" + d, text, re.I)
        if m:
            doc.valid_until = _norm_date(m.group(1))
    if not doc.valid_until and doc.doc_date:
        m = re.search(r"(?:validity|gültigkeit|valid for|gültig)\s*:?\s*(\d{1,3})\s*(days|tage|weeks|wochen)", text, re.I)
        if m:
            n = int(m.group(1)) * (7 if m.group(2).lower().startswith(("w", "wo")) else 1)
            d0 = dt.datetime.strptime(doc.doc_date, "%d.%m.%Y")
            doc.valid_until = (d0 + dt.timedelta(days=n)).strftime("%d.%m.%Y") + f" ({m.group(0).split(':')[-1].strip()})"
    m = re.search(r"(?:lieferzeit|delivery time|lead time|liefertermin)\s*:?\s*([^\n]{2,60})", text, re.I)
    if m:
        doc.delivery_text = m.group(1).strip()
    elif re.search(r"\b(lagernd|ab lager|ex stock|in stock|from stock|vorrätig)\b", text, re.I):
        doc.delivery_text = "in stock"
    cur = {"EUR": len(re.findall(r"€|\bEUR\b", text)), "USD": len(re.findall(r"\$|\bUSD\b", text)),
           "JPY": len(re.findall(r"¥|\bJPY\b|Japanese Yen", text)), "CHF": len(re.findall(r"\bCHF\b", text)),
           "GBP": len(re.findall(r"£|\bGBP\b", text)), "CNY": len(re.findall(r"\b(CNY|RMB)\b", text))}
    best = max(cur, key=cur.get)
    doc.currency = best if cur[best] else "EUR"
    if not cur[best]:
        doc.notes.append("currency not printed - EUR assumed, check")
    amount = r"(\d{1,3}(?:[.,' ]\d{3})*(?:[.,]\d{2}))"
    doc.items_total = None
    for pat in (r"(?:nettobetrag|netto ?summe|summe netto|net total|total net|net amount|items total|"
                r"gesamtbetrag[^\n]{0,15}ohne mwst|total excl)",       # net amounts first (without VAT)
                r"^(?:net|netto)\b",
                r"(?:gesamtbetrag|gesamtsumme|angebotssumme|total amount|grand total|offer amount|summe)"):
        m = re.search(pat + r"[^\d\n]{0,40}" + amount, text, re.I | re.M)
        if m:
            doc.items_total = num_auto(m.group(1))
            break


def _norm_date(s: str) -> str:
    s = s.replace("/", ".").replace("-", ".")
    p = s.split(".")
    if len(p[0]) == 4:
        y, mth, day = p
    else:
        day, mth, y = p
    if len(y) == 2:
        y = "20" + y
    try:
        return dt.date(int(y), int(mth), int(day)).strftime("%d.%m.%Y")
    except ValueError:
        return s


def _kv(ln: Line, s: str, doc: Document | None = None) -> bool:
    for key, rx in GEN_KV:
        m = rx.search(s)
        if not m:
            continue
        val = m.group(2).strip()
        if key == "country":
            code = COUNTRY_NAMES.get(val.lower().strip(" ."), val.upper() if re.fullmatch(r"[A-Za-z]{2}", val) else "")
            if code:
                ln.country = code
            ln.notes.append(f"country of origin {val}")
        elif key == "hs":
            ln.hs_code = re.sub(r"\D", "", val)
        elif key == "mfr_part":
            ln.manufacturer_part_no = val
        elif key == "mfr":
            ln.long_text = (ln.long_text + " | " if ln.long_text else "") + f"Manufacturer: {val}"
        elif key == "delivery":
            ln.delivery_days = delivery_to_days(val)
            ln.notes.append(f"delivery {val}")
        elif key == "customer_no":
            ln.customer_material_no = val
        return True
    return False


def parse_generic(doc: Document, text: str, words) -> None:
    """Tries two ways and keeps the one whose numbers add up best:
    1) table columns (header row + column positions)  2) item blocks (item no. + part no. + qty/prices below)."""
    doc.layout = "new layout - read by the general reader"
    _doc_fields(doc, text)
    results = []
    for name, fn in (("table columns", _read_columns), ("item blocks", _read_blocks)):
        try:
            lines = fn(words)
        except Exception as exc:
            doc.notes.append(f"general reader ({name}) failed: {exc}")
            lines = []
        tmp = Document(file=doc.file, lines=lines)
        _merge_same_parts(tmp)
        results.append((_score(tmp.lines, doc.items_total), name, tmp.lines))
    score, name, lines = max(results, key=lambda r: r[0])
    doc.lines = lines
    german = re.compile(r"[äöüßÄÖÜ]|\b(und|mit|für|ohne|aus|komplett|schwenkbar|edelstahl|dichtung|lager|ring|"
                        r"schraube|mutter|halter|platte|welle|stück|satz|rechts|links|oben|unten)\b", re.I)
    english = re.compile(r"\b(and|with|for|without|right|left|assy|assembly|bearing|screw|nut|holder|plate|"
                         r"shaft|seal|kit|set|cover|bracket)\b", re.I)
    for ln in lines:
        if german.search(ln.description) and not english.search(ln.description):
            ln.notes.append("description is German")
    if lines:
        doc.layout = f"new layout - read by the general reader ({name})"


def _consistent(ln: Line) -> bool:
    if ln.qty is None or ln.unit_price is None or ln.line_value is None:
        return False
    calc = ln.qty * ln.unit_price / (ln.price_per or 1) * (1 - (ln.discount_pct or 0) / 100)
    return abs(calc - ln.line_value) <= max(0.02, 0.005 * ln.line_value)


def _score(lines: list[Line], total) -> float:
    if not lines:
        return 0
    sc = sum(2 for ln in lines if _consistent(ln)) + sum(1 for ln in lines if ln.supplier_part_no and ln.description)
    vals = [ln.line_value for ln in lines if ln.line_value is not None]
    if total and vals and abs(sum(vals) - total) <= 0.05:
        sc += 5
    return sc


def _read_columns(words) -> list[Line]:
    doc = Document(file="")
    cols = None
    header_top = 0.0
    cur: Line | None = None
    context = ""
    last_top = None
    gap_limit = 30.0
    for page_words in words:
        rows = _rows(page_words)
        started = False
        for row in rows:
            h = _header(row)
            if h:
                cols, started, cur, last_top = h, True, None, row[0]["top"]
                header_top = row[0]["top"]
                continue
            if started and cols is not None and row[0]["top"] - header_top <= 14 \
                    and not any(_is_num(w["text"]) for w in row):
                continue                                        # 2nd line of the header (e.g. 'Lieferdatum')
            if cols is None:
                continue
            if not started:                                     # page without header: skip the page head
                if not re.fullmatch(r"\d{1,4}", row[0]["text"]):
                    continue
                started = True
            first = " ".join(w["text"] for w in row[:3])
            line_text = " ".join(w["text"] for w in row)
            if GEN_STOP.match(first.strip()) or GEN_STOP.match(line_text.strip()):
                cur, started = None, False                      # totals: rest of the page is no table
                continue
            if GEN_FOOTER.match(line_text.strip()):
                cur = None
                continue
            a = _assign(row, cols)
            nums = [w for w in row if _is_num(w["text"])]
            item_tok = (a.get("item") or [""])[0]
            has_price = any(a.get(r) for r in ("price", "total"))
            is_item = bool(re.fullmatch(r"\d{1,5}(\.\d{1,3})?", item_tok)) and has_price and (a.get("part") or a.get("desc"))
            if not any(c[0] == "item" for c in cols):
                is_item = has_price and bool(a.get("part") or a.get("desc")) and len(nums) >= 2
            if is_item:
                qty_toks = a.get("qty", [])
                qty = next((num_auto(t) for t in qty_toks if _is_num(t)), None)
                unit = next((t for t in qty_toks if not _is_num(t)), "") or " ".join(a.get("unit", []))
                prices = [num_auto(t) for t in a.get("price", []) if _is_num(t)]
                totals = [num_auto(t) for t in a.get("total", []) if _is_num(t)]
                discs = [num_auto(t) for t in a.get("disc", []) if _is_num(t)]
                part_toks = a.get("part", [])
                desc = " ".join(a.get("desc", []))
                if not part_toks and desc:                    # part no. glued to the description column
                    first_w = desc.split()[0]
                    if re.search(r"\d", first_w) and len(first_w) >= 4:
                        part_toks, desc = [first_w], desc[len(first_w):].strip()
                cur = Line(item=item_tok, supplier_part_no=" ".join(part_toks), description=desc.strip(" -"),
                           qty=qty, unit=_unit(unit), unit_price=prices[0] if prices else None,
                           line_value=totals[-1] if totals else None)
                gross = totals[0] if len(totals) > 1 else (round(cur.qty * cur.unit_price, 2)
                                                           if cur.qty and cur.unit_price else None)
                net = cur.line_value
                if gross and net is not None and gross > net + 0.01:
                    cur.discount_pct = round((gross - net) / gross * 100, 2)
                elif discs and discs[0]:
                    cur.discount_pct = discs[0] if (discs[0] <= 100 and not gross) else (
                        round(discs[0] / gross * 100, 2) if gross else None)
                if cur.discount_pct and cur.unit_price:
                    cur.notes.append(f"discount {cur.discount_pct:g} % on this line "
                                     f"(net {cur.unit_price * (1 - cur.discount_pct / 100):.2f} per unit)")
                if cur.unit_price is None and cur.line_value is not None and cur.qty:
                    cur.unit_price = round(cur.line_value / cur.qty, 4)
                if context:
                    cur.notes.append(context)
                cur.notes.append("CHECK - new supplier layout, read automatically: compare with the PDF")
                doc.lines.append(cur)
                last_top = row[0]["top"]
                continue
            # not an item line: label lines (Country of origin, HS ...) belong to the item above;
            # free text only when it follows directly (no empty line in between)
            gap = row[0]["top"] - last_top if last_top is not None else 999
            if cur is not None and gap <= gap_limit and not nums[2:]:
                if _kv(cur, line_text, doc):
                    last_top = row[0]["top"]
                    continue
                if gap <= 15:
                    cur.long_text = (cur.long_text + " | " if cur.long_text else cur.description + " | ") + line_text
                    last_top = row[0]["top"]
                    continue
            if not nums and 3 < len(line_text) < 80:            # e.g. 'For PK-Line S/N: 553-23'
                context = line_text
                cur = None
    return doc.lines


_QTY_RE = re.compile(r"^(pcs?\.?|pce|stk\.?|stück|st\.?|ea\.?|each|m|kg|set|satz|piece|pieces|paar|pair|l|rolle|roll|unit|units)$", re.I)
_MONEY_RE = re.compile(r"^-?\d{1,3}(?:[.,' ]\d{3})*[.,]\d{2,4}$|^-?\d+[.,]\d{2}$")
_PART_RE = re.compile(r"^(?=.*\d)[A-Za-z0-9][A-Za-z0-9.\-/_]{3,}$")


def _read_blocks(words) -> list[Line]:
    """Item blocks: a row starting with an item number + part number; quantity and prices may be on the same
    row or on the next rows. Prices are chosen so that quantity x price = line value."""
    rows = []
    for page_words in words:
        rows += [(r[0]["top"] + 10000 * len(rows), r) for r in _rows(page_words)]
    blocks, cur, context, last_top = [], None, "", None
    for top, row in rows:
        toks = [w["text"] for w in row]
        line = " ".join(toks)
        if GEN_STOP.match(line) or GEN_FOOTER.match(line):
            cur = None
            continue
        anchor = re.fullmatch(r"\d{1,6}(?:\.\d{1,3})?", toks[0]) and len(toks) >= 3 and not _MONEY_RE.match(toks[0])
        if anchor:
            rest = toks[1:]
            if len(rest) >= 2 and re.fullmatch(r"\d+([.,]\d+)?", rest[0]) and _QTY_RE.match(rest[1]):
                rest = rest[2:]                                 # 'Pos Menge Einheit Art.-Nr.' layout
            if not rest or not _PART_RE.match(rest[0]) or _MONEY_RE.match(rest[0]):
                anchor = False
        if anchor:
            cur = {"rows": [toks], "context": context, "kv": []}
            blocks.append(cur)
            last_top = top
            continue
        gap = top - last_top if last_top is not None else 999
        if cur is not None and gap <= 30 and len(cur["rows"]) < 8:
            if any(_MONEY_RE.match(t) for t in toks) or gap <= 15 or any(rx.search(line) for _, rx in GEN_KV):
                cur["rows"].append(toks)
                last_top = top
                continue
        if not any(_MONEY_RE.match(t) for t in toks) and 3 < len(line) < 80:
            context, cur = line, None
    out = []
    for b in blocks:
        ln = _block_line(b)
        if ln is not None:
            out.append(ln)
    return out


def _block_line(b) -> Line | None:
    first = b["rows"][0]
    item, rest = first[0], first[1:]
    qty = unit = None
    if len(rest) >= 2 and re.fullmatch(r"\d+([.,]\d+)?", rest[0]) and _QTY_RE.match(rest[1]):
        qty, unit, rest = num_auto(rest[0]), rest[1], rest[2:]
    part, rest = rest[0], rest[1:]
    desc = []
    money: list[float] = []
    for i, t in enumerate(rest):                                # description = words before qty / prices
        if _MONEY_RE.match(t) or (re.fullmatch(r"\d+([.,]\d+)?", t) and i + 1 < len(rest) and _QTY_RE.match(rest[i + 1])):
            break
        desc.append(t)
    ln = Line(item=item, supplier_part_no=part, description=" ".join(desc).strip(" -"))
    tail_rows = [rest[len(desc):]] + b["rows"][1:]
    extra = []
    for toks in tail_rows:
        line = " ".join(toks)
        if toks is not tail_rows[0] and _kv(ln, line, None):
            continue
        j = 0
        used = False
        while j < len(toks):
            t = toks[j]
            if qty is None and re.fullmatch(r"\d+([.,]\d+)?", t) and j + 1 < len(toks) and _QTY_RE.match(toks[j + 1]):
                qty, unit, j, used = num_auto(t), toks[j + 1], j + 2, True
                continue
            if _MONEY_RE.match(t):
                money.append(num_auto(t))
                used = True
            j += 1
        if not used and toks is not tail_rows[0] and line.strip():
            if len(toks) == 1 and not ln.manufacturer_part_no and _PART_RE.match(toks[0]) \
                    and re.search(r"[A-Za-z]", toks[0]) and toks[0] != ln.supplier_part_no:
                ln.manufacturer_part_no = toks[0]               # e.g. KQG2L12-02S under the description
            else:
                extra.append(line)
    if not money:
        return None
    ln.qty, ln.unit = qty, _unit(unit or "")
    ln.line_value = money[-1]
    q = qty or 1
    price = next((m for m in money[:-1] if abs(q * m - ln.line_value) <= max(0.02, 0.005 * ln.line_value)), None)
    if price is None:
        price = next((m for m in money[:-1] if abs(q * m / 100 - ln.line_value) <= 0.05), None)
        if price is not None:
            ln.price_per = 100.0
    if price is None and len(money) >= 2:                       # discount: price, gross, discount, net
        for m in money[:-1]:
            gross = q * m
            if gross > ln.line_value and any(abs(gross - ln.line_value - d) <= 0.05 or
                                             abs(gross * (1 - d / 100) - ln.line_value) <= 0.05 for d in money[:-1]):
                price = m
                ln.discount_pct = round((gross - ln.line_value) / gross * 100, 2)
                ln.notes.append(f"discount {ln.discount_pct:g} % on this line (net {m * (1 - ln.discount_pct / 100):.2f} per unit)")
                break
    if price is None:
        price = money[0] if len(money) > 1 else (round(ln.line_value / q, 4) if q else None)
        ln.notes.append("CHECK: price and quantity do not add up - compare with the PDF")
    ln.unit_price = price
    if b["context"]:
        ln.notes.append(b["context"])
    if extra:
        ln.long_text = " | ".join([ln.description] + extra)
    ln.notes.append("CHECK - new supplier layout, read automatically: compare with the PDF")
    return ln


def _unit(u: str) -> str:
    u = (u or "").strip(". ").lower()
    return {"stück": "PC", "stk": "PC", "st": "PC", "pcs": "PC", "pc": "PC", "piece": "PC", "pieces": "PC",
            "ea": "PC", "each": "PC", "set": "SET", "satz": "SET", "m": "M", "meter": "M", "kg": "KG",
            "paar": "PAA", "pair": "PAA", "l": "L", "rolle": "ROL", "roll": "ROL", "": ""}.get(u, u.upper())


def _merge_same_parts(doc: Document) -> None:
    """The same part quoted twice (e.g. for two lines) -> one line, quantities added, notes kept."""
    merged: list[Line] = []
    for ln in doc.lines:
        same = next((m for m in merged if m.supplier_part_no and m.supplier_part_no == ln.supplier_part_no
                     and m.unit_price == ln.unit_price and (m.discount_pct or 0) == (ln.discount_pct or 0)), None)
        if same is None:
            merged.append(ln)
            continue
        same.item = f"{same.item}+{ln.item}"
        if same.qty is not None and ln.qty is not None:
            same.qty += ln.qty
        if same.line_value is not None and ln.line_value is not None:
            same.line_value = round(same.line_value + ln.line_value, 2)
        for n in ln.notes:
            if n not in same.notes:
                same.notes.append(n)
        note = f"quoted more than once (pos. {same.item}) - one SAP number, quantities added"
        same.notes = [n for n in same.notes if not n.startswith("quoted more than once")] + [note]
    doc.lines = merged

# ----------------------------------------------------------------------------- dispatcher + checks
PARSERS = [
    (lambda t: "SCHMID" in t and "Doc.No./Date" in t, parse_schmid),
    (lambda t: "Stepan GmbH" in t and "Art.No." in t, parse_stepan),
    (lambda t: "Model Number" in t and "MOQ" in t, parse_hirata),
]


# ----------------------------------------------------------------------------- AT&S spare part list (Excel)
SPL_SHEET = "Spare Parts List"
CURRENCY_SIGNS = {"¥": "JPY", "€": "EUR", "$": "USD", "£": "GBP", "JPY": "JPY", "EUR": "EUR", "USD": "USD",
                  "CNY": "CNY", "RMB": "CNY", "CHF": "CHF", "TWD": "TWD", "KRW": "KRW"}
COUNTRY_CODES = {"japan": "JP", "germany": "DE", "austria": "AT", "china": "CN", "taiwan": "TW", "korea": "KR",
                 "south korea": "KR", "usa": "US", "united states": "US", "switzerland": "CH", "italy": "IT",
                 "france": "FR", "netherlands": "NL", "uk": "GB", "united kingdom": "GB", "singapore": "SG",
                 "malaysia": "MY", "india": "IN", "czech republic": "CZ", "sweden": "SE", "israel": "IL"}
TEXT_FIXES = {"・": " / ", "（": "(", "）": ")", "－": "-", "：": ":", "，": ",", "\u3000": " ", "\xa0": " ",
              "φ": "PH", "Φ": "PH", "×": "x", "～": "-", "℃": "C"}


def is_spare_part_list(path: Path) -> bool:
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        ok = SPL_SHEET in wb.sheetnames
        wb.close()
        return ok
    except Exception:
        return False


def _clean_text(s) -> str:
    s = "" if s is None else str(s)
    for a, b in TEXT_FIXES.items():
        s = s.replace(a, b)
    return re.sub(r"[ \t]+", " ", s).strip()


def parse_spare_part_list(path: Path) -> list[Document]:
    """AT&S template 'Spare part list' (F.HTB_ICS.MT-05E): one Document per supplier + currency.
    Lines that already have an AT&S SAP number are marked as 'already in SAP'."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[SPL_SHEET]
    rows = list(ws.iter_rows(values_only=True))
    head = [re.sub(r"\s+", " ", str(c or "")).strip().lower() for c in rows[0]]

    def col(*names, exact=False):
        for n in names:
            for i, h in enumerate(head):
                if (h == n) if exact else (n in h):
                    return i
        return None
    c = {"sap": col("sap material"), "desc": col("spare part description", "description"),
         "sup": col("spare part supplier", "supplier", exact=False), "sup_part": col("supplier spare part"),
         "mfr": col("manufacturer", exact=True), "mfr_part": col("manufacturer spare part"),
         "country": col("country of origin"), "unit": col("unit", exact=True), "price": col("price", exact=True),
         "cur": col("currency"), "lead": col("lead time"), "moq": col("moq", exact=True), "no": col("#", exact=True)}
    doc_no, doc_date = "", ""
    if "Revision" in wb.sheetnames:                     # header sheet: document number + latest version date
        rv = wb["Revision"]
        for r in rv.iter_rows(min_row=1, max_row=40, values_only=True):
            for v in r:
                m = re.search(r"Document Number:\s*(\S+)", str(v or ""))
                if m:
                    doc_no = m.group(1)
                if isinstance(v, dt.datetime):
                    doc_date = max(doc_date, v.strftime("%Y%m%d"))
    doc_date = dt.datetime.strptime(doc_date, "%Y%m%d").strftime("%d.%m.%Y") if doc_date else ""

    g = lambda r, k: r[c[k]] if c.get(k) is not None and c[k] < len(r) else None
    data = [r for r in rows[1:] if r and any(v not in (None, "") for v in r[:8]) and (g(r, "sup_part") or g(r, "desc"))]
    descs = {}
    for r in data:
        if not g(r, "sap"):
            d = _clean_text(g(r, "desc")).lower()
            descs[d] = descs.get(d, 0) + 1
    docs: dict[tuple, Document] = {}
    for r in data:
        supplier = _clean_text(g(r, "sup")) or "?"
        cur_raw = _clean_text(g(r, "cur"))
        cur = CURRENCY_SIGNS.get(cur_raw.upper(), CURRENCY_SIGNS.get(cur_raw, cur_raw.upper()))
        key = (supplier, cur)
        if key not in docs:
            docs[key] = Document(file=path.name, supplier=supplier, layout="AT&S spare part list (Excel)",
                                 doc_no=doc_no, doc_date=doc_date, currency=cur)
        doc = docs[key]
        ln = Line()
        ln.item = _clean_text(g(r, "no"))
        raw_part = str(g(r, "sup_part") or "").strip()
        part_lines = [p.strip() for p in raw_part.splitlines() if p.strip()]
        ln.supplier_part_no = _clean_text(part_lines[0] if part_lines else "")
        ln.manufacturer_part_no = _clean_text(str(g(r, "mfr_part") or "").splitlines()[0] if g(r, "mfr_part") else "")
        desc = _clean_text(g(r, "desc"))
        ln.description = desc
        mfr = _clean_text(g(r, "mfr"))
        ln.long_text = " / ".join(x for x in (f"Manufacturer: {mfr}" if mfr else "",
                                             f"Country: {_clean_text(g(r, 'country'))}" if g(r, "country") else "") if x)
        ln.unit = _clean_text(g(r, "unit")).upper()
        ln.unit_price = num(g(r, "price"), "en") if not isinstance(g(r, "price"), (int, float)) else float(g(r, "price"))
        ln.moq = float(g(r, "moq")) if isinstance(g(r, "moq"), (int, float)) else num(g(r, "moq"), "en")
        lead = g(r, "lead")
        ln.delivery_days = int(lead) if isinstance(lead, (int, float)) else delivery_to_days(str(lead or ""))
        sap = _clean_text(g(r, "sap"))
        if re.fullmatch(r"\d{6,8}", sap):
            ln.customer_material_no = sap
        if len(part_lines) > 1:
            ln.notes.append(f"several part numbers in one cell (kit?) - check: {' / '.join(part_lines)[:120]}")
        if re.search(r"[^\x20-\x7E]", ln.supplier_part_no + desc):
            ln.notes.append("special characters - check part number / description")
        if not ln.customer_material_no and descs.get(desc.lower(), 0) > 1 and ln.supplier_part_no:
            proposal = f"{desc} {ln.supplier_part_no}"
            if len(proposal) <= 40:
                ln.description = proposal
                ln.notes.append(f"description made unique ('{desc}' is used {descs[desc.lower()]}x - SAP would "
                                f"stop identical descriptions)")
            else:
                ln.notes.append(f"'{desc}' is used {descs[desc.lower()]}x - make the description unique")
        doc.lines.append(ln)
    out = list(docs.values())
    for d in out:
        n_sap = sum(1 for ln in d.lines if ln.customer_material_no)
        d.notes.append(f"{len(d.lines)} parts, {n_sap} already with SAP number, {len(d.lines) - n_sap} without"
                       + (f" - document {doc_no}" if doc_no else ""))
        check(d)
    return out


def extract(path: Path, ai_url: str = "", ai_model: str = "qwen2.5:14b-instruct") -> Document:
    doc = Document(file=path.name)
    try:
        text, words = pdf_text(path)
    except Exception as exc:
        doc.notes.append(f"cannot read PDF: {exc}")
        return doc
    doc.text = text
    if len(text.strip()) < 50:
        doc.notes.append("no text in PDF (scanned image?) - needs OCR, not extracted")
        return doc
    for test, parser in PARSERS:
        if test(text):
            parser(doc, text, words)
            break
    else:
        try:
            parse_generic(doc, text, words)
        except Exception as exc:                            # never stop the whole extraction
            doc.notes.append(f"general reader failed: {exc}")
            doc.lines = []
        if not doc.lines and ai_url:
            try:
                parse_with_ai(doc, text, ai_url, ai_model)
            except Exception as exc:
                doc.notes.append(f"unknown layout and local AI failed: {exc}")
        elif not doc.lines:
            doc.layout = "UNKNOWN layout"
            doc.notes.append("no quote table found - please send this PDF so the reader can learn the layout")
    if doc.delivery_text and doc.delivery_days is None:
        doc.delivery_days = delivery_to_days(doc.delivery_text)
    check(doc)
    return doc


def check(doc: Document) -> None:
    for ln in doc.lines:
        if not ln.supplier_part_no:
            ln.notes.append("no part number")
        if ln.unit_price is None:
            ln.notes.append("no price")
        if ln.qty is not None and ln.unit_price is not None and ln.line_value is not None:
            calc = round(ln.qty * ln.unit_price / (ln.price_per or 1) * (1 - (ln.discount_pct or 0) / 100), 2)
            if abs(calc - ln.line_value) > max(0.02, 0.005 * ln.line_value):
                ln.notes.append(f"CHECK: qty x price = {calc:.2f} but line value = {ln.line_value:.2f}")
        if len(ln.description) > 40:
            ln.notes.append(f"description {len(ln.description)} chars (SAP max 40)")
    values = [ln.line_value for ln in doc.lines if ln.line_value is not None]
    if doc.items_total is not None and values:
        s = round(sum(values), 2)
        if abs(s - doc.items_total) > 0.05:
            doc.notes.append(f"CHECK: sum of lines {s:.2f} <> document total {doc.items_total:.2f} - a line may be missing")
        else:
            doc.notes.append(f"total OK ({s:.2f} = document total)")
    if not doc.lines:
        doc.notes.append("CHECK: no lines extracted")
    today = dt.date.today()
    try:
        d0 = dt.datetime.strptime(doc.doc_date, "%d.%m.%Y").date()
        age = (today - d0).days
        if age > 365:
            doc.notes.append(f"CHECK: quote is {age // 30} months old ({doc.doc_date}) - prices may be outdated")
    except ValueError:
        pass
    m = re.match(r"(\d{2}\.\d{2}\.\d{4})", doc.valid_until or "")
    if m and dt.datetime.strptime(m.group(1), "%d.%m.%Y").date() < today:
        doc.notes.append(f"CHECK: validity expired on {m.group(1)}")


# ----------------------------------------------------------------------------- class suggestion
class ClassHints:
    """Suggests an ECL_B class from Material_Code.xlsx by keyword overlap with the description."""

    def __init__(self, path: Path | None):
        self.entries: list[tuple[str, str, set[str]]] = []
        if path and path.exists():
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.worksheets[0]
            rows = ws.iter_rows(values_only=True)
            hdr = [str(c or "").strip().lower() for c in next(rows)]
            ik, ic = hdr.index("keyword"), hdr.index("class")
            for r in rows:
                if r and r[ik] and r[ic]:
                    kw = str(r[ik]).upper()
                    self.entries.append((str(r[ic]).strip(), kw, self.words(kw)))
            wb.close()

    @staticmethod
    def words(s: str) -> set[str]:
        stop = {"FOR", "AND", "WITH", "THE", "AT&S", "PARTS", "OTHER", "ACCESSORIES", "ELECTR", "PARTS)"}
        ws = {w.rstrip("S") if len(w) > 4 else w for w in re.findall(r"[A-Z]{3,}", s.upper())}
        return {w for w in ws if w not in stop}

    def suggest(self, description: str) -> tuple[str, str]:
        if not self.entries:
            return "", ""
        d = self.words(description)
        if not d:
            return "", ""
        best = sorted(((len(d & ws) / len(ws), len(d & ws), c, k) for c, k, ws in self.entries if d & ws),
                      reverse=True)
        if not best:
            return "", ""
        top = [f"{c} ({k})" for _, _, c, k in best[:3]]
        return best[0][2], " / ".join(top)


# ----------------------------------------------------------------------------- Excel output
LINE_COLS = [
    ("Take (Y)", 7), ("Check", 34), ("Source file", 26), ("Supplier", 22), ("Quote no.", 13), ("Quote date", 11),
    ("Valid until", 13), ("Delivery", 18), ("Delivery days", 9), ("Item", 6), ("Category", 13),
    ("Supplier part no.", 20), ("Manufacturer part no.", 20), ("Description (as quoted)", 40), ("Desc. length", 7),
    ("Long text", 40), ("Qty", 7), ("Unit", 6), ("Unit price", 11), ("Price per", 7), ("Currency", 8),
    ("Line value", 11), ("MOQ", 7), ("Discount %", 8), ("Net unit price", 11), ("Net unit price EUR", 12),
    ("AT&S material no. (already in SAP)", 14), ("Class suggestion", 18), ("Class alternatives", 50),
    ("Transferred to Parts", 16), ("Country of origin", 9), ("HS code", 11),
]
DOC_COLS = [("Source file", 30), ("Supplier", 26), ("Layout", 28), ("Quote no.", 14), ("Quote date", 11),
            ("Valid until", 22), ("Delivery", 24), ("Delivery days", 9), ("Currency", 8), ("Discount %", 9),
            ("Lines", 6), ("Document total", 13), ("Final amount", 13), ("Checks / notes", 80)]
FILL_HEAD = PatternFill("solid", fgColor="1F4E78")
FILL_BAD = PatternFill("solid", fgColor="FFC7CE")
FILL_WARN = PatternFill("solid", fgColor="FFEB9C")
FILL_SAP = PatternFill("solid", fgColor="F8CBAD")


def write_excel(docs: list[Document], out: Path, rates: dict[str, float], hints: ClassHints):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Lines"
    ws.append([c for c, _ in LINE_COLS])
    for doc in docs:
        rate = 1.0 if doc.currency == "EUR" else rates.get(doc.currency)
        for ln in doc.lines:
            net = None
            disc = ln.discount_pct if ln.discount_pct is not None else doc.discount_pct
            if ln.unit_price is not None:
                net = round(ln.unit_price / (ln.price_per or 1) * (1 - (disc or 0) / 100), 4)
            net_eur = round(net * rate, 2) if (net is not None and rate) else None
            notes = list(ln.notes)
            if net is not None and rate is None:
                notes.append(f"no exchange rate for {doc.currency} (use --rate {doc.currency}=...)")
            if ln.customer_material_no:
                notes.insert(0, f"ALREADY IN SAP as {ln.customer_material_no}")
            cls, alts = hints.suggest(ln.description if "German" not in " ".join(ln.notes) else "")
            ws.append([None, " | ".join(notes) or "OK", doc.file, doc.supplier, doc.doc_no, doc.doc_date, doc.valid_until,
                       doc.delivery_text, ln.delivery_days if ln.delivery_days is not None else doc.delivery_days,
                       ln.item, ln.category, ln.supplier_part_no,
                       ln.manufacturer_part_no, ln.description, len(ln.description), ln.long_text, ln.qty, ln.unit,
                       ln.unit_price, ln.price_per, doc.currency, ln.line_value, ln.moq, disc or None,
                       net, net_eur, ln.customer_material_no, cls, alts, None, ln.country or None, ln.hs_code or None])
            r = ws.max_row
            fill = FILL_SAP if ln.customer_material_no else (
                FILL_BAD if any(n.startswith("CHECK") for n in notes) else (FILL_WARN if notes else None))
            if fill:
                ws.cell(r, 2).fill = fill
    _format(ws, LINE_COLS, money_cols={"Unit price", "Line value", "Net unit price", "Net unit price EUR"})
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = ws.dimensions
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type="list", formula1='"Y,N"', allow_blank=True, showInputMessage=True,
                        promptTitle="Take", prompt="Y = create an SAP number for this line (Transfer to Parts)")
    ws.add_data_validation(dv)
    dv.add(f"A2:A{max(ws.max_row, 2)}")
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 1).fill = PatternFill("solid", fgColor="E2EFDA")

    ds = wb.create_sheet("Documents")
    ds.append([c for c, _ in DOC_COLS])
    for doc in docs:
        ds.append([doc.file, doc.supplier, doc.layout, doc.doc_no, doc.doc_date, doc.valid_until, doc.delivery_text,
                   doc.delivery_days, doc.currency, doc.discount_pct or None, len(doc.lines), doc.items_total,
                   doc.final_amount, " | ".join(doc.notes)])
        if any("CHECK" in n or "cannot" in n or "UNKNOWN" in doc.layout or "no text" in n for n in doc.notes):
            ds.cell(ds.max_row, 14).fill = FILL_BAD
    _format(ds, DOC_COLS, money_cols={"Document total", "Final amount"})
    ds.freeze_panes = "B2"

    rs = wb.create_sheet("Rates")
    rs.append(["Currency", "EUR per 1 unit", "Note"])
    rs.append(["EUR", 1, ""])
    for cur in sorted({d.currency for d in docs if d.currency and d.currency != "EUR"}):
        rs.append([cur, rates.get(cur), "from exchange_rates.txt / --rate" if cur in rates
                   else "MISSING - add it to exchange_rates.txt; net EUR price not calculated"])
    _format(rs, [("Currency", 10), ("EUR per 1 unit", 16), ("Note", 50)], set())

    tx = wb.create_sheet("Raw text")
    tx.append(["Source file", "Text extracted from the PDF (for checking)"])
    for doc in docs:
        tx.append([doc.file, doc.text[:32000]])
        tx.cell(tx.max_row, 2).alignment = Alignment(wrap_text=True, vertical="top")
    tx.column_dimensions["A"].width = 30
    tx.column_dimensions["B"].width = 140
    wb.active = 0
    wb.save(out)


def _format(ws, cols, money_cols):
    for i, (name, width) in enumerate(cols, 1):
        c = ws.cell(1, i)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = FILL_HEAD
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = width
        if name in money_cols:
            for r in range(2, ws.max_row + 1):
                ws.cell(r, i).number_format = "#,##0.00##"
    ws.row_dimensions[1].height = 32


# ----------------------------------------------------------------------------- CLI
def collect(paths: list[str]) -> list[Path]:
    files, seen = [], set()
    for p in map(Path, paths):
        cands = sorted(p.iterdir()) if p.is_dir() else [p]
        found = [x for x in cands if x.exists() and (x.suffix.lower() == ".pdf" or
                                                     (x.suffix.lower() in (".xlsx", ".xlsm") and is_spare_part_list(x)))]
        for f in found:
            key = str(f.resolve()).lower()
            if key not in seen:                      # same PDF dropped twice (file + its folder)
                seen.add(key)
                files.append(f)
    return files


def load_rates(extra: list[str] | None = None) -> dict[str, float]:
    """exchange_rates.txt next to this script (JPY=0.0061 ...) plus optional 'CUR=rate' strings."""
    rates: dict[str, float] = {}
    rate_file = Path(__file__).resolve().parent / "exchange_rates.txt"
    lines = rate_file.read_text(encoding="utf-8").splitlines() if rate_file.exists() else []
    for line in lines + list(extra or []):
        line = line.split("#", 1)[0].strip()
        if "=" in line:
            cur, _, val = line.partition("=")
            try:
                rates[cur.strip().upper()] = float(val.strip().replace(",", "."))
            except ValueError:
                pass
    return rates


def extract_files(inputs: list[str], out: Path, classes: Path | None = None, ai_url: str = "",
                  ai_model: str = "qwen2.5:14b-instruct", rates: dict | None = None, progress=print) -> list[Document]:
    """Extract all PDFs (files and/or folders) into one Excel file. Used by the command line and the window."""
    files = collect(inputs)
    if not files:
        raise SystemExit("No PDF files or spare part lists found")
    rates = load_rates() if rates is None else rates
    docs = []
    for f in files:
        if f.suffix.lower() in (".xlsx", ".xlsm"):
            for d in parse_spare_part_list(f):
                progress(f"[ok] {f.name}: {d.supplier} {d.currency} - {d.notes[0] if d.notes else ''}")
                docs.append(d)
            continue
        d = extract(f, ai_url, ai_model)
        flag = "!!" if any("CHECK" in n or "UNKNOWN" in d.layout for n in d.notes) else "ok"
        progress(f"[{flag}] {f.name}: {d.layout or '-'}, {len(d.lines)} lines {d.currency or ''} "
                 f"{' | '.join(n for n in d.notes if 'CHECK' in n or 'total OK' in n)}")
        docs.append(d)
    hints = ClassHints(classes or Path(__file__).resolve().parent / "Material_Code.xlsx")
    write_excel(docs, out, rates, hints)
    progress(f"{sum(len(d.lines) for d in docs)} lines from {len(docs)} file(s) written to {out.name}")
    return docs


def main(argv=None):
    ap = argparse.ArgumentParser(description="Extract supplier quotations (PDF) into one Excel file")
    ap.add_argument("inputs", nargs="+", help="PDF files and/or folders with PDFs")
    ap.add_argument("-o", "--output", default="Quotes_extracted.xlsx")
    ap.add_argument("--rate", action="append", default=[], help="exchange rate, e.g. JPY=0.0061 (EUR per unit)")
    ap.add_argument("--classes", default=str(Path(__file__).resolve().parent / "Material_Code.xlsx"),
                    help="class list for class suggestions")
    ap.add_argument("--open", action="store_true", help="open the Excel file when done (Windows)")
    ap.add_argument("--ai", default="", help="local Ollama URL for unknown layouts, e.g. http://host:11434")
    ap.add_argument("--ai-model", default="qwen2.5:14b-instruct")
    a = ap.parse_args(argv)
    try:
        docs = extract_files(a.inputs, Path(a.output), Path(a.classes), a.ai, a.ai_model, load_rates(a.rate))
    except SystemExit as exc:
        sys.exit(str(exc))
    if a.open and hasattr(__import__("os"), "startfile"):
        __import__("os").startfile(Path(a.output).resolve())
    return docs


if __name__ == "__main__":
    main()
