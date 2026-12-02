"""
Supplier quote lines -> 'To fill' Excel -> Parts sheet of SP_input_template.xlsx

Step 1  export_to_fill(quotes, parts)
        The ticked quote lines (Quotes_extracted.xlsx, 'Take (Y)' = Y) go into ONE Excel file
        "To_fill_<date>.xlsx" that can be handed to the people who know the missing data.
        Everything the quote gives is already in it; the cells that must be filled are yellow
        (material group, class, MOQ, reorder point, part category, SAP supplier no., lead time ...).

Step 2  import_filled([to_fill files], parts)
        The filled file(s) are checked row by row. Only COMPLETE and VALID rows are written into the
        Parts sheet. The others stay in the To-fill file with the reason in column 'Status' - fill them
        and import the same file again (rows already imported are skipped).

    python quote_transfer.py Quotes_extracted.xlsx [SP_input_template.xlsx]   -> creates To_fill_....xlsx
    python quote_transfer.py To_fill_....xlsx [more ...] [SP_input_template.xlsx] -> imports filled rows

Rules (agreed 09.10.2026):
  * Moving price  = LIST price (unit price / price unit) converted to EUR - not the net price
  * Base unit     = PC -> PCS, M stays M
  * Material group, class, reorder point, part category: always filled by a person (class hint only)
  * Supplier no.  = pre-filled from Suppliers.xlsx when known; numbers typed in the To-fill file are
                    added to Suppliers.xlsx so they are pre-filled next time
  * MOQ / lead time pre-filled from the quote when it states them
  * Lines that the supplier already quotes with an AT&S material number are not taken over
"""
from __future__ import annotations

import datetime as dt
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
try:
    import Spare_Part_Creator as core
except ImportError:  # pragma: no cover
    import sap_spare_part_creator as core

UNIT_MAP = {"PC": "PCS", "PCS": "PCS", "PCE": "PCS", "ST": "PCS", "STK": "PCS", "EA": "PCS", "M": "M"}
SUPPLIER_DEFAULTS = {          # first guess for new suppliers - edit in Suppliers.xlsx
    "SCHMID": ("DE", "SCHMID"), "HIRATA": ("JP", "Hirata"), "STEPAN": ("", "Stepan"),
}
SUP_HEAD = ["Supplier (as in the quotes)", "SAP supplier no.", "Country of origin", "Manufacturer name",
            "Note"]
PART_CATEGORIES = ["New part", "Consumable"]
FILL_SHEET = "To fill"

# ----------------------------------------------------------------------------- To-fill layout
# key, header, width, kind   kind: tool = written by the tool | quote = from the quote (correct if wrong)
#                                  fill = must be filled | opt = optional | hidden = used by the import
FILL_COLUMNS = [
    ("status", "Status (tool)", 30, "tool"),
    ("live", "Still missing", 24, "tool"),
    ("supplier", "Supplier", 16, "quote"),
    ("quote", "Quote no. / date", 20, "quote"),
    ("item", "Item", 6, "quote"),
    ("mfr_part_no", "Supplier part no.", 20, "quote"),
    ("desc_en", "Description EN (max 40)", 34, "fill"),
    ("desc_de", "Description DE (tool suggestion - check it)", 30, "opt"),
    ("de_ok", "German OK? (Y)", 9, "opt"),
    ("base_uom", "Unit", 7, "quote"),
    ("price", "Moving price EUR (net, after discount)", 13, "fill"),
    ("material_group", "Material group (36..)", 12, "fill"),
    ("class_name", "Class (pick from list)", 38, "fill"),
    ("class_hint", "Class hint (from the description - not checked)", 30, "quote"),
    ("class_other", "Other possible classes", 30, "quote"),
    ("lines", "Use for (lines), e.g. DSM; ECP; FET or HIRATA MAG or N/A", 26, "fill"),
    ("moq", "MOQ (min. order qty)", 10, "fill"),
    ("reorder_point", "Reorder point", 10, "fill"),
    ("part_category", "Part category", 14, "fill"),
    ("manufacturer_no", "SAP supplier no.", 13, "fill"),
    ("planned_deliv_time", "Lead time (days)", 10, "fill"),
    ("country_origin", "Country of origin (2 letters)", 10, "fill"),
    ("filled_by", "Filled by (name)", 16, "opt"),
    ("remarks", "Remarks", 30, "opt"),
    ("id", "ID (do not change)", 22, "hidden"),
    ("manufacturer_name", "Manufacturer name", 16, "hidden"),
    ("po_text_en", "PO text EN", 40, "hidden"),
    ("quote_file", "Quote file", 30, "hidden"),
    ("quote_row", "Quote row", 6, "hidden"),
    ("source", "Source PDF", 30, "hidden"),
    ("de_suggested", "DE suggestion", 30, "hidden"),
    ("src_desc", "Description as quoted", 30, "hidden"),          # for the master spare part list
    ("src_mfr_part", "Manufacturer part no. (quote)", 20, "hidden"),
    ("src_qty", "Quantity (quote)", 8, "hidden"),
    ("comm_code", "HS code (quote)", 12, "hidden"),               # customs tariff no. -> SAP Comm./imp. code
]
FCOL = {k: i + 1 for i, (k, *_r) in enumerate(FILL_COLUMNS)}
FHEAD = {k: h for k, h, *_r in FILL_COLUMNS}
REQUIRED_FILL = [k for k, _h, _w, kind in FILL_COLUMNS if kind == "fill"]
IMPORTED = "IN PARTS"

COL_HEAD = {"tool": "1F4E78", "quote": "7F7F7F", "fill": "C55A11", "opt": "548235", "hidden": "A6A6A6"}
GREY = PatternFill("solid", fgColor="F2F2F2")
YELLOW = PatternFill("solid", fgColor="FFF2CC")
RED = PatternFill("solid", fgColor="FFC7CE")
GREEN = PatternFill("solid", fgColor="C6EFCE")
ORANGE = PatternFill("solid", fgColor="F8CBAD")
NOFILL = PatternFill(fill_type=None)
THIN = Border(*(Side(style="thin", color="D9D9D9"),) * 4)


# ----------------------------------------------------------------------------- supplier list
class SupplierList:
    def __init__(self, path: Path):
        self.path = path
        self.rows: dict[str, dict] = {}
        if path.exists():
            ws = openpyxl.load_workbook(path)["Suppliers"]
            for r in ws.iter_rows(min_row=2, values_only=True):
                if r and r[0]:
                    self.rows[str(r[0]).strip()] = {"no": core.cell_str(r[1]), "country": core.cell_str(r[2]),
                                                    "name": core.cell_str(r[3]) if len(r) > 3 else ""}
        self.added: list[str] = []
        self.changed = False

    def get(self, supplier: str) -> dict:
        if supplier not in self.rows:
            country, name = next(((c, n) for k, (c, n) in SUPPLIER_DEFAULTS.items() if k in supplier.upper()),
                                 ("", supplier.split("(")[0].strip()))
            self.rows[supplier] = {"no": "", "country": country, "name": name}
            self.added.append(supplier)
            self.changed = True
        return self.rows[supplier]

    def learn(self, supplier: str, no: str, country: str) -> bool:
        """Number typed in the To-fill file -> Suppliers.xlsx (only if the list has none yet)."""
        d = self.get(supplier)
        new = False
        if no and not d["no"]:
            d["no"], new = no, True
        if country and not d["country"]:
            d["country"], new = country, True
        self.changed |= new
        return new

    def save(self):
        if not self.changed and self.path.exists():
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Suppliers"
        ws.append(SUP_HEAD)
        for sup, d in sorted(self.rows.items()):
            ws.append([sup, d["no"] or None, d["country"] or None, d["name"] or None,
                       "enter the SAP supplier number" if not d["no"] else None])
            if not d["no"]:
                ws.cell(ws.max_row, 2).fill = PatternFill("solid", fgColor="FFEB9C")
        for i, w in enumerate((40, 18, 16, 22, 40), 1):
            ws.column_dimensions[get_column_letter(i)].width = w
            ws.cell(1, i).font = Font(bold=True, color="FFFFFF")
            ws.cell(1, i).fill = PatternFill("solid", fgColor="1F4E78")
        for r in range(2, ws.max_row + 1):
            ws.cell(r, 2).number_format = "@"
        wb.save(self.path)


# ----------------------------------------------------------------------------- helpers
def _rates(wb) -> dict[str, float]:
    rates = {"EUR": 1.0}
    if "Rates" in wb.sheetnames:
        for r in wb["Rates"].iter_rows(min_row=2, values_only=True):
            if r and r[0] and r[1] not in (None, ""):
                try:
                    rates[str(r[0]).upper()] = float(r[1])
                except (TypeError, ValueError):
                    pass
    return rates


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _fmt_price(v: float) -> float:
    return round(v, 2) if v >= 1 else round(v, 4)


def _fmt_qty(v):
    f = _num(v)
    if f is None:
        return None
    return int(f) if f.is_integer() else f


def _check_closed(*paths: Path):
    for p in paths:
        if p and p.exists():
            try:
                with open(p, "r+b"):
                    pass
            except PermissionError:
                raise SystemExit(f"{p.name} is open in Excel - close it first.")


def _next_free_row(wb: "core.Workbook") -> int:
    ws = wb.ws
    keys = ("create", "desc_en", "desc_de", "mfr_part_no", "class_name")
    r = 2
    while any(core.cell_str(ws.cell(r, wb.col[k]).value) for k in keys):
        r += 1
    return r


def _supplier_file(parts: "core.Workbook", parts_path: Path, given: Path | None) -> Path:
    return given or core.find_class_list_file(parts.defaults.get("supplier_list_file", "Suppliers.xlsx"),
                                              parts_path) or (parts_path.parent / "Suppliers.xlsx")


def code_of(text: str) -> str:
    m = re.search(r"ECL_B_\w+", text or "", re.I)
    return m.group(0).upper() if m else ""


def classify_excel(path: Path) -> tuple[str, str]:
    """-> (kind, detail). kind: fill | quotes | parts | spl | unknown | unreadable."""
    path = Path(path)
    name = path.name.lower()
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        names = wb.sheetnames
        wb.close()
    except PermissionError:
        guess = "fill" if name.startswith("to_fill") else "quotes" if name.startswith("quotes_extracted") else ""
        return "unreadable", (f"{path.name} cannot be opened - it is open in Excel or still being synced "
                              f"(Work Folders / OneDrive). Close it in Excel, wait until it is synced, then drop it again."
                              + (" (looks like a To-fill file)" if guess == "fill" else ""))
    except FileNotFoundError:
        return "unreadable", f"{path.name} was not found - it may be an online-only file that is not downloaded yet."
    except Exception as exc:
        return "unreadable", f"{path.name} cannot be read as an Excel file ({type(exc).__name__}: {exc})."
    if FILL_SHEET in names:
        return "fill", ""
    if "Lines" in names and "Documents" in names:
        return "quotes", ""
    if any(n.strip().lower() == "parts" for n in names) and "Defaults" in names:
        return "parts", ""
    if "Spare Parts List" in names:
        return "spl", ""
    return "unknown", f"{path.name} has the sheets: {', '.join(names[:8])}"


def is_fill_file(path: Path) -> bool:
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        ok = FILL_SHEET in wb.sheetnames
        wb.close()
        return ok
    except Exception:
        return False


def is_quotes_file(path: Path) -> bool:
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        ok = "Lines" in wb.sheetnames and "Documents" in wb.sheetnames
        wb.close()
        return ok
    except Exception:
        return False


# ============================================================================= step 1: export
def export_to_fill(quotes_path: Path, parts_path: Path, out_path: Path | None = None,
                   suppliers_path: Path | None = None, log=print) -> dict:
    """Ticked quote lines -> To_fill_<date>.xlsx. Returns {'file', 'rows', 'skipped_in_sap', 'skipped_dup', ...}."""
    _check_closed(quotes_path, parts_path)
    qwb = openpyxl.load_workbook(quotes_path)
    if "Lines" not in qwb.sheetnames:
        raise SystemExit(f"{quotes_path.name} is not a quote extraction file (no sheet 'Lines')")
    qs = qwb["Lines"]
    qh = {c.value: i + 1 for i, c in enumerate(qs[1])}
    for need in ("Take (Y)", "Transferred to Parts"):
        if need not in qh:
            raise SystemExit(f"{quotes_path.name}: column '{need}' missing - extract the PDFs again with the new version")
    rates = _rates(qwb)
    parts = core.Workbook(parts_path)
    suppliers = SupplierList(_supplier_file(parts, parts_path, suppliers_path))
    in_parts = {core.norm(r["mfr_part_no"]): rnum for rnum, r in parts.rows() if r["mfr_part_no"]}
    out_path = out_path or parts_path.parent / f"To_fill_{dt.datetime.now():%Y%m%d_%H%M}.xlsx"

    def q(row, name):
        return qs.cell(row, qh[name]).value if name in qh else None

    smaster, snote = core.load_supplier_master(parts.defaults, parts_path)
    log(snote[0].upper() + snote[1:])
    try:
        translator = core.make_translator(parts)
    except Exception as exc:                       # German suggestions are a help, never a blocker
        log(f"German suggestions not available: {exc}")
        translator = None
    rows, res = [], {"skipped_in_sap": 0, "skipped_dup": 0, "no_price": 0}
    for r in range(2, qs.max_row + 1):
        if not core.yes(q(r, "Take (Y)")) or q(r, "Transferred to Parts"):
            continue
        supplier = core.cell_str(q(r, "Supplier"))
        sup = suppliers.get(supplier)
        sup_part = core.cell_str(q(r, "Supplier part no."))
        mfr_part = core.cell_str(q(r, "Manufacturer part no."))
        atns = core.cell_str(q(r, "AT&S material no. (already in SAP)"))
        if atns:
            qs.cell(r, qh["Transferred to Parts"]).value = f"not taken - already in SAP as {atns}"
            res["skipped_in_sap"] += 1
            continue
        if core.norm(sup_part) in in_parts:
            qs.cell(r, qh["Transferred to Parts"]).value = f"already in Parts row {in_parts[core.norm(sup_part)]}"
            res["skipped_dup"] += 1
            continue
        desc = core.cell_str(q(r, "Description (as quoted)"))
        german_only = "description is German" in core.cell_str(q(r, "Check"))
        cur = (core.cell_str(q(r, "Currency")) or "EUR").upper()
        price, per = _num(q(r, "Unit price")), _num(q(r, "Price per")) or 1.0
        rate = rates.get(cur)
        disc = _num(q(r, "Discount %")) or 0.0            # agreed 19.10.2026: price after the discount
        list_eur = _fmt_price(price / per * (1 - disc / 100) * rate) if (price is not None and rate) else None
        res["no_price"] += list_eur is None
        unit = UNIT_MAP.get(core.cell_str(q(r, "Unit")).upper(), core.cell_str(q(r, "Unit")).upper() or "PCS")
        quote_ref = f"{core.cell_str(q(r, 'Quote no.'))} / {core.cell_str(q(r, 'Quote date'))}".strip(" /")
        po = [sup_part, desc]
        if mfr_part and mfr_part != sup_part:
            po.append(f"Manufacturer part: {mfr_part}")
        if quote_ref:
            po.append(f"Quote {quote_ref}")
        hint = core.cell_str(q(r, "Class suggestion"))
        if hint and parts.classes is not None:
            code = parts.classes.resolve(hint, desc)[0]
            if code:
                hint = core.ClassList.pick_text(code, parts.classes.keyword(code))
        sup_no, sup_note = sup["no"], ""
        if smaster and not sup_no:
            full = supplier.split("(")[0].strip()
            inner = supplier[supplier.find("(") + 1:supplier.rfind(")")] if "(" in supplier else ""
            hit, cands = smaster.best(*(n for n in (supplier, full, inner, sup["name"]) if n))
            if hit:
                sup_no = hit["no"]
                sup_note = f"supplier no. from the master list: {hit['name']} ({hit['country']})"
            elif cands:
                sup_note = "choose the supplier no.: " + " / ".join(
                    f"{c['no']} {c['name']} ({c['country']})" for c in cands[:4])
            else:
                sup_note = f"'{full}' is not in the supplier master list - enter the SAP supplier no."
        alts = " / ".join(a for a in core.cell_str(q(r, "Class alternatives")).split(" / ")
                          if a and not (code_of(hint) and code_of(hint) in a))
        notes = [] if core.cell_str(q(r, "Check")) in ("", "OK") else [core.cell_str(q(r, "Check"))]
        if list_eur is None and price is not None:
            notes.append(f"no exchange rate for {cur} - enter the EUR price")
        if sup_note:
            notes.append(sup_note)
        de_sug = ""
        if translator is not None and desc and not german_only:
            t = translator.translate(desc)
            if t.text and not t.unknown and t.source != "glossary+partial":
                de_sug = t.text
            elif t.text:                    # half-English German is worse than none - leave it to a person
                notes.append("German text needed - not in the glossary: " + ", ".join(t.unknown or ["?"]))
        rows.append({
            "de_suggested": de_sug,
            "supplier": supplier.split("(")[0].strip(), "quote": quote_ref, "item": core.cell_str(q(r, "Item")),
            "mfr_part_no": sup_part,
            "desc_en": "" if german_only else desc,
            "desc_de": desc if german_only else de_sug,
            "base_uom": unit, "price": list_eur,
            "class_hint": hint,
            "class_other": alts,
            "moq": _fmt_qty(q(r, "MOQ")),
            "manufacturer_no": sup_no,
            "planned_deliv_time": _fmt_qty(q(r, "Delivery days")),
            "country_origin": (core.cell_str(q(r, "Country of origin")) or sup["country"]).upper(),
            "comm_code": core.cell_str(q(r, "HS code")),
            "remarks": "; ".join(notes),
            "id": f"{quotes_path.stem}#{r}",
            "manufacturer_name": sup["name"],
            "po_text_en": "",                 # built at creation: part no. + description (EN / DE)
            "quote_file": str(quotes_path), "quote_row": r,
            "source": core.cell_str(q(r, "Source file")),
            "src_desc": desc, "src_mfr_part": mfr_part, "src_qty": _fmt_qty(q(r, "Qty")),
            "_supplier_full": supplier,
        })
        qs.cell(r, qh["Transferred to Parts"]).value = f"To fill: {out_path.name}"

    if not rows:
        qwb.save(quotes_path)
        res.update(file=None, rows=0)
        log("No new ticked lines to export"
            + (f" ({res['skipped_in_sap']} already in SAP, {res['skipped_dup']} already in the Parts sheet)"
               if res["skipped_in_sap"] or res["skipped_dup"] else ""))
        return res
    write_fill_file(out_path, rows, parts, parts_path)
    qwb.save(quotes_path)
    suppliers.save()
    res.update(file=str(out_path), rows=len(rows))
    missing = sum(1 for d in rows for k in REQUIRED_FILL if d.get(k) in (None, ""))
    log(f"{len(rows)} line(s) written to {out_path.name} - {missing} cell(s) to fill"
        + (f" | {res['skipped_in_sap']} already in SAP" if res["skipped_in_sap"] else "")
        + (f" | {res['skipped_dup']} already in the Parts sheet" if res["skipped_dup"] else ""))
    return res


def write_fill_file(path: Path, rows: list[dict], parts: "core.Workbook", parts_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = FILL_SHEET
    n = len(rows)
    last = n + 1

    # ---- header
    for k, head, width, kind in FILL_COLUMNS:
        c = ws.cell(1, FCOL[k], head + (" *" if kind == "fill" else ""))
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=COL_HEAD[kind])
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(FCOL[k])].width = width
        if kind == "hidden":
            ws.column_dimensions[get_column_letter(FCOL[k])].hidden = True
    ws.row_dimensions[1].height = 48
    tips = {
        "status": "Written by the tool at import: IN PARTS = done, MISSING / CHECK = fill or correct, then import again.",
        "live": "Updates while you type: shows how many required cells are still empty in this row.",
        "desc_en": "Max. 40 characters. Shorten it if the cell turns orange (same for Description DE).",
        "price": "Net price per unit in EUR = unit price / price unit - discount, x exchange rate. Correct it if wrong.",
        "material_group": "SAP material group: pick from the dropdown - only 3601 to 3608 are allowed "
                          "(3601 Drive element, 3602 Machine element, 3603 Line element, 3604 Dense-element, "
                          "3605 Accessories, 3606 Electro-technology, 3607 Measur./control tech, 3608 Facility maint.).",
        "class_name": "Pick from the dropdown (you can type the keyword or the ECL_B_ code too). "
                      "Column 'Class hint' is only a guess from the description.",
        "moq": "Minimum order quantity. Enter 1 if the supplier has none.",
        "lines": "Lines the part is used for, separated by ; (e.g. DSM; ECP; FET) - or ONE name for several lines "
                 "(HIRATA, HIRATA MAG, TECHSENSE, TCM, MIRLE) - or N/A if nothing fits. Pick from the dropdown or "
                 "type. Allowed entries: sheet 'Use for list' (= Tool_lines.xlsx). Max. 30 characters.",
        "part_category": "New part or Consumable.",
        "manufacturer_no": "SAP supplier number: type it, or pick it from the dropdown (sheet 'Suppliers' = the "
                           "supplier master list; filter there by name). It is checked against the master list.",
        "planned_deliv_time": "Planned delivery time in days (calendar days).",
        "filled_by": "Your name - written to the Message column of the Parts sheet.",
        "desc_de": "Suggested by the tool (glossary / local AI). Correct it if needed, max. 40 characters.",
        "de_ok": "Y = the German text is right. (Editing the German text also counts as checked.) "
                 "Empty = it stays a suggestion and must be confirmed later in the parts Excel.",
    }
    for k, t in tips.items():
        ws.cell(1, FCOL[k]).comment = Comment(t, "SAP Spare Part Creator", width=280, height=90)

    # ---- rows
    for i, d in enumerate(rows, start=2):
        for k, _h, _w, kind in FILL_COLUMNS:
            c = ws.cell(i, FCOL[k])
            v = d.get(k)
            c.value = None if v in ("", None) else v
            c.border = THIN
            c.alignment = Alignment(vertical="top", wrap_text=k in ("desc_en", "desc_de", "class_hint", "remarks", "status"))
            if kind == "quote":
                c.fill = GREY
        ws.cell(i, FCOL["status"]).value = "OPEN"
        ws.cell(i, FCOL["manufacturer_no"]).number_format = "@"
        ws.cell(i, FCOL["material_group"]).number_format = "@"
        ws.cell(i, FCOL["price"]).number_format = "#,##0.00##"
        L = {k: get_column_letter(FCOL[k]) for k in FCOL}
        req = [f'{L[k]}{i}=""' for k in REQUIRED_FILL]
        ws.cell(i, FCOL["live"]).value = (
            f'=IF({L["supplier"]}{i}="","",IF(LEFT({L["status"]}{i},8)="{IMPORTED}","-",'
            f'IF((' + ")+(".join(req) + f')=0,IF(MAX(LEN({L["desc_en"]}{i}),LEN({L["desc_de"]}{i}))>40,"description > 40 chars","complete"),'
            f'(' + ")+(".join(req) + ')&" missing")))')

    # ---- yellow = empty required cell, orange = description too long (conditional, updates while typing)
    for k in REQUIRED_FILL:
        col = get_column_letter(FCOL[k])
        ws.conditional_formatting.add(f"{col}2:{col}{last}",
                                      FormulaRule(formula=[f'AND(${get_column_letter(FCOL["supplier"])}2<>"",'
                                                           f'LEN(TRIM({col}2))=0)'], fill=PatternFill("solid", bgColor="FFEB3B")))
    for k in ("desc_en", "desc_de"):
        dcol = get_column_letter(FCOL[k])
        ws.conditional_formatting.add(f"{dcol}2:{dcol}{last}",
                                      FormulaRule(formula=[f"LEN({dcol}2)>40"], fill=PatternFill("solid", bgColor="F4B183")))
    dcol, ocol, scol = (get_column_letter(FCOL[k]) for k in ("desc_de", "de_ok", "de_suggested"))
    ws.conditional_formatting.add(f"{dcol}2:{dcol}{last}", FormulaRule(
        formula=[f'AND({dcol}2<>"",{dcol}2={scol}2,UPPER({ocol}2)<>"Y")'], fill=PatternFill("solid", bgColor="FFFF99")))
    lcol = get_column_letter(FCOL["live"])
    ws.conditional_formatting.add(f"{lcol}2:{lcol}{last}",
                                  FormulaRule(formula=[f'{lcol}2="complete"'], fill=PatternFill("solid", bgColor="C6EFCE")))

    # ---- class list + dropdowns
    lst = wb.create_sheet("Class list")
    lst.append(["Pick list (keyword  |  class)", "Class", "Keyword"])
    entries = sorted(parts.classes.entries.items(), key=lambda e: e[1].upper()) if parts.classes else []
    for code, kw in entries:
        lst.append([core.ClassList.pick_text(code, kw), code, kw])
    for col, w in (("A", 60), ("B", 18), ("C", 45)):
        lst.column_dimensions[col].width = w
        lst[f"{col}1"].font = Font(bold=True)

    sm, _sn = core.load_supplier_master(parts.defaults, parts_path)
    if sm:
        ssh = wb.create_sheet("Suppliers")
        ssh.append(["Pick list (number | name | country city)", "Supplier no.", "Name", "Country", "City"])
        for rec in sorted(sm.rows, key=lambda x: x["name"]):
            ssh.append([core.SupplierMaster.label(rec), rec["no"], rec["name"], rec["country"], rec["city"]])
        for col_, w in (("A", 60), ("B", 12), ("C", 34), ("D", 8), ("E", 24)):
            ssh.column_dimensions[col_].width = w
        ssh.freeze_panes = "A2"
        ssh.auto_filter.ref = f"A1:E{len(sm.rows) + 1}"
        sc = get_column_letter(FCOL["manufacturer_no"])
        dv = DataValidation(type="list", formula1=f"=Suppliers!$A$2:$A${len(sm.rows) + 1}", allow_blank=True,
                            showErrorMessage=False)        # pick (search by typing) or type the number
        ws.add_data_validation(dv)
        dv.add(f"{sc}2:{sc}{max(last, 2) + 200}")
    tl, _note = core.load_tool_lines(parts.defaults, parts_path)
    if tl:
        tls = wb.create_sheet("Use for list")
        tls.append(["Use for (line or name)", "Meaning"])
        for k, v in sorted(tl.items()):
            tls.append([k, v])
        tls.column_dimensions["A"].width, tls.column_dimensions["B"].width = 24, 50
        tls["A1"].font = tls["B1"].font = Font(bold=True)
        uc = get_column_letter(FCOL["lines"])
        dv = DataValidation(type="list", formula1=f"='Use for list'!$A$2:$A${len(tl) + 1}", allow_blank=True,
                            showErrorMessage=False)        # pick one, or type several: DSM; ECP; FET
        ws.add_data_validation(dv)
        dv.add(f"{uc}2:{uc}{max(last, 2) + 200}")

    def col_rng(k):
        c = get_column_letter(FCOL[k])
        return f"{c}2:{c}{max(last, 2) + 200}"
    if entries:
        dv = DataValidation(type="list", formula1=f"='Class list'!$A$2:$A${len(entries) + 1}", allow_blank=True,
                            showErrorMessage=True, errorStyle="warning", errorTitle="Class",
                            error="This is not in the class list. The import will refuse it unless it is a valid code.")
        ws.add_data_validation(dv)
        dv.add(col_rng("class_name"))
    dv = DataValidation(type="list", formula1='"Y"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(col_rng("de_ok"))
    dv = DataValidation(type="list", formula1='"' + ",".join(PART_CATEGORIES) + '"', allow_blank=True,
                        showErrorMessage=True, errorTitle="Part category", error="New part or Consumable")
    ws.add_data_validation(dv)
    dv.add(col_rng("part_category"))
    groups = core.allowed_material_groups(parts.defaults)
    mgs = wb.create_sheet("Material groups")
    mgs.append(["Pick list", "Material group", "Meaning"])
    for k, v in groups.items():
        mgs.append([core.material_group_pick(k), k, v])
    mgs.column_dimensions["A"].width, mgs.column_dimensions["C"].width = 36, 34
    dv = DataValidation(type="list", formula1=f"='Material groups'!$A$2:$A${len(groups) + 1}", allow_blank=True,
                        showErrorMessage=True, errorStyle="warning", errorTitle="Material group",
                        error="Maintenance spare parts use only " + ", ".join(groups) + ".",
                        showInputMessage=True, promptTitle="Material group",
                        prompt="\n".join(f"{k} {v}" for k, v in groups.items())[:255])
    ws.add_data_validation(dv)
    dv.add(col_rng("material_group"))
    for k in ("moq", "reorder_point", "planned_deliv_time", "price"):
        dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                            showErrorMessage=True, errorTitle=FHEAD[k], error="Enter a number (0 or more)")
        ws.add_data_validation(dv)
        dv.add(col_rng(k))
    cc = get_column_letter(FCOL["country_origin"])
    dv = DataValidation(type="textLength", operator="equal", formula1="2", allow_blank=True, showErrorMessage=True,
                        errorTitle="Country", error="2-letter country code, e.g. DE, JP, CN")
    ws.add_data_validation(dv)
    dv.add(col_rng("country_origin"))

    ws.freeze_panes = ws.cell(2, FCOL["desc_en"])
    ws.auto_filter.ref = f"A1:{get_column_letter(FCOL['remarks'])}{last}"

    # ---- instructions + info
    how = wb.create_sheet("How to fill", 0)
    text = [
        ("How to fill this file", True),
        ("", False),
        ("1. Fill every YELLOW cell (orange headers with *). Column 'Still missing' counts what is left in a row.", False),
        ("2. Grey columns come from the supplier quote. Correct them only if they are wrong.", False),
        ("3. Class: pick it from the dropdown. 'Class hint' is only a guess from the description.", False),
        ("4. Description EN: max. 40 characters - the cell turns orange if it is too long.", False),
        ("   Use for: line abbreviations separated by ; (e.g. DSM; ECP) or a group name (e.g. Manual Basket Loader), "
         "or one name for several lines (HIRATA, HIRATA MAG, TECHSENSE, TCM, MIRLE), or N/A if nothing fits "
         "(N/A only alone). Max. 30 characters.", False),
        ("   Description DE is a suggestion by the tool (light yellow): correct it if needed and put Y in "
         "'German OK?'.", False),
        ("5. Write your name in 'Filled by'. Do not change the hidden ID column, and do not delete the "
         "'Status' column.", False),
        ("6. Save the file and give it back (or drop it into the SAP Spare Part Creator window, tab A).", False),
        ("", False),
        ("At import the tool checks every row. Complete rows go to the SAP input file; the others get the reason "
         "in 'Status' (red). Fix them and import the same file again - rows already imported are skipped.", False),
        ("You can split the work: several people can each fill a copy - every row is imported only once.", False),
        ("", False),
        (f"Created {dt.datetime.now():%d.%m.%Y %H:%M} for {parts_path.name} - {len(rows)} part(s).", False),
    ]
    for t, bold in text:
        how.append([t])
        if bold:
            how.cell(how.max_row, 1).font = Font(bold=True, size=14)
    how.column_dimensions["A"].width = 120
    info = wb.create_sheet("Info")
    for kv in (("parts_file", str(parts_path)), ("created", dt.datetime.now().isoformat(timespec="seconds")),
               ("format", "to_fill v1")):
        info.append(list(kv))
    info.sheet_state = "hidden"
    wb.active = wb.sheetnames.index(FILL_SHEET)
    wb.save(path)


# ============================================================================= step 2: import
def _read_fill_row(ws, hmap: dict, r: int) -> dict:
    return {k: core.cell_str(ws.cell(r, c).value) for k, c in hmap.items()}


def check_fill_row(d: dict, classes, tool_lines=None, use_for_max: int = 0, smaster=None,
                   supplier_strict: bool = True, material_groups=None) -> tuple[list[str], list[str], dict]:
    """-> (missing fields, problems, parts-row values)."""
    missing = [FHEAD[k].split(" (")[0] for k in REQUIRED_FILL if not d.get(k)]
    pr = {
        "create": "Y", "desc_en": d.get("desc_en", ""), "desc_de": d.get("desc_de", ""),
        "base_uom": (UNIT_MAP.get(d.get("base_uom", "").upper(), d.get("base_uom", "").upper())),
        "material_group": d.get("material_group", ""), "class_name": d.get("class_name", ""),
        "manufacturer_name": d.get("manufacturer_name", ""), "mfr_part_no": d.get("mfr_part_no", ""),
        "manufacturer_no": d.get("manufacturer_no", ""), "country_origin": d.get("country_origin", "").upper(),
        "military": "N", "po_text_en": d.get("po_text_en", ""), "reorder_point": d.get("reorder_point", ""),
        "comm_code": re.sub(r"\D", "", d.get("comm_code", "")),
        "consignment": "N", "planned_deliv_time": d.get("planned_deliv_time", ""),
        "part_category": d.get("part_category", ""), "price": d.get("price", ""), "moq": d.get("moq", ""),
        "lines": "; ".join(x for x in (d.get("machine", ""), d.get("lines", "")) if x.strip()),  # old files: Machine column too
    }
    if not pr["base_uom"]:
        missing.append("Unit")
    if not pr["mfr_part_no"]:
        missing.append("Supplier part no.")
    pr["_tool_lines"] = tool_lines
    pr["_use_for_max"] = use_for_max
    pr["_use_for_required"] = False                # empty Use for is reported as MISSING (required column)
    pr["_supplier_master"], pr["_supplier_strict"] = smaster, supplier_strict
    pr["_material_groups"] = material_groups
    errs = core.validate_row(pr, classes)          # also turns the class pick text into the clean code
    pr.pop("_tool_lines", None)
    for k in ("_use_for_max", "_supplier_master", "_supplier_strict", "_material_groups", "_use_for_required"):
        pr.pop(k, None)
    problems = [e.replace("desc_de", "Description DE").replace("desc_en", "Description EN") + (" - shorten it" if "longer than 40" in e else "")
                for e in errs if not e.endswith("is empty")]
    return missing, problems, pr


def import_filled(fill_paths: list[Path], parts_path: Path, suppliers_path: Path | None = None, log=print) -> dict:
    """Filled To-fill file(s) -> Parts sheet (complete + valid rows only)."""
    fill_paths = [Path(p) for p in fill_paths]
    _check_closed(parts_path, *fill_paths)
    parts = core.Workbook(parts_path)
    tool_lines, note = core.load_tool_lines(parts.defaults, parts_path)
    log(note[0].upper() + note[1:])
    smaster, snote = core.load_supplier_master(parts.defaults, parts_path)
    log(snote[0].upper() + snote[1:])
    supplier_strict = core.yes(parts.defaults.get("supplier_master_strict", "Y"))
    try:
        use_for_max = int(float(parts.defaults.get("use_for_max_length") or 0))
    except ValueError:
        use_for_max = 0
    suppliers = SupplierList(_supplier_file(parts, parts_path, suppliers_path))
    in_parts = {(core.norm(r["mfr_part_no"]), core.norm(r["manufacturer_no"])): rnum
                for rnum, r in parts.rows() if r["mfr_part_no"]}
    moq_col = None
    row_no = _next_free_row(parts)
    res = {"imported": 0, "incomplete": 0, "invalid": 0, "already": 0, "rows": [], "files": [],
           "learned_suppliers": [], "open_rows": []}
    quote_marks: dict[str, list[tuple[int, str]]] = {}

    books = []
    for fp in fill_paths:
        wb = openpyxl.load_workbook(fp)
        if FILL_SHEET not in wb.sheetnames:
            log(f"{fp.name}: no sheet '{FILL_SHEET}' - not a To-fill file, skipped")
            continue
        ws = wb[FILL_SHEET]
        head = {core.norm(core.cell_str(c.value).rstrip("*").strip()): c.column for c in ws[1] if c.value}
        hmap = {k: head[core.norm(h)] for k, h in FHEAD.items() if core.norm(h) in head}
        for k, h in FHEAD.items():                     # older To-fill files: header examples may differ
            if k not in hmap:
                stem = core.norm(core._head_stem(h))
                hit = next((c for hh, c in head.items() if core.norm(core._head_stem(hh)) == stem), None)
                if hit:
                    hmap[k] = hit
        if "price" not in hmap:                        # To-fill files before 4.22: '... (list price)'
            old_p = next((c for hh, c in head.items() if hh.startswith("moving price eur")), None)
            if old_p:
                hmap["price"] = old_p
        old_m = next((c for hh, c in head.items() if hh.startswith("machine (use for)")), None)
        if old_m and "machine" not in hmap:
            hmap["machine"] = old_m                    # To-fill files before 4.22
        for need in ("status", "id", "mfr_part_no"):
            if need not in hmap:
                raise SystemExit(f"{fp.name}: column '{FHEAD[need]}' is missing - was it deleted?")
        books.append((fp, wb, ws, hmap))

    # supplier number typed once (any row, any file) -> used for all rows of that supplier
    typed: dict[str, set[str]] = {}
    for _fp, _wb, ws, hmap in books:
        if "manufacturer_no" not in hmap or "supplier" not in hmap:
            continue
        for r in range(2, ws.max_row + 1):
            sup_ = core.cell_str(ws.cell(r, hmap["supplier"]).value)
            no_ = core.supplier_number_in(core.cell_str(ws.cell(r, hmap["manufacturer_no"]).value))
            if sup_ and no_:
                typed.setdefault(sup_.lower(), set()).add(no_)
    conflicts = {k: v for k, v in typed.items() if len(v) > 1}

    def known_supplier_no(short: str) -> str:
        listed = suppliers.rows.get(_supplier_full({"supplier": short}, suppliers), {}).get("no", "")
        if listed:
            return listed
        nos = typed.get(short.lower(), set())
        return next(iter(nos)) if len(nos) == 1 else ""

    for fp, wb, ws, hmap in books:
        stats = {"imported": 0, "open": 0, "skipped": 0}
        for r in range(2, ws.max_row + 1):
            d = _read_fill_row(ws, hmap, r)
            if not d.get("id") and not d.get("mfr_part_no"):
                continue
            status_cell = ws.cell(r, hmap["status"])
            if (not d.get("manufacturer_no") and d.get("supplier") and "manufacturer_no" in hmap
                    and not d.get("status", "").upper().startswith(IMPORTED)):
                no_ = known_supplier_no(d["supplier"])
                if no_:
                    d["manufacturer_no"] = no_
                    ws.cell(r, hmap["manufacturer_no"]).value = no_
            if d.get("status", "").upper().startswith(IMPORTED):
                stats["skipped"] += 1
                continue
            missing, problems, pr = check_fill_row(d, parts.classes, tool_lines, use_for_max,
                                                   smaster, supplier_strict, core.allowed_material_groups(parts.defaults))
            if d.get("supplier", "").lower() in conflicts:
                problems.append(f"different SAP supplier numbers for {d['supplier']} in the file(s): "
                                + ", ".join(sorted(conflicts[d['supplier'].lower()])) + " - use one")
            key = (core.norm(pr["mfr_part_no"]), core.norm(pr["manufacturer_no"]))
            label = f"{d.get('supplier', '')} {pr['mfr_part_no']}".strip()
            if not missing and not problems and key in in_parts:
                status_cell.value = f"{IMPORTED} row {in_parts[key]} (imported before)"
                status_cell.fill = GREEN
                res["already"] += 1
                stats["skipped"] += 1
                continue
            if missing or problems:
                text = []
                if missing:
                    text.append("MISSING: " + ", ".join(missing))
                if problems:
                    text.append("CHECK: " + "; ".join(problems))
                status_cell.value = " | ".join(text)
                status_cell.fill = YELLOW if not problems else RED
                res["incomplete" if not problems else "invalid"] += 1
                res["open_rows"].append(f"{fp.name} row {r} ({label}): {status_cell.value}")
                stats["open"] += 1
                continue
            # ---- complete and valid -> Parts sheet
            for k, v in pr.items():
                if k in ("moq", "machine", "lines") or k not in parts.col:
                    continue
                if v not in ("", None):
                    cell = parts.ws.cell(row_no, parts.col[k])
                    cell.value = _cell_value(k, v)
            if pr["lines"]:
                parts.ws.cell(row_no, parts.ensure_optional("lines")).value = pr["lines"]
                if "lines" in hmap and pr["lines"] != d.get("lines"):
                    ws.cell(r, hmap["lines"]).value = pr["lines"]   # show the corrected spelling
            if pr["moq"]:
                moq_col = moq_col or parts.ensure_optional("moq")
                parts.ws.cell(row_no, moq_col).value = _cell_value("moq", pr["moq"])
            src_ref = " ".join(x for x in (d.get("supplier", ""), d.get("quote", "")) if x)
            src_ref = (f"Quote {src_ref}" + (f", item {d['item']}" if d.get("item") else "")
                       + (f" ({d['source']})" if d.get("source") else "")) if src_ref else ""
            for k, v in (("src_desc", d.get("src_desc")), ("src_mfr_part", d.get("src_mfr_part")),
                         ("src_qty", d.get("src_qty")), ("mnt_engineer", d.get("filled_by")), ("src_ref", src_ref)):
                if v:                                  # for the master spare part list
                    qn = _num(v) if k == "src_qty" else None
                    parts.ws.cell(row_no, parts.ensure_optional(k)).value = (
                        v if qn is None else int(qn) if float(qn).is_integer() else qn)
            who = d.get("filled_by") or "?"
            msg = (f"From quote {d.get('supplier', '')} {d.get('quote', '')}, item {d.get('item', '')}"
                   f" ({d.get('source', '')}). Filled by {who} in {fp.name} row {r}."
                   + (f" Remarks: {d['remarks']}" if d.get("remarks") else ""))
            parts.write(row_no, out_status=None, out_message=msg[:500])
            if (pr["desc_de"] and pr["desc_de"] == d.get("de_suggested") and not core.yes(d.get("de_ok"))):
                parts.mark_de_suggestion(row_no, pr["desc_de"], "To-fill file", "not yet confirmed in the To-fill file")
                res["de_pending"] = res.get("de_pending", 0) + 1
            uf = core.use_for_text({**pr, "_tool_lines": tool_lines})
            status_cell.value = (f"{IMPORTED} row {row_no} ({dt.date.today():%d.%m.%Y})"
                                 + (f" | SAP 'Use for': {uf} ({len(uf)} characters)" if uf else "")
                                 + (f" | {pr.get('_machine_note')}" if pr.get("_machine_note") else "")
                                 + (f" | {pr.get('_supplier_note')}" if pr.get("_supplier_note") else ""))
            status_cell.fill = GREEN
            supplier_full = _supplier_full(d, suppliers)
            if suppliers.learn(supplier_full, pr["manufacturer_no"], pr["country_origin"]):
                res["learned_suppliers"].append(f"{supplier_full} = {pr['manufacturer_no']}")
            if d.get("quote_file"):
                quote_marks.setdefault(d["quote_file"], []).append((int(_num(d.get("quote_row")) or 0),
                                                                     f"Parts row {row_no}"))
            in_parts[key] = row_no
            res["rows"].append(row_no)
            res["imported"] += 1
            stats["imported"] += 1
            row_no += 1
        wb.save(fp)
        res["files"].append(fp.name)
        log(f"{fp.name}: {stats['imported']} row(s) imported, {stats['open']} still open"
            + (f", {stats['skipped']} imported earlier" if stats["skipped"] else ""))

    if res["imported"]:
        parts.wb.save(parts_path)
    suppliers.save()
    for qf, marks in quote_marks.items():                  # best effort: show it in the quote extraction too
        try:
            qwb = openpyxl.load_workbook(qf)
            qs = qwb["Lines"]
            col = next(c.column for c in qs[1] if c.value == "Transferred to Parts")
            for qr, text in marks:
                if qr >= 2:
                    qs.cell(qr, col).value = text
            qwb.save(qf)
        except Exception:
            pass
    log(f"Total: {res['imported']} row(s) written to {parts_path.name}"
        + (f" (rows {_ranges(res['rows'])})" if res["rows"] else "")
        + f" | {res['incomplete']} incomplete | {res['invalid']} with errors"
        + (f" | {res['already']} already in Parts" if res["already"] else ""))
    if res["learned_suppliers"]:
        log("New in Suppliers.xlsx: " + ", ".join(sorted(set(res["learned_suppliers"]))))
    return res


def _supplier_full(d: dict, suppliers: SupplierList) -> str:
    """Name as used in Suppliers.xlsx (the quote shows 'SCHMID (Gebr. Schmid GmbH)', the To-fill file 'SCHMID')."""
    short = d.get("supplier", "")
    for name in suppliers.rows:
        if name.split("(")[0].strip().lower() == short.lower():
            return name
    return short


def _cell_value(key: str, v: str):
    if key in ("reorder_point", "planned_deliv_time", "price", "moq"):
        try:
            f = core.to_float(v)
            return int(f) if f is not None and f.is_integer() else f
        except ValueError:
            return v
    if key == "material_group" and v.isdigit():
        return int(v)
    return v


def _ranges(nums: list[int]) -> str:
    out, start, prev = [], None, None
    for n in sorted(nums):
        if start is None:
            start = prev = n
        elif n == prev + 1:
            prev = n
        else:
            out.append(f"{start}-{prev}" if start != prev else str(start))
            start = prev = n
    if start is not None:
        out.append(f"{start}-{prev}" if start != prev else str(start))
    return ", ".join(out)


if __name__ == "__main__":
    args = [Path(a) for a in sys.argv[1:]]
    if not args:
        sys.exit("usage: python quote_transfer.py Quotes_extracted.xlsx | To_fill_....xlsx [...] [SP_input_template.xlsx]")
    parts_file = next((a for a in args if not is_fill_file(a) and not is_quotes_file(a)), HERE / "SP_input_template.xlsx")
    fills = [a for a in args if is_fill_file(a)]
    quotes = [a for a in args if is_quotes_file(a)]
    try:
        for qp in quotes:
            export_to_fill(qp, parts_file)
        if fills:
            import_filled(fills, parts_file)
    except SystemExit as exc:
        print(exc)
        sys.exit(1)
