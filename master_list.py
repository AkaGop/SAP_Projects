"""
Master spare part list - every SAP number the tool creates is added as one row.

Two ways, both can run at the same time (each one is switched on in the Defaults sheet):

  Option 1  master_list_file            the tool appends the row directly to the master Excel
                                        (sheet 'Spare Parts List'). If the file is open/locked, the row
                                        waits in master_list_pending.json and is added on the next run.
  Option 2  master_list_entries_folder  the tool writes one small .json file per new part into a
                                        SharePoint folder; a Power Automate flow adds it as a row to the
                                        master Excel table (safe when many people work at the same time).

Which tool value goes into which column is read from the sheet 'Columns (tool)' of the master Excel,
so columns can be renamed, moved or added without a new tool version. Without that sheet the
built-in layout below (columns A-X) is used.
"""
from __future__ import annotations

import datetime as dt
import getpass
import json
import logging
import os
import re
from copy import copy
from pathlib import Path

import openpyxl

log = logging.getLogger("sap_sp")

# header in the master list -> tool value. Empty value = column is filled by people (tool leaves it empty).
DEFAULT_LAYOUT = [
    ("Item no.", "item_no"),
    ("Supplier product description", "supplier_desc"),
    ("Supplier spare part number", "supplier_part_no"),
    ("Spare part manufacturer", "manufacturer"),
    ("Manufacturer spare part number", "manufacturer_part_no"),
    ("Standard designation", ""),
    ("Quantity", "quantity"),
    ("Unit", "unit"),
    ("MOQ", "moq"),
    ("Spare part price", "price"),
    ("Currency", "currency"),
    ("Lead time", "lead_time"),
    ("Suggested minimum stock", "min_stock"),
    ("Type (spare part/Consumable)", "type"),
    ("Special storage conditions", ""),
    ("AT&S SAP number", "sap_no"),
    ("SAP Master data created by", "created_by"),
    ("Date", "date"),
    ("Spare part supplier", "supplier"),
    ("Country of Origin", "country"),
    ("Machine manufacturer", "machine_manufacturer"),
    ("MNT Engineer", "mnt_engineer"),
    ("Comments", ""),
    ("Transfer SAP spare part list", ""),
]
# every value the tool can deliver (shown in the sheet 'Columns (tool)' as help)
VALUES = {
    "item_no": "running number (or the formula of the row above)",
    "supplier_desc": "description as quoted by the supplier (else Description EN)",
    "supplier_part_no": "supplier part number (Mfr Part Number column of the parts Excel)",
    "manufacturer": "manufacturer name (parts Excel 'Manufacturer name')",
    "manufacturer_part_no": "manufacturer part no. from the quote, only if different from the supplier part no.",
    "quantity": "quantity from the quote / spare part list",
    "unit": "base unit (PCS ...)",
    "moq": "MOQ",
    "price": "moving price in EUR (as entered in SAP)",
    "currency": "always EUR",
    "lead_time": "planned delivery time (days)",
    "min_stock": "reorder point",
    "type": "'Spare part' (New part) or 'Consumable'",
    "sap_no": "new AT&S SAP number",
    "created_by": "SAP user ID of the person who ran the tool",
    "date": "creation date",
    "supplier": "supplier name from the supplier master list (by SAP supplier no.)",
    "country": "country of origin",
    "machine_manufacturer": "from 'Use for': HIRATA -> Hirata, TECHSENSE -> Techsense, TCM, MIRLE (Defaults: machine_manufacturer_names)",
    "mnt_engineer": "'Filled by' from the To-fill file, else the Windows user",
    "desc_en": "Description EN", "desc_de": "Description DE",
    "supplier_no": "SAP supplier number", "material_group": "material group", "class": "class (ECL_B_...)",
    "use_for": "Use for text as written to SAP", "system": "SAP system (P50 / C48)",
    "tool_version": "tool version", "source": "quote / spare part list the part came from",
}
NUMERIC = {"quantity", "moq", "price", "lead_time", "min_stock"}
PENDING_FILE = "master_list_pending.json"


def _key(s) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def _num(v):
    s = str(v if v is not None else "").strip().replace(" ", "")
    if not s:
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    else:
        s = s.replace(",", ".")
    try:
        f = float(s)
    except ValueError:
        return None
    return int(f) if f.is_integer() else round(f, 4)


def manufacturer_from_use_for(machine: str, lines: str, setting: str) -> str:
    """'HIRATA MAG' / lines 'HIRATA; DSM' -> 'Hirata'. Mapping from Defaults 'machine_manufacturer_names'."""
    pairs = []
    for part in (setting or "").split(";"):
        if "=" in part:
            k, v = part.split("=", 1)
            if k.strip():
                pairs.append((k.strip().upper(), v.strip()))
    pairs.sort(key=lambda p: -len(p[0]))                     # 'HIRATA MAG' before 'HIRATA'
    found = []
    for item in [machine or ""] + re.split(r"[;,/\n]+", lines or ""):
        item = item.strip().upper()
        for k, v in pairs:
            if item == k or item.startswith(k + " "):
                if v not in found:
                    found.append(v)
                break
    return ", ".join(found)


def build_entry(r: dict, matnr: str, ctx: dict) -> dict:
    """All values the tool can deliver for one created part."""
    d = ctx.get("defaults", {})
    smaster = ctx.get("smaster")
    sup = smaster.get(r.get("manufacturer_no", "")) if smaster else None
    sup_part = r.get("mfr_part_no", "")
    mfr_part = r.get("src_mfr_part", "")
    cat = (r.get("part_category") or "").strip().lower()
    entry = {
        "item_no": None,
        "supplier_desc": r.get("src_desc") or r.get("desc_en", ""),
        "supplier_part_no": sup_part,
        "manufacturer": r.get("manufacturer_name", ""),
        "manufacturer_part_no": mfr_part if mfr_part and _key(mfr_part) != _key(sup_part) else "",
        "quantity": _num(r.get("src_qty")),
        "unit": r.get("base_uom", ""),
        "moq": _num(r.get("moq")),
        "price": _num(r.get("price")),
        "currency": "EUR",
        "lead_time": _num(r.get("planned_deliv_time")),
        "min_stock": _num(r.get("reorder_point")),
        "type": "Consumable" if cat.startswith("cons") else "Spare part",
        "sap_no": str(matnr),
        "created_by": ctx.get("sap_user", ""),
        "date": ctx.get("today") or dt.date.today(),
        "supplier": sup["name"] if sup else "",
        "country": (r.get("country_origin") or "").upper(),
        "machine_manufacturer": manufacturer_from_use_for(
            r.get("machine", ""), r.get("lines", ""),
            d.get("machine_manufacturer_names") or "HIRATA MAG=Hirata;HIRATA=Hirata;TECHSENSE=Techsense;TCM=TCM;MIRLE=Mirle"),
        "mnt_engineer": r.get("mnt_engineer") or ctx.get("windows_user", ""),
        "desc_en": r.get("desc_en", ""), "desc_de": r.get("desc_de", ""),
        "supplier_no": r.get("manufacturer_no", ""), "material_group": r.get("material_group", ""),
        "class": r.get("class_name", ""), "use_for": ctx.get("use_for", ""),
        "system": ctx.get("system", ""), "tool_version": ctx.get("version", ""),
        "source": r.get("src_ref", ""),
    }
    return entry


def entry_to_json(entry: dict) -> dict:
    out = {}
    for k, v in entry.items():
        if isinstance(v, (dt.date, dt.datetime)):
            out[k] = v.strftime("%Y-%m-%d")
            out[k + "_text"] = v.strftime("%d.%m.%Y")
        elif k in NUMERIC or k == "item_no":
            out[k] = v
        else:
            out[k] = "" if v is None else str(v)
    return out


def entry_from_json(j: dict) -> dict:
    e = dict(j)
    for k in list(e):
        if k.endswith("_text"):
            e.pop(k)
    if isinstance(e.get("date"), str) and e["date"]:
        try:
            e["date"] = dt.datetime.strptime(e["date"], "%Y-%m-%d").date()
        except ValueError:
            pass
    return e


# ============================================================ Option 1: append to the master Excel
def _layout(wb) -> list[tuple[str, str]]:
    name = next((n for n in wb.sheetnames if _key(n) in ("columnstool", "columns")), None)
    if not name:
        return DEFAULT_LAYOUT
    layout = []
    for row in wb[name].iter_rows(min_row=2, values_only=True):
        if row and row[0]:
            layout.append((str(row[0]).strip(), _key(row[1]) and str(row[1]).strip().lower() or ""))
    return layout or DEFAULT_LAYOUT


def _find_sheet(wb, wanted: str):
    for n in wb.sheetnames:
        if _key(n) == _key(wanted):
            return wb[n]
    for n in wb.sheetnames:
        if "sparepart" in _key(n) and "list" in _key(n):
            return wb[n]
    raise ValueError(f"sheet '{wanted}' not found (sheets: {', '.join(wb.sheetnames)})")


def _header_row(ws, layout) -> tuple[int, dict]:
    wanted = {_key(h): k for h, k in layout}
    best = (0, {})
    for r in range(1, min(ws.max_row, 20) + 1):
        cols = {}
        for c in range(1, ws.max_column + 1):
            hk = _key(ws.cell(r, c).value)
            if hk in wanted:
                cols[c] = wanted[hk]
        if len(cols) > len(best[1]):
            best = (r, cols)
    if len(best[1]) < 3:
        raise ValueError("header row not found - the column names do not match the sheet 'Columns (tool)'")
    return best


def append_to_excel(path: Path, sheet: str, entry: dict) -> str:
    """Appends one row. Returns a short result text. Raises PermissionError when the file is locked."""
    with open(path, "r+b"):                                   # locked (open in Excel)? -> PermissionError
        pass
    wb = openpyxl.load_workbook(path)
    layout = _layout(wb)
    ws = _find_sheet(wb, sheet)
    hrow, cols = _header_row(ws, layout)
    by_key = {k: c for c, k in cols.items() if k}
    sap_col = by_key.get("sap_no")
    data_cols = [c for c, k in cols.items() if k not in ("item_no",)]
    last = hrow
    for r in range(hrow + 1, ws.max_row + 1):
        if sap_col and str(ws.cell(r, sap_col).value or "").strip() == str(entry["sap_no"]):
            return f"already in the master list (row {r})"
        if any(ws.cell(r, c).value not in (None, "") for c in data_cols):
            last = r
    new = last + 1
    prev = last if last > hrow else None
    for c, k in cols.items():
        cell = ws.cell(new, c)
        if prev:
            src = ws.cell(prev, c)
            cell.font, cell.border, cell.fill = copy(src.font), copy(src.border), copy(src.fill)
            cell.alignment, cell.number_format = copy(src.alignment), src.number_format
        if not k:
            continue
        v = entry.get(k)
        if k == "item_no" and isinstance(cell.value, str) and cell.value.startswith("="):
            continue                                          # table formula already there (e.g. =ROW()-1)
        if k == "item_no":
            above = ws.cell(prev, c).value if prev else None
            if isinstance(above, str) and above.startswith("="):
                v = above                                    # same formula as the row above
            else:
                nums = [ws.cell(r, c).value for r in range(hrow + 1, new)]
                nums = [n for n in nums if isinstance(n, (int, float))]
                v = int(max(nums)) + 1 if nums else 1
        if v in (None, ""):
            continue
        cell.value = v
        if k == "date":
            cell.number_format = "DD.MM.YYYY"
    for t in ws.tables.values():                              # keep an Excel table growing with the rows
        a, b = t.ref.split(":")
        start_row = int(re.sub(r"\D", "", a))
        end_col = re.sub(r"\d", "", b)
        end_row = int(re.sub(r"\D", "", b))
        if start_row == hrow and end_row < new:
            t.ref = f"{a}:{end_col}{new}"
            if t.autoFilter is not None:
                t.autoFilter.ref = t.ref
    wb.save(path)
    return f"added to the master list (row {new})"


# ============================================================ Option 2: one file per part for Power Automate
def write_entry_file(folder: Path, entry: dict) -> str:
    folder.mkdir(parents=True, exist_ok=True)
    user = re.sub(r"[^A-Za-z0-9]", "", str(entry.get("created_by") or "user")) or "user"
    name = f"{entry['sap_no']}_{user}_{dt.datetime.now():%Y%m%d_%H%M%S}.json"
    tmp = folder / (name + ".tmp")
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(entry_to_json(entry), fh, ensure_ascii=False, indent=1)
    os.replace(tmp, folder / name)
    return f"entry file {name} written for Power Automate"


# ============================================================ glue used by the creator
class MasterList:
    def __init__(self, defaults: dict, excel_path: Path, find_file=None, version: str = ""):
        self.d = defaults
        self.version = version
        self.excel_path = Path(excel_path)
        f = (defaults.get("master_list_file") or "").strip()
        self.file = None
        if f:
            p = Path(f)
            self.file = p if p.is_absolute() else self.excel_path.parent / p
        e = (defaults.get("master_list_entries_folder") or "").strip()
        self.folder = None
        if e:
            p = Path(e)
            self.folder = p if p.is_absolute() else self.excel_path.parent / p
        self.sheet = (defaults.get("master_list_sheet") or "Spare Parts List").strip()
        self.systems = [s.strip().upper() for s in re.split(r"[;, ]+", defaults.get("master_list_systems") or "P50") if s.strip()]
        self.pending_path = self.excel_path.parent / PENDING_FILE
        try:
            self.windows_user = getpass.getuser()
        except Exception:
            self.windows_user = ""

    @property
    def active(self) -> bool:
        return bool(self.file or self.folder)

    def describe(self) -> str:
        if not self.active:
            return "master list: off (Defaults 'master_list_file' / 'master_list_entries_folder' empty)"
        bits = []
        if self.file:
            bits.append(f"Option 1 -> {self.file.name}" + ("" if self.file.exists() else " (FILE NOT FOUND)"))
        if self.folder:
            bits.append(f"Option 2 -> folder {self.folder}" + ("" if self.folder.exists() else " (will be created)"))
        return f"master list: {' + '.join(bits)}, only for system(s) {', '.join(self.systems)}"

    def system_allowed(self, system: str) -> bool:
        return (system or "").upper() in self.systems

    # pending rows (Option 1, file was locked)
    def _load_pending(self) -> list[dict]:
        try:
            return json.loads(self.pending_path.read_text(encoding="utf-8"))
        except Exception:
            return []

    def _save_pending(self, items: list[dict]):
        if items:
            self.pending_path.write_text(json.dumps(items, ensure_ascii=False, indent=1), encoding="utf-8")
        elif self.pending_path.exists():
            self.pending_path.unlink()

    def flush_pending(self) -> list[str]:
        items = self._load_pending()
        if not items or not self.file:
            return []
        notes, left = [], []
        for it in items:
            try:
                res = append_to_excel(self.file, self.sheet, entry_from_json(it))
                notes.append(f"{it.get('sap_no')}: {res} (was waiting)")
            except PermissionError:
                left.append(it)
            except Exception as exc:
                left.append(it)
                log.warning("   master list: %s still waiting - %s", it.get("sap_no"), exc)
        self._save_pending(left)
        for n in notes:
            log.info("   master list: %s", n)
        if left:
            log.warning("   master list: %d row(s) still waiting - %s is open in Excel or locked", len(left),
                        self.file.name)
        return notes

    def add(self, r: dict, matnr: str, sap_user: str, system: str, use_for: str) -> list[str]:
        """Called right after a part was created. Never raises - returns notes for the Message column."""
        if not self.active:
            return []
        if not self.system_allowed(system):
            return [f"master list: not written (system {system or '?'} is not in master_list_systems)"]
        entry = build_entry(r, matnr, {"defaults": self.d, "smaster": self.smaster, "sap_user": sap_user,
                                       "system": system, "use_for": use_for, "version": self.version,
                                       "windows_user": self.windows_user})
        notes = []
        if self.file:
            try:
                notes.append("master list: " + append_to_excel(self.file, self.sheet, entry))
            except PermissionError:
                items = self._load_pending()
                items.append(entry_to_json(entry))
                self._save_pending(items)
                notes.append(f"master list: {self.file.name} is open/locked - row is waiting and will be added "
                             f"on the next run")
            except Exception as exc:
                items = self._load_pending()
                items.append(entry_to_json(entry))
                self._save_pending(items)
                notes.append(f"master list: could not write ({exc}) - row is waiting")
        if self.folder:
            try:
                notes.append("master list: " + write_entry_file(self.folder, entry))
            except Exception as exc:
                notes.append(f"master list: entry file not written ({exc})")
        for n in notes:
            log.info("   %s", n)
        return notes

    smaster = None
