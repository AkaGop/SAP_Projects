"""
SAP Spare Part Creator (MM01) - HTB3 / Plant 0230            version 4.18
=======================================================================

Built from:
  * Manual_SP_creation_in_SAP_V4.docx   (what has to be filled)
  * the SAP GUI script recording (VBS)  (the exact screen-field IDs of your system)

What it does per Excel row
  0. Opens SAP Logon, connects to the system and logs on - only if SAP is not
     already open (with SSO nothing has to be typed).
  1. MM01 main record: Basic data 1 (+ DE/KO/ZH descriptions), Basic data 2,
     Classification, Purchasing, Foreign trade import, Purchase order text
     (EN + DE), MRP 1-4, Forecasting, Plant data/stor. 1-2, Warehouse mgmt 1-2,
     Accounting 1-2, Costing 1-2  ->  save  ->  new material number
  2. MM01 valuation type NEW (Accounting 1)
  3. MM01 valuation type UNV (Accounting 1)
  4. Writes the material number + status back into the Excel file.

Every field is first addressed with the ID from your recording
(e.g. wnd[0]/usr/tabsTABSPR1/tabpSP09/.../ctxtMARC-EKGRP). If SAP shows a
screen slightly differently, the script falls back to finding the field by its
technical name (MARC-EKGRP) or its label ("Purchasing Group").

Requirements (Windows PC with SAP GUI):
    pip install pywin32 openpyxl
    SAP GUI scripting enabled (you already recorded a script, so it is).

Usage:
    python sap_spare_part_creator.py SP_input_template.xlsx --validate
    python sap_spare_part_creator.py SP_input_template.xlsx --dry-run --rows 3
    python sap_spare_part_creator.py SP_input_template.xlsx --confirm
    python sap_spare_part_creator.py SP_input_template.xlsx
    python sap_spare_part_creator.py --inspect        (dump current SAP screen)
"""

from __future__ import annotations

import argparse
import datetime as dt
import getpass
import logging
import re
import subprocess
import sys
import time
import traceback
from copy import copy
from dataclasses import dataclass, field
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import PatternFill
    from openpyxl.comments import Comment
except ImportError:  # pragma: no cover
    sys.exit("openpyxl is missing:  pip install openpyxl")

log = logging.getLogger("sap_sp")
OK = "OK"
VERSION = "4.22"
SAP_LOGON_ENTRIES = {"C48": "ERP_CONSOLIDATION_C48_SSO", "P50": "ERP_PRODUCTION_P50_SSO"}   # names in SAP Logon
VERSION_DATE = "16.10.2026"

# ==========================================================================
# 1. IDs taken from your SAP GUI recording
# ==========================================================================
TABS = "wnd[0]/usr/tabsTABSPR1/tabp"

ID = {
    "okcode": "wnd[0]/tbar[0]/okcd",
    "save": "wnd[0]/tbar[0]/btn[11]",
    "statusbar": "wnd[0]/sbar",
    # initial screen
    "matnr": "wnd[0]/usr/ctxtRMMG1-MATNR",
    "industry": "wnd[0]/usr/cmbRMMG1-MBRSH",
    "mat_type": "wnd[0]/usr/cmbRMMG1-MTART",
    # view selection / org levels popup
    "view_table": "wnd[1]/usr/tblSAPLMGMMTC_VIEW",
    "view_deselect_all": "wnd[1]/tbar[0]/btn[19]",
    "popup_ok": "wnd[1]/tbar[0]/btn[0]",
    # Basic data 1 -> Additional data -> descriptions
    "btn_additional_data": "wnd[0]/tbar[1]/btn[30]",
    "btn_main_data": "wnd[0]/tbar[1]/btn[27]",
    "desc_table": TABS + "ZU01/ssubTABFRA1:SAPLMGMM:2110/subSUB2:SAPLMGD1:8000/tblSAPLMGD1TC_KTXT",
    # Classification
    "class_table": "wnd[0]/usr/subSUBSCR_ZUORD:SAPLCLFM:1500/tblSAPLCLFMTC_OBJ_CLASS",
    "char_table": ("wnd[0]/usr/subSUBSCR_BEWERT:SAPLCTMS:5000/tabsTABSTRIP_CHAR/tabpTAB1/"
                   "ssubTABSTRIP_CHAR_GR:SAPLCTMS:5100/tblSAPLCTMSCHARS_S"),
    "btn_next_screen": "wnd[0]/tbar[1]/btn[8]",
    # Purchase order text
    "po_editor": TABS + "SP11/ssubTABFRA1:SAPLMGMM:2010/subSUB2:SAPLMGD1:2321/cntlLONGTEXT_BESTELL/shellcont/shell",
    "po_new_lang_btn": TABS + "SP11/ssubTABFRA1:SAPLMGMM:2010/subSUB2:SAPLMGD1:2321/btnTEAN",
    "po_lang_new": "wnd[1]/usr/cmbDESC_LANGU_NEW",
    "po_lang_copy_from": "wnd[1]/usr/cmbDESC_LANGU_NEW_VORLAGE",
    # save popup "Last data screen reached"
    "save_yes": "wnd[1]/usr/btnSPOP-OPTION1",
    "save_cancel": "wnd[1]/usr/btnSPOP-OPTION_CAN",
    # logon screen (standard SAP)
    "logon_client": "wnd[0]/usr/txtRSYST-MANDT",
    "logon_user": "wnd[0]/usr/txtRSYST-BNAME",
    "logon_password": "wnd[0]/usr/pwdRSYST-BCODE",
    "logon_language": "wnd[0]/usr/txtRSYST-LANGU",
    "multi_logon_continue": "wnd[1]/usr/radMULTI_LOGON_OPT2",
}

# Fields per tab, exactly as recorded:  tab -> [(value key, ID below tabp<tab>/)]
_M2000 = "ssubTABFRA1:SAPLMGMM:2000/"
RECORDED_FIELDS: dict[str, list[tuple[str, str]]] = {
    "SP01": [  # Basic data 1
        ("desc_en", "ssubTABFRA1:SAPLMGMM:2004/subSUB1:SAPLMGD1:1002/txtMAKT-MAKTX"),
        ("base_uom", "ssubTABFRA1:SAPLMGMM:2004/subSUB2:SAPLMGD1:2001/ctxtMARA-MEINS"),
        ("material_group", "ssubTABFRA1:SAPLMGMM:2004/subSUB2:SAPLMGD1:2001/ctxtMARA-MATKL"),
        ("division", "ssubTABFRA1:SAPLMGMM:2004/subSUB2:SAPLMGD1:2001/ctxtMARA-SPART"),
        ("xplant_status", "ssubTABFRA1:SAPLMGMM:2004/subSUB2:SAPLMGD1:2001/ctxtMARA-MSTAE"),
        ("valid_from", "ssubTABFRA1:SAPLMGMM:2004/subSUB2:SAPLMGD1:2001/ctxtMARA-MSTDE"),
    ],
    "SP09": [  # Purchasing
        ("batch_managed", _M2000 + "subSUB2:SAPLMGD1:2301/chkMARA-XCHPF"),
        ("purchasing_group", _M2000 + "subSUB2:SAPLMGD1:2301/ctxtMARC-EKGRP"),
        ("plant_status", _M2000 + "subSUB2:SAPLMGD1:2301/ctxtMARC-MMSTA"),
        ("valid_from", _M2000 + "subSUB2:SAPLMGD1:2301/ctxtMARC-MMSTD"),
        ("purch_value_key", _M2000 + "subSUB3:SAPLMGD1:2302/ctxtMARA-EKWSL"),
        ("mfr_part_no", _M2000 + "subSUB4:SAPLMGD1:2313/txtMARA-MFRPN"),
        ("manufacturer_no", _M2000 + "subSUB4:SAPLMGD1:2313/ctxtMARA-MFRNR"),
    ],
    "SP10": [  # Foreign trade: import
        ("country_origin", _M2000 + "subSUB3:SAPLMGD1:2207/ctxtMARC-HERKL"),
    ],
    "SP12": [  # MRP 1
        ("reorder_point", _M2000 + "subSUB3:SAPLMGD1:2482/txtMARC-MINBE"),
        ("mrp_controller", _M2000 + "subSUB3:SAPLMGD1:2482/ctxtMARC-DISPO"),
    ],
    "SP13": [  # MRP 2
        ("prod_stor_loc", _M2000 + "subSUB2:SAPLMGD1:2484/ctxtMARC-LGPRO"),
        ("ep_stor_loc", _M2000 + "subSUB2:SAPLMGD1:2484/ctxtMARC-LGFSB"),
        ("planned_deliv_time", _M2000 + "subSUB3:SAPLMGD1:2485/txtMARC-PLIFZ"),
    ],
    "SP14": [  # MRP 3
        ("availability_check", _M2000 + "subSUB4:SAPLMGD1:2493/ctxtMARC-MTVFP"),
    ],
    "SP20": [  # Plant data / stor. 2
        ("profit_center", _M2000 + "subSUB3:SAPLMGD1:5801/ctxtMARC-PRCTR"),
    ],
    "SP21": [  # Warehouse management 1
        ("stock_removal", _M2000 + "subSUB3:SAPLMGD1:2733/ctxtMLGN-LTKZA"),
        ("stock_placement", _M2000 + "subSUB3:SAPLMGD1:2733/ctxtMLGN-LTKZE"),
        ("storage_section_ind", _M2000 + "subSUB3:SAPLMGD1:2733/ctxtMLGN-LGBKZ"),
    ],
    "SP24": [  # Accounting 1 (also used for valuation types NEW / UNV)
        ("valuation_category", _M2000 + "subSUB2:SAPLMGD1:2800/subSUB1:SAPLMGD1:2801/ctxtMBEW-BWTTY"),
        ("valuation_class", _M2000 + "subSUB2:SAPLMGD1:2800/subSUB2:SAPLMGD1:2802/ctxtMBEW-BKLAS"),
        ("price_control", _M2000 + "subSUB2:SAPLMGD1:2800/subSUB2:SAPLMGD1:2802/ctxtMBEW-VPRSV"),
        ("moving_price", _M2000 + "subSUB2:SAPLMGD1:2800/subSUB2:SAPLMGD1:2802/txtMBEW-VERPR"),
        ("standard_price", _M2000 + "subSUB2:SAPLMGD1:2800/subSUB2:SAPLMGD1:2802/txtMBEW-STPRS"),
    ],
    "SP26": [  # Costing 1
        ("do_not_cost", _M2000 + "subSUB2:SAPLMGD1:2904/chkMARC-NCOST"),
        ("material_origin", _M2000 + "subSUB2:SAPLMGD1:2904/chkMBEW-HKMAT"),
        ("origin_group", _M2000 + "subSUB2:SAPLMGD1:2904/ctxtMBEW-HRKFT"),
    ],
}


# ==========================================================================
# 2. Fallback field map (technical name, then label EN/DE)
#    Covers fields the recording did not touch because SAP pre-filled them
#    (MRP type, lot size, stock det. group, forecast periods, ...) and any
#    field whose ID differs on a given screen.
# ==========================================================================
@dataclass
class FieldSpec:
    key: str
    names: list[str]
    labels: list[str] = field(default_factory=list)
    kind: str = "text"  # text | check | combo


MAIN_FIELDS = [
    FieldSpec("desc_en", ["MAKT-MAKTX"]),
    FieldSpec("base_uom", ["MARA-MEINS"], ["Base Unit of Measure", "Basismengeneinheit"]),
    FieldSpec("material_group", ["MARA-MATKL"], ["Material Group", "Warengruppe"]),
    FieldSpec("division", ["MARA-SPART"], ["Division", "Sparte"]),
    FieldSpec("xplant_status", ["MARA-MSTAE"], ["X-plant matl status"]),
    FieldSpec("valid_from", ["MARA-MSTDE"]),
    FieldSpec("item_cat_group", ["MARA-MTPOS_MARA"], ["GenItemCatGroup"]),
    FieldSpec("purchasing_group", ["MARC-EKGRP"], ["Purchasing Group", "Einkäufergruppe"]),
    FieldSpec("plant_status", ["MARC-MMSTA"], ["Plant-sp.matl status"]),
    FieldSpec("valid_from", ["MARC-MMSTD"]),
    FieldSpec("batch_managed", ["MARA-XCHPF", "MARC-XCHPF"], ["Batch management", "Chargenpflicht"], "check"),
    FieldSpec("purch_value_key", ["MARA-EKWSL"], ["Purchasing value key"]),
    FieldSpec("mfr_part_no", ["MARA-MFRPN"], ["Mfr Part Number", "Herstellerteilenr."]),
    FieldSpec("manufacturer_no", ["MARA-MFRNR"], ["Manufact.", "Hersteller"]),
    FieldSpec("comm_code", ["MARC-STAWN"], ["Comm./imp. code no.", "Warennummer"]),
    FieldSpec("country_origin", ["MARC-HERKL"], ["Country of origin", "Ursprungsland"]),
    FieldSpec("military", [], ["Military goods", "Kriegswaffe", "Militärgut"], "check"),
    FieldSpec("mrp_type", ["MARC-DISMM"], ["MRP Type", "Dispositionsmerkmal"]),
    FieldSpec("reorder_point", ["MARC-MINBE"], ["Reorder Point", "Meldebestand"]),
    FieldSpec("mrp_controller", ["MARC-DISPO"], ["MRP Controller", "Disponent"]),
    FieldSpec("lot_size", ["MARC-DISLS"], ["Lot sizing procedure", "Lot size", "Dispolosgröße"]),
    FieldSpec("rounding_value", ["MARC-BSTRF"], ["Rounding value", "Rundungswert"]),
    FieldSpec("min_lot_size", ["MARC-BSTMI"], ["Minimum Lot Size", "Mindestlosgröße"]),
    FieldSpec("special_procurement", ["MARC-SOBSL"], ["Special procurement", "Sonderbeschaffung"]),
    FieldSpec("prod_stor_loc", ["MARC-LGPRO"], ["Prod. stor. location"]),
    FieldSpec("ep_stor_loc", ["MARC-LGFSB"], ["Storage loc. for EP"]),
    FieldSpec("stock_det_grp", ["MARC-EPRIO"], ["Stock det. grp"]),
    FieldSpec("planned_deliv_time", ["MARC-PLIFZ"], ["Planned Deliv. Time", "Planlieferzeit"]),
    FieldSpec("availability_check", ["MARC-MTVFP"], ["Availability check"]),
    FieldSpec("hist_periods", ["MPOP-PERAN"], ["Hist. periods"]),
    FieldSpec("forecast_periods", ["MPOP-ANZPR"], ["Forecast periods"]),
    FieldSpec("profit_center", ["MARC-PRCTR"], ["Profit Center", "Profitcenter"]),
    FieldSpec("stock_removal", ["MLGN-LTKZA"], ["Stock removal", "Auslagerung"]),
    FieldSpec("stock_placement", ["MLGN-LTKZE"], ["Stock placement", "Einlagerung"]),
    FieldSpec("storage_section_ind", ["MLGN-LGBKZ"], ["Storage Section Ind."]),
    FieldSpec("valuation_category", ["MBEW-BWTTY"], ["Valuation Category", "Bewertungstyp"]),
    FieldSpec("valuation_class", ["MBEW-BKLAS"], ["Valuation Class", "Bewertungsklasse"]),
    FieldSpec("price_control", ["MBEW-VPRSV"], ["Price control", "Preissteuerung"]),
    FieldSpec("moving_price", ["MBEW-VERPR"], ["Moving price", "Gleitender Preis"]),
    FieldSpec("standard_price", ["MBEW-STPRS"], ["Standard price", "Standardpreis"]),
    FieldSpec("do_not_cost", ["MARC-NCOST"], ["Do Not Cost", "Ohne Kalkulation"], "check"),
    FieldSpec("origin_group", ["MBEW-HRKFT"], ["Origin Group", "Herkunftsgruppe"]),
    FieldSpec("material_origin", ["MBEW-HKMAT"], ["Material origin"], "check"),
]
VALUATION_CLASS_SPEC = next(f for f in MAIN_FIELDS if f.key == "valuation_class")

ORG_FIELDS = [
    FieldSpec("plant", ["RMMG1-WERKS"], ["Plant", "Werk"]),
    FieldSpec("storage_loc", ["RMMG1-LGORT"], ["Storage Loc.", "Lagerort"]),
    FieldSpec("warehouse_no", ["RMMG1-LGNUM"], ["Warehouse No.", "Lagernummer"]),
    FieldSpec("storage_type", ["RMMG1-LGTYP"], ["Storage Type", "Lagertyp"]),
    FieldSpec("mrp_profile", ["RMMG1-DISPR"], ["MRP profile", "Dispoprofil"]),
    FieldSpec("forecast_profile", ["RMMG1-PROPR"], ["Forecast prof.", "Prognoseprofil"]),
    FieldSpec("val_type", ["RMMG1-BWTAR"], ["Valuation type", "Bewertungsart"]),
]

INPUT_TYPES = {"GuiTextField", "GuiCTextField", "GuiCheckBox", "GuiComboBox", "GuiRadioButton"}
DESCEND_TYPES = {"GuiCustomControl", "GuiContainerShell", "GuiSimpleContainer", "GuiScrollContainer",
                 "GuiUserArea", "GuiTabStrip", "GuiTab", "GuiSplitterContainer"}

# ==========================================================================
# 3. Excel layout
# ==========================================================================
PART_COLUMNS = [  # key, header, required
    ("create", "Create (Y/N)", True),
    ("desc_en", "Description EN (max 40)", True),
    ("desc_de", "Description DE (max 40)", True),
    ("base_uom", "Base UoM", True),
    ("material_group", "Material group (36..)", True),
    ("class_name", "Class (ECL_B_..)", True),
    ("manufacturer_name", "Manufacturer name (text)", False),
    ("mfr_part_no", "Mfr Part Number", True),
    ("manufacturer_no", "Manufact. / supplier no. (SAP)", True),
    ("comm_code", "Comm./imp. code no.", False),
    ("country_origin", "Country of origin", True),
    ("military", "Military good (Y/N)", False),
    ("po_text_en", "PO text EN (blank = part no. + description)", False),
    ("po_text_de", "PO text DE (blank = copy of EN)", False),
    ("reorder_point", "Reorder point", True),
    ("mrp_controller_row", "MRP controller (blank = default)", False),
    ("consignment", "Consignment stock (Y/N)", False),
    ("planned_deliv_time", "Planned deliv. time (days)", True),
    ("part_category", "Part category (New part / Consumable)", True),
    ("price", "Moving price", True),
    ("purchasing_group_row", "Purchasing group (blank = default)", False),
    ("extra_chars", "Extra characteristics (Descr=Value; ...)", False),
    ("out_matnr", "SAP Material No", False),
    ("out_main", "Main record", False),
    ("out_new", "Val. type NEW", False),
    ("out_unv", "Val. type UNV", False),
    ("out_status", "Status", False),
    ("out_message", "Message", False),
    ("out_time", "Processed at", False),
]
OUTPUT_KEYS = {k for k, _, _ in PART_COLUMNS if k.startswith("out_")}
# columns that may be missing in older Excel files
OPTIONAL_COLUMNS = [("ignore_dup", "Create even if found in SAP (Y)"), ("moq", "MOQ (min. order qty)"),
                    ("machine", "Machine (Use for), e.g. HIRATA MAG"),     # old files only - read and moved to Use for
                    ("lines", "Use for (lines), e.g. DSM; ECP; FET or HIRATA MAG or N/A"),
                    # filled by the To-fill import - used for the master spare part list
                    ("src_desc", "Supplier description (quote)"), ("src_mfr_part", "Manufacturer part no. (quote)"),
                    ("src_qty", "Quantity (quote)"), ("mnt_engineer", "MNT engineer"),
                    ("src_ref", "Source (quote / spare part list)")]
# older header names that still mean the same column
OPTIONAL_ALIASES = {"lines": ["Lines (Use for)"]}
USE_FOR_NA = "N/A"
# Classification characteristics filled with 'Use for' when the CharMap sheet does not name them
MACHINE_CHARS = ["Use for (de)", "Use for (en)"]
# Classification characteristic that always gets the material group of Basic Data 1 (e.g. 3602)
MATGROUP_CHAR = "Material Group"


class ToolLines(dict):
    """Allowed tool lines: code -> name, plus groups: alias -> (group name, [codes])."""
    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self.groups: dict[str, tuple[str, list[str]]] = {}

    def add_group(self, name: str, codes: list[str]):
        aliases = {name, name.split("/")[0]}
        for al in aliases:
            al = norm(al)
            if len(al) >= 4 and al not in self.groups:
                self.groups[al] = (name, codes)


_CODE_RE = re.compile(r"[A-Z]{2,4}\d{0,4}")
_SINGLE_RE = re.compile(r"[A-Z0-9][A-Z0-9&+_\-]{1,14}")      # one word in the abbreviation column = one line


def _na(item: str) -> bool:
    return re.sub(r"[\s./]", "", item.upper()) in ("NA", "N/A".replace("/", ""))


def expand_lines(text: str, allowed: "ToolLines | None" = None) -> list[str]:
    """'dsm; Manual Basket Loader, ecp' -> ['DSM', 'ECP', 'ELP', 'ENY'] (groups expanded, duplicates removed,
    sorted A-Z so the same set always gives the same SAP text). Separators: ; , new line or space.
    Names with a space or a slash in the list (HIRATA MAG, N/A) are kept together; n/a, NA, N.A. -> N/A."""
    out = []
    groups = getattr(allowed, "groups", {}) or {}
    multi = sorted((k for k in (allowed or {}) if " " in k), key=lambda k: -len(k.split()))
    for seg in re.split(r"[;,\n]+", text or ""):
        seg = seg.strip()
        if not seg:
            continue
        g = groups.get(norm(seg))
        if g:
            parts = list(g[1])
        elif _na(seg):
            parts = [USE_FOR_NA]
        elif allowed and seg.upper() in allowed:
            parts = [seg.upper()]
        else:
            words, parts, i = re.split(r"[\s]+", seg.upper()), [], 0
            while i < len(words):
                hit = next((m for m in multi if words[i:i + len(m.split())] == m.split()), None)
                if hit:
                    parts.append(hit)
                    i += len(hit.split())
                    continue
                parts += [w for w in re.split(r"/", words[i]) if w] if not _na(words[i]) else [USE_FOR_NA]
                i += 1
        for p in parts:
            p = p.strip().upper()
            if p and p not in out:
                out.append(p)
    return sorted(out)


def split_lines(text: str) -> list[str]:
    return expand_lines(text)


def use_for_text(r: dict) -> str:
    """Text for 'Use for (de)/(en)': the lines / names A-Z -> 'DSM, ECP, FET' or 'HIRATA MAG' or 'N/A'.
    An old 'Machine' column (files before 4.22) is simply one more entry."""
    text = "; ".join(x for x in (r.get("machine") or "", r.get("lines") or "") if x.strip())
    return ", ".join(expand_lines(text, r.get("_tool_lines")))


def load_tool_lines(defaults: dict, excel_path: Path) -> tuple["ToolLines | None", str]:
    """Allowed tool lines (Defaults 'tool_lines_file', default Tool_lines.xlsx).
    Reads the AT&S list 'Process Names | Abbreviations' as it is: the column whose header contains 'abbrev'
    holds the codes (without such a header: column A = code, B = name).
      one word (DSM, DEY901, HIRATA)     -> allowed line (anything you add to the list is accepted)
      several codes ('DSM, ELP, ENY')    -> group: typing its name (e.g. 'Manual Basket Loader') adds all codes
    None = no list (or an empty one) -> lines are not checked."""
    setting = defaults.get("tool_lines_file") or "Tool_lines.xlsx"
    path = find_class_list_file(setting, excel_path)
    if path is None:
        return None, f"tool line list '{setting}' not found - lines are not checked"
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb["Lines"] if "Lines" in wb.sheetnames else wb.worksheets[0]
        rows = [r for r in ws.iter_rows(values_only=True)]
        wb.close()
    except Exception as exc:
        return None, f"cannot read {path.name}: {exc} - lines are not checked"
    head = [norm(c) for c in (rows[0] if rows else [])]
    c_code = next((i for i, h in enumerate(head) if "abbrev" in h), 0)
    c_name = next((i for i, h in enumerate(head) if i != c_code and ("name" in h or "process" in h)),
                  1 if c_code == 0 else 0)
    lines, pending, skipped = ToolLines(), [], 0
    for row in rows[1:]:
        if not row or len(row) <= c_code:
            continue
        code = cell_str(row[c_code]).strip().upper()
        name = cell_str(row[c_name]).strip() if len(row) > c_name else ""
        if not code:
            continue
        if not re.search(r"[,;()]", code):                          # DSM, HIRATA, HIRATA MAG, N/A = one entry
            lines.setdefault(re.sub(r"\s+", " ", code), name)
        else:                                                       # 'DSM, ELP, ENY' / '(DFX, UBY)' = group
            codes = [c for c in re.split(r"[,;()\s]+", code) if c]
            if name and len(codes) >= 2:
                pending.append((name, codes))
            else:
                skipped += 1
    for name, codes in pending:                                     # groups only with known codes
        if all(c in lines for c in codes):
            lines.add_group(name, codes)
        else:
            skipped += 1
    if not lines:
        return None, f"{path.name} is empty - lines are not checked"
    lines.setdefault(USE_FOR_NA, "nothing fits (typed on purpose)")
    n_groups = len({g[0] for g in lines.groups.values()})
    return lines, (f"tool line list {path.name}: {len(lines)} lines, {n_groups} groups"
                   + (f" ({skipped} other rows ignored)" if skipped else ""))


_LEGAL = {"GMBH", "GES", "MBH", "M", "B", "H", "AG", "KG", "CO", "LTD", "LIMITED", "CORPORATION", "CORP", "INC",
          "SRL", "SPA", "BV", "SA", "SAS", "OY", "AB", "KK", "PTE", "LLC", "PLC", "GESMBH", "GESELLSCHAFT", "AND",
          "UND", "THE", "GROUP", "GEBR", "CO.", "KGAA", "SE", "NV", "S", "A", "R", "L", "OHG", "EU"}


def _name_tokens(name: str) -> list[str]:
    t = re.sub(r"[^A-Z0-9ÄÖÜ]+", " ", (name or "").upper().replace("&", " AND "))
    return [w for w in t.split() if w not in _LEGAL]


class SupplierMaster:
    """Supplier_Master_List.xlsx: SearchTerm | Country | PostalCode | City | Supplier_Name | Supplier_Number."""
    def __init__(self):
        self.rows: list[dict] = []
        self.by_no: dict[str, dict] = {}
        self.extra_nos: set[str] = set()        # valid numbers whose names were unreadable in the export

    def get(self, no: str) -> dict | None:
        return self.by_no.get(cell_str(no).strip())

    def exists(self, no: str) -> bool:
        no = cell_str(no).strip()
        return no in self.by_no or no in self.extra_nos

    @staticmethod
    def label(rec: dict) -> str:
        return f"{rec['no']} | {rec['name']} | {rec['country']} {rec['city']}".strip()

    def find(self, name: str, country: str = "") -> list[dict]:
        """Candidates for a supplier name, best first. Exact (without legal form) > all words > search term."""
        q = _name_tokens(name)
        if not q:
            return []
        scored = []
        for rec in self.rows:
            toks = rec["_tok"]
            if not toks:
                continue
            if toks == q:
                sc = 100
            elif all(any(t == w or (len(w) >= 4 and t.startswith(w)) for t in toks) for w in q):
                sc = 80 - (len(toks) - len(q))                     # every query word found
            elif rec["_st"] and rec["_st"] == q[0] and len(q[0]) >= 4:
                sc = 50
            else:
                continue
            if country and rec["country"] == country.upper():
                sc += 5
            scored.append((sc, rec))
        scored.sort(key=lambda x: -x[0])
        return [r for _, r in scored]

    def best(self, *names: str, country: str = "") -> tuple[dict | None, list[dict]]:
        """(the one clear match or None, all candidates). A match is only taken when no other supplier
        fits nearly as well (OMRON AT and OMRON JP -> no automatic choice)."""
        cands, scores = [], {}
        for n in names:
            q = _name_tokens(n)
            for c in self.find(n, country):
                sc = 100 if c["_tok"] == q else (80 if all(any(t == w or (len(w) >= 4 and t.startswith(w))
                                                               for t in c["_tok"]) for w in q) else 50)
                if c["no"] not in scores:
                    cands.append(c)
                scores[c["no"]] = max(scores.get(c["no"], 0), sc)
        if not cands:
            return None, []
        cands.sort(key=lambda c: -scores[c["no"]])
        top = scores[cands[0]["no"]]
        rivals = [c for c in cands[1:] if scores[c["no"]] >= 80]
        if len(cands) == 1 or (top == 100 and not rivals):
            return cands[0], cands
        return None, cands


def load_supplier_master(defaults: dict, excel_path: Path) -> tuple["SupplierMaster | None", str]:
    setting = defaults.get("supplier_master_file") or "Supplier_Master_List.xlsx"
    path = find_class_list_file(setting, excel_path)
    if path is None:
        return None, f"supplier master list '{setting}' not found - supplier numbers are not checked"
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb["Supplier_Master_Clean"] if "Supplier_Master_Clean" in wb.sheetnames else wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
        art = list(wb["Removed_PDF_Artifacts"].iter_rows(values_only=True)) \
            if "Removed_PDF_Artifacts" in wb.sheetnames else []
        wb.close()
    except Exception as exc:
        return None, f"cannot read {path.name}: {exc} - supplier numbers are not checked"
    head = [norm(c) for c in rows[0]] if rows else []
    def col(*names, default=None):
        return next((i for i, h in enumerate(head) for n in names if n in h), default)
    c_no, c_name = col("supplier_number", "supplier no", "number", default=5), col("supplier_name", "name", default=4)
    c_st, c_cty, c_city = col("searchterm", "search", default=0), col("country", default=1), col("city", default=3)
    sm = SupplierMaster()
    for r in rows[1:]:
        g = lambda i: cell_str(r[i]).strip() if i is not None and len(r) > i and r[i] is not None else ""
        no = g(c_no)
        if not re.fullmatch(r"\d{4,10}", no):
            continue
        rec = {"no": no, "name": g(c_name), "search": g(c_st), "country": g(c_cty).upper(), "city": g(c_city)}
        rec["_tok"] = _name_tokens(rec["name"])
        st = _name_tokens(rec["search"])
        rec["_st"] = st[0] if st else ""
        sm.rows.append(rec)
        sm.by_no[no] = rec
    if art:
        ah = [norm(c) for c in art[0]]
        ci = next((i for i, h in enumerate(ah) if "supplier_number" in h), None)
        if ci is not None:
            sm.extra_nos = {cell_str(r[ci]).strip() for r in art[1:] if r and len(r) > ci and r[ci]} - set(sm.by_no)
    if not sm.rows:
        return None, f"{path.name}: no supplier rows found - supplier numbers are not checked"
    return sm, (f"supplier master list {path.name}: {len(sm.rows)} suppliers"
                + (f" (+{len(sm.extra_nos)} numbers with unreadable names)" if sm.extra_nos else ""))


def supplier_number_in(text: str) -> str:
    """'467470 | HIRATA CORPORATION | JP' or '467470' -> '467470'."""
    m = re.match(r"\s*(\d{4,10})\b", cell_str(text))
    return m.group(1) if m else cell_str(text).strip()


def check_supplier(r: dict, master: "SupplierMaster | None", strict: bool = True) -> tuple[list[str], str]:
    """-> (errors, note). Number must exist in the master list; name plausibility is a note only."""
    no = supplier_number_in(r.get("manufacturer_no", ""))
    if not master or not no:
        return [], ""
    if no != r.get("manufacturer_no"):
        r["manufacturer_no"] = no
    rec = master.get(no)
    if rec is None:
        if no in master.extra_nos:
            return [], f"supplier {no} exists (name unreadable in the master list)"
        cands = master.find(r.get("manufacturer_name", ""))[:3]
        hint = (" - " + " / ".join(f"{c['no']} {c['name']} ({c['country']})" for c in cands)) if cands else ""
        msg = f"SAP supplier no. {no} is not in the supplier master list{hint}"
        return ([msg], "") if strict else ([], "WARNING: " + msg)
    note = f"supplier {no} = {rec['name']} ({rec['country']})"
    mname = _name_tokens(r.get("manufacturer_name", ""))
    if mname and not set(mname) & set(rec["_tok"] + [rec["_st"]]):
        note += f" - CHECK: manufacturer name is '{r.get('manufacturer_name')}'"
    return [], note


# ---------------------------------------------------------------- material groups (SAP MARA-MATKL)
# Maintenance spare parts use only 3601 - 3608 (SAP list "Material Group", 09.10.2026).
MATERIAL_GROUPS = {
    "3601": "Drive element", "3602": "Machine element", "3603": "Line element", "3604": "Dense-element",
    "3605": "Accessories", "3606": "Electro-technology", "3607": "Measur./control tech",
    "3608": "Facility maintenance materials",
}


def material_group_pick(code: str) -> str:
    return f"{code} - {MATERIAL_GROUPS.get(code, '')}".rstrip(" -")


def allowed_material_groups(defaults: dict | None = None) -> dict[str, str]:
    """Defaults 'allowed_material_groups' (e.g. '3601-3608' or '3601;3602') narrows/extends the list."""
    spec = (defaults or {}).get("allowed_material_groups", "") if defaults else ""
    if not spec:
        return dict(MATERIAL_GROUPS)
    out = {}
    for part in re.split(r"[;,\s]+", spec):
        m = re.fullmatch(r"(\d{4})-(\d{4})", part)
        codes = [str(c) for c in range(int(m.group(1)), int(m.group(2)) + 1)] if m else [part] if part else []
        for c in codes:
            out[c] = MATERIAL_GROUPS.get(c, "")
    return out


def material_group_code(text) -> str:
    """'3602 - Machine element' / 3602 / '3602.0' -> '3602'."""
    m = re.match(r"\s*(\d{4})", cell_str(text))
    return m.group(1) if m else cell_str(text).strip()


def check_lines(text: str, allowed: "ToolLines | None") -> list[str]:
    if not allowed or not text:
        return []
    import difflib
    errs = []
    by_name = {norm(v).upper(): k for k, v in allowed.items() if v}
    for ln in expand_lines(text, allowed):
        if ln not in allowed:
            close = ([by_name[ln]] if ln in by_name else []) or \
                sorted(difflib.get_close_matches(ln, list(allowed), n=3, cutoff=0.5),
                       key=lambda c: sorted(c) != sorted(ln))          # swapped letters (DMS -> DSM) first
            errs.append(f"'{ln}' is not in the Use for list (Tool_lines.xlsx)"
                        + (f" - did you mean: {', '.join(close)}?" if close else ""))
    return errs


INPUT_REQUIRED = [k for k, _, req in PART_COLUMNS if req and k not in OUTPUT_KEYS]


class RowError(Exception):
    """Stops the current row; the run continues with the next one."""


class UserAbort(Exception):
    pass


# ==========================================================================
# 4. Helpers
# ==========================================================================
def _head_stem(head: str) -> str:
    """'Machine (Use for), e.g. HIRATA MAG' -> 'Machine (Use for)' (examples in headers may change)."""
    return str(head).split(", e.g.")[0].strip()


def norm(s) -> str:
    s = "" if s is None else str(s)
    s = s.replace("\u00a0", " ").strip().lower().rstrip(":").strip()
    return re.sub(r"\s+", " ", s)


def cell_str(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, (dt.date, dt.datetime)):
        return v.strftime("%d.%m.%Y")
    return str(v).strip()


def yes(v) -> bool:
    return norm(v) in {"y", "yes", "j", "ja", "x", "true", "1"}


def to_float(v):
    s = cell_str(v).replace(" ", "")
    if not s:
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    return float(s)


def sap_num(v, dec_sep: str) -> str:
    f = to_float(v)
    if f is None:
        return ""
    s = str(int(f)) if f.is_integer() else f"{f:.3f}".rstrip("0").rstrip(".")
    return s.replace(".", dec_sep)


def label_match(label: str, targets: list[str]) -> bool:
    nl = norm(label)
    if not nl:
        return False
    for t in targets:
        nt = norm(t)
        if nl == nt or (len(nl) >= 6 and nt.startswith(nl.rstrip("."))):
            return True
    return False


def part_category(v) -> str | None:
    n = norm(v)
    if n.startswith(("new", "neu")):
        return "new"
    if n.startswith(("cons", "verbr")):
        return "consumable"
    return None


def kind_from_id(sid: str) -> str:
    last = sid.rsplit("/", 1)[-1]
    if last.startswith("chk"):
        return "check"
    if last.startswith("cmb"):
        return "combo"
    return "text"


# ==========================================================================
# 5. SAP GUI wrapper
# ==========================================================================
class Sap:
    def __init__(self, session, pause: float = 0.0):
        self.s = session
        self.pause = pause

    def find(self, sid: str):
        try:
            return self.s.findById(sid, False)
        except Exception:
            try:
                return self.s.findById(sid)
            except Exception:
                return None

    def has_popup(self, idx: int = 1) -> bool:
        return self.find(f"wnd[{idx}]") is not None

    def _settle(self):
        if self.pause:
            time.sleep(self.pause)
        for _ in range(400):
            try:
                if not self.s.Busy:
                    return
            except Exception:
                return
            time.sleep(0.05)

    def enter(self, wnd: int = 0):
        self.find(f"wnd[{wnd}]").sendVKey(0)
        self._settle()

    def press(self, element):
        element.press()
        self._settle()

    def press_id(self, sid: str) -> bool:
        el = self.find(sid)
        if el is None:
            return False
        self.press(el)
        return True

    def okcode(self, code: str):
        self.find(ID["okcode"]).text = code
        self.enter(0)

    def status(self) -> tuple[str, str]:
        for sid in ("wnd[1]/sbar", "wnd[0]/sbar"):
            sb = self.find(sid)
            if sb is None:
                continue
            try:
                mtype, text = (sb.MessageType or ""), (sb.Text or "")
            except Exception:
                continue
            if text or sid == "wnd[0]/sbar":
                return mtype, text
        return "", ""

    # ---- discovery (fallback path) ----
    def walk(self, root) -> list:
        out = []
        if root is None:
            return out
        stack = [root]
        while stack:
            node = stack.pop()
            try:
                kids = node.Children
                n = kids.Count
            except Exception:
                continue
            for i in range(n):
                try:
                    k = kids.ElementAt(i)
                    t = k.Type
                except Exception:
                    continue
                out.append(k)
                if t == "GuiTableControl":
                    continue
                try:
                    is_cont = bool(k.ContainerType)
                except Exception:
                    is_cont = False
                if is_cont or t in DESCEND_TYPES:
                    stack.append(k)
        return out

    def screen_index(self, wnd: int = 0) -> "ScreenIndex":
        return ScreenIndex(self.walk(self.find(f"wnd[{wnd}]/usr")))

    def find_button(self, wnd: int, texts: list[str], areas=("tbar[1]", "tbar[0]", "usr")):
        wanted = [norm(t) for t in texts]
        for area in areas:
            for el in self.walk(self.find(f"wnd[{wnd}]/{area}")):
                try:
                    if el.Type != "GuiButton":
                        continue
                    blob = norm(f"{el.Text} | {el.Tooltip}")
                except Exception:
                    continue
                if any(w in blob for w in wanted):
                    return el
        return None

    def table(self, recorded_id: str, wnd: int, cell_names: list[str]):
        """Table by recorded ID, else first table containing all cell names."""
        tbl = self.find(recorded_id) if recorded_id else None
        if tbl is not None:
            return tbl
        for el in self.walk(self.find(f"wnd[{wnd}]/usr")):
            if el.Type != "GuiTableControl":
                continue
            cols = self.table_columns(el)
            if all(any(c.endswith(n) for c in cols) for n in cell_names):
                return el
        return None

    def iter_table(self, tid: str):
        """Yield (table, visible_row, absolute_row) for EVERY row of a table control.

        Does not trust VerticalScrollbar.Maximum (some SAP GUI versions report it differently, which made
        the tool stop after the first page): it scrolls to the first row not yet read, checks that the
        table really moved, tries smaller steps if SAP refuses, and finally uses Page Down like a user."""
        tbl = self.find(tid)
        if tbl is None:
            return
        total = tbl.RowCount
        try:
            vis0, max0 = tbl.VisibleRowCount, tbl.VerticalScrollbar.Maximum
        except Exception:
            vis0, max0 = "?", "?"
        log.debug("table %s: %s rows, %s visible, scrollbar max %s", tid.rsplit("/", 1)[-1], total, vis0, max0)
        done: set[int] = set()
        self._scroll_table(tid, 0)
        for _ in range(total + 5):
            tbl = self.find(tid)
            if tbl is None:
                break
            try:
                actual = tbl.VerticalScrollbar.Position
            except Exception:
                actual = 0
            vis = max(1, tbl.VisibleRowCount)
            for i in range(vis):
                a = actual + i
                if a >= total or a in done:
                    continue
                done.add(a)
                yield tbl, i, a
            if len(done) >= total:
                break
            nxt = min(a for a in range(total) if a not in done)
            if not self._scroll_table(tid, nxt):
                break
        if len(done) < total:
            missing = sorted(set(range(total)) - done)
            log.warning("   table %s: only %d of %d rows could be read (rows %s not reached)",
                        tid.rsplit("/", 1)[-1], len(done), total, missing[:10])
            self.unread_rows = getattr(self, "unread_rows", 0) + len(missing)

    def _scroll_table(self, tid: str, target: int) -> bool:
        """Scroll so that row `target` is visible. True if the table shows it (or moved towards it)."""
        tbl = self.find(tid)
        if tbl is None:
            return False
        try:
            before = tbl.VerticalScrollbar.Position
        except Exception:
            before = 0
        vis = max(1, tbl.VisibleRowCount)
        if before <= target < before + vis:
            return True
        steps = [target] if target < before else list(range(target, before, -1))
        for t in steps:
            try:
                tbl = self.find(tid)
                tbl.VerticalScrollbar.Position = t
                self._settle()
                now = self.find(tid).VerticalScrollbar.Position
                if now != before:
                    return True
            except Exception as exc:
                log.debug("scroll to %s refused: %s", t, exc)
        # last resort: keyboard, like a user (Page Down / first page) with the cursor inside the table
        try:
            tbl = self.find(tid)
            cell = tbl.GetCell(vis - 1 if target > before else 0, 0)
            cell.SetFocus()
            self.find("wnd[0]").sendVKey(82 if target > before else 80)
            self._settle()
            now = self.find(tid).VerticalScrollbar.Position
            if now != before:
                log.debug("table scrolled with %s", "Page Down" if target > before else "First page")
                return True
        except Exception as exc:
            log.debug("keyboard scroll failed: %s", exc)
        return False

    @staticmethod
    def select_row(tbl, visible_row: int, absolute_row: int, want: bool):
        try:
            row = tbl.GetAbsoluteRow(absolute_row)
        except Exception:
            row = tbl.Rows.ElementAt(visible_row)
        if bool(row.Selected) != want:
            row.Selected = want

    @staticmethod
    def table_columns(tbl) -> list[str]:
        cols = []
        try:
            n = tbl.Columns.Count
        except Exception:
            return cols
        for c in range(n):
            try:
                cols.append(tbl.GetCell(0, c).Name)
            except Exception:
                cols.append("")
        return cols

    def popup_text(self, idx: int = 1) -> str:
        w = self.find(f"wnd[{idx}]")
        parts = []
        try:
            parts.append(w.Text)
        except Exception:
            pass
        for el in self.walk(self.find(f"wnd[{idx}]/usr")):
            if el.Type in ("GuiLabel", "GuiTextField"):
                try:
                    if el.Text.strip():
                        parts.append(el.Text.strip())
                except Exception:
                    pass
        return " | ".join(parts)

    def tab_id(self) -> str:
        """Selected MM01 tab, e.g. 'SP09' (language independent)."""
        ts = self.find("wnd[0]/usr/tabsTABSPR1")
        if ts is None:
            return ""
        tab = None
        try:
            tab = ts.SelectedTab
        except Exception:
            try:
                kids = ts.Children
                for i in range(kids.Count):
                    if kids.ElementAt(i).Children.Count > 0:
                        tab = kids.ElementAt(i)
                        break
            except Exception:
                pass
        if tab is None:
            return ""
        m = re.search(r"tabp([^/]+)$", tab.Id)
        return m.group(1) if m else tab.Name

    def dump(self, out_file: Path):
        lines = []
        for idx in range(0, 4):
            w = self.find(f"wnd[{idx}]")
            if w is None:
                continue
            lines.append(f"===== wnd[{idx}]  title: {w.Text}")
            for el in self.walk(w):
                try:
                    t, name, sid = el.Type, el.Name, el.Id
                except Exception:
                    continue
                text = label = extra = ""
                try:
                    text = el.Text
                except Exception:
                    pass
                try:
                    label = el.LeftLabel.Text
                except Exception:
                    pass
                if t == "GuiTableControl":
                    extra = " columns=" + ",".join(self.table_columns(el))
                elif t == "GuiButton":
                    try:
                        extra = f" tooltip={el.Tooltip!r}"
                    except Exception:
                        pass
                sid = re.sub(r"^/app/con\[\d+\]/ses\[\d+\]/", "", sid)
                lines.append(f"{t:18} name={name:28} label={label!r:30} text={text!r}{extra}\n"
                             f"{'':18} id={sid}")
        out_file.write_text("\n".join(lines), encoding="utf-8")
        return out_file


class ScreenIndex:
    def __init__(self, elements: list):
        self.by_name: dict[str, object] = {}
        self.inputs, self.all = [], elements
        for el in elements:
            try:
                if el.Type in INPUT_TYPES:
                    self.inputs.append(el)
                    self.by_name.setdefault(el.Name, el)
            except Exception:
                pass
        self._labels = None

    @staticmethod
    def _label_of(el) -> str:
        try:
            if el.Type in ("GuiCheckBox", "GuiRadioButton"):
                return el.Text
            return el.LeftLabel.Text
        except Exception:
            return ""

    def lookup(self, spec: FieldSpec):
        for n in spec.names:
            if n in self.by_name:
                return self.by_name[n]
        if not spec.labels:
            return None
        if self._labels is None:
            self._labels = [(self._label_of(el), el) for el in self.inputs]
        for lbl, el in self._labels:
            if label_match(lbl, spec.labels):
                if (spec.kind == "check") != (el.Type == "GuiCheckBox"):
                    continue
                return el
        return None

    def has(self, name: str) -> bool:
        return name in self.by_name

    def get(self, name: str):
        return self.by_name.get(name)

    def shells(self, subtype: str) -> list:
        res = []
        for el in self.all:
            try:
                if el.Type == "GuiShell" and el.SubType == subtype:
                    res.append(el)
            except Exception:
                pass
        return res


def set_value(el, value, kind: str = "text") -> bool:
    """Set a GUI element. Returns True if something changed."""
    try:
        if not el.Changeable:
            return False
    except Exception:
        pass
    t = el.Type
    if t == "GuiCheckBox" or kind == "check":
        want = value if isinstance(value, bool) else yes(value)
        if bool(el.Selected) != want:
            el.Selected = want
            return True
        return False
    if t == "GuiComboBox":
        target = norm(value)
        try:
            if norm(el.Key) == target:
                return False
        except Exception:
            pass
        entries = el.Entries
        for i in range(entries.Count):
            e = entries.ElementAt(i)
            if norm(e.Key) == target or norm(e.Value) == target:
                el.Key = e.Key
                return True
        raise RowError(f"Value '{value}' not found in dropdown '{el.Name}'")
    value = "" if value is None else str(value)
    if el.Text.strip().upper() != value.strip().upper():
        el.Text = value
        return True
    return False


# ==========================================================================
# 6. Opening SAP / logging on
# ==========================================================================
# Hooks a graphical front end (sap_gui_app.py) can replace; the command line uses the console.
ASK_PASSWORD = getpass.getpass


def open_sap_session(d: dict, conn_idx: int = 0, ses_idx: int = 0):
    """Attach to a running SAP GUI, or start SAP Logon, connect and log on."""
    try:
        import win32com.client
    except ImportError:
        sys.exit("pywin32 is missing:  pip install pywin32   (Windows only)")

    def get_gui():
        try:
            return win32com.client.GetObject("SAPGUI")
        except Exception:
            return None

    gui = get_gui()
    if gui is None:
        exe = d.get("sap_logon_path") or r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe"
        log.info("Starting SAP Logon: %s", exe)
        try:
            subprocess.Popen([exe])
        except OSError as exc:
            sys.exit(f"Cannot start SAP Logon ({exc}). Set 'sap_logon_path' in the Defaults sheet.")
        for _ in range(60):
            time.sleep(1)
            gui = get_gui()
            if gui is not None:
                break
        else:
            sys.exit("SAP Logon did not start within 60 s")
    app = gui.GetScriptingEngine

    want = (d.get("_system") or "").strip().upper()
    if want:                                             # chosen in the window: C48 or P50 - never the other one
        found = None
        for ci in range(app.Children.Count):
            conn_ = app.Children(ci)
            for si in range(conn_.Children.Count):
                try:
                    if str(conn_.Children(si).Info.SystemName).upper() == want:
                        found = conn_.Children(si)
                        break
                except Exception:
                    continue
            if found is not None:
                break
        if found is None:
            entry = d.get(f"sap_logon_{want.lower()}") or SAP_LOGON_ENTRIES.get(want, "")
            if not entry:
                sys.exit(f"SAP system {want} is not open. Log on to {want} first, or enter its SAP Logon name in "
                         f"'sap_logon_{want.lower()}' (Defaults sheet).")
            log.info("Opening connection '%s' (%s)", entry, want)
            try:
                conn = app.OpenConnection(entry, True)
            except Exception as exc:
                sys.exit(f"Cannot open '{entry}' in SAP Logon ({exc}). Log on to {want} by hand, then start again.")
            time.sleep(2)
            found = conn.Children(0)
        session = found
        sap = Sap(session)
    elif app.Children.Count == 0:
        system = d.get("sap_system")
        if not system:
            sys.exit("SAP is open but not connected. Enter the system name exactly as shown in "
                     "SAP Logon into 'sap_system' (Defaults sheet), or log on manually first.")
        log.info("Opening connection '%s'", system)
        conn = app.OpenConnection(system, True)
        time.sleep(2)
    else:
        conn = app.Children(conn_idx)
    if not want:
        session = conn.Children(ses_idx)
        sap = Sap(session)

    # logon screen? (not needed with single sign-on)
    if sap.find(ID["logon_user"]) is not None and sap.find(ID["logon_password"]) is not None:
        if d.get("sap_client"):
            sap.find(ID["logon_client"]).text = d["sap_client"]
        if d.get("sap_user"):
            sap.find(ID["logon_user"]).text = d["sap_user"]
        if d.get("sap_language") and sap.find(ID["logon_language"]) is not None:
            sap.find(ID["logon_language"]).text = d["sap_language"]
        pwd = ASK_PASSWORD(f"SAP password for {d.get('sap_user') or 'your user'} (not stored): ")
        if not pwd:
            sys.exit("SAP logon cancelled (no password)")
        sap.find(ID["logon_password"]).text = pwd
        sap.enter(0)
        if sap.find(ID["multi_logon_continue"]) is not None:       # already logged on elsewhere
            sap.find(ID["multi_logon_continue"]).select()
            sap.enter(1)
        mtype, text = sap.status()
        if sap.find(ID["logon_password"]) is not None:
            sys.exit(f"SAP logon failed: {text}")
    try:
        session.findById("wnd[0]").maximize()
    except Exception:
        pass
    info = session.Info
    log.info("Connected: system %s, client %s, user %s", info.SystemName, info.Client, info.User)
    if want and str(info.SystemName).upper() != want:
        sys.exit(f"Connected to {info.SystemName}, but {want} was chosen - stopped, nothing was done.")
    allowed = [x.strip().upper() for x in re.split(r"[;, ]+", d.get("allowed_systems") or "") if x.strip()]
    if allowed and str(info.SystemName).upper() not in allowed:
        sys.exit(f"This Excel may only be used with {', '.join(allowed)} (Defaults 'allowed_systems') - "
                 f"you are in {info.SystemName}. Stopped, nothing was done.")
    return session


# ==========================================================================
# 7. The MM01 procedure
# ==========================================================================
class SparePartCreator:
    def __init__(self, sap: Sap, defaults: dict, charmap: list[tuple[str, str]],
                 confirm: bool = False, dry_run: bool = False):
        self.sap, self.d, self.charmap = sap, defaults, charmap
        self.confirm, self.dry_run = confirm, dry_run
        self.warnings: list[str] = []
        self.step = "start"

    # ---------- values ----------
    def today(self) -> str:
        fmt = self.d.get("date_format", "DD.MM.YYYY").upper()
        return dt.date.today().strftime(fmt.replace("DD", "%d").replace("MM", "%m").replace("YYYY", "%Y"))

    def main_values(self, r: dict) -> dict:
        d, dec = self.d, self.d.get("decimal_separator", ",")
        new = part_category(r["part_category"]) == "new"
        return {
            "desc_en": r["desc_en"],
            "base_uom": r["base_uom"].upper(),
            "material_group": r["material_group"],
            "division": d["division"],
            "xplant_status": d["xplant_status"],
            "valid_from": self.today(),
            "item_cat_group": d["item_cat_group"],
            "purchasing_group": r.get("purchasing_group_row") or d["purchasing_group"],
            "plant_status": d["plant_status"],
            "batch_managed": yes(d["batch_managed"]),
            "purch_value_key": d["purch_value_key"],
            "mfr_part_no": r["mfr_part_no"],
            "manufacturer_no": r["manufacturer_no"],
            "comm_code": r.get("comm_code") or None,      # None = leave as SAP proposes
            "country_origin": r["country_origin"].upper(),
            "military": yes(r.get("military")),
            "mrp_type": d["mrp_type"],
            "reorder_point": sap_num(r["reorder_point"], dec),
            "mrp_controller": r.get("mrp_controller_row") or d["mrp_controller"],
            "lot_size": d["lot_size"],
            "rounding_value": d["rounding_value"],
            "min_lot_size": (sap_num(r["moq"], dec) if r.get("moq") and moq_use(d) == "MIN_LOT_SIZE" else None),
            "special_procurement": d["consignment_special_proc"] if yes(r.get("consignment")) else "",
            "prod_stor_loc": d["prod_stor_loc"],
            "ep_stor_loc": d["ep_stor_loc"],
            "stock_det_grp": d["stock_det_grp"],
            "planned_deliv_time": sap_num(r["planned_deliv_time"], dec),
            "availability_check": d["availability_check"],
            "hist_periods": d["hist_periods"],
            "forecast_periods": d["forecast_periods"],
            "profit_center": d["profit_center"],
            "stock_removal": d["stock_removal"],
            "stock_placement": d["stock_placement"],
            "storage_section_ind": d["storage_section_ind"],
            "valuation_category": d["valuation_category"],
            "valuation_class": d["val_class_new"] if new else d["val_class_consumable"],
            "price_control": d["price_control"],
            "moving_price": sap_num(r["price"], dec),
            "do_not_cost": yes(d["do_not_cost"]),
            "origin_group": d["origin_group"],
            "material_origin": yes(d["material_origin"]),
        }

    def valuation_values(self, r: dict, which: str) -> dict:
        d, dec = self.d, self.d.get("decimal_separator", ",")
        new = part_category(r["part_category"]) == "new"
        if which == "NEW":
            return {"valuation_class": d["val_class_new"] if new else d["val_class_consumable"],
                    "price_control": d["new_price_control"],
                    "moving_price": sap_num(r["price"], dec)}
        return {"valuation_class": d["unv_val_class_new"] if new else d["unv_val_class_consumable"],
                "price_control": d["unv_price_control"],
                "standard_price": sap_num(d["unv_standard_price"], dec)}

    def po_text_en(self, r: dict) -> str:
        if r.get("po_text_en"):
            # lines that older versions added automatically (quote reference) are left out
            text = "\n".join(ln for ln in r["po_text_en"].splitlines()
                             if not re.match(r"\s*(Quote |Manufacturer part: )", ln)) or r["po_text_en"]
        else:
            tpl = self.d.get("po_text_en_template") or "{mfr_part_no}\\n{desc_en}"
            try:
                text = tpl.replace("\\n", "\n").format(**r)
            except (KeyError, IndexError, ValueError) as exc:
                raise RowError(f"po_text_en_template in Defaults is invalid: {exc}")
        if r.get("moq") and moq_use(self.d) == "PO_TEXT" and "MOQ" not in text.upper():
            text += f"\nMOQ: {sap_num(r['moq'], self.d.get('decimal_separator', ','))} {r.get('base_uom', '').upper()}".rstrip()
        return text

    def po_text_de(self, r: dict) -> str:
        """German PO text: own column, else part no. + German description (Defaults po_text_de_template)."""
        if r.get("po_text_de"):
            return r["po_text_de"]
        if not r.get("desc_de"):
            return ""                                   # no German description -> copy of the English text
        tpl = self.d.get("po_text_de_template") or "{mfr_part_no}\\n{desc_de}"
        try:
            return tpl.replace("\\n", "\n").format(**r)
        except (KeyError, IndexError, ValueError) as exc:
            raise RowError(f"po_text_de_template in Defaults is invalid: {exc}")

    # ---------- filling ----------
    def fill_recorded(self, tab: str, values: dict) -> set:
        """Fill the fields recorded for this tab. Returns keys that were handled."""
        done = set()
        for key, rel in RECORDED_FIELDS.get(tab, []):
            if key not in values or values[key] is None:
                continue
            sid = f"{TABS}{tab}/{rel}"
            el = self.sap.find(sid)
            if el is None:
                continue
            try:
                set_value(el, values[key], kind_from_id(sid))
                done.add(key)
            except RowError:
                raise
            except Exception as exc:
                log.debug("recorded field %s: %s", key, exc)
        return done

    def fill_fallback(self, idx: ScreenIndex, specs: list[FieldSpec], values: dict, skip: set = frozenset()):
        for spec in specs:
            if spec.key in skip or spec.key not in values or values[spec.key] is None:
                continue
            el = idx.lookup(spec)
            if el is None:
                if spec.key == "min_lot_size":
                    self.warnings.append("Minimum lot size field (MRP 1) not found - MOQ not entered")
                continue
            try:
                set_value(el, values[spec.key], spec.kind)
            except RowError:
                raise
            except Exception as exc:
                log.debug("could not set %s: %s", spec.key, exc)

    def check_status(self, context: str, allow_warning: bool = False) -> str:
        for _ in range(5):
            mtype, text = self.sap.status()
            if mtype in ("E", "A"):
                raise RowError(f"{context}: SAP error: {text}")
            if mtype == "W":
                log.info("   warning (%s): %s", context, text)
                self.warnings.append(text)
                if not allow_warning:
                    return text
                self.sap.enter()
                if self.sap.status() == (mtype, text):
                    return text
                continue
            return text
        return ""

    confirm_valuation = True   # GUI review mode only pauses before the main record
    confirm_cb = None   # GUI hook: function(text) -> "save" | "skip" | "stop"

    def review_pause(self, what: str) -> bool:
        if self.confirm_cb is not None:
            ans = self.confirm_cb(what)
            if ans == "stop":
                raise UserAbort()
            return ans == "save"
        print(f"\n>>> {what}: check the data in SAP now.")
        ans = input("    [Enter] = save   s = skip this row   q = quit : ").strip().lower()
        if ans == "q":
            raise UserAbort()
        return ans != "s"

    # ---------- initial screen, views, org levels ----------
    def start_mm01(self, matnr: str = ""):
        self.step = "MM01 initial screen"
        self.sap.okcode("/nMM01")
        m = self.sap.find(ID["matnr"])
        if m is None:
            raise RowError("MM01 initial screen not found")
        m.text = matnr
        for key, sid in (("industry_sector", "industry"), ("material_type", "mat_type")):
            el = self.sap.find(ID[sid])
            if el is None:
                raise RowError(f"{key} field not found on the MM01 initial screen")
            set_value(el, self.d[key], "combo")      # accepts key (E / ERSA) or text
        mtype, text = self.sap.status()
        if mtype in ("E", "A"):
            raise RowError(f"MM01 initial screen error: {text}")

    def open_views(self, views: list[str], org_values: dict):
        self.step = "view selection / org. levels"
        if not self.sap.has_popup(1):
            self.sap.enter()                               # as recorded: Enter opens "Select View(s)"
        if not self.sap.has_popup(1):
            self.check_status("initial screen")
            btn = self.sap.find_button(0, ["Select View", "Sichtenauswahl"], areas=("tbar[1]",))
            if btn is not None:
                self.sap.press(btn)
        if self.sap.find(ID["view_table"]) is not None or self.sap.has_popup(1):
            self.set_views(views)
            if not self.sap.press_id(ID["popup_ok"]):
                self.sap.enter(1)
        # org levels popup (only shown if not saved as default) / extra popups
        for _ in range(5):
            if self.sap.has_popup(2):                      # recorded: wnd[2].close
                log.info("   SAP note (normal, also in the manual process - closed): %s", self.sap.popup_text(2))
                self.sap.find("wnd[2]").close()
                self.sap._settle()
                continue
            if self.sap.has_popup(1):
                idx = self.sap.screen_index(1)
                if idx.has("RMMG1-WERKS") or idx.has("RMMG1-BWTAR"):
                    self.fill_fallback(idx, ORG_FIELDS, org_values)
                    self.sap.enter(1)
                    if self.sap.has_popup(1) and self.sap.screen_index(1).has("RMMG1-WERKS") \
                            and not self.sap.has_popup(2):
                        raise RowError(f"Org. levels not accepted: {self.sap.status()[1]}")
                    continue
            break
        self.check_status("org levels")

    def set_views(self, views: list[str]):
        wanted = {norm(v) for v in views}
        self.sap.press_id(ID["view_deselect_all"])          # recorded: "deselect all" first
        tbl = self.sap.table(ID["view_table"], 1, ["MSICHTAUSW-DYTXT"])
        if tbl is None:
            raise RowError("View selection table not found")
        found = set()
        for t, i, absrow in self.sap.iter_table(tbl.Id):
            try:
                txt = norm(t.GetCell(i, 0).Text)
            except Exception:
                continue
            if not txt:
                continue
            want = txt in wanted
            self.sap.select_row(t, i, absrow, want)
            if want:
                found.add(txt)
        missing = wanted - found
        if missing:
            raise RowError(f"Views not found in popup: {sorted(missing)} (check 'views_main' in Defaults)")

    def verify_org_header(self, idx: ScreenIndex):
        """Org-level popup is skipped when defaults are saved - check what SAP used."""
        for name, key in (("RMMG1-WERKS", "plant"), ("RMMG1-LGNUM", "warehouse_no")):
            el = idx.get(name)
            if el is None:
                continue
            try:
                shown = el.Text.strip()
            except Exception:
                continue
            if shown and shown.lstrip("0") != self.d[key].lstrip("0"):
                raise RowError(f"SAP uses {name}={shown}, expected {self.d[key]}. "
                               "Fix the default org. levels in MM01 (or untick 'only on request').")

    # ---------- Basic data 1 -> descriptions ----------
    def maintain_descriptions(self, r: dict):
        self.step = "Additional Data - descriptions"
        if not self.sap.press_id(ID["btn_additional_data"]):
            btn = self.sap.find_button(0, ["Additional Data", "Zusatzdaten"], areas=("tbar[1]",))
            if btn is None:
                self.warnings.append("Additional Data button not found - DE/KO/ZH descriptions not set")
                return
            self.sap.press(btn)
        self.check_status("basic data 1")
        tbl = self.sap.table(ID["desc_table"], 0, ["SKTEXT-SPRAS", "SKTEXT-MAKTX"])
        if tbl is None:
            raise RowError("Description table (Additional Data) not found")
        cols = self.sap.table_columns(tbl)
        c_lang = next((i for i, c in enumerate(cols) if c.endswith("SPRAS")), 0)
        c_text = next((i for i, c in enumerate(cols) if c.endswith("MAKTX")), 1)
        wanted = [("DE", r["desc_de"])]
        for lang in self.d.get("extra_desc_languages", "KO;ZH").split(";"):
            if lang.strip():
                wanted.append((lang.strip().upper(), r["desc_en"]))
        existing, empty_rows = {}, []
        for i in range(tbl.VisibleRowCount):
            try:
                lang = tbl.GetCell(i, c_lang).Text.strip().upper()
            except Exception:
                continue
            if lang:
                existing[lang] = i
            else:
                empty_rows.append(i)
        for lang, text in wanted:
            if lang in existing:
                cell = tbl.GetCell(existing[lang], c_text)
                if cell.Changeable and cell.Text.strip() != text:
                    cell.Text = text
                continue
            if not empty_rows:
                raise RowError("No free line in the description table")
            i = empty_rows.pop(0)
            tbl.GetCell(i, c_lang).Text = lang
            tbl.GetCell(i, c_text).Text = text
        self.sap.enter()
        self.check_status("descriptions", allow_warning=True)
        if not self.sap.press_id(ID["btn_main_data"]):
            btn = self.sap.find_button(0, ["Main Data", "Hauptdaten"], areas=("tbar[1]",))
            if btn is None:
                raise RowError("'Main Data' button not found")
            self.sap.press(btn)

    # ---------- Classification ----------
    def class_table(self):
        return self.sap.table(ID["class_table"], 0, ["-CLASS"])

    def handle_class_type_popup(self) -> bool:
        for el in self.sap.walk(self.sap.find("wnd[1]/usr")):
            try:
                if el.Type in ("GuiLabel", "GuiTextField") and norm(el.Text) in ("material class", "materialklasse"):
                    el.SetFocus()
                    if not self.sap.press_id(ID["popup_ok"]):   # recorded: wnd[1]/tbar[0]/btn[0]
                        self.sap.find("wnd[1]").sendVKey(2)
                        self.sap._settle()
                    return True
            except Exception:
                continue
        return False

    # Characteristic names are matched without the "*" SAP uses to mark mandatory ones.
    # A key in CharMap / Extra characteristics may be the description ("Material Group"),
    # the technical name ("ECL_BAB168001") or both ("ECL_BAB168001 Material Group").
    @staticmethod
    def _char_key(s) -> str:
        return norm(str(s).replace("*", ""))

    def char_values(self, r: dict) -> tuple[dict[str, str], set[str]]:
        """Returns (values by key, keys that came from 'Extra characteristics')."""
        vals, extra = {}, set()
        charmap = list(self.charmap)
        if not any(k in ("machine", "lines") for _d, k in charmap):     # built-in mapping
            charmap += [(c, "lines") for c in MACHINE_CHARS]
        same_mg = yes(self.d.get("class_material_group", "N"))      # agreed 13.10.2026: leave it empty
        if same_mg and not any(k == "material_group" for _d, k in charmap):
            charmap.append((MATGROUP_CHAR, "material_group"))
        for descr, col_key in charmap:
            if col_key in ("machine", "lines"):                    # Use for (de)/(en)
                if use_for_text(r):
                    vals[self._char_key(descr)] = use_for_text(r)
            elif r.get(col_key):
                vals[self._char_key(descr)] = material_group_code(r[col_key]) if col_key == "material_group" \
                    else r[col_key]
        mg_key = self._char_key(MATGROUP_CHAR)
        for part in (r.get("extra_chars") or "").split(";"):
            if "=" in part:
                k, v = part.split("=", 1)
                if self._match_char(self._char_key(k), [mg_key]):
                    if not same_mg:
                        if v.strip():
                            self.warnings.append(f"Extra characteristic '{part.strip()}' ignored - classification "
                                                 "'Material Group' is left empty")
                        continue
                    if r.get("material_group"):
                        if v.strip() and v.strip() != material_group_code(r["material_group"]):
                            self.warnings.append(f"Extra characteristic '{part.strip()}' ignored - classification "
                                                 f"Material Group = Basic Data 1 material group {r['material_group']}")
                        continue
                if k.strip() and v.strip():
                    vals[self._char_key(k)] = v.strip()
                    extra.add(self._char_key(k))
        return vals, extra

    @staticmethod
    def _match_char(key: str, cands: list[str]) -> bool:
        parts = key.split(" ", 1)                       # "ecl_bab168001 material group" -> also "material group"
        if len(parts) == 2 and re.search(r"[_\d]", parts[0]):
            if SparePartCreator._match_char(parts[0], cands) or SparePartCreator._match_char(parts[1], cands):
                return True
        for c in cands:
            if not c:
                continue
            if key == c:
                return True
            # SAP cuts long descriptions on screen ("Manufacturer's article nu")
            if len(c) >= 12 and key.startswith(c):
                return True
        return False

    def _val_col(self, tbl) -> int:
        cols = self.sap.table_columns(tbl)
        return next((i for i, c in enumerate(cols) if c.endswith("MWERT")), 3)

    CHAR_TABSTRIP = "wnd[0]/usr/subSUBSCR_BEWERT:SAPLCTMS:5000/tabsTABSTRIP_CHAR"

    def char_tabs(self) -> list:
        """Tabs of the characteristic area ('General', ...). [] when there is no tab strip."""
        ts = self.sap.find(self.CHAR_TABSTRIP)
        if ts is None:
            return []
        try:
            return [ts.Children.ElementAt(i) for i in range(ts.Children.Count)]
        except Exception:
            return []

    def current_char_table(self):
        tbl = self.sap.find(ID["char_table"])
        if tbl is not None:
            return tbl
        return self.sap.table("", 0, ["MWERT"])            # other tab: same table, other path

    def read_char_rows(self):
        """Yield (visible_row, table, candidates, value_cell, mandatory) for every characteristic row."""
        tbl = self.current_char_table()
        if tbl is None:
            return
        cols = self.sap.table_columns(tbl)
        c_val = next((i for i, c in enumerate(cols) if c.endswith("MWERT")), 3)  # recorded: column 3
        c_names = [i for i, c in enumerate(cols) if i != c_val]
        for t, i, _ in self.sap.iter_table(tbl.Id):
            raw = []
            for c in c_names:
                try:
                    txt = t.GetCell(i, c).Text.strip()
                    if txt:
                        raw.append(txt)
                except Exception:
                    pass
            if not raw:
                continue
            cands = [self._char_key(x) for x in raw]
            if len(cands) >= 2:                       # "ECL_BAB168001 Material Group"
                cands.append(self._char_key(" ".join(raw[:2])))
            mandatory = any(x.endswith("*") for x in raw)
            yield i, t, raw, cands, t.GetCell(i, c_val), mandatory

    def char_table_summary(self) -> str:
        rows = []
        try:
            for _, _, raw, _, vcell, mand in self.read_char_rows():
                rows.append(f"{' / '.join(raw)} = {vcell.Text.strip() or '(empty)'}")
        except Exception as exc:
            rows.append(f"(could not read table: {exc})")
        return "; ".join(rows)

    def fill_characteristics(self, r: dict) -> list[str]:
        """Fill characteristic values. Returns mandatory (*) characteristics still empty."""
        vals, extra = self.char_values(r)
        if self.current_char_table() is None:
            self.warnings.append("Characteristic table not found - values not filled")
            return []
        done, open_mandatory, seen, not_taken = set(), [], [], []
        self.sap.unread_rows = 0
        tabs = self.char_tabs()
        tab_names = []
        for t_el in tabs:
            try:
                tab_names.append(t_el.Text or t_el.Name)
            except Exception:
                tab_names.append("?")
        if len(tabs) > 1:
            log.info("   characteristic tabs: %s", ", ".join(tab_names))
        for t_no in range(max(1, len(tabs))):
            if len(tabs) > 1:
                try:
                    self.char_tabs()[t_no].Select()
                    self.sap._settle()
                except Exception as exc:
                    log.info("   could not open characteristic tab %s: %s", tab_names[t_no], exc)
                    continue
            self._fill_char_page(vals, done, open_mandatory, seen, not_taken)
        if len(tabs) > 1:
            try:
                self.char_tabs()[0].Select()
                self.sap._settle()
            except Exception:
                pass
        return self._char_report(vals, extra, done, open_mandatory, seen, not_taken)

    def _fill_char_page(self, vals, done, open_mandatory, seen, not_taken):
        for i, tbl, raw, cands, vcell, mandatory in self.read_char_rows():
            key = next((k for k in vals if k not in done and self._match_char(k, cands)), None)
            seen.append(raw[-1] if raw else "?")
            log.debug("   char row: %s | value=%r | matched=%s", raw, vcell.Text, key)
            if key is not None:
                if not vcell.Changeable:
                    not_taken.append(f"{raw[-1]} (field not changeable)")
                elif not vcell.Text.strip():
                    value = vals[key]
                    maxlen = getattr(vcell, "MaxLength", 0) or 0
                    if maxlen and len(value) > maxlen:
                        if any(self._match_char(self._char_key(c), [key]) for c in MACHINE_CHARS):
                            raise RowError(f"'{raw[-1]}' allows {maxlen} characters, the text has {len(value)}: "
                                           f"'{value}' - shorten the machine name or the lines")
                        self.warnings.append(f"'{raw[-1]}' cut to {maxlen} chars")
                        value = value[:maxlen]
                    vcell.Text = value
                    try:                                    # read back - did SAP take it?
                        back = tbl.GetCell(i, self._val_col(tbl)).Text.strip()
                    except Exception:
                        back = value
                    if back.upper() != value.strip().upper():
                        try:
                            el = self.sap.find(vcell.Id)
                            el.Text = value
                            back = el.Text.strip()
                        except Exception:
                            pass
                    if back.upper() != value.strip().upper():
                        not_taken.append(f"{raw[-1]}={value}")
                    else:
                        log.info("   characteristic '%s' = %s", raw[-1], value)
                done.add(key)
            elif mandatory and not vcell.Text.strip():
                open_mandatory.append(raw[-1])

    def _char_report(self, vals, extra, done, open_mandatory, seen, not_taken):
        log.info("   class characteristics: %s", ", ".join(seen) or "(none read)")
        if getattr(self.sap, "unread_rows", 0):
            self.warnings.append(f"CHECK IN MM02: {self.sap.unread_rows} characteristic row(s) could not be reached "
                                 "(table did not scroll) - values there were not entered")
        if not_taken:
            self.warnings.append(f"CHECK IN MM02: SAP did not take characteristic value(s) {not_taken}")
        use_for = {k for k in vals if any(k == self._char_key(c) for c in MACHINE_CHARS)}
        if use_for and not (use_for & done):
            self.warnings.append(f"'Use for' NOT written: this class has no characteristic 'Use for (de)/(en)' "
                                 f"(class has: {', '.join(seen) or 'nothing readable'})")
        # CharMap entries are generic - not every class has them, that is normal.
        missing_extra = extra - done
        if missing_extra:
            self.warnings.append(f"Extra characteristics not found in this class: {sorted(missing_extra)} "
                                 f"(class has: {self.char_table_summary()})")
        return open_mandatory

    def set_class_status(self, status: str):
        tbl = self.class_table()
        cols = self.sap.table_columns(tbl)
        c_stat = next((i for i, c in enumerate(cols) if "STATU" in c), 3)       # recorded: column 3
        cell = tbl.GetCell(0, c_stat)
        if cell.Text.strip() != status:
            cell.Text = status

    def class_message(self) -> str:
        """After leaving classification: return SAP's complaint (popup or status bar), closing any popup."""
        msgs = []
        for _ in range(3):
            if not self.sap.has_popup(1) or self.sap.find(ID["save_yes"]) is not None:
                break
            msgs.append(self.sap.popup_text(1))
            self.sap.enter(1)                              # closes the message log
            if self.sap.has_popup(1) and self.sap.popup_text(1) == msgs[-1]:
                self.sap.find("wnd[1]").sendVKey(12)       # F12 = cancel
                self.sap._settle()
        mtype, text = self.sap.status()
        if mtype in ("E", "A"):
            msgs.append(text)
        return " | ".join(m for m in msgs if m)

    def press_class_next(self):
        # recorded: wnd[0]/tbar[1]/btn[8] = next screen
        if not self.sap.press_id(ID["btn_next_screen"]):
            self.sap.enter()

    def do_classification(self, r: dict, state: dict):
        self.step = "Classification"
        tbl = self.class_table()
        fallback = (self.d.get("class_status_fallback") or "").strip()
        if state["class"] == 0:
            cols = self.sap.table_columns(tbl)
            c_class = next((i for i, c in enumerate(cols) if c.endswith("-CLASS")), 0)
            cell = tbl.GetCell(0, c_class)
            if cell.Text.strip().upper() != r["class_name"].upper():
                cell.Text = r["class_name"]
            self.sap.enter()
            msg = self.class_message()
            if self.sap.table(ID["char_table"], 0, ["MWERT"]) is None:
                raise RowError(f"Class {r['class_name']} not accepted: {msg or self.sap.status()[1]}")
            if msg:
                log.info("   class message: %s", msg)
            state["class"] = 1
            return
        if state["class"] == 1:
            open_mand = self.fill_characteristics(r)
            if open_mand and fallback:
                self.set_class_status(fallback)
                state["status_set"] = True
                self.warnings.append(f"class status {fallback} (mandatory empty: {', '.join(open_mand)})")
            state["class"] = 2

        self.press_class_next()
        msg = self.class_message()
        if self.class_table() is None:                     # moved on to Purchasing
            return
        if not msg:
            mtype, text = self.sap.status()
            if mtype == "W":
                self.warnings.append(text)
                self.sap.enter()
            return
        # SAP refused: mandatory characteristics missing (e.g. "Required attribute ... was not maintained")
        if state.get("status_set") or not fallback:
            raise RowError(f"[Classification] {msg} || characteristics: {self.char_table_summary()}"
                           + ("" if fallback else " || class_status_fallback is empty in Defaults"))
        log.info("   classification incomplete -> status %s (%s)", fallback, msg)
        self.set_class_status(fallback)
        state["status_set"] = True
        self.warnings.append(f"class status {fallback}: {msg}")
        self.press_class_next()
        msg = self.class_message()
        if msg and self.class_table() is not None and yes(self.d.get("clear_rejected_char_values", "Y")):
            # SAP still refuses -> a value is not allowed (e.g. not in the characteristic's value list).
            cleared = self.clear_chars_named_in(msg)
            if cleared:
                self.warnings.append(f"CHECK IN MM02: SAP rejected value(s) {cleared} - left empty")
                log.info("   rejected characteristic values cleared: %s", cleared)
                self.press_class_next()
                msg = self.class_message()
        if msg and self.class_table() is not None:
            raise RowError(f"[Classification] still refused with status {fallback}: {msg} || "
                           f"characteristics: {self.char_table_summary()}")

    def clear_chars_named_in(self, msg: str) -> list[str]:
        """Empty the value of every characteristic that SAP names in its error message."""
        m, cleared = msg.lower(), []
        for i, tbl, raw, cands, vcell, mandatory in self.read_char_rows():
            named = any(len(c) >= 5 and c in m for c in cands) or \
                    any(len(t) >= 5 and t.lower() in m for t in raw)
            value = vcell.Text.strip()
            if named and value and vcell.Changeable:
                vcell.Text = ""
                cleared.append(f"{raw[-1]}={value}")
        return cleared

    # ---------- Purchase order text ----------
    # ---------- purchase order text ----------
    # Done exactly like the user's working recording (C48 Script101, P50 Script1_test):
    #   editor.text = "<part no.>" + vbCr + "<description>" + vbCr      (text ends with a line break)
    #   editor.setSelectionIndexes <end>, <end>                         (cursor after the text)
    #   MAKT-MAKTX.setFocus                                              (leave the editor -> SAP GUI hands
    #                                                                     the text over to SAP)
    #   btnTEAN -> new language D, copy from E -> OK
    #   (German text) ... then Enter.
    # In addition the editor is flagged as modified (ModifiedStatus = 1): SAP ignores a text editor whose
    # content was set by a script but not marked as changed - this was the most likely reason why the
    # PO text was shown on the screen but not saved.
    def _editor(self, idx: ScreenIndex | None = None):
        ed = self.sap.find(ID["po_editor"])
        if ed is None:
            eds = (idx or self.sap.screen_index(0)).shells("TextEdit")
            ed = eds[0] if eds else None
        return ed

    def _leave_editor(self):
        """Move the cursor out of the text editor (recorded: MAKT-MAKTX.setFocus)."""
        idx = self.sap.screen_index(0)
        target = idx.get("MAKT-MAKTX")
        if target is None:
            target = next((el for el in idx.inputs if getattr(el, "Changeable", False)), None)
        if target is None:
            return False
        try:
            target.SetFocus()
            try:
                target.caretPosition = 0
            except Exception:
                pass
            return True
        except Exception:
            return False

    def _write_editor(self, ed, text: str, what: str) -> bool:
        body = text.replace("\r\n", "\n").replace("\n", "\r").rstrip("\r") + "\r"   # recorded: ends with vbCr
        try:
            before = getattr(ed, "ModifiedStatus", "?")
        except Exception:
            before = "?"
        ed.Text = body
        flagged = False
        for how in ("modifiedStatusChanged", "ModifiedStatus"):   # tell SAP that the text was changed
            try:
                if how == "modifiedStatusChanged":
                    ed.modifiedStatusChanged(True)                # raises the 'text changed' event (SAP GUI API)
                else:
                    ed.ModifiedStatus = 1
                flagged = how
                break
            except Exception:
                continue
        try:
            n = len(body.rstrip("\r"))
            ed.setSelectionIndexes(n, n)                      # recorded: cursor at the end of the text
        except Exception:
            pass
        left = self._leave_editor()
        time.sleep(float(self.d.get("po_text_wait", "1.5") or 1.5))   # let SAP GUI hand the text over
        try:
            after = getattr(ed, "ModifiedStatus", "?")
        except Exception:
            after = "?"
        shown = (ed.Text or "").replace("\r", "").replace("\n", "").strip()
        log.info("   PO text %s written: %s  (changed-signal: %s, modified flag %s -> %s, cursor left editor: %s)", what,
                 body.rstrip("\r").replace("\r", " / "), flagged or "NOT available", before, after,
                 "yes" if left else "NO")
        return bool(shown)

    def po_texts(self, r: dict, idx: ScreenIndex):
        self.step = "Purchase order text"
        self.po_check = {}
        editor = self._editor(idx)
        if editor is None:
            self.warnings.append("PO text editor not found")
            return
        text_en = self.po_text_en(r)
        if not self._write_editor(editor, text_en, "EN"):
            self.warnings.append("PO text could NOT be written (editor stayed empty) - add it in MM02")
            return
        # C48 test 16.10.2026: SAP keeps the English text only after a normal screen round trip.
        # Pressing 'new language' directly after writing loses it -> confirm the screen first.
        self._confirm_po_screen()
        try:
            btn = self.sap.find(ID["po_new_lang_btn"])           # recorded: btnTEAN
            if btn is None:
                for el in self.sap.screen_index(0).all:
                    try:
                        if el.Type == "GuiButton" and (el.Name == "TEAN" or "create" in norm(el.Tooltip)):
                            btn = el
                            break
                    except Exception:
                        pass
            if btn is None:
                raise RuntimeError("'new language' button not found")
            self.sap.press(btn)
            new = self.sap.find(ID["po_lang_new"])
            if new is None:
                raise RuntimeError("Create Text popup did not open")
            set_value(new, self.d.get("po_de_language_key", "D"), "combo")
            copy_from = self.sap.find(ID["po_lang_copy_from"])
            if copy_from is not None:                              # recorded: copy from EN
                set_value(copy_from, self.d.get("po_copy_from_key", "E"), "combo")
            if not self.sap.press_id(ID["popup_ok"]):
                self.sap.enter(1)
            if self.sap.has_popup(1):
                txt = self.sap.popup_text(1)
                self.sap.find("wnd[1]").sendVKey(12)
                raise RuntimeError(txt)
            # SAP has now copied the English text into the new German text: if it is there, SAP received EN
            ed = self._editor()
            copied = (ed.Text or "").replace("\r", "").replace("\n", "").strip() if ed is not None else ""
            want = re.sub(r"\s+", "", text_en)
            self.po_check["en_received"] = bool(copied) and re.sub(r"\s+", "", copied) == want
            if self.po_check["en_received"]:
                log.info("   PO text EN received by SAP (copied into the new German text)")
            else:
                log.warning("   PO text EN was NOT received by SAP - the German copy is %s",
                            repr(copied) if copied else "EMPTY")
                self.warnings.append("PO text EN may not be saved (SAP did not receive it) - check in MM03")
                self.dump_screen("po_text_after_new_language")
            text_de = self.po_text_de(r)
            if text_de and ed is not None:
                if not self._write_editor(ed, text_de, "DE"):
                    raise RuntimeError("German text stayed empty")
            else:
                log.info("   PO text DE = copy of EN (no German description)")
        except Exception as exc:
            self.warnings.append(f"German PO text not created ({exc}) - add it in MM02")

    def _confirm_po_screen(self):
        """Round trip on the PO text view so SAP takes over the text: 'Check Screen Data' (stays on the view),
        else Enter + click back on the 'Purchase order text' tab."""
        btn = self.sap.find_button(0, ["Check Screen Data", "Bildschirmdaten prüfen", "Bildschirmdaten pruefen",
                                       "Check screen", "Prüfen"], areas=("tbar[1]",))
        how = ""
        if btn is not None:
            self.sap.press(btn)
            how = "Check Screen Data"
        else:
            tab_id = self.sap.tab_id() or "SP11"
            self.sap.enter()
            tab = self.sap.find(f"wnd[0]/usr/tabsTABSPR1/tabp{tab_id}")
            if tab is not None:
                tab.Select()
                self.sap._settle()
            how = f"Enter + back to tab {tab_id}"
        if self.sap.has_popup(1):
            txt = self.sap.popup_text(1)
            log.warning("   popup after confirming the PO text: %s", txt)
            if "blank" in txt.lower() or "leer" in txt.lower():
                self.dump_screen("po_text_blank_after_confirm")
            self.sap.find("wnd[1]").sendVKey(12)
            self.sap._settle()
        log.info("   PO text EN confirmed on the screen (%s)", how)

    def dump_screen(self, what: str):
        """Saves all field IDs of the current SAP screen next to the Excel file (for troubleshooting)."""
        folder = getattr(self, "dump_dir", None)
        if folder is None:
            return
        try:
            f = Path(folder) / f"sap_screen_{what}_{dt.datetime.now():%Y%m%d_%H%M%S}.txt"
            self.sap.dump(f)
            log.info("   screen saved for troubleshooting: %s", f.name)
        except Exception as exc:
            log.debug("screen dump failed: %s", exc)

    def verify_po_text(self, matnr: str, r: dict) -> list[str]:
        """Opens the new material in MM03 (display only) and reads the purchase order text back from SAP."""
        self.step = "PO text check in MM03"
        notes = []
        try:
            self.sap.okcode("/nMM03")
            m = self.sap.find(ID["matnr"])
            if m is None:
                return ["PO text check: MM03 not reachable"]
            m.text = matnr
            self.sap.enter()
            if self.sap.has_popup(1) and self.sap.find(ID["view_table"]) is not None:
                self.set_views(["Purchase Order Text"])
                if not self.sap.press_id(ID["popup_ok"]):
                    self.sap.enter(1)
            for _ in range(3):                                     # org levels / notes
                if self.sap.has_popup(2):
                    self.sap.find("wnd[2]").close()
                    continue
                if self.sap.has_popup(1):
                    pidx = self.sap.screen_index(1)
                    if pidx.has("RMMG1-WERKS"):
                        self.fill_fallback(pidx, ORG_FIELDS, {"plant": self.d.get("plant", "")})
                    self.sap.enter(1)
                    continue
                break
            ed = self._editor()
            if ed is None:
                self.dump_screen(f"po_text_check_{matnr}")
                return ["PO text check: PO text view not found in MM03 (screen saved)"]
            got = {}
            combo = None
            for el in self.sap.screen_index(0).all:
                try:
                    if el.Type == "GuiComboBox" and "LANGU" in el.Name.upper():
                        combo = el
                        break
                except Exception:
                    pass
            if combo is not None:
                for key, lab in (("E", "EN"), ("D", "DE")):
                    try:
                        set_value(combo, key, "combo")
                        self.sap._settle()
                        e2 = self._editor()
                        got[lab] = (e2.Text if e2 is not None else "") or ""
                    except Exception as exc:
                        got[lab] = f"? ({exc})"
            else:
                got["shown"] = ed.Text or ""
                self.dump_screen(f"po_text_check_{matnr}")
            for lab, txt in got.items():
                flat = txt.replace("\r", " ").replace("\n", " ").strip()
                ok = bool(flat) and (not r.get("mfr_part_no") or norm(r["mfr_part_no"]) in norm(flat))
                notes.append(f"PO text {lab} in SAP: {'OK' if ok else 'MISSING'}" + (f" ({flat[:60]})" if flat else ""))
                (log.info if ok else log.warning)("   PO text check MM03 %s: %s", lab, flat or "EMPTY")
            if combo is None:
                notes.append("(German PO text not checked - language field not found, screen saved)")
        except Exception as exc:
            notes.append(f"PO text check not possible ({exc})")
            self.dump_screen(f"po_text_check_{matnr}")
        finally:
            try:
                self.sap.okcode("/nMM01")
            except Exception:
                pass
        return notes

    # ---------- step 1: main record ----------
    def create_main(self, r: dict) -> str:
        values = self.main_values(r)
        self.start_mm01("")
        self.open_views([v for v in self.d["views_main"].split(";") if v.strip()],
                        {k: self.d[k] for k in ("plant", "storage_loc", "warehouse_no", "storage_type",
                                                "mrp_profile", "forecast_profile")})
        state = {"desc": False, "class": 0, "po": False}
        last, same = None, 0
        for _ in range(80):
            # ---- popups ----
            if self.sap.has_popup(1):
                if self.sap.find(ID["save_yes"]) is not None:
                    break                                      # "Last data screen reached - save?"
                if self.handle_class_type_popup():
                    continue
                txt = self.sap.popup_text(1)
                if "blank text" in txt.lower() or "leere texte" in txt.lower():
                    log.warning("   SAP: a long text is EMPTY and will be deleted: %s", txt)
                    self.dump_screen("blank_texts_popup")
                    self.warnings.append(f"SAP said a long text (PO text?) is empty: {txt}")
                else:
                    log.info("   popup: %s", txt)
                    self.warnings.append(f"popup: {txt}")
                self.sap.enter(1)
                if self.sap.has_popup(1) and self.sap.popup_text(1) == txt:
                    raise RowError(f"Stuck on popup: {txt}")
                continue

            tab = self.sap.tab_id()
            self.step = f"screen {tab or '?'}"

            # ---- classification (own screen layout, no tab strip in the IDs) ----
            if tab in ("", "SP03") and state["class"] < 3 and self.class_table() is not None:
                before = state["class"]
                self.do_classification(r, state)
                if before == 2 or state["class"] == 2:
                    if self.class_table() is None:
                        state["class"] = 3
                    else:
                        same += 1
                        if same > 3:
                            raise RowError(f"Classification does not continue: {self.sap.status()[1]}")
                continue

            # ---- normal tabs: recorded IDs first, then fallback by name/label ----
            handled = self.fill_recorded(tab, values)
            idx = self.sap.screen_index(0)
            self.fill_fallback(idx, MAIN_FIELDS, values, skip=handled)
            self.verify_org_header(idx)

            basic1 = tab == "SP01" or (idx.has("MARA-MEINS") and idx.has("MARA-MATKL") and idx.has("MARA-SPART"))
            if basic1 and not state["desc"]:
                self.maintain_descriptions(r)
                state["desc"] = True
                continue
            if (tab == "SP11" or idx.shells("TextEdit")) and not state["po"]:
                self.po_texts(r, idx)
                state["po"] = True

            self.sap.enter()
            mtype, text = self.sap.status()
            if mtype in ("E", "A"):
                raise RowError(f"[{tab}] {text}")
            if mtype == "W":
                self.warnings.append(text)
                self.sap.enter()                                # recorded: second Enter
            now = self.sap.tab_id()
            if now == tab == last and not self.sap.has_popup(1):
                same += 1
                if same >= 3:
                    raise RowError(f"Screen {tab} does not advance: {self.sap.status()[1]}")
            else:
                same = 0
            last = tab
        else:
            raise RowError("Too many screens - aborted")

        # ---- save ----
        if self.dry_run:
            self._cancel_popup()
            log.info("   DRY RUN - all screens filled, not saved")
            self.sap.okcode("/nMM01")
            return "DRYRUN"
        if self.confirm:
            self._cancel_popup()
            similar = [w for w in self.warnings if "similar" in w.lower()]
            if not self.review_pause(f"Ready to save: {r['desc_en']}\n"
                                     f"Class {r['class_name']} = {r.get('class_keyword') or '?'}"
                                     + ("\n\nCHECK - similar parts already in SAP:\n  " + "\n  ".join(similar[:6])
                                        if similar else "")):
                self.sap.okcode("/nMM01")
                raise RowError("skipped by user before save")
            self.sap.press_id(ID["save"])
        else:
            self.sap.press_id(ID["save_yes"])                   # recorded: SPOP-OPTION1
        self._confirm_save_popups()
        mtype, text = self.sap.status()
        m = re.search(r"\b(\d{5,18})\b", text or "")
        if mtype in ("E", "A") or not m:
            hint = ""
            if "ZMDMVAL2CLASS" in (text or "").upper():
                hint = (" -> the CLASS does not fit the valuation class (spare part 3040 / consumable 3041): "
                        "choose another class for this part (e.g. one that worked before) and run the row again")
            raise RowError(f"Save failed / no material number in status bar: {text!r}{hint}")
        return m.group(1)

    def _cancel_popup(self):
        if self.sap.press_id(ID["save_cancel"]) or self.sap.press_id("wnd[1]/tbar[0]/btn[12]"):
            return
        w = self.sap.find("wnd[1]")
        if w is not None:
            w.sendVKey(12)

    def _confirm_save_popups(self):
        for _ in range(3):
            if not self.sap.has_popup(1):
                return
            if not self.sap.press_id(ID["save_yes"]):
                self.sap.enter(1)

    # ---------- steps 2/3: valuation types ----------
    def create_valuation_type(self, r: dict, matnr: str, which: str):
        self.step = f"valuation type {which}"
        val_type = self.d["new_val_type"] if which == "NEW" else self.d["unv_val_type"]
        self.start_mm01(matnr)
        try:
            self.open_views([v for v in self.d["views_valuation"].split(";") if v.strip()],
                            {"plant": self.d["plant"], "val_type": val_type})
        except RowError as exc:
            msg = norm(str(exc))
            if ("already" in msg and "maintained" in msg) or ("bereits" in msg and "gepflegt" in msg):
                log.info("   %s already exists in SAP - nothing to do", which)
                self.sap.okcode("/nMM01")
                return
            raise
        for _ in range(3):
            if self.sap.has_popup(1) and self.sap.find(ID["save_yes"]) is None:
                log.info("   popup: %s", self.sap.popup_text(1))
                self.sap.enter(1)
        values = self.valuation_values(r, which)
        tab = self.sap.tab_id() or "SP24"
        handled = self.fill_recorded(tab, values)
        idx = self.sap.screen_index(0)
        if "valuation_class" not in handled and idx.lookup(VALUATION_CLASS_SPEC) is None:
            raise RowError(f"{which}: Accounting 1 not reached ({self.sap.status()[1]})")
        self.fill_fallback(idx, MAIN_FIELDS, values, skip=handled)
        self.sap.enter()
        self.check_status(f"{which} accounting 1", allow_warning=True)   # UNV: recorded 2x Enter
        if self.sap.find(ID["save_yes"]) is None and not self.sap.has_popup(1):
            self.sap.enter()                                         # reach "last screen" popup
            self.check_status(f"{which} accounting 1", allow_warning=True)
        if self.dry_run:
            self.sap.okcode("/nMM01")
            return
        if self.confirm and self.confirm_valuation:
            self._cancel_popup()
            if not self.review_pause(f"Valuation type {which}: {r['desc_en']}"):
                self.sap.okcode("/nMM01")
                raise RowError(f"{which} skipped by user before save")
            self.sap.press_id(ID["save"])
        elif not self.sap.press_id(ID["save_yes"]):
            self.sap.press_id(ID["save"])
        self._confirm_save_popups()
        mtype, text = self.sap.status()
        if mtype in ("E", "A"):
            raise RowError(f"{which}: save failed: {text}")
        log.info("   %s: %s", which, text)


# ==========================================================================
# 8. Excel I/O and validation
# ==========================================================================
# ==========================================================================
# 7b. Duplicate check in SAP (MM03 -> F4 search help, read only)
# ==========================================================================
class DuplicateChecker:
    """Looks for existing materials the same way people do by hand:
    MM03 -> F4 on 'Material' -> search by manufacturer part number / by description.
    The search-help tab and fields are found by their labels (EN + DE)."""

    TAB_MFR = ["manufacturer part", "mfr part", "mfr. part", "herstellerteil", "manufacturer parts"]
    TAB_DESC = ["by description", "material description", "materialkurztext", "bezeichnung", "description"]
    FIELD_MFR = ["manufacturer part number", "mfr part number", "mfr part no", "manufacturer part no",
                 "herstellerteilenummer", "herstellerteilenr"]
    FIELD_DESC = ["material description", "materialkurztext", "description", "bezeichnung"]
    FIELD_LANG = ["language", "language key", "sprache", "sprachenschlüssel"]
    NO_HITS = ["no values", "keine werte", "no entries", "keine einträge"]

    def __init__(self, sap: "Sap", defaults: dict):
        self.sap, self.d = sap, defaults

    # ---- helpers -----------------------------------------------------
    @staticmethod
    def alnum(s: str) -> str:
        return re.sub(r"[^0-9A-Z]", "", (s or "").upper())

    @staticmethod
    def chunks(part: str) -> list[str]:
        """'320-A247-M01-108' -> 320 A 247 M 01 108; '6005ZZ' -> 6005 ZZ (letters and digits apart)."""
        return re.findall(r"[0-9]+|[A-Za-z]+", part or "")

    @classmethod
    def part_patterns(cls, part: str) -> list[str]:
        part = (part or "").strip()
        ch = cls.chunks(part)
        pats = [part]
        if len(ch) > 1:                           # also finds 320A247M01108, 320 A247, 6005 ZZ, 6005-ZZ ...
            pats.append("*".join(ch))
        return list(dict.fromkeys(p for p in pats if p))

    @staticmethod
    def desc_pattern(desc: str) -> str | None:
        words = [w for w in re.findall(r"[0-9A-Za-zÄÖÜäöüß]{3,}", desc or "")][:2]
        return ("*" + "*".join(words) + "*") if len(words) >= 2 else None

    def _close_popups(self):
        for _ in range(4):
            if not self.sap.has_popup(1):
                break
            for w in (3, 2, 1):
                if self.sap.has_popup(w):
                    self.sap.find(f"wnd[{w}]").sendVKey(12)
                    self.sap._settle()
                    break

    def _label_for(self, field, siblings) -> str:
        try:
            lbl = field.LeftLabel.Text
            if lbl:
                return lbl
        except Exception:
            pass
        m = re.search(r"\[(\d+),\d+\]$", field.Id)       # step-loop field: same row index
        if m:
            for s in siblings:
                if s is field:
                    continue
                if re.search(rf"\[{m.group(1)},\d+\]$", s.Id) and s.Type in ("GuiLabel", "GuiTextField") \
                        and "SELFLD_TAB-LOW" not in s.Id and "SELFLD_TAB-HIGH" not in s.Id:
                    try:
                        if s.Text.strip():
                            return s.Text
                    except Exception:
                        pass
        return ""

    # ---- one search --------------------------------------------------
    def search(self, tab_words: list[str], field_words: list[str], value: str) -> list[dict]:
        """Returns hit rows [{'matnr':..., 'cells': [...], 'text': ...}] ([] = nothing found)."""
        self.sap.okcode("/nMM03")
        mat = self.sap.find(ID["matnr"])
        if mat is None:
            raise RowError("duplicate check: MM03 initial screen not found")
        mat.text = ""
        mat.SetFocus()
        self.sap.find("wnd[0]").sendVKey(4)                  # F4
        self.sap._settle()
        if not self.sap.has_popup(1):
            raise RowError("duplicate check: F4 search help did not open in MM03")
        # choose the tab
        tabstrip = next((e for e in self.sap.walk(self.sap.find("wnd[1]/usr")) if e.Type == "GuiTabStrip"), None)
        if tabstrip is not None:
            kids = tabstrip.Children
            tabs = [kids.ElementAt(i) for i in range(kids.Count)]
            target = next((t for w in tab_words for t in tabs if w in norm(t.Text)), None)
            if target is None:
                names = ", ".join(t.Text for t in tabs)
                self._close_popups()
                raise RowError(f"duplicate check: no search tab like {tab_words[0]!r} (tabs: {names})")
            target.Select()
            self.sap._settle()
        # find the selection field by its label
        elems = self.sap.walk(self.sap.find("wnd[1]/usr"))
        inputs = [e for e in elems if e.Type in ("GuiTextField", "GuiCTextField")]
        field = None
        for e in inputs:
            lbl = norm(self._label_for(e, elems))
            if any(lbl == w or lbl.startswith(w) for w in field_words):
                field = e
                break
        if field is None:
            labels = [self._label_for(e, elems) for e in inputs]
            self._close_popups()
            raise RowError(f"duplicate check: field {field_words[0]!r} not found (fields: {labels})")
        field.text = value
        for e in inputs:                                         # clear language / other filters
            if e is field:
                continue
            lbl = norm(self._label_for(e, elems))
            if any(lbl.startswith(w) for w in self.FIELD_LANG):
                try:
                    e.text = ""
                except Exception:
                    pass
            if "MAXRECORDS" in e.Id.upper() or "maximum" in lbl or "trefferzahl" in lbl:
                e.text = self.d.get("duplicate_max_hits", "500")
        self.sap.enter(1)
        rows = self._read_hits()
        if not rows and not self.sap.has_popup(1):
            # exactly ONE hit: SAP often takes it over into the Material field and closes the search help
            m = self.sap.find(ID["matnr"])
            val = (m.Text.strip() if m is not None else "")
            if re.fullmatch(r"0*\d{5,18}", val):
                rows = [{"matnr": val.lstrip("0") or val, "cells": [val],
                         "text": f"{val} (the only hit - SAP took it over directly)"}]
        self._close_popups()
        self.sap.okcode("/n")
        log.info("   searched %s '%s': %s", "part no." if field_words is self.FIELD_MFR else "description",
                 value, ", ".join(h["matnr"] for h in rows[:8]) + (" ..." if len(rows) > 8 else "") if rows else "no hit")
        return rows

    def _read_hits(self) -> list[dict]:
        if not self.sap.has_popup(1):
            return []
        elems = self.sap.walk(self.sap.find("wnd[1]/usr"))
        if any("SELFLD_TAB-LOW" in e.Id for e in elems):          # still the selection screen
            mtype, text = self.sap.status()
            if text and not any(w in norm(text) for w in self.NO_HITS):
                log.debug("duplicate check: %s", text)
            return []
        grid = next((e for e in elems if e.Type == "GuiShell" and getattr(e, "SubType", "") == "GridView"), None)
        rows = []
        if grid is not None:                                     # ALV grid hit list
            cols = [grid.ColumnOrder.ElementAt(i) for i in range(grid.ColumnOrder.Count)]
            for r in range(grid.RowCount):
                cells = [str(grid.GetCellValue(r, c)).strip() for c in cols]
                rows.append(cells)
        else:                                                    # classic list: lbl[x,y]
            by_y: dict[int, list[tuple[int, str]]] = {}
            for e in elems:
                m = re.search(r"lbl\[(\d+),(\d+)\]$", e.Id)
                if m and e.Type == "GuiLabel":
                    by_y.setdefault(int(m.group(2)), []).append((int(m.group(1)), e.Text.strip()))
            rows = [[t for _, t in sorted(v)] for _, v in sorted(by_y.items())]
        hits = []
        for cells in rows:
            matnr = next((c for c in cells if re.fullmatch(r"0*\d{5,18}", c)), None)
            if matnr:
                hits.append({"matnr": matnr.lstrip("0") or matnr, "cells": cells, "text": " | ".join(cells)})
        return hits

    # ---- full check for one Excel row --------------------------------
    def check(self, r: dict) -> tuple[list[str], list[str]]:
        """Returns (reasons to STOP, warnings). 2-3 F4 searches per part."""
        stop, warn = [], []
        mode_part = self.d.get("duplicate_check_part_no", "STOP").upper()
        mode_desc = self.d.get("duplicate_check_description", "STOP").upper()
        mode_sim = self.d.get("duplicate_check_similar_description", "WARN").upper()
        supplier = (r.get("manufacturer_no") or "").strip().lstrip("0")
        seen: set[str] = set()

        def add(kind_mode: str, text: str, matnr: str):
            if matnr in seen:
                return
            seen.add(matnr)
            (stop if kind_mode == "STOP" else warn).append(text)

        part = (r.get("mfr_part_no") or "").strip()
        part_key = self.alnum(part)

        # 1) manufacturer part number: exact, then separator-tolerant (320*A247*M01*108, 6005*ZZ)
        if mode_part != "OFF" and part:
            found = False
            for pat in self.part_patterns(part):
                hits = self.search(self.TAB_MFR, self.FIELD_MFR, pat)
                for h in hits:
                    same_part = pat == part or any(self.alnum(c) == part_key for c in h["cells"]) or len(h["cells"]) == 1
                    same_sup = bool(supplier) and any(c.lstrip("0") == supplier for c in h["cells"])
                    if same_part:
                        add(mode_part, f"{h['matnr']} (same Mfr Part Number{' + same supplier' if same_sup else ''})",
                            h["matnr"])
                    else:
                        add("WARN", f"{h['matnr']} similar Mfr Part Number: {h['text'][:80]}", h["matnr"])
                if hits:
                    found = True
                    break
            # 1a) separators unknown inside digit/letter runs (320A272M04101 vs 320-A272-M04-101): allow one
            #     between every character, keep only hits whose letters+digits are exactly the same
            if not found and len(part_key) >= 8:
                for h in self.search(self.TAB_MFR, self.FIELD_MFR, "*".join(part_key)):
                    if len(h["cells"]) == 1 or any(self.alnum(c) == part_key for c in h["cells"]):
                        add(mode_part, f"{h['matnr']} (same Mfr Part Number, written differently: {h['text'][:60]})",
                            h["matnr"])
                        found = True
            # 1b) nothing yet: part number as part of a longer one (6005ZZ -> 6005ZZ-C3) = similar, warning only
            if not found and len(part_key) >= 4:
                ch = self.chunks(part)
                for h in self.search(self.TAB_MFR, self.FIELD_MFR, "*" + "*".join(ch) + "*"):
                    add("WARN", f"{h['matnr']} similar Mfr Part Number: {h['text'][:80]}", h["matnr"])
            # 1c) older parts often have the part number only in the DESCRIPTION ('SPRING BUY12-55')
            if len(part_key) >= 5:
                ch = self.chunks(part)
                for h in self.search(self.TAB_DESC, self.FIELD_DESC, "*" + "*".join(ch) + "*"):
                    words = [w for c in h["cells"] if c != h["matnr"] for w in re.split(r"[\s,;/()]+", c)]
                    if len(h["cells"]) == 1 or any(self.alnum(w) == part_key for w in words):
                        add(mode_part, f"{h['matnr']} (part number {part} in its description: {h['text'][:60]})",
                            h["matnr"])
                    else:                                       # 6201ZZ vs 'BEARING 6201ZZ-C3' -> only similar
                        add("WARN", f"{h['matnr']} similar part number in description: {h['text'][:60]}", h["matnr"])
        # 2) description: one search with the first two words, then sort hits into same / similar
        desc = r.get("desc_en", "")
        if (mode_desc != "OFF" or mode_sim != "OFF") and desc:
            pat = self.desc_pattern(desc) or desc
            hits = self.search(self.TAB_DESC, self.FIELD_DESC, pat)
            similar = 0
            for h in hits:
                text = next((c for c in h["cells"] if c != h["matnr"] and re.search(r"[A-Za-z]", c)), "")
                if len(h["cells"]) == 1 and mode_desc != "OFF":       # the only hit, text not visible -> be safe
                    add(mode_desc, f"{h['matnr']} (the only material matching '{pat}' - check it in MM03)", h["matnr"])
                    continue
                if any(norm(c) == norm(desc) for c in h["cells"]):
                    if mode_desc != "OFF":
                        add(mode_desc, f"{h['matnr']} (same description)", h["matnr"])
                elif mode_sim != "OFF" and h["matnr"] not in seen:
                    similar += 1
                    if similar <= 5:
                        add(mode_sim, f"{h['matnr']} similar: {text}", h["matnr"])
            if similar > 5:
                warn.append(f"... and {similar - 5} more with a similar description")
        return stop, warn


# ==========================================================================
# 8a. Class master list (Material_Code.xlsx)
# ==========================================================================
CLASS_RE = re.compile(r"ECL[\s_\-]*B[\s_\-]*(\d{8})", re.IGNORECASE)
CLASS_SHEET = "Classes"


class ClassList:
    """The allowed SAP classes: code -> keyword (e.g. ECL_B_23170450 -> CHAIN WHEEL)."""

    def __init__(self, entries: dict[str, str], source: str):
        self.entries = entries
        self.source = source
        self._by_keyword = {norm(k): c for c, k in entries.items()}

    def __len__(self):
        return len(self.entries)

    def keyword(self, code: str) -> str:
        return self.entries.get(code, "")

    @staticmethod
    def pick_text(code: str, keyword: str) -> str:
        """Text shown in the Excel dropdown - keyword first so people can find it."""
        return f"{keyword}  |  {code}"

    @classmethod
    def from_sheet(cls, ws, source: str) -> "ClassList":
        """Reads any sheet with the headers 'Keyword' and 'Class' (Material_Code.xlsx or our Classes sheet)."""
        rows = ws.iter_rows(values_only=True)
        header = None
        for row in rows:                                  # header may not be in row 1
            cells = [norm(c) for c in row]
            if "class" in cells and "keyword" in cells:
                header = cells
                break
        if header is None:
            raise SystemExit(f"Class list {source}: no columns 'Keyword' and 'Class' found")
        ik, ic = header.index("keyword"), header.index("class")
        entries = {}
        for row in rows:
            if not row or len(row) <= max(ik, ic):
                continue
            m = CLASS_RE.search(cell_str(row[ic]))
            if m:
                entries[f"ECL_B_{m.group(1)}"] = cell_str(row[ik])
        if not entries:
            raise SystemExit(f"Class list {source} contains no classes")
        return cls(entries, source)

    @classmethod
    def from_file(cls, path: Path) -> "ClassList":
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            last_err = None
            for ws in wb.worksheets:
                try:
                    return cls.from_sheet(ws, path.name)
                except SystemExit as exc:
                    last_err = exc
            raise last_err or SystemExit(f"Class list {path.name} is empty")
        finally:
            wb.close()

    def resolve(self, raw: str, description: str = "") -> tuple[str | None, str]:
        """Returns (valid class code, '') or (None, error text with suggestions)."""
        text = (raw or "").strip()
        if not text:
            return None, "Class is empty"
        m = CLASS_RE.search(text)
        if m is None and re.fullmatch(r"\d{8}", text):           # only the 8 digits typed
            m = CLASS_RE.search(f"ECL_B_{text}")
        if m is None:                                             # keyword typed instead of code
            code = self._by_keyword.get(norm(text))
            if code:
                return code, ""
            return None, f"Class '{text}' is not a class code (ECL_B_ + 8 digits){self._suggest(text, description)}"
        code = f"ECL_B_{m.group(1)}"
        if code in self.entries:
            # the dropdown text contains the keyword too - make sure it belongs to this code
            rest = norm(CLASS_RE.sub("", text).replace("|", " "))
            if rest and rest not in norm(self.entries[code]) and norm(text) != norm(code):
                kw_code = self._by_keyword.get(rest)
                if kw_code and kw_code != code:
                    return None, (f"Class cell mixes two classes: '{text}' "
                                  f"({code} is {self.entries[code]}, {rest.upper()} is {kw_code})")
            return code, ""
        return None, f"Class {code} is not in the class list ({self.source}){self._suggest(code, description)}"

    def _suggest(self, wrong: str, description: str) -> str:
        import difflib
        tips = []
        digits = re.sub(r"\D", "", wrong)
        if len(digits) >= 6:                                      # typo in the number
            near = difflib.get_close_matches(digits, [c[6:] for c in self.entries], n=3, cutoff=0.75)
            tips += [f"ECL_B_{d}" for d in near]
        words = {w for w in re.findall(r"[A-Za-z]{4,}", f"{wrong} {description}".upper())}
        if words:                                                 # keyword match with the description
            scored = sorted(((sum(w in k.upper() for w in words), c) for c, k in self.entries.items()),
                            reverse=True)
            tips += [c for s, c in scored[:3] if s > 0]
        tips = list(dict.fromkeys(tips))[:4]
        if not tips:
            return ""
        return ". Did you mean: " + ", ".join(f"{c} ({self.entries[c]})" for c in tips)


def find_class_list_file(setting: str, excel_path: Path) -> Path | None:
    if not setting:
        return None
    p = Path(setting)
    candidates = [p] if p.is_absolute() else [excel_path.parent / p, Path(__file__).resolve().parent / p]
    return next((c for c in candidates if c.exists()), None)


def parts_sheet_name(wb, path: Path) -> str:
    """Sheet 'Parts' (spelling/capitals/spaces tolerated). Clear message when the file is not a parts Excel."""
    for name in wb.sheetnames:
        if name.strip().lower() in ("parts", "part", "teile"):
            return name
    names = wb.sheetnames
    if "To fill" in names:
        what = "a 'To fill' file - drop it on tab A (or 'Import filled To fill file') instead of choosing it here"
    elif "Lines" in names and "Documents" in names:
        what = "a quote extraction (Quotes_extracted) - open it in tab A with 'Open earlier extraction'"
    elif "Spare Parts List" in names:
        what = "a supplier spare part list - not a parts Excel"
    else:
        what = f"not a parts Excel (its sheets: {', '.join(names[:6])})"
    raise SystemExit(f"{Path(path).name} is {what}.\n\nIn tab B, step 1, choose the parts Excel "
                     f"(SP_input_template.xlsx or your copy of it - it has the sheets Parts, Defaults, CharMap).")


def is_parts_file(path: Path) -> tuple[bool, str]:
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        try:
            parts_sheet_name(wb, path)
            ok, msg = "Defaults" in wb.sheetnames, ""
            if not ok:
                msg = f"{Path(path).name} has a Parts sheet but no Defaults sheet - use SP_input_template.xlsx."
        finally:
            wb.close()
        return ok, msg
    except SystemExit as exc:
        return False, str(exc)
    except Exception as exc:
        return False, f"Cannot open {Path(path).name}: {exc}"


class Workbook:
    def __init__(self, path: Path):
        self.path = path
        self.wb = openpyxl.load_workbook(path)
        self.ws = self.wb[parts_sheet_name(self.wb, path)]
        header = [cell_str(c.value) for c in self.ws[1]]
        self.col = {}
        for key, head, _ in PART_COLUMNS:
            if head not in header:
                raise SystemExit(f"Column '{head}' missing in sheet 'Parts' - use the v2 template")
            self.col[key] = header.index(head) + 1
        self.optional = {}
        for key, head in OPTIONAL_COLUMNS:                   # "..., e.g. ..." part may differ between versions
            stems = {_head_stem(head)} | set(OPTIONAL_ALIASES.get(key, []))
            hit = next((i for i, h in enumerate(header) if h == head or (h and _head_stem(h) in stems)), None)
            if hit is not None:
                self.optional[key] = hit + 1
        self.defaults = {cell_str(r[0]): cell_str(r[1])
                         for r in self.wb["Defaults"].iter_rows(min_row=2, values_only=True) if r and r[0]}
        self.charmap = []
        if "CharMap" in self.wb.sheetnames:
            h2k = {norm(h): k for k, h, _ in PART_COLUMNS}
            h2k.update({norm(h): k for k, h in OPTIONAL_COLUMNS})
            h2k.update({norm(_head_stem(h)): k for k, h in OPTIONAL_COLUMNS})
            h2k.update({norm(a): k for k, al in OPTIONAL_ALIASES.items() for a in al})
            for row in self.wb["CharMap"].iter_rows(min_row=2, values_only=True):
                if row and row[0] and row[1] and (norm(row[1]) in h2k or norm(_head_stem(cell_str(row[1]))) in h2k):
                    self.charmap.append((cell_str(row[0]), h2k.get(norm(row[1])) or h2k[norm(_head_stem(cell_str(row[1])))]))
        self.classes, self.class_note = self._load_classes()

    def _load_classes(self) -> tuple[ClassList | None, str]:
        """Master file (Defaults: class_list_file) first; the 'Classes' sheet in this workbook as backup.
        When the master file is found, the Classes sheet (used by the Excel dropdown) is refreshed from it."""
        setting = self.defaults.get("class_list_file", "Material_Code.xlsx")
        master = find_class_list_file(setting, self.path)
        if master is not None:
            cl = ClassList.from_file(master)
            if self.sheet_classes() != cl.entries:
                self.write_class_sheet(cl)
                return cl, f"class list {master.name}: {len(cl)} classes (Excel dropdown updated)"
            return cl, f"class list {master.name}: {len(cl)} classes"
        if CLASS_SHEET in self.wb.sheetnames:
            cl = ClassList.from_sheet(self.wb[CLASS_SHEET], f"sheet '{CLASS_SHEET}'")
            return cl, (f"class list file '{setting}' not found - using the copy in sheet '{CLASS_SHEET}' "
                        f"({len(cl)} classes)")
        return None, f"class list file '{setting}' not found and no '{CLASS_SHEET}' sheet"

    def sheet_classes(self) -> dict[str, str]:
        if CLASS_SHEET not in self.wb.sheetnames:
            return {}
        try:
            return ClassList.from_sheet(self.wb[CLASS_SHEET], CLASS_SHEET).entries
        except SystemExit:
            return {}

    def write_class_sheet(self, cl: "ClassList"):
        if CLASS_SHEET in self.wb.sheetnames:
            ws = self.wb[CLASS_SHEET]
            ws.delete_rows(1, ws.max_row)
        else:
            ws = self.wb.create_sheet(CLASS_SHEET)
        ws.append(["Pick list", "Class", "Keyword"])
        for code, kw in sorted(cl.entries.items(), key=lambda e: e[1].upper()):
            ws.append([ClassList.pick_text(code, kw), code, kw])
        ws.column_dimensions["A"].width = 60
        ws.column_dimensions["B"].width = 18
        ws.column_dimensions["C"].width = 45

    def rows(self):
        for rnum in range(2, self.ws.max_row + 1):
            r = {k: cell_str(self.ws.cell(rnum, c).value) for k, c in self.col.items()}
            for k, _ in OPTIONAL_COLUMNS:
                r[k] = cell_str(self.ws.cell(rnum, self.optional[k]).value) if k in self.optional else ""
            if any(r[k] for k in r if k not in OUTPUT_KEYS):
                yield rnum, r

    def write_material_group_dropdown(self, groups: dict[str, str]):
        """Sheet 'Material groups' + dropdown '3602 - Machine element' on the material group column."""
        from openpyxl.worksheet.datavalidation import DataValidation
        want = [[material_group_pick(k), k, v] for k, v in groups.items()]
        ws = self.wb["Material groups"] if "Material groups" in self.wb.sheetnames else self.wb.create_sheet("Material groups")
        have = [[cell_str(c) for c in r[:3]] for r in ws.iter_rows(min_row=2, values_only=True) if r and r[0]]
        if have != want:
            ws.delete_rows(1, ws.max_row)
            ws.append(["Pick list", "Material group", "Meaning"])
            for row in want:
                ws.append(row)
            ws.column_dimensions["A"].width, ws.column_dimensions["C"].width = 36, 34
        col = self.ws.cell(1, self.col["material_group"]).column_letter
        rng = f"{col}2:{col}1000"
        for dv in list(self.ws.data_validations.dataValidation):      # replace an older rule on this column
            if str(dv.sqref) == rng or "Material groups" in str(dv.formula1):
                self.ws.data_validations.dataValidation.remove(dv)
        dv = DataValidation(type="list", formula1=f"='Material groups'!$A$2:$A${len(want) + 1}", allow_blank=True,
                            showErrorMessage=True, errorStyle="warning", errorTitle="Material group",
                            error="Maintenance spare parts use only " + ", ".join(groups) + ".",
                            promptTitle="Material group", showInputMessage=True,
                            prompt="\n".join(f"{k} {v}" for k, v in groups.items())[:255])
        self.ws.add_data_validation(dv)
        dv.add(rng)

    def write_use_for_sheet(self, lines: "ToolLines"):
        """Sheet 'Use for list' (copy of Tool_lines.xlsx) + dropdown on the Use for column (typing stays allowed)."""
        from openpyxl.worksheet.datavalidation import DataValidation
        want = [[k, v] for k, v in sorted(lines.items())]
        ws = self.wb["Use for list"] if "Use for list" in self.wb.sheetnames else self.wb.create_sheet("Use for list")
        have = [[cell_str(c) for c in r[:2]] for r in ws.iter_rows(min_row=2, values_only=True) if r and r[0]]
        if have != [[cell_str(a), cell_str(b)] for a, b in want]:
            ws.delete_rows(1, ws.max_row)
            ws.append(["Use for (line or name)", "Meaning"])
            for row in want:
                ws.append(row)
            ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 24, 50
        if "Machines" in self.wb.sheetnames:                    # sheet of versions before 4.22
            del self.wb["Machines"]
        col = self.ws.cell(1, self.optional["lines"]).column_letter
        rng = f"{col}2:{col}1000"
        dvs = self.ws.data_validations.dataValidation
        for dv in list(dvs):
            if str(dv.sqref) == rng:
                dvs.remove(dv)
        dv = DataValidation(type="list", formula1=f"='Use for list'!$A$2:$A${len(want) + 1}", allow_blank=True,
                            showErrorMessage=False, showInputMessage=True, promptTitle="Use for",
                            prompt="Pick a line or type several: DSM; ECP; FET  -  or one name (HIRATA, HIRATA MAG, "
                                   "TECHSENSE, TCM, MIRLE)  -  or N/A if nothing fits. Max. 30 characters.")
        self.ws.add_data_validation(dv)
        dv.add(rng)

    def ensure_optional(self, key: str) -> int:
        """Add an optional column (e.g. MOQ) to an older Parts sheet. Returns its column number."""
        if key not in self.optional:
            head = dict(OPTIONAL_COLUMNS)[key]
            last = max(c.column for c in self.ws[1] if cell_str(c.value)) + 1
            c = self.ws.cell(1, last, head)
            src = self.ws.cell(1, self.col["reorder_point"])
            c.font, c.fill, c.alignment, c.border = copy(src.font), copy(src.fill), copy(src.alignment), copy(src.border)
            self.ws.column_dimensions[c.column_letter].width = 14
            self.optional[key] = last
        return self.optional[key]

    def write(self, rnum: int, **vals):
        fills = {OK: "C6EFCE", "ERROR": "FFC7CE", "DRYRUN": "FFEB9C", "PARTIAL": "FFEB9C", "DUPLICATE": "F8CBAD"}
        for k, v in vals.items():
            c = self.ws.cell(rnum, self.col[k])
            c.value = v
            if k == "out_status":
                c.fill = PatternFill("solid", fgColor=fills[v]) if v in fills else PatternFill(fill_type=None)

    # ---- tool suggestions in yellow cells (German description, class) --------
    # A suggestion is written into the cell, coloured yellow and carries a note "AUTO-<KEY>: <value>".
    # It counts as confirmed when the user edits the value, removes the yellow, or clicks Accept.
    MARKS = {"desc_de": "AUTO-DE", "class_name": "AUTO-CLASS"}
    DE_MARK = MARKS["desc_de"]
    YELLOW = "FFFF00"

    def mark_suggestion(self, rnum: int, key: str, value: str, why: str):
        c = self.ws.cell(rnum, self.col[key])
        c.value = value
        c.fill = PatternFill("solid", fgColor=self.YELLOW)
        c.comment = Comment(f"{self.MARKS[key]}: {value}\nSuggested by the tool ({why}).\n"
                            "Check it. Then either edit it or remove the yellow colour "
                            "(or use 'Accept suggestions' in the window).", "SAP Spare Part Creator",
                            width=320, height=120)

    def suggestion_status(self, rnum: int, key: str) -> str:
        """'pending' = not yet confirmed, 'edited' / 'accepted' = confirmed, '' = no suggestion."""
        c = self.ws.cell(rnum, self.col[key])
        mark = self.MARKS[key]
        com = c.comment.text if c.comment else ""
        if not com.startswith(mark):
            return ""
        yellow = c.fill is not None and c.fill.fill_type == "solid" and \
            str(c.fill.fgColor.rgb or "").upper().endswith(self.YELLOW)
        suggested = com.split("\n", 1)[0][len(mark) + 2:]
        if not yellow:
            return "accepted"
        return "pending" if cell_str(c.value) == suggested.strip() else "edited"

    def accept_suggestion(self, rnum: int, key: str):
        c = self.ws.cell(rnum, self.col[key])
        c.fill = PatternFill(fill_type=None)
        c.comment = None

    # German description (kept for compatibility)
    def mark_de_suggestion(self, rnum: int, text: str, source: str, note: str):
        how = {"learned": "same text confirmed before", "glossary": "AT&S glossary", "ai": "local AI model",
               "glossary+partial": "glossary, INCOMPLETE"}.get(source, source)
        self.mark_suggestion(rnum, "desc_de", text, f"{how}. {note}".strip())

    def de_status(self, rnum: int) -> str:
        return self.suggestion_status(rnum, "desc_de")

    def accept_de(self, rnum: int):
        self.accept_suggestion(rnum, "desc_de")

    def pending_suggestions(self, rnum: int) -> list[str]:
        return [k for k in self.MARKS if self.suggestion_status(rnum, k) == "pending"]

    def save(self):
        try:
            self.wb.save(self.path)
        except PermissionError:
            alt = self.path.with_name(self.path.stem + "_results.xlsx")
            self.wb.save(alt)
            log.warning("Workbook is open in Excel - results written to %s", alt.name)


REQUIRED_DEFAULTS = [
    "industry_sector", "material_type", "plant", "storage_loc", "warehouse_no", "storage_type",
    "mrp_profile", "forecast_profile", "division", "xplant_status", "item_cat_group",
    "purchasing_group", "plant_status", "batch_managed", "purch_value_key", "mrp_type",
    "mrp_controller", "lot_size", "rounding_value", "prod_stor_loc", "ep_stor_loc",
    "stock_det_grp", "consignment_special_proc", "availability_check", "hist_periods",
    "forecast_periods", "profit_center", "stock_removal", "stock_placement",
    "storage_section_ind", "valuation_category", "price_control", "val_class_new",
    "val_class_consumable", "do_not_cost", "origin_group", "material_origin", "new_val_type",
    "new_price_control", "unv_val_type", "unv_price_control", "unv_val_class_new",
    "unv_val_class_consumable", "unv_standard_price", "class_status_fallback",
    "views_main", "views_valuation",
]


def moq_use(d: dict) -> str:
    """Defaults 'moq_use': PO_TEXT (default, adds 'MOQ: n PCS' to the PO text), MIN_LOT_SIZE (MRP 1 field
    'Minimum Lot Size') or NONE (kept in the Excel only)."""
    v = (d.get("moq_use") or "NONE").strip().upper().replace(" ", "_")
    return v if v in ("PO_TEXT", "MIN_LOT_SIZE", "NONE") else "NONE"


def validate_defaults(d: dict) -> list[str]:
    errs = [f"Defaults sheet: '{k}' is missing/empty" for k in REQUIRED_DEFAULTS if not d.get(k)]
    for k in ("duplicate_check_part_no", "duplicate_check_description", "duplicate_check_similar_description"):
        if d.get(k) and d[k].upper() not in ("STOP", "WARN", "OFF"):
            errs.append(f"Defaults sheet: '{k}' must be STOP, WARN or OFF (is '{d[k]}')")
    if d.get("moq_use") and d["moq_use"].strip().upper().replace(" ", "_") not in ("PO_TEXT", "MIN_LOT_SIZE", "NONE"):
        errs.append(f"Defaults sheet: 'moq_use' must be PO_TEXT, MIN_LOT_SIZE or NONE (is '{d['moq_use']}')")
    return errs


def validate_row(r: dict, classes: "ClassList | None" = None) -> list[str]:
    errs = []
    codes = sorted(set(c.upper() for c in re.findall(r"ECL_B_\w+", r.get("class_name") or "", re.I)))
    if len(codes) > 1:
        errs.append(f"Class: the cell contains {len(codes)} classes ({', '.join(codes)}) - pick ONE "
                    "(the 'also:' part of the hint is only a list of other ideas)")
        r = dict(r, class_name=codes[0])                     # avoid a second "class is empty" message
    if classes is not None and r.get("class_name"):
        code, problem = classes.resolve(r["class_name"], r.get("desc_en", ""))
        if code:
            r["class_name"] = code                     # SAP always gets the clean code
            r["class_keyword"] = classes.keyword(code)
        else:
            errs.append(problem)
    for k in INPUT_REQUIRED:
        if k != "create" and not r.get(k):
            errs.append(f"'{next(h for kk, h, _ in PART_COLUMNS if kk == k)}' is empty")
    for k in ("desc_en", "desc_de"):
        if len(r.get(k, "")) > 40:
            errs.append(f"{k} longer than 40 characters ({len(r[k])})")
    if r.get("mfr_part_no") and re.search(r"[^\x20-\x7E]", r["mfr_part_no"]):
        errs.append("Mfr Part Number contains non-Latin characters (e.g. Japanese) - ask the supplier for the "
                    "Latin part number")
    if r.get("machine"):                                   # old file with a Machine column -> part of Use for
        r["lines"] = "; ".join(x for x in (r["machine"], r.get("lines") or "") if x.strip())
        r["machine"] = ""
        r["_machine_note"] = "old 'Machine' column moved into 'Use for'"
    if r.get("_use_for_required") and not (r.get("lines") or "").strip():
        errs.append("'Use for' is empty - enter the line(s), e.g. DSM; ECP - or N/A if nothing fits")
    items = expand_lines(r.get("lines", ""), r.get("_tool_lines"))
    if USE_FOR_NA in items and len(items) > 1:
        errs.append(f"'Use for': N/A cannot be combined with other entries ({', '.join(i for i in items if i != USE_FOR_NA)})"
                    " - use either N/A or lines/names")
    s_errs, s_note = check_supplier(r, r.get("_supplier_master"), r.get("_supplier_strict", True))
    errs += s_errs
    if s_note:
        r["_supplier_note"] = s_note
    line_errs = check_lines(r.get("lines", ""), r.get("_tool_lines"))
    errs += line_errs
    if r.get("lines") and not line_errs:
        r["lines"] = "; ".join(expand_lines(r["lines"], r.get("_tool_lines")))   # groups expanded, A-Z
    mx = r.get("_use_for_max")
    if mx and len(use_for_text(r)) > mx:
        errs.append(f"'Use for' text is {len(use_for_text(r))} characters, SAP allows {mx}: '{use_for_text(r)}' - "
                    "use fewer lines (or one name like HIRATA for several lines)")

    if r.get("material_group"):
        allowed = r.get("_material_groups") or MATERIAL_GROUPS
        code = material_group_code(r["material_group"])
        if code in allowed:
            r["material_group"] = code
        else:
            errs.append(f"material group '{r['material_group']}' is not allowed - use one of: "
                        + ", ".join(f"{k} {v}".strip() for k, v in allowed.items()))
    if classes is None and r.get("class_name") and not CLASS_RE.fullmatch(r["class_name"].strip()):
        errs.append("class must look like ECL_B_12345678")
    if r.get("part_category") and part_category(r["part_category"]) is None:
        errs.append("part category must be 'New part' or 'Consumable'")
    if r.get("country_origin") and not re.fullmatch(r"[A-Za-z]{2}", r["country_origin"]):
        errs.append("country of origin must be a 2-letter code (DE, JP, CN ...)")
    if r.get("comm_code") and not re.fullmatch(r"\d{6,11}", r["comm_code"].replace(" ", "")):
        errs.append("comm./imp. code must be 6-11 digits")
    for k, label in (("reorder_point", "reorder point"), ("price", "moving price"),
                     ("planned_deliv_time", "planned delivery time"), ("moq", "MOQ")):
        if r.get(k):
            try:
                if to_float(r[k]) < 0:
                    errs.append(f"{label} must be >= 0")
            except ValueError:
                errs.append(f"{label} is not a number")
    try:
        if r.get("price") and to_float(r["price"]) == 0:
            errs.append("moving price is 0")
    except ValueError:
        pass
    for k in ("military", "consignment"):
        if r.get(k) and norm(r[k]) not in {"y", "n", "yes", "no", "j", "ja", "nein", "x"}:
            errs.append(f"{k} must be Y or N")
    return errs


# ==========================================================================
# 9. Runner
# ==========================================================================
def make_translator(wbook: "Workbook"):
    """German description suggestions (glossary + optional local AI). None if switched off."""
    d = wbook.defaults
    if not yes(d.get("translate_de", "Y")):
        return None
    try:
        from de_translator import Translator
    except ImportError:
        log.warning("de_translator.py not found next to the tool - no German suggestions")
        return None
    setting = d.get("glossary_file") or "Glossary_EN_DE.xlsx"
    path = find_class_list_file(setting, wbook.path)
    if path is None:
        path = Path(setting) if Path(setting).is_absolute() else wbook.path.parent / setting
        try:
            Translator.create_file(path)
            log.info("Created glossary file %s", path.name)
        except Exception as exc:
            log.warning("Cannot create glossary file %s: %s", path, exc)
            path = None
    t = Translator(path, d.get("translate_ollama_url", ""), d.get("translate_model", ""), log=log)
    log.info("German suggestions: glossary %s (%d terms, %d learned)%s", path.name if path else "-",
             len(t.glossary), len(t.learned),
             f", local AI {t.model} at {t.ollama_url}" if t.ollama_url else ", no local AI configured")
    return t


def load_supplier_numbers(wbook: "Workbook") -> dict[str, dict]:
    """Suppliers.xlsx (filled by hand): manufacturer name / supplier name -> SAP supplier number."""
    path = find_class_list_file(wbook.defaults.get("supplier_list_file") or "Suppliers.xlsx", wbook.path)
    if path is None:
        return {}
    out = {}
    try:
        ws = openpyxl.load_workbook(path, read_only=True, data_only=True)["Suppliers"]
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r and len(r) > 3:
                for name in (r[0], r[3]):
                    if name:
                        out[norm(name)] = {"no": cell_str(r[1]), "country": cell_str(r[2]).upper()}
    except Exception as exc:
        log.warning("Cannot read %s: %s", path.name, exc)
    return out


def accept_suggestions(excel: Path, rows: list[int]) -> int:
    """Window button 'Accept suggestions': confirm the yellow German text / class of the given rows."""
    wb = Workbook(excel)
    n = 0
    for rnum in rows:
        for key in wb.MARKS:
            if wb.suggestion_status(rnum, key):
                wb.accept_suggestion(rnum, key)
                n += 1
    wb.wb.save(excel)
    return n


accept_de_suggestions = accept_suggestions        # old name


def connect_sap(defaults: dict, conn_idx: int, ses_idx: int):
    return open_sap_session(defaults, conn_idx, ses_idx)


def parse_rows(spec: str | None) -> set[int] | None:
    if not spec:
        return None
    res = set()
    for part in spec.split(","):
        if "-" in part:
            a, b = part.split("-")
            res.update(range(int(a), int(b) + 1))
        elif part.strip():
            res.add(int(part))
    return res


def process(args):
    log.info("SAP Spare Part Creator %s (%s) - tool folder %s", VERSION, VERSION_DATE, Path(__file__).resolve().parent)
    wbook = Workbook(Path(args.excel))
    errs = validate_defaults(wbook.defaults)
    if errs:
        for e in errs:
            log.error(e)
        sys.exit(1)
    if wbook.classes is None:
        log.error("Cannot check the classes: %s. Put Material_Code.xlsx next to the Excel file "
                  "or set 'class_list_file' in the Defaults sheet.", wbook.class_note)
        sys.exit(1)
    log.info("Using %s", wbook.class_note)
    translator = make_translator(wbook)
    supplier_nos = load_supplier_numbers(wbook)
    tool_lines, note = load_tool_lines(wbook.defaults, wbook.path)
    mat_groups = allowed_material_groups(wbook.defaults)
    if "material_group" in wbook.col:
        wbook.write_material_group_dropdown(mat_groups)
    smaster, snote = load_supplier_master(wbook.defaults, wbook.path)
    log.info(snote[0].upper() + snote[1:])
    try:
        from master_list import MasterList
        mlist = MasterList(wbook.defaults, wbook.path, version=VERSION)
        mlist.smaster = smaster
        log.info(mlist.describe()[0].upper() + mlist.describe()[1:])
    except Exception as exc:                       # the master list must never stop part creation
        log.warning("Master list not available: %s", exc)
        mlist = None
    supplier_strict = yes(wbook.defaults.get("supplier_master_strict", "Y"))
    if tool_lines and "lines" in wbook.optional:
        wbook.write_use_for_sheet(tool_lines)
    try:
        use_for_max = int(float(wbook.defaults.get("use_for_max_length") or 0))
    except ValueError:
        use_for_max = 0
    log.info(note[0].upper() + note[1:])
    selected = parse_rows(args.rows)
    seen_parts: dict[tuple, int] = {}
    for rnum, r in wbook.rows():                      # same supplier part twice in the file?
        if yes(r["create"]) and r["mfr_part_no"]:
            key = (norm(r["mfr_part_no"]), norm(r["manufacturer_no"]))
            seen_parts.setdefault(key, rnum)
    todo, invalid = [], 0
    for rnum, r in wbook.rows():
        if (selected and rnum not in selected) or not yes(r["create"]):
            continue
        if r["out_main"] == OK and r["out_new"] == OK and r["out_unv"] == OK:
            log.info("Row %d already complete (%s) - skipped", rnum, r["out_matnr"])
            continue
        if translator is not None and r["desc_en"] and not r["desc_de"]:
            t = translator.translate(r["desc_en"])
            if t.text:
                wbook.mark_de_suggestion(rnum, t.text, t.source, t.note)
                r["desc_de"] = t.text
                log.info("Row %d: German suggestion '%s' (%s)%s", rnum, t.text, t.source,
                         f" - {t.note}" if t.note else "")
        sup = supplier_nos.get(norm(r["manufacturer_name"])) if r["manufacturer_name"] else None
        for key, field_ in (("manufacturer_no", "no"), ("country_origin", "country")):
            if sup and not r[key] and sup[field_]:
                r[key] = sup[field_]
                wbook.ws.cell(rnum, wbook.col[key]).value = r[key]
                log.info("Row %d: %s %s taken from the supplier list", rnum, key, r[key])
        states = {k: wbook.suggestion_status(rnum, k) for k in wbook.MARKS}
        for k, st_ in states.items():
            if st_ in ("edited", "accepted"):
                wbook.accept_suggestion(rnum, k)      # confirmed by the user - clean up the mark
        r["_use_for_required"] = "lines" in wbook.optional and yes(wbook.defaults.get("use_for_required", "Y"))
        r["_tool_lines"] = tool_lines
        r["_use_for_max"] = use_for_max
        r["_supplier_master"], r["_supplier_strict"] = smaster, supplier_strict
        r["_material_groups"] = mat_groups
        if smaster and not r["manufacturer_no"] and r["manufacturer_name"]:
            hit, cands = smaster.best(r["manufacturer_name"])
            if hit:
                r["manufacturer_no"] = hit["no"]
                wbook.ws.cell(rnum, wbook.col["manufacturer_no"]).value = hit["no"]
                log.info("Row %d: supplier no. %s (%s) taken from the supplier master list", rnum, hit["no"], hit["name"])
            elif cands:
                log.info("Row %d: several suppliers fit '%s': %s", rnum, r["manufacturer_name"],
                         " / ".join(f"{c['no']} {c['name']} ({c['country']})" for c in cands[:4]))
        raw_use = (r.get("machine", ""), r.get("lines", ""))
        problems = validate_row(r, wbook.classes)
        if not problems:                                   # show the cleaned text in the Excel too
            for k, before in zip(("machine", "lines"), raw_use):
                if k in wbook.optional and r.get(k, "") != before:
                    wbook.ws.cell(rnum, wbook.optional[k]).value = r[k] or None
                elif k == "lines" and "lines" not in wbook.optional and r.get("lines"):
                    wbook.ws.cell(rnum, wbook.ensure_optional("lines")).value = r["lines"]
            if r.get("_machine_note"):
                log.info("Row %d: %s", rnum, r["_machine_note"])
        if states["desc_de"] == "pending":
            problems.append("German description is only a SUGGESTION (yellow) - check it in Excel, then edit it "
                            "or remove the yellow colour (window: 'Accept suggestions')")
        if states["class_name"] == "pending":
            problems.append("Class is only a SUGGESTION (yellow) - check its meaning (column G), then edit it "
                            "or remove the yellow colour (window: 'Accept suggestions')")
        if r["mfr_part_no"]:
            first = seen_parts.get((norm(r["mfr_part_no"]), norm(r["manufacturer_no"])))
            if first is not None and first != rnum:
                problems.append(f"same Mfr Part Number + supplier as row {first} - would create a duplicate")
        if not problems and r["out_status"] == "ERROR" and (r["out_message"] or "").startswith("Validation:"):
            wbook.write(rnum, out_status=None, out_message=None)      # fixed since last check
        if problems:
            log.error("Row %d: %s", rnum, "; ".join(problems))
            wbook.write(rnum, out_status="ERROR", out_message="Validation: " + "; ".join(problems))
            invalid += 1
            continue
        if not r["out_status"] and (use_for_text(r) or r.get("_supplier_note")
                                    or any(len(r.get(k) or "") > 30 for k in ("desc_en", "desc_de"))):
            bits = []
            if use_for_text(r):
                bits.append(f"Use for: {use_for_text(r)} ({len(use_for_text(r))} characters)")
            if r.get("_supplier_note"):
                bits.append(r["_supplier_note"])
            if r.get("_machine_note"):
                bits.append(f"Note: {r['_machine_note']}")
            long_ = [k for k in ("desc_en", "desc_de") if len(r.get(k) or "") > 30]
            if long_:
                bits.append("Note: classification 'Product name' keeps only 30 characters - "
                            + " / ".join(f"'{r[k][:30]}'" for k in long_) + " (shorten the description if the end matters)")
            wbook.write(rnum, out_message="Ready. " + ". ".join(bits))
        todo.append((rnum, r))
    wbook.save()
    log.info("%d row(s) ready for SAP", len(todo))
    summary = {"ready": len(todo), "ok": 0, "errors": 0, "invalid": invalid, "duplicates": 0,
               "file": str(wbook.path)}
    if args.validate or not todo:
        return summary
    check_sap = getattr(args, "check_sap", False)
    dup_on = yes(wbook.defaults.get("duplicate_check", "Y"))

    chosen = (getattr(args, "system", "") or "").upper()
    allowed = [x.strip().upper() for x in re.split(r"[;, ]+", wbook.defaults.get("allowed_systems") or "") if x.strip()]
    if chosen and allowed and chosen not in allowed:
        log.error("This Excel may only be used with %s (Defaults 'allowed_systems') - %s was chosen. Nothing was done.",
                  ", ".join(allowed), chosen)
        sys.exit(1)
    if chosen:
        log.info("SAP system chosen: %s", chosen)
    sap = Sap(connect_sap(dict(wbook.defaults, _system=chosen), args.connection, args.session), pause=args.pause)
    creator = SparePartCreator(sap, wbook.defaults, wbook.charmap, confirm=args.confirm, dry_run=args.dry_run)
    creator.confirm_cb = getattr(args, "confirm_cb", None)
    creator.dump_dir = wbook.path.parent
    creator.confirm_valuation = getattr(args, "review_valuation", True)
    dup = DuplicateChecker(sap, wbook.defaults)
    try:
        sap_info = sap.s.Info
        sap_user, sap_system = str(sap_info.User or ""), str(sap_info.SystemName or "")
    except Exception:
        sap_user, sap_system = "", ""
    creating = not check_sap and not args.dry_run
    if mlist is not None and mlist.active and creating:
        if not mlist.system_allowed(sap_system):
            log.info("Master list: system %s is not in master_list_systems (%s) - nothing is added",
                     sap_system or "?", ", ".join(mlist.systems))
        else:
            mlist.flush_pending()
    should_stop = getattr(args, "should_stop", None) or (lambda: False)
    ok_count = err_count = 0
    for rnum, r in todo:
        if should_stop():
            log.info("Stopped by user before row %d", rnum)
            break
        creator.warnings = []
        log.info("Row %d: %s", rnum, r["desc_en"])
        now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        matnr = r["out_matnr"]
        try:
            needs_main = r["out_main"] != OK or not matnr
            if needs_main and (dup_on or check_sap) and not yes(r.get("ignore_dup")):
                creator.step = "duplicate check in SAP"
                stop, warn = dup.check(r)
                creator.warnings.extend(warn)
                if stop:
                    summary["duplicates"] += 1
                    log.warning("   row %d already in SAP: %s", rnum, "; ".join(stop))
                    wbook.write(rnum, out_status="DUPLICATE", out_time=now,
                                out_message=" | ".join(["Already in SAP: " + "; ".join(stop)] + warn
                                                       + ["To create it anyway put Y in 'Create even if found in SAP'"])[:500])
                    wbook.save()
                    continue
                log.info("   no duplicate in SAP%s", f" ({len(warn)} similar)" if warn else "")
            if check_sap:
                wbook.write(rnum, out_status=None, out_time=now,
                            out_message=" | ".join(["No duplicate found in SAP"] + creator.warnings)[:500])
                wbook.save()
                continue
            if needs_main:
                result = creator.create_main(r)
                if result == "DRYRUN":
                    wbook.write(rnum, out_status="DRYRUN", out_time=now,
                                out_message=" | ".join(["Dry run OK"] + creator.warnings)[:500])
                    wbook.save()
                    continue
                matnr = result
                wbook.write(rnum, out_matnr=matnr, out_main=OK, out_time=now)
                wbook.save()
                if mlist is not None and mlist.active:
                    try:
                        creator.warnings.extend(mlist.add(r, matnr, sap_user, sap_system, use_for_text(r)))
                    except Exception as exc:
                        log.warning("   master list: %s", exc)
                if translator is not None:
                    try:
                        translator.learn(r["desc_en"], r["desc_de"], matnr)    # grows with every part
                    except Exception as exc:
                        log.warning("   could not update the glossary file: %s", exc)
                log.info("   material %s created", matnr)
            for which, key in (("NEW", "out_new"), ("UNV", "out_unv")):
                if r[key] != OK:
                    creator.create_valuation_type(r, matnr, which)
                    wbook.write(rnum, **{key: OK})
                    wbook.save()
            row_status = OK
            if needs_main and yes(wbook.defaults.get("verify_po_text", "Y")):
                checks = creator.verify_po_text(matnr, r)
                if any("MISSING" in c for c in checks):
                    checks.insert(0, "PO TEXT MISSING IN SAP - add it in MM02")
                    row_status = "PARTIAL"                   # yellow: created, but check the PO text
                creator.warnings = checks + creator.warnings
            wbook.write(rnum, out_status=row_status, out_time=now, out_message=" | ".join(creator.warnings)[:500])
            ok_count += 1
        except UserAbort:
            log.info("Stopped by user")
            wbook.save()
            break
        except Exception as exc:
            err_count += 1
            if not isinstance(exc, RowError):              # unexpected SAP/COM error: say where
                exc = RowError(f"{creator.step}: {exc}")
                log.debug("traceback:\n%s", traceback.format_exc())
            log.error("   row %d failed: %s", rnum, exc)
            wbook.write(rnum, out_status="PARTIAL" if matnr else "ERROR", out_time=now,
                        out_message=" | ".join([str(exc)] + creator.warnings)[:500])
            wbook.save()
            try:
                sap.okcode("/nMM01")
            except Exception:
                pass
            if args.stop_on_error:
                break
        wbook.save()
    if mlist is not None and mlist.active and creating and mlist.system_allowed(sap_system):
        mlist.flush_pending()
    log.info("Finished: %d OK, %d with errors. Results in %s", ok_count, err_count, wbook.path.name)
    summary.update(ok=ok_count, errors=err_count)
    if summary["duplicates"]:
        log.info("%d row(s) not created because they already exist in SAP", summary["duplicates"])
    return summary


def main():
    ap = argparse.ArgumentParser(description="Create HTB3 spare parts in SAP (MM01) from Excel")
    ap.add_argument("excel", nargs="?", help="input workbook (SP_input_template.xlsx)")
    ap.add_argument("--validate", action="store_true", help="only check the Excel, no SAP")
    ap.add_argument("--dry-run", action="store_true", help="fill all screens but never save")
    ap.add_argument("--check-sap", action="store_true",
                    help="read only: search SAP (MM03 F4) for existing parts, create nothing")
    ap.add_argument("--confirm", action="store_true", help="pause for review before every save")
    ap.add_argument("--rows", help="Excel row numbers, e.g. 5 or 5-9 or 5,7,12")
    ap.add_argument("--stop-on-error", action="store_true")
    ap.add_argument("--inspect", action="store_true", help="dump the current SAP screen to sap_screen_dump.txt")
    ap.add_argument("--system", choices=["C48", "P50"], help="SAP system to use (never the other one)")
    ap.add_argument("--connection", type=int, default=0)
    ap.add_argument("--session", type=int, default=0)
    ap.add_argument("--pause", type=float, default=0.0, help="extra seconds after each SAP action")
    ap.add_argument("--debug", action="store_true")
    args = ap.parse_args()

    handlers = [logging.StreamHandler(sys.stdout)]
    if args.excel:
        handlers.append(logging.FileHandler(
            Path(args.excel).with_name(f"sap_run_{dt.datetime.now():%Y%m%d_%H%M}.log"), encoding="utf-8"))
    logging.basicConfig(level=logging.DEBUG if args.debug else logging.INFO,
                        format="%(asctime)s %(levelname)-7s %(message)s", datefmt="%H:%M:%S", handlers=handlers)
    if args.inspect:
        defaults = Workbook(Path(args.excel)).defaults if args.excel else {}
        sap = Sap(connect_sap(defaults, args.connection, args.session))
        print(f"Screen dump written to {sap.dump(Path('sap_screen_dump.txt')).resolve()}")
        return
    if not args.excel:
        ap.error("excel file is required")
    process(args)


if __name__ == "__main__":
    main()
