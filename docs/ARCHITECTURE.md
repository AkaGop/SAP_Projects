# Architecture: SAP Spare Part Creator code app

Status: design draft, no code. Decisions: [APP_DECISIONS.md](APP_DECISIONS.md). Phases: [PLAN.md](PLAN.md).
Reference for structure and principles: `abf-tracker/react-app`.

## 1. Principles

1. **Same principles as ABF Tracker**: domain logic in pure TypeScript, a repository interface with
   swappable data backends (`local` now, `sharepoint` later, `dataverse` maybe), the signed-in Microsoft
   user, everything environment-specific in `.env` + `power.config.json`.
2. **Configuration over code**: everything that today lives in the Defaults sheet, CharMap, Material_Code,
   Tool_lines, Suppliers, Glossary or the master list "Columns (tool)" sheet is data the admin edits in the app.
3. **One source of truth per thing**: a part is one record from quote line to SAP number; no copies in files.
4. **SAP is behind one boundary**: the app only produces an *SAP hand-over* (export file / "Ready for SAP"
   records) and accepts *SAP results* (number, status, message). Manual, Python, PowerShell, PAD or the SAP
   connector can each sit behind that boundary without changing screens.
5. **Behaviour parity with the Python tool**: checks and parsers are ported with tests that compare
   against the Python results (golden files).
6. **SharePoint-ready from day one**: stable IDs, flat records, ISO dates, text choices, indexed filter
   columns, no assumption that a list fits in one request.

## 2. Layers

```
pages/ (screens)          React, ABF look; no business rules
   │
store/ (app state)        loaded data, selection, unsaved changes, undo
   │
services/ (use cases)     "create parts from quote lines", "approve", "mark created", "import Excel";
   │                      checks permissions, applies status rules, writes the audit log
domain/ (pure TS)         types, validation, status machine, Use-for, supplier match, German suggestion,
   │                      duplicate scoring, SAP hand-over mapping, quote parsers - no React, no I/O
repositories/             interface + adapters: local (browser storage + seed JSON), sharepoint (later)
```

Rule: `domain/` imports nothing from the other layers, so it is unit-tested in Node like ABF's domain tests.

## 3. Folder structure (planned)

```
react-app/
  src/
    domain/
      types.ts                 all record types (one place, mirrors the SharePoint blueprint)
      status.ts                part status machine + allowed transitions
      permissions.ts           permission keys + check(role set, action)
      validation/              part checks (port of validate_row, ClassList, ToolLines, supplier check)
      german/                  glossary translator (port of de_translator, glossary part)
      duplicates.ts            warning score vs master list / parts
      sap-handover/            part + SAP profile + CharMap -> export rows; import of results
      quotes/
        pdf-text.ts            pdf.js -> words/lines with positions (pdfplumber-like layer)
        layouts/schmid.ts, stepan.ts, hirata.ts, general.ts
        spare-part-list.ts     AT&S SPL Excel reader
        checks.ts              price/MOQ/AT&S-number checks, merging same parts
      master-list.ts           part -> master list row (port of master_list.build_entry)
    repositories/
      repository.ts            interface: list/get/save/delete per entity, with version check
      local/                   browser storage + seed loader
      sharepoint/              (later) one adapter per list, generated services
    services/                  parts, quotes, import, export, users, settings, audit
    config/
      settings-registry.ts     every setting: key, type, default, validation, help text, group
      app-config.ts            .env values
    identity/current-user.ts   Power Apps user / local stand-in + role switcher
    i18n/en.ts                 all UI texts (German file added later)
    ui/                        ABF kit: panels, tables, dialogs, tiles, icons, toasts
    pages/                     see section 7
  public/seed/                 local JSON test data
  tools/seed-from-excel        converts today's Excel files to seed JSON
  tests/                       Vitest (domain, services, screens)
  tests/golden/                Python outputs used to check the TypeScript ports
sharepoint/SAP_LIST_BLUEPRINT.md   list + column definitions (kept up to date every phase)
docs/                              decisions, plan, architecture, later GO_LIVE / IT_REQUIREMENTS
```

## 4. Data model

All records share: `id` (stable app ID, not the SharePoint item ID), `created_at`, `created_by`,
`modified_at`, `modified_by`, `version` (for "someone else changed this" checks).

### 4.1 Work data

**Part** (`SAP_Parts`) - one spare part from first idea to SAP number
| Group | Fields |
|---|---|
| Identity / state | `id` (e.g. `SP-2026-00042`), `status`, `sap_system` (C48/P50), `sap_profile_id`, `approval_required` (copied at submit) |
| Basic data | `desc_en` (40), `desc_de` (40), `de_state` (suggested / confirmed), `base_uom`, `material_group`, `class_name`, `part_category` (New part / Consumable) |
| Manufacturer / supplier | `manufacturer_name`, `mfr_part_no`, `manufacturer_no` (SAP supplier no.), `country_origin`, `comm_code`, `military` |
| Purchasing / MRP | `price` (EUR), `moq`, `planned_deliv_time`, `reorder_point`, `mrp_controller`, `purchasing_group`, `consignment` |
| Texts / classification | `po_text_en`, `po_text_de` (empty = template), `use_for` (lines), `extra_chars` (list of name=value) |
| Source | `quote_id`, `quote_line_id`, `src_desc`, `src_mfr_part`, `src_qty`, `src_ref`, `mnt_engineer` |
| Workflow | `remarks`, `create_anyway` (duplicate override), `approved_by/at`, `cancel_reason`, `cancelled_by/at`, `submitted_by/at` |
| SAP result | `sap_matnr`, `sap_main` / `sap_new` / `sap_unv` (ok/failed), `sap_message`, `sap_created_by/at`, `handover_batch_id` |

**Quote** (`SAP_Quotes`): `id`, `file_ref`, `file_name`, `kind` (PDF / SPL Excel), `layout` (SCHMID / Stepan / Hirata /
general / SPL), `supplier_name`, `supplier_no`, `quote_no`, `quote_date`, `currency`, `valid_until`, `line_count`,
`check_count`, `uploaded_by/at`.

**Quote line** (`SAP_QuoteLines`): `id`, `quote_id`, `pos`, `supplier_part_no`, `mfr_part_no`, `description`, `qty`, `unit`,
`list_price`, `currency`, `discount`, `net_price_eur`, `moq`, `lead_time`, `ats_matnr` (already in SAP), `check`
(OK / NOTE / CHECK / IN_SAP), `check_message`, `part_id` (once taken).

**Hand-over batch** (`SAP_Handovers`, new): one export to SAP: `id`, `system`, `part_ids`, `file_ref`,
`exported_by/at`, `imported_at`, `result_summary`. Lets us see which parts went out in which file and
read the results back safely.

**Master list row** (`SAP_MasterList`): the 24 columns of today's master list (Item no., supplier
description, supplier part no., manufacturer, ... AT&S SAP number, created by, date, supplier, country,
machine manufacturer, MNT engineer, comments, transfer flag) + `part_id`, `sap_system`.

### 4.2 Reference data (imported from Excel, editable)

| Entity | Fields | Source today | Size today |
|---|---|---|---|
| Class | `class`, `keyword`, `language`, `type`, `active` | Material_Code.xlsx | ~290 |
| Tool line | `code`, `meaning`, `kind` (line / name / group / N/A), `members` (for groups) | Tool_lines.xlsx | ~120 |
| Supplier | `supplier_no`, `name`, `search_term`, `country`, `postal_code`, `city`, `por` | Supplier_Master_List.xlsx | ~3,400 |
| Supplier alias | `quote_name`, `supplier_no`, `country`, `manufacturer_name`, `note` (learned) | Suppliers.xlsx | few |
| Glossary term | `en`, `de`, `note`, `source` (seed / learned), `sap_matnr` | Glossary_EN_DE.xlsx | ~270 |
| CharMap entry | `characteristic`, `part_field` | CharMap sheet | ~17 |
| Material group | `code`, `meaning`, `active` | Defaults / sheet | 8 |
| Exchange rate | `currency`, `rate_to_eur`, `valid_from` | exchange_rates.txt | few |

### 4.3 Configuration and people

- **SAP profile** (per plant/system): the ~60 SAP default values from the Defaults sheet (plant 0230,
  storage location, warehouse, MRP/forecast profiles, valuation classes NEW/UNV, price control, views,
  date format, decimal separator, ...). A part points to one profile.
- **Settings**: typed key/value, described in `settings-registry.ts` (group, type, default, help).
  Groups: Workflow (approval on/off), Checks (duplicate modes STOP/WARN/OFF, Use-for required + max length,
  supplier strict), Texts (PO templates, extra description languages KO;ZH), MOQ mode, Master list
  (columns mapping, systems, machine manufacturer names), Export (column layout), Look.
- **User**: `email`, `name`, `roles[]`, `active`.
- **Role**: `name`, `permissions[]`, optional field rights (which field groups it may edit).
- **Audit entry**: `at`, `by`, `entity`, `record_id`, `action`, `changes` (field: old -> new).

### 4.4 Files (SharePoint library later, browser storage locally)

```
SAP_Files/
  quotes/<quote_id>/<original file>
  parts/<part_id>/<attachments>
  handovers/<batch_id>/<export file>        (+ returned file)
  exports/master-list/<versioned Excel>
  imports/<date>/<uploaded reference files>
```

## 5. Part status machine

```
            ┌─────────────── Cancel (reason) ───────────────┐
            │                                                ▼
 [To fill] ──submit──> [Ready for check] ──approve──> [Ready for SAP] ──export──> [In SAP hand-over] ──result──> [Created] (locked)
     ▲    (complete)        │  (only if approval on)        ▲                         │ failed / partial
     └──── send back ───────┘                               └─────────── back to queue ┘
```

- Approval off: To fill -> Ready for SAP directly.
- "Complete" = all checks pass (red errors block, orange warnings do not).
- Created = locked; admin correction only, logged.
- Every transition: permission check + audit entry.

## 6. Permissions

Permission keys (assigned to roles in Settings; role names decided later):
`quotes.upload`, `parts.create`, `parts.edit`, `parts.bulk_edit`, `parts.submit`, `parts.approve`,
`parts.send_back`, `parts.cancel`, `sap.export`, `sap.import_results`, `sap.enter_number`,
`parts.admin_correct`, `masterlist.edit`, `ref.edit`, `ref.import`, `settings.edit`, `users.manage`,
`audit.view`. First-time rule as in ABF: until an admin exists, the signed-in person is admin.

## 7. Screens

| Menu | Screens |
|---|---|
| Dashboard | 6 views (status, per week/month, supplier/line, missing/waiting, lead time, quotes with CHECK) |
| Quotes | upload (drop zone), quote list, quote detail with lines + check colours, "Create parts" |
| Parts | tabs per status, table (filter, search, columns, bulk edit), part detail/form with live checks, German suggestion, attachments, remarks, duplicate warning |
| SAP | Ready-for-SAP queue, copy view in SAP screen order, Export for SAP, hand-overs, import results |
| Master list | table, filter, Export to Excel (versioned) |
| Reference data | classes, tool lines, suppliers, aliases, glossary, CharMap, material groups, exchange rates; Import from Excel with preview |
| Settings | SAP profiles, workflow, checks, texts, master list, export layout, roles & rights, users, audit log, data (JSON backup / restore) |
| Help | how to use |

## 8. Libraries (planned)

| Need | Library | Why |
|---|---|---|
| Read PDFs | `pdfjs-dist` | text with positions, runs in the browser |
| Read / write Excel | `exceljs` | keeps colours, dropdowns, comments (needed for SP_input_template-style files); SheetJS community cannot write styles |
| Big tables | `@tanstack/react-table` + virtualisation | supplier list 3,400+, master list grows |
| Charts | `chart.js` | same as ABF |
| Power Apps | `@microsoft/power-apps` | sign-in, connectors |

## 9. Risks and how we handle them

| Risk | Handling |
|---|---|
| pdf.js gives text differently from pdfplumber, so the ported parsers behave differently | build a small pdfplumber-like word/line layer first; golden tests on sample PDFs vs Python output |
| pdf.js worker / big bundle inside Power Apps hosting | spike in Phase 0: load a PDF inside `pa app run` before porting parsers |
| ABF dropped Vite ("tried and dropped") | keep both builds only if Vite works in `pa app run` in the Phase 0 spike; otherwise webpack only |
| SharePoint 5,000-item view limit (suppliers 3,400, master list growing) | indexed columns, paged reads, filter on server; designed now |
| Two people editing the same part | `version` check on save; reload + redo message (as ABF) |
| Deleting reference rows on import (decision 19) | parts keep values as text; preview before delete; versioned copy of each imported file |
| German suggestion without the local AI | glossary + learned terms only; AI option stays open |
| Export not matching what SAP / the Python tool needs | export = SP_input_template format (to confirm) so the existing tool can be the bridge |

## 10. Quote reading and validation (industry-standard pipeline)

Checked against the real sample `Stepan offer 16621-1.pdf` (on `main`). Today's Python reader works on
flattened text with one regex per layout. The app uses a staged pipeline instead, the usual pattern in
document-capture tools (extract -> classify -> parse -> normalise -> validate -> human review):

| Stage | What it does | Stepan example |
|---|---|---|
| 1 Extract | pdf.js text **with positions** (page, x, y, font) -> words -> lines -> columns | header row `Item Art.No. Description Quantity EUR Amount` found with its column x-ranges |
| 2 Classify | supplier fingerprint (name, VAT no., header row); unknown -> general reader | `Stepan GmbH` + `Art.No.` + VAT `ATU14736507` -> Stepan |
| 3 Parse | **declarative template per supplier** (anchors, column ranges, line patterns, continuation rules) - new suppliers = new template, not new code | item 1, Art.No. 10018994, continuation lines, mfr part `KQG2L12-02S` |
| 4 Normalise | numbers by locale (`1.155,48` -> 1155.48), units to SAP/ISO (`pcs.` -> PCE/PC), currency ISO 4217, dates ISO 8601, validity "30 Days" -> date | 10 PC x 96.29 EUR, valid until 2026-10-30 |
| 5 Validate | schema check per field (types, required) + business rules, each with severity ERROR / CHECK / NOTE | see below |
| 6 Review | lines shown with colour, reason and **where it came from** (page + highlighted area in the PDF); user corrects before "Create parts" | user sees "description German, 42 chars" and fixes it |

**Business rules (document level)**: qty x unit price = line value (tolerance 0.01); sum of lines = net;
net + VAT = offer amount; VAT rate plausible; validity date passed -> CHECK; currency known with an exchange
rate; minimum order amount captured (Stepan: EUR 150) ; duplicate quote (same supplier + quote no.) -> warn.

**Business rules (line level)**: description present; EN description <= 40 chars; language detected
(German -> needs EN text); mfr part no. present; unit maps to an SAP unit; price > 0; part already quoted
with an AT&S number or already in master list / parts -> IN_SAP / duplicate warning.

**Also captured (today not read)**: payment terms (60 days net), Incoterms (DDP), minimum order amount,
contact person, inquiry reference.

**Python result for the sample (golden file for the TypeScript port)**: supplier Stepan GmbH, offer 16621-1,
30.09.2026, valid until 30.10.2026, EUR, net 962.90, offer amount 1155.48, 1 line: item 1, supplier part
10018994, mfr part KQG2L12-02S, "Edelstahl-Einschraubwinkel 360° schwenkbar", 10 PC x 96.29 = 962.90;
notes: description German, 42 chars > 40; document: total OK, CHECK validity expired.

**Tests**: every sample PDF gets a golden JSON (expected result). The test suite runs all samples on every
change, so a fix for one supplier can never silently break another (regression corpus).
