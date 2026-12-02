# Plan: SAP Spare Part Creator as a Power Apps code app

Decisions: [APP_DECISIONS.md](APP_DECISIONS.md). Architecture and data model: [ARCHITECTURE.md](ARCHITECTURE.md). No code until approved phase by phase.

## Focus now

1. **Local JSON only.** The app runs fully in local mode (no `.env`): seed JSON + browser storage, fake user, role switcher.
2. **SharePoint kept in the plan.** Every data type is designed once and mapped to its SharePoint list in `sharepoint/SAP_LIST_BLUEPRINT.md`, updated in every phase. Switching later = new data adapter, no screen changes.
3. **World-class GUI with full setup and configuration.** SAP automation (connector / PowerShell / PAD) comes later. For now the app ends with an **SAP upload file** (export), and SAP numbers come back by typing or by importing that file.

## Architecture (same principles as ABF Tracker)

- `react-app/`: React 18 + TypeScript; `npm run dev:vite` and `npm run dev:webpack`; Vitest tests.
- **Domain layer** (pure TypeScript, no React): types, validation, parsers, status rules, German suggestion. Fully unit-tested.
- **Data layer**: one interface per entity (`list / get / save / delete`); adapters: `local` (now), `sharepoint` (later), `dataverse` (maybe).
- **UI layer**: ABF look and menu, all texts in one text catalog (German later).
- **Config over code**: roles, rights, approval, fields, export columns, systems, material groups, exchange rates, MOQ mode all in Settings.
- **Seed data**: a script converts today's Excel files (Material_Code, Tool_lines, Suppliers, Supplier_Master_List, Glossary, exchange rates, master list) to JSON. Real vs made-up supplier data: open question.

## Phases

| Phase | Content | Done when |
|---|---|---|
| **0 Foundation** | **Spikes first** inside `pa app run`: pdf.js worker loads a PDF, exceljs writes a styled file, Vite build works (else webpack only). Then folder `react-app/`, both builds, ABF shell (menu, header, theme), text catalog, data interface + local adapter, seed JSON script, fake user + role switcher, audit log, test setup | App starts locally, empty pages reachable, tests green |
| **1 Setup & configuration** | **SAP profiles** (the ~60 Defaults-sheet values per plant/system); CharMap; Settings registry (approval on/off, duplicate modes STOP/WARN/OFF, Use-for rules, PO text templates, KO/ZH languages, MOQ mode, master list columns, roles + rights matrix, field rights, SAP systems C48/P50, material groups, exchange rates, MOQ mode, export column mapping); Users & roles; reference data screens (classes, tool lines + groups, suppliers, supplier aliases, glossary) with search, edit, add, delete; **Import from Excel** with preview (new / changed / deleted) and **Export to Excel** (versioned copy kept, locally as download) | Admin can configure everything without code |
| **2 Parts** | Parts table (filter, search, sort, status tabs, column choice); part form with live checks (port `validate_row`, class list, Use-for lines, supplier check, material group, 40 chars); German suggestion + confirm; bulk edit; Remarks; attachments; duplicate warning (orange); statuses + optional approval; Cancel with reason; lock after Created (admin correction logged) | Parts can be entered and moved to Ready for SAP with all checks |
| **3 Quotes** | Upload PDFs / AT&S spare part Excel lists; TypeScript port of the parsers (SCHMID, Stepan, Hirata, general reader) + checks (prices, MOQ, AT&S number, merged duplicates); quote lines review; tick lines -> create parts prefilled (description, DE, unit, EUR price, MOQ, lead time, supplier no.). Golden tests: TypeScript output vs Python output on sample PDFs | Same lines as the Python tool on all sample PDFs |
| **4 SAP handoff** | Ready-for-SAP queue; part view with copy buttons in SAP screen order; **Export for SAP** file (SP_input_template format, to confirm) recorded as a **hand-over batch**; **Import SAP numbers** from the filled file or type by hand; system per part; status Created + lock; automatic **SAP_MasterList** row; master list page with filter + Export to Excel | A part goes from quote to SAP number and master list without Excel juggling |
| **5 Dashboard** | Parts per status, created per week/month, per supplier / tool line, what's missing and who waits, quote-to-SAP lead time, quotes with CHECK problems | All 6 views from local data |
| **6 Polish** | Keyboard use, empty and error states, undo where possible, performance with large lists, accessibility, user help page, docs (README, HOW_TO_USE) | Ready for a user test |
| **Later A** | SharePoint adapter, list creation script, connect, `pac code push`, first data load (GO_LIVE like ABF) | Live on SharePoint |
| **Later B** | SAP automation: SAP connector or PowerShell / PAD reading the export or the Ready-for-SAP list; triggers; notifications | No manual SAP typing |

## Kept for SharePoint (written alongside each phase)

- Lists grow from 12 to about 15 (SAP profiles, CharMap, hand-overs) - see ARCHITECTURE.md section 4.
- `sharepoint/SAP_LIST_BLUEPRINT.md`: every list, column, type, required, index, lookup.
- Rules followed now so the move is easy: stable IDs (not SharePoint item IDs), no list > 5000-row assumptions (indexed filters), dates in ISO, choices as text values, attachments as library links.

## Needed from you (before / during phases)

- Sample quote PDFs + matching Python output (phase 3).
- The file format SAP upload expects (LSMW / mass upload template), or "Excel in SAP field order" for now (phase 4).
- Real or made-up supplier data in seed JSON (phase 0).
