# SAP Spare Part Creator -> Power Apps code app: decisions

Status: analysis only, no code yet. Reference project for principles: `abf-tracker`.

## Agreed

| # | Topic | Decision |
|---|---|---|
| 1 | App type | Power Apps **code app**, React 18 + TypeScript, same principles as ABF Tracker |
| 2 | Build | **webpack only** (same as ABF; ABF tried Vite and dropped it); tests on Vitest |
| 3 | Python GUI | Completely replaced by the app. Users need no Python, no install, no .bat files |
| 4 | SAP creation | Not possible from the browser (SAP GUI Scripting is Windows COM). For now **manual** in MM01; see open questions |
| 5 | Quote PDF reading | Parsers (SCHMID, Stepan, Hirata, general reader, checks) ported to **TypeScript** (pdf.js). AT&S spare part lists (Excel) read with SheetJS. Manual upload in the app for now |
| 6 | Data storage | **SharePoint lists**, designed for a later move to Dataverse |
| 7 | Local testing | **Local mode** like ABF: no `.env` = JSON test data in the browser, fake signed-in user, role switch for testing |
| 8 | Scope v1 | All 5: parts entry + checks, quote import + To-fill, reference data, Ready-for-SAP queue, master list |
| 9 | Roles | Yes. Roles (e.g. manager, admin, key user) and their rights defined later, configurable (Users list + Settings) |
| 10 | Approval step | Configurable on/off in Settings; approving role set later |
| 11 | Workflow | To fill -> (Ready for check -> Approved, if approval on) -> Ready for SAP -> Created; or Cancelled |
| 12 | Look & layout | Same look, menu and style as ABF Tracker |
| 13 | Language | English now; all texts in one place so German can be added later |
| 14 | SharePoint site | Central setting, chosen at go-live |
| 15 | Lists | 12 lists + 1 library (below); material groups and exchange rates inside Settings for now |
| 16 | Master spare part list | **Replaced** by list `SAP_MasterList`, with **Export to Excel** |
| 17 | Excel exports / master file | Saved to a SharePoint document library **with versioning** |
| 18 | First load + updates | Admin **Import from Excel** screen in the app (first load and later updates), preview of new/changed/removed before saving |
| 19 | Rows missing in an import | **Deleted**. Created parts keep their values as plain text; versioned file is the backup |
| 20 | Dashboard | All: parts per status, created per week/month, per supplier / tool line, what's missing and who waits, quote-to-SAP lead time, quotes with CHECK problems |
| 21 | Field rights per role | Everyone fills everything for now; configurable in Settings later |
| 22 | Duplicate warning | Against `SAP_MasterList` + `SAP_Parts` (manufacturer part no., similar description): **warn only** (orange), user may continue |
| 23 | SAP system | Each part records its system (**C48 test / P50 production**) with its SAP number; test parts kept separate |
| 24 | After creation | Part **locked**; only admin can correct, change logged |
| 25 | Unneeded parts | **Cancelled** with reason; hidden from work lists, kept for history |
| 26 | Attachments | Files per part (datasheet, photo, drawing) in the SharePoint library |
| 27 | Comments | One free **Remarks** field per part |
| 28 | Bulk edit | Select several parts and set a field for all at once |
| 29 | Devices | Designed for PC; opens on phone via Power Apps but not optimised |
| 30 | Manual SAP help | Part page with copy buttons in SAP screen order + **Export for SAP** (Excel, SAP field order) |
| 31 | SAP numbers back | Typed in by hand **or** imported from the filled export file |
| 32 | Branch | Work on branch `power-app-migration` in SAP_Projects |
| 33 | Plants | **HTB3 / plant 0230 only**: one SAP profile; a hidden plant field per part keeps a later second plant cheap |
| 34 | Users / volume | ~10 users, rarely at the same time -> **SharePoint lists only** (no one-document JSON mode); simple version check on save |
| 35 | Test data | Local seed JSON made from the **real** Excel files in the repo |
| 36 | Quote samples | Sample PDFs go into the repo (first: `Stepan offer 16621-1.pdf`); each gets a golden result for regression tests |
| 37 | Quote reading | Staged pipeline: extract with positions -> classify supplier -> template per supplier -> normalise -> validate (ERROR/CHECK/NOTE) -> review with PDF highlight (ARCHITECTURE.md section 10) |
| 38 | German supplier texts | Supplier text kept as **German** description; app **suggests an English** one (glossary reversed), user confirms |

## SharePoint lists (draft)

| # | List | Content | Replaces |
|---|---|---|---|
| 1 | SAP_Parts | One row per spare part, all fields, status, SAP number + system | SP_input_template.xlsx, To-fill files |
| 2 | SAP_Quotes | One row per uploaded quote | - |
| 3 | SAP_QuoteLines | Lines read from quotes + check result | Quotes_extracted_*.xlsx |
| 4 | SAP_Classes | Allowed classes + meaning | Material_Code.xlsx |
| 5 | SAP_ToolLines | Lines, groups, names for "Use for" | Tool_lines.xlsx |
| 6 | SAP_Suppliers | SAP supplier master | Supplier_Master_List.xlsx |
| 7 | SAP_SupplierAliases | Quote name -> SAP supplier no. (learned) | Suppliers.xlsx |
| 8 | SAP_Glossary | EN -> DE terms (learned) | Glossary_EN_DE.xlsx |
| 9 | SAP_MasterList | Master spare part list | Spare_Part_Master_List_HTB3.xlsx + flow |
| 10 | SAP_Users | Users and roles | - |
| 11 | SAP_Settings | Defaults, approval on/off, role rights, material groups 3601-3608, exchange rates, MOQ mode, SAP systems | Defaults sheet, exchange_rates.txt |
| 12 | SAP_AuditLog | Who changed what, when | - |
| + | Library SAP_QuoteFiles | Quote PDFs/Excel, part attachments, versioned exports | Local folders |

## Possible / not possible (M365 + Power Platform only, no premium)

- Possible: everything users do today except typing into SAP (entry, checks, PDF/Excel reading, To-fill, German suggestion, reference data, master list, roles, audit, exports, dashboard).
- Not possible: creating materials in SAP, live SAP duplicate search, PO text read-back from MM03, the "local AI" German fallback.

## Open questions

1. **SAP step (automation):** manual (now) / Power Automate Desktop (RPA licence) / scheduled PowerShell script on one PC with synced folder / SAP ERP or OData connector (premium + data gateway + SAP user; check BAPIs for classification, PO texts, UNV/NEW).
2. **Triggers:** SharePoint upload or "Ready for SAP" starting the SAP step (Power Automate).
3. **Notifications:** email / Teams via Power Automate - later.
4. **Role names and rights:** who can do what (incl. approver, field rights).
5. **SharePoint site** for go-live.
6. Does AT&S already have an on-premises data gateway / SAP connectors? SAP ECC or S/4HANA?
7. German fallback instead of local AI (AI Builder / Azure OpenAI, premium) or glossary only.
8. **Export for SAP format:** SP_input_template format (works with today's tool as a bridge) or a new simpler format.
9. Folder layout in repo: `react-app/` next to the Python tool, or Python moved to `legacy/`.
10. More sample quote PDFs needed (SCHMID, Hirata, unknown supplier, AT&S spare part list Excel) to test the TypeScript parser port against the Python results.
