# Route Extractor Macros - DOWNER Inspections

Builds the daily route sheet from the `DATA - don't touch` sheet, adds the
SOR codes, keeps daily masters for reporting, and prepares WhatsApp/SMS
messages.

## The macros (M1-M9, in the order of a normal day)

| # | Macro | What it does |
|---|---|---|
| 1 | `M1_ExtractRouteSheet` | Builds the route sheet (prompts: sheet name, region, completed-only, unassigned-only). ~1 second. |
| 2 | `M2_SortByDistance` | Sorts the pasted Gemini list by Est. Driving Distance, closest first, renumbers Rank. |
| 3 | `M3_AddSORDetails` | SOR Code / Trade / Rate (ex GST) - confident matches (~5 seconds, Area 12 default). |
| 4 | `M4_AggressiveSORSearch` | Best-guess codes for rows without one (own column, red = low confidence, hover for alternatives). |
| 5 | `M5_DecodeSORColumn` | Decodes both code columns (Decoded SOR + Aggressive Decoded) cheat-sheet style. |
| 6 | `M6_LogGeminiSummary` | Suburb summary into a master file - asks append vs separate sheet, pick vs create master. |
| 7 | `M7_BuildSMS` | WhatsApp click-to-send + copyable SMS Text per job. |
| 8 | `M8_PrepAuditSheet` | Audit-list prep (replaces Miguel's old macros). |
| 9 | `M9_ExportRouteToMaster` | Exports the route sheet into a master file - asks append vs separate sheet, pick vs create master. |

## Route sheet columns (matches the reference layout)

`Rank | Order Number | Response Type | Address | Building Suburb |
Region / Corridor | Est. Driving Distance (km) | Approx. Distance from
Previous Stop | Est. Drive Time | Straight-Line Distance (km) | Status |
Task Title / Work Description | Unit | STATUS | APPOINTMENT | Name | Phone |
Address (Maps) | Inspect & Report`

- A-J headers: teal (2C5E8A); K-M and P-S: dark blue (1F4E79);
  STATUS and APPOINTMENT: yellow.
- STATUS and APPOINTMENT start blank for manual fill.
- Inspect & Report flags `I&R` (inspect and report / IAR) or `PAS`
  (PAS / gain entry jobs).
- Columns A-L match the Gemini export - paste the sorted Gemini list
  over A1:L (Paste > Values).

## Daily workflow

1. Paste the day's WMS export into `M DATA`.
2. `M1_ExtractRouteSheet` (sheet name = today, region, Completed only,
   unassigned only).
3. Run the jobs through Gemini, paste the sorted list over A1:L
   (Paste > Values).
4. `M2_SortByDistance`, delete the leftover row(s) at the bottom.
5. `M3_AddSORDetails` (area 12), `M4_AggressiveSORSearch`,
   `M5_DecodeSORColumn`.
6. `M6_LogGeminiSummary` - pick the Gemini file, choose append vs
   separate sheet, pick or create the master
   (`Suburb_Summary_Master.xlsx` by default).
7. `M7_BuildSMS` - WhatsApp Message (click-to-send) + SMS Text
   (copyable). Subcontractor is written as contractor in the text.
8. Fill STATUS / APPOINTMENT by hand, then `M9_ExportRouteToMaster`
   (append into ROUTE LOG with a Date column and alternating
   light-blue / light-green day blocks, or a worksheet per date -
   `Route_Master.xlsx` by default).
9. Save.

## Master files

| Macro | Default master | Inside |
|---|---|---|
| M6 | `Suburb_Summary_Master.xlsx` | SUBURB SUMMARY LOG (all days, dated, pivot-ready) or one worksheet per date |
| M9 | `Route_Master.xlsx` | ROUTE LOG (Date column + full route layout, colours preserved) or one worksheet per date |

Both ask: append into the shared sheet (Yes) or separate worksheet per
date (No), then pick an existing master (file dialog) or create a new
one (name). Masters live next to the daily workbook, or in the master
folder (`OneDrive\DOWNER_Excel_Macro_Project_1` on this machine,
`OneDrive - Downer\Ashok_Daily_Run_Downer_1` on the work machine).

## Install (pick ONE option)

**Option A - automatic (recommended)**
1. In Excel: File > Options > Trust Center > Trust Center Settings > Macro
   Settings > tick **"Trust access to the VBA project object model"** > OK.
2. Double-click `Install_RouteExtractor_Macro.vbs`. Done - the macros are then
   available in every Excel workbook.

**Option B - manual, no security change**
1. Start Excel, press `Alt+F11` to open the VBA editor.
2. In the Project pane (left), select `VBAProject (PERSONAL.XLSB)`.
   If PERSONAL.XLSB does not exist, record a dummy macro once
   (View > Macros > Record Macro > OK > Stop Recording) to create it.
3. File > Import File... > choose `RouteExtractor.bas`.
4. Save (Ctrl+S) and close the VBA editor.

## Notes

- `DATA - don't touch` and all other sheets are never modified.
- Running a macro again with the same sheet name refreshes that sheet.
- SOR catalogues are found automatically (workbook folder, then common
  machine folders) - no configuration needed.
- Macros run on the laptop/desktop only; the phone app can open the
  finished file and use the clickable links (WhatsApp, phone).
- Re-exporting the same date replaces that day's rows (never duplicates).
