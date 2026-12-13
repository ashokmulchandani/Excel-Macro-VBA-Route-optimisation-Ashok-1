# Route Extractor Macros - DOWNER Inspections (v4)

Builds the daily route sheet from the `DATA - don't touch` sheet, adds the
SOR codes, and keeps a daily suburb-summary log for pivoting.

## The 3 macros (all in PERSONAL.XLSB, available in every workbook)

| # | Macro | What it does |
|---|---|---|
| 1 | `ExtractRouteSheet` | Builds the route sheet (prompts: sheet name, region, completed-only). Columns A-L **match the Gemini export 1:1** so the sorted Gemini list pastes straight in. ~1 second. |
| 2 | `SortByDistance` | Run after pasting Gemini. Sorts all rows by Est. Driving Distance (km), closest first, renumbers Rank; rows with no distance sink to the bottom. |
| 3 | `AddSORDetails` | Run on the route sheet. Adds SOR Code / Trade / Rate / ? columns by keyword-matching each job against the SoR catalogue (prompts for contract area, default 12). ~5 seconds. |
| 4 | `LogGeminiSummary` | Appends the Gemini file's Suburb_Summary into the cumulative `SUBURB SUMMARY LOG` sheet (sorted by date, pivot-ready, skips rows already logged). |
| - | `PrepAuditSheet` | Audit-list prep (what Miguel's old recorded macros did): inserts NOTES/SORT, sorts, highlights duplicates, borders, autofilter. |

## Daily workflow

1. Paste the day's WMS export into `M DATA` (as usual).
2. `Alt+F8` > **ExtractRouteSheet**:
   - Sheet name - pre-filled as today's `ddmmyyROUTE`
   - Region - Macarthur / Inner City / Illawarra / ALL
   - Completed only? - Yes / No
3. The sheet is built with columns A-L matching the Gemini export:
   `Rank | Order Number | Response Type | Address | Building Suburb |
   Region / Corridor | Est. Driving Distance (km) | Approx. Distance from
   Previous Stop | Est. Drive Time | Straight-Line Distance (km) | Status |
   Task Title / Work Description`
   plus computed extras M-Q: `Unit | Name | Phone | Inspect & Report |
   APPOINTMENT`.
4. Run the jobs through Gemini as you do today, then **copy the sorted list
   from the Gemini file and paste it back over A1:L on the route sheet
   (Paste > Values)** - that brings the route order, distances and drive
   times. Delete any row the planner drops.
5. Run **AddSORDetails** on the route sheet to fill SOR Code / Trade / Rate.
   Rows with an uncertain match are flagged `?` - hover the SOR Code for the
   runner-up alternatives.
6. Run **LogGeminiSummary** and pick the Gemini export - the day's suburb
   summary is appended to `SUBURB SUMMARY LOG`. (Or paste the Suburb_Summary
   rows into that sheet yourself - the headers match exactly.)
   Later: Insert > PivotTable on the log sheet to pivot by date/suburb.
7. Fill APPOINTMENT by hand as usual.

## The extras the macros add for free

- **Unit** column parsed from the address (e.g. `2/165 RIVERSIDE DR` -> `2`)
- **Name** extracted from the description ("Tenant Sam ...", "TNT RONALD ...")
- **Phone** (02/04 numbers) - click to call (`tel:` hyperlink)
- **Address** - click to open in Google Maps
- **Inspect & Report** flag when the description mentions it
- Duplicate addresses highlighted red
- Order numbers kept as text (leading zeros preserved)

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
- Running the macro again with the same sheet name refreshes that sheet.
- The SOR lookup needs the `DOWNER_SOR_Codes` folder next to the workbook.
- The old auto-route (geocoding / OSRM) has been removed from the flow -
  distances now come from your Gemini export, exactly as you asked.
