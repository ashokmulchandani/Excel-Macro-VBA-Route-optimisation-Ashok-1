# Route Extractor Macro - DOWNER Inspections

Builds the daily route sheet (like `261208ROUTE`) from the `DATA - don't touch`
sheet in the Inspections Data workbook.

## Files

| File | Purpose |
|---|---|
| `RouteExtractor.bas` | The VBA module (2 macros: `ExtractRouteSheet`, `PrepAuditSheet`) |
| `Install_RouteExtractor_Macro.vbs` | One-time installer into your Personal Macro Workbook |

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

## Daily use

1. Paste the day's WMS export into `M DATA` (as usual).
2. Press `Alt+F8` and run **ExtractRouteSheet**:
   - Start address - default `Waitara NSW` (any format: suburb, suburb +
     postcode, full address). Leave BLANK for manual mode (no reordering,
     distances stay blank for hand-filling).
   - Keep suburbs together? - Yes = suburb by suburb like your current
     routes, No = one continuous chain.
   - Sheet name - pre-filled as today's `ddMMyyROUTE`, overtype to change
   - Region - Macarthur / Inner City / Illawarra / ALL
   - Completed only? - Yes / No
3. The macro geocodes every address (free OpenStreetMap, cached in the
   hidden `_GEO_CACHE` sheet), orders the jobs nearest-neighbour from
   the start point, and fills the Distance column automatically:
   driving km from the previous stop (free OSRM routing; `~` prefix =
   straight-line fallback). The first row shows `X km from <start>`.
4. Fill APPOINTMENT by hand as usual (e.g. 1130-12, LFT MSG, IAR).

First run takes ~4-5 minutes for ~110 jobs (the free geocoder allows
1 request/second); later runs reuse the cache and are much faster.

Also available: **PrepAuditSheet** - runs on the active audit list sheet and
does what the old recorded AUDITSORT macros did (inserts NOTES/SORT columns,
sorts by suburb/street/number, highlights duplicate orders, borders,
autofilter) - works on any sheet name and any number of rows.

## Notes

- `DATA - don't touch` and all other sheets are never modified.
- Running the macro again with the same sheet name refreshes that sheet.
- Verified against `261208ROUTE`: same rows, same within-suburb street
  ordering (24/27 suburb blocks match exactly; the rest are manual route
  reorderings in the original).
