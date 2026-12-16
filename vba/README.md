# VBA

`Formatter.bas` holds the `FormatTMSExport` procedure from `TMSformatter_Macroworkbook.xlsm`.

It formats the TMS export on the active sheet:

1. Keeps loads whose ScheduledPickup falls in the pickup window.
2. Keeps Mode = LTL or Truckload.
3. Deletes unneeded columns.
4. Reorders columns and inserts an empty `Current location` column (B).
5. Sorts LTL first, then Truckload, by LoadNumber.
6. Fills LTL rows light green with Cambria font.
7. Adds borders and autofits columns.

The pickup window is fixed for the demo data (12/15/26 00:00 to 12/16/26 08:00). For daily use, set `pickupStart = Date` and `pickupEnd = Date + 1 + TimeSerial(8, 0, 0)`.

To export the module: open the VBA editor (Alt+F11), right-click module **Formatter**, choose **Export File**, and save it here as `Formatter.bas`.
