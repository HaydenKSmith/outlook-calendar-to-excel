# Power Query and no-code Excel options

The Python refresh is the supported path: it reads Graph or an export, parses the subject convention, and writes the Entries and Exceptions sheets.

Two Excel-only options are useful when someone wants the raw calendar inside a workbook without running Python.

## Power Query from the CSV export

`calendar_export.pq` loads Outlook's CSV export, splits the subject on ` | `, and adds a `Parsed` flag. After the query is loaded:

1. Replace the CSV at the path named in the query.
2. In Excel, choose **Data > Refresh All**.

Power Query does not call Microsoft Graph in this example. It is a file-based companion to the export fallback.

## Microsoft Exchange connector

Excel can also connect to a mailbox calendar directly:

1. **Data > Get Data > From Online Services > From Microsoft Exchange Online**.
2. Sign in with an account that can open the shared calendar.
3. Select the calendar table and load or transform it.

That connector is convenient for ad-hoc browsing. It does not apply this project's subject convention or Exceptions sheet, and shared-calendar visibility still depends on Exchange permissions. Use the Python refresh when the planning workbook needs stable columns and flagged parse failures.
