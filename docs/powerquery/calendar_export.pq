// Power Query M: load the Outlook CSV export into Excel.
//
// 1. Export the shared calendar from classic Outlook as CSV and save it to a
//    stable path, for example C:\calendar-exports\production_calendar.csv
// 2. In Excel: Data > Get Data > From File > From Text/CSV, or
//    Data > Get Data > Launch Power Query Editor > Advanced Editor, then paste
//    this query.
// 3. Change FilePath below to the CSV location.
// 4. Close & Load. Later, use Data > Refresh All after replacing the CSV.
//
// This query keeps every row, including subjects that do not follow the
// Line | Job code | Quantity | Job type convention. Filter the Parsed column
// after the Python refresh if you want only clean rows.

let
    FilePath = "C:\calendar-exports\production_calendar.csv",
    Source = Csv.Document(
        File.Contents(FilePath),
        [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    Typed = Table.TransformColumnTypes(
        Headers,
        {
            {"Subject", type text},
            {"Start Date", type text},
            {"Start Time", type text},
            {"End Date", type text},
            {"End Time", type text},
            {"All day event", type text},
            {"Location", type text},
            {"Description", type text}
        }
    ),
    SplitSubject = Table.SplitColumn(
        Typed,
        "Subject",
        Splitter.SplitTextByDelimiter(" | ", QuoteStyle.Csv),
        {"Line", "Job code", "Quantity", "Job type"}
    ),
    Parsed = Table.AddColumn(
        SplitSubject,
        "Parsed",
        each
            [Line] <> null
            and [Job code] <> null
            and [Quantity] <> null
            and [Job type] <> null
            and [Line] <> ""
            and [Job code] <> ""
            and [Job type] <> "",
        type logical
    )
in
    Parsed
