let
    Source = Folder.Files(pBacktestFolder),
    CsvOnly = Table.SelectRows(Source, each Text.Lower([Extension]) = ".csv"),
    AddedTicker = Table.AddColumn(
        CsvOnly,
        "Ticker",
        each Text.Upper(Text.BeforeDelimiter([Name], ".")),
        type text
    ),
    KnownTickers = Table.SelectRows(AddedTicker, each List.Contains({"VTI", "TLT", "GLD"}, [Ticker])),
    Cleaned = Table.AddColumn(
        KnownTickers,
        "Data",
        each fnCleanYahoo([Folder Path] & [Name], [Ticker])
    ),
    Combined = Table.Combine(Cleaned[Data]),
    Typed = Table.TransformColumnTypes(
        Combined,
        {
            {"Date", type date},
            {"Ticker", type text},
            {"Open", type number},
            {"High", type number},
            {"Low", type number},
            {"Close", type number},
            {"Adj Close", type number},
            {"Volume", Int64.Type}
        }
    ),
    Sorted = Table.Sort(Typed, {{"Date", Order.Ascending}, {"Ticker", Order.Ascending}})
in
    Sorted
