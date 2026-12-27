(FilePath as text, Ticker as text) as table =>
let
    Source = Csv.Document(
        File.Contents(FilePath),
        [
            Delimiter = "#(tab)",
            Columns = 7,
            Encoding = 65001,
            QuoteStyle = QuoteStyle.None
        ]
    ),
    KeepPriceRows = Table.SelectRows(
        Source,
        each
            let
                DateText = if [Column1] = null then "" else Text.Trim(Text.From([Column1])),
                SecondText = if [Column2] = null then "" else Text.Trim(Text.From([Column2])),
                CloseText = if [Column5] = null then "" else Text.Trim(Text.From([Column5]))
            in
                DateText <> ""
                and Text.Lower(DateText) <> "date"
                and not Text.StartsWith(DateText, "Date,")
                and CloseText <> ""
                and not Text.Contains(SecondText, "Dividend")
                and not Text.Contains(SecondText, "Split")
    ),
    Renamed = Table.RenameColumns(
        KeepPriceRows,
        {
            {"Column1", "DateText"},
            {"Column2", "Open"},
            {"Column3", "High"},
            {"Column4", "Low"},
            {"Column5", "Close"},
            {"Column6", "Adj Close"},
            {"Column7", "Volume"}
        }
    ),
    TypedNumbers = Table.TransformColumns(
        Renamed,
        {
            {"Open", each Number.FromText(Text.Trim(Text.From(_)), "en-US"), type number},
            {"High", each Number.FromText(Text.Trim(Text.From(_)), "en-US"), type number},
            {"Low", each Number.FromText(Text.Trim(Text.From(_)), "en-US"), type number},
            {"Close", each Number.FromText(Text.Trim(Text.From(_)), "en-US"), type number},
            {"Adj Close", each Number.FromText(Text.Trim(Text.From(_)), "en-US"), type number},
            {"Volume", each Number.FromText(Text.Replace(Text.Trim(Text.From(_)), ",", ""), "en-US"), Int64.Type}
        }
    ),
    AddedDate = Table.AddColumn(
        TypedNumbers,
        "Date",
        each Date.FromText(Text.Trim(Text.From([DateText])), [Format = "MMM d, yyyy", Culture = "en-US"]),
        type date
    ),
    AddedTicker = Table.AddColumn(AddedDate, "Ticker", each Ticker, type text),
    Selected = Table.SelectColumns(
        AddedTicker,
        {"Date", "Ticker", "Open", "High", "Low", "Close", "Adj Close", "Volume"}
    ),
    Sorted = Table.Sort(Selected, {{"Date", Order.Ascending}})
in
    Sorted
