let
    Source = LivePrices,
    Grouped = Table.Group(
        Source,
        {"Ticker"},
        {{"Latest", each Table.Last(Table.Sort(_, {{"Date", Order.Ascending}})), type record}}
    ),
    Expanded = Table.ExpandRecordColumn(
        Grouped,
        "Latest",
        {"Date", "Open", "High", "Low", "Close", "Adj Close", "Volume"},
        {"Date", "Open", "High", "Low", "Close", "Adj Close", "Volume"}
    ),
    Sorted = Table.Sort(Expanded, {{"Ticker", Order.Ascending}})
in
    Sorted
