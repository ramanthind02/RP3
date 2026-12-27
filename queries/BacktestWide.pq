let
    Source = BacktestPrices,
    AdjSrc = Table.SelectColumns(Source, {"Date", "Ticker", "Adj Close"}),
    CloseSrc = Table.SelectColumns(Source, {"Date", "Ticker", "Close"}),
    AdjPivot = Table.Pivot(AdjSrc, {"VTI", "TLT", "GLD"}, "Ticker", "Adj Close"),
    ClosePivot = Table.Pivot(CloseSrc, {"VTI", "TLT", "GLD"}, "Ticker", "Close"),
    AdjNamed = Table.RenameColumns(AdjPivot, {{"VTI", "VTI_Adj"}, {"TLT", "TLT_Adj"}, {"GLD", "GLD_Adj"}}),
    CloseNamed = Table.RenameColumns(ClosePivot, {{"VTI", "VTI_Close"}, {"TLT", "TLT_Close"}, {"GLD", "GLD_Close"}}),
    Joined = Table.NestedJoin(AdjNamed, {"Date"}, CloseNamed, {"Date"}, "CloseCols", JoinKind.Inner),
    Expanded = Table.ExpandTableColumn(Joined, "CloseCols", {"VTI_Close", "TLT_Close", "GLD_Close"}),
    Complete = Table.SelectRows(
        Expanded,
        each [VTI_Adj] <> null and [TLT_Adj] <> null and [GLD_Adj] <> null
            and [VTI_Close] <> null and [TLT_Close] <> null and [GLD_Close] <> null
    ),
    Typed = Table.TransformColumnTypes(
        Complete,
        {
            {"Date", type date},
            {"VTI_Adj", type number},
            {"TLT_Adj", type number},
            {"GLD_Adj", type number},
            {"VTI_Close", type number},
            {"TLT_Close", type number},
            {"GLD_Close", type number}
        }
    ),
    Sorted = Table.Sort(Typed, {{"Date", Order.Ascending}})
in
    Sorted
