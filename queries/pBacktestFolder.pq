let
    Source = Excel.CurrentWorkbook(){[Name="SetupBacktestFolder"]}[Content]{0}[Column1]
in
    Source
