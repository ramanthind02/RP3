let
    Source = Excel.CurrentWorkbook(){[Name="SetupLiveFolder"]}[Content]{0}[Column1]
in
    Source
