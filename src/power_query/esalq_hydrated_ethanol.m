let
    Source = Web.BrowserContents("https://cepea.org.br/br/indicador/etanol.aspx"),
    #"Extracted Table From Html" = Html.Table(Source, {{"Column1", "TABLE[id='imagenet-indicador1'] > * > TR > :nth-child(1)"}, {"Column2", "TABLE[id='imagenet-indicador1'] > * > TR > :nth-child(2)"}, {"Column3", "TABLE[id='imagenet-indicador1'] > * > TR > :nth-child(3)"}, {"Column4", "TABLE[id='imagenet-indicador1'] > * > TR > :nth-child(4)"}}, [RowSelector="TABLE[id='imagenet-indicador1'] > * > TR"]),
    #"Promoted Headers" = Table.PromoteHeaders(#"Extracted Table From Html", [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"", type text}, {"R$/litro", type number}, {"US$/litro", type number}, {"Var./semana", Percentage.Type}}),
    #"Split Column by Delimiter" = Table.SplitColumn(#"Changed Type", "", Splitter.SplitTextByDelimiter("-", QuoteStyle.Csv), {".1", ".2"}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Split Column by Delimiter",{{".1", Int64.Type}, {".2", type date}}),
    #"Renamed Columns" = Table.RenameColumns(#"Changed Type1",{{".1", "Order"}, {".2", "Data"}})
in
    #"Renamed Columns"
