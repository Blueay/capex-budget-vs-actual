// Power Query (M): monthly budget per project
let
    Source = Csv.Document(File.Contents(DataPath & "budget_2026.csv"), [Delimiter = ",", Encoding = 65001]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    Typed = Table.TransformColumnTypes(Headers, {
        {"project_id", type text}, {"month", type text}, {"budget_eur", type number}}, "en-US")
in
    Typed
