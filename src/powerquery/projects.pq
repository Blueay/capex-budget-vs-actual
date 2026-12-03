// Power Query (M): project master data
let
    Source = Csv.Document(File.Contents(DataPath & "projects.csv"), [Delimiter = ",", Encoding = 65001]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    Typed = Table.TransformColumnTypes(Headers, {
        {"project_id", type text}, {"project_name", type text}, {"program", type text},
        {"cost_center", type text}, {"capex_type", type text}, {"owner", type text},
        {"status", type text}, {"start_month", Int64.Type}, {"end_month", Int64.Type},
        {"budget_total_eur", type number}}, "en-US")
in
    Typed
