// Power Query (M): combine and clean all monthly actuals exports
// Query name in Excel: actuals_clean
let
    // 1. Read all files in the actuals folder
    Source = Folder.Files(DataPath & "actuals"),

    // 2. Keep CSV files only
    CsvOnly = Table.SelectRows(Source, each [Extension] = ".csv"),

    // 3. Parse each file: semicolon-separated, UTF-8, first row = headers
    Parsed = Table.AddColumn(CsvOnly, "Data", each
        Table.PromoteHeaders(
            Csv.Document([Content], [Delimiter = ";", Encoding = 65001]),
            [PromoteAllScalars = true])),

    // 4. Keep file name (audit trail) and expand the bookings
    KeepCols = Table.SelectColumns(Parsed, {"Name", "Data"}),
    Expanded = Table.ExpandTableColumn(KeepCols, "Data",
        {"posting_date", "document_no", "project_id", "vendor", "cost_type", "amount_eur"}),
    RenamedFile = Table.RenameColumns(Expanded, {{"Name", "source_file"}}),

    // 5. Clean project IDs: remove spaces, upper case, empty -> null
    CleanId = Table.TransformColumns(RenamedFile, {{"project_id", each Text.Upper(Text.Trim(_)), type text}}),
    EmptyToNull = Table.ReplaceValue(CleanId, "", null, Replacer.ReplaceValue, {"project_id"}),

    // 6. Set data types (German locale reads the decimal comma)
    Typed = Table.TransformColumnTypes(EmptyToNull, {
        {"posting_date", type date}, {"document_no", Int64.Type},
        {"vendor", type text}, {"cost_type", type text},
        {"amount_eur", type number}}, "de-DE"),

    // 7. Remove duplicate bookings (document number is the unique key)
    NoDuplicates = Table.Distinct(Typed, {"document_no"}),

    // 8. Flag bookings without a project
    Flagged = Table.AddColumn(NoDuplicates, "is_unassigned", each [project_id] = null, type logical),

    // 9. Month key (yyyy-MM) to match the budget later
    AddMonth = Table.AddColumn(Flagged, "month", each Date.ToText([posting_date], "yyyy-MM"), type text)
in
    AddMonth
