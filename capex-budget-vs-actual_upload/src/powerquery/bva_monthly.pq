// Power Query (M): budget vs. actual per project and month ("append & group")
let
    // 1. Budget rows: budget filled, actual = 0
    BudgetRows = Table.AddColumn(
        Table.SelectColumns(budget, {"project_id", "month", "budget_eur"}),
        "actual_eur", each 0, type number),

    // 2. Actual rows: bookings without project -> "UNASSIGNED"
    ActFilled = Table.ReplaceValue(actuals_clean, null, "UNASSIGNED", Replacer.ReplaceValue, {"project_id"}),
    ActualRows = Table.AddColumn(
        Table.RenameColumns(
            Table.SelectColumns(ActFilled, {"project_id", "month", "amount_eur"}),
            {{"amount_eur", "actual_eur"}}),
        "budget_eur", each 0, type number),

    // 3. Append both and sum per project and month
    Combined = Table.Combine({BudgetRows, ActualRows}),
    Grouped = Table.Group(Combined, {"project_id", "month"}, {
        {"budget_eur", each List.Sum([budget_eur]), type number},
        {"actual_eur", each List.Sum([actual_eur]), type number}}),

    // 4. Add project attributes (program, owner, ...)
    Merged = Table.NestedJoin(Grouped, {"project_id"}, projects, {"project_id"}, "P", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "P",
        {"project_name", "program", "cost_center", "capex_type", "owner", "status"}),
    FillProgram = Table.ReplaceValue(Expanded, null, "Unassigned", Replacer.ReplaceValue, {"program"}),

    // 5. Month number for YTD filters (e.g. "2026-10" -> 10)
    AddMonthNo = Table.AddColumn(FillProgram, "month_no", each Number.FromText(Text.End([month], 2)), Int64.Type),

    // 6. Sort
    Sorted = Table.Sort(AddMonthNo, {{"project_id", Order.Ascending}, {"month", Order.Ascending}})
in
    Sorted
