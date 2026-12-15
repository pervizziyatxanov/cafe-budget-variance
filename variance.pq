// Paste into a blank Power Query in the variance workbook.
// Keep one record per branch, month and account in the output.
let
    Source = Excel.CurrentWorkbook(),
    Keys = {"Branch", "Month", "Account"},
    ReadLedger = (name as text) as table =>
        let
            Input = Table.SelectColumns(Source{[Name=name]}[Content], Keys & {"Amount"}),
            Typed = Table.TransformColumnTypes(Input, {
                {"Branch", type text}, {"Month", Int64.Type},
                {"Account", type text}, {"Amount", Currency.Type}
            }),
            Invalid = Table.SelectRows(Typed, each List.Contains(Record.FieldValues(_), null)
                or [Month] < 1 or [Month] > 6)
        in
            if Table.IsEmpty(Invalid) then Typed else error ("Missing value or invalid month in " & name),
    Accounts = Table.TransformColumnTypes(Source{[Name="tblAccount"]}[Content], {{"Account", type text}}),
    Budget = ReadLedger("tblBudget"),
    Actual = ReadLedger("tblActual"),
    // A duplicate account would multiply amounts after the join.
    Mapping = if Table.IsDistinct(Accounts, {"Account"}) then Accounts
              else error "Duplicate account in tblAccount",
    Plan = if Table.IsDistinct(Budget, Keys) then Budget
           else error "Duplicate branch, month and account in tblBudget",
    Tagged = Table.Combine({
        Table.AddColumn(Actual, "Scenario", each "Actual", type text),
        Table.AddColumn(Plan, "Scenario", each "Budget", type text)
    }),
    Totals = Table.Pivot(Tagged, {"Actual", "Budget"}, "Scenario", "Amount", List.Sum),
    Joined = Table.NestedJoin(Totals, {"Account"}, Mapping, {"Account"}, "Map", JoinKind.LeftOuter),
    Classified = Table.ExpandTableColumn(Joined, "Map", {"Name", "Type"}),
    Impact = Table.AddColumn(Classified, "Profit impact AZN", each
        if [Actual] = null or [Budget] = null or not List.Contains({"Income", "Cost"}, [Type])
        then error "Check scenario and account mapping"
        else if [Type] = "Income" then [Actual] - [Budget] else [Budget] - [Actual], Currency.Type)
in
    Impact
