// =====================================================================================
//  Caspian Lane Retail - Sales data cleaning (Power Query / M)
//  Query name in the workbook : qCleanSales   ->  loaded to table tblClean ('Clean Data')
//  Inputs (Excel Tables inside Sales_Analytics_Portfolio.xlsx):
//      tblRaw       'Raw Data' sheet  - untouched source export (10,150 rows)
//      tblProducts  'Lookups' sheet   - product master (single source of truth for product attributes)
//      tblCityMap   'Lookups' sheet   - every known city spelling (trimmed, lower-case) -> standard city
//      tblCities    'Lookups' sheet   - standard city -> economic region
//  Refresh: Data > Refresh All.  The raw table is never modified - every step works on a copy.
// =====================================================================================
let
    // ---------- 0. Sources -------------------------------------------------------------
    Source   = Excel.CurrentWorkbook(){[Name = "tblRaw"]}[Content],
    Products = Table.Buffer(Excel.CurrentWorkbook(){[Name = "tblProducts"]}[Content]),
    CityMap  = Table.Buffer(Excel.CurrentWorkbook(){[Name = "tblCityMap"]}[Content]),
    Cities   = Table.Buffer(Excel.CurrentWorkbook(){[Name = "tblCities"]}[Content]),

    // ---------- Helper functions --------------------------------------------------------
    // Same behaviour as Excel =TRIM(CLEAN(x)): strips non-printable characters, trims both
    // ends and collapses repeated inner spaces. Empty text becomes null (a true missing value).
    fnTrim = (v as any) as nullable text =>
        if v = null then null else
        let t = Text.Combine(List.Select(Text.Split(Text.Clean(Text.From(v, "en-US")), " "), each _ <> ""), " ")
        in  if t = "" then null else t,
    // Culture is fixed to "en-US" on purpose: under Azerbaijani/Turkish regional settings
    // Text.Lower("ELVIN") returns "elvın" (dotless i) and Text.Proper("ilkin") returns "İlkin".
    fnProper = (v as any) as nullable text => let t = fnTrim(v) in if t = null then null else Text.Proper(t, "en-US"),
    fnKey    = (v as any) as nullable text => let t = fnTrim(v) in if t = null then null else Text.Lower(t, "en-US"),
    fnNumber = (v as any) as nullable number =>
        if v = null then null
        else if Value.Is(v, type number) then v
        else try Number.From(fnTrim(v), "en-US") otherwise null,      // "N/A", "" -> null
    MonthNo  = [jan = 1, feb = 2, mar = 3, apr = 4, may = 5, jun = 6, jul = 7, aug = 8, sep = 9, oct = 10, nov = 11, dec = 12],
    // Accepts real dates/datetimes, Excel serials and the text layouts found in the export:
    // dd/mm/yyyy, yyyy.mm.dd, dd-mm-yyyy, yyyy-mm-dd, "Mmm d, yyyy"
    fnDate = (v as any) as nullable date =>
        if v = null then null
        else if Value.Is(v, type datetime) then Date.From(v)
        else if Value.Is(v, type date) then v
        else if Value.Is(v, type number) then Date.From(v)
        else try
            let t = fnTrim(v),
                p = List.Select(Text.SplitAny(Text.Replace(t, ",", ""), "/.- "), each _ <> ""),
                n = (i) => Number.From(p{i})
            in  if Text.Contains(t, "/") then #date(n(2), n(1), n(0))
                else if Text.Contains(t, ".") then #date(n(0), n(1), n(2))
                else if Text.Contains(t, "-") then (if Text.Length(p{0}) = 4 then #date(n(0), n(1), n(2)) else #date(n(2), n(1), n(0)))
                else #date(n(2), Record.Field(MonthNo, Text.Lower(Text.Start(p{0}, 3))), n(1))
        otherwise null,
    ChannelMap = Record.FromList(
        {"In-Store", "In-Store", "In-Store", "Website", "Website", "Website", "Mobile App", "Mobile App", "Marketplace"},
        {"in-store", "in store", "instore", "website", "web site", "web-site", "mobile app", "app", "marketplace"}),
    StatusMap  = [completed = "Completed", complete = "Completed", returned = "Returned", cancelled = "Cancelled", canceled = "Cancelled"],

    // ---------- 1. Trim / clean / standardise text --------------------------------------
    Cleaned = Table.TransformColumns(Source, {
        {"Order ID",       each Text.Upper(fnTrim(_), "en-US"), type text},
        {"Customer ID",    each Text.Upper(fnTrim(_), "en-US"), type text},
        {"Product ID",     each Text.Upper(fnTrim(_), "en-US"), type text},
        {"Customer Name",  fnProper, type nullable text},
        {"Gender",         each let g = fnKey(_) in if g = "m" or g = "male" then "Male" else if g = "f" or g = "female" then "Female" else null, type nullable text},
        {"City",           fnKey, type nullable text},
        {"Sales Channel",  each Record.FieldOrDefault(ChannelMap, fnKey(_) ?? "", null), type nullable text},
        {"Payment Method", each let p = fnProper(_) in if p = null then null else Text.Replace(p, "Cash On Delivery", "Cash on Delivery"), type nullable text},
        {"Order Status",   each Record.FieldOrDefault(StatusMap, fnKey(_) ?? "", null), type nullable text},
        // ---------- 2. Fix data types and invalid numbers ----------------------------------
        {"Order Date",     fnDate, type nullable date},
        {"Age",            each let a = fnNumber(_) in if a = null or a < 18 or a > 85 then null else a, type nullable number},
        {"Quantity",       fnNumber, type nullable number},
        {"Unit Price",     each let x = fnNumber(_) in if x = null or x <= 0 then null else x, type nullable number},
        {"Unit Cost",      each let x = fnNumber(_) in if x = null or x <= 0 then null else x, type nullable number},
        {"Discount",       each let d = fnNumber(_) in if d = null then 0 else if d > 1 then d / 100 else d, type number}
    }),

    // ---------- 3. Year typos (e.g. 2042 instead of 2024): take the year encoded in the Order ID
    FixedYear = Table.ReplaceValue(Cleaned, each [Order Date], each
        let idYear = Number.From(Text.Middle([Order ID], 4, 4)), d = [Order Date]
        in  if d <> null and Date.Year(d) <> idYear and (idYear = 2024 or idYear = 2025)
            then #date(idYear, Date.Month(d), Date.Day(d)) else d,
        Replacer.ReplaceValue, {"Order Date"}),

    // ---------- 4. Standardise city through the mapping table, derive region from city ---
    WithCity = Table.AddColumn(FixedYear, "City Std", each
        let r = Table.SelectRows(CityMap, (m) => m[#"City Key (trimmed, lower-case)"] = [City])
        in  if [City] = null or Table.IsEmpty(r) then null else r{0}[Standard City], type nullable text),

    // ---------- 5. Recover missing customer attributes from the customer's other orders ---
    CustomerMaster = Table.Buffer(Table.Group(WithCity, {"Customer ID"}, {
        {"m Name",   each List.First(List.RemoveNulls([Customer Name])), type nullable text},
        {"m Gender", each List.First(List.RemoveNulls([Gender])), type nullable text},
        {"m Age",    each List.First(List.RemoveNulls([Age])), type nullable number},
        {"m City",   each List.First(List.RemoveNulls([City Std])), type nullable text}})),
    Joined   = Table.NestedJoin(WithCity, {"Customer ID"}, CustomerMaster, {"Customer ID"}, "CM", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Joined, "CM", {"m Name", "m Gender", "m Age", "m City"}),
    Filled   = Table.AddColumn(
                 Table.AddColumn(
                   Table.AddColumn(
                     Table.AddColumn(Expanded, "Customer Name 2", each [Customer Name] ?? [m Name], type nullable text),
                   "Gender 2", each [Gender] ?? [m Gender] ?? "Unknown", type text),
                 "Age 2", each [Age] ?? [m Age], type nullable number),
               "City 2", each [City Std] ?? [m City], type nullable text),

    // ---------- 6. Region from the city reference (raw Region column is not trusted) -----
    WithRegion = Table.AddColumn(Filled, "Region 2", each
        let r = Table.SelectRows(Cities, (c) => c[City] = [City 2]) in if Table.IsEmpty(r) then null else r{0}[Region], type nullable text),

    // ---------- 7. Product attributes + missing price/cost from the product master -------
    WithProd = Table.ExpandTableColumn(
        Table.NestedJoin(WithRegion, {"Product ID"}, Products, {"Product ID"}, "PM", JoinKind.LeftOuter),
        "PM", {"Product Name", "Category", "Subcategory", "List Price", "Unit Cost"},
              {"PM Name", "PM Category", "PM Subcategory", "PM Price", "PM Cost"}),
    Final = Table.SelectColumns(
        Table.AddColumn(Table.AddColumn(WithProd, "Unit Price 2", each [Unit Price] ?? [PM Price], type number),
                        "Unit Cost 2", each [Unit Cost] ?? [PM Cost], type number),
        {"Order ID", "Order Date", "Customer ID", "Customer Name 2", "Gender 2", "Age 2", "City 2", "Region 2",
         "Product ID", "PM Name", "PM Category", "PM Subcategory", "Quantity", "Unit Price 2", "Unit Cost 2",
         "Discount", "Sales Channel", "Payment Method", "Order Status"}),
    Renamed = Table.RenameColumns(Final, {
        {"Customer Name 2", "Customer Name"}, {"Gender 2", "Gender"}, {"Age 2", "Age"}, {"City 2", "City"}, {"Region 2", "Region"},
        {"PM Name", "Product Name"}, {"PM Category", "Category"}, {"PM Subcategory", "Subcategory"},
        {"Unit Price 2", "Unit Price"}, {"Unit Cost 2", "Unit Cost"}}),

    // ---------- 8. Unknown labels for values that cannot be recovered ---------------------
    Unknowns = Table.ReplaceValue(Table.ReplaceValue(Renamed, null, "Unknown", Replacer.ReplaceValue, {"Sales Channel", "Payment Method"}),
                                  null, "Unknown", Replacer.ReplaceValue, {"Customer Name", "City", "Region"}),

    // ---------- 9. Remove invalid rows (zero / negative quantity, no valid date) ----------
    ValidRows = Table.SelectRows(Unknowns, each [Quantity] <> null and [Quantity] > 0 and [Order Date] <> null
                                              and [Order Date] >= #date(2024, 1, 1) and [Order Date] <= #date(2025, 12, 31)),

    // ---------- 10. Remove duplicates (exact + near duplicates that became identical) ----
    Deduped = Table.Distinct(ValidRows),

    // ---------- 11. Types and sort ---------------------------------------------------------
    Typed = Table.TransformColumnTypes(Deduped, {
        {"Order Date", type date}, {"Age", Int64.Type}, {"Quantity", Int64.Type},
        {"Unit Price", Currency.Type}, {"Unit Cost", Currency.Type}, {"Discount", Percentage.Type}}),
    Sorted = Table.Sort(Typed, {{"Order Date", Order.Ascending}, {"Order ID", Order.Ascending}})
in
    Sorted
