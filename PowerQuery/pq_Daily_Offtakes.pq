let
    // Reads the base Data_Drop folder path from the named cell Param_DataDropPath (SKU_Master_Config!$C$8)
    BaseFolder = Text.TrimEnd(Text.From(Excel.CurrentWorkbook(){[Name="Param_DataDropPath"]}[Content]{0}[Column1]), "\"),
    TargetFolder = BaseFolder & "\Offtakes",

    SourceFiles = Folder.Files(TargetFolder),
    FilteredFiles = Table.SelectRows(
        SourceFiles,
        each ([Attributes]?[Hidden]? <> true)
            and (not Text.StartsWith([Name], "~$"))
            and (List.Contains({".csv", ".xlsx", ".xls"}, Text.Lower([Extension])))
    ),

    ReadFile = (fileBinary as binary, ext as text) as table =>
        let
            LowerExt = Text.Lower(ext),
            RawTable =
                if LowerExt = ".csv" then
                    Table.PromoteHeaders(
                        Csv.Document(fileBinary, [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
                        [PromoteAllScalars=true]
                    )
                else
                    let
                        Wb = Excel.Workbook(fileBinary, true),
                        FirstSheet = Table.SelectRows(Wb, each [Kind] = "Sheet" or [Kind] = "Table"){0}[Data]
                    in
                        FirstSheet
        in
            RawTable,

    AddedTables = Table.AddColumn(FilteredFiles, "ParsedData", each ReadFile([Content], [Extension])),
    Combined = Table.Combine(AddedTables[ParsedData]),

    SelectedCols = Table.SelectColumns(
        Combined,
        {"Date", "SKU", "Product_Name", "Category", "Channel", "Offtake_Qty", "Revenue_INR"},
        MissingField.UseNull
    ),
    TypedTable = Table.TransformColumnTypes(
        SelectedCols,
        {
            {"Date", type date},
            {"SKU", type text},
            {"Product_Name", type text},
            {"Category", type text},
            {"Channel", type text},
            {"Offtake_Qty", Int64.Type},
            {"Revenue_INR", type number}
        }
    ),
    CleanedRows = Table.SelectRows(TypedTable, each [Date] <> null and [SKU] <> null and Text.Trim([SKU]) <> ""),
    Deduplicated = Table.Distinct(CleanedRows, {"Date", "SKU", "Channel"}),
    Sorted = Table.Sort(Deduplicated, {{"Date", Order.Ascending}, {"SKU", Order.Ascending}})
in
    Sorted
