class ExcelInfo
{
    public required IReadOnlyList<SheetInfo> Sheets { get; init; }
    public required int WorksheetCount { get; init; }

    /// <summary>
    /// The names of the sheets that are hidden, whether Excel can unhide them or only code can.
    /// Null, so left out, for a workbook with none. A hidden sheet is verified as any other, so
    /// this is what says it is hidden.
    /// </summary>
    public IReadOnlyList<string>? HiddenSheets { get; init; }

    public string? Title { get; init; }
    public string? Subject { get; init; }
    public string? Keywords { get; init; }
    public string? Description { get; init; }
    public string? Category { get; init; }
    public string? ContentStatus { get; init; }
    public string? Revision { get; init; }
    public string? Company { get; init; }
    public string? Manager { get; init; }
    public Dictionary<string, object?>? CustomProperties { get; init; }
    public bool? Date1904 { get; init; }
    public string? CalculationMode { get; init; }
    public WorkbookProtectionInfo? Protection { get; init; }
}

class SheetInfo
{
    public required string Name { get; init; }

    /// <summary>
    /// Attributes (other than <c>name</c>) found on the matching <c>&lt;sheet&gt;</c> element in a
    /// workbook custom XML part. Mirrors <see cref="ColumnInfo.Metadata"/> at the sheet level so
    /// producers can attach per-sheet annotations (e.g. <c>bannerRows="1"</c>) and have them
    /// surface in the snapshot without coordinating schema changes with Verify.DocumentFormatOpenXml.
    /// </summary>
    public IReadOnlyDictionary<string, string>? Metadata { get; init; }
    public IReadOnlyList<ColumnInfo>? Columns { get; init; }
    public SheetProtectionInfo? Protection { get; init; }
}

class ColumnInfo
{
    public required string Name { get; init; }
    public IReadOnlyDictionary<string, string>? Metadata { get; init; }
    public double? Width { get; init; }
    public bool ContainsRichText { get; init; }
    public string? NumberFormat { get; init; }
    public bool? Locked { get; init; }
    public bool RequiredHighlight { get; init; }
    public ColumnValidationInfo? Validation { get; init; }
    public string? Note { get; init; }
}

class ColumnValidationInfo
{
    public string? Type { get; init; }
    public string? Operator { get; init; }
    public IReadOnlyList<string>? AllowedValues { get; init; }
    public string? Min { get; init; }
    public string? Max { get; init; }
    public bool AllowBlank { get; init; }
    public bool ShowInputMessage { get; init; }
    public string? InputTitle { get; init; }
    public string? InputMessage { get; init; }
    public bool ShowErrorMessage { get; init; }
    public string? ErrorStyle { get; init; }
    public string? ErrorTitle { get; init; }
    public string? ErrorMessage { get; init; }
    public string? Range { get; init; }
}

class WorkbookProtectionInfo
{
    public string? Password { get; init; }
    public bool LockStructure { get; init; }
    public bool LockWindows { get; init; }
    public bool LockRevision { get; init; }
}

class SheetProtectionInfo
{
    public string? Password { get; init; }
    public bool Sheet { get; init; }
    public bool Objects { get; init; }
    public bool Scenarios { get; init; }
    public bool FormatCells { get; init; }
    public bool FormatColumns { get; init; }
    public bool FormatRows { get; init; }
    public bool InsertColumns { get; init; }
    public bool InsertRows { get; init; }
    public bool InsertHyperlinks { get; init; }
    public bool DeleteColumns { get; init; }
    public bool DeleteRows { get; init; }
    public bool SelectLockedCells { get; init; }
    public bool SelectUnlockedCells { get; init; }
    public bool Sort { get; init; }
    public bool AutoFilter { get; init; }
    public bool PivotTables { get; init; }
}
