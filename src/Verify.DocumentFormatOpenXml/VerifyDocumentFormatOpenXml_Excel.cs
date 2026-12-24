using System.Diagnostics.CodeAnalysis;
using NumberingFormat = DocumentFormat.OpenXml.Spreadsheet.NumberingFormat;
using Comment = DocumentFormat.OpenXml.Spreadsheet.Comment;
using CommentList = DocumentFormat.OpenXml.Spreadsheet.CommentList;
using CommentText = DocumentFormat.OpenXml.Spreadsheet.CommentText;

namespace VerifyTests;

public static partial class VerifyDocumentFormatOpenXml
{
    static ConversionResult ConvertExcel(Stream stream, IReadOnlyDictionary<string, object> settings)
    {
        using var document = SpreadsheetDocument.Open(stream, false, new()
        {
            AutoSave = false
        });
        return ConvertExcel(document, settings);
    }

    static ConversionResult ConvertExcel(SpreadsheetDocument document, IReadOnlyDictionary<string, object> settings)
    {
        // Reading the sheets is the expensive part of a workbook with no rendering, so skip it when
        // the verification excludes them, with ExcludeDerivedTargets("csv").
        List<(StringBuilder Csv, string Name)> sheets = [];
        if (!settings.IsDerivedTargetExcluded("csv"))
        {
            sheets = Convert(document, settings).ToList();
        }

        var workbookPart = document.WorkbookPart!;

        // Extract document properties. Creator, LastModifiedBy, Created and Modified are deliberately
        // not surfaced: DeterministicIoPackaging's CorePatcher strips them from docProps/core.xml
        // (they are user/time-specific), so capturing them would make this info disagree with the
        // deterministic xlsx target that Verify re-reads as a second snapshot.
        var packageProperties = document.PackageProperties;
        var workbookProperties = workbookPart.Workbook?.WorkbookProperties;
        var (company, manager) = ReadExtendedProperties(document);

        var sheetInfos = BuildSheetInfos(workbookPart);

        var info = new ExcelInfo
        {
            Sheets = sheetInfos,
            WorksheetCount = workbookPart.Workbook!.Sheets!.Elements<Sheet>().Count(),
            HiddenSheets = HiddenSheets(workbookPart),
            Title = packageProperties.Title,
            Subject = packageProperties.Subject,
            Keywords = packageProperties.Keywords,
            Description = packageProperties.Description,
            Category = packageProperties.Category,
            ContentStatus = packageProperties.ContentStatus,
            Revision = packageProperties.Revision,
            Company = company,
            Manager = manager,
            CustomProperties = ReadCustomProperties(document.CustomFilePropertiesPart),
            Date1904 = workbookProperties?.Date1904?.Value,
            CalculationMode = workbookPart.Workbook?.CalculationProperties?.CalculationMode?.HasValue == true
                ? workbookPart.Workbook.CalculationProperties.CalculationMode.Value.ToString()
                : null,
            Protection = BuildWorkbookProtectionInfo(workbookPart)
        };

        // Names the pages, and says which of them the verification wants. A workbook has pages only
        // once it is rendered: one for each sheet, hidden or not, drawn whole.
        var conversion = new PagedConversion(settings)
        {
            Info = info
        };

        // Building the deterministic xlsx is expensive, so skip it when the xlsx target is excluded.
        // The csv sheets and info are extracted from the document, so they are unaffected.
        var buildDeterministic = !settings.IsTargetExcluded("xlsx");
        var render = RenderingEnabled(conversion);

        using var sourceStream = new MemoryStream();
        if (buildDeterministic ||
            render)
        {
            document.Clone(sourceStream);
            sourceStream.Position = 0;
        }

        // ReSharper disable once TooWideLocalVariableScope
        // ReSharper disable once RedundantAssignment
        Stream? deterministic = null;
        if (buildDeterministic)
        {
            deterministic = DeterministicPackage.Convert(sourceStream);
            conversion.Source(new("xlsx", deterministic));
        }

        // Named for its sheet even when it is the only one, so that a second sheet adds a file rather
        // than renaming the first.
        foreach (var (csv, name) in sheets)
        {
            conversion.AddDerived(new("csv", csv, name));
        }

#if NET10_0_OR_GREATER
        // Rendering needs a package stream. Reuse the deterministic xlsx when built; otherwise render
        // from the raw clone (DeterministicPackage only normalizes zip container metadata, not content,
        // so the rendered pixels are the same either way).
        if (render)
        {
            conversion.AddImages(MorphRenderer.RenderExcel(WithEverySheetVisible(document, deterministic ?? sourceStream)));
        }
#endif

        return conversion.Build();
    }

    internal static List<SheetInfo> BuildSheetInfos(WorkbookPart workbookPart)
    {
        var sheetInfos = new List<SheetInfo>();
        var metadata = ReadSheetMetadata(workbookPart);

        foreach (var sheetElement in workbookPart.Workbook!.Sheets!.Elements<Sheet>())
        {
            var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheetElement.Id!);
            var sheetName = sheetElement.Name!.Value!;
            var columns = GetColumnInfos(worksheetPart, workbookPart);
            metadata.TryGetValue(sheetName, out var sheetMetadata);
            if (columns != null &&
                sheetMetadata is { Columns.Count: > 0 })
            {
                ApplyColumnMetadata(columns, sheetMetadata.Columns);
            }

            var sheetInfo = new SheetInfo
            {
                Name = sheetName,
                Metadata = sheetMetadata is { SheetAttributes.Count: > 0 } ? sheetMetadata.SheetAttributes : null,
                Columns = columns is { Count: > 0 } ? columns : null,
                Protection = BuildSheetProtectionInfo(worksheetPart)
            };
            sheetInfos.Add(sheetInfo);
        }

        return sheetInfos;
    }

    record SheetMetadata(
        IReadOnlyDictionary<string, string> SheetAttributes,
        IReadOnlyDictionary<int, IReadOnlyDictionary<string, string>> Columns);

    static void ApplyColumnMetadata(
        List<ColumnInfo> columns,
        IReadOnlyDictionary<int, IReadOnlyDictionary<string, string>> metadata)
    {
        for (var i = 0; i < columns.Count; i++)
        {
            if (!metadata.TryGetValue(i + 1, out var attrs))
            {
                continue;
            }

            var existing = columns[i];
            columns[i] = new()
            {
                Name = existing.Name,
                Metadata = attrs,
                Width = existing.Width,
                ContainsRichText = existing.ContainsRichText,
                NumberFormat = existing.NumberFormat,
                Locked = existing.Locked,
                RequiredHighlight = existing.RequiredHighlight,
                Validation = existing.Validation,
                Note = existing.Note
            };
        }
    }

    /// <summary>
    /// Reads sheet and column metadata from any custom XML part whose contents include
    /// <c>&lt;sheet name="…" {anyAttr}&gt;&lt;column index="N" {anyAttr}/&gt;&lt;/sheet&gt;</c>
    /// elements (any wrapping element / namespace). All non-<c>name</c> attributes on
    /// <c>&lt;sheet&gt;</c> are surfaced on <see cref="SheetInfo.Metadata"/>; all non-<c>index</c>
    /// attributes on <c>&lt;column&gt;</c> are surfaced on <see cref="ColumnInfo.Metadata"/>.
    /// Producers can attach arbitrary key/value annotations at either level without coordinating
    /// schema changes with Verify.DocumentFormatOpenXml.
    /// </summary>
    static Dictionary<string, SheetMetadata> ReadSheetMetadata(WorkbookPart workbookPart)
    {
        var result = new Dictionary<string, SheetMetadata>();

        foreach (var part in workbookPart.CustomXmlParts)
        {
            using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            XDocument doc;
            try
            {
                doc = XDocument.Load(stream);
            }
            catch
            {
                continue;
            }

            if (doc.Root == null)
            {
                continue;
            }

            // Find any <sheet name="..."> elements anywhere in the document — namespace agnostic.
            foreach (var sheetElement in doc.Descendants().Where(_ => _.Name.LocalName == "sheet"))
            {
                var sheetName = sheetElement.Attribute("name")?.Value;
                if (sheetName == null)
                {
                    continue;
                }

                var sheetAttrs = new Dictionary<string, string>();
                foreach (var attr in sheetElement.Attributes())
                {
                    if (attr.Name.LocalName == "name")
                    {
                        continue;
                    }

                    sheetAttrs[attr.Name.LocalName] = attr.Value;
                }

                var columnMap = new Dictionary<int, IReadOnlyDictionary<string, string>>();
                foreach (var col in sheetElement.Elements().Where(_ => _.Name.LocalName == "column"))
                {
                    var indexAttr = col.Attribute("index")?.Value;
                    if (indexAttr == null ||
                        !int.TryParse(indexAttr, out var index))
                    {
                        continue;
                    }

                    var attrs = new Dictionary<string, string>();
                    foreach (var attr in col.Attributes())
                    {
                        if (attr.Name.LocalName == "index")
                        {
                            continue;
                        }

                        attrs[attr.Name.LocalName] = attr.Value;
                    }

                    if (attrs.Count > 0)
                    {
                        columnMap[index] = attrs;
                    }
                }

                if (sheetAttrs.Count > 0 ||
                    columnMap.Count > 0)
                {
                    result[sheetName] = new(sheetAttrs, columnMap);
                }
            }
        }

        return result;
    }

    // Company/Manager live in the extended (app) properties part, not the core package properties.
    static (string? Company, string? Manager) ReadExtendedProperties(SpreadsheetDocument document)
    {
        var properties = document.ExtendedFilePropertiesPart?.Properties;
        return (properties?.Company?.Text, properties?.Manager?.Text);
    }

    static WorkbookProtectionInfo? BuildWorkbookProtectionInfo(WorkbookPart workbookPart)
    {
        var protection = workbookPart.Workbook?.GetFirstChild<WorkbookProtection>();
        if (protection == null)
        {
            return null;
        }

        return new()
        {
            Password = protection.WorkbookPassword?.Value,
            LockStructure = protection.LockStructure?.Value ?? false,
            LockWindows = protection.LockWindows?.Value ?? false,
            LockRevision = protection.LockRevision?.Value ?? false
        };
    }

    static SheetProtectionInfo? BuildSheetProtectionInfo(WorksheetPart worksheetPart)
    {
        var protection = worksheetPart.Worksheet?.GetFirstChild<SheetProtection>();
        if (protection == null)
        {
            return null;
        }

        return new()
        {
            Password = protection.Password?.Value,
            Sheet = protection.Sheet?.Value ?? false,
            Objects = protection.Objects?.Value ?? false,
            Scenarios = protection.Scenarios?.Value ?? false,
            FormatCells = protection.FormatCells?.Value ?? false,
            FormatColumns = protection.FormatColumns?.Value ?? false,
            FormatRows = protection.FormatRows?.Value ?? false,
            InsertColumns = protection.InsertColumns?.Value ?? false,
            InsertRows = protection.InsertRows?.Value ?? false,
            InsertHyperlinks = protection.InsertHyperlinks?.Value ?? false,
            DeleteColumns = protection.DeleteColumns?.Value ?? false,
            DeleteRows = protection.DeleteRows?.Value ?? false,
            SelectLockedCells = protection.SelectLockedCells?.Value ?? false,
            SelectUnlockedCells = protection.SelectUnlockedCells?.Value ?? false,
            Sort = protection.Sort?.Value ?? false,
            AutoFilter = protection.AutoFilter?.Value ?? false,
            PivotTables = protection.PivotTables?.Value ?? false
        };
    }

    internal static List<ColumnInfo>? GetColumnInfos(WorksheetPart worksheetPart, WorkbookPart workbookPart)
    {
        // Locate the header row, skipping any leading "banner" rows and cell-less rows. A banner is
        // a single merged row of text above the header (e.g. instructions to whoever edits the
        // sheet), emitted as one horizontal merge spanning multiple columns from column A. Treating
        // it as the header would surface the banner text as the lone column and hide the real ones.
        // A cell-less row — e.g. a hidden row emitted as an empty <row/> — is likewise not the
        // header; skipping it also keeps the header row index correct for the rich-text and note
        // lookups below, which are relative to it.
        var bannerRows = FindBannerRows(worksheetPart.Worksheet!);
        var firstRow = worksheetPart.Worksheet!
            .Descendants<Row>()
            .OrderBy(_ => _.RowIndex)
            .FirstOrDefault(_ =>
                (_.RowIndex?.Value is not { } rowIndex || !bannerRows.Contains(rowIndex)) &&
                _.Elements<Cell>().Any());

        if (firstRow == null)
        {
            return null;
        }

        // Build a map of column index to custom width
        var columnWidths = new Dictionary<uint, double>();
        var columnLevelStyles = new Dictionary<uint, uint>();
        var columnsElement = worksheetPart.Worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Columns>();
        if (columnsElement != null)
        {
            foreach (var col in columnsElement.Elements<DocumentFormat.OpenXml.Spreadsheet.Column>())
            {
                for (var i = col.Min!.Value; i <= col.Max!.Value; i++)
                {
                    if (col.CustomWidth?.Value == true &&
                        col.Width?.Value is { } width)
                    {
                        columnWidths[i] = width;
                    }

                    if (col.Style?.Value is { } styleIndex)
                    {
                        columnLevelStyles[i] = styleIndex;
                    }
                }
            }
        }

        var sharedStringItems = workbookPart.SharedStringTablePart?.SharedStringTable?.Elements<SharedStringItem>().ToList();

        var richTextColumns = FindRichTextColumns(worksheetPart, sharedStringItems, firstRow.RowIndex?.Value);
        var validationsByColumn = BuildValidationsByColumn(worksheetPart, IsDate1904(workbookPart));
        var requiredColumns = FindRequiredHighlightColumns(worksheetPart);
        var headerNotes = BuildHeaderNotes(worksheetPart, firstRow.RowIndex?.Value);

        var result = new List<ColumnInfo>();
        uint colIndex = 1;

        foreach (var cell in firstRow.Elements<Cell>())
        {
            var name = GetHeaderCellValue(cell, sharedStringItems);
            double? width = columnWidths.TryGetValue(colIndex, out var w) ? Math.Round(w, 1) : null;

            string? numberFormat = null;
            bool? locked = null;
            if (columnLevelStyles.TryGetValue(colIndex, out var styleIndex))
            {
                (numberFormat, locked) = ReadColumnLevelStyle(workbookPart, styleIndex);
            }

            validationsByColumn.TryGetValue(colIndex, out var validation);
            headerNotes.TryGetValue(colIndex, out var note);

            result.Add(
                new()
                {
                    Name = name,
                    Width = width,
                    ContainsRichText = richTextColumns.Contains(colIndex),
                    NumberFormat = numberFormat,
                    Locked = locked,
                    RequiredHighlight = requiredColumns.Contains(colIndex),
                    Validation = validation,
                    Note = note
                });

            colIndex++;
        }

        return result;
    }

    // Row indices holding a "banner": a single horizontal merge that starts at column A and spans
    // more than one column on one row. Producers (e.g. Excelsior) emit A1:&lt;lastCol&gt;1 for an
    // instruction row above the header, which must be skipped when reading columns.
    static HashSet<uint> FindBannerRows(Worksheet worksheet)
    {
        var result = new HashSet<uint>();
        var mergeCells = worksheet.GetFirstChild<MergeCells>();
        if (mergeCells == null)
        {
            return result;
        }

        foreach (var merge in mergeCells.Elements<MergeCell>())
        {
            var reference = merge.Reference?.Value;
            if (reference == null)
            {
                continue;
            }

            var parts = reference.Split(':');
            if (parts.Length != 2)
            {
                continue;
            }

            var (startColumn, startRow) = ParseCellRef(parts[0]);
            var (endColumn, endRow) = ParseCellRef(parts[1]);
            if (startColumn == 1u &&
                endColumn > startColumn &&
                startRow != null &&
                startRow == endRow)
            {
                result.Add(startRow.Value);
            }
        }

        return result;
    }

    /// <summary>
    /// Reads cell notes (legacy comments) anchored to the header row and keys them by column.
    /// Notes on non-header cells are ignored — the Excel info model is column-oriented, so a
    /// note is surfaced as an annotation of the column it heads.
    /// </summary>
    static Dictionary<uint, string> BuildHeaderNotes(WorksheetPart worksheetPart, uint? headerRowIndex)
    {
        var result = new Dictionary<uint, string>();
        var commentList = worksheetPart
            .GetPartsOfType<WorksheetCommentsPart>()
            .FirstOrDefault()
            ?.Comments
            ?.GetFirstChild<CommentList>();
        if (commentList == null)
        {
            return result;
        }

        foreach (var comment in commentList.Elements<Comment>())
        {
            var reference = comment.Reference?.Value;
            if (reference == null)
            {
                continue;
            }

            var (column, row) = ParseCellRef(reference);
            if (column == null ||
                row != headerRowIndex)
            {
                continue;
            }

            var text = comment.GetFirstChild<CommentText>()?.InnerText;
            if (HasText(text))
            {
                result[column.Value] = text;
            }
        }

        return result;
    }

    // string.IsNullOrEmpty on net472/net48 lacks the [NotNullWhen(false)] annotation, so a
    // direct null-check there does not flow `text` to non-null. This thin wrapper carries the
    // annotation (the attribute itself is supplied by Polyfill on those frameworks).
    static bool HasText([NotNullWhen(true)] string? value) =>
        !string.IsNullOrEmpty(value);

    static (string? NumberFormat, bool? Locked) ReadColumnLevelStyle(WorkbookPart workbookPart, uint styleIndex)
    {
        var stylesPart = workbookPart.WorkbookStylesPart;
        var cellFormats = stylesPart?.Stylesheet?.CellFormats;
        if (cellFormats == null)
        {
            return (null, null);
        }

        var cellFormat = cellFormats.Elements<CellFormat>().ElementAtOrDefault((int)styleIndex);
        if (cellFormat == null)
        {
            return (null, null);
        }

        string? numberFormat = null;
        if (cellFormat.NumberFormatId?.Value is { } nfId && nfId != 0)
        {
            numberFormat = ResolveNumberFormat(stylesPart!, nfId);
        }

        bool? locked = null;
        var protection = cellFormat.GetFirstChild<Protection>();
        if (protection?.Locked?.Value is { } lockedValue)
        {
            locked = lockedValue;
        }

        return (numberFormat, locked);
    }

    static string? ResolveNumberFormat(WorkbookStylesPart stylesPart, uint numberFormatId)
    {
        // Excelsior emits all formats as custom (id >= 164); built-ins are not stored.
        var numberingFormats = stylesPart.Stylesheet?.NumberingFormats;
        if (numberingFormats != null)
        {
            foreach (var format in numberingFormats.Elements<NumberingFormat>())
            {
                if (format.NumberFormatId?.Value == numberFormatId)
                {
                    return format.FormatCode?.Value;
                }
            }
        }

        return BuiltInNumberFormat(numberFormatId);
    }

    static string? BuiltInNumberFormat(uint id) =>
        id switch
        {
            14 => "m/d/yyyy",
            15 => "d-mmm-yy",
            16 => "d-mmm",
            17 => "mmm-yy",
            18 => "h:mm AM/PM",
            19 => "h:mm:ss AM/PM",
            20 => "h:mm",
            21 => "h:mm:ss",
            22 => "m/d/yyyy h:mm",
            _ => null
        };

    static Dictionary<uint, ColumnValidationInfo> BuildValidationsByColumn(WorksheetPart worksheetPart, bool date1904)
    {
        var result = new Dictionary<uint, ColumnValidationInfo>();
        var dataValidations = worksheetPart.Worksheet?.GetFirstChild<DataValidations>();
        if (dataValidations == null)
        {
            return result;
        }

        foreach (var validation in dataValidations.Elements<DataValidation>())
        {
            var sqref = validation.SequenceOfReferences?.InnerText;
            if (sqref == null)
            {
                continue;
            }

            var (firstColumn, lastColumn, range) = ParseSqref(sqref);
            if (firstColumn == null ||
                lastColumn == null)
            {
                continue;
            }

            var info = BuildValidationInfo(validation, range, date1904);
            for (var column = firstColumn.Value; column <= lastColumn.Value; column++)
            {
                result[column] = info;
            }
        }

        return result;
    }

    static ColumnValidationInfo BuildValidationInfo(DataValidation validation, string? range, bool date1904)
    {
        var type = validation.Type?.InnerText;
        var op = validation.Operator?.InnerText;
        IReadOnlyList<string>? allowedValues = null;
        string? min = null;
        string? max = null;

        var f1 = validation.Formula1?.Text;
        var f2 = validation.Formula2?.Text;

        if (validation.Type?.Value == DataValidationValues.List && f1 != null)
        {
            allowedValues = ParseListFormula(f1);
        }
        else if (validation.Type?.Value == DataValidationValues.Date)
        {
            min = ParseDateFormula(f1, date1904);
            max = ParseDateFormula(f2, date1904);
        }
        else
        {
            min = f1;
            max = f2;
        }

        return new()
        {
            Type = type,
            Operator = op,
            AllowedValues = allowedValues,
            Min = min,
            Max = max,
            AllowBlank = validation.AllowBlank?.Value ?? false,
            ShowInputMessage = validation.ShowInputMessage?.Value ?? false,
            InputTitle = validation.PromptTitle?.Value,
            InputMessage = validation.Prompt?.Value,
            ShowErrorMessage = validation.ShowErrorMessage?.Value ?? false,
            ErrorStyle = validation.ErrorStyle?.InnerText,
            ErrorTitle = validation.ErrorTitle?.Value,
            ErrorMessage = validation.Error?.Value,
            Range = range
        };
    }

    static IReadOnlyList<string> ParseListFormula(string formula)
    {
        // Excel embeds list values as a single quoted, comma-separated string: "A,B,C"
        var trimmed = formula.Trim();
        if (trimmed is ['"', _, ..] &&
            trimmed[^1] == '"')
        {
            trimmed = trimmed.Substring(1, trimmed.Length - 2);
        }

        return trimmed.Split(',');
    }

    static string? ParseDateFormula(string? formula, bool date1904)
    {
        if (formula == null)
        {
            return null;
        }

        if (double.TryParse(formula, NumberStyles.Float, CultureInfo.InvariantCulture, out var oa))
        {
            return FromExcelSerial(oa, date1904).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }

        return formula;
    }

    // A t="d" cell holds an ISO 8601 date, time or both (2020-10-01T06:30:00), not a serial, so
    // the date system does not apply to it. One holding only a time is given 1899-12-30, the date a
    // serial below 1 reads as, so a time reads the same whichever way its cell stores it. A number,
    // which is not valid in such a cell but which some writers put there, is read as a serial.
    static bool TryParseDateCell(string value, bool date1904, out DateTime date)
    {
        if (DateTime.TryParse(
                value,
                CultureInfo.InvariantCulture,
                DateTimeStyles.RoundtripKind | DateTimeStyles.NoCurrentDateDefault,
                out date))
        {
            if (date.Date == DateTime.MinValue)
            {
                date = DateTime.FromOADate(0).Add(date.TimeOfDay);
            }

            return true;
        }

        if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var serial))
        {
            date = FromExcelSerial(serial, date1904);
            return true;
        }

        return false;
    }

    static bool IsDate1904(WorkbookPart workbookPart) =>
        workbookPart.Workbook?.WorkbookProperties?.Date1904?.Value == true;

    // The OADate of 1904-01-01, day 0 of the 1904 date system.
    const int date1904Offset = 1462;

    // A workbook uses one of two date systems, and its serials mean nothing without knowing which.
    //
    // The 1904 system (workbookPr date1904="1", the default of early Excel for the Mac) counts from
    // 1904-01-01 as day 0 and has no leap-year bug, so a serial is the OADate less 1462.
    //
    // The 1900 system counts 1900 as a leap year, a bug kept from Lotus 1-2-3, so its serial 60 is
    // 1900-02-29, a day that never happened. The OLE Automation dates of DateTime.FromOADate start
    // a day earlier (day 0 is 1899-12-30) to make up for it, so the two agree from serial 61
    // (1900-03-01) on. Below that, Excel's day is the one after the OADate's: serial 1 is
    // 1900-01-01 where FromOADate(1) is 1899-12-31. Serial 60 has no DateTime and reads as
    // 1900-02-28.
    //
    // In either system, serials below 1, which hold a time with no date, are left alone, so a time
    // reads the same whichever system its workbook uses.
    static DateTime FromExcelSerial(double serial, bool date1904)
    {
        if (date1904 &&
            serial >= 1)
        {
            return DateTime.FromOADate(serial + date1904Offset);
        }

        if (serial is >= 1 and < 60)
        {
            return DateTime.FromOADate(serial + 1);
        }

        return DateTime.FromOADate(serial);
    }

    static (uint? First, uint? Last, string? Range) ParseSqref(string sqref)
    {
        // sqref can contain multiple regions separated by spaces.
        // For attribution we use the union of column ranges and the row range from the first region.
        uint? first = null;
        uint? last = null;
        string? rowRange = null;

        foreach (var region in sqref.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            var parts = region.Split(':');
            var (firstCol, firstRow) = ParseCellRef(parts[0]);
            var lastCol = firstCol;
            var lastRow = firstRow;
            if (parts.Length > 1)
            {
                (lastCol, lastRow) = ParseCellRef(parts[1]);
            }

            if (firstCol == null || lastCol == null)
            {
                continue;
            }

            first = first == null ? firstCol : Math.Min(first.Value, firstCol.Value);
            last = last == null ? lastCol : Math.Max(last.Value, lastCol.Value);
            if (rowRange == null && firstRow != null && lastRow != null)
            {
                rowRange = firstRow == lastRow ? firstRow.ToString() : $"{firstRow}-{lastRow}";
            }
        }

        return (first, last, rowRange);
    }

    static (uint? Column, uint? Row) ParseCellRef(string reference)
    {
        uint column = 0;
        var i = 0;
        while (i < reference.Length)
        {
            var c = reference[i];
            if (c is >= 'A' and <= 'Z')
            {
                column = column * 26 + (uint)(c - 'A' + 1);
                i++;
            }
            else if (c is >= 'a' and <= 'z')
            {
                column = column * 26 + (uint)(c - 'a' + 1);
                i++;
            }
            else
            {
                break;
            }
        }

        if (column == 0)
        {
            return (null, null);
        }

        if (i >= reference.Length)
        {
            return (column, null);
        }

        if (uint.TryParse(reference.AsSpan(i), out var row))
        {
            return (column, row);
        }

        return (column, null);
    }

    static HashSet<uint> FindRequiredHighlightColumns(WorksheetPart worksheetPart)
    {
        var result = new HashSet<uint>();
        if (worksheetPart.Worksheet == null)
        {
            return result;
        }

        foreach (var cf in worksheetPart.Worksheet.Elements<ConditionalFormatting>())
        {
            var hasBlankRule = cf.Elements<ConditionalFormattingRule>()
                .Any(_ => _.Type?.Value == ConditionalFormatValues.ContainsBlanks);
            if (!hasBlankRule)
            {
                continue;
            }

            var sqref = cf.SequenceOfReferences?.InnerText;
            if (sqref == null)
            {
                continue;
            }

            var (first, last, _) = ParseSqref(sqref);
            if (first == null || last == null)
            {
                continue;
            }

            for (var col = first.Value; col <= last.Value; col++)
            {
                result.Add(col);
            }
        }

        return result;
    }

    static HashSet<uint> FindRichTextColumns(WorksheetPart worksheetPart, List<SharedStringItem>? sharedStringItems, uint? headerRowIndex)
    {
        var richTextColumns = new HashSet<uint>();
        foreach (var row in worksheetPart.Worksheet!.Descendants<Row>())
        {
            if (row.RowIndex?.Value <= headerRowIndex)
            {
                // Skip the header row and anything above it (e.g. a banner row); rich text there is
                // not a property of the data column below.
                continue;
            }

            foreach (var cell in row.Elements<Cell>())
            {
                var colIndex = GetColumnIndex(cell);
                if (colIndex == null ||
                    richTextColumns.Contains(colIndex.Value))
                {
                    continue;
                }

                if (IsRichText(cell, sharedStringItems))
                {
                    richTextColumns.Add(colIndex.Value);
                }
            }
        }

        return richTextColumns;
    }

    static bool IsRichText(Cell cell, List<SharedStringItem>? sharedStringItems)
    {
        if (cell.DataType?.Value == CellValues.SharedString &&
            sharedStringItems != null &&
            int.TryParse(cell.InnerText, out var ssid) &&
            ssid >= 0 &&
            ssid < sharedStringItems.Count)
        {
            return sharedStringItems[ssid].Elements<DocumentFormat.OpenXml.Spreadsheet.Run>().Any();
        }

        if (cell.DataType?.Value == CellValues.InlineString &&
            cell.InlineString != null)
        {
            return cell.InlineString.Elements<DocumentFormat.OpenXml.Spreadsheet.Run>().Any();
        }

        return false;
    }

    static uint? GetColumnIndex(Cell cell)
    {
        var reference = cell.CellReference?.Value;
        if (reference == null)
        {
            return null;
        }

        uint index = 0;
        foreach (var c in reference)
        {
            if (c is >= 'A' and <= 'Z')
            {
                index = index * 26 + (uint)(c - 'A' + 1);
            }
            else if (c is >= 'a' and <= 'z')
            {
                index = index * 26 + (uint)(c - 'a' + 1);
            }
            else
            {
                break;
            }
        }

        return index == 0 ? null : index;
    }

    internal static string GetHeaderCellValue(Cell cell, List<SharedStringItem>? sharedStringItems)
    {
        var value = cell.InnerText;

        if (cell.DataType?.Value == CellValues.SharedString &&
            sharedStringItems != null &&
            int.TryParse(value, out var ssid))
        {
            return sharedStringItems.ElementAt(ssid).InnerText;
        }

        if (cell.DataType?.Value == CellValues.InlineString &&
            cell.InlineString != null)
        {
            return cell.InlineString.InnerText;
        }

        return value;
    }

    // A page is a sheet, numbered in tab order, hidden or not, which is how they are drawn. So the
    // sheet of a page PagesToInclude leaves out is not read, and its csv goes with its image,
    // whether or not there is a renderer to draw one.
    static IEnumerable<(StringBuilder Csv, string Name)> Convert(SpreadsheetDocument document, IReadOnlyDictionary<string, object> settings)
    {
        var workbookPart = document.WorkbookPart!;
        var counter = Counter.Current;
        var date1904 = IsDate1904(workbookPart);
        var page = 0;

        foreach (var sheet in workbookPart.Workbook!.Sheets!.Elements<Sheet>())
        {
            page++;
            if (!settings.IsPageIncluded(page))
            {
                continue;
            }

            var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!);

            var sharedStringItems = workbookPart.SharedStringTablePart?.SharedStringTable?.Elements<SharedStringItem>().ToList();
            var builder = new StringBuilder();

            foreach (var row in worksheetPart.Worksheet!
                         .Descendants<Row>()
                         .OrderBy(_ => _.RowIndex))
            {
                foreach (var cell in row.Elements<Cell>())
                {
                    var cellValue = GetCellValue(cell, workbookPart, sharedStringItems, counter, date1904);
                    builder.Append(EscapeCsvValue(cellValue));

                    // Add formula if present
                    if (cell.CellFormula != null &&
                        !string.IsNullOrEmpty(cell.CellFormula.Text))
                    {
                        builder.Append(" (");
                        builder.Append(EscapeCsvValue(cell.CellFormula.Text));
                        builder.Append(')');
                    }

                    builder.Append(',');
                }

                // A row with no cells (e.g. a hidden row emitted as an empty <row/>) leaves the
                // builder untouched; guard against trimming a comma that was never appended.
                if (builder.Length > 0)
                {
                    builder.Length -= 1;
                    builder.AppendLine();
                }
            }

            yield return (builder, sheet.Name!.Value!);
        }
    }

    // Hidden so that Excel can unhide it, or so that only code can
    static bool IsHidden(Sheet sheet)
    {
        var state = sheet.State?.Value;
        return state == SheetStateValues.Hidden ||
               state == SheetStateValues.VeryHidden;
    }

    static List<string>? HiddenSheets(WorkbookPart workbookPart)
    {
        var hidden = workbookPart.Workbook!.Sheets!.Elements<Sheet>()
            .Where(IsHidden)
            .Select(_ => _.Name!.Value!)
            .ToList();
        if (hidden.Count == 0)
        {
            return null;
        }

        return hidden;
    }

#if NET10_0_OR_GREATER
    // The renderer draws a workbook as it prints, and a hidden sheet is not printed. Every sheet is
    // a page here, so a workbook with a hidden one is drawn from a copy in which none is. The copy
    // is only for drawing: the workbook that is verified is as it was.
    static Stream WithEverySheetVisible(SpreadsheetDocument document, Stream package)
    {
        var sheets = document.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>();
        if (!sheets.Any(IsHidden))
        {
            return package;
        }

        package.Position = 0;
        var copy = new MemoryStream();
        package.CopyTo(copy);
        package.Position = 0;

        using var workbook = SpreadsheetDocument.Open(copy, true);
        foreach (var sheet in workbook.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>())
        {
            sheet.State = null;
        }

        return copy;
    }
#endif

    static string GetCellValue(Cell cell, WorkbookPart workbookPart, List<SharedStringItem>? sharedStringItems, Counter counter, bool date1904)
    {
        var value = cell.InnerText;

        if (cell.DataType != null)
        {
            if (cell.DataType.Value == CellValues.SharedString)
            {
                // Handle shared strings
                if (sharedStringItems != null &&
                    int.TryParse(value, out var ssid))
                {
                    var text = sharedStringItems.ElementAt(ssid).InnerText;
                    if (counter.TryConvert(text, out var result))
                    {
                        return result;
                    }

                    return text;
                }
            }
            else if (cell.DataType.Value == CellValues.Boolean)
            {
                // Excel's spec for t="b" cells uses "1"/"0", but the OpenXml SDK's
                // CellValue(bool) ctor writes "true"/"false" via XmlConvert.ToString.
                // Both forms appear in real-world spreadsheets.
                return value is "1" or "true" or "True" or "TRUE" ? "true" : "false";
            }
            else if (cell.DataType.Value == CellValues.Date)
            {
                if (TryParseDateCell(value, date1904, out var date))
                {
                    var dateString = DateFormatter.Convert(date);
                    if (counter.TryConvert(dateString, out var result))
                    {
                        return result;
                    }

                    return dateString;
                }
            }
        }
        else if (!string.IsNullOrEmpty(value))
        {
            // Check if this is a date based on number format
            if (double.TryParse(value, out var numericValue))
            {
                if (IsCellDateFormatted(cell, workbookPart))
                {
                    try
                    {
                        var date = FromExcelSerial(numericValue, date1904);
                        var dateString = DateFormatter.Convert(date);
                        if (counter.TryConvert(dateString, out var result))
                        {
                            return result;
                        }

                        return dateString;
                    }
                    catch (ArgumentException)
                    {
                        // If conversion fails, return the original numeric value
                        return value;
                    }
                }
            }
        }

        // Try to scrub GUIDs and other text values
        if (counter.TryConvert(value, out var scrubbedValue))
        {
            return scrubbedValue;
        }

        return value;
    }

    internal static bool IsCellDateFormatted(Cell cell, WorkbookPart workbookPart)
    {
        if (cell.StyleIndex == null)
        {
            return false;
        }

        var stylesPart = workbookPart.WorkbookStylesPart;
        if (stylesPart?.Stylesheet?.CellFormats == null)
        {
            return false;
        }

        var cellFormats = stylesPart.Stylesheet.CellFormats;
        var cellFormat = cellFormats
            .Elements<CellFormat>()
            .ElementAtOrDefault((int)cell.StyleIndex.Value);

        if (cellFormat?.NumberFormatId == null)
        {
            return false;
        }

        var numberFormatId = cellFormat.NumberFormatId.Value;

        // Built-in date formats (14-22, 176-180, 181-183)
        if (numberFormatId is
            >= 14 and <= 22 or
            >= 176 and <= 180 or
            >= 181 and <= 183)
        {
            return true;
        }

        // Check custom number formats
        var numberingFormats = stylesPart.Stylesheet.NumberingFormats;
        if (numberingFormats != null)
        {
            NumberingFormat? numberFormat = null;
            foreach (var format in numberingFormats.Elements<NumberingFormat>())
            {
                if (format.NumberFormatId != null &&
                    format.NumberFormatId == numberFormatId)
                {
                    numberFormat = format;
                    break;
                }
            }

            if (numberFormat?.FormatCode != null)
            {
                var formatCode = numberFormat.FormatCode.Value!.ToLower();
                // Look for common date format indicators
                return formatCode.Contains("yyyy") ||
                       formatCode.Contains("mm") ||
                       formatCode.Contains("dd") ||
                       formatCode.Contains('h') ||
                       formatCode.Contains("m/d") ||
                       formatCode.Contains("d/m");
            }
        }

        return false;
    }

    internal static string EscapeCsvValue(string value)
    {
        // Escape CSV special characters
        if (value.Contains(',') ||
            value.Contains('"') ||
            value.Contains('\n') ||
            value.Contains('\r'))
        {
            // Escape quotes by doubling them
            value = value.Replace("\"", "\"\"");
            // Wrap in quotes
            value = "\"" + value + "\"";
        }

        return value;
    }
}
