// A workbook with date1904="1" counts from 1904-01-01 as day 0. Its serials were read as 1900
// serials, so every date showed four years and a day early.
//
// Column A is wide enough for yyyy-mm-dd, which Excel's default width is not, so the page renders of
// Tests.Skia and Tests.ImageSharp show the dates rather than filling the cells with #.
public class ExcelDate1904Tests
{
    [Test]
    public Task Serials()
    {
        using var document = CreateDocument();
        return Verify(document);
    }

    static SpreadsheetDocument CreateDocument()
    {
        var document = SpreadsheetDocument.Create(new MemoryStream(), SpreadsheetDocumentType.Workbook);
        var wbPart = document.AddWorkbookPart();
        wbPart.Workbook = new(
            new WorkbookProperties
            {
                Date1904 = true
            },
            new Sheets());

        var stylesPart = wbPart.AddNewPart<WorkbookStylesPart>();
        stylesPart.Stylesheet = new(
            new NumberingFormats(
                new NumberingFormat
                {
                    NumberFormatId = 164,
                    FormatCode = "yyyy-mm-dd"
                },
                new NumberingFormat
                {
                    NumberFormatId = 165,
                    FormatCode = "hh:mm"
                })
            {
                Count = 2
            },
            new CellFormats(
                new CellFormat(),
                new CellFormat
                {
                    NumberFormatId = 164,
                    ApplyNumberFormat = true
                },
                new CellFormat
                {
                    NumberFormatId = 165,
                    ApplyNumberFormat = true
                })
            {
                Count = 3
            });

        var wsPart = wbPart.AddNewPart<WorksheetPart>();

        // Excel shows these as 1904-01-02, 1904-02-29, 1904-03-01, 2024-10-02 and 12:00.
        var sheetData = new SheetData(
            new Row(
                new Cell
                {
                    DataType = CellValues.InlineString,
                    InlineString = new(new Text("Value"))
                })
            {
                RowIndex = 1u
            },
            ValueRow(2, "1", 1),
            ValueRow(3, "59", 1),
            ValueRow(4, "60", 1),
            ValueRow(5, "44105", 1),
            ValueRow(6, "0.5", 2));

        var dataValidations = new DataValidations(
            new DataValidation(
                new Formula1("1"),
                new Formula2("44105"))
            {
                Type = DataValidationValues.Date,
                Operator = DataValidationOperatorValues.Between,
                AllowBlank = true,
                SequenceOfReferences = new()
                {
                    InnerText = "A2:A100"
                }
            })
        {
            Count = 1
        };

        var columns = new Columns(
            new Column
            {
                Min = 1,
                Max = 1,
                Width = 12,
                CustomWidth = true
            });

        wsPart.Worksheet = new(columns, sheetData, dataValidations);

        var sheets = wbPart.Workbook.GetFirstChild<Sheets>()!;
        sheets.Append(
            new Sheet
            {
                Id = wbPart.GetIdOfPart(wsPart),
                SheetId = 1,
                Name = "Sheet1"
            });

        return document;

        static Row ValueRow(uint index, string serial, uint style) =>
            new(
                new Cell
                {
                    CellReference = $"A{index}",
                    StyleIndex = style,
                    CellValue = new(serial)
                })
            {
                RowIndex = index
            };
    }
}
