// Excel counts 1900 as a leap year, so below serial 61 its day is the one after the OADate's.
// Serials were read as OADates, so serial 1 showed as 1899-12-31 where Excel shows 1900-01-01.
public class ExcelLeapYearTests
{
    [Test]
    public Task SerialsBefore1900March()
    {
        using var document = CreateDocument();
        return Verify(document);
    }

    static SpreadsheetDocument CreateDocument()
    {
        var document = SpreadsheetDocument.Create(new MemoryStream(), SpreadsheetDocumentType.Workbook);
        var wbPart = document.AddWorkbookPart();
        wbPart.Workbook = new(new Sheets());

        var stylesPart = wbPart.AddNewPart<WorkbookStylesPart>();
        stylesPart.Stylesheet = new(
            new NumberingFormats(
                new NumberingFormat
                {
                    NumberFormatId = 164,
                    FormatCode = "yyyy-mm-dd"
                })
            {
                Count = 1
            },
            new CellFormats(
                new CellFormat(),
                new CellFormat
                {
                    NumberFormatId = 164,
                    ApplyNumberFormat = true
                })
            {
                Count = 2
            });

        var wsPart = wbPart.AddNewPart<WorksheetPart>();

        // Excel shows these as 1900-01-01, 1900-02-28, 1900-02-29 and 1900-03-01.
        var sheetData = new SheetData(
            new Row(
                new Cell
                {
                    DataType = CellValues.InlineString,
                    InlineString = new(new Text("Date"))
                })
            {
                RowIndex = 1u
            },
            DateRow(2, "1"),
            DateRow(3, "59"),
            DateRow(4, "60"),
            DateRow(5, "61"));

        var dataValidations = new DataValidations(
            new DataValidation(
                new Formula1("1"),
                new Formula2("61"))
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

        wsPart.Worksheet = new(sheetData, dataValidations);

        var sheets = wbPart.Workbook.GetFirstChild<Sheets>()!;
        sheets.Append(
            new Sheet
            {
                Id = wbPart.GetIdOfPart(wsPart),
                SheetId = 1,
                Name = "Sheet1"
            });

        return document;

        static Row DateRow(uint index, string serial) =>
            new(
                new Cell
                {
                    CellReference = $"A{index}",
                    StyleIndex = 1,
                    CellValue = new(serial)
                })
            {
                RowIndex = index
            };
    }
}
