// A t="d" cell holds an ISO 8601 date, time or both, not a serial. It was read as a serial, which
// failed, so the raw text went into the csv. The workbook uses the 1904 date system to show that
// the system, which applies only to serials, leaves these cells alone.
//
// Morph draws the raw text of a t="d" cell, so the page renders of Tests.Skia and Tests.ImageSharp
// show the ISO strings until Morph reads these cells as dates.
public class ExcelDateTypedCellTests
{
    [Test]
    public Task IsoValues()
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

        var wsPart = wbPart.AddNewPart<WorksheetPart>();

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
            DateRow(2, "2020-10-01T06:30:00"),
            DateRow(3, "2020-10-01"),
            DateRow(4, "06:30:00"),
            DateRow(5, "1850-03-02"));

        wsPart.Worksheet = new(sheetData);

        var sheets = wbPart.Workbook.GetFirstChild<Sheets>()!;
        sheets.Append(
            new Sheet
            {
                Id = wbPart.GetIdOfPart(wsPart),
                SheetId = 1,
                Name = "Sheet1"
            });

        return document;

        static Row DateRow(uint index, string value) =>
            new(
                new Cell
                {
                    CellReference = $"A{index}",
                    DataType = CellValues.Date,
                    CellValue = new(value)
                })
            {
                RowIndex = index
            };
    }
}
