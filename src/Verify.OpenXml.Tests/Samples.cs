public class Samples
{
    #region VerifyExcel

    [Test]
    public Task VerifyExcel() =>
        VerifyFile("sample.xlsx");

    #endregion

    [Test]
    public Task MultipleSheets() =>
        VerifyFile(ProjectFiles.sample_multiple_sheets_xlsx.Path);

    [Test]
    public Task HiddenRow() =>
        VerifyFile(ProjectFiles.sample_hidden_row_xlsx.Path);

    [Test]
    public Task DontScrub() =>
        VerifyFile(ProjectFiles.sample_xlsx.Path)
            .DontScrubGuids().DontScrubDateTimes();

    #region SpreadsheetDocument

    [Test]
    public async Task VerifySpreadsheetDocument()
    {
        await using var stream = ProjectFiles.sample_xlsx.OpenRead();
        using var reader = SpreadsheetDocument.Open(stream, false);
        await Verify(reader);
    }

    #endregion

    #region VerifyExcelStream

    [Test]
    public Task VerifyExcelStream()
    {
        var stream = new MemoryStream(ProjectFiles.sample_xlsx.ReadAllBytes());
        return Verify(stream, "xlsx");
    }

    #endregion

    #region VerifyWord

    [Test]
    public Task VerifyWord() =>
        VerifyFile("sample.docx");

    #endregion

    #region WordprocessingDocument

    [Test]
    public async Task VerifyWordprocessingDocument()
    {
        await using var stream = ProjectFiles.sample_docx.OpenRead();
        using var reader = WordprocessingDocument.Open(stream, false);
        await Verify(reader);
    }

    #endregion

    #region VerifyWordStream

    [Test]
    public Task VerifyWordStream()
    {
        var stream = new MemoryStream(ProjectFiles.sample_docx.ReadAllBytes());
        return Verify(stream, "docx");
    }

    #endregion

    #region VerifyPowerpoint

    [Test]
    public Task VerifyPowerpoint() =>
        VerifyFile("sample.pptx");

    #endregion

    #region ExcludeExcel

    // Skips the .verified.xlsx (and building it), keeping the info and csv sheets.
    [Test]
    public Task ExcludeExcel() =>
        VerifyFile("sample.xlsx")
            .ExcludeTargets("xlsx");

    #endregion

    #region ExcludeWord

    [Test]
    public Task ExcludeWord() =>
        VerifyFile("sample.docx")
            .ExcludeTargets("docx");

    #endregion

    #region ExcludePowerpoint

    [Test]
    public Task ExcludePowerpoint() =>
        VerifyFile("sample.pptx")
            .ExcludeTargets("pptx");

    #endregion

    #region PresentationDocument

    [Test]
    public async Task VerifyPresentationDocument()
    {
        await using var stream = ProjectFiles.sample_pptx.OpenRead();
        using var reader = PresentationDocument.Open(stream, false);
        await Verify(reader);
    }

    #endregion

    #region VerifyPowerpointStream

    [Test]
    public Task VerifyPowerpointStream()
    {
        var stream = new MemoryStream(ProjectFiles.sample_pptx.ReadAllBytes());
        return Verify(stream, "pptx");
    }

    #endregion

    #region PageTextPerPage

    [Test]
    public Task PageTextPerPage() =>
        VerifyFile("sample.pptx")
            .PageText(PageTextPlacement.PerPage)
            .ExcludeDerivedTargets("png");

    #endregion

    #region ExcludeRenderedPages

    [Test]
    public Task ExcludeRenderedPages() =>
        VerifyFile("sample.docx")
            .ExcludeDerivedTargets("png");

    #endregion
}