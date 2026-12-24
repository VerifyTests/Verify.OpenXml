public static class ModuleInitializer
{
    #region InitializeOutputs

    [ModuleInitializer]
    public static void Initialize()
    {
        VerifyDocumentFormatOpenXml.Initialize();

        // For every test: no text and no rendered pages
        VerifierSettings.PageText(PageTextPlacement.None);
        VerifierSettings.ExcludeDerivedTargets("png");
    }

    #endregion

    [ModuleInitializer]
    public static void InitializeOther() =>
        VerifierSettings.AddExtraSettings(_ => _.OmitTrailingIndentSpace = true);
}
