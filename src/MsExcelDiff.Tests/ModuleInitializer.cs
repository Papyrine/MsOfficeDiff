public static class ModuleInitializer
{
    [ModuleInitializer]
    public static void InitializeOther()
    {
        VerifierSettings.AddExtraSettings(_ => _.OmitTrailingIndentSpace = true);
        VerifierSettings.InitializePlugins();
        VerifierSettings.ScrubLinesContaining("MsExcelDiff.Tests v");
    }
}
