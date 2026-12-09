using System.Xml.Linq;
using Microsoft.Win32;
using Xunit;

namespace OpenMathTool.WordAddin.Tests;

public sealed class CoreEquationConverterTests
{
    private const string SampleOmmlFraction =
        "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\">" +
        "<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>" +
        "</m:oMath>";

    [Fact]
    public void ConvertOmmlToSvg_And_ConvertSvgToOmml_RoundTrips()
    {
        var converter = new CoreEquationConverter();

        string svg = converter.ConvertOmmlToSvg(SampleOmmlFraction);
        Assert.True(FlatOpcPackageHelper.IsEmbeddedMathTypeSvg(svg));

        string roundTrippedOmml = converter.ConvertSvgToOmml(svg);
        Assert.Contains("oMath", roundTrippedOmml);
        Assert.Contains("<m:f>", roundTrippedOmml);
    }

    [Fact]
    public void ConvertOmmlToMtefBytes_And_ConvertMtefBytesToOmml_RoundTrips()
    {
        var converter = new CoreEquationConverter();

        byte[] mtefBytes = converter.ConvertOmmlToMtefBytes(SampleOmmlFraction);
        Assert.True(mtefBytes.Length > 28);
        Assert.Equal(28, mtefBytes[0]); // EQNOLEFILEHDR cbHdr == 28

        string roundTrippedOmml = converter.ConvertMtefBytesToOmml(mtefBytes);
        Assert.Contains("oMath", roundTrippedOmml);
        Assert.Contains("<m:f>", roundTrippedOmml);
    }

    [Fact]
    public void Connect_GetCustomUI_ReturnsValidRibbonXml()
    {
        var connect = new Connect();
        string xml = connect.GetCustomUI("Microsoft.Word.Document");

        Assert.False(string.IsNullOrWhiteSpace(xml));
        var doc = XDocument.Parse(xml);
        Assert.DoesNotContain("imageMso", xml);
        Assert.Contains("GetRibbonImage", xml);
        Assert.Contains("OnInsertInline", xml);
        Assert.Contains("OnInsertDisplay", xml);
        Assert.Contains("OnInsertRightNumbered", xml);
        Assert.Contains("OnEditSelected", xml);
        Assert.Contains("OnScanAndConvert", xml);
        Assert.Contains("OnConvertOmmlToMathTypeSelection", xml);
        Assert.Contains("OnConvertOmmlToMathTypeDocument", xml);
        Assert.Contains("OnConvertMathTypeToOmmlSelection", xml);
        Assert.Contains("OnConvertMathTypeToOmmlDocument", xml);
        Assert.Contains("OnToggleTex", xml);
        Assert.Contains("chkPreferOpenMathToolOnDoubleClick", xml);
        Assert.Contains("GetPreferOpenMathTool", xml);
        Assert.Contains("OnTogglePreferOpenMathTool", xml);
        Assert.Contains("label=\"Open Math Tool\"", xml);
        Assert.NotNull(doc.Root);
    }

    [Fact]
    public void DoubleClickPreferenceStore_DefaultsFalse_AndPersistsToggle()
    {
        string testKey = $@"Software\OpenMathTool_Test_{Guid.NewGuid():N}";
        try
        {
            Assert.False(DoubleClickPreferenceStore.GetPreferOpenMathTool(testKey));

            DoubleClickPreferenceStore.SetPreferOpenMathTool(true, testKey);
            Assert.True(DoubleClickPreferenceStore.GetPreferOpenMathTool(testKey));

            DoubleClickPreferenceStore.SetPreferOpenMathTool(false, testKey);
            Assert.False(DoubleClickPreferenceStore.GetPreferOpenMathTool(testKey));
        }
        finally
        {
            Registry.CurrentUser.DeleteSubKeyTree(testKey, throwOnMissingSubKey: false);
        }
    }
}
