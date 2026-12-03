using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin;

[TestClass]
public sealed class PortableOutputConsumerTests
{
    [DataTestMethod]
    [DataRow("anova.oneway")]
    [DataRow("nonparametric.kruskal-wallis")]
    public void ActualPresentationServiceMapsDecodedExistingHandlerOutput(string id)
    {
        var groups = new GroupedNumericData(new[] { "A 雪", "B", "A 雪" }, new[] { new double[] { 1, 2, 4, 5 }, new double[] { 3, 4, 5, 7 }, new double[] { 6, 7, 8, 10 } });
        var result = SharedAnalysisApplicationService.RunDocument(id, groups);
        var original = OutputDocument.FromAnalysis(result);
        var decoded = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(original));
        var target = new SpreadsheetOutputTarget { Destination = SpreadsheetOutputDestination.CurrentWorksheet, StartRow = 6, StartColumn = 3 };
        var settings = PreferenceSnapshot.Defaults();
        var before = OutputPlanPresentation.Prepare(original, target, .05, settings);
        var after = OutputPlanPresentation.Prepare(decoded, target, .05, settings);
        var options = new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase };
        Assert.AreEqual(JsonSerializer.Serialize(before, options), JsonSerializer.Serialize(after, options));
        Assert.AreEqual(original.Artifacts.Count, decoded.Artifacts.Count);
        Assert.IsTrue(after.Tables.Count > 0);
        // This service prepares data only. No Office host, command activation,
        // consent, workbook mutation or browser/runtime launch occurs.
    }
}
