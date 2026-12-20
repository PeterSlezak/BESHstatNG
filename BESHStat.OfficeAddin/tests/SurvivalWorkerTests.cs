using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class SurvivalWorkerTests
{
    [DataTestMethod]
    [DataRow(AnalysisIds.KaplanMeier, SurvivalAnalysisMode.KaplanMeier)]
    [DataRow(AnalysisIds.SurvivalLogRank, SurvivalAnalysisMode.LogRank)]
    public void RawAndPreparedPacketsProduceTheSameImmutableOutput(string id, SurvivalAnalysisMode mode)
    {
        var source = HandData();
        var stratified = mode == SurvivalAnalysisMode.LogRank;
        var options = new SurvivalAnalysisOptions(mode, new(0, 1, 2, stratified ? 3 : -1),
            SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip, new());
        var documents = new List<string>();
        foreach (var shape in new[] { 1, 2 })
        {
            var request = SurvivalWorkerContract.Decode(SurvivalWorkerContract.Capture(id, source, options, shape));
            int entries = 0;
            var result = SurvivalWorkerContract.Compute(request, () => entries++);
            Assert.AreEqual(1, entries);
            Assert.IsFalse(result.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a => a.Severity == OutputDiagnosticSeverity.Fault));
            var wire = PortableOutputCodec.WriteDocument(result);
            var decoded = PortableOutputCodec.ReadDocument(wire);
            var plot = decoded.Artifacts.OfType<OutputPlotArtifact>().Single().Data.KaplanMeier;
            Assert.AreEqual(stratified, plot.Stratified);
            Assert.AreEqual(.5, plot.Geometry.Single(s => s.Group == "A" && s.Role == BESHStatNG.Core.KaplanMeierSeriesRole.Survival).Probabilities[^1]);
            var test = decoded.Artifacts.OfType<OutputTableArtifact>()
                .Single(table => Equals(table.Model.Values[0, 0], stratified ? "Stratified log-rank test" : "Log-rank test")).Model;
            Assert.AreEqual(stratified ? 0d : 10d / 101, (double)test.Values[3, 1], 1e-12);
            Assert.AreEqual(stratified ? 1d : .753021042177324d, (double)test.Values[5, 1], 1e-12);
            documents.Add(wire);
        }
        Assert.AreEqual(documents[0], documents[1]);
    }

    [TestMethod]
    public void InvalidStatusAndRequestShapeCannotEnterTheFit()
    {
        var source = HandData();
        source.Rows[2][1] = SpreadsheetCellValue.NumberCell(.5);
        var options = SurvivalAnalysisOptions.Defaults(SurvivalAnalysisMode.KaplanMeier);
        var wire = SurvivalWorkerContract.Capture(AnalysisIds.KaplanMeier, source, options);
        var request = SurvivalWorkerContract.Decode(wire);
        var output = SurvivalWorkerContract.Compute(request, () => Assert.Fail("Invalid data entered the fit."));
        Assert.AreEqual("survival.status", output.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Code);
        var packet = JsonNode.Parse(wire)!.AsObject();
        packet["Shape"] = 3;
        Assert.ThrowsException<JsonException>(() => SurvivalWorkerContract.Decode(packet.ToJsonString()));
        Assert.ThrowsException<JsonException>(() => SurvivalWorkerContract.Capture(AnalysisIds.SurvivalLogRank, source, options));
    }

    private static SpreadsheetRangeData HandData()
    {
        var source = new SpreadsheetRangeData { WorksheetName = "Input", WorksheetId = "id",
            Address = "D8:G16", StartRow = 8, StartColumn = 4, RowCount = 9, ColumnCount = 4 };
        source.Rows.Add(new[] { "Time", "Status", "Group", "Stratum" }.Select(SpreadsheetCellValue.TextCell).ToList());
        foreach (var (time, status, group, stratum) in new (int, int, string, string)[]
        {
            (1, 1, "A", "S1"), (2, 1, "A", "S2"), (2, 0, "A", "S1"), (4, 0, "A", "S2"),
            (1, 0, "B", "S2"), (2, 1, "B", "S1"), (3, 1, "B", "S2"), (4, 1, "B", "S1")
        })
            source.Rows.Add([SpreadsheetCellValue.NumberCell(time), SpreadsheetCellValue.NumberCell(status),
                SpreadsheetCellValue.TextCell(group), SpreadsheetCellValue.TextCell(stratum)]);
        return source;
    }
}
