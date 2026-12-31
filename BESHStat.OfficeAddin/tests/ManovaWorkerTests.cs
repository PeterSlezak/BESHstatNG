using System.Buffers;
using System.Globalization;
using System.Text;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class ManovaWorkerTests
{
    [DataTestMethod]
    [DataRow("one", "en-US", ManovaDesign.OneWay, false, 0.00084961975536068548)]
    [DataRow("two", "sk-SK", ManovaDesign.Crossed, false, 0.0044980835537285395)]
    [DataRow("repeated", "sk-SK", ManovaDesign.OneWay, true, 0.00084961975536068548)]
    public void TypedWorkerFitReprojectsWithoutSourceAndKeepsLinkedGeometry(string fixture, string culture, ManovaDesign design,
        bool repeated, double p)
    {
        var source = Fixture(fixture);
        var roles = fixture == "two" ? new[] { 3, 4 } : repeated ? [2, 3, 4] : [2, 3];
        var b = fixture == "two" ? 2 : -1;
        var id = Guid.NewGuid().ToString("N");
        var options = new ManovaOptions(1, roles, b, design, repeated, rowLabel: 0,
            output: ManovaOutput.DefaultPairs | ManovaOutput.MeanCharts, culture: culture);
        var session = new ManovaWorkerSession();
        var request = Decode(ManovaWorkerContract.Prepare(source, options, false, id));
        Assert.AreEqual(source.QualifiedAddress, request.Source!.QualifiedAddress);
        CollectionAssert.AreEqual(roles, request.Options.Responses);
        var document = session.Run(request);
        var table = document.Artifacts.OfType<OutputTableArtifact>().First();
        Assert.AreEqual(culture == "sk-SK" ? "Primárne omnibusové testy" : "Primary omnibus tests", table.Caption);
        Assert.AreEqual(p, (double)table.Model.Values[repeated ? 3 : 2, 8], 1e-10);
        var geometry = PortableWorksheetCharts.Compose(document.Artifacts.OfType<OutputPlotArtifact>()
            .Single(plot => plot.Id == "manova-means-0").Data.PreparedXY, true);
        Assert.IsNotNull(geometry);
        Assert.IsTrue(geometry.Series.Count > 1);
        Assert.AreEqual(1d, geometry.Series[0].X[0], 1e-10);
        var projected = new ManovaOptions(1, roles, b, design, repeated, rowLabel: 0, primary: ManovaCriterion.Wilks, culture: culture);
        var next = Decode(ManovaWorkerContract.Prepare(null, projected, false, id));
        Assert.IsNull(next.Source);
        var reprojection = session.Run(next);
        Assert.AreEqual("Wilks", reprojection.Artifacts.OfType<OutputTableArtifact>().First().Model.Values[2, 1]);
        var stale = session.Run(next with { FitIdentity = Guid.NewGuid().ToString("N") });
        Assert.AreEqual("manova.stale", stale.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Code);
    }

    [TestMethod]
    public async Task PagedEntryBindsOperationAndCarriesTablesAndPlotGeometry()
    {
        var fit = Guid.NewGuid().ToString("N");
        var request = ManovaWorkerContract.Prepare(Fixture("one"), new ManovaOptions(1, [2, 3],
            output: ManovaOutput.DefaultPairs | ManovaOutput.MeanCharts), false, fit);
        var fragments = new List<string>();
        await request.SendAsync((page, _) => { fragments.Add(page); return Task.CompletedTask; }, CancellationToken.None);
        string operation = Guid.NewGuid().ToString("N");
#pragma warning disable CA1416 // Invoke the WebAssembly entry's managed protocol implementation.
        for (var i = 0; i < fragments.Count; i++) Assert.IsTrue(GeeWorkerEntry.AppendGeeInput(i, fragments[i]));
        var count = GeeWorkerEntry.FinishWorksheetInput(fragments.Count, operation, ManovaWorkerContract.Workflow);
        Assert.IsTrue(count > 3);
        var pages = Enumerable.Range(0, count).Select(GeeWorkerEntry.TakeWorksheetResultPage).ToArray();
#pragma warning restore CA1416
        var output = await CompetingRiskResultPages.ReadAsync(count, i => ValueTask.FromResult(pages[i]),
            CompetingRiskResultPages.WorksheetReceiptId, operation, workflow: request.Workflow);
        Assert.IsTrue(output.Artifacts.Any(a => a.Id == "table-manova-primary"));
        Assert.IsNotNull(output.Artifacts.OfType<OutputPlotArtifact>().Single(a => a.Id == "manova-means-0").Data.PreparedXY);
        await Assert.ThrowsExceptionAsync<FormatException>(() => CompetingRiskResultPages.ReadAsync(count,
            i => ValueTask.FromResult(pages[i]), CompetingRiskResultPages.WorksheetReceiptId,
            Guid.NewGuid().ToString("N"), workflow: request.Workflow));
    }

    [TestMethod]
    public void ValidationProducesNoFitAndMalformedOrCancelledRequestIsRejected()
    {
        var source = Fixture("one");
        var session = new ManovaWorkerSession();
        var options = new ManovaOptions(1, [2, 3]);
        var id = Guid.NewGuid().ToString("N");
        var validation = session.Run(Decode(ManovaWorkerContract.Prepare(source, options, true, id)));
        Assert.IsFalse(validation.Artifacts.Any(table => table.Id == "table-manova-primary"));
        Assert.AreEqual("manova.stale", session.Run(Decode(ManovaWorkerContract.Prepare(null, options, false, id)))
            .Artifacts.OfType<OutputDiagnosticArtifact>().Single().Code);
        Assert.ThrowsException<JsonException>(() => ManovaWorkerContract.DecodeFragments(new(Encoding.UTF8.GetBytes("""{"version":2}"""))));
        Assert.ThrowsException<OperationCanceledException>(() => session.Run(source, options, false, id, new CancellationToken(true)));
    }

    [TestMethod]
    public void InvalidSlovakContrastReturnsFaultAndRetainsLastValidFit()
    {
        var source = Fixture("two");
        var id = Guid.NewGuid().ToString("N");
        var session = new ManovaWorkerSession();
        ManovaOptions Choices(string paste) => new(1, [3, 4], 2, ManovaDesign.Crossed,
            culture: "sk-SK", contrastText: paste);
        var paste = string.Join("\n", File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Manova", "contrasts.csv"))
            .Select(line => line.Replace(',', '\t')));
        var validated = session.Run(Decode(ManovaWorkerContract.Prepare(source, Choices(paste), true, id)));
        Assert.IsFalse(validated.Artifacts.OfType<OutputDiagnosticArtifact>().Any(note => note.Severity == OutputDiagnosticSeverity.Fault));
        Assert.IsTrue(session.Run(Decode(ManovaWorkerContract.Prepare(source, Choices(paste), false, id)))
            .Artifacts.Any(artifact => artifact.Id == "table-manova-planned-components"));
        var invalid = Choices(paste.Replace("-0.25", "NaN", StringComparison.Ordinal));
        var diagnostic = session.Run(Decode(ManovaWorkerContract.Prepare(null, invalid, false, id)))
            .Artifacts.OfType<OutputDiagnosticArtifact>().Single();
        Assert.AreEqual("manova.planned", diagnostic.Code);
        StringAssert.Contains(diagnostic.Message, "[3, 4]");
        var recovered = session.Run(Decode(ManovaWorkerContract.Prepare(null, Choices(paste), false, id)))
            .Artifacts.OfType<OutputTableArtifact>().Single(artifact => artifact.Id == "table-manova-planned-components");
        Assert.AreEqual(1d, (double)recovered.Model.Values[2, 4], 1e-10);
        Assert.AreEqual(-1d, (double)recovered.Model.Values[3, 4], 1e-10);
    }

    [DataTestMethod]
    [DataRow("en-US")]
    [DataRow("sk-SK")]
    public void CrossedRepeatedWorkerRetainsTwentyOneDirectComparisons(string culture)
    {
        var source = Fixture("repeated-crossed", "ManovaRepeated");
        var id = Guid.NewGuid().ToString("N");
        var session = new ManovaWorkerSession();
        ManovaOptions Choices(ManovaOutput output) => new(1, [3, 4, 5], 2, ManovaDesign.Crossed,
            repeated: true, rowLabel: 0, output: output, culture: culture);
        var request = Decode(ManovaWorkerContract.Prepare(source, Choices(ManovaOutput.DefaultPairs), false, id));
        CollectionAssert.AreEqual(new[] { 3, 4, 5 }, request.Options.Responses);
        Assert.IsTrue(request.Options.Repeated);
        Assert.AreEqual(2, request.Options.FactorB);
        var document = session.Run(request);
        var pairs = document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == "table-manova-occasion-pairs");
        Assert.AreEqual(24, pairs.RowCount);
        Assert.AreEqual(-8d / 3, (double)pairs.Model.Values[3, 2], 1e-10);
        Assert.AreEqual(0.372677996249965, (double)pairs.Model.Values[3, 3], 1e-10);
        Assert.AreEqual(51.2, (double)pairs.Model.Values[3, 4], 1e-10);
        Assert.AreEqual(21, (int)pairs.Model.Values[3, 12]);
        var profile = session.Run(Decode(ManovaWorkerContract.Prepare(null,
            Choices(ManovaOutput.DefaultPairs | ManovaOutput.MeanCharts), false, id)));
        var chart = profile.Artifacts.OfType<OutputPlotArtifact>().Single();
        Assert.AreEqual("manova-means-0", chart.Id);
        Assert.AreEqual(6, chart.Data.PreparedXY.Series.Count(series => series.Role == ChartSeriesRole.Observation));
        foreach (var series in chart.Data.PreparedXY.Series.Where(series => series.Role == ChartSeriesRole.Observation))
            CollectionAssert.AreEqual(new double?[] { 1, 2, 3 }, series.Points.Select(point => point.X).ToArray());
    }

    [TestMethod]
    public void DesignTransitionsAndResetMaskIncompatibleManovaOptions()
    {
        var draft = new ManovaOptionDraft(new ManovaOptions(1, [3, 4, 5], 2, ManovaDesign.Crossed,
            output: ManovaOutput.DefaultPairs | ManovaOutput.CellPairs | ManovaOutput.MarginalPairs | ManovaOutput.Tukey |
                ManovaOutput.MeanCharts | ManovaOutput.SwapAxes, plotEffect: "A:B", plotX: 2, plotY: 0));
        Assert.AreEqual("A:B", draft.Capture(SpreadsheetHeaderMode.Required).PlotEffect);
        draft.Design = ManovaDesign.Additive;
        var additive = draft.Capture(SpreadsheetHeaderMode.Required);
        Assert.IsFalse(additive.Output.HasFlag(ManovaOutput.Tukey));
        Assert.IsFalse(additive.Output.HasFlag(ManovaOutput.CellPairs));
        Assert.AreEqual("A", additive.PlotEffect);
        draft.Repeated = true;
        var repeated = draft.Capture(SpreadsheetHeaderMode.Required);
        Assert.IsFalse(repeated.Output.HasFlag(ManovaOutput.MarginalPairs));
        Assert.IsFalse(repeated.Output.HasFlag(ManovaOutput.SwapAxes));
        Assert.AreEqual(0, repeated.PlotX);
        Assert.AreEqual(1, repeated.PlotY);
        Assert.AreEqual("Occasion", repeated.PlotEffect);
        draft.Design = ManovaDesign.OneWay;
        draft.Repeated = false;
        Assert.AreEqual(-1, draft.Capture(SpreadsheetHeaderMode.Required).FactorB);
        draft.Reset();
        var reset = draft.Capture(SpreadsheetHeaderMode.Required);
        Assert.AreEqual(-1, reset.FactorA);
        Assert.AreEqual(0, reset.Responses.Count);
        Assert.AreEqual(ManovaOutput.DefaultPairs | ManovaOutput.ResponseTests, reset.Output);
    }

    private static ManovaWorkerRequest Decode(WorksheetWorkerRequest request) =>
        ManovaWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));

    internal static SpreadsheetRangeData Fixture(string fixture, string folder = "Manova")
    {
        var rows = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, folder, $"{fixture}.csv"))
            .Select(line => line.Split(',')).ToArray();
        var columns = rows[0].Length;
        return new SpreadsheetRangeData
        {
            Address = $"A1:{SpreadsheetRangeAddress.ColumnLetters(columns)}{rows.Length}",
            WorksheetName = "Trials", StartColumn = 1, StartRow = 1, RowCount = rows.Length, ColumnCount = columns,
            Rows = rows.Select(row => row.Select(value =>
                double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)
                    ? SpreadsheetCellValue.NumberCell(number) : SpreadsheetCellValue.TextCell(value)).ToList()).ToList()
        };
    }
}
