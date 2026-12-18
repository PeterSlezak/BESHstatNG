using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass, DoNotParallelize]
public sealed class NegativeBinomial2WriterCaptureTests
{
    private const string Id = AnalysisIds.NegativeBinomial2;
    private const string FitId = "table-negative-binomial-2-fit";

    [DataTestMethod]
    [DataRow("nb2-interior")]
    [DataRow("nb2-range")]
    [DataRow("nb2-weighted")]
    public void CompiledDocumentForBrowserAndWriter(string name)
    {
        var weighted = name == "nb2-weighted";
        var range = name == "nb2-range";
        var source = weighted ? Weighted() : Interior();
        var model = range ? null : new SpreadsheetModelParseOptions
        {
            PredictorColumnIndices = [1],
            Missing = SpreadsheetIncompleteObservationPolicy.Skip
        };
        var prediction = range ? null : Prediction(weighted);
        var weight = weighted ? 3 : -1;
        var offset = weighted ? 2 : -1;
        var alpha = range ? .05 : .1;
        var iterations = range ? 50 : 80;
        var epsilon = range ? 1e-6 : 1e-8;
        var options = new NegativeBinomial2AnalysisOptions(alpha: alpha, maximumIterations: iterations, epsilon: epsilon,
            residuals: !range, covariance: !range, iterationDetails: !range)
            .WithDiagnostics(new(!range, !range)).WithPrediction(prediction is null ? null : new(prediction));
        SpreadsheetAnalysisInput input = source;
        if (model is not null)
        {
            var prepared = NegativeBinomial2ApplicationService.Prepare(source, model, weight, offset);
            Assert.IsTrue(prepared.Success, string.Join(" | ", prepared.Validation.Issues.Select(i => i.Code + ": " + i.Message)));
            input = prepared.Data!;
        }

        var report = SharedAnalysisApplicationService.RunDocument(Id, input, options);
        Assert.AreEqual(0, report.Faults.Count, string.Join(" | ", report.Faults.Select(f => f.Code + ": " + f.Message)));
        var document = OutputDocument.FromPreparedAnalysis(report);
        var fit = document.Artifacts.OfType<OutputTableArtifact>().Single(t => t.Id == FitId);
        var dispersion = Enumerable.Range(0, fit.RowCount)
            .Single(i => fit.Model.Values[i, 0] is string label && label == "Estimated NB2 dispersion α (inverse size)");
        Assert.IsInstanceOfType<double>(fit.Model.Values[dispersion, 1]);
        if (!weighted)
            Assert.AreEqual(1.118094269878008, (double)fit.Model.Values[dispersion, 1]!, 2e-6);
        var packet = BasicRegressionWorkerContract.Capture(source, model, options, weight, offset);
        var worker = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(packet));
        var encoded = PortableOutputCodec.WriteDocument(document);
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(worker));
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(encoded)));
        Capture(name, source, prediction, document, packet, alpha,
            new { columns = new[] { 1 }, weight, offset, includeIntercept = true, alpha, iterations, epsilon });
    }

    private static SpreadsheetRangeData Interior() => SpecificationBuilderTests.Source(
        ["Count", "X"], [0, 0], [0, 0], [1, 0], [3, 0], [6, 0],
        [0, 1], [1, 1], [2, 1], [7, 1], [10, 1]);

    private static SpreadsheetRangeData Weighted() => SpecificationBuilderTests.Source(
        ["Count", "=X", "Offset", "Weight"],
        [0, 0, -.2, .8], [0, 0, .1, 1.2], [1, 0, 0, .9], [null, 0, 1, 5], [3, 0, .3, 1.1], [6, 0, -.1, 1.2],
        [0, 1, .2, 1.1], [1, 1, -.4, .75], [2, 1, .3, 0], [7, 1, -.1, 1.2], [10, 1, .4, .95]);

    private static SpreadsheetRangeData Prediction(bool weighted)
    {
        var source = weighted
            ? SpecificationBuilderTests.Source(["=X", "Offset"], [1, .25])
            : SpecificationBuilderTests.Source(["X"], [1]);
        source.StartRow = 40;
        source.WorksheetName = "Prediction";
        source.WorksheetId = "sheet-2";
        source.Address = weighted ? "B40:C41" : "B40:B41";
        return source;
    }

    private static void Capture(string name, SpreadsheetRangeData source, SpreadsheetRangeData? prediction,
        OutputDocument document, string packet, double alpha, object settings)
    {
        var folder = Environment.GetEnvironmentVariable("BESHSTAT_NEGATIVE_BINOMIAL_2_CAPTURES");
        if (string.IsNullOrEmpty(folder)) return;
        Directory.CreateDirectory(folder);
        var target = new SpreadsheetOutputTarget
        {
            Destination = SpreadsheetOutputDestination.CurrentWorksheet,
            WorksheetName = source.WorksheetName, StartRow = 2, StartColumn = 12
        };
        var plan = OutputPlanPresentation.Prepare(document, target, alpha, PreferenceSnapshot.Defaults(), false);
        var plots = BlockedWorksheetPlots.PlacePreviews(document.Artifacts.OfType<OutputPlotArtifact>()
            .Select(AgreementWorksheetPlots.Preview).OfType<BlockedPlotPreview>().ToArray(), plan, 3);
        var intent = new WriteIntent("nb2-document", "nb2-plan", target,
            plan.Tables.Select(t => new WriteRegion(t.ArtifactId, t.Bounds)).Concat(plots.Select(p => new WriteRegion(p.ArtifactId, p.Bounds))),
            guards: plots.Select(p => p.Bounds), workbookIdentity: "replace-with-pin", worksheetIdentity: source.WorksheetId);
        File.WriteAllText(Path.Combine(folder, name + ".json"), JsonSerializer.Serialize(new
        {
            id = Id, source, prediction, document = PortableOutputCodec.WriteDocument(document), packet, settings, plan, plots, intent
        }, new JsonSerializerOptions { IncludeFields = true, PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
    }
}
