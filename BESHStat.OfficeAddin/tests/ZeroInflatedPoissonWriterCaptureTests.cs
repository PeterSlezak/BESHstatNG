using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass, DoNotParallelize]
public sealed class ZeroInflatedPoissonWriterCaptureTests
{
    private const string Id = AnalysisIds.ZeroInflatedPoisson;

    [DataTestMethod]
    [DataRow("zip-prepared", false, false)]
    [DataRow("zip-range", true, false)]
    [DataRow("zip-missing", false, true)]
    public void CompiledDocumentForBrowserAndWriter(string name, bool range, bool missing)
    {
        var source = Worked();
        if (missing)
        {
            source.Rows[7][1] = SpreadsheetCellValue.BlankCell();
            source.Rows[19][2] = SpreadsheetCellValue.BlankCell();
            source.Rows[31][3] = SpreadsheetCellValue.BlankCell();
        }
        var prediction = Prediction(source, range);
        var count = CountDesign();
        var zero = ZeroDesign();
        var settings = new ZeroInflatedPoissonAnalysisOptions(alpha: .1, maximumIterations: 70, emIterations: 400,
            epsilon: 1e-10, residuals: true, covariance: true, iterationDetails: true,
            countInitialValues: [.7, .3], zeroInitialValues: [-.8, .5]).WithDesigns(count, zero, 3);
        var options = (ZeroInflatedPoissonAnalysisOptions)settings.WithDiagnostics(new(true, true)).WithPrediction(new(prediction));

        SpreadsheetAnalysisInput input = source;
        if (!range)
        {
            var prepared = ZeroInflatedPoissonApplicationService.Prepare(source, count, zero, 3);
            Assert.IsTrue(prepared.Success, string.Join(" | ", prepared.Validation.Issues.Select(i => i.Code + ": " + i.Message)));
            input = prepared.Data!;
        }
        var report = SharedAnalysisApplicationService.RunDocument(Id, input, options);
        Assert.AreEqual(0, report.Faults.Count, string.Join(" | ", report.Faults.Select(f => f.Code + ": " + f.Message)));
        var document = OutputDocument.FromPreparedAnalysis(report);
        const string limitationCode = ZeroInflatedPoissonResult.ConvergenceLimitationCode;
        var warningTable = document.Artifacts.OfType<OutputTableArtifact>().Single(t => t.Id == "zip.warnings");
        Assert.AreEqual(1, Enumerable.Range(1, warningTable.RowCount - 1).Count(i => Equals(warningTable.Model.Values[i, 0], limitationCode)));
        StringAssert.Contains((string)warningTable.Model.Values[1, 1]!, "ill-conditioned data");
        const string translated = "Pri zle podmienených údajoch výpočet nemusí konvergovať.";
        var localized = OutputPlanPresentation.LocalizeZipWarning(document, translated);
        var localizedTable = localized.Artifacts.OfType<OutputTableArtifact>().Single(t => t.Id == "zip.warnings");
        Assert.AreEqual(translated, localizedTable.Model.Values[1, 1]);
        Assert.AreNotEqual(translated, warningTable.Model.Values[1, 1]);
        var fit = document.Artifacts.OfType<OutputTableArtifact>().Single(t => t.Id == "zip.fit");
        var fitValues = Enumerable.Range(1, fit.RowCount - 1).ToDictionary(i => (string)fit.Model.Values[i, 0]!, i => fit.Model.Values[i, 1]);
        Assert.AreEqual(0, document.Artifacts.OfType<OutputDiagnosticArtifact>().Count(diagnostic => diagnostic.Code == ZeroInflatedPoissonResult.UnsafeWriteCode),
            Convert.ToString(fitValues["Fit status"], System.Globalization.CultureInfo.InvariantCulture));
        var omittedRows = missing ? new[] { source.StartRow + 7, source.StartRow + 19, source.StartRow + 31 } : [];
        var expectedRows = Enumerable.Range(source.StartRow + 1, source.RowCount - 1).Except(omittedRows).ToArray();
        Assert.AreEqual(expectedRows.Length, fitValues["Retained observations"]);
        var fitted = document.Artifacts.OfType<OutputTableArtifact>().Single(t => t.Id == "table-regression-diagnostic-rows");
        CollectionAssert.AreEqual(expectedRows, Enumerable.Range(1, fitted.RowCount - 1).Select(i => (int)fitted.Model.Values[i, 0]!).ToArray());
        var charts = document.Artifacts.OfType<OutputPlotArtifact>().ToArray();
        Assert.AreEqual(2, charts.Length);
        foreach (var chart in charts)
        {
            Assert.IsTrue(chart.Data.Available, chart.Data.Diagnostic);
            CollectionAssert.AreEqual(expectedRows, chart.Data.Sources.Select(point => point.WorksheetRow).ToArray());
        }
        AssertPredictionOffsetOnlyChangesTheCountComponent(document);
        var packet = BasicRegressionWorkerContract.CaptureZip(source, count, zero, options, 3,
            range ? GeeWorkerShape.Range : GeeWorkerShape.Prepared);
        var worker = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(packet));
        var encoded = PortableOutputCodec.WriteDocument(document);
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(worker));
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(encoded)));
        Capture(name, source, prediction, document, packet, options.Alpha, new
        {
            countColumns = new[] { 1 }, zeroColumns = new[] { 2 }, offset = 3, includeCountIntercept = true,
            includeZeroIntercept = true, alpha = .1, iterations = 70, emIterations = 400, epsilon = 1e-10,
            countStarts = new[] { .7, .3 }, zeroStarts = new[] { -.8, .5 },
            omittedRows
        });
    }

    private static void AssertPredictionOffsetOnlyChangesTheCountComponent(OutputDocument document)
    {
        var predictions = document.Artifacts.OfType<OutputTableArtifact>().Single(t => t.Id == "zip.predictions");
        var headers = Enumerable.Range(0, predictions.ColumnCount).ToDictionary(i => (string)predictions.Model.Values[0, i]!);
        Assert.IsFalse(headers.ContainsKey("Posterior structural-zero responsibility"));
        var count = headers["Count linear predictor"];
        var zero = headers["Structural-zero linear predictor"];
        Assert.AreEqual(.5, (double)predictions.Model.Values[2, count]! - (double)predictions.Model.Values[1, count]!, 1e-14);
        Assert.AreEqual((double)predictions.Model.Values[1, zero]!, (double)predictions.Model.Values[2, zero]!);
        Assert.AreNotEqual((double)predictions.Model.Values[2, zero]!, (double)predictions.Model.Values[3, zero]!);
    }

    internal static SpreadsheetModelParseOptions CountDesign() => new()
    {
        ResponseColumnIndex = 0, PredictorColumnIndices = [1], FormulaText = "'x'", Missing = SpreadsheetIncompleteObservationPolicy.Skip
    };

    internal static SpreadsheetModelParseOptions ZeroDesign() => new()
    {
        ResponseColumnIndex = 0, PredictorColumnIndices = [2], FormulaText = "'z'", Missing = SpreadsheetIncompleteObservationPolicy.Skip
    };

    internal static SpreadsheetRangeData Worked()
    {
        (int X, int Z, int[] Counts)[] groups =
        [
            (-1, -1, [0, 0, 0, 0, 1, 1, 1, 2, 2, 2, 3, 4]),
            (-1, 1, [0, 0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3]),
            (1, -1, [0, 0, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6]),
            (1, 1, [0, 0, 0, 0, 0, 0, 1, 2, 3, 4, 5, 6])
        ];
        var rows = new List<object?[]> { new object?[] { "y", "x", "z", "logExposure" } };
        foreach (var group in groups)
            rows.AddRange(group.Counts.Select((y, index) => new object?[] { y, group.X, group.Z, index % 2 == 0 ? -.15 : .15 }));
        return SpecificationBuilderTests.Source(rows.ToArray());
    }

    private static SpreadsheetRangeData Prediction(SpreadsheetRangeData training, bool separateSheet)
    {
        var source = SpecificationBuilderTests.Source(["x", "z", "logExposure"], [-1, -1, -.15], [-1, -1, .35], [1, 1, .35]);
        source.WorksheetName = separateSheet ? "Forecast" : training.WorksheetName;
        source.WorksheetId = separateSheet ? "sheet-2" : training.WorksheetId;
        source.StartRow = 70;
        source.Address = "B70:D73";
        return source;
    }

    private static void Capture(string name, SpreadsheetRangeData source, SpreadsheetRangeData prediction,
        OutputDocument document, string packet, double alpha, object settings)
    {
        var folder = Environment.GetEnvironmentVariable("BESHSTAT_ZERO_INFLATED_POISSON_CAPTURES");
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
        var intent = new WriteIntent("zip-document", "zip-plan", target,
            plan.Tables.Select(t => new WriteRegion(t.ArtifactId, t.Bounds)).Concat(plots.Select(p => new WriteRegion(p.ArtifactId, p.Bounds))),
            guards: plots.Select(p => p.Bounds), workbookIdentity: "replace-with-pin", worksheetIdentity: source.WorksheetId);
        File.WriteAllText(Path.Combine(folder, name + ".json"), JsonSerializer.Serialize(new
        {
            id = Id, source, prediction, document = PortableOutputCodec.WriteDocument(document), packet, settings, plan, plots, intent
        }, new JsonSerializerOptions { IncludeFields = true, PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
    }
}
