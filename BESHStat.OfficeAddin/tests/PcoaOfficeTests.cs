using System.Buffers;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Globalization;
using System.Text.Json;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Tests;

namespace BESHStat.OfficeAddin.Services;

[TestClass]
public sealed class PcoaOfficeTests
{
    [TestMethod]
    public void FormulaDispatchColdStartAndEveryGetter()
    {
        var runtime = new PcoaFormulaSession();
        double[][] rectangle = [[0, 0], [4, 0], [0, 3], [4, 3]];
        var token = Invoke(runtime, "fit", rectangle, "raw", 2, "none", "euclidean").GetProperty("value").GetString();
        Assert.IsNotNull(token);
        StringAssert.StartsWith(token, "PCOA:");
        var scores = Invoke(runtime, "scores", token).GetProperty("value");
        var oneCall = Invoke(runtime, "scores-direct", rectangle, "raw", 0.8).GetProperty("value");
        Assert.AreEqual(scores.GetRawText(), oneCall.GetRawText());
        var summary = Invoke(runtime, "summary", token).GetProperty("value");
        Assert.AreEqual(2, summary.EnumerateArray().Single(row => row[0].GetString() == "Retained dimensions")[1].GetInt32());
        var eigen = Invoke(runtime, "eigen", token).GetProperty("value");
        Assert.AreEqual(16d, eigen[1][1].GetDouble(), 1e-10);
        Assert.AreEqual(9d, eigen[2][1].GetDouble(), 1e-10);
        var fitted = Invoke(runtime, "matrix", token, "fitted", false).GetProperty("value");
        Assert.AreEqual(5d, fitted[0][3].GetDouble(), 1e-10);
        var pairs = Invoke(runtime, "pairs", token).GetProperty("value");
        Assert.AreEqual(7, pairs.GetArrayLength());
        Assert.AreEqual(0d, pairs[1][5].GetDouble(), 1e-10);
        var vectors = Invoke(runtime, "vectors", token).GetProperty("value");
        Assert.AreEqual(1d, Math.Abs(vectors[1][2].GetDouble()), 1e-10);
        var otherBook = new PcoaFormulaSession();
        Assert.AreEqual("#N/A", Invoke(otherBook, "summary", token).GetProperty("error").GetString());
        Invoke(runtime, "discard", token);
        Assert.AreEqual("#N/A", Invoke(runtime, "summary", token).GetProperty("error").GetString());
    }

    [TestMethod]
    public void FormulaPacketsRejectMalformedArgumentsAndRecover()
    {
        var runtime = new PcoaFormulaSession();
        using var malformed = JsonDocument.Parse(runtime.Dispatch("{\"version\":2,\"operation\":\"fit\",\"args\":[]}"));
        Assert.AreEqual("#VALUE!", malformed.RootElement.GetProperty("error").GetString());
        using var invalidBlock = JsonDocument.Parse(runtime.Dispatch("{\"version\":1,\"operation\":\"fit\",\"args\":[[[0,1],[1]]]}","bad-shape"));
        Assert.AreEqual("#VALUE!", invalidBlock.RootElement.GetProperty("error").GetString());
        using var error = JsonDocument.Parse(runtime.Dispatch("{\"version\":1,\"operation\":\"fit\",\"args\":[[[0,{\"excelError\":\"#REF!\"}],[1,0]]]}","native-error"));
        Assert.AreEqual("#REF!", error.RootElement.GetProperty("error").GetString());
        using var fitBudget = JsonDocument.Parse(runtime.Dispatch("{\"version\":1,\"operation\":\"fit\",\"inputLimit\":3,\"args\":[[[0,1],[1,0]]]}","budget"));
        Assert.AreEqual("#NUM!", fitBudget.RootElement.GetProperty("error").GetString());
        using var spillBudget = JsonDocument.Parse(runtime.Dispatch("{\"version\":1,\"operation\":\"scores-direct\",\"outputLimit\":5,\"args\":[[[0,1],[1,0]]]}"));
        Assert.AreEqual("#NUM!", spillBudget.RootElement.GetProperty("error").GetString());
        using var exactBudget = JsonDocument.Parse(runtime.Dispatch("{\"version\":1,\"operation\":\"scores-direct\",\"inputLimit\":4,\"outputLimit\":6,\"args\":[[[0,1],[1,0]]]}"));
        Assert.AreEqual(3, exactBudget.RootElement.GetProperty("value").GetArrayLength());
        double[][] triangle = [[0, 1, 3], [1, 0, 1], [3, 1, 0]];
        var key = Invoke(runtime, "fit", triangle, null, "all", "cailliez").GetProperty("value").GetString();
        var roots = Invoke(runtime, "eigen", key, "original").GetProperty("value");
        Assert.AreEqual(-5d / 6d, roots[3][1].GetDouble(), 1e-10);
        var fitted = Invoke(runtime, "matrix", key, "effective").GetProperty("value");
        Assert.AreEqual(4d, fitted[1][3].GetDouble(), 1e-10);
    }

    [TestMethod]
    public void WorkerAndDirectReportsMatchWithNativeLinkedChartValues()
    {
        double[][] raw = [[0, 0], [4, 0], [0, 3], [4, 3]];
        var range = new SpreadsheetRangeData
        {
            Address = "A2:B5", WorksheetName = "Fixture", StartRow = 2, StartColumn = 1,
            RowCount = 4, ColumnCount = 2,
            Rows = raw.Select(row => row.Select(SpreadsheetCellValue.NumberCell).ToList()).ToList()
        };
        var options = new PcoaAnalysisOptions { Mode = PcoaInputMode.Raw, ShowPairs = true, ShowShepard = true };
        var prepared = MultivariateWorkerContract.Prepare(range, options);
        var wire = System.Text.Encoding.UTF8.GetBytes(prepared.EncodeStandalone());
        var request = MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(wire));
        var direct = MultivariateWorkerContract.Run(AnalysisIds.Pcoa, range, options, default);
        var worker = MultivariateWorkerContract.Compute(request);
        CollectionAssert.AreEqual(direct.Artifacts.Select(item => item.Id).ToArray(), worker.Artifacts.Select(item => item.Id).ToArray());
        var map = worker.Artifacts.OfType<OutputPlotArtifact>().Single(item => item.Id == PcoaReport.MapId).Data.PreparedXY;
        var native = PortableWorksheetCharts.Compose(map, true);
        Assert.IsNotNull(native);
        Assert.AreEqual(4, native.Series.Single().X.Length);
        Assert.AreEqual(2d, Math.Abs(native.Series.Single().X[0]), 1e-10);
        Assert.AreEqual(1.5d, Math.Abs(native.Series.Single().Y[0]), 1e-10);
        Assert.IsTrue(PortableWorksheetCharts.UsesEqualPlotUnits(PcoaReport.MapId));
        Assert.IsTrue(PortableWorksheetCharts.UsesEqualPlotUnits(PcoaReport.ShepardId));
        var weighted = new PcoaRangeInputs
        {
            Data = range,
            Weights = new SpreadsheetRangeData
            {
                RowCount = 4, ColumnCount = 1, StartRow = 2, StartColumn = 4,
                WorksheetName = "Fixture", Address = "D2:D5",
                Rows = new[] { 1d, 2d, 1d, 3d }.Select(weight => new List<SpreadsheetCellValue> { SpreadsheetCellValue.NumberCell(weight) }).ToList()
            }
        };
        var weightedRequest = MultivariateWorkerContract.Prepare(weighted, options);
        var decoded = MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(
            System.Text.Encoding.UTF8.GetBytes(weightedRequest.EncodeStandalone())));
        var weightedWorker = MultivariateWorkerContract.Compute(decoded);
        var weightedSummary = weightedWorker.Artifacts.OfType<OutputTableArtifact>().Single(item => item.Id == PcoaReport.SummaryId);
        Assert.IsTrue(Enumerable.Range(2, weightedSummary.RowCount - 2)
            .Any(row => Equals(weightedSummary.Model.Values[row, 0], "Case weights supplied") && Equals(weightedSummary.Model.Values[row, 1], true)));
    }

    [TestMethod]
    public void SlovakOptionDraftParsesCumulativeFractionAndResets()
    {
        using var draft = new PcoaOptionDraft();
        var culture = CultureInfo.GetCultureInfo("sk-SK");
        draft.SetMode(PcoaInputMode.Raw);
        draft.SetDimensions("0,8", culture);
        draft.SetFeatures("3,1");
        draft.Change(options => options.WeightColumn = 1);
        var selected = (PcoaAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(0.8, selected.Dimensions);
        CollectionAssert.AreEqual(new[] { 2, 0 }, selected.FeatureColumns);
        Assert.AreEqual(1, selected.WeightColumn);
        draft.Reset();
        var reset = (PcoaAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(PcoaInputMode.Distance, reset.Mode);
        Assert.IsNull(reset.Dimensions);

        var source = TypedRange([["Position", "Weight"], [0d, 1d], [1d, 2d], [3d, 1d]], 20, 1);
        draft.SetMode(PcoaInputMode.Raw);
        draft.Change(options => options.Layout = PcoaInputLayout.Columns);
        draft.SetFeatures("1");
        draft.SetRole(PcoaRole.Weight, "2");
        draft.SetRole(PcoaRole.Weight, "2.5");
        Assert.IsFalse(draft.IsValid);
        Assert.ThrowsException<InvalidOperationException>(() => draft.Snapshot());
        Assert.AreEqual("2.5", draft.RoleText(PcoaRole.Weight));
        Assert.AreEqual(1, draft.DisplayOptions.WeightColumn);
        draft.SetRole(PcoaRole.Weight, "3");
        Assert.AreEqual("PcoaRoleWholeColumn", draft.RoleError(PcoaRole.Weight, 2));
        draft.SetRole(PcoaRole.Weight, "2");
        draft.Change(options => options.Layout = PcoaInputLayout.Both);
        Assert.AreEqual("PcoaRoleConflict", draft.RoleError(PcoaRole.Id, 2));
        draft.Change(options => options.Layout = PcoaInputLayout.Columns);
        var recovered = (PcoaAnalysisOptions)draft.Snapshot();
        var model = PcoaApplicationService.Fit(source, recovered);
        Assert.AreEqual(19d / 4d, model.Fit.EffectiveSpectrum.Eigenvalue(0), 1e-12);
        var packet = MultivariateWorkerContract.Prepare(source, recovered).EncodeStandalone();
        var doc = MultivariateWorkerContract.Compute(MultivariateWorkerContract.DecodeFragments(
            new ReadOnlySequence<byte>(System.Text.Encoding.UTF8.GetBytes(packet))));
        var spectrum = doc.Artifacts.OfType<OutputTableArtifact>().Single(item => item.Id == "pcoa-effective-spectrum");
        Assert.AreEqual(19d / 4d, (double)spectrum.Model.Values[2, 1], 1e-12);
        draft.Reset();
        Assert.AreEqual("0", draft.RoleText(PcoaRole.Weight));
    }

    [TestMethod]
    public void CancelledOfferCannotEvictAnyOfSixteenPublishedHandles()
    {
        long time = 0;
        var runtime = new PcoaFormulaSession(() => time);
        double[][] data = [[0, 1], [1, 0]];
        var published = Enumerable.Range(0, 16).Select(_ => Invoke(runtime, "fit", (object)data).GetProperty("value").GetString()).ToArray();
        const string pending = "pending";
        using var stage = JsonDocument.Parse(runtime.Dispatch(Packet("fit", [data]), pending));
        var key = stage.RootElement.GetProperty("offer").GetString()!;
        Assert.AreEqual("#N/A", Invoke(runtime, "summary", key).GetProperty("error").GetString());
        runtime.Cancel(pending);
        Assert.IsFalse(runtime.Accept(pending, key));
        foreach (var existing in published)
            Assert.IsTrue(Invoke(runtime, "eigen", existing).TryGetProperty("value", out _));
        var otherBook = new PcoaFormulaSession();
        AssertAllGetterErrors(otherBook, published[0], "#N/A");
        AssertAllGetterErrors(runtime, new { excelError = "#REF!" }, "#REF!");
        AssertAllGetterErrors(runtime, "PCOA:00000000000000000000000000000000", "#N/A");
        time = 30L * 60L * System.Diagnostics.Stopwatch.Frequency;
        AssertAllGetterErrors(runtime, published[0], "#N/A");
        Assert.IsTrue(Invoke(runtime, "fit", (object)data).TryGetProperty("value", out _));
    }

    private static void AssertAllGetterErrors(PcoaFormulaSession session, object? handle, string expected)
    {
        foreach (var operation in new[] { "summary", "eigen", "scores", "matrix", "pairs", "vectors" })
        {
            var args = operation == "matrix" ? new object?[] { handle, "fitted" } : [handle];
            Assert.AreEqual(expected, Invoke(session, operation, args).GetProperty("error").GetString(), operation);
        }
    }

    [TestMethod]
    public void FormulaOrdinalsAndExactSpillBudgetsMatchFitScores()
    {
        var runtime = new PcoaFormulaSession();
        object?[][] raw = [["x", "y"], [0, 0], [null, 2], [4, 0], [0, 3], [4, 3]];
        object?[] args = [raw, "raw", 2, null, null, null, "columns", null, null, null, "listwise"];
        var token = Invoke(runtime, "fit", args).GetProperty("value").GetString();
        var scores = Invoke(runtime, "scores", token).GetProperty("value");
        CollectionAssert.AreEqual(new[] { 1, 3, 4, 5 }, scores.EnumerateArray().Skip(1).Select(row => row[0].GetInt32()).ToArray());
        Assert.AreEqual(scores.GetRawText(), RunWithLimit("scores-direct", 15, args).GetProperty("value").GetRawText());
        Assert.AreEqual("#NUM!", RunWithLimit("scores-direct", 14, args).GetProperty("error").GetString());
        Check("pairs", 42, [token]);
        Check("matrix", 25, [token, "original"]);
        Check("matrix", 16, [token, "original", false]);
        Check("vectors", 12, [token]);

        double[][] square = [[0, 1], [1, 0]];
        object?[] weighted = [square, null, null, null, null, null, null, new string[][] { ["A", "a"] }, new double[][] { [1, 2] }];
        Assert.IsTrue(RunWithLimit("scores-direct", 6, weighted, 8).TryGetProperty("value", out _));
        Assert.AreEqual("#NUM!", RunWithLimit("scores-direct", 6, weighted, 7).GetProperty("error").GetString());
        Assert.AreEqual("#NUM!", RunWithLimit("scores-direct", 6, [square], 3).GetProperty("error").GetString());
        Assert.AreEqual("#VALUE!", RunWithLimit("scores-direct", 6, [square, 42], 8).GetProperty("error").GetString());

        void Check(string operation, int count, object?[] getter)
        {
            Assert.AreEqual("#NUM!", RunWithLimit(operation, count - 1, getter).GetProperty("error").GetString(), operation);
            var cells = RunWithLimit(operation, count, getter).GetProperty("value");
            Assert.AreEqual(count, cells.GetArrayLength() * cells[0].GetArrayLength(), operation);
        }
        JsonElement RunWithLimit(string operation, int outputLimit, object?[] input, int inputLimit = 70000)
        {
            using var reply = JsonDocument.Parse(runtime.Dispatch(JsonSerializer.Serialize(new
            { version = 1, operation, args = input, inputLimit, outputLimit })));
            return reply.RootElement.Clone();
        }
    }

    [TestMethod]
    public void WideListwiseReportsAgreeAcrossDirectWorkerAndFormula()
    {
        var raw = new double?[72][];
        for (int i = 0; i < raw.Length; i++)
            raw[i] = Enumerable.Range(0, 512).Select(j => i < 2 ? (double?)(i == 1 && j == 0 ? 1 : 0) : null).ToArray();
        var range = new SpreadsheetRangeData
        {
            Address = "A20:SR91", WorksheetName = "Fixture", StartRow = 20, StartColumn = 1,
            RowCount = 72, ColumnCount = 512,
            Rows = raw.Select(row => row.Select(cell => cell is double number
                ? SpreadsheetCellValue.NumberCell(number) : SpreadsheetCellValue.BlankCell()).ToList()).ToList()
        };
        var options = new PcoaAnalysisOptions { Mode = PcoaInputMode.Raw, OmitMissing = true };
        var prepared = MultivariateWorkerContract.Prepare(range, options);
        var bytes = System.Text.Encoding.UTF8.GetBytes(prepared.EncodeStandalone());
        var direct = MultivariateWorkerContract.Run(AnalysisIds.Pcoa, range, options, default);
        var worker = MultivariateWorkerContract.Compute(MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(bytes)));
        static object[,] Summary(OutputDocument doc) => doc.Artifacts.OfType<OutputTableArtifact>()
            .Single(table => table.Id == PcoaReport.SummaryId).Model.Values;
        CollectionAssert.AreEqual(Summary(direct).Cast<object>().ToArray(), Summary(worker).Cast<object>().ToArray());
        var source = Summary(worker);
        Assert.AreEqual(70, Enumerable.Range(2, source.GetLength(0) - 2)
            .Count(i => source[i, 0] is string label && label.StartsWith("Omitted worksheet row ", StringComparison.Ordinal)));
        var runtime = new PcoaFormulaSession();
        var key = Invoke(runtime, "fit", raw, "raw", null, null, null, null, null, null, null, null, "listwise").GetProperty("value").GetString();
        var summary = Invoke(runtime, "summary", key).GetProperty("value");
        Assert.AreEqual(70, summary.EnumerateArray().Count(row => row[0].GetString()!.StartsWith("Omitted selection row ", StringComparison.Ordinal)));
        double Field(string title) => summary.EnumerateArray().Single(row => row[0].GetString() == title)[1].GetDouble();
        Assert.AreEqual(72d, Field("Input objects"));
        Assert.AreEqual(2d, Field("Retained objects"));
        Assert.AreEqual(1d, Field("GOF1 (retained / absolute inertia)"));
        Assert.AreEqual(1d, Field("GOF2 (retained / positive inertia)"));
        Assert.AreEqual(0.5, Invoke(runtime, "eigen", key).GetProperty("value")[1][1].GetDouble(), 1e-12);
    }

    [TestMethod]
    public async Task DescriptorOverlayAndSlovakReprojectionPreserveTypedSeriesAndEndpoints()
    {
        object?[][] rows = [["ID", "X", "Y", "Weights", "Group"],
            ["Group", 0d, 0d, 1d, "Group"], ["Original", 4d, 0d, 2d, "Original"],
            ["Axis", 0d, 3d, 1d, "Axis"], [1d, 4d, 3d, 4d, 1d], ["1", 1d, 3d, 3d, "1"],
            ["A", 2d, 1d, 2d, "A"], ["a", 3d, 2d, 5d, "a"]];
        var data = TypedRange(rows, 20, 1);
        var options = new PcoaAnalysisOptions { Mode = PcoaInputMode.Raw, Layout = PcoaInputLayout.Both,
            WeightColumn = 3, GroupColumn = 4, ShowVectors = true, ShowLabels = true, FeatureColumns = [1, 2] };
        var model = PcoaApplicationService.Fit(data, options);
        var titles = new object?[] { "Group", "Original", "Axis", 1d, "1", "A", "a" };
        OutputDocument Report(int eligible)
        {
            object?[][] descriptorRows = Enumerable.Range(0, 8).Select(i =>
                Enumerable.Range(0, eligible + 1).Select(j => i == 0 ? (j < 7 ? titles[j] : $"D{j + 1}")
                    : j == eligible ? 1d : (object)(rows[i][1] is double x ? x + j * (double)rows[i][2]! : 0d)).ToArray()).ToArray();
            return PcoaReport.Create(model, options, descriptors: TypedRange(descriptorRows, 20, 8));
        }
        var en = Report(24);
        using var slovak = await SankeyWorkflowTests.Strings("sk-SK");
        var sk = PcoaReportPresentation.LocalizeDocument(en, slovak);
        var table = en.Artifacts.OfType<OutputTableArtifact>().Single(a => a.Id == "pcoa-vectors").Model.Values;
        var localized = sk.Artifacts.OfType<OutputTableArtifact>().Single(a => a.Id == "pcoa-vectors").Model.Values;
        CollectionAssert.AreEqual(titles, Enumerable.Range(2, 7).Select(i => localized[i, 0]).ToArray());
        Assert.AreEqual("Nedostupné: konštantný opisný znak", localized[26, 1]);
        var map = Chart(en, PcoaReport.MapId);
        Assert.AreEqual(31, map.Series.Count);
        Assert.AreEqual(31, map.Legend.Count);
        var native = PortableWorksheetCharts.Compose(map, true);
        Assert.IsNotNull(native);
        Assert.IsNotNull(PortableChartSvg.Render(map));
        var scale = map.Series.Take(7).SelectMany(series => series.Points).Max(point => Math.Max(Math.Abs(point.X!.Value), Math.Abs(point.Y!.Value)));
        var swapped = PcoaReportPresentation.LocalizeChart(Chart(PcoaReport.ReprojectMap(sk, 2, 1, true), PcoaReport.MapId), slovak);
        Assert.AreEqual("Kladná os 2", swapped.XAxis.Title);
        CollectionAssert.AreEqual(map.Legend.Select(item => item.Text).ToArray(), swapped.Legend.Select(item => item.Text).ToArray());
        for (int i = 0; i < 7; i++)
        {
            Assert.AreEqual(21 + i, swapped.Series[i].Points.Single().SourceRow);
            Assert.AreEqual($"object-{i + 1}", swapped.Series[i].Points.Single().ObservationKey);
            Assert.AreEqual(native.Series[i].Y.Single(), swapped.Series[i].Points.Single().X!.Value, 1e-12);
        }
        for (int i = 0; i < 24; i++)
        {
            var tip = native.Series[i + 7];
            Assert.AreEqual(0d, tip.X[0]);
            Assert.AreEqual(0d, tip.Y[0]);
            Assert.AreEqual(scale * (double)table[i + 2, 2], tip.X[1], 1e-12);
            Assert.AreEqual(scale * (double)table[i + 2, 3], tip.Y[1], 1e-12);
            Assert.AreEqual(tip.Y[1], swapped.Series[i + 7].Points.Last().X!.Value, 1e-12);
            Assert.AreEqual(tip.X[1], swapped.Series[i + 7].Points.Last().Y!.Value, 1e-12);
        }
        var tooMany = Report(25);
        var mapOnly = PcoaReportPresentation.LocalizeChart(Chart(tooMany, PcoaReport.MapId), slovak);
        Assert.AreEqual(7, mapOnly.Series.Count);
        StringAssert.Contains(mapOnly.Description, "viac ako 24");
        Assert.AreEqual(28, tooMany.Artifacts.OfType<OutputTableArtifact>().Single(a => a.Id == "pcoa-vectors").RowCount);
    }

    [TestMethod]
    public void RankOneCumulativeAndShepardBoundaryKeepCompleteTables()
    {
        var line = TypedRange([[0d], [1d], [3d]], 20, 1);
        var options = new PcoaAnalysisOptions { Mode = PcoaInputMode.Raw, ShowScree = true, ShowCumulative = true, ShowShepard = true };
        var rankOne = PcoaReport.Create(PcoaApplicationService.Fit(line, options), options);
        var map = Chart(rankOne, PcoaReport.MapId);
        Assert.AreEqual(ChartAvailability.ScientificUnavailable, map.Availability);
        StringAssert.Contains(map.Diagnostic, "one positive axis");
        var cumulative = PortableWorksheetCharts.Compose(Chart(rankOne, "pcoa-cumulative"), true);
        Assert.IsNotNull(cumulative);
        Assert.AreEqual(1d, cumulative.Series.Single().X.Single());
        Assert.AreEqual(1d, cumulative.Series.Single().Y.Single());
        Assert.IsTrue(cumulative.Series.Single().Markers);

        foreach (var n in new[] { 100, 101 })
        {
            object?[][] values = Enumerable.Range(0, n).Select(i => new object?[] { (double)i, (double)(i % 7) }).ToArray();
            var report = PcoaReport.Create(PcoaApplicationService.Fit(TypedRange(values, 20, 1), options), options);
            var pairTable = report.Artifacts.OfType<OutputTableArtifact>().Single(a => a.Id == "pcoa-pairs");
            var expected = n * (n - 1) / 2;
            Assert.AreEqual(expected + 2, pairTable.RowCount);
            var shepard = Chart(report, PcoaReport.ShepardId);
            if (n == 101)
            {
                Assert.AreEqual(ChartAvailability.ScientificUnavailable, shepard.Availability);
                StringAssert.Contains(shepard.Diagnostic, "5,000");
                continue;
            }
            var native = PortableWorksheetCharts.Compose(shepard, true);
            Assert.IsNotNull(native);
            Assert.AreEqual(expected, native.Series[0].X.Length);
            for (int i = 0; i < expected; i++)
            {
                Assert.AreEqual((double)pairTable.Model.Values[i + 2, 3], native.Series[0].X[i], 1e-12);
                Assert.AreEqual((double)pairTable.Model.Values[i + 2, 4], native.Series[0].Y[i], 1e-12);
            }
            CollectionAssert.AreEqual(native.Series[1].X, native.Series[1].Y);
            Assert.AreEqual(0d, native.Series[1].X[0]);
            Assert.AreEqual(native.Series[0].X.Concat(native.Series[0].Y).Max(), native.Series[1].X[1], 1e-12);
        }
    }

    [TestMethod]
    public void ManagedWorkerMatchesDirectForAllPCoAInputModes()
    {
        var rectangle = new[] { "Raw", "Distance", "Condensed" };
        foreach (var mode in rectangle)
        {
            var options = new PcoaAnalysisOptions { Mode = Enum.Parse<PcoaInputMode>(mode), ShowPairs = true, ShowMap = true,
                ShowMatrix = PcoaMatrix.Effective, ShowVectors = true, DescriptorHeaders = false };
            object?[][] rows = options.Mode switch
            {
                PcoaInputMode.Raw => [[0d, 0d], [4d, 0d], [0d, 3d]],
                PcoaInputMode.Distance => [[0d, 1d, 3d], [1d, 0d, 1d], [3d, 1d, 0d]],
                _ => [[1d], [3d], [1d]]
            };
            if (options.Mode != PcoaInputMode.Raw) options.Correction = PcoaCorrection.Lingoes;
            var input = new PcoaRangeInputs
            {
                Data = TypedRange(rows, 20, 1), Weights = TypedRange([[1d], [2d], [1d]], 20, 5),
                Descriptors = TypedRange([[1d], [4d], [2d]], 20, 6)
            };
            var direct = MultivariateWorkerContract.Run(AnalysisIds.Pcoa, input, options, default);
            var request = MultivariateWorkerContract.Prepare(input, options);
            var managed = MultivariateWorkerContract.Compute(MultivariateWorkerContract.DecodeFragments(
                new ReadOnlySequence<byte>(System.Text.Encoding.UTF8.GetBytes(request.EncodeStandalone()))));
            var expected = direct.Artifacts.OfType<OutputTableArtifact>().ToArray();
            var actual = managed.Artifacts.OfType<OutputTableArtifact>().ToArray();
            CollectionAssert.AreEqual(expected.Select(item => item.Id).ToArray(), actual.Select(item => item.Id).ToArray());
            for (int j = 0; j < expected.Length; j++)
                CollectionAssert.AreEqual(expected[j].Model.Values.Cast<object>().ToArray(), actual[j].Model.Values.Cast<object>().ToArray());
        }
    }

    [TestMethod]
    public async Task PaneRejectsStaleWorkerRepliesAndReusesFitForLinkedPublication()
    {
        object?[][] cells = [[0d, 0d, 1d], [4d, 0d, 2d], [0d, 3d, 1d], [4d, 3d, 4d]];
        var range = TypedRange(cells.Select(r => r[..2]).ToArray(), 20, 1);
        var host = new PcoaHost { Reference = range.ToReference() };
        var transport = new WorkbookAdapterTests.Transport
        {
            ReadReference = shape => (new RangeMetadata
            {
                WorksheetId = shape.WorksheetId, WorksheetName = shape.WorksheetName, Address = shape.Address,
                StartRow = shape.StartRow, StartColumn = shape.StartColumn, RowCount = shape.RowCount, ColumnCount = shape.ColumnCount
            }, Enumerable.Range(shape.StartRow - 20, shape.RowCount).Select(row =>
                Enumerable.Range(shape.StartColumn - 1, shape.ColumnCount).Select(col => new CellReply
                { Kind = SpreadsheetCellKind.Number, NumberValue = (double)cells[row][col]!, NumberFormat = "General", TextValue = "", NativeErrorCode = "" }).ToList()).ToList())
        };
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), transport);
        var stored = new OfficePreferenceTests.Storage { Saved = PreferenceSnapshot.Defaults().ToData(), SavedForceEnglish = false };
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(stored));
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser("en-US"), preferences);
        await strings.InitializeAsync();
        using var draft = new PcoaOptionDraft();
        draft.SetMode(PcoaInputMode.Raw);
        draft.Change(options => { options.ShowScree = options.ShowCumulative = options.ShowShepard = true; });
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.Pcoa), draft, workbook, host,
            preferenceSession: preferences, strings: strings);
        state.InputReference.Edit("'Input'!A20:B23");
        state.ValueReference.Edit("'Input'!C20:C23");
        int fits = 0;
        var started = new TaskCompletionSource<WorksheetWorkerRequest>(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource<GeeBackgroundResult>(TaskCreationOptions.RunContinuationsAsynchronously);
        state.ControlledPcoaWorker = (request, _) =>
        {
            fits++;
            started.TrySetResult(request);
            return release.Task;
        };
        static GeeBackgroundResult Complete(WorksheetWorkerRequest request) =>
            new("analysis.completed", MultivariateWorkerContract.Compute(MultivariateWorkerContract.DecodeFragments(
                new ReadOnlySequence<byte>(System.Text.Encoding.UTF8.GetBytes(request.EncodeStandalone())))));

        foreach (Action interrupt in new Action[]
        {
            () => state.InputReference.Edit("'Input'!A21:B23"),
            () => state.ValueReference.Edit("'Input'!B20:B23"),
            () => state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "K9", "Different destination"),
            () => host.CheckCode = "user.selection-changed",
            () => host.ChangeDocument(),
            state.Cancel
        })
        {
            started = new(TaskCreationOptions.RunContinuationsAsynchronously);
            release = new(TaskCreationOptions.RunContinuationsAsynchronously);
            var pending = state.RunAsync();
            var signalled = await Task.WhenAny(started.Task, pending).WaitAsync(TimeSpan.FromSeconds(5));
            Assert.AreSame(started.Task, signalled, $"Dispatch {fits + 1}: {state.Code}, reads {transport.Begins}.");
            var decoded = await started.Task;
            interrupt();
            release.SetResult(Complete(decoded));
            await pending;
            Assert.IsNull(state.PreparedDocument, state.Code);
            await state.WriteAsync();
            Assert.AreEqual(0, transport.Writes, state.Code);
            host.CheckCode = "workbook.ok";
            state.InputReference.Edit("'Input'!A20:B23");
            state.ValueReference.Edit("'Input'!C20:C23");
        }

        state.ControlledPcoaWorker = (request, _) => { fits++; return Task.FromResult(Complete(request)); };
        await state.RunAsync();
        Assert.AreEqual(7, fits);
        Assert.IsNotNull(state.PreparedDocument, state.Code);
        await state.SetPcoaAxesAsync(2, 1);
        Assert.AreEqual(7, fits);
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "G9", "PCoA result");
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        var (intent, plots) = host.InspectedCharts.Last();
        var publishedIds = plots.Select(plot => plot.ArtifactId).ToArray();
        CollectionAssert.AreEqual(new[] { "pcoa-map", "pcoa-scree", "pcoa-cumulative", "pcoa-shepard" }, publishedIds,
            string.Join(", ", state.WorksheetChartDecisions.Select(decision => decision.ArtifactId + " " + decision.Diagnostic)));
        var map = plots[0].Scatter!;
        Assert.AreEqual("Positive axis 2", map.XTitle);
        var pairPlot = plots[3].Scatter!;
        CollectionAssert.AreEqual(pairPlot.Series[1].X, pairPlot.Series[1].Y);
        var tableCells = host.InspectedPlan!.Tables.Sum(table => (long)table.RowCount * table.ColumnCount);
        var total = tableCells + plots.Sum(plot => plot.Scatter?.HelperPositions ?? 0);
        Assert.IsTrue(total > tableCells);
        async Task Allow(long count)
        {
            var data = preferences.Effective.ToData();
            data.WorksheetOutputCells = count.ToString(CultureInfo.InvariantCulture);
            Assert.IsTrue(await preferences.SaveAsync(PreferenceSnapshot.Normalize(data).Snapshot));
        }
        await Allow(total - 1);
        await state.InspectAsync();
        Assert.AreEqual("pcoa.output-budget", state.Code);
        await state.WriteAsync();
        Assert.AreEqual(0, transport.Writes);
        await Allow(total);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        var current = host.InspectedCharts.Last();
        CollectionAssert.AreEqual(publishedIds, current.Plots.Select(plot => plot.ArtifactId).ToArray());
        transport.WriteReply = new WriteReply
        {
            State = OutputWriteState.Completed, Code = WriteCodes.Completed, MutationMayHaveOccurred = true,
            ConfirmedWrittenIds = current.Intent.Regions.Select(item => item.ArtifactId).ToList(),
            ConfirmationRequired = false, OverwriteApproved = null
        };
        await state.WriteAsync();
        Assert.AreEqual(1, transport.Writes, state.Code);
        Assert.AreEqual(WriteCodes.Completed, state.Code);
        Assert.AreEqual(7, fits);
    }

    [TestMethod]
    public async Task PaneValidationLocalizesPcoaFaultsAndPreservesRetryThroughDirectAndWorker()
    {
        static void Distance(PcoaOptionDraft draft) => draft.Change(options => options.Layout = PcoaInputLayout.Both);
        static void Raw(PcoaOptionDraft draft, PcoaInputLayout layout)
        {
            draft.SetMode(PcoaInputMode.Raw);
            draft.Change(options => options.Layout = layout);
        }
        object?[][] matrix = [[null, 1d, "B"], [1d, 0d, 1d], ["B", 1d, 0d]];
        var cases = new List<PcoaValidationCase>
        {
            new("blank ID", Distance, [[null, 1d, "B"], [null, 0d, 1d], ["B", 1d, 0d]], matrix, "pcoa.cell",
                "object ID, selection row 2, column 1. Enter a nonempty text, number or logical label. Worksheet row 21.",
                "identifikátor objektu, riadok výberu 2, stĺpec 1. Zadajte neprázdny textový, číselný alebo logický identifikátor. Riadok hárka 21."),
            new("heading type", Distance, [[null, "1", "B"], [1d, 0d, 1d], ["B", 1d, 0d]], matrix, "pcoa.cell",
                "column ID, selection row 1, column 2. Column and row IDs must match in the same order and type. Worksheet row 20.",
                "identifikátor stĺpca, riadok výberu 1, stĺpec 2. Identifikátory stĺpcov a riadkov sa musia zhodovať poradím aj typom. Riadok hárka 20."),
            new("blank column heading", Distance, [[null, null, "B"], [1d, 0d, 1d], ["B", 1d, 0d]], matrix, "pcoa.cell",
                "column ID, selection row 1, column 2. Enter a nonempty text, number or logical label. Worksheet row 20.",
                "identifikátor stĺpca, riadok výberu 1, stĺpec 2. Zadajte neprázdny textový, číselný alebo logický identifikátor. Riadok hárka 20."),
            new("duplicate ID", draft => Raw(draft, PcoaInputLayout.Rows),
                [[1d, 0d], ["1", 1d], [1d, 2d]], [[1d, 0d], ["1", 1d], ["Original", 2d]], "pcoa.fit",
                "Duplicate object ID at object 3.", "Duplicitný identifikátor pri objekte 3."),
            new("diagonal", Distance, [[null, 1d, "B"], [1d, 0d, 1d], ["B", 1d, 0.1d]], matrix, "pcoa.fit",
                "Distance diagonal (2, 2) must be zero.", "Vzdialenosť na diagonále (2, 2) musí byť nulová."),
            new("asymmetric", Distance, [[null, 1d, "B"], [1d, 0d, 1d], ["B", 1.25d, 0d]], matrix, "pcoa.fit",
                "Distances (1, 2) and (2, 1) disagree.", "Vzdialenosti (1, 2) a (2, 1) sa nezhodujú."),
            new("dimensions after omission", draft =>
            {
                Raw(draft, PcoaInputLayout.Columns);
                draft.Change(options => options.OmitMissing = true);
                draft.SetDimensions("2", CultureInfo.InvariantCulture);
            }, [["Position"], [0d], [null], [2d]], [["Position"], [0d], [1d], [2d]], "pcoa.fit",
                "Dimensions must be an integer from 1 to 1, all, or a fraction between zero and one.",
                "Počet rozmerov musí byť celé číslo od 1 do 1, všetky rozmery (all) alebo zlomok medzi nulou a jednotkou."),
            new("native error", Distance, [[null, 1d, "B"], [1d, 0d, "#REF!"], ["B", 1d, 0d]], matrix, "pcoa.cell",
                "distance, selection row 2, column 3. Worksheet error #REF! (). Worksheet row 21.",
                "vzdialenosť, riadok výberu 2, stĺpec 3. Chyba hárka #REF! (). Riadok hárka 21.")
        };
        foreach (var name in new[] { "Group", "Original", "Šírka (ľavá), č. 2" })
            cases.Add(new($"constant {name}", draft =>
                {
                    Raw(draft, PcoaInputLayout.Columns);
                    draft.Change(options => options.Standardize = true);
                }, [["Other", name], [0d, 7d], [1d, 7d], [2d, 7d]], [["Other", name], [0d, 7d], [1d, 9d], [2d, 8d]], "pcoa.fit",
                $"Feature {name} (selection column 2) is constant.",
                $"Znak {name} (stĺpec výberu 2) je konštantný."));

        var mismatches = new List<string>();
        foreach (var profile in cases)
        {
            double? scoreRoot = null;
            foreach (var locale in new[] { "en-US", "sk-SK" })
            {
                using var strings = await SankeyWorkflowTests.Strings(locale);
                foreach (var worker in new[] { false, true })
                {
                    object?[][] cells = profile.Valid;
                    var host = new PcoaHost { Reference = TypedRange(cells, 20, 1).ToReference() };
                    var transport = new WorkbookAdapterTests.Transport
                    {
                        ReadReference = shape => (new RangeMetadata
                        {
                            WorksheetId = shape.WorksheetId, WorksheetName = shape.WorksheetName, Address = shape.Address,
                            StartRow = shape.StartRow, StartColumn = shape.StartColumn, RowCount = shape.RowCount, ColumnCount = shape.ColumnCount
                        }, Enumerable.Range(shape.StartRow - 20, shape.RowCount).Select(row =>
                            Enumerable.Range(shape.StartColumn - 1, shape.ColumnCount).Select(col => cells[row][col] switch
                            {
                                "#REF!" => new CellReply { Kind = SpreadsheetCellKind.CellError, TextValue = "#REF!", NumberFormat = "General", NativeErrorCode = "" },
                                double number => new CellReply { Kind = SpreadsheetCellKind.Number, NumberValue = number, TextValue = "", NumberFormat = "General", NativeErrorCode = "" },
                                string label => new CellReply { Kind = SpreadsheetCellKind.Text, TextValue = label, NumberFormat = "General", NativeErrorCode = "" },
                                _ => new CellReply { Kind = SpreadsheetCellKind.Blank, TextValue = "", NumberFormat = "General", NativeErrorCode = "" }
                            }).ToList()).ToList())
                    };
                    await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), transport);
                    using var draft = new PcoaOptionDraft();
                    profile.Configure(draft);
                    draft.Change(options => options.ShowMap = false);
                    await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.Pcoa), draft, workbook, host, strings: strings);
                    int workerRequests = 0;
                    if (worker)
                        state.ControlledPcoaWorker = (request, _) =>
                        {
                            workerRequests++;
                            var decoded = MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(
                                System.Text.Encoding.UTF8.GetBytes(request.EncodeStandalone())));
                            var output = MultivariateWorkerContract.Compute(decoded);
                            return Task.FromResult(new GeeBackgroundResult("analysis.completed",
                                PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(output))));
                        };

                    var context = $"{profile.Name} {locale} {(worker ? "worker" : "direct")}";
                    await state.RunAsync();
                    Assert.AreEqual("analysis.completed", state.Code, context);
                    Assert.IsTrue(state.CanRequestWrite, context);
                    cells = profile.Invalid;
                    host.ChangeDocument();
                    await state.RunAsync();
                    Assert.AreEqual(profile.Code, state.Code, context);
                    var fault = state.MultivariateFaultMessage;
                    Assert.AreEqual(profile.English, fault, context);
                    var expected = locale == "sk-SK" ? profile.Slovak : profile.English;
                    var shown = strings.InputIssueMessage(state.Code, fault!);
                    if (!String.Equals(expected, shown, StringComparison.Ordinal))
                        mismatches.Add($"{context}: expected [{expected}], displayed [{shown}]");
                    Assert.IsFalse(state.CanRequestWrite, context);
                    await state.WriteAsync();
                    Assert.AreEqual(0, transport.Writes, context);

                    if (profile.Name == "dimensions after omission")
                        draft.SetDimensions("1", strings.Culture);
                    else
                        cells = profile.Valid;
                    host.ChangeDocument();
                    await state.RunAsync();
                    Assert.AreEqual("analysis.completed", state.Code, context);
                    Assert.IsTrue(state.CanRequestWrite, context);
                    Assert.IsNull(state.MultivariateFaultMessage);
                    if (profile.Name == "dimensions after omission")
                    {
                        var report = PcoaReportPresentation.LocalizeDocument(state.PreparedDocument!, strings);
                        var summary = report.Artifacts.OfType<OutputTableArtifact>()
                            .Single(table => table.Id == PcoaReport.SummaryId);
                        string field = locale == "sk-SK" ? "Vynechaný riadok hárka 22" : "Omitted worksheet row 22";
                        int row = Enumerable.Range(2, summary.RowCount - 2)
                            .Single(i => Equals(summary.Model.Values[i, 0], field));
                        Assert.AreEqual(locale == "sk-SK"
                            ? "znak, riadok výberu 3, stĺpec 1. Vynechaný objekt 2. Počet prázdnych znakov: 1. Prvý prázdny stĺpec výberu: 1."
                            : "feature, selection row 3, column 1. Object 2 excluded. Blank features: 1. First missing selection column: 1.",
                            summary.Model.Values[row, 1], context);
                    }
                    var spectrum = state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>()
                        .Single(table => table.Id == "pcoa-effective-spectrum");
                    var root = (double)spectrum.Model.Values[2, 1];
                    scoreRoot ??= root;
                    Assert.AreEqual(scoreRoot.Value, root, 1e-12, context);
                    Assert.AreEqual(worker ? 3 : 0, workerRequests, context);
                    Assert.AreEqual(0, transport.Writes, context);
                }
            }
        }
        Assert.AreEqual(0, mismatches.Count, string.Join(Environment.NewLine, mismatches));
    }

    private sealed record PcoaValidationCase(string Name, Action<PcoaOptionDraft> Configure,
        object?[][] Invalid, object?[][] Valid, string Code, string English, string Slovak);

    private sealed class PcoaHost() : PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true)),
        IWorksheetPrefixSourceHost
    {
        public Task<PilotReply?> PinWorksheetPrefixesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token)
        {
            Sources = sources;
            return Task.FromResult<PilotReply?>(new() { WorkbookIdentity = "pcoa-workbook", WorkbookDisplayName = "PCoA.xlsx",
                Code = "workbook.ok", SourceToken = "pcoa-source", SessionIdentity = "pcoa-session" });
        }
    }

    private static ChartDescription Chart(OutputDocument doc, string id) =>
        doc.Artifacts.OfType<OutputPlotArtifact>().Single(plot => plot.Id == id).Data.PreparedXY;

    private static SpreadsheetRangeData TypedRange(object?[][] rows, int startRow, int startColumn) => new()
    {
        Address = SpreadsheetRangeAddress.ColumnLetters(startColumn) + startRow + ":" +
            SpreadsheetRangeAddress.ColumnLetters(startColumn + rows[0].Length - 1) + (startRow + rows.Length - 1),
        WorksheetName = "Input", WorksheetId = "sheet-1", StartRow = startRow, StartColumn = startColumn,
        RowCount = rows.Length, ColumnCount = rows[0].Length,
        Rows = rows.Select(row => row.Select(c => c switch
        { double n => SpreadsheetCellValue.NumberCell(n), string t => SpreadsheetCellValue.TextCell(t),
          _ => SpreadsheetCellValue.BlankCell() }).ToList()).ToList()
    };

    private static string Packet(string operation, object?[] args) => JsonSerializer.Serialize(new { version = 1, operation, args });

    private static JsonElement Invoke(PcoaFormulaSession runtime, string operation, params object?[] args)
    {
        var request = Guid.NewGuid().ToString("N");
        using var result = JsonDocument.Parse(runtime.Dispatch(Packet(operation, args), request));
        if (!result.RootElement.TryGetProperty("offer", out var staged)) return result.RootElement.Clone();
        var key = staged.GetString()!;
        Assert.IsTrue(runtime.Accept(request, key));
        Assert.IsFalse(runtime.Accept(request, key));
        return JsonSerializer.SerializeToElement(new { version = 1, value = key });
    }
}
