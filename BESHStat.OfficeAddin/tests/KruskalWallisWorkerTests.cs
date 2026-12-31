using System.Buffers;
using System.Text;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.nonparametric;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class KruskalWallisWorkerTests
{
    private static KruskalWallisWorkerInput Request(KruskalWallisPostHocMethod method = KruskalWallisPostHocMethod.ConoverIman)
    {
        double[][] groups = [[1, 1, 2, 2, 3], [2, 3, 3, 4], [4, 5, 6, 6, 7, 9], [7, 8, 8, 9, 10]];
        string[] names = ["A", "B", "C", "D"];
        var sources = groups.SelectMany((group, i) => group.Select((_, j) =>
            new UnivariateObservationSource(i, j, j + 1, i + 1, j + 2, i + 1, "book", "sheet", "Data", "A1:D7")));
        return KruskalWallisWorkerContract.Capture(new SourcedGroupedNumericData(names, groups, sources, names),
            new KruskalWallisAnalysisOptions {
                PostHoc = new(method, method == KruskalWallisPostHocMethod.Dscf ? null : KruskalWallisAdjustment.Bonferroni),
                IncludeBoxPlot = true, IncludeDescriptive = true, Homogeneity = HomogeneityMethods.All
            });
    }

    [TestMethod]
    public async Task KruskalWorksheetWorkerPagedReceiptPreservesOptionsMetricsAndPlotProvenance()
    {
        var request = Request();
        var staged = KruskalWallisWorkerContract.Prepare(request);
        var fragments = new List<string>();
        await staged.SendAsync((page, _) => { fragments.Add(page); return Task.CompletedTask; }, CancellationToken.None);
        string operation = Guid.NewGuid().ToString("N");
        for (int i = 0; i < fragments.Count; i++) Assert.IsTrue(GeeWorkerEntry.AppendGeeInput(i, fragments[i]));
        int count = GeeWorkerEntry.FinishWorksheetInput(fragments.Count, operation, staged.Workflow);
        Assert.IsTrue(count > 3);
        var wire = await CompetingRiskResultPages.ReadAsync(count,
            i => ValueTask.FromResult(GeeWorkerEntry.TakeWorksheetResultPage(i)),
            CompetingRiskResultPages.WorksheetReceiptId, operation, workflow: staged.Workflow);
        var (output, metrics) = KruskalWallisWorkerContract.ReadCompleted(wire, request);
        Assert.AreEqual(4, metrics.Count);
        Assert.AreEqual(0.001118647562292249, metrics.Single(kv => kv.Key == AnalysisMetricNames.TieCorrectedPValue).Value, 1e-12);
        var tables = output.Artifacts.OfType<OutputTableArtifact>().ToArray();
        Assert.AreEqual(5, tables.Length);
        Assert.AreEqual("P-value (tie-corrected)", tables[0].Model.Values[6, 0]);
        Assert.AreEqual(0.00009750555885527855, (double)tables[1].Model.Values[6, 9], 1e-13);
        Assert.AreEqual(20, output.Artifacts.OfType<OutputPlotArtifact>().Single().Data.Sources.Count);
        Assert.ThrowsException<FormatException>(() => KruskalWallisWorkerContract.ReadCompleted(wire, Request()));
        Assert.ThrowsException<FormatException>(() => KruskalWallisWorkerContract.ReadCompleted(output, request));
    }

    [TestMethod]
    public void KruskalWorksheetWorkerValidatesIdentityOptionsAndCancellation()
    {
        var request = Request(KruskalWallisPostHocMethod.Dscf);
        KruskalWallisWorkerInput Decode(KruskalWallisWorkerInput value) =>
            KruskalWallisWorkerContract.Decode(new ReadOnlySequence<byte>(
                Encoding.UTF8.GetBytes(KruskalWallisWorkerContract.Prepare(value).EncodeStandalone())));
        CollectionAssert.AreEqual(request.GroupKeys, Decode(request).GroupKeys);
        Assert.ThrowsException<JsonException>(() => Decode(request with { GroupKeys = ["A", "A", "C", "D"] }));
        Assert.ThrowsException<JsonException>(() => Decode(request with { Adjustment = KruskalWallisAdjustment.Holm }));
        Assert.ThrowsException<JsonException>(() => Decode(request with { Sources = [request.Sources[0], request.Sources[0]] }));
        using var cancel = new CancellationTokenSource();
        cancel.Cancel();
        Assert.ThrowsException<OperationCanceledException>(() => KruskalWallisWorkerContract.Compute(request, cancel.Token));
    }
}
