using System.Globalization;
using BESHStatNG.Core.parametric;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class MultivariateOfficeTests
{
    [TestMethod]
    public void NavigationExposesOneTypedRoutePerMethodWithCanonicalHelp()
    {
        var navigation = new AnalysisNavigationCatalog();
        var registry = new AnalysisEditorRegistry();
        var menu = new AnalysisNavigationMenu(navigation, registry);
        Assert.IsTrue(menu.TryGetGroup("Multivariate Analysis", out var group));
        var selectable = group!.Methods.Where(method => method.CanEdit).ToArray();
        CollectionAssert.AreEquivalent(new[] { AnalysisIds.Pca, AnalysisIds.Hotelling, AnalysisIds.CorrespondenceAnalysis,
            AnalysisIds.MultipleCorrespondenceAnalysis, AnalysisIds.KMeans, AnalysisIds.HierarchicalClustering,
            AnalysisIds.FactorAnalysis, AnalysisIds.DiscriminantAnalysis }, selectable.Select(m => m.AnalysisId!).ToArray());
        using var state = new AnalysisNavigationState(navigation, registry, menu);
        var commands = new OfficeCommandRegistry(menu);
        Assert.IsTrue(commands.TryGet("method.CorrespondenceAnalysis", out var caCommand));
        Assert.AreEqual(OfficeCommandCapability.MethodEditor, caCommand!.Capability);
        Assert.AreEqual(2, caCommand.Sources.Count);
        foreach (var category in new[] { "Multivariate Analysis", "Contingency Table Analysis" })
        {
            Assert.IsTrue(state.SelectGroup(category));
            Assert.IsTrue(state.Select(AnalysisIds.CorrespondenceAnalysis));
            Assert.IsInstanceOfType<CorrespondenceOptionDraft>(state.Editor!.Draft);
        }
        foreach (var method in selectable)
        {
            Assert.IsTrue(navigation.TryGet(method.AnalysisId, out var descriptor));
            var inputOnly = method.AnalysisId == AnalysisIds.DiscriminantAnalysis;
            Assert.AreEqual(inputOnly ? 0 : 1, AnalysisHandlerRegistry.All.Count(handler => handler.AnalysisId == method.AnalysisId));
            if (inputOnly)
            {
                Assert.AreEqual(AnalysisAvailability.InputReviewInCommon, descriptor!.Availability);
                Assert.AreEqual(AnalysisOutputKinds.None, descriptor.OutputKinds);
                Assert.IsNull(descriptor.LegacyKind);
                Assert.IsTrue(state.SelectGroup("Multivariate Analysis"));
                Assert.IsTrue(state.Select(method.AnalysisId));
                Assert.IsInstanceOfType<DiscriminantInputOptionDraft>(state.Editor!.Draft);
                Assert.IsTrue(commands.TryGet("method." + method.Key, out var command));
                Assert.AreEqual(OfficeCommandCapability.MethodEditor, command!.Capability);
            }
            Assert.IsTrue(registry.Supports(descriptor!));
            Assert.AreEqual(GeneratedMethodMetadata.GetByKey(method.Key).HelpUrl, descriptor!.HelpUrl);
        }
        var factor = AnalysisCatalog.GetById(AnalysisIds.FactorAnalysis);
        Assert.AreEqual(AnalysisAvailability.ImplementedInCommon, factor.Availability);
        CollectionAssert.AreEqual(new[] { typeof(SpreadsheetRangeData) }, factor.InputTypes.ToArray());
        Assert.AreEqual(typeof(FactorInputAnalysisOptions), factor.OptionsType);
        Assert.IsTrue(factor.OutputKinds.HasFlag(AnalysisOutputKinds.ChartDocument));
        Assert.AreEqual(AnalysisIds.DiscriminantAnalysis, AnalysisCatalog.InputReviews.Single().Id);
        Assert.IsTrue(state.Select(AnalysisIds.FactorAnalysis));
        Assert.IsInstanceOfType<FactorInputOptionDraft>(state.Editor!.Draft);
    }

    [TestMethod]
    public void SlovakDecimalsAndResetPreservePcaAndHotellingDefaults()
    {
        var culture = CultureInfo.GetCultureInfo("sk");
        using var hotelling = new HotellingOptionDraft(new());
        hotelling.Mode = HotellingMeanTestMode.Paired;
        hotelling.SetLocalAlpha("0,025", culture);
        Assert.IsTrue(hotelling.IsValid);
        Assert.AreEqual(.025, ((HotellingAnalysisOptions)hotelling.Snapshot()).Alpha);
        Assert.AreEqual("0,025", hotelling.LocalAlpha(culture));
        hotelling.SetLocalAlpha("1,1", culture);
        Assert.IsFalse(hotelling.IsValid);
        hotelling.Reset();
        var defaults = (HotellingAnalysisOptions)hotelling.Snapshot();
        Assert.AreEqual(HotellingMeanTestMode.Independent, defaults.Mode);
        Assert.AreEqual(.05, defaults.Alpha);

        using var pca = new PcaOptionDraft(new());
        pca.SetRetention(MultivariatePcaRetention.Variance);
        pca.SetThreshold("90,01", culture);
        pca.Variables = "2, 1";
        pca.Label = 3;
        var options = (PcaAnalysisOptions)pca.Snapshot();
        Assert.AreEqual(90.01, options.VariancePercent);
        CollectionAssert.AreEqual(new[] { 1, 0 }, options.NumericColumnIndices!.ToArray());
        Assert.AreEqual(2, options.LabelColumnIndex);
        pca.Variables = "1, 1";
        Assert.IsFalse(pca.IsValid);
        pca.Reset();
        Assert.AreEqual(MultivariatePcaRetention.Eigenvalue, ((PcaAnalysisOptions)pca.Snapshot()).Retention);
        Assert.AreEqual("1", pca.LocalThreshold(culture));
    }

    [TestMethod]
    public void RetainedWorkerPcaReportReprojectsOnlyCharts()
    {
        var rows = new[] { new[] { 1d, 9 }, [3d, 8], [5d, 10], [7d, 12], [9d, 11] };
        var first = new SpreadsheetRangeData
        {
            WorkbookId = "book", WorksheetId = "sheet", WorksheetName = "Fixture", Address = "C9:D13",
            StartRow = 9, StartColumn = 3, RowCount = 5, ColumnCount = 2,
            Rows = rows.Select(row => row.Select(value => SpreadsheetCellValue.NumberCell(value)).ToList()).ToList()
        };
        var request = new MultivariateWorkerRequest(GeeWorkerContract.Version, SpreadsheetHeaderMode.None, first, null,
            new PcaWorkerOptions(true, MultivariatePcaRetention.Fixed, 1, 2, 80, -1, -1, null, true), null);
        var original = MultivariateWorkerContract.Compute(request);
        var scores = original.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == PcaReport.ScoreTableId);
        Assert.AreEqual(4, scores.ColumnCount);
        var switched = PcaReport.ReprojectPlots(original, 2, 1);
        Assert.AreEqual(2, PcaReport.RetainedComponentCount(switched));
        CollectionAssert.AreEqual(original.Artifacts.OfType<OutputTableArtifact>().ToArray(),
            switched.Artifacts.OfType<OutputTableArtifact>().ToArray());
        ChartSeries Series(OutputDocument document)
        {
            var plot = document.Artifacts.OfType<OutputPlotArtifact>().Single(item => item.ReferenceKey == PcaReport.ScorePlotId);
            return ChartDocumentProjection.Capture("test", [plot]).Charts.Single().Series.Single();
        }
        var originalSeries = Series(original);
        var switchedSeries = Series(switched);
        Assert.AreEqual(ChartConnection.Disconnected, switchedSeries.Connection);
        for (int i = 0; i < originalSeries.Points.Count; i++)
        {
            Assert.AreEqual(originalSeries.Points[i].ObservationKey, switchedSeries.Points[i].ObservationKey);
            Assert.AreEqual(originalSeries.Points[i].X, switchedSeries.Points[i].Y);
            Assert.AreEqual(originalSeries.Points[i].Y, switchedSeries.Points[i].X);
        }
        Assert.AreEqual(0d, switchedSeries.Points[2].X!.Value, 1e-14);
        Assert.AreEqual(0d, switchedSeries.Points[2].Y!.Value, 1e-14);
    }
}
