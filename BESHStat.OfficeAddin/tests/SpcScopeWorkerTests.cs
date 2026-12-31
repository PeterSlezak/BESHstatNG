using System.Buffers;
using System.Text;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class SpcScopeWorkerTests
{
    [TestMethod]
    public void SpcWorkerRetainsScopedAuditAndLocalizesMultivariateWarningsWithoutChangingLabels()
    {
        var source = MixedChartPublicationTests.Worksheet(11, 3,
            [["Mean", "Variable", "Scope", "Label", "Reason"], [0, 0, "", "None", ""], [1, 2, "odhad", "Yes", "Reason"]]);
        using var draft = new SpcOptionDraft(new SpcWorksheetOptions(true)
        {
            ExclusionScopeColumn = 3, LabelColumn = 4, ExclusionReasonColumn = 5, CovarianceRidge = 0.1, ControlAlpha = 0.25,
            ParameterSource = BESHStatNG.Core.StatisticalProcessControl.SpcParameterSource.UseHistoricalParameters,
            HistoricalMean = [0, 0], HistoricalCovariance = [[1, 0], [0, 1]]
        });
        var sk = Compute(source, draft.Capture(true, "sk"));
        var en = Compute(source, draft.Capture(true, "en"));
        var warnings = Table(sk, "spc-summary-3");
        Assert.AreEqual("Upozornenia viacrozmerného regulačného diagramu", warnings.ValueAt(0, 0));
        StringAssert.Contains((string)warnings.ValueAt(2, 1)!, "0.1-násobku priemerného rozptylu");
        var data = Table(sk, "spc-chart-data");
        Assert.AreEqual("Zdrojové riadky", data.ValueAt(1, 1));
        Assert.AreEqual("Yes", data.ValueAt(3, 2));
        Assert.AreEqual(Table(en, "spc-chart-data").ValueAt(3, 5), data.ValueAt(3, 5));
        Assert.AreEqual("Hotellingovo T² je mimo regulačných medzí.", Table(sk, "spc-signals").ValueAt(2, 10));
        Assert.AreEqual("Reason", Table(sk, "spc-exclusion-scopes").ValueAt(2, 6));
        var covariance = sk.Artifacts.OfType<OutputTableArtifact>().Single(item =>
            Equals(item.ValueAt(0, 0), "Kovariančná matica procesu"));
        Assert.AreEqual("Mean", covariance.ValueAt(1, 1));
        Assert.AreEqual("Variable", covariance.ValueAt(1, 2));
    }

    [TestMethod]
    public void SpcWorkerRefusesInvalidPointScopeWithLocalizedWorksheetCell()
    {
        var source = MixedChartPublicationTests.Worksheet(11, 3, [["X", "Scope"], [0, "none?"], [1, ""]]);
        var options = new SpcWorksheetOptions { ExclusionScopeColumn = 2, Culture = "sk" };
        foreach (var validationOnly in new[] { true, false })
        {
            var report = Compute(source, options, validationOnly, AnalysisIds.ControlCharts);
            var fault = report.Artifacts.OfType<OutputDiagnosticArtifact>().Single();
            Assert.AreEqual(OutputDiagnosticSeverity.Fault, fault.Severity);
            Assert.AreEqual("spc-exclusion-scope", fault.Code);
            StringAssert.Contains(fault.Message, "Riadok hárka 12, stĺpec 4");
            Assert.IsFalse(report.Artifacts.OfType<OutputTableArtifact>().Any());
        }
    }

    private static OutputDocument Compute(SpreadsheetRangeData source, SpcWorksheetOptions options,
        bool validationOnly = false, string method = AnalysisIds.MultivariateControlCharts)
    {
        var request = SpcWorkerContract.Prepare(method, source, options, validationOnly);
        var decoded = SpcWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));
        Assert.AreEqual(options.ExclusionScopeColumn, decoded.Options.ExclusionScopeColumn);
        return SpcWorkerContract.Compute(decoded);
    }

    private static OutputTableArtifact Table(OutputDocument document, string id) =>
        document.Artifacts.OfType<OutputTableArtifact>().Single(item => item.Id == id);
}
