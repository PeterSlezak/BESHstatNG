using System.Buffers;
using System.Globalization;
using System.Resources;
using System.Text;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.CausalInference;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class PsmCorrectionOptionWorkerTests
{
    [TestMethod]
    [DataRow("en", "0.10", "Refit the model after trimming")]
    [DataRow("sk", "0,10", "Znovu odhadnúť model po orezaní")]
    public void ExpandedModelAndExactEligibilityRoundTripThroughTheWorker(string cultureName, string lower, string refitLabel)
    {
        using var draft = new PsmOptionDraft(.05)
        {
            Covariates = "2,3", Categorical = "3", Exact = "4", IncludeDesignMatrix = true,
            Method = PsmBackendRunMethod.StandardSubclassification, Estimand = PsmEstimand.ATM,
            CommonSupport = PsmCommonSupportMode.DropOutsideOverlapRange
        };
        var culture = CultureInfo.GetCultureInfo(cultureName);
        var source = ModelSource();
        draft.CaptureReferenceLevels(source, false, culture);
        CollectionAssert.AreEquivalent(new[] { "Žilina=prvá; A", "Bratislava" }, draft.ReferenceSuggestions(2).ToArray());
        draft.SetReferenceLevel(2, "Žilina=prvá; A");
        draft.AddTerm(PsmModelTermKind.Polynomial);
        draft.ChangeTerm(draft.Terms[0] with { Columns = "2", Degree = "3" });
        draft.AddTerm(PsmModelTermKind.Interaction);
        draft.ChangeTerm(draft.Terms[1] with { Columns = "3,2" });
        draft.SetLowerTrim(lower, culture);
        Assert.IsTrue(draft.CanRefit);
        Assert.IsFalse(draft.RefitAfterTrimming);
        draft.RefitAfterTrimming = true;

        var selected = RoundTrip(source, draft.Capture(false, cultureName));
        Assert.AreEqual(PsmEstimand.ATM, selected.Options.Estimand);
        Assert.AreEqual(PsmCommonSupportMode.DropOutsideOverlapRange, selected.Options.CommonSupport);
        Assert.AreEqual(0.10, selected.Options.LowerTrim);
        Assert.IsTrue(selected.Options.RefitAfterTrimming);
        Assert.IsTrue(selected.Options.IncludeDesignMatrix);
        CollectionAssert.AreEqual(new[] { 3 }, selected.Options.ExactColumns);
        Assert.AreEqual("Žilina=prvá; A", selected.Options.CategoryReferences.Single().Level);
        Assert.AreEqual(2, selected.Options.CategoryReferences.Single().Column);
        Assert.AreEqual(3, selected.Options.AdditionalTerms[0].Degree);
        CollectionAssert.AreEqual(new[] { 1 }, selected.Options.AdditionalTerms[0].Columns);
        Assert.AreEqual(PsmModelTermKind.Interaction, selected.Options.AdditionalTerms[1].Kind);
        CollectionAssert.AreEqual(new[] { 1, 2 }, selected.Options.AdditionalTerms[1].Columns);
        Assert.AreEqual(0, PsmWorkerContract.Compute(selected).Artifacts.Count);

        var resources = new ResourceManager(cultureName == "sk"
            ? "BESHStat.OfficeAddin.Resources.PsmSlovak" : "BESHStat.OfficeAddin.Resources.Psm", typeof(PsmOptionDraft).Assembly);
        Assert.AreEqual(refitLabel, resources.GetString("Refit", CultureInfo.InvariantCulture));
        draft.InvalidateInput();
        Assert.AreEqual(0, draft.ReferenceSuggestions(2).Count);
        Assert.AreEqual("Žilina=prvá; A", draft.ReferenceLevel(2));
        draft.Reset();
        Assert.AreEqual(0, draft.Terms.Count);
        Assert.AreEqual("", draft.ReferenceLevel(2));
        Assert.AreEqual(PsmCommonSupportMode.None, draft.CommonSupport);
        Assert.IsFalse(draft.IncludeDesignMatrix);
    }

    [TestMethod]
    public void SuppliedOrientationIsExplicitWithoutReactivatingFittedScoreOptions()
    {
        using var draft = new PsmOptionDraft(.05) { Intercept = false, Standardize = false };
        draft.SetLowerTrim("0.10", CultureInfo.InvariantCulture);
        draft.RefitAfterTrimming = true;
        draft.AddTerm(PsmModelTermKind.Polynomial);
        draft.ScoreMethod = PsmScoreMethod.Supplied;
        draft.SuppliedProbabilityArm = PsmSuppliedProbabilityArm.OriginalTreated;
        draft.Score = "5";
        draft.Reverse = true;
        draft.Method = PsmBackendRunMethod.WeightingOnly;
        draft.CommonSupport = PsmCommonSupportMode.DropOutsideOverlapRange;

        var selected = RoundTrip(ModelSource(), draft.Capture(false, "en")).Options;
        Assert.AreEqual(PsmSuppliedProbabilityArm.OriginalTreated, selected.SuppliedProbabilityArm);
        Assert.IsTrue(selected.ReverseTreatment);
        Assert.AreEqual(PsmCommonSupportMode.DropOutsideOverlapRange, selected.CommonSupport);
        Assert.AreEqual(0, selected.AdditionalTerms.Length);
        Assert.IsFalse(selected.RefitAfterTrimming);
        Assert.IsTrue(selected.Intercept);
        Assert.IsTrue(selected.Standardize);
        draft.Reset();
        Assert.AreEqual(PsmSuppliedProbabilityArm.FinalTreated, draft.SuppliedProbabilityArm);
    }

    [TestMethod]
    public void DuplicateTermsAndOversizedTypedRequestsAreRefused()
    {
        using var draft = new PsmOptionDraft(.05) { Covariates = "2,3" };
        draft.AddTerm(PsmModelTermKind.Interaction);
        draft.ChangeTerm(draft.Terms[0] with { Columns = "2,3" });
        draft.AddTerm(PsmModelTermKind.Interaction);
        draft.ChangeTerm(draft.Terms[1] with { Columns = "3,2" });
        Assert.AreEqual("TermsError", draft.ErrorKey);
        draft.RemoveTerm(draft.Terms[1].Id);
        var options = draft.Capture(false, "en");
        options.AdditionalTerms = Enumerable.Repeat(options.AdditionalTerms.Single(), 65).ToArray();
        Assert.ThrowsException<JsonException>(() => PsmWorkerContract.Prepare(ModelSource(), options));
    }

    [TestMethod]
    public void ConstrainedOptimalWorkerRetainsThePhysicalZeroDistancePair()
    {
        var source = MixedChartPublicationTests.Worksheet(11, 1,
            [["Treatment", "Covariate", "Probability", "Subject"], [1, 1, .25, "T1"],
             [1, 2, .375, "T2"], [0, 3, .375, "C1"], [0, 4, .875, "C2"]]);
        using var draft = new PsmOptionDraft(.05)
        {
            Method = PsmBackendRunMethod.OptimalPairMatching, ScoreMethod = PsmScoreMethod.Supplied,
            Covariates = "2", Score = "3", Id = "4", CaliperScale = PsmCaliperScale.RawPropensityScore
        };
        draft.SetCaliper("0,25", CultureInfo.GetCultureInfo("sk"));
        var request = PsmWorkerContract.Prepare(source, draft.Capture(true, "sk"));
        var decoded = PsmWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));
        var output = PsmWorkerContract.Compute(decoded);
        var pairs = output.Artifacts.OfType<OutputTableArtifact>().Single(artifact => artifact.Id == "psm-pairs");
        Assert.AreEqual(13, pairs.ValueAt(2, 1));
        Assert.AreEqual(14, pairs.ValueAt(2, 2));
        Assert.AreEqual("T2", pairs.ValueAt(2, 3));
        Assert.AreEqual("C1", pairs.ValueAt(2, 4));
        Assert.AreEqual(0.0, pairs.ValueAt(2, 5));
        Assert.IsFalse(output.Artifacts.Any(artifact => artifact.Id == "psm-effect"));
    }

    [TestMethod]
    public void WorkerUsesExactTupleIdentityAndReadableRowLabels()
    {
        var source = MixedChartPublicationTests.Worksheet(11, 1,
            [["Treatment", "X", "Score", "Exact1", "Exact2"], [1, 1, .2, "A | B", "C"],
             [0, 2, .8, "A | B", "C"], [1, 3, .8, "A", "B | C"], [0, 4, .2, "A", "B | C"]]);
        var options = new PsmAnalysisOptions
        {
            ExactColumns = [3, 4], ScoreMethod = PsmScoreMethod.Supplied, ScoreColumn = 2,
            Caliper = .10, CaliperScale = PsmCaliperScale.RawPropensityScore, Culture = "sk"
        };
        foreach (var method in new[] { PsmBackendRunMethod.StandardNearestNeighbor, PsmBackendRunMethod.OptimalPairMatching })
        {
            options.Method = method;
            options.Caliper = .10;
            var refused = RunWorksheet(source, options);
            Assert.AreEqual("psm.no-matches", refused.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Code);
            options.Caliper = .70;
            var output = RunWorksheet(source, options);
            var pairs = output.Artifacts.OfType<OutputTableArtifact>().Single(artifact => artifact.Id == "psm-pairs");
            var links = new[] { 2, 3 }.ToDictionary(row => (int)pairs.ValueAt(row, 1)!, row => (int)pairs.ValueAt(row, 2)!);
            Assert.AreEqual(13, links[12]);
            Assert.AreEqual(15, links[14]);
            Assert.AreEqual(.60, (double)pairs.ValueAt(2, 5)!, 1e-12);
            Assert.AreEqual(.60, (double)pairs.ValueAt(3, 5)!, 1e-12);
            var audit = output.Artifacts.OfType<OutputTableArtifact>().Single(artifact => artifact.Id == "psm-audit");
            Assert.AreEqual("\"A | B\" | \"C\"", audit.ValueAt(2, 13));
            Assert.AreEqual("\"A\" | \"B | C\"", audit.ValueAt(4, 13));
        }
    }

    [TestMethod]
    public void WorkerReportsCorrectedAipwUncertaintyAndLocalizedWithholding()
    {
        var source = MixedChartPublicationTests.Worksheet(11, 1,
            [["Treatment", "X", "Score", "Outcome"], [1, -1, .5, 7], [1, -1, .5, 9], [1, 1, .5, 9],
             [1, 1, .5, 7], [0, -1, .5, 4], [0, -1, .5, 6], [0, 1, .5, 4], [0, 1, .5, 6]]);
        var options = new PsmAnalysisOptions
        {
            Method = PsmBackendRunMethod.WeightingOnly, ScoreMethod = PsmScoreMethod.Supplied,
            ScoreColumn = 2, OutcomeColumn = 3, Covariates = [1], Culture = "sk"
        };
        var result = RunWorksheet(source, options);
        var table = result.Artifacts.OfType<OutputTableArtifact>().Single(artifact => artifact.Id == "psm-aipw");
        var se = Math.Sqrt(4.0 / 7.0);
        Assert.AreEqual(3.0, (double)table.ValueAt(2, 2)!, 1e-12);
        Assert.AreEqual(se, (double)table.ValueAt(2, 3)!, 1e-12);
        Assert.AreEqual(3.0 - 1.95996398454005 * se, (double)table.ValueAt(2, 4)!, 1e-12);
        Assert.AreEqual(3.0 + 1.95996398454005 * se, (double)table.ValueAt(2, 5)!, 1e-12);
        Assert.IsTrue(result.Artifacts.Any(artifact => artifact.Id == "psm-effect"));

        options.ScoreMethod = PsmScoreMethod.LogisticRegression;
        result = RunWorksheet(source, options);
        table = result.Artifacts.OfType<OutputTableArtifact>().Single(artifact => artifact.Id == "psm-aipw");
        Assert.AreEqual(3.0, (double)table.ValueAt(2, 2)!, 1e-12);
        for (var c = 3; c <= 5; c++) Assert.IsNull(table.ValueAt(2, c));
        Assert.IsTrue(result.Artifacts.OfType<OutputDiagnosticArtifact>().Any(artifact =>
            artifact.Message.Contains("Pri rozšírenom vážení s odhadnutými", StringComparison.Ordinal)));
    }

    private static OutputDocument RunWorksheet(SpreadsheetRangeData source, PsmAnalysisOptions options)
    {
        var request = PsmWorkerContract.Prepare(source, options);
        return PsmWorkerContract.Compute(PsmWorkerContract.DecodeFragments(
            new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone()))));
    }

    private static PsmWorkerRequest RoundTrip(SpreadsheetRangeData source, PsmAnalysisOptions options)
    {
        var request = PsmWorkerContract.Prepare(source, options, validateOnly: true);
        return PsmWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));
    }

    private static SpreadsheetRangeData ModelSource() => new()
    {
        Address = "B11:F26", WorksheetName = "Data", WorkbookName = "Fixture.xlsx",
        StartRow = 11, StartColumn = 2, RowCount = 16, ColumnCount = 5,
        Rows = Enumerable.Range(0, 16).Select(i => new List<SpreadsheetCellValue>
        {
            SpreadsheetCellValue.NumberCell(i % 2), SpreadsheetCellValue.NumberCell(i - 8),
            SpreadsheetCellValue.TextCell(i % 4 < 2 ? "Žilina=prvá; A" : "Bratislava"),
            SpreadsheetCellValue.TextCell(i < 8 ? "A" : "B"), SpreadsheetCellValue.NumberCell(.20 + .03 * i)
        }).ToList()
    };
}
