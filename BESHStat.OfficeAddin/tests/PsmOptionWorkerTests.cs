using System.Buffers;
using System.Globalization;
using System.Resources;
using System.Text;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.CausalInference;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class PsmOptionWorkerTests
{
    [TestMethod]
    [DataRow("en", "0.25", "Caliper width (inclusive)")]
    [DataRow("sk", "0,25", "Tolerancia vzdialenosti (vrátane hranice)")]
    public void DecimalOptionAndEditorLocaleRoundTripInValidatedWorkerRequest(string culture, string width, string label)
    {
        var draft = new PsmOptionDraft(0.05)
        {
            Treatment = "1", ScoreMethod = PsmScoreMethod.Supplied, Score = "3", Covariates = "2",
            CaliperScale = PsmCaliperScale.RawPropensityScore, IncludeOverlap = false
        };
        draft.SetCaliper(width, CultureInfo.GetCultureInfo(culture));
        Assert.IsTrue(draft.IsValid);
        Assert.AreEqual(width, draft.CaliperText(CultureInfo.GetCultureInfo(culture)));
        var selected = draft.Capture(false, culture);
        var worker = PsmWorkerContract.Prepare(Source(), selected, validateOnly: true);
        var decoded = PsmWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(worker.EncodeStandalone())));
        Assert.IsTrue(decoded.ValidateOnly);
        Assert.AreEqual(culture, decoded.Options.Culture);
        Assert.AreEqual(0.25, decoded.Options.Caliper);
        Assert.AreEqual(SpreadsheetHeaderMode.None, decoded.Options.Header);
        CollectionAssert.AreEqual(new[] { 1 }, decoded.Options.Covariates);
        Assert.AreEqual(0, PsmWorkerContract.Compute(decoded).Artifacts.Count);

        var resources = new ResourceManager(culture == "sk"
            ? "BESHStat.OfficeAddin.Resources.PsmSlovak" : "BESHStat.OfficeAddin.Resources.Psm", typeof(PsmOptionDraft).Assembly);
        Assert.AreEqual(label, resources.GetString("Caliper", CultureInfo.InvariantCulture));
        draft.Reset();
        var defaults = draft.Capture(true, culture);
        Assert.AreEqual(PsmScoreMethod.LogisticRegression, defaults.ScoreMethod);
        Assert.AreEqual(PsmCaliperScale.None, defaults.CaliperScale);
        Assert.IsNull(defaults.Caliper);
    }

    [TestMethod]
    public void ValidationOnlyRefusesOutOfBoundsProbabilityWithSlovakCellLocation()
    {
        var range = Source();
        range.Rows[1][2] = SpreadsheetCellValue.NumberCell(1.0);
        var options = new PsmAnalysisOptions
        {
            Header = SpreadsheetHeaderMode.None, ScoreMethod = PsmScoreMethod.Supplied, ScoreColumn = 2,
            Culture = "sk"
        };
        var request = new PsmWorkerRequest(1, range, options, true);
        var artifact = PsmWorkerContract.Compute(request).Artifacts.OfType<OutputDiagnosticArtifact>().Single();
        Assert.AreEqual(OutputDiagnosticSeverity.Fault, artifact.Severity);
        Assert.AreEqual("psm.score-range", artifact.Code);
        StringAssert.Contains(artifact.Message, "Riadok / stĺpec 12/4");
    }

    private static SpreadsheetRangeData Source() => new()
    {
        Address = "B11:D12", WorksheetName = "Data", WorkbookName = "Fixture.xlsx",
        StartRow = 11, StartColumn = 2, RowCount = 2, ColumnCount = 3,
        Rows = [
            [SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(4), SpreadsheetCellValue.NumberCell(.5)],
            [SpreadsheetCellValue.NumberCell(0), SpreadsheetCellValue.NumberCell(6), SpreadsheetCellValue.NumberCell(.25)]
        ]
    };
}
