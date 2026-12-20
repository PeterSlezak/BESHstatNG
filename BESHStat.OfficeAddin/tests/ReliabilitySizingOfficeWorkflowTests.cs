using System.Globalization;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class ReliabilitySizingOfficeWorkflowTests
{
    [DataTestMethod]
    [DataRow(AnalysisIds.SampleSizeIcc, 39, .901760214815, "icc-nondefault")]
    [DataRow(AnalysisIds.SampleSizeBlandAltman, 1184, .529873418294, "bland-altman-nondefault")]
    public async Task WritesNondefaultDesignAfterInspect(string id, int expected, double achieved, string capture)
    {
        var descriptor = AnalysisCatalog.GetById(id);
        var icc = id == AnalysisIds.SampleSizeIcc;
        using var draft = Draft(descriptor);
        var culture = CultureInfo.GetCultureInfo("sk-SK");
        draft.SetLocalizedAlpha("0,01", culture);
        if (icc)
        {
            draft.SetField("nullIcc", "0,45", culture);
            draft.SetField("alternativeIcc", "0,70", culture);
            draft.SetField("observationsPerSubjectValue", "5", culture);
            draft.SetLocalizedBeta("0,10", culture);
        }
        else
        {
            draft.SetField("sdDifference", "3,4", culture);
            draft.SetField("desiredHalfWidth", "0,53", culture);
            draft.SetField("loaMultiplier", "2,5758", culture);
            Assert.IsFalse(draft.UsesPower);
            Assert.IsNull(draft.TargetPower);
            Assert.ThrowsException<InvalidOperationException>(() => draft.SetLocalizedBeta("0,20", culture));
        }

        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        var host = new SampleSizeOfficeWorkflowTests.ScalarHost();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.ValidateAsync();
        var request = state.ValidatedSampleSizeRequest;
        Assert.IsNotNull(request, state.Code);
        Assert.IsFalse(request.AlphaWasDefaulted);
        Assert.AreEqual(.01, request.Alpha);
        Assert.AreEqual(icc ? .10 : (double?)null, request.Beta);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var completed = state.PreparedDocument!;
        var tables = completed.Artifacts.OfType<OutputTableArtifact>().ToArray();
        Assert.AreEqual(2, tables.Length);
        Assert.AreEqual(icc ? 7 : 6, tables[0].Model.Values.GetLength(0));
        Assert.AreEqual(expected, tables[1].Model.Values[2, 1]);
        var achievementRow = icc ? 6 : 5;
        Assert.AreEqual(achieved, (double)tables[1].Model.Values[achievementRow, 1], 8e-12);
        var wire = PortableOutputCodec.WriteDocument(completed);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        var forged = tables[1].Model;
        forged.Values[achievementRow, 1] = icc ? .89 : .531;
        Assert.ThrowsException<ArgumentException>(() =>
            PortableOutputCodec.WriteDocument(new OutputDocument([tables[0], new OutputTableArtifact(tables[1].Id, forged)])));
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        Assert.AreSame(completed, state.PreparedDocument);
        Assert.AreEqual(OutputOccupancy.Empty, state.Inspection?.State, state.Code);
        await state.WriteResultsAsync();
        Assert.AreEqual(WriteCodes.Completed, state.Code);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(0, workbook.Reads);
        Assert.IsFalse(workbook.Plan!.Tables.SelectMany(table => table.Cells).Any(cell => cell.IsPValue));
        var resultTable = workbook.Plan.Tables[1].Cells;
        var countLabel = resultTable.Single(cell => cell.Value.TextValue == (icc ? "Required subjects" : "Required complete pairs"));
        Assert.AreEqual((double)expected,
            resultTable.Single(cell => cell.Row == countLabel.Row && cell.Column == countLabel.Column + 1).Value.NumberValue);
        await state.WriteResultsAsync();
        Assert.AreEqual(1, workbook.Writes);
        if (Environment.GetEnvironmentVariable("BESHSTAT_RELIABILITY_SIZING_CAPTURES") is { Length: > 0 } directory)
        {
            Directory.CreateDirectory(directory);
            File.WriteAllText(Path.Combine(directory, capture + ".json"),
                JsonSerializer.Serialize(new { method = request.Method.ToString(), document = wire, plan = workbook.Plan, intent = workbook.Intent },
                    new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
        }
        draft.Reset();
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanWrite);
        Assert.AreEqual(icc ? .2 : (double?)null, draft.Compile().Request!.Beta);
    }

    [DataTestMethod]
    [DataRow("2.5")]
    [DataRow("536870913")]
    public async Task IccRejectsFractionalOrOverflowingMeasurementsDuringValidation(string value)
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizeIcc);
        using var draft = Draft(descriptor);
        draft.SetField("observationsPerSubjectValue", value, CultureInfo.InvariantCulture);
        var host = new SampleSizeOfficeWorkflowTests.ScalarHost();
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.ValidateAsync();
        if (value == "536870913")
        {
            // The held overflow case is within the corrected degrees-of-freedom domain.
            Assert.IsNotNull(state.ValidatedSampleSizeRequest);
            await state.RunAsync();
            Assert.AreEqual("analysis.completed", state.Code);
            await state.InspectAsync();
            await state.WriteResultsAsync();
            Assert.AreEqual(WriteCodes.Completed, state.Code);
            Assert.AreEqual(1, workbook.Writes);
            Assert.AreEqual(14, state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>().Last().Model.Values[2, 1]);
            Capture("icc-wide-df", state, workbook);
            return;
        }
        Assert.AreEqual("input.validation-failed", state.Code);
        Assert.IsNull(state.ValidatedSampleSizeRequest);
        Assert.AreEqual(0, host.ContextReads);
        await state.RunAsync();
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public async Task PrecisionRefusesTheInheritedSubnormalTransitionAndRetiresConsent()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizeBlandAltman);
        using var draft = Draft(descriptor);
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, new SampleSizeOfficeWorkflowTests.ScalarHost());
        await state.ValidateAsync();
        await state.RunAsync();
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        draft.SetField("sdDifference", "1e-323", CultureInfo.InvariantCulture);
        draft.SetField("desiredHalfWidth", "1e-323", CultureInfo.InvariantCulture);
        await state.ValidateAsync();
        var request = state.ValidatedSampleSizeRequest!;
        var corrected = SampleSizeWorkflow.Prepare(request);
        Assert.IsTrue(corrected.Success);
        Assert.AreEqual(15, corrected.Data.Fields[0].Value);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsTrue(state.CanInspect);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        await state.WriteResultsAsync();
        Assert.AreEqual(WriteCodes.Completed, state.Code);
        Assert.AreEqual(1, workbook.Writes);
        Capture("bland-altman-subnormal", state, workbook);
        var tables = state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>().ToArray();
        var forged = tables[1].Model;
        forged.Values[5, 1] = "Unavailable at this numeric scale";
        Assert.ThrowsException<ArgumentException>(() =>
            PortableOutputCodec.WriteDocument(new OutputDocument([tables[0], new OutputTableArtifact(tables[1].Id, forged)])));
    }

    [TestMethod]
    public async Task UndisplayableLoAWidthWritesCountAndDiagnosticInTheSameTwoTables()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizeBlandAltman);
        using var draft = Draft(descriptor);
        var culture = CultureInfo.InvariantCulture;
        draft.SetField("sdDifference", "5e-324", culture);
        draft.SetField("desiredHalfWidth", "5e-324", culture);
        draft.SetField("loaMultiplier", "0.0001", culture);
        draft.SetLocalizedAlpha("0.5", culture);
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, new SampleSizeOfficeWorkflowTests.ScalarHost());
        await state.ValidateAsync();
        await state.RunAsync();
        var rows = state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>().Last().Model.Values;
        Assert.AreEqual(3, rows[2, 1]);
        Assert.AreEqual("Unavailable at this numeric scale", rows[5, 1]);
        await state.InspectAsync();
        await state.WriteResultsAsync();
        Assert.AreEqual(WriteCodes.Completed, state.Code);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(2, workbook.Plan!.Tables.Count);
        Capture("bland-altman-rounded-width", state, workbook);
    }

    private static void Capture(string name, AnalysisPilotState state, AnalysisPilotTests.Workbook workbook)
    {
        var directory = Environment.GetEnvironmentVariable("BESHSTAT_RELIABILITY_SIZING_CAPTURES");
        if (string.IsNullOrEmpty(directory)) return;
        Directory.CreateDirectory(directory);
        var wire = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        File.WriteAllText(Path.Combine(directory, name + ".json"),
            JsonSerializer.Serialize(new { method = state.PreparedDocument.Artifacts.OfType<OutputTableArtifact>().First().Model.Values[1, 1], document = wire, plan = workbook.Plan, intent = workbook.Intent },
                new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
    }

    private static SampleSizeOptionDraft Draft(IAnalysisDescriptor descriptor) =>
        (SampleSizeOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
}
