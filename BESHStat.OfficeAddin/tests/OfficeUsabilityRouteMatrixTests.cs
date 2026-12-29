using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class OfficeUsabilityRouteMatrixTests
{
    public static IEnumerable<object[]> PublicIds => AnalysisCatalog.All
        .Where(method => method.Id is not (AnalysisIds.Pca or AnalysisIds.Hotelling or AnalysisIds.CorrespondenceAnalysis
            or AnalysisIds.MultipleCorrespondenceAnalysis or AnalysisIds.KMeans or AnalysisIds.HierarchicalClustering))
        .Select(method => new object[] { method.Id });

    [TestMethod]
    [DynamicData(nameof(PublicIds))]
    public async Task EveryPublicRouteKeepsTwoTypedHandlersAndRefusesUnverifiedInputAndOutput(string analysisId)
    {
        var method = AnalysisCatalog.GetById(analysisId);
        var routes = AnalysisHandlerRegistry.All.Where(handler => handler.AnalysisId == analysisId).ToArray();
        Assert.AreEqual(2, routes.Length, analysisId);
        CollectionAssert.AreEquivalent(method.InputTypes.ToArray(), routes.Select(handler => handler.InputType).ToArray());
        Assert.IsTrue(routes.All(handler => handler.OptionsType == method.OptionsType));
        await RefusesUnverifiedInputAndOutput(method);
    }

    [TestMethod]
    [DataRow(AnalysisIds.Pca, "multivariate.matrix.v1", typeof(SpreadsheetRangeData))]
    [DataRow(AnalysisIds.Hotelling, "multivariate.matrix-pair.v1", typeof(SpreadsheetRangeSetData))]
    [DataRow(AnalysisIds.CorrespondenceAnalysis, "multivariate.contingency.v1", typeof(SpreadsheetRangeData))]
    [DataRow(AnalysisIds.MultipleCorrespondenceAnalysis, "multivariate.categories.v1", typeof(SpreadsheetRangeData))]
    [DataRow(AnalysisIds.KMeans, "multivariate.clustering.v1", typeof(SpreadsheetRangeSetData))]
    [DataRow(AnalysisIds.HierarchicalClustering, "multivariate.clustering.v1", typeof(SpreadsheetRangeSetData))]
    public async Task MatrixRouteKeepsItsSingleTypedHandlerAndRefusesUnverifiedInputAndOutput(
        string analysisId, string inputSchema, Type inputType)
    {
        var method = AnalysisCatalog.GetById(analysisId);
        Assert.AreEqual(inputSchema, method.InputSchemaId);
        CollectionAssert.AreEqual(new[] { inputType }, method.InputTypes.ToArray());
        var route = AnalysisHandlerRegistry.All.Single(handler => handler.AnalysisId == analysisId);
        Assert.AreEqual(inputType, route.InputType);
        Assert.AreEqual(method.OptionsType, route.OptionsType);
        await RefusesUnverifiedInputAndOutput(method);
    }

    private static async Task RefusesUnverifiedInputAndOutput(IAnalysisDescriptor method)
    {
        var analysisId = method.Id;
        var editor = new AnalysisEditorRegistry().Create(method);
        Assert.IsNotNull(editor, analysisId);
        using var draft = editor.Draft;
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        await using var workbook = new AnalysisPilotTests.Workbook(new()) { ReadCode = "input.invalid-selection" };
        var host = new AnalysisPilotTests.Host
        {
            CaptureCode = "input.invalid-selection",
            ResolveReply = _ => new() { Code = "input.invalid-reference" }
        };
        await using var state = new AnalysisPilotState(method, draft, workbook, host, preferenceSession: preferences);
        state.InputReference.Edit("Input!A1");
        state.CategoryReference.Edit("Input!A1");
        state.ValueReference.Edit("Input!B1");
        if (state.IsHotelling)
        {
            state.FirstPairedReference.Edit("Input!A1:B6");
            state.SecondPairedReference.Edit("Input!C1:D6");
        }
        Assert.IsTrue(state.Supported, analysisId);
        if (state.IsScalarInput || state.EnteredCategoricalInput) draft.SetAlpha("0");
        await state.RunAsync();
        var automatic = state.Code;
        Assert.AreNotEqual("analysis.completed", automatic, analysisId);
        Assert.IsFalse(state.Busy, analysisId);
        await state.ValidateAsync();
        var explicitPreview = state.Code;
        Assert.IsFalse(state.Busy, analysisId);
        await state.WriteResultsAsync();
        Assert.IsFalse(state.CanRequestWrite, analysisId);
        Assert.AreEqual(0, host.Inspections, analysisId);
        Assert.AreEqual(0, workbook.Writes, analysisId);
        Console.WriteLine($"ROUTE_MATRIX {analysisId} [{string.Join(", ", method.InputTypes.Select(type => type.Name))}] " +
            $"Run={automatic}, Validate={explicitPreview}, Write={state.Code}, inspections=0, mutations=0");
    }
}
