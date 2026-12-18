using BESHStatNG.Excel.Common;
using BESHStatNG.Core;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Reusable presentation preparation using Common's existing immutable preference snapshot.</summary>
internal static class OutputPlanPresentation
{
    public static OfficeOutputPlan Prepare(OutputDocument document, SpreadsheetOutputTarget target, double alpha, PreferenceSnapshot preferences)
    {
        return Prepare(document, target, alpha, preferences, false);
    }
    public static OfficeOutputPlan Prepare(OutputDocument document, SpreadsheetOutputTarget target, double alpha, PreferenceSnapshot preferences, bool allowPortableErrors)
    {
        document = WithRegressionWarnings(document);
        var semantic = OutputSemanticPlanner.Create(document, preferences.CreateDisplaySettings(), alpha);
        var layout = OutputLayoutPlanner.Create(document, target, new OutputLayoutOptions(), semanticPlan: semantic);
        return allowPortableErrors ? OfficeOutputPlanAdapter.PrepareWithPortableErrors(document, semantic, layout, autoFit: false)
            : OfficeOutputPlanAdapter.Prepare(document, semantic, layout, autoFit: false);
    }

    private static OutputDocument WithRegressionWarnings(OutputDocument document)
    {
        if (!document.Artifacts.Any(item => item.Id is "table-regression-diagnostic-rows" or "table-regression-new-predictions"))
            return document;
        var warnings = document.Artifacts.OfType<OutputDiagnosticArtifact>()
            .Where(item => item.Severity == OutputDiagnosticSeverity.Warning).ToArray();
        if (warnings.Length == 0) return document;
        var values = new object[warnings.Length + 1, 2];
        values[0, 0] = "Warning"; values[0, 1] = "Details";
        for (var i = 0; i < warnings.Length; i++)
        {
            values[i + 1, 0] = warnings[i].Code;
            values[i + 1, 1] = warnings[i].Message;
        }
        return new OutputDocument(document.Artifacts.Append(new OutputTableArtifact("table-regression-warnings",
            new ResultTableOutputModel(values, headerTopRows: 1), "Regression output warnings")));
    }
}
