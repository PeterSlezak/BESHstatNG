using BESHStatNG.Excel.Common;
using BESHStatNG.Core;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Reusable presentation preparation using Common's existing immutable preference snapshot.</summary>
internal static class OutputPlanPresentation
{
    internal static OutputDocument LocalizeZipWarning(OutputDocument document, string message)
    {
        return new OutputDocument(document.Artifacts.Select(item =>
        {
            if (item is not OutputTableArtifact { Id: "zip.warnings" } table) return item;
            var model = table.Model;
            for (var row = 1; row < table.RowCount; row++)
            {
                if (!Equals(model.Values[row, 0], ZeroInflatedPoissonResult.ConvergenceLimitationCode)) continue;
                model.Values[row, 1] = message;
                return new OutputTableArtifact(table.Id, model, table.Caption);
            }
            return item;
        }));
    }

    public static OfficeOutputPlan Prepare(OutputDocument document, SpreadsheetOutputTarget target, double alpha, PreferenceSnapshot preferences)
    {
        return Prepare(document, target, alpha, preferences, false);
    }
    public static OfficeOutputPlan Prepare(OutputDocument document, SpreadsheetOutputTarget target, double alpha, PreferenceSnapshot preferences, bool allowPortableErrors)
        => Prepare(document, target, alpha, preferences, allowPortableErrors, out _);

    public static OfficeOutputPlan Prepare(OutputDocument document, SpreadsheetOutputTarget target, double alpha,
        PreferenceSnapshot preferences, bool allowPortableErrors, out WorksheetOutputPrefix prefix, OfficeStrings? strings = null,
        long correspondenceStart = 0, string? correspondencePlot = null, CancellationToken cancellation = default)
    {
        document = RocReportPresentation.LocalizeDocument(document, strings);
        document = WorksheetOutputPrefix.ExcelProbabilities(WithRegressionWarnings(document));
        var maximum = WorksheetCellPolicy.Office(preferences).Output.Remaining;
        if (correspondencePlot is not null)
            prefix = WorksheetOutputPrefix.CreateCorrespondenceChartWindow(document, target, maximum, correspondencePlot, cancellation: cancellation);
        else if (document.Artifacts.OfType<OutputTableArtifact>().Any(table => table.IsCompact))
            prefix = WorksheetOutputPrefix.CreateCorrespondenceWindow(document, target, maximum, correspondenceStart, cancellation: cancellation);
        else
            prefix = WorksheetOutputPrefix.Create(document, target, maximum);
        document = prefix.Document;
        var semantic = OutputSemanticPlanner.Create(document, preferences.CreateDisplaySettings(), alpha);
        return OfficeOutputPlanAdapter.PrepareWorksheetPrefix(prefix, semantic, allowPortableErrors);
    }

    private static OutputDocument WithRegressionWarnings(OutputDocument document)
    {
        if (document.Artifacts.OfType<OutputTableArtifact>().Any(table => table.Id == "zip.warnings"))
            return document;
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
