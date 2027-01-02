using System.Globalization;
using BESHStatNG.Excel.Common;
using BESHStatNG.Core;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Reusable presentation preparation using Common's existing immutable preference snapshot.</summary>
internal static class OutputPlanPresentation
{
    private static readonly IReadOnlyDictionary<string, string> StepwiseReportKeys = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["Direction"] = "StepwiseReportDirection",
        ["Criterion"] = "StepwiseReportCriterion",
        ["Convention"] = "StepwiseReportConvention",
        ["Observations"] = "StepwiseReportObservations",
        ["Excluded rows"] = "StepwiseReportExcludedRows",
        ["Final parameters"] = "StepwiseReportFinalParameters",
        ["Upper terms"] = "StepwiseReportUpperTerms",
        ["Protected terms"] = "StepwiseReportProtectedTerms",
        ["Initial terms"] = "StepwiseReportInitialTerms",
        ["Final formula"] = "StepwiseReportFinalFormula",
        ["Fit attempts"] = "StepwiseReportFitAttempts",
        ["Cache hits"] = "StepwiseReportCacheHits",
        ["Accepted moves"] = "StepwiseReportAcceptedMoves",
        ["Stopped"] = "StepwiseReportStopped",
        ["Working sample"] = "StepwiseReportWorkingSample",
        ["Fixed inflation formula"] = "StepwiseReportInflationFormula",
        ["Fixed NB dispersion"] = "StepwiseReportFixedDispersion",
        ["Fixed Power exponent"] = "StepwiseReportFixedPower",
        ["Omitted trace entries"] = "StepwiseReportOmittedTrace",
        ["Step"] = "StepwiseReportStep",
        ["Action"] = "StepwiseReportAction",
        ["Term"] = "StepwiseReportTerm",
        ["Term IDs"] = "StepwiseReportTermIds",
        ["Model"] = "StepwiseReportModel",
        ["df change"] = "StepwiseReportDegrees",
        ["Score"] = "StepwiseReportScore",
        ["Score change"] = "StepwiseReportScoreChange",
        ["Statistic"] = "StepwiseReportStatistic",
        ["Status"] = "StepwiseReportStatus",
        ["Start"] = "StepwiseReportStart",
        ["Stay"] = "StepwiseReportStay",
        ["Add"] = "StepwiseReportAdd",
        ["Drop"] = "StepwiseReportDrop",
        ["Available"] = "StepwiseReportAvailable",
        ["Protected term."] = "StepwiseReportProtected",
        ["Required by a retained term."] = "StepwiseReportHierarchy",
        ["NoImprovement"] = "StepwiseReportNoImprovement",
        ["NoLegalMoves"] = "StepwiseReportNoLegalMoves",
        ["Every compared model uses the same ordered rows and roles."] = "StepwiseReportSameRows",
        ["Adjusted R-squared"] = "StepwiseAdjustedRSquared",
        ["Whole-term partial F or likelihood-ratio test"] = "StepwiseReportPartialTest",
        ["Maximize adjusted R-squared"] = "StepwiseReportMaxAdjusted",
        ["Minimize negative twice the fitted log likelihood plus penalty. Count all estimable free parameters. NB2 and ZIP comparisons are local."] = "StepwiseReportIcs",
        ["AICc requires n > K + 1."] = "StepwiseReportAiccSize",
        ["The criterion is undefined, including zero RSS or unavailable likelihood."] = "StepwiseReportCriterionUndefined",
        ["A regular finite fit is required for a nested test."] = "StepwiseReportFiniteNested",
        ["The estimation cohort changed."] = "StepwiseReportCohortChanged",
        ["The move did not change rank in the expected direction."] = "StepwiseReportRankUnchanged",
        ["The larger fit is worse than its nested reduced fit."] = "StepwiseReportNestedReversal",
        ["The nested test is undefined."] = "StepwiseReportNestedUndefined",
        ["Two-way interactions"] = "StepwiseReportPairs",
        ["Three-way interactions"] = "StepwiseReportTriples",
        ["Polynomial terms"] = "StepwiseReportPowers",
        ["Maximum degree"] = "StepwiseDegree",
        ["Generation pool"] = "StepwisePool",
        ["Generated candidate count"] = "StepwiseReportGenerationCount",
        ["Generated candidates"] = "StepwiseGenerated",
        ["Hierarchical block entry"] = "StepwiseReportBlock",
        ["Upper effect count"] = "StepwiseReportEffectCount",
        ["On"] = "StepwiseReportOn",
        ["Off"] = "StepwiseReportOff",
        ["Add block"] = "StepwiseReportAddBlock",
        ["Added terms"] = "StepwiseReportAddedTerms",
        ["Added term IDs"] = "StepwiseReportAddedIds",
        ["Proposal"] = "StepwiseReportProposal",
        ["Blocked"] = "StepwiseReportBlocked",
        ["Evaluated"] = "StepwiseReportEvaluated",
        ["Unavailable"] = "StepwiseReportUnavailable",
        ["Model selection"] = "StepwiseTitle",
        ["Accepted selection path"] = "StepwiseReportPathTitle",
        ["Considered moves"] = "StepwiseReportTraceTitle",
        ["Report table"] = "StepwiseContinuationTable",
        ["Table row"] = "StepwiseContinuationRow",
        ["Table column"] = "StepwiseContinuationColumn",
        ["Text part"] = "StepwiseContinuationPart",
        ["Continued text"] = "StepwiseContinuationText",
    };

    internal static OutputDocument LocalizeStepwise(OutputDocument document, OfficeStrings? strings)
    {
        if (strings?.Culture.TwoLetterISOLanguageName != "sk" ||
            !document.Artifacts.Any(item => item.Id == "regression-selection-warning")) return document;
        return new OutputDocument(document.Artifacts.Select(item =>
        {
            if (item is OutputDiagnosticArtifact { Code: "regression.selection.exploratory" } warning)
                return new OutputDiagnosticArtifact(warning.Id, warning.Severity, warning.Code, strings["StepwiseWarning"], warning.FieldPath);
            if (item is not OutputTableArtifact table) return item;
            var captionKey = table.Id switch
            {
                "table-regression-selection" => "StepwiseTitle",
                "table-regression-selection-path" => "StepwiseReportPathTitle",
                "table-regression-selection-trace" => "StepwiseReportTraceTitle",
                RegressionSelectionReport.ContinuationId => "StepwiseContinuationTitle",
                _ => null
            };
            if (captionKey is null) return item;
            var summary = table.Id == "table-regression-selection";
            var model = table.Model;
            var cells = (object?[,])model.Values.Clone();
            var omittedEntries = 0;
            var caption = strings[captionKey];
            cells[0, 0] = caption;
            for (var row = model.TitleRows; row < table.RowCount - model.FooterRows; row++)
            {
                if (summary)
                {
                    if (cells[row, 0] is string label)
                    {
                        cells[row, 0] = TranslateStepwiseLabel(label, strings);
                        if (label == "Direction" && cells[row, 1] is string direction) cells[row, 1] = strings["Stepwise" + direction];
                        if (label == "Criterion" && cells[row, 1] is string criterion) cells[row, 1] = LocalizeCriterion(criterion, strings);
                        if (label is "Convention" or "Stopped" or "Working sample") cells[row, 1] = TranslateStepwiseLabel(cells[row, 1], strings);
                        if (label is "Two-way interactions" or "Three-way interactions" or "Polynomial terms" or "Hierarchical block entry")
                            cells[row, 1] = TranslateStepwiseLabel(cells[row, 1], strings);
                        if (label == "Omitted trace entries" && cells[row, 1] is int count) omittedEntries = count;
                    }
                }
                else if (row < model.TitleRows + model.HeaderTopRows)
                {
                    for (var col = 0; col < table.ColumnCount; col++) cells[row, col] = TranslateStepwiseLabel(cells[row, col], strings);
                }
                else if (table.Id == RegressionSelectionReport.ContinuationId)
                {
                    cells[row, 0] = TranslateStepwiseLabel(cells[row, 0], strings);
                }
                else
                {
                    cells[row, 1] = TranslateStepwiseLabel(cells[row, 1], strings);
                    cells[row, 12] = cells[row, 12] is string reason && reason.StartsWith("Requires ", StringComparison.Ordinal)
                        ? strings.Format("StepwiseReportRequires", reason["Requires ".Length..])
                        : TranslateStepwiseLabel(cells[row, 12], strings);
                    if (table.ColumnCount > 15) cells[row, 15] = TranslateStepwiseLabel(cells[row, 15], strings);
                }
            }
            for (var row = table.RowCount - model.FooterRows; row < table.RowCount; row++)
            {
                for (var col = 0; col < table.ColumnCount; col++)
                {
                    if (Equals(cells[row, col], RegressionSelection.InferenceWarning)) cells[row, col] = strings["StepwiseWarning"];
                    else if (Equals(cells[row, col], RegressionSelectionReport.BlockWarning)) cells[row, col] = strings["StepwiseReportBlockWarning"];
                    else if (Equals(cells[row, col], RegressionSelectionReport.ContinuationNotice)) cells[row, col] = strings["StepwiseContinuationNotice"];
                    else if (omittedEntries > 0 && cells[row, col] is string text &&
                        text.StartsWith(omittedEntries.ToString(CultureInfo.InvariantCulture) + " further trace entries ", StringComparison.Ordinal))
                        cells[row, col] = strings.Format("StepwiseReportOmittedDetail", omittedEntries);
                }
            }
            var localized = new ResultTableOutputModel(cells, model.HeaderTopRows, model.HeaderLeftColumns, model.FooterRows,
                model.PvalueColumns, model.TitleRows, model.IsResultTable, model.PvalueCells);
            return new OutputTableArtifact(table.Id, localized, caption);
        }));
    }

    internal static string LocalizeStepwiseFailure(string message, IReadOnlyList<AnalysisFault> faults, OfficeStrings strings)
    {
        if (strings.Culture.TwoLetterISOLanguageName != "sk") return message;

        const string stopPrefix = "regression.selection.stop.";
        const string reasonPrefix = "regression.selection.reason.";
        var stop = faults.FirstOrDefault(fault => fault.Code.StartsWith(stopPrefix, StringComparison.Ordinal));
        var stopCode = stop?.Code[stopPrefix.Length..];
        if (stopCode is null)
        {
            // Previous worker payloads carry only the technical message.
            const string legacy = "Stepwise comparison incomplete (";
            var end = message.StartsWith(legacy, StringComparison.Ordinal)
                ? message.IndexOf(").", legacy.Length, StringComparison.Ordinal) : -1;
            if (end < 0) return message;
            stopCode = message[legacy.Length..end];
        }
        var key = stopCode switch
        {
            "InvalidStart" => "StepwiseReportInvalidStart",
            "IncompleteNeighborhood" => "StepwiseReportIncompleteNeighborhood",
            "FitBudget" => "StepwiseReportFitBudget",
            "StepLimit" => "StepwiseReportStepLimit",
            "Cycle" => "StepwiseReportCycle",
            _ => "StepwiseFailureIncomplete"
        };
        var parts = new List<string> { strings[key] };
        if (stopCode is "FitBudget" or "StepLimit" &&
            int.TryParse(stop?.Message, NumberStyles.None, CultureInfo.InvariantCulture, out var limit))
            parts.Add(strings.Format("StepwiseFailureLimit", limit));

        foreach (var reason in faults.Where(fault => fault.Code.StartsWith(reasonPrefix, StringComparison.Ordinal)))
        {
            var label = reason.FieldPath == "options.selection.start" ? strings["StepwiseReportStart"] : reason.Message;
            var reasonKey = "StepwiseFailure." + reason.Code[reasonPrefix.Length..];
            var detail = strings[reasonKey];
            parts.Add(strings.Format("StepwiseFailureCandidate", label,
                detail == reasonKey ? strings["StepwiseFailure.fit.unavailable"] : detail));
        }
        return string.Join(" ", parts);
    }

    // The Debug and production WASM globalization payload can lack Slovak numeric conventions.
    private static readonly NumberFormatInfo SlovakStepwiseNumbers = new() { NumberDecimalSeparator = "," };

    private static object LocalizeCriterion(string criterion, OfficeStrings strings)
    {
        const string custom = "Custom k = ", threshold = "Entry ", removal = ", removal ";
        if (criterion.StartsWith(custom, StringComparison.Ordinal) &&
            double.TryParse(criterion.AsSpan(custom.Length), NumberStyles.Float, CultureInfo.InvariantCulture, out var penalty))
            return strings.Format("StepwiseReportCustomValue", penalty.ToString("R", SlovakStepwiseNumbers));
        if (criterion.StartsWith(threshold, StringComparison.Ordinal))
        {
            var separator = criterion.IndexOf(removal, StringComparison.Ordinal);
            if (separator > threshold.Length &&
                double.TryParse(criterion.AsSpan(threshold.Length, separator - threshold.Length), NumberStyles.Float, CultureInfo.InvariantCulture, out var enter) &&
                double.TryParse(criterion.AsSpan(separator + removal.Length), NumberStyles.Float, CultureInfo.InvariantCulture, out var remove))
                return strings.Format("StepwiseReportThresholdValues",
                    enter.ToString("R", SlovakStepwiseNumbers), remove.ToString("R", SlovakStepwiseNumbers));
        }
        return TranslateStepwiseLabel(criterion, strings) ?? criterion;
    }

    private static object? TranslateStepwiseLabel(object? value, OfficeStrings strings) =>
        value is string text && StepwiseReportKeys.TryGetValue(text, out var key) ? strings[key] : value;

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
        document = PcoaReportPresentation.LocalizeDocument(RocReportPresentation.LocalizeDocument(document, strings), strings);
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
