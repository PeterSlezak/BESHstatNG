using BESHStatNG.Core.Agreement;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record AgreementAdmission(SpreadsheetAnalysisInput? Input, IReadOnlyList<InputIssue> Issues,
    IReadOnlyList<InputIssue> SkippedObservations, AgreementInputPreview? Preview);

internal static class AgreementCompilation
{
    internal static AgreementAdmission Compile(IReadOnlyList<SpreadsheetRangeData> snapshots, AgreementOptionDraft draft,
        SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy unexpected, CancellationToken token)
    {
        if (draft is not IccOptionDraft)
        {
            if (draft is BlandAltmanOptionDraft { Mode: RepeatedBlandAltmanMode.SimplePairs } && snapshots.Count == 3)
            {
                var subject = SpreadsheetSelectionTransport.Capture(snapshots[2]);
                if (!subject.Success) return new(null, Project(subject.Validation.Issues), [], null);
                snapshots = snapshots.Take(2).ToArray();
            }
            var selection = new SpreadsheetRangeSetData
            {
                Ranges = snapshots.ToList(),
                SelectionId = snapshots[0].SelectionRevision
            };
            var pointwise = draft is DemingOptionDraft { RequiresStandardDeviations: true };
            var joined = pointwise ? SpreadsheetSelectionTransport.JoinPointwiseDemingColumns(selection)
                : SpreadsheetSelectionTransport.JoinColumns(selection, SpreadsheetAreaAlignment.PhysicalIntersection);
            if (!joined.Success) return new(null, Project(joined.Validation.Issues), [], null);
            var grouped = snapshots.Count == 3;
            var roles = new AgreementPairRoles(0, 1, grouped ? 2 : null);
            var prepared = draft switch
            {
                DemingOptionDraft when pointwise => AgreementPairPreparation.PreparePointwiseDeming(joined.Data, header, unexpected, token),
                DemingOptionDraft => AgreementPairPreparation.PrepareNumeric(joined.Data, roles, header,
                    SpreadsheetIncompleteObservationPolicy.Skip, unexpected, cancellation: token),
                BlandAltmanOptionDraft blandOptions => AgreementPairPreparation.PrepareBlandAltman(joined.Data, roles, header, unexpected, blandOptions.Mode, token),
                KappaOptionDraft => KappaApplicationService.PrepareRatings(joined.Data, roles, header, token),
                LinOptionDraft => AgreementPairPreparation.PrepareNumeric(joined.Data, roles, header,
                    SpreadsheetIncompleteObservationPolicy.Skip, unexpected, cancellation: token),
                _ => AgreementPairPreparation.PreparePassingBablok(joined.Data, roles, header, unexpected, cancellation: token)
            };
            var input = prepared.Data;
            var issues = Project(joined.Validation.Issues.Concat(prepared.Validation.Issues));
            if (draft is DemingOptionDraft or BlandAltmanOptionDraft or LinOptionDraft && input is { Pairs.Count: < 3 })
                return new(null, [.. issues, new InputIssue("agreement.too-few", "observations", 0, 0, 0, 0, SpreadsheetValidationSeverity.Error)
                    { Message = "This analysis requires at least three eligible paired observations." }], [], null);
            if (draft is BlandAltmanOptionDraft bland && input is not null)
            {
                try
                {
                    BlandAltmanApplicationService.ValidateDesign(input, (BlandAltmanAnalysisOptions)bland.Snapshot(), token);
                }
                catch (SpreadsheetInputValidationException ex)
                {
                    return new(null, [.. issues, .. Project(ex.Report.Issues)], Project(input.SkippedDetails), null);
                }
                catch (ArgumentException ex)
                {
                    return new(null, [.. issues, new InputIssue("agreement.design", "observations", 0, 0, 0, 0, SpreadsheetValidationSeverity.Error)
                        { Message = ex.Message }], Project(input.SkippedDetails), null);
                }
            }
            if (input is not null && draft is LinOptionDraft or KappaOptionDraft)
            {
                try
                {
                    if (draft is KappaOptionDraft kappa)
                        KappaApplicationService.ValidateDesign(input, (KappaAnalysisOptions)kappa.Snapshot(), token);
                    else
                        LinApplicationService.ValidateDesign(input, token);
                }
                catch (SpreadsheetInputValidationException ex)
                {
                    return new(null, [.. issues, .. Project(ex.Report.Issues)], Project(input.SkippedDetails), null);
                }
                catch (ArgumentException ex)
                {
                    return new(null, [.. issues, new InputIssue("agreement.design", "observations", 0, 0, 0, 0, SpreadsheetValidationSeverity.Error)
                        { Message = ex.Message }], Project(input.SkippedDetails), null);
                }
            }
            var hint = draft switch {
                DemingOptionDraft => "DemingPairs",
                BlandAltmanOptionDraft => "BlandAltmanPairs",
                KappaOptionDraft => "KappaPairs",
                LinOptionDraft => "LinPairs",
                _ => grouped ? "PassingBablokGrouped" : "PassingBablokClassical"
            };
            return new(input, issues,
                Project(input?.SkippedDetails ?? []), input is null ? null : new(
                    input.Records.Count, input.Pairs.Count,
                    input.Records.Where(row => !row.PairIndex.HasValue).Select(row => row.Reference.Origin.WorksheetRow).ToArray(),
                    grouped ? [input.ReferenceName, input.TestName, input.KeyName] : [input.ReferenceName, input.TestName],
                    "AgreementPairs", hint));
        }

        var icc = (IccOptionDraft)draft;
        var captured = SpreadsheetSelectionTransport.Capture(snapshots[0]);
        if (!captured.Success) return new(null, Project(captured.Validation.Issues), [], null);
        var preparedIcc = AgreementIccPreparation.PrepareWorksheet(captured.Data,
            Enumerable.Range(0, snapshots[0].ColumnCount).ToArray(), icc.OneWay, header, unexpected, cancellation: token);
        var iccInput = preparedIcc.Data;
        return new(iccInput, Project(preparedIcc.Validation.Issues), Project(iccInput?.SkippedDetails ?? []),
            iccInput is null ? null : new(iccInput.Subjects.Count, iccInput.AdmittedSubjects.Count,
                iccInput.Subjects.Where(subject => !subject.Included).Select(subject => subject.Measurements[0].Origin.WorksheetRow).ToArray(),
                iccInput.Raters, "AgreementSubjects", icc.OneWay ? "IccOneWayHint" : "IccTwoWayHint"));
    }

    private static InputIssue[] Project(IEnumerable<SpreadsheetValidationIssue> issues) => issues.Select(issue =>
        new InputIssue(issue.Code, issue.FieldPath, issue.SelectedRow, issue.SelectedColumn,
            issue.WorksheetRow, issue.WorksheetColumn, issue.Severity) { Message = issue.Message }).ToArray();
}
