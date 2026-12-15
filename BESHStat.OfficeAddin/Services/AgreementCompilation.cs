using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record AgreementAdmission(SpreadsheetAnalysisInput? Input, IReadOnlyList<InputIssue> Issues,
    IReadOnlyList<InputIssue> SkippedObservations, AgreementInputPreview? Preview);

internal static class AgreementCompilation
{
    internal static AgreementAdmission Compile(IReadOnlyList<SpreadsheetRangeData> snapshots, AgreementOptionDraft draft,
        SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy unexpected, CancellationToken token)
    {
        if (draft is PassingBablokOptionDraft)
        {
            var selection = new SpreadsheetRangeSetData
            {
                Ranges = snapshots.ToList(),
                SelectionId = snapshots[0].SelectionRevision
            };
            var joined = SpreadsheetSelectionTransport.JoinColumns(selection, SpreadsheetAreaAlignment.PhysicalIntersection);
            if (!joined.Success) return new(null, Project(joined.Validation.Issues), [], null);
            var grouped = snapshots.Count == 3;
            var prepared = AgreementPairPreparation.PreparePassingBablok(joined.Data,
                new AgreementPairRoles(0, 1, grouped ? 2 : null), header, unexpected, cancellation: token);
            var input = prepared.Data;
            return new(input, Project(joined.Validation.Issues.Concat(prepared.Validation.Issues)),
                Project(input?.SkippedDetails ?? []), input is null ? null : new(
                    input.Records.Count, input.Pairs.Count,
                    input.Records.Where(row => !row.PairIndex.HasValue).Select(row => row.Reference.Origin.WorksheetRow).ToArray(),
                    grouped ? [input.ReferenceName, input.TestName, input.KeyName] : [input.ReferenceName, input.TestName],
                    "AgreementPairs", grouped ? "PassingBablokGrouped" : "PassingBablokClassical"));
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
