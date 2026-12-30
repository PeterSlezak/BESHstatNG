using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record CorrespondenceInputDiagnostic(int Rows, int Columns, long? InputAllowance,
    long RetainedPositions, bool HasRowLabels, bool Captured = false)
{
    internal long RequestedPositions => (long)Rows * Columns;
    internal long CompletePositions => RetainedPositions / Columns * Columns;
    internal int FitColumns => Columns - (HasRowLabels ? 1 : 0);
}

internal static class CorrespondenceDiagnosticText
{
    internal static string? Message(string code, CorrespondenceInputDiagnostic? input, OfficeStrings text) =>
        (code, input) switch
        {
            ("multivariate.ca.input-truncated", { InputAllowance: long allowance }) =>
                text.Format("CaInputAllowance", input.RequestedPositions, allowance),
            ("mca.input-budget", { InputAllowance: long allowance }) =>
                text.Format("McaCompleteRowAllowance", allowance, input.Columns),
            ("correspondence.source-capacity", { }) =>
                text.Format("CorrespondenceSourcePositions", input.CompletePositions,
                    CorrespondenceApplicationService.MaximumInputPositions),
            ("correspondence.column-capacity", { }) =>
                text.Format("CorrespondenceCountColumns", input.FitColumns,
                    CorrespondenceApplicationService.MaximumFitColumns),
            ("input.estimated-bytes", { Captured: true }) =>
                text.Format("CorrespondenceVerificationMemory", input.Rows, input.Columns),
            ("input.estimated-bytes", { }) =>
                text.Format("CorrespondenceCaptureMemory", input.Rows, input.Columns),
            ("input.estimated-bytes", null) => text["CorrespondenceSnapshotBudget"],
            ("input.preview-stale", { Captured: true }) => text["CorrespondenceSourceChanged"],
            ("analysis.worker.timeout", _) => text["CorrespondenceFitInactivity"],
            ("correspondence.transfer-deadline", _) => text["CorrespondenceTransferDeadline"],
            ("analysis.worker.protocol", _) => text["CorrespondenceTransferProtocol"],
            ("output.resource-limit", _) => text["CorrespondenceOutputStaging"],
            ("multivariate.report-capacity", _) => text["multivariate.report-capacity"],
            _ => null
        };
}
