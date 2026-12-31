Option Strict On

Imports System
Imports BESHStatNG.Core.CausalInference

Public NotInheritable Class PsmBootstrapWorksheetTables
    Private Sub New()
    End Sub

    Public Shared Function Summary(result As PsmComprehensiveResult) As Object(,)
        Dim bootstrap = result.Bootstrap
        If bootstrap Is Nothing Then Return PsmResult.EmptyTable("No weighting bootstrap result available")
        Return {
            {"Item", "Value"},
            {"Estimand", result.Result.Options.Estimand.ToString()},
            {"Sampling unit", "Complete worksheet row before weighting"},
            {"Scores", If(result.Result.Options.ScoreMethod = PsmScoreMethod.Supplied,
                          "Resampled supplied scores", "Logistic refit in each replicate")},
            {"Post-trim score refit", result.Result.Options.RefitAfterTrimming},
            {"Design", "Repeat the selected eligibility, refit and weighting steps in each draw"},
            {"Interval", PsmBootstrapRunner.IntervalStatusMessage(bootstrap.IntervalStatus)},
            {"Seed", bootstrap.Seed},
            {"Requested", bootstrap.ReplicationsRequested},
            {"Attempted", bootstrap.ReplicationsAttempted},
            {"Successful", bootstrap.ReplicationsUsed},
            {"Failed", bootstrap.ReplicationsFailed},
            {"Original estimate", bootstrap.EstimateOriginal},
            {"Diagnostic mean", Available(bootstrap.BootstrapMean)},
            {"Diagnostic standard deviation", Available(bootstrap.BootstrapStandardError)},
            {"95% lower percentile", Available(bootstrap.PercentileLower95)},
            {"95% upper percentile", Available(bootstrap.PercentileUpper95)},
            {"Minimum successful draws", PsmBootstrapRunner.MinimumSuccessfulReplications},
            {"Minimum success fraction", PsmBootstrapRunner.MinimumSuccessPercent / 100.0R}
        }
    End Function

    Public Shared Function Draws(result As PsmComprehensiveResult) As Object(,)
        Dim bootstrap = result.Bootstrap
        If bootstrap Is Nothing Then Return PsmResult.EmptyTable("No weighting bootstrap result available")
        Dim values(bootstrap.Draws.Count, 2) As Object
        values(0, 0) = "Draw"
        values(0, 1) = "Estimate"
        values(0, 2) = "Failure reason"
        For Each draw In bootstrap.Draws
            values(draw.Number, 0) = draw.Number
            values(draw.Number, 1) = draw.Estimate
            If draw.Failure.HasValue Then values(draw.Number, 2) = draw.Failure.Value.ToString()
        Next
        Return values
    End Function

    Private Shared Function Available(value As Double) As Object
        If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Return Nothing
        Return value
    End Function
End Class
