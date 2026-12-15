Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports System.Threading

''' <summary>Report and immutable mapping association; no new visible rows or portable payload.</summary>
Public NotInheritable Class BlockedRepeatedReport
    Friend Sub New(input As BlockedSubjectPreparation, options As RepeatedAnovaWorkflowOptions, report As AnovaModelReportResult)
        Me.Input = input : Me.Options = options : Me.Report = report
    End Sub
    Public ReadOnly Property Input As BlockedSubjectPreparation
    Public ReadOnly Property Options As RepeatedAnovaWorkflowOptions
    Public ReadOnly Property Report As AnovaModelReportResult
End Class

Public NotInheritable Class BlockedFriedmanReport
    Friend Sub New(input As BlockedSubjectPreparation, alpha As Double, report As FriedmanPreparation)
        Me.Input = input : Me.Alpha = alpha : Me.Report = report
    End Sub
    Public ReadOnly Property Input As BlockedSubjectPreparation
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Report As FriedmanPreparation
End Class

Public NotInheritable Class BlockedSubjectReportPolicy
    Private Sub New()
    End Sub
    Public Shared Function Repeated(input As BlockedSubjectPreparation, options As RepeatedAnovaWorkflowOptions,
                                    Optional cancellation As CancellationToken = Nothing) As BlockedRepeatedReport
        Return PrepareRepeatedReport(input, options, cancellation, typedProbabilities:=False)
    End Function
    Friend Shared Function PrepareRepeatedReport(input As BlockedSubjectPreparation, options As RepeatedAnovaWorkflowOptions,
                                                 cancellation As CancellationToken, typedProbabilities As Boolean) As BlockedRepeatedReport
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        Dim report = AnovaWorkflowPolicy.RunMappedRepeated(input, options, cancellation, typedProbabilities)
        report.ThrowIfFailed()
        cancellation.ThrowIfCancellationRequested()
        Return New BlockedRepeatedReport(input, options, report)
    End Function
    Public Shared Function Friedman(input As BlockedSubjectPreparation, alpha As Double,
                                    Optional options As FriedmanPlotOptions = Nothing,
                                    Optional cancellation As CancellationToken = Nothing) As BlockedFriedmanReport
        Return Friedman(input, alpha, options, cancellation, includeNemenyi:=True)
    End Function
    Public Shared Function Friedman(input As BlockedSubjectPreparation, alpha As Double,
                                    options As FriedmanPlotOptions, cancellation As CancellationToken,
                                    includeNemenyi As Boolean) As BlockedFriedmanReport
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        If Double.IsNaN(alpha) OrElse Double.IsInfinity(alpha) OrElse alpha <= 0 OrElse alpha >= 1 Then Throw New ArgumentException("Alpha must be finite and between zero and one.")
        Dim matrix = input.CompleteMatrix()
        Dim report = FriedmanReportPolicy.Prepare(matrix, input.TreatmentNames.ToArray(), alpha, options, includeNemenyi)
        cancellation.ThrowIfCancellationRequested()
        Return New BlockedFriedmanReport(input, alpha, report)
    End Function
End Class
