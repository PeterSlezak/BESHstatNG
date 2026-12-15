Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports System.Threading

Public NotInheritable Class ProportionsApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Run(input As PreparedProportionsInput, options As ProportionsAnalysisOptions,
                               cancellation As CancellationToken) As CategoricalAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        Return RunRequest(input.Request, If(options, New ProportionsAnalysisOptions(input.Request.Alpha)), cancellation)
    End Function

    Public Shared Function RunRequest(input As ProportionsRequest, options As ProportionsAnalysisOptions,
                                      cancellation As CancellationToken) As CategoricalAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        cancellation.ThrowIfCancellationRequested()
        Dim alpha = If(options Is Nothing, input.Alpha, options.Alpha)
        Dim parsed = CategoricalReportPreparation.PrepareProportions(input.Mode, input.Hypothesis, input.Total1, input.Responders1,
            input.Total2, input.Responders2, input.Both, alpha, input.Margin)
        If Not parsed.Success Then Throw New ArgumentException(String.Join(" ", parsed.Validation.Issues.Select(Function(issue) issue.Message)))
        Dim prepared As New PreparedCategoricalReport(Nothing, parsed.Data, Nothing,
            ProportionsReportPolicy.Analyze(parsed.Data.Request, limitBinomialWork:=True, cancellation:=cancellation))
        Dim warnings = WarningsFrom(prepared.Validation)
        Dim tables = SafeTables(prepared, warnings)
        cancellation.ThrowIfCancellationRequested()
        Return New CategoricalAnalysisResult(parsed.Data, alpha, tables, Array.Empty(Of OutputPlotArtifact)(), warnings,
            prepared.Report.Intervals)
    End Function
End Class
