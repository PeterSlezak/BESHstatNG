Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Public NotInheritable Class RxCApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Run(input As PreparedContingencyInput, options As RxCAnalysisOptions,
                               cancellation As CancellationToken) As CategoricalAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        cancellation.ThrowIfCancellationRequested()
        Dim selected = If(options, New RxCAnalysisOptions())
        Dim settings As New RxCReportOptions With {.Alpha = selected.Alpha, .Nominal = selected.Nominal,
            .Exact = selected.Exact, .Ordinal = selected.Ordinal, .Trend = selected.Trend}
        Dim prepared = CategoricalReportPreparation.RxC(input, settings)
        Dim warnings = WarningsFrom(prepared.Validation)
        Dim tables = SafeTables(prepared, warnings, replaceCounts:=True)
        Dim plots As New List(Of OutputPlotArtifact)
        If settings.Ordinal Then plots.AddRange(OrdinalAssociationPlot.Build(prepared.Report.Intervals).
            Where(Function(spec) spec.Available).Select(AddressOf CategoricalPlotArtifact))
        cancellation.ThrowIfCancellationRequested()
        Return New CategoricalAnalysisResult(input, selected.Alpha, tables, plots, warnings, prepared.Report.Intervals)
    End Function
End Class
