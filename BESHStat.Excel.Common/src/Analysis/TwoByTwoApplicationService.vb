Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Public NotInheritable Class TwoByTwoApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Run(input As PreparedContingencyInput, options As TwoByTwoAnalysisOptions,
                               cancellation As CancellationToken) As CategoricalAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        If input.Table.RowCount <> 2 OrElse input.Table.ColumnCount <> 2 Then Throw New ArgumentException("Select exactly two rows and two columns of counts.")
        cancellation.ThrowIfCancellationRequested()
        Dim selected = If(options, New TwoByTwoAnalysisOptions())
        Dim settings As New TwoByTwoReportOptions With {.Alpha = selected.Alpha,
            .ChiSquare = selected.ChiSquare, .Association = selected.Association, .Liddell = selected.Liddell,
            .OddsRatio = selected.OddsRatio, .RiskRatio = selected.RiskRatio, .Fisher = selected.Fisher}
        Dim warnings = WarningsFrom(input.Validation)
        Dim tables As List(Of AnalysisTableArtifact), plots As New List(Of OutputPlotArtifact)
        Dim intervals As IEnumerable(Of ConfidenceIntervalSnapshot) = Array.Empty(Of ConfidenceIntervalSnapshot)()
        If settings.Fisher AndAlso input.Table.GrandTotal > 1000 AndAlso
           Not (settings.ChiSquare OrElse settings.Association OrElse settings.Liddell OrElse settings.OddsRatio OrElse settings.RiskRatio) Then
            warnings.Add(New AnalysisWarning("contingency.fisher.too-large", "Fisher exact computation supports totals up to 1000.", "options.fisher"))
            tables = New List(Of AnalysisTableArtifact) From {CountTable(input.Table, 0)}
        Else
            Dim prepared = CategoricalReportPreparation.TwoByTwo(input, settings)
            warnings.AddRange(WarningsFrom(prepared.Validation))
            tables = SafeTables(prepared, warnings, replaceCounts:=True)
            intervals = prepared.Report.Intervals
            If settings.OddsRatio Then plots.Add(CategoricalPlotArtifact(ContingencyForestPlot.BuildOddsRatio(intervals)))
            If settings.RiskRatio Then plots.Add(CategoricalPlotArtifact(ContingencyForestPlot.BuildRiskRatio(intervals)))
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New CategoricalAnalysisResult(input, selected.Alpha, tables, plots, warnings.Distinct(), intervals)
    End Function
End Class
