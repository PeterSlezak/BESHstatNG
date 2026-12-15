Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core

''' <summary>Office projection of a retained categorical source and validated, role-aware results.</summary>
Public NotInheritable Class CategoricalAnalysisResult
    Friend Sub New(input As SpreadsheetAnalysisInput, alpha As Double, tables As IEnumerable(Of AnalysisTableArtifact),
                   plots As IEnumerable(Of OutputPlotArtifact), warnings As IEnumerable(Of AnalysisWarning),
                   intervals As IEnumerable(Of ConfidenceIntervalSnapshot))
        Me.Input = input
        Me.Alpha = alpha
        Me.Tables = Array.AsReadOnly(tables.ToArray())
        Me.Plots = Array.AsReadOnly(plots.ToArray())
        Me.Warnings = Array.AsReadOnly(warnings.ToArray())
        Me.Intervals = Array.AsReadOnly(intervals.ToArray())
    End Sub

    Public ReadOnly Property Input As SpreadsheetAnalysisInput
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Plots As IReadOnlyList(Of OutputPlotArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property Intervals As IReadOnlyList(Of ConfidenceIntervalSnapshot)
End Class

Friend Module CategoricalAnalysisProjection
    Friend Function WarningsFrom(validation As SpreadsheetValidationReport) As List(Of AnalysisWarning)
        Return validation.Issues.Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()
    End Function

    Friend Function SafeTables(prepared As PreparedCategoricalReport, warnings As List(Of AnalysisWarning),
                              Optional replaceCounts As Boolean = False) As List(Of AnalysisTableArtifact)
        If Not prepared.Success Then Throw New ArgumentException(String.Join(" ", prepared.Validation.Issues.Select(Function(issue) issue.Message)))
        Dim tables As New List(Of AnalysisTableArtifact)
        For i = 0 To prepared.Report.Tables.Count - 1
            If i = 0 AndAlso replaceCounts AndAlso prepared.Contingency IsNot Nothing Then
                tables.Add(CountTable(prepared.Contingency.Table, i))
                Continue For
            End If
            Dim semantic = prepared.Report.Tables(i), body = semantic.Body, header = semantic.Header
            Dim tableIndex = i
            Dim probabilities = prepared.Probabilities.Where(Function(cell) cell.TableIndex = tableIndex).ToArray()
            Dim roles As New List(Of Integer)
            For Each probability In probabilities
                If Not probability.Available Then
                    If Not TypeOf probability.RawValue Is String Then body(probability.BodyRow - 1, probability.BodyColumn - 1) = "Unavailable"
                Else
                    roles.Add(probability.BodyRow)
                End If
            Next
            For r = 0 To body.GetLength(0) - 1
                For c = 0 To body.GetLength(1) - 1
                    If TypeOf body(r, c) Is Double AndAlso Not Finite(CDbl(body(r, c))) Then body(r, c) = "Unavailable"
                Next
            Next
            tables.Add(New ContingencySemanticTable(header, body, roles.ToArray()).ToArtifact(i))
        Next
        Return tables
    End Function

    Friend Function CountTable(table As SpreadsheetContingencyTableInput, index As Integer) As AnalysisTableArtifact
        Dim header = {"Analyzed table"}.Concat(table.ColumnLevels.Select(Function(level) level.DisplayText)).Concat({"Total"}).ToArray()
        Dim body(table.RowCount, table.ColumnCount + 1) As Object
        Dim counts = table.Counts, rows = table.RowTotals, columns = table.ColumnTotals
        For r = 0 To table.RowCount - 1
            body(r, 0) = table.RowLevels(r).DisplayText
            For c = 0 To table.ColumnCount - 1
                body(r, c + 1) = counts(r)(c)
            Next
            body(r, table.ColumnCount + 1) = rows(r)
        Next
        body(table.RowCount, 0) = "Total"
        For c = 0 To table.ColumnCount - 1
            body(table.RowCount, c + 1) = columns(c)
        Next
        body(table.RowCount, table.ColumnCount + 1) = table.GrandTotal
        Return New ContingencySemanticTable(header, body).ToArtifact(index)
    End Function

    Friend Function CategoricalPlotArtifact(spec As StatisticalPlotSpec) As OutputPlotArtifact
        Return New OutputPlotArtifact("plot-" & spec.Key, spec.Key, "categorical-confidence-interval",
            OutputPlotData.FromCategoricalPlot(spec), spec.Title, ChartSemanticDescription.ForStatisticalPlot(spec))
    End Function

    Friend Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Module
