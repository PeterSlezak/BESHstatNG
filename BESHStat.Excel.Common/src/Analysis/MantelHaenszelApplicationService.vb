Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public NotInheritable Class MantelHaenszelApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Run(input As MantelHaenszelInput, options As MantelHaenszelAnalysisOptions,
                               cancellation As CancellationToken) As CategoricalAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        cancellation.ThrowIfCancellationRequested()
        Dim alpha = If(options, New MantelHaenszelAnalysisOptions()).Alpha
        Dim warnings = WarningsFrom(input.Validation)
        Dim result = Global.BESHStatNG.Core.contingencytable.MantelHaenszel(CountMatrix(input), alpha)
        Dim chi = result.Item1, ci = result.Item2
        Dim tables As New List(Of AnalysisTableArtifact) From {
            StrataTable(input).ToArtifact(0), SummaryTable(chi, ci, nativeLabels:=False).ToArtifact(1)
        }
        Dim interval As New ConfidenceIntervalSnapshot("mantel-haenszel.or", "Mantel–Haenszel pooled odds ratio",
            ci.Estimate, ci.LowerLimit, ci.UpperLimit, alpha, available:=IntervalAvailable(ci))
        If Not Finite(chi.TestStatistics1) Then warnings.Add(New AnalysisWarning("mantel-haenszel.inference-unavailable",
            If(chi.strSpecialInformation, "Mantel–Haenszel inference is unavailable."), "counts"))
        cancellation.ThrowIfCancellationRequested()
        Return New CategoricalAnalysisResult(input, alpha, tables, Array.Empty(Of OutputPlotArtifact)(), warnings, {interval})
    End Function

    Public Shared Function NativeTables(input As MantelHaenszelInput, alpha As Double) As List(Of ResultTable)
        Dim counts = CountMatrix(input)
        Dim original(counts.GetLength(0) - 1, 1) As Object
        For row = 0 To counts.GetLength(0) - 1
            original(row, 0) = CInt(counts(row, 0))
            original(row, 1) = CInt(counts(row, 1))
        Next
        Dim pooled = Global.BESHStatNG.Core.contingencytable.MantelHaenszel(counts, alpha)
        Dim tables As New List(Of ResultTable) From {
            New ContingencySemanticTable({"Analyzed contingency tables", ""}, original).ToCoreTable(),
            SummaryTable(pooled.Item1, pooled.Item2, nativeLabels:=True).ToCoreTable()
        }
        If input.Validation.Issues.Any(Function(issue) issue.Code = "mantel-haenszel.uninformative-stratum") Then
            tables.Add(StrataTable(input).ToCoreTable())
        End If
        Return tables
    End Function

    Private Shared Function CountMatrix(input As MantelHaenszelInput) As Double(,)
        Dim counts = input.Counts.Table.Counts
        Dim matrix(counts.Length - 1, 1) As Double
        For row = 0 To counts.Length - 1
            matrix(row, 0) = counts(row)(0)
            matrix(row, 1) = counts(row)(1)
        Next
        Return matrix
    End Function

    Private Shared Function StrataTable(input As MantelHaenszelInput) As ContingencySemanticTable
        Dim counts = input.Counts.Table.Counts
        Dim body(counts.Length - 1, 4) As Object
        Dim cells = input.Counts.Cells
        For row = 0 To counts.Length - 1 Step 2
            Dim current = counts(row), nextRow = counts(row + 1)
            Dim informative = MantelHaenszelInput.Informative(current, nextRow)
            Dim degenerate = current.Concat(nextRow).Any(Function(value) value = 0)
            Dim reason = If(Not informative, "Excluded: original empty margin", If(degenerate, "Historical +0.5 correction", "Observed counts"))
            For r = row To row + 1
                Dim source = cells(r * 2).Source
                body(r, 0) = (row \ 2) + 1
                body(r, 1) = If(source.WorksheetRow > 0, DirectCast(source.WorksheetRow, Object), Nothing)
                body(r, 2) = counts(r)(0)
                body(r, 3) = counts(r)(1)
                body(r, 4) = reason
            Next
        Next
        Dim labels = input.Counts.Table.ColumnLevels
        Return New ContingencySemanticTable({"Stratum", "Source row", labels(0).DisplayText, labels(1).DisplayText, "Eligibility"}, body)
    End Function

    Private Shared Function IntervalAvailable(ci As ConfidenceIntervalResult) As Boolean
        Return Finite(ci.Estimate) AndAlso Finite(ci.LowerLimit) AndAlso Finite(ci.UpperLimit) AndAlso ci.LowerLimit <= ci.UpperLimit
    End Function

    Private Shared Function SummaryTable(chi As TestResult, ci As ConfidenceIntervalResult, nativeLabels As Boolean) As ContingencySemanticTable
        Dim available = Finite(chi.TestStatistics1)
        Dim validP = chi.Pvalue >= 0.0R AndAlso chi.Pvalue <= 1.0R
        Dim reason = If(chi.strSpecialInformation, "Unavailable")
        Return New ContingencySemanticTable({"Mantel-Haenszel test", ""},
            {{"Chi-square", If(available, DirectCast(chi.TestStatistics1, Object), reason)},
             {If(nativeLabels, "two-sided P-value", "P-value"), If(validP, DirectCast(chi.Pvalue, Object), reason)},
             {If(nativeLabels, "pooled Or", "Pooled odds ratio"), If(Finite(ci.Estimate), DirectCast(ci.Estimate, Object), reason)},
             {ci.CIlabel, If(IntervalAvailable(ci), ci.strConfidenceInterval(CIformat.LL_to_UL), reason)}},
            If(validP, {2}, Array.Empty(Of Integer)()))
    End Function
End Class
