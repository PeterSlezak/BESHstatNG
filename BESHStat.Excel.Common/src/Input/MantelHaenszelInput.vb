Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Linq

''' <summary>The native two-column layout, preserving each consecutive pair of rows as one stratum.</summary>
Public NotInheritable Class MantelHaenszelInput
    Inherits SpreadsheetAnalysisInput

    Private Sub New(counts As PreparedContingencyInput, validation As SpreadsheetValidationReport)
        Me.Counts = counts
        Me.Validation = validation
    End Sub

    Public ReadOnly Property Counts As PreparedContingencyInput
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property StrataCount As Integer
        Get
            Return Counts.Table.RowCount \ 2
        End Get
    End Property

    Public Shared Function Prepare(input As SpreadsheetRangeData,
                                   Optional hasColumnHeaders As Boolean = False) As SpreadsheetTypedParseResult(Of MantelHaenszelInput)
        Return FromPreparedCounts(CategoricalInputPreparation.PrepareCounts(input, StackedCountOptions(hasColumnHeaders)))
    End Function

    Public Shared Function StackedCountOptions(Optional hasColumnHeaders As Boolean = False) As SpreadsheetContingencyCountParseOptions
        Return New SpreadsheetContingencyCountParseOptions With {
            .HasColumnHeaders = hasColumnHeaders, .HasRowLabels = False, .AllowZeroTotal = True}
    End Function

    Public Shared Function FromPreparedCounts(parsed As SpreadsheetTypedParseResult(Of PreparedContingencyInput)) As SpreadsheetTypedParseResult(Of MantelHaenszelInput)
        Dim issues As New List(Of SpreadsheetValidationIssue)(parsed.Validation.Issues)
        If Not parsed.Success Then Return New SpreadsheetTypedParseResult(Of MantelHaenszelInput)(Nothing, parsed.Validation)
        Dim counts = parsed.Data.Table
        If counts.ColumnCount <> 2 OrElse counts.RowCount Mod 2 <> 0 Then
            issues.Add(ContingencyInputPolicy.ErrorIssue("mantel-haenszel.shape",
                "Select two columns with two consecutive rows per stratum.", "counts"))
        Else
            Dim cells = counts.Counts
            For r = 0 To counts.RowCount - 1 Step 2
                Dim source = parsed.Data.Cells(r * 2).Source
                Dim second = parsed.Data.Cells((r + 1) * 2).Source
                Dim preceding = If(r = 0, Nothing, parsed.Data.Cells((r - 1) * 2).Source)
                If source.WorksheetRow > 0 AndAlso (second.WorksheetRow <> source.WorksheetRow + 1 OrElse
                    (preceding IsNot Nothing AndAlso source.WorksheetRow <> preceding.WorksheetRow + 1)) Then
                    issues.Add(New SpreadsheetValidationIssue("mantel-haenszel.incomplete-strata", SpreadsheetValidationSeverity.Error,
                        "Select the original consecutive rows; missing or skipped rows cannot be paired into a stratum.",
                        "counts", source.SelectedRow, source.SelectedColumn, source.WorksheetRow, source.WorksheetColumn))
                ElseIf Not Informative(cells(r), cells(r + 1)) Then
                    issues.Add(New SpreadsheetValidationIssue("mantel-haenszel.uninformative-stratum", SpreadsheetValidationSeverity.Warning,
                        "This stratum has an original empty margin and is excluded from all pooled calculations.",
                        "counts", source.SelectedRow, source.SelectedColumn, source.WorksheetRow, source.WorksheetColumn))
                End If
            Next
        End If
        Dim validation As New SpreadsheetValidationReport(issues)
        Return New SpreadsheetTypedParseResult(Of MantelHaenszelInput)(
            If(validation.HasErrors, Nothing, New MantelHaenszelInput(parsed.Data, validation)), validation)
    End Function

    Friend Shared Function Informative(first As Long(), second As Long()) As Boolean
        Return first.Sum() > 0 AndAlso second.Sum() > 0 AndAlso first(0) + second(0) > 0 AndAlso first(1) + second(1) > 0
    End Function
End Class
