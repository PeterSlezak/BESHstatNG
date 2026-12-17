Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement

Public NotInheritable Class PairedRankWorkflowSupport
    Private Sub New()
    End Sub

    Public Shared Function AdmitWithDiagnostics(input As SpreadsheetPairedRangeInput, header As SpreadsheetHeaderMode,
                                                unexpectedCells As UnexpectedNumericCellPolicy,
                                                ByRef skipped As IReadOnlyList(Of SpreadsheetValidationIssue),
                                                Optional cancellation As CancellationToken = Nothing,
                                                Optional numericCulture As CultureInfo = Nothing) As SpreadsheetTypedParseResult(Of SpreadsheetPairedNumericInput)
        Dim cultureName = If(numericCulture, CultureInfo.InvariantCulture).Name
        Dim policy As New SpreadsheetCellPolicyOptions With {
            .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText,
            .Errors = SpreadsheetErrorPolicy.TreatAsMissing,
            .NumericText = If(cultureName.Length = 0, SpreadsheetNumericTextPolicy.Invariant, SpreadsheetNumericTextPolicy.ExplicitCulture),
            .NumericCultureName = cultureName
        }
        Return PairedRangeAdmission.Admit(input, header, unexpectedCells, skipped, cancellation, policy, {"X", "Y"})
    End Function

    Friend Shared Function PrepareDescriptive(first As Double(), second As Double(), firstName As String, secondName As String) As ResultTable
        If first.Length = 0 Then Throw New ArgumentException("No admitted measurements are available for descriptives.")
        Dim dsFirst As New DescriptiveStat(DirectCast(first.Clone(), Double()))
        Dim dsSecond As New DescriptiveStat(DirectCast(second.Clone(), Double()))
        dsFirst.compute()
        dsSecond.compute()
        Dim body = ArrayUtilities.VerticalStackArrays(dsFirst.wrapSelf(True), dsSecond.wrapSelf(False))
        Dim table As New ResultTable()
        table.SetBody(body)
        table.AddHeaderTopRow({"", firstName, secondName})
        For row = 0 To body.GetLength(0) - 1
            If String.Equals(CStr(body(row, 0)), "Two-sided p-value", StringComparison.OrdinalIgnoreCase) Then
                table.AddPvalueCellToFormat(row + 1, 2)
                table.AddPvalueCellToFormat(row + 1, 3)
            End If
        Next
        table.AddTitle("Descriptive Statistics")
        Return table
    End Function
    Friend Shared Sub VerifyPairs(input As SpreadsheetPairedNumericInput, cancellation As CancellationToken)
        If input.Count = 0 Then Return
        Dim budget As New InputAcquisitionBudget(cancellation:=cancellation)
        budget.AddRange(input.Count, 2)
        Dim firstPositions As New HashSet(Of (Integer, Integer))()
        Dim secondPositions As New HashSet(Of (Integer, Integer))()
        Dim physicalCells As New HashSet(Of (Integer, Integer))()
        For Each pair In input.Pairs
            cancellation.ThrowIfCancellationRequested()
            If input.Provenance Is Nothing AndAlso
                (pair.First.WorksheetRow <> 0 OrElse pair.First.WorksheetColumn <> 0 OrElse
                 pair.Second.WorksheetRow <> 0 OrElse pair.Second.WorksheetColumn <> 0) Then
                Throw New ArgumentException("Detached measurement pairs cannot claim a physical worksheet identity.", NameOf(input))
            End If
            VerifyObservation(pair.First, firstPositions, physicalCells)
            VerifyObservation(pair.Second, secondPositions, physicalCells)
            If pair.First.WorksheetRow > 0 AndAlso pair.Second.WorksheetRow > 0 AndAlso
                pair.First.WorksheetColumn > 0 AndAlso pair.Second.WorksheetColumn > 0 AndAlso
                Not ((pair.First.WorksheetRow = pair.Second.WorksheetRow) Xor (pair.First.WorksheetColumn = pair.Second.WorksheetColumn)) Then
                Throw New ArgumentException("Known cells must form a distinct physical row or column pair.", NameOf(input))
            End If
        Next
    End Sub
    Private Shared Sub VerifyObservation(observation As SpreadsheetNumericObservation,
                                         selectedCells As HashSet(Of (Integer, Integer)), physicalCells As HashSet(Of (Integer, Integer)))
        If observation.SelectedRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse observation.WorksheetRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
           observation.SelectedColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse observation.WorksheetColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse
           Not selectedCells.Add((observation.SelectedRow, observation.SelectedColumn)) OrElse
           (observation.WorksheetRow > 0 AndAlso observation.WorksheetColumn > 0 AndAlso
            Not physicalCells.Add((observation.WorksheetRow, observation.WorksheetColumn))) Then
            Throw New ArgumentException("Paired measurement coordinates exceed worksheet boundaries or identify the same cell twice.")
        End If
    End Sub
    Friend Shared Function AdmissionWarnings(provenance As SpreadsheetPairedProvenance, field As String) As List(Of AnalysisWarning)
        If provenance Is Nothing Then Return New List(Of AnalysisWarning)()
        Dim notices = provenance.Diagnostics.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning).ToArray()
        If notices.Length <= PortableOutputCodec.MaximumArtifacts \ 2 Then
            Return notices.Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()
        End If
        Return notices.GroupBy(Function(issue) issue.Code).
            Select(Function(group) New AnalysisWarning(group.Key, String.Format(CultureInfo.InvariantCulture,
                "{0} paired input notices: {1} See the validation details for the original cells.",
                group.Count(), group.First().Message), field)).ToList()
    End Function
    Friend Shared Function BlankNonfinite(table As ResultTableOutputModel) As Boolean
        Dim found As Boolean
        For row = 0 To table.RowCount - 1
            For column = 0 To table.ColumnCount - 1
                If TypeOf table.Values(row, column) Is Double Then
                    Dim value = CDbl(table.Values(row, column))
                    If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then
                        table.Values(row, column) = Nothing
                        found = True
                    End If
                End If
            Next
        Next
        Return found
    End Function
End Class
