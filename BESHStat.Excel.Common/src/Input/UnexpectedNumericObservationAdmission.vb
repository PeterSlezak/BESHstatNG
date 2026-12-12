Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Collections.ObjectModel

Public Enum UnexpectedNumericCellPolicy
    [Error] = 0
    Ignore = 1
    Warn = 2
End Enum

''' <summary>One parse's optional numeric observation policy and its skipped cell locations.</summary>
Public NotInheritable Class UnexpectedNumericObservationAdmission
    Private ReadOnly skipped As New List(Of SpreadsheetValidationIssue)

    Public Sub New(policy As UnexpectedNumericCellPolicy)
        If Not [Enum].IsDefined(GetType(UnexpectedNumericCellPolicy), policy) Then
            Throw New ArgumentOutOfRangeException(NameOf(policy))
        End If
        Me.Policy = policy
        SkippedObservations = New ReadOnlyCollection(Of SpreadsheetValidationIssue)(skipped)
    End Sub

    Public ReadOnly Property Policy As UnexpectedNumericCellPolicy
    Public ReadOnly Property SkippedObservations As IReadOnlyList(Of SpreadsheetValidationIssue)

    Friend Function TrySkip(input As SpreadsheetRangeData, evaluated As SpreadsheetCellEvaluation,
                            row As Integer, column As Integer) As Boolean
        If Policy = UnexpectedNumericCellPolicy.Error OrElse evaluated.IsMissing OrElse evaluated.HasNumericValue Then
            Return False
        End If
        skipped.Add(New SpreadsheetValidationIssue(
            If(evaluated.IsError, "cell.excel-error", "cell.not-numeric"),
            If(Policy = UnexpectedNumericCellPolicy.Warn, SpreadsheetValidationSeverity.Warning, SpreadsheetValidationSeverity.Information),
            "An unexpected numeric observation was skipped.", "observations", row + 1, column + 1,
            If(input.StartRow > 0, input.StartRow + row, 0), If(input.StartColumn > 0, input.StartColumn + column, 0)))
        Return True
    End Function
End Class
