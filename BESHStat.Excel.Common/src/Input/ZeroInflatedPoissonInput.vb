Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Public NotInheritable Class PreparedZeroInflatedPoissonInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(countModel As SpreadsheetModelInput, zeroModel As SpreadsheetModelInput,
                   responseColumn As Integer, offsetColumn As Integer, omissions As IEnumerable(Of LinearModelOmission))
        Me.CountModel = countModel
        Me.ZeroModel = zeroModel
        Me.ResponseColumn = responseColumn
        Me.OffsetColumn = offsetColumn
        Me.Omissions = Array.AsReadOnly(omissions.ToArray())
    End Sub

    Public ReadOnly Property CountModel As SpreadsheetModelInput
    Public ReadOnly Property ZeroModel As SpreadsheetModelInput
    Public ReadOnly Property ResponseColumn As Integer
    Public ReadOnly Property OffsetColumn As Integer
    Public ReadOnly Property Omissions As IReadOnlyList(Of LinearModelOmission)
    Public ReadOnly Property CountColumnEffects As IReadOnlyList(Of String)
        Get
            Return CountModel.CountDesign.ColumnEffects
        End Get
    End Property
    Public ReadOnly Property ZeroColumnEffects As IReadOnlyList(Of String)
        Get
            Return ZeroModel.CountDesign.ColumnEffects
        End Get
    End Property
    Public ReadOnly Property OffsetName As String
        Get
            Return CountModel.CountDesign.OffsetName
        End Get
    End Property
    Public ReadOnly Property Offsets As Double()
        Get
            Dim values = CountModel.CountDesign.Offsets
            Return If(values Is Nothing, Nothing, DirectCast(values.Clone(), Double()))
        End Get
    End Property

    Public Function ValidatePrediction(request As RegressionPredictionRequest,
                                       Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        Try
            ZipPredictionDesign.Prepare(Me, request, cancellation)
            Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
        Catch ex As SpreadsheetInputValidationException
            Return ex.Report
        End Try
    End Function
End Class

Friend NotInheritable Class ZipPredictionDesign
    Private Sub New(count As RegressionPredictionRows, zero As RegressionPredictionRows)
        Me.Count = count
        Me.Zero = zero
    End Sub

    Friend ReadOnly Property Count As RegressionPredictionRows
    Friend ReadOnly Property Zero As RegressionPredictionRows

    Friend Shared Function Prepare(input As PreparedZeroInflatedPoissonInput, request As RegressionPredictionRequest,
                                   cancellation As CancellationToken) As ZipPredictionDesign
        If request Is Nothing Then Return Nothing
        Dim count = RegressionPredictionDesign.Prepare(input.CountModel, request, cancellation)
        Dim zero = RegressionPredictionDesign.Prepare(input.ZeroModel, request, cancellation)
        ' Both expansions use the very same detached rectangle with no skipped rows.
        For row As Integer = 0 To count.Source.RowCount - 1
            Dim a = count.Source.Cell(row, 0), b = zero.Source.Cell(row, 0)
            If a.SelectedRow <> b.SelectedRow OrElse a.WorksheetRow <> b.WorksheetRow Then
                Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report(
                    "zero-inflated-poisson.prediction.rows", "Both prediction designs must share one row sequence.", "prediction", a))
            End If
        Next
        Return New ZipPredictionDesign(count, zero)
    End Function
End Class
