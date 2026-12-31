Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

''' <summary>Immutable observation data retained independently of the visible worksheet report.</summary>
Public NotInheritable Class LinearModelObservationWeights
    Public Const TableId As String = "table-linear-model-observation-weights"

    Friend Sub New(weighting As LinearModelWeightFit, fit As LinearModel, rows As Integer(), supplied As Double())
        Me.New(If(weighting Is Nothing, If(supplied Is Nothing, LinearModelWeightMethod.Ordinary, LinearModelWeightMethod.Supplied), weighting.Method),
            rows, fit.Residuals,
            If(weighting?.Method = LinearModelWeightMethod.Ordinary, Nothing, If(weighting?.AppliedWeights, supplied)),
            If(weighting Is Nothing OrElse weighting.Method = LinearModelWeightMethod.Ordinary OrElse
                (weighting.Method = LinearModelWeightMethod.Supplied AndAlso weighting.Scaling = LinearModelWeightScaling.Original), Nothing, weighting.RawWeights),
            If(weighting Is Nothing OrElse weighting.Method = LinearModelWeightMethod.Ordinary OrElse
                (weighting.Method = LinearModelWeightMethod.Supplied AndAlso weighting.Scaling = LinearModelWeightScaling.Original), Nothing, weighting.LogRawWeights),
            weighting?.InitialFitted, weighting?.InitialResiduals, weighting?.AuxiliaryFitted)
    End Sub

    Public Sub New(method As LinearModelWeightMethod, rows As IEnumerable(Of Integer), residuals As IEnumerable(Of Double),
                   applied As IEnumerable(Of Double), raw As IEnumerable(Of Double), logRaw As IEnumerable(Of Double),
                   initialFitted As IEnumerable(Of Double), initialResiduals As IEnumerable(Of Double), auxiliary As IEnumerable(Of Double))
        Me.Method = method
        Me.Rows = Copy(rows)
        Me.Residuals = Copy(residuals)
        Me.Applied = Copy(applied)
        Me.Raw = Copy(raw)
        Me.LogRaw = Copy(logRaw)
        Me.InitialFitted = Copy(initialFitted)
        Me.InitialResiduals = Copy(initialResiduals)
        Me.Auxiliary = Copy(auxiliary)
    End Sub

    Private Shared Function Copy(Of T)(values As IEnumerable(Of T)) As IReadOnlyList(Of T)
        Return If(values Is Nothing, Nothing, New List(Of T)(values).AsReadOnly())
    End Function

    Public ReadOnly Property Method As LinearModelWeightMethod
    Public ReadOnly Property Rows As IReadOnlyList(Of Integer)
    Public ReadOnly Property Residuals As IReadOnlyList(Of Double)
    Public ReadOnly Property Applied As IReadOnlyList(Of Double)
    Public ReadOnly Property Raw As IReadOnlyList(Of Double)
    Public ReadOnly Property LogRaw As IReadOnlyList(Of Double)
    Public ReadOnly Property InitialFitted As IReadOnlyList(Of Double)
    Public ReadOnly Property InitialResiduals As IReadOnlyList(Of Double)
    Public ReadOnly Property Auxiliary As IReadOnlyList(Of Double)

    Public Function ToTable() As OutputTableArtifact
        Dim headers = LinearModelWeightReport.ObservationHeaders(Method)
        Dim values(Rows.Count, headers.Length - 1) As Object
        For j = 0 To headers.Length - 1
            values(0, j) = headers(j)
        Next
        For i = 0 To Rows.Count - 1
            Dim appliedWeight = If(Applied Is Nothing, 1.0R, Applied(i))
            values(i + 1, 0) = Rows(i)
            If InitialFitted IsNot Nothing Then values(i + 1, 1) = Finite(InitialFitted(i))
            If InitialResiduals IsNot Nothing Then values(i + 1, 2) = Finite(InitialResiduals(i))
            If Auxiliary IsNot Nothing Then values(i + 1, 3) = Finite(Auxiliary(i))
            values(i + 1, 4) = If(Raw Is Nothing, CObj(appliedWeight), Finite(Raw(i)))
            values(i + 1, 5) = If(LogRaw Is Nothing, CObj(Math.Log(appliedWeight)), Finite(LogRaw(i)))
            values(i + 1, 6) = appliedWeight
            values(i + 1, 7) = Finite(Residuals(i))
            values(i + 1, 8) = Finite(Math.Sqrt(appliedWeight) * Residuals(i))
        Next
        Return New OutputTableArtifact(TableId, New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1))
    End Function

    Private Shared Function Finite(value As Double) As Object
        Return If(LinearModelApplicationService.Finite(value), CObj(value), Nothing)
    End Function
End Class
