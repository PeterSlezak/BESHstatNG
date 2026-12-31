Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Matrix
Imports BESHStatNG.Core.ManovaNumerics
Imports BESHStatNG.Core.regression

Public Enum ManovaAdjustment
    Holm
    Bonferroni
    Unadjusted
End Enum

Public NotInheritable Class ManovaContrast
    Public Sub New(label As String, weights As Double())
        If String.IsNullOrWhiteSpace(label) OrElse weights Is Nothing Then Throw New ArgumentException("Supply a label and weights.")
        Me.Label = label
        Me.Weights = Array.AsReadOnly(DirectCast(weights.Clone(), Double()))
    End Sub
    Public ReadOnly Property Label As String
    Public ReadOnly Property Weights As IReadOnlyList(Of Double)
End Class

Public NotInheritable Class ManovaPair
    Friend Sub New(contrast As ManovaContrast, mean As ManovaMean, t2 As Double, df1 As Integer, df2 As Integer,
                   f As Double, p As Double, componentT As Double(), componentP As Double(), hotelling As Double(), bonferroni As Double(),
                   Optional qualification As String = Nothing)
        Me.Contrast = contrast
        Me.Mean = mean
        Me.TSquared = t2
        Me.Df1 = df1
        Me.Df2 = df2
        Me.F = f
        Me.P = p
        Me.ComponentT = componentT
        Me.ComponentP = componentP
        Me.HotellingHalfWidths = hotelling
        Me.BonferroniHalfWidths = bonferroni
        Me.Qualification = qualification
    End Sub
    Public ReadOnly Property Contrast As ManovaContrast
    Public ReadOnly Property Mean As ManovaMean
    Public ReadOnly Property TSquared As Double
    Public ReadOnly Property Df1 As Integer
    Public ReadOnly Property Df2 As Integer
    Public ReadOnly Property F As Double
    Public ReadOnly Property P As Double
    Public ReadOnly Property ComponentT As Double()
    Public ReadOnly Property ComponentP As Double()
    Public ReadOnly Property HotellingHalfWidths As Double()
    Public ReadOnly Property BonferroniHalfWidths As Double()
    Public ReadOnly Property Qualification As String
End Class

Partial Public NotInheritable Class ManovaFit
    Public Function Compare(contrasts As IEnumerable(Of ManovaContrast), alpha As Double,
                            Optional token As CancellationToken = Nothing) As IReadOnlyList(Of ManovaPair)
        If Not (alpha > 0 AndAlso alpha < 1) Then Throw New ArgumentOutOfRangeException(NameOf(alpha))
        Dim rows = contrasts.ToArray()
        If rows.Length = 0 Then Return Array.Empty(Of ManovaPair)()
        If rows.Select(Function(row) row.Label).Distinct(StringComparer.Ordinal).Count() <> rows.Length Then
            Throw New ArgumentException("Contrast labels must be unique within a family.")
        End If
        Dim p = ResponseCount, v = ResidualDf, df2 = v - p + 1
        Dim deviations As Double() = Nothing
        Dim lower = TryCorrelationFactor(errorScaled, deviations)
        Dim joint = lower IsNot Nothing AndAlso df2 > 0
        Dim hotellingCritical = If(joint, Math.Sqrt(Distributions.F_Inv_RT(alpha / rows.Length, p, df2) * v * p / df2), Double.NaN)
        Dim bonferroniCritical = Distributions.T_Inv_2T(alpha / (CDbl(rows.Length) * p), v)
        Dim result As New List(Of ManovaPair)(rows.Length)
        For Each row In rows
            token.ThrowIfCancellationRequested()
            Dim weights = row.Weights.ToArray()
            ValidateContrast(weights)
            Dim l = DesignContrasts({weights})
            Dim threshold = 64 * Epsilon * weights.Sum(Function(value) Math.Abs(value))
            If l.Cast(Of Double)().All(Function(value) Math.Abs(value) <= threshold) Then
                Dim unavailable = Enumerable.Repeat(Double.NaN, p).ToArray()
                Dim zero = New ManovaMean(New Double(p - 1) {}, unavailable, 0.0)
                result.Add(New ManovaPair(row, zero, Double.NaN, p, df2, Double.NaN, Double.NaN,
                    unavailable, unavailable, unavailable, unavailable, "zero-model-contrast"))
                Continue For
            End If
            Dim mean = Estimate(weights)
            Dim standardized(p - 1, 0) As Double
            Dim scaled = MatrixArithmeticCore.Multiply(l, coefficients)
            Dim t(p - 1) As Double, raw(p - 1) As Double, hotelling(p - 1) As Double, bonferroni(p - 1) As Double
            For j = 0 To p - 1
                Dim se = Math.Sqrt(mean.VarianceMultiplier * errorScaled(j, j) / v)
                t(j) = If(se > 0, scaled(0, j) / se, Double.NaN)
                raw(j) = If(Finite(t(j)), Math.Min(1, 2 * Distributions.T_RT(Math.Abs(t(j)), v)), Double.NaN)
                If joint Then standardized(j, 0) = scaled(0, j) / deviations(j)
                hotelling(j) = hotellingCritical * mean.StandardError(j)
                bonferroni(j) = bonferroniCritical * mean.StandardError(j)
            Next
            Dim t2 = Double.NaN
            If joint Then
                Dim whitened = SolveLower(lower, standardized)
                t2 = whitened.Cast(Of Double)().Sum(Function(value) value * value) * v / mean.VarianceMultiplier
            End If
            Dim f = (CDbl(df2) / v / p) * t2
            Dim probability = If(Finite(f), Distributions.F_RT(f, p, df2), Double.NaN)
            result.Add(New ManovaPair(row, mean, t2, p, df2, f, probability, t, raw, hotelling, bonferroni))
        Next
        Return result
    End Function

    Public Shared Function Adjust(values As IEnumerable(Of Double), adjustment As ManovaAdjustment) As Double()
        Dim input = values.ToArray()
        Dim method = MixedModelMultiplicityAdjustment.None
        Select Case adjustment
            Case ManovaAdjustment.Holm
                method = MixedModelMultiplicityAdjustment.Holm
            Case ManovaAdjustment.Bonferroni
                method = MixedModelMultiplicityAdjustment.Bonferroni
            Case ManovaAdjustment.Unadjusted
            Case Else
                Throw New ArgumentOutOfRangeException(NameOf(adjustment))
        End Select
        ' Unavailable members remain in the declared denominator and sort last.
        Dim bounded = input.Select(Function(value) If(Finite(value), value, 1.0)).ToArray()
        Dim adjusted = MixedModelReferenceGridService.AdjustPValues(bounded, method)
        For i = 0 To input.Length - 1
            If Not Finite(input(i)) Then adjusted(i) = Double.NaN
        Next
        Return adjusted
    End Function
End Class
