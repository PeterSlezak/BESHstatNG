Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic

Namespace Nca
    ''' <summary>Compares declared time boundaries with measured worksheet times.</summary>
    ''' <remarks>Uncertainty radii cover binary64 representation and arithmetic in the source units.
    ''' No time is rounded or used to deduplicate observations.</remarks>
    Public NotInheritable Class NcaTimeBoundary
        Private Const UnitRoundoff As Double = 1.1102230246251565E-16

        Private Sub New()
        End Sub

        Public Shared Function Compare(time As Double, boundary As Double, Optional timeUncertainty As Double = 0,
                                       Optional boundaryUncertainty As Double = 0) As Integer
            Dim order = time.CompareTo(boundary)
            If order = 0 Then Return 0
            Dim radius = timeUncertainty + boundaryUncertainty
            Dim distance = Math.Abs(time - boundary)
            If radius > 0 AndAlso Not Double.IsInfinity(radius) AndAlso distance <= Inflate(radius) Then Return 0
            Return order
        End Function

        ''' <summary>Finds the nearest coincident physical point in strictly time-ordered input.</summary>
        ''' <remarks>Retains the earlier observation when two matches are equidistant.</remarks>
        Public Shared Function Match(points As IReadOnlyList(Of NcaPoint), boundary As Double,
                                     Optional boundaryUncertainty As Double = 0) As NcaPoint
            Dim left = 0, right = points.Count
            While left < right
                Dim middle = left + (right - left) \ 2
                If points(middle).Time < boundary Then
                    left = middle + 1
                Else
                    right = middle
                End If
            End While
            Dim before = If(left > 0, points(left - 1), Nothing)
            Dim after = If(left < points.Count, points(left), Nothing)
            If after IsNot Nothing AndAlso after.Time = boundary Then Return after
            If before IsNot Nothing AndAlso Compare(before.Time, boundary, before.TimeUncertainty, boundaryUncertainty) <> 0 Then before = Nothing
            If after IsNot Nothing AndAlso Compare(after.Time, boundary, after.TimeUncertainty, boundaryUncertainty) <> 0 Then after = Nothing
            If before Is Nothing Then Return after
            If after Is Nothing OrElse boundary - before.Time <= after.Time - boundary Then Return before
            Return after
        End Function

        ''' <summary>Bounds error in (actual - dose) * factor using the original operands.</summary>
        Public Shared Function RelativeUncertainty(actual As Double, dose As Double, factor As Double) As Double
            If actual = dose Then Return 0
            Dim elapsed = actual - dose
            Return ScaleError(elapsed, factor, Inflate(Roundoff(actual) + Roundoff(dose) + Roundoff(elapsed)))
        End Function

        ''' <summary>Bounds error in a declared time converted to hours.</summary>
        Public Shared Function ScaleUncertainty(value As Double, factor As Double) As Double
            Return ScaleError(value, factor, Roundoff(value))
        End Function

        ''' <summary>Bounds error in the normalization and ratio used for rate-derived duration.</summary>
        Public Shared Function DerivedDurationUncertainty(dose As Double, doseFactor As Double,
                                                          rate As Double, timeFactor As Double) As Double
            Dim doseInMg = dose * doseFactor
            Dim rateMass = rate * doseFactor
            Dim rateInMgPerHour = rateMass / timeFactor
            Dim doseRadius = ScaleUncertainty(dose, doseFactor)
            Dim rateMassRadius = ScaleUncertainty(rate, doseFactor)
            Dim rateRadius = RatioError(rateMass, timeFactor, rateMassRadius, FactorError(timeFactor))
            Return RatioError(doseInMg, rateInMgPerHour, doseRadius, rateRadius)
        End Function

        Private Shared Function ScaleError(value As Double, factor As Double, radius As Double) As Double
            If factor = 1 Then Return radius
            Dim inputError = radius * Math.Abs(factor)
            Dim factorContribution = FactorError(factor) * (Math.Abs(value) + radius)
            Return Inflate(inputError + factorContribution + Roundoff(value * factor))
        End Function

        ' For positive b whose radius is rB, the propagated error is bounded by
        ' (rA / b + |a/b| * (rB / b)) / (1 - rB / b), plus rounding of the computed quotient.
        Private Shared Function RatioError(numerator As Double, denominator As Double, numeratorRadius As Double,
                                           denominatorRadius As Double) As Double
            Dim relative = denominatorRadius / Math.Abs(denominator)
            If Not (relative < 1) Then Return Double.PositiveInfinity
            Dim quotient = numerator / denominator
            Dim propagated = (numeratorRadius / Math.Abs(denominator) + Math.Abs(quotient) * relative) / (1 - relative)
            Return Inflate(propagated + Roundoff(quotient))
        End Function

        ' The unit table's integral conversion factors are exactly representable.
        Private Shared Function FactorError(factor As Double) As Double
            Return If(factor = Math.Truncate(factor), 0.0, Roundoff(factor))
        End Function

        ' u*|x| bounds the half spacing of normal doubles. Include a representable
        ' subnormal guard and inflate the few bound calculations to avoid downward rounding.
        Private Shared Function Roundoff(value As Double) As Double
            Return If(value = 0, 0.0, Math.Max(Double.Epsilon, UnitRoundoff * Math.Abs(value)))
        End Function

        Private Shared Function Inflate(radius As Double) As Double
            Return radius * (1 + 8 * UnitRoundoff)
        End Function
    End Class
End Namespace
