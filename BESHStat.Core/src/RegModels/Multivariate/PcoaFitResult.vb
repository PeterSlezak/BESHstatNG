Option Explicit On
Option Strict On

Imports System
Imports System.Threading

Namespace Multivariate
    Public Enum PcoaAxisKind
        Zero
        Positive
        Negative
    End Enum

    Public NotInheritable Class PcoaSpectrum
        Private ReadOnly roots As Double()
        Private ReadOnly distanceScale As Double
        Private ReadOnly weightScale As Double

        Friend Sub New(roots As Double(), tolerance As Double, distanceScale As Double, weightScale As Double)
            Me.roots = roots
            Me.Tolerance = tolerance
            Me.distanceScale = distanceScale
            Me.weightScale = weightScale
            For Each value In roots
                If value > tolerance Then
                    PositiveCount += 1
                    PositiveMass += value
                ElseIf value < -tolerance Then
                    NegativeCount += 1
                    NegativeMass -= value
                End If
            Next
        End Sub

        Friend ReadOnly Property PositiveMass As Double
        Friend ReadOnly Property NegativeMass As Double
        Friend ReadOnly Property Tolerance As Double

        Public ReadOnly Property PositiveCount As Integer
        Public ReadOnly Property NegativeCount As Integer
        Public ReadOnly Property Count As Integer
            Get
                Return roots.Length
            End Get
        End Property

        Public ReadOnly Property ZeroCount As Integer
            Get
                Return Count - PositiveCount - NegativeCount
            End Get
        End Property

        Public ReadOnly Property PositiveInertia As Double
            Get
                Return Restore(PositiveMass, True)
            End Get
        End Property

        Public ReadOnly Property NegativeInertia As Double
            Get
                Return Restore(NegativeMass, True)
            End Get
        End Property

        Public ReadOnly Property NegativeRatio As Double
            Get
                Return If(NegativeCount = 0, 0.0, -roots(Count - 1) / roots(0))
            End Get
        End Property

        Public Function Kind(index As Integer) As PcoaAxisKind
            If roots(index) > Tolerance Then Return PcoaAxisKind.Positive
            If roots(index) < -Tolerance Then Return PcoaAxisKind.Negative
            Return PcoaAxisKind.Zero
        End Function

        Public Function Eigenvalue(index As Integer) As Double
            Return Restore(roots(index), Kind(index) <> PcoaAxisKind.Zero)
        End Function

        Public Function PositiveShare(index As Integer) As Double
            Return If(Kind(index) = PcoaAxisKind.Positive, roots(index) / PositiveMass, 0.0)
        End Function

        Friend Function Root(index As Integer) As Double
            Return roots(index)
        End Function

        Private Function Restore(value As Double, requireNonzero As Boolean) As Double
            Return PcoaNumericScale.Restore(value, distanceScale, distanceScale, weightScale, requireNonzero)
        End Function
    End Class

    Public NotInheritable Class PcoaFitResult
        Private ReadOnly original As Double(,)
        Private ReadOnly effective As Double(,)
        Private ReadOnly gram As Double(,)
        Private ReadOnly weighted As Double(,)
        Private ReadOnly scores As Double(,)
        Private ReadOnly distanceScale As Double
        Private ReadOnly weightScale As Double

        Friend Sub New(original As Double(,), effective As Double(,), gram As Double(,), weighted As Double(,),
                       scores As Double(,), distanceScale As Double, weightScale As Double,
                       originalSpectrum As PcoaSpectrum, effectiveSpectrum As PcoaSpectrum, correction As PcoaCorrection,
                       constant As Double, normalizedInput As Boolean, dimensions As Double, requested As Integer, retained As Integer)
            Me.original = original
            Me.effective = effective
            Me.gram = gram
            Me.weighted = weighted
            Me.scores = scores
            Me.distanceScale = distanceScale
            Me.weightScale = weightScale
            Me.OriginalSpectrum = originalSpectrum
            Me.EffectiveSpectrum = effectiveSpectrum
            Me.Correction = correction
            Me.NormalizedInput = normalizedInput
            Me.DimensionOption = dimensions
            Me.RequestedDimensions = requested
            Me.RetainedDimensions = retained
            If correction = PcoaCorrection.Lingoes Then
                CorrectionConstant = PcoaNumericScale.Restore(constant, distanceScale, distanceScale)
                SquaredDistanceAddition = PcoaNumericScale.Restore(2.0 * constant, distanceScale, distanceScale)
            Else
                CorrectionConstant = PcoaNumericScale.Restore(constant, distanceScale)
            End If
            Dim retainedMass = 0.0
            For axis = 0 To retained - 1
                retainedMass += effectiveSpectrum.Root(axis)
            Next
            Gof1 = retainedMass / (effectiveSpectrum.PositiveMass + effectiveSpectrum.NegativeMass)
            Gof2 = retainedMass / effectiveSpectrum.PositiveMass
            SplitsTie = retained < effectiveSpectrum.PositiveCount AndAlso
                effectiveSpectrum.Root(retained - 1) - effectiveSpectrum.Root(retained) <= 2.0 * effectiveSpectrum.Tolerance
        End Sub

        Public ReadOnly Property OriginalSpectrum As PcoaSpectrum
        Public ReadOnly Property EffectiveSpectrum As PcoaSpectrum
        Public ReadOnly Property Correction As PcoaCorrection
        Public ReadOnly Property CorrectionConstant As Double
        Public ReadOnly Property SquaredDistanceAddition As Double
        Public ReadOnly Property NormalizedInput As Boolean
        Public ReadOnly Property DimensionOption As Double
        Public ReadOnly Property RequestedDimensions As Integer
        Public ReadOnly Property RetainedDimensions As Integer
        Public ReadOnly Property Gof1 As Double
        Public ReadOnly Property Gof2 As Double
        Public ReadOnly Property SplitsTie As Boolean
        Public ReadOnly Property ObjectCount As Integer
            Get
                Return original.GetLength(0)
            End Get
        End Property

        Public Function PositiveCoordinate(row As Integer, axis As Integer) As Double
            If axis < 0 OrElse axis >= RetainedDimensions Then Throw New ArgumentOutOfRangeException(NameOf(axis))
            Return PcoaNumericScale.Restore(scores(row, axis), distanceScale, requireNonzero:=False)
        End Function

        Public Function NegativeCoordinate(row As Integer, axis As Integer) As Double
            If axis < 0 OrElse axis >= EffectiveSpectrum.NegativeCount Then Throw New ArgumentOutOfRangeException(NameOf(axis))
            Return PcoaNumericScale.Restore(scores(row, ObjectCount - EffectiveSpectrum.NegativeCount + axis),
                                            distanceScale, requireNonzero:=False)
        End Function

        Public Function MatrixValue(kind As PcoaMatrix, row As Integer, column As Integer) As Double
            Select Case kind
                Case PcoaMatrix.Original
                    Return PcoaNumericScale.Restore(original(row, column), distanceScale)
                Case PcoaMatrix.Effective
                    Return PcoaNumericScale.Restore(effective(row, column), distanceScale)
                Case PcoaMatrix.CenteredGram
                    Return PcoaNumericScale.Restore(gram(row, column), distanceScale, distanceScale, requireNonzero:=False)
                Case PcoaMatrix.WeightedGram
                    Return PcoaNumericScale.Restore(weighted(row, column), distanceScale, distanceScale, weightScale, False)
                Case PcoaMatrix.CenteredSquaredDistances
                    Return PcoaNumericScale.Restore(-2.0 * gram(row, column), distanceScale, distanceScale, requireNonzero:=False)
                Case PcoaMatrix.WeightedCenteredSquaredDistances
                    Return PcoaNumericScale.Restore(-2.0 * weighted(row, column), distanceScale, distanceScale, weightScale, False)
                Case PcoaMatrix.Fitted
                    Return PcoaNumericScale.Restore(FittedDistance(row, column), distanceScale, requireNonzero:=False)
                Case PcoaMatrix.Residuals
                    Return PcoaNumericScale.Restore(effective(row, column) - FittedDistance(row, column),
                                                    distanceScale, requireNonzero:=False)
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(kind))
            End Select
        End Function

        Private Function FittedDistance(i As Integer, j As Integer) As Double
            Dim squares = 0.0
            For axis = 0 To RetainedDimensions - 1
                Dim difference = scores(i, axis) - scores(j, axis)
                squares += difference * difference
            Next
            Return Math.Sqrt(squares)
        End Function
    End Class

    Friend Module PcoaNumericScale
        ' Accumulate binary exponents separately to avoid intermediate overflow/underflow
        ' when a distance unit is squared and then multiplied by a case-weight unit.
        Friend Function Restore(value As Double, first As Double, Optional second As Double = 1.0,
                                Optional third As Double = 1.0, Optional requireNonzero As Boolean = True) As Double
            If value = 0.0 Then Return 0.0
            If Not PcoaDistances.IsFinite(value) Then Throw New ArithmeticException("PCoA produced a nonfinite intermediate result.")
            Dim exponent = 0
            Dim mantissa = Fraction(Math.Abs(value), exponent) * Fraction(first, exponent) *
                           Fraction(second, exponent) * Fraction(third, exponent)
            mantissa = Fraction(mantissa, exponent)
            Dim restored As Double
            If exponent < -1022 Then
                restored = mantissa * Math.Pow(2.0, exponent + 1022) * Math.Pow(2.0, -1022)
            Else
                restored = mantissa * Math.Pow(2.0, exponent)
            End If
            If Not PcoaDistances.IsFinite(restored) OrElse (restored = 0.0 AndAlso requireNonzero) Then
                Throw New ArithmeticException("A PCoA result is outside the representable scale. Change the distance or weight units.")
            End If
            Return If(value < 0.0, -restored, restored)
        End Function

        Private Function Fraction(value As Double, ByRef exponent As Integer) As Double
            Dim bits = BitConverter.DoubleToInt64Bits(value)
            Dim biased = CInt(bits >> 52)
            If biased = 0 Then
                bits = BitConverter.DoubleToInt64Bits(value * 18014398509481984.0)
                biased = CInt(bits >> 52)
                exponent -= 54
            End If
            exponent += biased - 1023
            Return BitConverter.Int64BitsToDouble((bits And &HFFFFFFFFFFFFFL) Or &H3FF0000000000000L)
        End Function
    End Module
End Namespace
