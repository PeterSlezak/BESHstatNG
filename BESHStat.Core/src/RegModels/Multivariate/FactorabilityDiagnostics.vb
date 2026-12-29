Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Threading
Imports BESHStatNG.Core.Matrix

Namespace Multivariate
    ''' <summary>Factorability of the complete-case sample correlation matrix.</summary>
    Friend NotInheritable Class FactorabilityDiagnostics
        Private Const MachineEpsilon As Double = 2.2204460492503131E-16
        Private ReadOnly _notices As New List(Of KeyValuePair(Of String, String))

        Private Sub New(count As Integer)
            NominalDegreesOfFreedom = CInt(CLng(count) * (count - 1) \ 2)
            Msa = New Double(count - 1) {}
            AntiImage = New Double(count - 1, count - 1) {}
            For i = 0 To count - 1
                Msa(i) = Double.NaN
                For j = 0 To count - 1
                    AntiImage(i, j) = Double.NaN
                Next
            Next
        End Sub

        Friend Property Determinant As Double = Double.NaN
        Friend Property Kmo As Double = Double.NaN
        Friend Property Msa As Double()
        Friend Property AntiImage As Double(,)
        Friend Property BartlettStatistic As Double = Double.NaN
        Friend Property BartlettProbability As Double = Double.NaN
        Friend ReadOnly Property NominalDegreesOfFreedom As Integer

        Friend ReadOnly Property Notices As IReadOnlyList(Of KeyValuePair(Of String, String))
            Get
                Return _notices.AsReadOnly()
            End Get
        End Property

        Friend Shared Function Compute(sample(,) As Double, sampleSize As Integer,
                                       cancellation As CancellationToken) As FactorabilityDiagnostics
            Dim count = sample.GetLength(0)
            Dim result As New FactorabilityDiagnostics(count)
            ' Allow a dimension-scaled roundoff floor, independent of the fit tolerance.
            Dim resolution = 32.0R * count * MachineEpsilon
            Dim correlation = UnitDiagonalCorrelation(sample, cancellation)
            If correlation Is Nothing Then
                result.Warn("correlation-unresolved", "The sample correlation matrix could not be represented. Factorability diagnostics are unavailable.")
                Return result
            End If
            If sampleSize <= count Then
                result.Determinant = 0.0
                result.Warn("bartlett-sample", "Bartlett’s sphericity inference requires more complete observations than variables. The sample correlation matrix is singular, so KMO, MSA and the anti-image matrix are also unavailable.")
                Return result
            End If
            If HasCollinearPair(correlation) Then
                result.Singular()
                Return result
            End If

            Dim fault As Integer
            Dim lower = MatrixFactorizationCore.Cholesky(correlation, fault, errorRaise:=False)
            Dim logDeterminant As Double
            For i = 0 To count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim diagonal = lower(i, i)
                If Not Finite(diagonal) Then Exit For
                If fault <> 0 AndAlso diagonal = 0.0 AndAlso NullSchurColumn(correlation, lower, i) Then
                    result.Singular()
                    Return result
                End If
                If diagonal <= Math.Sqrt(resolution) Then
                    result.Warn("correlation-unresolved", "A positive-definite sample correlation matrix could not be resolved. Factorability diagnostics are unavailable.")
                    Return result
                End If
                logDeterminant += 2.0 * Math.Log(diagonal)
            Next
            If fault <> 0 OrElse Not Finite(logDeterminant) OrElse Not FiniteMatrix(lower) OrElse logDeterminant > 0.0 Then
                result.Warn("correlation-unresolved", "A positive-definite sample correlation matrix could not be resolved. Factorability diagnostics are unavailable.")
                Return result
            End If

            Dim determinant = Math.Exp(logDeterminant)
            If determinant > 0.0 Then
                result.Determinant = determinant
            Else
                result.Warn("determinant-underflow", "The determinant is positive and too small to display numerically. Bartlett’s sphericity inference uses its logarithm.")
            End If
            result.ComputeBartlett(count, sampleSize, logDeterminant)
            result.ComputeInverseBased(correlation, lower, resolution, cancellation)
            Return result
        End Function

        Private Shared Function UnitDiagonalCorrelation(sample(,) As Double, cancellation As CancellationToken) As Double(,)
            Dim length = sample.GetLength(0)
            Dim correlation(length - 1, length - 1) As Double
            Dim roots(length - 1) As Double
            For i = 0 To length - 1
                Dim diagonal = sample(i, i)
                If diagonal <= 0.0 OrElse Not Finite(diagonal) Then Return Nothing
                roots(i) = Math.Sqrt(diagonal)
                correlation(i, i) = 1.0
            Next
            For i = 0 To length - 2
                cancellation.ThrowIfCancellationRequested()
                For j = i + 1 To length - 1
                    Dim raw = sample(i, j)
                    If raw <> sample(j, i) OrElse Not Finite(raw) Then Return Nothing
                    ' A common variance cancels exactly, including in duplicate columns.
                    Dim scaled = If(sample(i, i) = sample(j, j), raw / sample(i, i), raw / roots(i) / roots(j))
                    If Not Finite(scaled) OrElse Math.Abs(scaled) > 1.0 Then Return Nothing
                    correlation(i, j) = scaled
                    correlation(j, i) = scaled
                Next
            Next
            Return correlation
        End Function

        Private Shared Function NullSchurColumn(correlation(,) As Double, lower(,) As Double, pivot As Integer) As Boolean
            For i = pivot + 1 To lower.GetUpperBound(0)
                Dim product = 0.0
                For j = 0 To pivot - 1
                    product += lower(i, j) * lower(pivot, j)
                Next
                If correlation(i, pivot) <> product Then Return False
            Next
            Return True
        End Function

        Private Shared Function HasCollinearPair(correlation(,) As Double) As Boolean
            Dim last = correlation.GetUpperBound(0)
            For i = 0 To last - 1
                For j = i + 1 To last
                    Dim signed = correlation(i, j)
                    If Math.Abs(signed) <> 1.0 Then Continue For
                    Dim same = True
                    For k = 0 To last
                        If correlation(i, k) = signed * correlation(j, k) Then Continue For
                        same = False
                        Exit For
                    Next
                    If same Then Return True
                Next
            Next
            Return False
        End Function

        Private Sub ComputeBartlett(count As Integer, sampleSize As Integer, logDeterminant As Double)
            Dim correction = sampleSize - 1.0 - (2.0 * count + 5.0) / 6.0
            If NominalDegreesOfFreedom <= 0 OrElse correction <= 0.0 Then
                Warn("bartlett-sample", "The effective sample is outside the domain for Bartlett’s sphericity inference.")
                Return
            End If
            Dim statistic = -correction * logDeterminant
            If Not Finite(statistic) OrElse statistic < 0.0 Then
                Warn("bartlett-unresolved", "Bartlett’s sphericity statistic or upper-tail probability is unavailable at the working numerical scale.")
                Return
            End If
            BartlettStatistic = If(statistic = 0.0, 0.0, statistic)
            Dim probability = StatisticalSpecialFunctions.UpperIncompleteGamma(NominalDegreesOfFreedom / 2.0, statistic / 2.0)
            If Finite(probability) AndAlso probability > 0.0 AndAlso probability <= 1.0 Then
                BartlettProbability = probability
            Else
                Warn("bartlett-unresolved", "Bartlett’s sphericity statistic or upper-tail probability is unavailable at the working numerical scale.")
            End If
        End Sub

        Private Sub ComputeInverseBased(correlation(,) As Double, lower(,) As Double, resolution As Double,
                                        cancellation As CancellationToken)
            cancellation.ThrowIfCancellationRequested()
            Dim inverse = MatrixFactorizationCore.CholeskyInverse(lower)
            Dim condition = InfinityNorm(correlation) * InfinityNorm(inverse)
            If Not Finite(condition) OrElse condition * resolution >= 1.0 Then
                InverseUnresolved()
                Return
            End If
            Dim count = Msa.Length
            Dim roots(count - 1) As Double
            For i = 0 To count - 1
                Dim value = inverse(i, i)
                If value <= 0.0 OrElse Not Finite(value) Then
                    InverseUnresolved()
                    Return
                End If
                roots(i) = Math.Sqrt(value)
            Next

            Dim correlations(count - 1, count - 1) As Double
            Dim perVariable(count - 1) As KmoTotals
            Dim overall As KmoTotals
            For i = 0 To count - 1
                cancellation.ThrowIfCancellationRequested()
                correlations(i, i) = 1.0
                For j = i + 1 To count - 1
                    Dim part = -inverse(i, j) / roots(i) / roots(j)
                    If Not Finite(part) OrElse Math.Abs(part) > 1.0 + resolution Then
                        InverseUnresolved()
                        Return
                    End If
                    part = Math.Max(-1.0, Math.Min(1.0, part))
                    correlations(i, j) = part
                    correlations(j, i) = part
                    Dim marginal = correlation(i, j)
                    perVariable(i).Add(marginal, part)
                    perVariable(j).Add(marginal, part)
                    overall.Add(marginal, part)
                Next
            Next
            AntiImage = correlations
            Kmo = overall.Ratio()
            Dim missingDenominator = Double.IsNaN(Kmo)
            For i = 0 To count - 1
                Msa(i) = perVariable(i).Ratio()
                missingDenominator = missingDenominator OrElse Double.IsNaN(Msa(i))
            Next
            If missingDenominator Then
                Warn("kmo-msa-denominator", "Blank KMO or MSA values indicate a zero denominator in the squared-correlation ratio.")
            End If
        End Sub

        Private Shared Function InfinityNorm(values(,) As Double) As Double
            Dim largest = 0.0
            For i = 0 To values.GetUpperBound(0)
                Dim sum = 0.0
                For j = 0 To values.GetUpperBound(1)
                    sum += Math.Abs(values(i, j))
                Next
                largest = Math.Max(largest, sum)
            Next
            Return largest
        End Function

        Private Shared Function FiniteMatrix(values(,) As Double) As Boolean
            For Each value As Double In values
                If Not Finite(value) Then Return False
            Next
            Return True
        End Function

        Private Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        Friend Shared Function ReportValue(value As Double) As Object
            Return If(Finite(value), CObj(value), Nothing)
        End Function

        Friend Function ReportAntiImage() As Object(,)
            Dim count = Msa.Length
            Dim values(count - 1, count - 1) As Object
            For i = 0 To count - 1
                For j = 0 To count - 1
                    values(i, j) = ReportValue(AntiImage(i, j))
                Next
            Next
            Return values
        End Function

        Private Sub Singular()
            Determinant = 0.0
            Warn("correlation-singular", "The sample correlation matrix is singular. Bartlett’s sphericity inference, KMO, MSA and the anti-image matrix are unavailable.")
        End Sub

        Private Sub InverseUnresolved()
            Warn("inverse-unresolved", "The inverse of the sample correlation matrix could not be resolved. KMO, MSA and the anti-image matrix are unavailable.")
        End Sub

        Private Sub Warn(reason As String, message As String)
            _notices.Add(New KeyValuePair(Of String, String)("diagnostics-" & reason, message))
        End Sub

        Private Structure KmoTotals
            Private _scale As Double
            Private _marginal As Double
            Private _partial As Double

            Friend Sub Add(marginal As Double, partialCorrelation As Double)
                Dim magnitude = Math.Max(Math.Abs(marginal), Math.Abs(partialCorrelation))
                If magnitude = 0.0 Then Return
                If magnitude > _scale Then
                    Dim multiplier = _scale / magnitude
                    _marginal *= multiplier * multiplier
                    _partial *= multiplier * multiplier
                    _scale = magnitude
                End If
                Dim scaledMarginal = marginal / _scale
                Dim scaledPartial = partialCorrelation / _scale
                _marginal += scaledMarginal * scaledMarginal
                _partial += scaledPartial * scaledPartial
            End Sub

            Friend Function Ratio() As Double
                If _scale = 0.0 Then Return Double.NaN
                Return _marginal / (_marginal + _partial)
            End Function
        End Structure
    End Class
End Namespace
