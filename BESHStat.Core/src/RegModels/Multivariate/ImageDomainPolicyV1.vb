Option Explicit On
Option Strict On

Imports System

Namespace Multivariate
    ''' <summary>Stable image-only domain error; no factor solution is returned.</summary>
    Public NotInheritable Class ImageDomainExceptionV1
        Inherits ArgumentException
        Public ReadOnly Property Status As String
        Public Sub New(code As String)
            MyBase.New("IMAGE_DOMAIN_V1:" & code)
            Status = code
        End Sub
    End Class

    ''' <summary>Dimensionless checks on the supplied correlation scale, independent of solver epsilon.</summary>
    Public Module ImageDomainPolicyV1
        Private Const UnitRoundoff As Double = 0.0000000000000002220446049250313

        Public Sub Validate(analysis(,) As Double, correlation(,) As Double)
            If analysis Is Nothing OrElse correlation Is Nothing Then Fail("INVALID_SHAPE")
            Dim n As Integer = correlation.GetLength(0)
            If n = 0 OrElse correlation.GetLength(1) <> n OrElse analysis.GetLength(0) <> n OrElse analysis.GetLength(1) <> n Then Fail("INVALID_SHAPE")
            Dim tolerance As Double = 256 * n * UnitRoundoff
            For i As Integer = 0 To n - 1
                If Not Finite(analysis(i, i)) OrElse analysis(i, i) <= 0 Then Fail("INVALID_VARIANCE")
            Next
            For i As Integer = 0 To n - 1
                For j As Integer = 0 To n - 1
                    If Not Finite(correlation(i, j)) OrElse Not Finite(analysis(i, j)) Then Fail("NONFINITE_INPUT")
                    If Math.Abs(correlation(i, j) - correlation(j, i)) > tolerance Then Fail("ASYMMETRIC_INPUT")
                    Dim standardized As Double = (analysis(i, j) / Math.Sqrt(analysis(i, i))) / Math.Sqrt(analysis(j, j))
                    Dim opposite As Double = (analysis(j, i) / Math.Sqrt(analysis(i, i))) / Math.Sqrt(analysis(j, j))
                    If Math.Abs(standardized - opposite) > tolerance Then Fail("ASYMMETRIC_INPUT")
                    If Math.Abs(standardized - correlation(i, j)) > tolerance Then Fail("INCONSISTENT_CORRELATION")
                    If i = j AndAlso Math.Abs(correlation(i, i) - 1) > tolerance Then Fail("NONUNIT_CORRELATION_DIAGONAL")
                Next
            Next
            ' Cholesky on dimensionless R: a negative pivot certifies inadmissibility;
            ' a pivot within the rounding envelope has no certified positive sign.
            ' No jitter, pseudoinverse or sign repair is applied.
            Dim spectrum = SignedSpectrum(correlation)
            Dim minimum As Double = Double.PositiveInfinity, maximum As Double = 0
            For Each value As Double In spectrum
                If Not Finite(value) Then Fail("UNCERTIFIED_SPECTRUM")
                minimum = Math.Min(minimum, value) : maximum = Math.Max(maximum, value)
            Next
            If minimum < -tolerance * Math.Max(1, maximum) Then Fail("INDEFINITE")
            If minimum <= 4 * tolerance * Math.Max(1, maximum) Then Fail("SINGULAR_OR_NUMERICALLY_INDETERMINATE")
            Dim lower(n - 1, n - 1) As Double
            For i As Integer = 0 To n - 1
                For j As Integer = 0 To i
                    Dim value As Double = correlation(i, j)
                    For k As Integer = 0 To j - 1
                        value -= lower(i, k) * lower(j, k)
                    Next
                    If i = j Then
                        If value < -tolerance Then Fail("INDEFINITE")
                        If value <= tolerance Then Fail("SINGULAR_OR_NUMERICALLY_INDETERMINATE")
                        lower(i, j) = Math.Sqrt(value)
                    Else
                        lower(i, j) = value / lower(j, j)
                    End If
                Next
            Next
        End Sub

        Public Sub ValidateInverse(correlation(,) As Double, inverse(,) As Double)
            Dim n As Integer = correlation.GetLength(0)
            Dim normR As Double = 0, normInv As Double = 0, residual As Double = 0
            For i As Integer = 0 To n - 1
                Dim rowR As Double = 0, rowInv As Double = 0, rowResidual As Double = 0
                If Not Finite(inverse(i, i)) OrElse inverse(i, i) <= 0 Then Fail("UNCERTIFIED_INVERSE")
                For j As Integer = 0 To n - 1
                    If Not Finite(inverse(i, j)) Then Fail("UNCERTIFIED_INVERSE")
                    rowR += Math.Abs(correlation(i, j)) : rowInv += Math.Abs(inverse(i, j))
                    Dim v As Double = If(i = j, -1.0, 0.0)
                    For k As Integer = 0 To n - 1
                        v += correlation(i, k) * inverse(k, j)
                    Next
                    rowResidual += Math.Abs(v)
                Next
                normR = Math.Max(normR, rowR) : normInv = Math.Max(normInv, rowInv)
                residual = Math.Max(residual, rowResidual)
            Next
            Dim bound As Double = 256 * n * UnitRoundoff
            If Not Finite(normR * normInv) OrElse residual / Math.Max(1, normR * normInv) > bound Then Fail("UNCERTIFIED_INVERSE")
            If normR * normInv * bound >= 0.01 Then Fail("CONDITIONING_NUMERICALLY_INDETERMINATE")
        End Sub

        Public Sub ValidateProjectedCovariance(image(,) As Double)
            Dim n As Integer = image.GetLength(0)
            Dim bound As Double = 256 * n * UnitRoundoff
            For i As Integer = 0 To n - 1
                If Not Finite(image(i, i)) Then Fail("NONFINITE_IMAGE_VARIANCE")
                If image(i, i) = 0 Then Fail("ZERO_IMAGE_VARIANCE")
                If image(i, i) <= bound Then Fail("IMAGE_VARIANCE_NUMERICALLY_INDETERMINATE")
            Next
            For i As Integer = 0 To n - 1
                For j As Integer = 0 To n - 1
                    Dim scale As Double = Math.Sqrt(image(i, i)) * Math.Sqrt(image(j, j))
                    If Not Finite(image(i, j)) OrElse Math.Abs(image(i, j) - image(j, i)) / scale > 16 * bound Then Fail("UNCERTIFIED_IMAGE_SYMMETRY")
                    If Math.Abs(image(i, j) / scale) > 1 + 16 * bound Then Fail("UNCERTIFIED_IMAGE_CORRELATION")
                Next
            Next
            Dim spectrum = SignedSpectrum(image)
            Dim maximum As Double = 1
            For Each value As Double In spectrum
                If Not Finite(value) Then Fail("UNCERTIFIED_IMAGE_SPECTRUM")
                maximum = Math.Max(maximum, Math.Abs(value))
            Next
            For Each value As Double In spectrum
                If value < -16 * bound * maximum Then Fail("INDEFINITE_PROJECTED_IMAGE")
            Next
        End Sub

        ' Existing EigenJk returns singular magnitudes. Use orthogonal right
        ' singular vectors, signed Rayleigh values and verified eigen residuals
        ' here only; no change to any generic factor/eigen algorithm.
        Private Function SignedSpectrum(matrix As Double(,)) As Double()
            Dim n As Integer = matrix.GetLength(0)
            Dim svd = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.DecomposeSvd(matrix)
            Dim values(n - 1) As Double, norm As Double = 0
            For i As Integer = 0 To n - 1
                Dim row As Double = 0
                For j As Integer = 0 To n - 1 : row += Math.Abs(matrix(i, j)) : Next
                norm = Math.Max(norm, row)
            Next
            For k As Integer = 0 To n - 1
                Dim product(n - 1) As Double
                For i As Integer = 0 To n - 1
                    For j As Integer = 0 To n - 1 : product(i) += matrix(i, j) * svd.V(j, k) : Next
                    values(k) += svd.V(i, k) * product(i)
                Next
                For i As Integer = 0 To n - 1
                    If Math.Abs(product(i) - values(k) * svd.V(i, k)) > 4096 * n * UnitRoundoff * Math.Max(1, norm) Then Fail("UNCERTIFIED_SIGNED_SPECTRUM")
                Next
            Next
            Return values
        End Function

        Private Function Finite(x As Double) As Boolean
            Return Not Double.IsNaN(x) AndAlso Not Double.IsInfinity(x)
        End Function
        Private Sub Fail(code As String)
            Throw New ImageDomainExceptionV1(code)
        End Sub
    End Module
End Namespace
