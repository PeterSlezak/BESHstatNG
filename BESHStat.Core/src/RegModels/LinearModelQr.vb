Option Strict On

Imports System
Imports BESHStatNG.Core.AppInfrastructure

Namespace regression
    ''' <summary>
    ''' Column-pivoted Householder factorization of a scaled weighted design.
    ''' Two-component arithmetic retains the supplied binary64 values and enough
    ''' guard digits for the raw-coefficient inference of ill-conditioned LM fits.
    ''' </summary>
    Partial Friend NotInheritable Class LinearModelQr
        Private ReadOnly source As LinearModelWeightedDesign
        Private ReadOnly factors(,) As LinearModelNumber
        Private ReadOnly tau() As LinearModelNumber
        Private ReadOnly transformed() As LinearModelNumber
        Private ReadOnly order() As Integer
        Private ReadOnly rows, width As Integer
        Private ReadOnly exactConstant As Double?

        Friend Sub New(source As LinearModelWeightedDesign, columns As Integer(), Optional includesIntercept As Boolean = False,
                       Optional cancellation As Threading.CancellationToken = Nothing, Optional checkHostCancellation As Boolean = False)
            Me.source = source
            rows = source.Response.Length
            width = columns.Length
            ReDim factors(rows - 1, width - 1), tau(width - 1)
            order = DirectCast(columns.Clone(), Integer())
            transformed = DirectCast(source.Response.Clone(), LinearModelNumber())
            Dim maxNorm As Double = 0.0R
            For col As Integer = 0 To width - 1
                For row As Integer = 0 To rows - 1
                    factors(row, col) = source.Values(row, columns(col))
                Next
                maxNorm = Math.Max(maxNorm, NormSquared(col, 0).Value)
            Next
            Dim threshold = Math.Sqrt(maxNorm) * 0.0000000000001R
            For stepIndex As Integer = 0 To width - 1
                cancellation.ThrowIfCancellationRequested()
                If checkHostCancellation Then CoreServices.Regression.ThrowIfCancellationRequested()
                Dim pivot = stepIndex
                Dim largest = NormSquared(stepIndex, stepIndex)
                For col As Integer = stepIndex + 1 To width - 1
                    Dim candidate = NormSquared(col, stepIndex)
                    If candidate.Value > largest.Value Then
                        pivot = col
                        largest = candidate
                    End If
                Next
                Dim norm = LinearModelNumber.Sqrt(largest)
                If norm.Value <= threshold Then Throw New InvalidOperationException("The linear-model design is rank deficient at working precision.")
                SwapColumns(stepIndex, pivot)
                Dim first = factors(stepIndex, stepIndex)
                Dim diagonal = If(first.Value >= 0.0R, -norm, norm)
                Dim leading = first - diagonal
                tau(stepIndex) = -leading / diagonal
                factors(stepIndex, stepIndex) = diagonal
                For row As Integer = stepIndex + 1 To rows - 1
                    factors(row, stepIndex) /= leading
                Next
                For col As Integer = stepIndex + 1 To width - 1
                    Dim dot = factors(stepIndex, col)
                    For row As Integer = stepIndex + 1 To rows - 1
                        dot += factors(row, stepIndex) * factors(row, col)
                    Next
                    Dim change = tau(stepIndex) * dot
                    factors(stepIndex, col) -= change
                    For row As Integer = stepIndex + 1 To rows - 1
                        factors(row, col) -= factors(row, stepIndex) * change
                    Next
                Next
                Reflect(transformed, stepIndex)
            Next
            If includesIntercept AndAlso source.ConstantResponse.HasValue Then
                exactConstant = source.ConstantResponse
                Array.Clear(transformed, width, rows - width)
            End If
            Dim sum As LinearModelNumber = 0.0R
            For row As Integer = width To rows - 1
                sum += transformed(row) * transformed(row)
            Next
            ResidualSum = sum
        End Sub

        Friend ReadOnly Property ResidualSum As LinearModelNumber

        ' l' beta uses R^-T D^-1 P' l. Its squared norm is the unscaled variance.
        Friend Function ContrastCoordinates(contrast As Double()) As LinearModelNumber()
            Dim coordinates(width - 1) As LinearModelNumber
            For row = 0 To width - 1
                Dim value As LinearModelNumber = New LinearModelNumber(contrast(order(row))) / source.Scales(order(row))
                For col = 0 To row - 1
                    value -= factors(col, row) * coordinates(col)
                Next
                coordinates(row) = value / factors(row, row)
            Next
            Return coordinates
        End Function

        Friend ReadOnly Property RelativeDiagonal As Double
            Get
                Return Math.Abs((factors(width - 1, width - 1) / factors(0, 0)).Value)
            End Get
        End Property

        Private Function NormSquared(col As Integer, firstRow As Integer) As LinearModelNumber
            Dim sum As LinearModelNumber = 0.0R
            For row As Integer = firstRow To rows - 1
                sum += factors(row, col) * factors(row, col)
            Next
            Return sum
        End Function

        Private Sub SwapColumns(first As Integer, second As Integer)
            If first = second Then Return
            For row As Integer = 0 To rows - 1
                Dim value = factors(row, first)
                factors(row, first) = factors(row, second)
                factors(row, second) = value
            Next
            Dim column = order(first)
            order(first) = order(second)
            order(second) = column
        End Sub

        Private Sub Reflect(vector As LinearModelNumber(), index As Integer)
            Dim dot = vector(index)
            For row As Integer = index + 1 To rows - 1
                dot += factors(row, index) * vector(row)
            Next
            Dim change = tau(index) * dot
            vector(index) -= change
            For row As Integer = index + 1 To rows - 1
                vector(row) -= factors(row, index) * change
            Next
        End Sub

        Friend Function Coefficients() As LinearModelNumber()
            Dim scaled(width - 1) As LinearModelNumber, output(width - 1) As LinearModelNumber
            If exactConstant.HasValue Then
                output(0) = exactConstant.Value
                Return output
            End If
            For row As Integer = width - 1 To 0 Step -1
                Dim value = transformed(row)
                For col As Integer = row + 1 To width - 1
                    value -= factors(row, col) * scaled(col)
                Next
                scaled(row) = value / factors(row, row)
                output(order(row)) = (scaled(row) * source.ResponseScale) / source.Scales(order(row))
            Next
            Return output
        End Function

        Friend Sub Inference(df As Integer, includeCovariance As Boolean, ByRef standardErrors As Double(), ByRef covariance(,) As Double)
            Dim rootMse = LinearModelNumber.Sqrt(ResidualSum / CDbl(df))
            Dim inverse = InverseTriangle()
            ReDim standardErrors(width - 1)
            For row As Integer = 0 To width - 1
                Dim scale = rootMse * source.ResponseScale / source.Scales(order(row))
                standardErrors(order(row)) = (LinearModelNumber.Sqrt(InverseRowNorm(inverse, row)) * scale).Value
                If Not includeCovariance Then Continue For
                For col As Integer = row To width - 1
                    inverse(row, col) *= scale
                Next
            Next
            covariance = Nothing
            If Not includeCovariance Then Return
            ReDim covariance(width - 1, width - 1)
            For first As Integer = 0 To width - 1
                For second As Integer = first To width - 1
                    Dim dot As LinearModelNumber = 0.0R
                    For col As Integer = second To width - 1
                        dot += inverse(first, col) * inverse(second, col)
                    Next
                    covariance(order(first), order(second)) = dot.Value
                    covariance(order(second), order(first)) = dot.Value
                Next
            Next
        End Sub

        Friend Function VarianceInflation(firstPredictor As Integer) As Double()
            Dim inverse = InverseTriangle()
            Dim output(width - firstPredictor - 1) As Double
            For row As Integer = 0 To width - 1
                Dim column = order(row)
                If column < firstPredictor Then Continue For
                output(column - firstPredictor) = (InverseRowNorm(inverse, row) * source.CenteredNorm(column)).Value
            Next
            Return output
        End Function

        Private Function InverseTriangle() As LinearModelNumber(,)
            Dim inverse(width - 1, width - 1) As LinearModelNumber
            For col As Integer = 0 To width - 1
                For row As Integer = col To 0 Step -1
                    Dim value As LinearModelNumber = If(row = col, 1.0R, 0.0R)
                    For j As Integer = row + 1 To col
                        value -= factors(row, j) * inverse(j, col)
                    Next
                    inverse(row, col) = value / factors(row, row)
                Next
            Next
            Return inverse
        End Function

        Private Function InverseRowNorm(inverse(,) As LinearModelNumber, row As Integer) As LinearModelNumber
            Dim norm As LinearModelNumber = 0.0R
            For col As Integer = row To width - 1
                norm += inverse(row, col) * inverse(row, col)
            Next
            Return norm
        End Function

        Friend Function ResidualVector() As LinearModelNumber()
            Dim vector(rows - 1) As LinearModelNumber
            Array.Copy(transformed, width, vector, width, rows - width)
            For index As Integer = width - 1 To 0 Step -1
                Reflect(vector, index)
            Next
            Return vector
        End Function

        Private Function UnitColumn(index As Integer, vector As LinearModelNumber()) As LinearModelNumber()
            Array.Clear(vector, 0, rows)
            vector(index) = 1.0R
            For reflection As Integer = width - 1 To 0 Step -1
                Reflect(vector, reflection)
            Next
            Return vector
        End Function

        Friend Sub Leverage(ByRef hat() As Double, ByRef complements() As LinearModelNumber,
                            Optional q As LinearModelNumber(,) = Nothing)
            Dim sums(rows - 1) As LinearModelNumber
            Dim vector(rows - 1) As LinearModelNumber
            For col As Integer = 0 To width - 1
                If q Is Nothing Then UnitColumn(col, vector)
                For row As Integer = 0 To rows - 1
                    Dim value = If(q Is Nothing, vector(row), q(row, col))
                    sums(row) += value * value
                Next
            Next
            ReDim hat(rows - 1), complements(rows - 1)
            Dim roundoff = (rows + width) * Math.Pow(2.0R, -100.0R)
            For row As Integer = 0 To rows - 1
                Dim complement As LinearModelNumber = New LinearModelNumber(1.0R) - sums(row)
                If complement.Value < 0.00000001R Then
                    ' Near unit leverage, compute the squared orthogonal residual of e_i directly.
                    ' One work vector is enough, even when the design has many rows.
                    Array.Clear(vector, 0, rows)
                    vector(row) = 1.0R
                    For index As Integer = 0 To width - 1
                        Reflect(vector, index)
                    Next
                    complement = 0.0R
                    For index As Integer = width To rows - 1
                        complement += vector(index) * vector(index)
                    Next
                    If complement.Value <= roundoff * roundoff Then complement = 0.0R
                    sums(row) = New LinearModelNumber(1.0R) - complement
                End If
                hat(row) = sums(row).Value
                complements(row) = complement
            Next
        End Sub
    End Class
End Namespace
