Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Namespace regression
    ''' <summary>Ordinary least squares on an authored design with an intercept in column zero.
    ''' Shares the regression QR, response scaling, and high-precision residual sums.</summary>
    Public NotInheritable Class LinearModelProjection
        Private ReadOnly design As LinearModelWeightedDesign
        Private ReadOnly cancellation As CancellationToken

        Public Sub New(matrix As Double(,), response As Double(), cancellation As CancellationToken)
            Me.cancellation = cancellation
            cancellation.ThrowIfCancellationRequested()
            design = New LinearModelWeightedDesign(matrix, response,
                Enumerable.Repeat(1.0R, response.Length).ToArray(),
                New Dictionary(Of Integer, LinearModelPolynomialColumn))
        End Sub

        Public Function FitPrefix(width As Integer) As LinearModelProjectionFit
            If width <= 0 OrElse width > design.Values.GetLength(1) OrElse width >= design.Response.Length Then
                Throw New InvalidOperationException("The selected model requires positive residual degrees of freedom.")
            End If
            Return New LinearModelProjectionFit(design, Factor(Enumerable.Range(0, width).ToArray()), width)
        End Function

        Public Function Increment(small As Integer(), large As Integer(), Optional largeFit As LinearModelProjectionFit = Nothing) As Double
            Dim left = Factor(small).ResidualSum
            Dim right = If(largeFit Is Nothing, Factor(large).ResidualSum, largeFit.ScaledSse)
            Return design.SumOfSquares(If(left.Value < right.Value, New LinearModelNumber(0.0R), left - right))
        End Function

        Private Function Factor(columns As Integer()) As LinearModelQr
            cancellation.ThrowIfCancellationRequested()
            Return New LinearModelQr(design, columns, includesIntercept:=True, cancellation:=cancellation)
        End Function
    End Class

    Public NotInheritable Class LinearModelProjectionFit
        Private ReadOnly design As LinearModelWeightedDesign
        Private ReadOnly qr As LinearModelQr
        Private ReadOnly beta As LinearModelNumber()

        Friend Sub New(design As LinearModelWeightedDesign, qr As LinearModelQr, rank As Integer)
            Me.design = design
            Me.qr = qr
            Me.Rank = rank
            ResidualDf = design.Response.Length - rank
            TotalSS = design.SumOfSquares(design.NullSumOfSquares(True))
            SSE = design.SumOfSquares(qr.ResidualSum)
            MSE = SSE / ResidualDf
            HasErrorVariance = LinearModelWeightedDesign.Finite(MSE) AndAlso MSE > 0 AndAlso
                qr.ResidualSum.Value > design.NullSumOfSquares(True).Value * Math.Pow(2.0R, -96.0R)
            beta = qr.Coefficients()
        End Sub

        Public ReadOnly Property Rank As Integer
        Public ReadOnly Property ResidualDf As Integer
        Public ReadOnly Property TotalSS As Double
        Public ReadOnly Property SSE As Double
        Public ReadOnly Property MSE As Double
        Public ReadOnly Property HasErrorVariance As Boolean
        Public ReadOnly Property RelativeDiagonal As Double
            Get
                Return qr.RelativeDiagonal
            End Get
        End Property
        Friend ReadOnly Property ScaledSse As LinearModelNumber
            Get
                Return qr.ResidualSum
            End Get
        End Property

        Public Function Estimate(contrast As Double()) As Double
            Dim answer As LinearModelNumber = 0.0R
            For index = 0 To beta.Length - 1
                answer += beta(index) * contrast(index)
            Next
            Return answer.Value
        End Function

        Public Function Covariance(left As Double(), right As Double()) As Double
            Dim a = qr.ContrastCoordinates(left)
            Dim b = If(left Is right, a, qr.ContrastCoordinates(right))
            Dim answer As LinearModelNumber = 0.0R
            For index = 0 To a.Length - 1
                answer += a(index) * b(index)
            Next
            Return (answer * MSE).Value
        End Function

        ''' <summary>Wald numerator on an independent contrast basis, in response units squared.</summary>
        Public Function HypothesisSumOfSquares(contrasts As Double()()) As Double
            Dim coordinates = contrasts.Select(Function(row) qr.ContrastCoordinates(row)).ToArray()
            Dim lower(contrasts.Length - 1, contrasts.Length - 1) As LinearModelNumber
            Dim solved(contrasts.Length - 1) As LinearModelNumber
            Dim ss As LinearModelNumber = 0.0R
            For i = 0 To contrasts.Length - 1
                For j = 0 To i
                    Dim value As LinearModelNumber = 0.0R
                    For k = 0 To Rank - 1
                        value += coordinates(i)(k) * coordinates(j)(k)
                    Next
                    For k = 0 To j - 1
                        value -= lower(i, k) * lower(j, k)
                    Next
                    If i = j Then
                        If value.Value <= 0 Then Throw New InvalidOperationException("The joint contrast has a dependent basis.")
                        lower(i, j) = LinearModelNumber.Sqrt(value)
                    Else
                        lower(i, j) = value / lower(j, j)
                    End If
                Next
                Dim estimate As LinearModelNumber = 0.0R
                For k = 0 To Rank - 1
                    estimate += beta(k) * contrasts(i)(k)
                Next
                For j = 0 To i - 1
                    estimate -= lower(i, j) * solved(j)
                Next
                solved(i) = estimate / lower(i, i)
                ss += solved(i) * solved(i)
            Next
            Return ss.Value
        End Function

        Public Function Residuals() As Double()
            Return qr.ResidualVector().Select(Function(value) (value * design.ResponseScale).Value).ToArray()
        End Function
    End Class
End Namespace
