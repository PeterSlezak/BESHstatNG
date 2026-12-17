Option Strict On

Imports System
Imports System.Collections.Generic

Namespace regression
    ''' <summary>A fitted predictor column generated from an explicitly authored power.</summary>
    Public NotInheritable Class LinearModelPolynomialColumn
        Private ReadOnly source As Double()

        Friend Sub New(predictorIndex As Integer, degree As Integer, values As Double())
            Me.PredictorIndex = predictorIndex
            Me.Degree = degree
            source = values
        End Sub

        ''' <summary>Zero-based predictor position, excluding the intercept.</summary>
        Public ReadOnly Property PredictorIndex As Integer
        Public ReadOnly Property Degree As Integer
        Friend ReadOnly Property RowCount As Integer
            Get
                Return source.Length
            End Get
        End Property

        Friend Function Evaluate(row As Integer) As LinearModelNumber
            Return LinearModelNumber.Power(source(row), Degree)
        End Function
    End Class

    ''' <summary>
    ''' A two-component binary64 expansion used by LM. The low component retains
    ''' roundoff lost in a single double, including roundoff in authored powers.
    ''' </summary>
    Friend Structure LinearModelNumber
        Private ReadOnly high As Double
        Private ReadOnly low As Double

        Friend Sub New(value As Double)
            high = value
            low = 0.0R
        End Sub

        Private Sub New(high As Double, low As Double)
            Me.high = high
            Me.low = low
        End Sub

        Friend ReadOnly Property Value As Double
            Get
                Return high + low
            End Get
        End Property

        Private Shared Function Sum(a As Double, b As Double) As LinearModelNumber
            Dim s = a + b
            If Double.IsInfinity(s) OrElse Double.IsNaN(s) Then Return New LinearModelNumber(s)
            Dim bv = s - a
            Return New LinearModelNumber(s, (a - (s - bv)) + (b - bv))
        End Function

        Public Shared Widening Operator CType(value As Double) As LinearModelNumber
            Return New LinearModelNumber(value)
        End Operator

        Public Shared Operator +(a As LinearModelNumber, b As LinearModelNumber) As LinearModelNumber
            Dim s = Sum(a.high, b.high)
            Return Sum(s.high, s.low + (a.low + b.low))
        End Operator

        Public Shared Operator -(a As LinearModelNumber) As LinearModelNumber
            Return New LinearModelNumber(-a.high, -a.low)
        End Operator

        Public Shared Operator -(a As LinearModelNumber, b As LinearModelNumber) As LinearModelNumber
            Return a + (-b)
        End Operator

        Private Shared Function Upper(value As Double) As Double
            ' Clear the lower significand bits without multiplying by a splitter,
            ' which could overflow on a finite worksheet input.
            Return BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(value) And Not &H7FFFFFFL)
        End Function

        Public Shared Operator *(a As LinearModelNumber, b As LinearModelNumber) As LinearModelNumber
            Dim p = a.high * b.high
            If Double.IsInfinity(p) OrElse Double.IsNaN(p) Then Return New LinearModelNumber(p)
            Dim ah = Upper(a.high), al = a.high - ah
            Dim bh = Upper(b.high), bl = b.high - bh
            Dim roundoff = (((ah * bh - p) + ah * bl) + al * bh) + al * bl
            Return Sum(p, roundoff + (a.high * b.low + a.low * b.high))
        End Operator

        Public Shared Operator /(a As LinearModelNumber, b As LinearModelNumber) As LinearModelNumber
            Dim q = a.high / b.high
            If Double.IsInfinity(q) OrElse Double.IsNaN(q) Then Return New LinearModelNumber(q)
            Dim remainder = a - New LinearModelNumber(q) * b
            Return Sum(q, remainder.Value / b.high)
        End Operator

        Friend Shared Function Sqrt(a As LinearModelNumber) As LinearModelNumber
            Dim root = Math.Sqrt(a.high)
            If root = 0.0R OrElse Double.IsNaN(root) OrElse Double.IsInfinity(root) Then Return New LinearModelNumber(root)
            Dim r As New LinearModelNumber(root)
            Return Sum(root, (a - r * r).Value / (2.0R * root))
        End Function

        Friend Shared Function Power(value As Double, degree As Integer) As LinearModelNumber
            Dim result As LinearModelNumber = 1.0R
            Dim factor As LinearModelNumber = value
            Dim remaining = degree
            While remaining > 0
                If (remaining And 1) <> 0 Then result *= factor
                remaining >>= 1
                If remaining > 0 Then factor *= factor
            End While
            Return result
        End Function
    End Structure

    ''' <summary>Fixed accepted weighted column space, shared by full and nested LM QR fits.</summary>
    Friend NotInheritable Class LinearModelWeightedDesign
        Friend ReadOnly Values(,) As LinearModelNumber
        Friend ReadOnly Response() As LinearModelNumber
        Friend ReadOnly RootWeights() As LinearModelNumber
        Friend ReadOnly Scales() As Double
        Friend ReadOnly ResponseScale As Double
        Friend ReadOnly ConstantResponse As Double?
        Private ReadOnly weightScale As Double

        Friend Sub New(design(,) As Double, y() As Double, weights() As Double,
                       powers As IReadOnlyDictionary(Of Integer, LinearModelPolynomialColumn))
            Dim rows = design.GetLength(0), columns = design.GetLength(1)
            ReDim Values(rows - 1, columns - 1), Response(rows - 1), RootWeights(rows - 1), Scales(columns - 1)
            For row As Integer = 0 To rows - 1
                If Not Finite(y(row)) Then Throw New ArgumentException("The linear-model response must be finite.")
                ResponseScale = Math.Max(ResponseScale, Math.Abs(y(row)))
                weightScale = Math.Max(weightScale, weights(row))
            Next
            If Array.TrueForAll(y, Function(value) value = y(0)) Then ConstantResponse = y(0)
            If ResponseScale = 0.0R Then ResponseScale = 1.0R
            Dim maxRootWeight = LinearModelNumber.Sqrt(weightScale)
            For row As Integer = 0 To rows - 1
                RootWeights(row) = LinearModelNumber.Sqrt(weights(row)) / maxRootWeight
                Response(row) = (New LinearModelNumber(y(row)) / ResponseScale) * RootWeights(row)
            Next
            For col As Integer = 0 To columns - 1
                Dim polynomial As LinearModelPolynomialColumn = Nothing
                powers.TryGetValue(col, polynomial)
                For row As Integer = 0 To rows - 1
                    Dim value = design(row, col)
                    If Not Finite(value) Then Throw New ArgumentException("The linear-model design must be finite.")
                    Values(row, col) = If(polynomial Is Nothing, New LinearModelNumber(value), polynomial.Evaluate(row))
                    If Values(row, col).Value <> value Then Throw New ArgumentException("A polynomial expansion does not match the supplied design.")
                    Scales(col) = Math.Max(Scales(col), Math.Abs(value))
                Next
                If Scales(col) = 0.0R Then Scales(col) = 1.0R
                For row As Integer = 0 To rows - 1
                    Values(row, col) = (Values(row, col) / Scales(col)) * RootWeights(row)
                Next
            Next
        End Sub

        Private Sub New(source As LinearModelWeightedDesign)
            Response = source.Response
            ResponseScale = source.ResponseScale
            RootWeights = source.RootWeights
            Scales = source.Scales
            weightScale = source.weightScale
            Dim rows = source.Values.GetLength(0), columns = source.Values.GetLength(1)
            ReDim Values(rows - 1, columns - 1)
            For col As Integer = 0 To columns - 1
                Dim mean = source.WeightedColumnMean(col)
                For row As Integer = 0 To rows - 1
                    Values(row, col) = source.Values(row, col) - mean * RootWeights(row)
                Next
            Next
        End Sub

        Friend Function Centered() As LinearModelWeightedDesign
            Return New LinearModelWeightedDesign(Me)
        End Function

        Private Function WeightedColumnMean(col As Integer) As LinearModelNumber
            Dim sum As LinearModelNumber = 0.0R, mass As LinearModelNumber = 0.0R
            For row As Integer = 0 To RootWeights.Length - 1
                sum += Values(row, col) * RootWeights(row)
                mass += RootWeights(row) * RootWeights(row)
            Next
            Return sum / mass
        End Function

        Friend Function CenteredNorm(col As Integer) As LinearModelNumber
            Dim mean = WeightedColumnMean(col)
            Dim norm As LinearModelNumber = 0.0R
            For row As Integer = 0 To RootWeights.Length - 1
                Dim centeredValue = Values(row, col) - mean * RootWeights(row)
                norm += centeredValue * centeredValue
            Next
            Return norm
        End Function

        Friend Function SumOfSquares(value As LinearModelNumber) As Double
            Dim scaled = (value * ResponseScale * ResponseScale * weightScale).Value
            If scaled > 0.0R AndAlso Finite(scaled) OrElse value.Value = 0.0R Then Return scaled
            ' Recover representable products when an intermediate physical scale
            ' overflows or underflows. The normalized quantities drive inference.
            Return Math.Exp(Math.Log(value.Value) + 2.0R * Math.Log(ResponseScale) + Math.Log(weightScale))
        End Function

        Friend Function NullSumOfSquares(intercept As Boolean) As LinearModelNumber
            If intercept AndAlso ConstantResponse.HasValue Then Return 0.0R
            Dim mean As LinearModelNumber = 0.0R
            If intercept Then
                Dim mass As LinearModelNumber = 0.0R
                For row As Integer = 0 To Response.Length - 1
                    mass += RootWeights(row) * RootWeights(row)
                    mean += Response(row) * RootWeights(row)
                Next
                mean /= mass
            End If
            Dim sum As LinearModelNumber = 0.0R
            For row As Integer = 0 To Response.Length - 1
                Dim er = Response(row) - mean * RootWeights(row)
                sum += er * er
            Next
            Return sum
        End Function

        Friend Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Class
End Namespace
