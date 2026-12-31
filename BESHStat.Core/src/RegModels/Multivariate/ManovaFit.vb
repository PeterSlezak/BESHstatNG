Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Matrix
Imports BESHStatNG.Core.ManovaNumerics

Public Enum ManovaDesign
    OneWay
    Crossed
    Additive
End Enum

Public Enum ManovaSumsOfSquares
    TypeI
    TypeII
    TypeIII
End Enum

Public NotInheritable Class ManovaMean
    Friend Sub New(estimate As Double(), se As Double(), multiplier As Double)
        Me.Estimate = estimate
        Me.StandardError = se
        Me.VarianceMultiplier = multiplier
    End Sub
    Public ReadOnly Property Estimate As Double()
    Public ReadOnly Property StandardError As Double()
    Public ReadOnly Property VarianceMultiplier As Double
End Class

''' <summary>A retained multivariate least-squares fit for categorical fixed effects.</summary>
Public NotInheritable Class ManovaOccasionComparison
    Friend Sub New(mean As ManovaMean, effect As ManovaEffect)
        Me.Mean = mean
        Me.Effect = effect
    End Sub
    Public ReadOnly Property Mean As ManovaMean
    Public ReadOnly Property Effect As ManovaEffect
End Class

Public NotInheritable Partial Class ManovaFit
    Private ReadOnly design As ManovaDesign
    Private ReadOnly qr As MatrixDecompositionCore.QrResult
    Private ReadOnly grid As Double(,)
    Private ReadOnly weightedResponses As Double(,)
    Private ReadOnly coefficients As Double(,)
    Private ReadOnly residuals As Double(,)
    Private ReadOnly withinResiduals As Double(,)
    Private ReadOnly within As Double(,)
    Private ReadOnly fitted As Double(,)
    Private ReadOnly corrected As Double(,)
    Private ReadOnly modelScaled As Double(,)
    Private ReadOnly offsets As Double()
    Private ReadOnly scales As Double()
    Private ReadOnly counts As Integer()
    Private ReadOnly cellSscp As Double()(,)
    Private ReadOnly cellMeans As Double(,)
    Private ReadOnly errorScaled As Double(,)
    Private ReadOnly cellIndex As Integer()
    Private ReadOnly normalized As Double(,)
    Private ReadOnly original As Double(,)
    Private ReadOnly repeatedLock As New Object()
    Private repeatedFit As ManovaFit
    Private ReadOnly aCount As Integer
    Private ReadOnly bCount As Integer

    Public Const MaximumWorkspaceBytes As Long = 384L * 1024L * 1024L

    Public Shared Function WorkspaceBytes(rows As Integer, responses As Integer, aLevels As Integer,
                                          bLevels As Integer, design As ManovaDesign) As Decimal
        Dim b = If(design = ManovaDesign.OneWay, 1, bLevels)
        Dim cells = CDec(aLevels) * b
        Dim rank = If(design = ManovaDesign.Crossed, cells, CDec(aLevels) + b - 1)
        Dim observed = Math.Min(cells, rows)
        Return 8D * (4D * observed * rank + cells * rank + 2D * rank * rank +
                    12D * rows * responses + (cells + 20) * responses * responses)
    End Function

    Public Shared Function Fit(responses As Double(,), factorA As Integer(), aLevels As Integer,
                               factorB As Integer(), bLevels As Integer, design As ManovaDesign,
                               Optional token As CancellationToken = Nothing) As ManovaFit
        Return New ManovaFit(responses, factorA, aLevels, factorB, bLevels, design, token)
    End Function

    Private Sub New(y As Double(,), a As Integer(), aLevels As Integer, b As Integer(), bLevels As Integer,
                    model As ManovaDesign, token As CancellationToken, Optional geometry As ManovaFit = Nothing)
        If y Is Nothing OrElse Not [Enum].IsDefined(GetType(ManovaDesign), model) Then Throw New ArgumentException("Invalid MANOVA design.")
        Dim n = y.GetLength(0), p = y.GetLength(1)
        If n = 0 OrElse p = 0 OrElse aLevels < 2 OrElse aLevels > n Then Throw New ArgumentException("Invalid MANOVA dimensions.")
        If geometry Is Nothing AndAlso (a Is Nothing OrElse a.Length <> n OrElse
            (model <> ManovaDesign.OneWay AndAlso (b Is Nothing OrElse b.Length <> n OrElse bLevels < 2 OrElse bLevels > n))) Then
            Throw New ArgumentException("Invalid MANOVA factor dimensions.")
        End If
        design = model
        aCount = aLevels
        bCount = If(design = ManovaDesign.OneWay, 1, bLevels)
        If WorkspaceBytes(n, p, aCount, bCount, design) > MaximumWorkspaceBytes Then
            Throw New ArgumentException("The selected design exceeds the available MANOVA numerical workspace.")
        End If
        Dim k = aCount * bCount
        Dim columns = If(design = ManovaDesign.Crossed, k, aCount + bCount - 1)
        If geometry Is Nothing Then
            ReDim counts(k - 1)
            ReDim cellIndex(n - 1)
            For i = 0 To n - 1
                Dim levelB = If(design = ManovaDesign.OneWay, 0, b(i))
                If a(i) < 0 OrElse a(i) >= aCount OrElse levelB < 0 OrElse levelB >= bCount Then Throw New ArgumentException("Invalid factor code.")
                Dim cell = a(i) * bCount + levelB
                cellIndex(i) = cell
                counts(cell) += 1
            Next
        Else
            counts = geometry.counts
            cellIndex = geometry.cellIndex
        End If
        If design <> ManovaDesign.Additive AndAlso counts.Any(Function(count) count = 0) Then Throw New ArgumentException("The selected cell model has empty cells.")
        Dim observed = counts.Count(Function(count) count > 0)
        If observed < columns Then Throw New ArgumentException("The MANOVA design is rank deficient.")
        If n <= columns Then Throw New ArgumentException("The model has no residual degrees of freedom.")
        ResidualDf = n - columns
        ReDim offsets(p - 1)
        ReDim scales(p - 1)
        ReDim normalized(n - 1, p - 1)
        ReDim cellMeans(k - 1, p - 1)
        grid = If(geometry Is Nothing, New Double(k - 1, columns - 1) {}, geometry.grid)
        ReDim cellSscp(k - 1)
        If geometry Is Nothing Then original = DirectCast(y.Clone(), Double(,))
        Dim anchors(k - 1) As Integer
        For cell = 0 To k - 1
            anchors(cell) = -1
        Next
        For i = 0 To n - 1
            If anchors(cellIndex(i)) < 0 Then anchors(cellIndex(i)) = i
        Next
        Dim withinOffset(k - 1, p - 1) As Double
        Dim grand(p - 1) As Double
        For j = 0 To p - 1
            token.ThrowIfCancellationRequested()
            Dim low = Double.PositiveInfinity, high = Double.NegativeInfinity
            For i = 0 To n - 1
                Dim value = y(i, j)
                If Not Finite(value) Then Throw New ArgumentException("Responses must be finite.")
                low = Math.Min(low, value)
                high = Math.Max(high, value)
            Next
            offsets(j) = low / 2 + high / 2
            scales(j) = Math.Max(high - offsets(j), offsets(j) - low)
            If scales(j) = 0 Then scales(j) = 1
            For i = 0 To n - 1
                If (i And 4095) = 0 Then token.ThrowIfCancellationRequested()
                Dim value = (y(i, j) - offsets(j)) / scales(j)
                normalized(i, j) = value
                Dim cell = cellIndex(i), anchor = anchors(cell)
                withinOffset(cell, j) += CellDelta(y(i, j), y(anchor, j), scales(j))
                grand(j) += value
            Next
            grand(j) /= n
        Next

        ' Within a cell all design rows are identical. Weighting each cell mean by
        ' sqrt(n_cell) preserves X'X and X'Y and avoids materializing an N by k design.
        Dim weightedDesign = If(geometry Is Nothing, New Double(observed - 1, columns - 1) {}, Nothing)
        ReDim weightedResponses(observed - 1, p - 1)
        Dim observedRow = 0
        For cell = 0 To k - 1
            token.ThrowIfCancellationRequested()
            If geometry Is Nothing Then
                Dim ai = cell \ bCount, bi = cell Mod bCount
                grid(cell, 0) = 1
                If ai > 0 Then grid(cell, ai) = 1
                If bi > 0 Then grid(cell, aCount + bi - 1) = 1
                If design = ManovaDesign.Crossed AndAlso ai > 0 AndAlso bi > 0 Then
                    grid(cell, aCount + bCount - 1 + (ai - 1) * (bCount - 1) + bi - 1) = 1
                End If
            End If
            cellSscp(cell) = New Double(p - 1, p - 1) {}
            If counts(cell) = 0 Then Continue For
            Dim weight = Math.Sqrt(counts(cell))
            If weightedDesign IsNot Nothing Then
                For j = 0 To columns - 1
                    weightedDesign(observedRow, j) = grid(cell, j) * weight
                Next
            End If
            For j = 0 To p - 1
                withinOffset(cell, j) /= counts(cell)
                cellMeans(cell, j) = normalized(anchors(cell), j) + withinOffset(cell, j)
                weightedResponses(observedRow, j) = cellMeans(cell, j) * weight
            Next
            observedRow += 1
        Next
        qr = If(geometry Is Nothing, CheckedQr(weightedDesign), geometry.qr)
        coefficients = MatrixDecompositionCore.SolveQr(qr, weightedResponses)
        fitted = If(design = ManovaDesign.Additive, MatrixArithmeticCore.Multiply(grid, coefficients), cellMeans)
        Dim lackOfFit(k - 1, p - 1) As Double
        For cell = 0 To k - 1
            If counts(cell) = 0 Then Continue For
            For j = 0 To p - 1
                lackOfFit(cell, j) = cellMeans(cell, j) - fitted(cell, j)
            Next
        Next
        ReDim residuals(n - 1, p - 1)
        ReDim errorScaled(p - 1, p - 1)
        ReDim corrected(p - 1, p - 1)
        ReDim within(p - 1, p - 1)
        ReDim modelScaled(p - 1, p - 1)
        For cell = 0 To counts.Length - 1
            token.ThrowIfCancellationRequested()
            For j = 0 To p - 1
                For l = 0 To j
                    modelScaled(j, l) += counts(cell) * (fitted(cell, j) - grand(j)) * (fitted(cell, l) - grand(l))
                Next
            Next
        Next
        Symmetrize(modelScaled)
        For i = 0 To n - 1
            If (i And 4095) = 0 Then token.ThrowIfCancellationRequested()
            Dim cell = cellIndex(i)
            For j = 0 To p - 1
                residuals(i, j) = CellDelta(y(i, j), y(anchors(cell), j), scales(j)) - withinOffset(cell, j)
                For l = 0 To j
                    corrected(j, l) += (normalized(i, j) - grand(j)) * (normalized(i, l) - grand(l))
                    Dim product = residuals(i, j) * residuals(i, l)
                    cellSscp(cell)(j, l) += product
                    within(j, l) += product
                Next
            Next
        Next
        withinResiduals = If(design = ManovaDesign.Additive, DirectCast(residuals.Clone(), Double(,)), residuals)
        If design = ManovaDesign.Additive Then
            For j = 0 To p - 1
                If within(j, j) > 0 Then Continue For
                ' With constant cells, distinguish QR/subtraction roundoff from lack of fit
                ' using the componentwise scale of the computed cell predictions.
                Dim unresolved = True
                Dim response = j
                Dim responseScale = Enumerable.Range(0, k).Max(Function(cell) Math.Abs(cellMeans(cell, response)))
                For cell = 0 To k - 1
                    If counts(cell) = 0 Then Continue For
                    Dim operationScale = Math.Abs(cellMeans(cell, j))
                    For term = 0 To columns - 1
                        operationScale += Math.Abs(grid(cell, term) * coefficients(term, j))
                    Next
                    If Math.Abs(lackOfFit(cell, j)) > 8 * Math.Max(columns, observed) * Epsilon * Math.Max(responseScale, operationScale) Then
                        unresolved = False
                        Exit For
                    End If
                Next
                If unresolved Then
                    For cell = 0 To k - 1
                        lackOfFit(cell, j) = 0
                        If counts(cell) > 0 Then fitted(cell, j) = cellMeans(cell, j)
                    Next
                End If
            Next
            For i = 0 To n - 1
                If (i And 4095) = 0 Then token.ThrowIfCancellationRequested()
                For j = 0 To p - 1
                    residuals(i, j) += lackOfFit(cellIndex(i), j)
                Next
            Next
        End If
        For j = 0 To p - 1
            For l = 0 To j
                errorScaled(j, l) = within(j, l)
                For cell = 0 To k - 1
                    errorScaled(j, l) += counts(cell) * lackOfFit(cell, j) * lackOfFit(cell, l)
                Next
            Next
        Next
        Symmetrize(errorScaled)
        Symmetrize(corrected)
        Symmetrize(within)
        For Each cellMatrix As Double(,) In cellSscp
            Symmetrize(cellMatrix)
        Next
    End Sub

    Private Shared Function CellDelta(value As Double, anchor As Double, scale As Double) As Double
        Dim delta = value - anchor
        Return If(Finite(delta), delta / scale, value / scale - anchor / scale)
    End Function

    Public ReadOnly Property ResidualDf As Integer
    Public ReadOnly Property SampleSize As Integer
        Get
            Return cellIndex.Length
        End Get
    End Property
    Public ReadOnly Property ResponseCount As Integer
        Get
            Return scales.Length
        End Get
    End Property
    Public ReadOnly Property CellCounts As Integer()
        Get
            Return DirectCast(counts.Clone(), Integer())
        End Get
    End Property
    Public ReadOnly Property ErrorSscp As Double(,)
        Get
            Return OriginalSscp(errorScaled, scales)
        End Get
    End Property
    Public ReadOnly Property TotalSscp As Double(,)
        Get
            Return OriginalSscp(corrected, scales)
        End Get
    End Property
    Public ReadOnly Property FittedSscp As Double(,)
        Get
            Return OriginalSscp(modelScaled, scales)
        End Get
    End Property
    Public ReadOnly Property WithinCellSscp As Double(,)
        Get
            Return OriginalSscp(within, scales)
        End Get
    End Property
    Public Function CellWithinSscp(cell As Integer) As Double(,)
        Return OriginalSscp(cellSscp(cell), scales)
    End Function

    Public Function RawMean(cell As Integer, response As Integer) As Double
        Return If(counts(cell) = 0, Double.NaN, offsets(response) + scales(response) * cellMeans(cell, response))
    End Function

    Public Function FittedValue(row As Integer, response As Integer) As Double
        Return offsets(response) + scales(response) * fitted(cellIndex(row), response)
    End Function

    Public Function Residual(row As Integer, response As Integer) As Double
        Return scales(response) * residuals(row, response)
    End Function

    Public Function CellWeights(cell As Integer) As Double()
        Dim answer(counts.Length - 1) As Double
        answer(cell) = 1
        Return answer
    End Function

    Public Function MarginalWeights(factorA As Boolean, level As Integer, Optional observedProportions As Boolean = False) As Double()
        Dim answer(counts.Length - 1) As Double
        Dim total = 0.0
        For cell = 0 To counts.Length - 1
            Dim index = If(factorA, cell \ bCount, cell Mod bCount)
            If index <> level Then Continue For
            answer(cell) = If(observedProportions, counts(cell), 1)
            total += answer(cell)
        Next
        If total = 0 Then Throw New ArgumentOutOfRangeException(NameOf(level))
        For cell = 0 To answer.Length - 1
            answer(cell) /= total
        Next
        Return answer
    End Function

    Public Function Estimate(weights As Double()) As ManovaMean
        If weights Is Nothing OrElse weights.Length <> counts.Length OrElse weights.Any(Function(w) Not Finite(w)) Then
            Throw New ArgumentException("Supply one finite coefficient per fitted cell.")
        End If
        Dim l = DesignContrasts({weights})
        Dim factor = SolveLower(MatrixArithmeticCore.Transpose(qr.R), MatrixArithmeticCore.Transpose(l))
        Dim c = factor.Cast(Of Double)().Sum(Function(value) value * value)
        Dim predicted = MatrixArithmeticCore.Multiply(l, coefficients)
        Dim values(ResponseCount - 1) As Double, se(ResponseCount - 1) As Double
        Dim sum = weights.Sum()
        If Math.Abs(sum) <= 64 * Epsilon * weights.Sum(Function(value) Math.Abs(value)) Then sum = 0
        For j = 0 To ResponseCount - 1
            values(j) = predicted(0, j) * scales(j) + sum * offsets(j)
            se(j) = If(c > 0 AndAlso errorScaled(j, j) > 0,
                       Math.Sqrt(c) * Math.Sqrt(errorScaled(j, j) / ResidualDf) * scales(j), Double.NaN)
        Next
        Return New ManovaMean(values, se, c)
    End Function

    Public Function Contrast(key As String, weights As Double(), Optional token As CancellationToken = Nothing) As ManovaEffect
        ValidateContrast(weights)
        Return BuildEffect(key, HypothesisFactor(DesignContrasts({weights})), Nothing, token)
    End Function

    Public Function SimpleEffect(factorA As Boolean, stratum As Integer, Optional token As CancellationToken = Nothing) As ManovaEffect
        Dim levels = If(factorA, aCount, bCount)
        If bCount < 2 OrElse stratum < 0 OrElse stratum >= If(factorA, bCount, aCount) Then Throw New ArgumentOutOfRangeException(NameOf(stratum))
        Dim l As New List(Of Double())
        For i = 1 To levels - 1
            Dim first = If(factorA, i * bCount + stratum, stratum * bCount + i)
            Dim base = If(factorA, stratum, stratum * bCount)
            l.Add(Difference(CellWeights(first), CellWeights(base)))
        Next
        Return BuildEffect(If(factorA, "A|B", "B|A"), HypothesisFactor(DesignContrasts(l)), Nothing, token)
    End Function

    Public Function Effects(ss As ManovaSumsOfSquares, Optional repeated As Boolean = False,
                            Optional token As CancellationToken = Nothing) As IReadOnlyList(Of ManovaEffect)
        If Not [Enum].IsDefined(GetType(ManovaSumsOfSquares), ss) Then Throw New ArgumentException("Choose Type I, II or III.")
        If repeated AndAlso ResponseCount < 2 Then Throw New ArgumentException("Repeated columns require at least two occasions.")
        If repeated Then Return RepeatedCoordinates(token).RepeatedEffects(ss, token)
        Dim factors = EffectFactors(ss)
        Return factors.Select(Function(item) BuildEffect(item.Key, item.Factor, Nothing, token)).ToArray()
    End Function

    Private Function EffectFactors(ss As ManovaSumsOfSquares) As List(Of (Key As String, Factor As Double(,)))
        Dim factors As New List(Of (Key As String, Factor As Double(,)))
        Dim additiveColumns = aCount + bCount - 1
        Dim projected As Double(,) = Nothing
        If ss <> ManovaSumsOfSquares.TypeIII OrElse design = ManovaDesign.Crossed Then
            projected = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Transpose(qr.Q), weightedResponses)
        End If
        If ss = ManovaSumsOfSquares.TypeIII Then
            factors.Add(("A", MarginalFactor(True)))
            If bCount > 1 Then factors.Add(("B", MarginalFactor(False)))
        Else
            Dim factorA = If(ss = ManovaSumsOfSquares.TypeII AndAlso bCount > 1,
                TypeIIFactorA(), SliceRows(projected, 1, aCount - 1))
            factors.Add(("A", factorA))
            If bCount > 1 Then factors.Add(("B", SliceRows(projected, aCount, bCount - 1)))
        End If
        If design = ManovaDesign.Crossed Then
            factors.Add(("A:B", SliceRows(projected, additiveColumns, counts.Length - additiveColumns)))
        End If
        Return factors
    End Function

    Private Function RepeatedCoordinates(token As CancellationToken) As ManovaFit
        SyncLock repeatedLock
            If repeatedFit IsNot Nothing Then Return repeatedFit
            Dim data(SampleSize - 1, ResponseCount - 1) As Double
            Dim origin = original(0, 0)
            For i = 0 To SampleSize - 1
                If (i And 4095) = 0 Then token.ThrowIfCancellationRequested()
                For j = 0 To ResponseCount - 1
                    If j + 1 < ResponseCount Then data(i, j) = original(i, j + 1) - original(i, j)
                    data(i, ResponseCount - 1) += CellDelta(original(i, j), origin, ResponseCount)
                Next
            Next
            repeatedFit = FitInResponseCoordinates(data, token)
            Return repeatedFit
        End SyncLock
    End Function

    Private Function RepeatedEffects(ss As ManovaSumsOfSquares, token As CancellationToken) As IReadOnlyList(Of ManovaEffect)
        Dim result As New List(Of ManovaEffect)
        Dim average(ResponseCount - 1, 0) As Double
        Dim adjacent(ResponseCount - 1, ResponseCount - 2) As Double
        average(ResponseCount - 1, 0) = 1
        For j = 0 To ResponseCount - 2
            adjacent(j, j) = 1
        Next
        Dim grand = Enumerable.Repeat(1.0 / counts.Length, counts.Length).ToArray()
        result.Add(BuildEffect("Occasion", HypothesisFactor(DesignContrasts({grand}), True), adjacent, token, Me))
        For Each item In EffectFactors(ss)
            result.Add(BuildEffect("Occasion:" & item.Key, item.Factor, adjacent, token, Me))
            result.Add(BuildEffect("Average:" & item.Key, item.Factor, average, token, Me))
        Next
        Return result
    End Function

    Private Function FitInResponseCoordinates(data As Double(,), token As CancellationToken) As ManovaFit
        Return New ManovaFit(data, Nothing, aCount, Nothing, bCount, design, token, Me)
    End Function

    Public Function OccasionDifference(key As String, weights As Double(), first As Integer, second As Integer,
                                       Optional token As CancellationToken = Nothing) As ManovaEffect
        Return EvaluateOccasionPair(key, first, second, {weights}, token, True)(0).Effect
    End Function

    Public Function CompareOccasion(first As Integer, second As Integer, points As IEnumerable(Of Double()),
                                    Optional token As CancellationToken = Nothing) As IReadOnlyList(Of ManovaOccasionComparison)
        Return EvaluateOccasionPair("Occasion", first, second, points, token, False)
    End Function

    Private Function EvaluateOccasionPair(key As String, first As Integer, second As Integer, points As IEnumerable(Of Double()),
                                          token As CancellationToken, retainAxes As Boolean) As IReadOnlyList(Of ManovaOccasionComparison)
        If first < 0 OrElse second < 0 OrElse first >= ResponseCount OrElse second >= ResponseCount OrElse first = second Then
            Throw New ArgumentException("Select two distinct occasions.")
        End If
        If points Is Nothing Then Throw New ArgumentNullException(NameOf(points))
        Dim rows = points.ToArray()
        If rows.Any(Function(weights) weights Is Nothing OrElse weights.Length <> counts.Length OrElse
                                       weights.Any(Function(weight) Not Finite(weight))) Then
            Throw New ArgumentException("Supply one finite coefficient per fitted cell.")
        End If
        Dim data(SampleSize - 1, 0) As Double
        For i = 0 To SampleSize - 1
            If (i And 4095) = 0 Then token.ThrowIfCancellationRequested()
            data(i, 0) = original(i, first) - original(i, second)
            If Not Finite(data(i, 0)) Then
                Return rows.Select(Function(weights) UnavailableOccasion(key, Double.NaN, Double.NaN, Double.NaN,
                                                                          "occasion-difference-overflow")).ToArray()
            End If
        Next
        ' A direct scalar response shares the original cell grid and QR. Its residual
        ' SS is independent of every other measurement and is computed once per pair.
        Dim scalar = FitInResponseCoordinates(data, token)
        Dim answer As New List(Of ManovaOccasionComparison)(rows.Length)
        For Each weights In rows
            token.ThrowIfCancellationRequested()
            answer.Add(scalar.EvaluateOccasionPoint(key, weights, token, retainAxes))
        Next
        Return answer
    End Function

    Private Function EvaluateOccasionPoint(key As String, weights As Double(), token As CancellationToken,
                                          retainAxes As Boolean) As ManovaOccasionComparison
        Dim l = DesignContrasts({weights})
        Dim basis = SolveLower(MatrixArithmeticCore.Transpose(qr.R), MatrixArithmeticCore.Transpose(l))
        Dim c = basis.Cast(Of Double)().Sum(Function(value) value * value)
        Dim center = MatrixArithmeticCore.Multiply(l, coefficients)(0, 0)
        Dim weightSum = weights.Sum()
        If Math.Abs(weightSum) <= 64 * Epsilon * weights.Sum(Function(value) Math.Abs(value)) Then weightSum = 0
        Dim estimate = center * scales(0) + weightSum * offsets(0)
        Dim errorSscpScalar = ErrorSscp(0, 0)
        If Not Finite(estimate) OrElse Not Finite(c) Then
            Return UnavailableOccasion(key, Double.NaN, c, errorSscpScalar, "occasion-difference-overflow")
        End If
        If c <= 0 Then Return UnavailableOccasion(key, estimate, c, errorSscpScalar, "occasion-grid-unavailable")
        Dim normalizedEstimate = center + weightSum * (offsets(0) / scales(0))
        Dim numerator = normalizedEstimate / Math.Sqrt(c)
        Dim h = (numerator * scales(0)) ^ 2
        If errorScaled(0, 0) = 0 Then
            Return UnavailableOccasion(key, estimate, c, errorSscpScalar, "occasion-zero-variance", h)
        End If
        Dim se = Math.Sqrt(c) * Math.Sqrt(errorScaled(0, 0) / ResidualDf) * scales(0)
        If Not Finite(se) OrElse se <= 0 OrElse Not Finite(numerator) Then
            Return UnavailableOccasion(key, estimate, c, errorSscpScalar, "occasion-inference-range", h)
        End If
        Dim test = ManovaCriteria.Test(key, New Double(,) {{numerator}}, errorScaled, ResidualDf, token)
        If test.Criteria.Length = 0 OrElse Not Finite(test.Criteria(0).P) Then
            Return UnavailableOccasion(key, estimate, c, errorSscpScalar, "occasion-inference-range", h)
        End If
        Dim effect As New ManovaEffect(key, 1, New Double(,) {{h}}, ErrorSscp, test.Roots, test.Criteria, Nothing,
                                       If(retainAxes, test.Axes, Nothing), If(retainAxes, Me, Nothing))
        Return New ManovaOccasionComparison(New ManovaMean({estimate}, {se}, c), effect)
    End Function

    Private Shared Function UnavailableOccasion(key As String, estimate As Double, c As Double, e As Double,
                                                reason As String, Optional h As Double = Double.NaN) As ManovaOccasionComparison
        Return New ManovaOccasionComparison(New ManovaMean({estimate}, {Double.NaN}, c),
            New ManovaEffect(key, 1, New Double(,) {{h}}, New Double(,) {{e}}, Array.Empty(Of Double)(),
                             Array.Empty(Of ManovaCriterionResult)(), reason))
    End Function

    Friend Sub ValidateContrast(weights As Double())
        If weights Is Nothing OrElse weights.Length <> counts.Length OrElse weights.Any(Function(w) Not Finite(w)) Then
            Throw New ArgumentException("Supply one finite coefficient per fitted cell.")
        End If
        Dim largest = weights.Max(Function(value) Math.Abs(value))
        If largest = 0 OrElse Math.Abs(weights.Sum(Function(value) value / largest)) >
            64 * Epsilon * weights.Sum(Function(value) Math.Abs(value / largest)) Then
            Throw New ArgumentException("Contrast coefficients must be nonzero and sum to zero.")
        End If
    End Sub

    Friend Shared Function Difference(first As Double(), second As Double()) As Double()
        Return first.Select(Function(value, i) value - second(i)).ToArray()
    End Function

    Private Function BuildEffect(key As String, factor As Double(,), transform As Double(,), token As CancellationToken,
                                 Optional coordinateFit As ManovaFit = Nothing) As ManovaEffect
        If transform Is Nothing Then
            Dim test = ManovaCriteria.Test(key, factor, errorScaled, ResidualDf, token)
            Return New ManovaEffect(key, test.Rank, OriginalSscp(test.Hypothesis, scales), ErrorSscp,
                                    test.Roots, test.Criteria, test.Qualification, test.Axes)
        End If
        Dim width = transform.GetLength(1)
        Dim transformedScales(width - 1) As Double
        Dim matrix(ResponseCount - 1, width - 1) As Double
        For j = 0 To width - 1
            For i = 0 To ResponseCount - 1
                transformedScales(j) = Math.Max(transformedScales(j), Math.Abs(scales(i) * transform(i, j)))
            Next
            For i = 0 To ResponseCount - 1
                matrix(i, j) = scales(i) * transform(i, j) / transformedScales(j)
            Next
        Next
        Dim e = Gram(MatrixArithmeticCore.Multiply(residuals, matrix))
        Dim transformed = MatrixArithmeticCore.Multiply(factor, matrix)
        Dim testTransformed = ManovaCriteria.Test(key, transformed, e, ResidualDf, token)
        Return New ManovaEffect(key, testTransformed.Rank, OriginalSscp(testTransformed.Hypothesis, transformedScales),
                                OriginalSscp(e, transformedScales), testTransformed.Roots, testTransformed.Criteria, testTransformed.Qualification,
                                If(testTransformed.Axes Is Nothing, Nothing, MatrixArithmeticCore.Multiply(matrix, testTransformed.Axes)), coordinateFit)
    End Function

    Private Function MarginalFactor(factorA As Boolean) As Double(,)
        Dim levels = If(factorA, aCount, bCount)
        Dim baseline = MarginalWeights(factorA, 0)
        Return HypothesisFactor(DesignContrasts(Enumerable.Range(1, levels - 1).
                                Select(Function(i) Difference(MarginalWeights(factorA, i), baseline))))
    End Function

    Private Function TypeIIFactorA() As Double(,)
        Dim reordered(weightedResponses.GetUpperBound(0), aCount + bCount - 2) As Double
        Dim row = 0
        For cell = 0 To counts.Length - 1
            If counts(cell) = 0 Then Continue For
            Dim weight = Math.Sqrt(counts(cell))
            reordered(row, 0) = weight
            For j = 1 To bCount - 1
                reordered(row, j) = weight * grid(cell, aCount + j - 1)
            Next
            For j = 1 To aCount - 1
                reordered(row, bCount - 1 + j) = weight * grid(cell, j)
            Next
            row += 1
        Next
        Dim reverseQr = CheckedQr(reordered)
        Dim projection = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Transpose(reverseQr.Q), weightedResponses)
        Return SliceRows(projection, bCount, aCount - 1)
    End Function

    Private Function DesignContrasts(weights As IEnumerable(Of Double())) As Double(,)
        Dim rows = weights.ToArray()
        Dim matrix(rows.Length - 1, counts.Length - 1) As Double
        For i = 0 To rows.Length - 1
            For j = 0 To counts.Length - 1
                matrix(i, j) = rows(i)(j)
            Next
        Next
        Return MatrixArithmeticCore.Multiply(matrix, grid)
    End Function

    Private Function HypothesisFactor(l As Double(,), Optional includeLocation As Boolean = False) As Double(,)
        Dim contrast = MatrixArithmeticCore.Multiply(l, coefficients)
        If includeLocation Then
            For i = 0 To l.GetUpperBound(0)
                For j = 0 To ResponseCount - 1
                    contrast(i, j) += l(i, 0) * (offsets(j) / scales(j))
                Next
            Next
        End If
        Dim rInverseL = SolveLower(MatrixArithmeticCore.Transpose(qr.R), MatrixArithmeticCore.Transpose(l))
        Dim contrastQr = CheckedQr(rInverseL)
        Return SolveLower(MatrixArithmeticCore.Transpose(contrastQr.R), contrast)
    End Function

    Private Shared Function CheckedQr(matrix As Double(,)) As MatrixDecompositionCore.QrResult
        Dim maxValue = matrix.Cast(Of Double)().Max(Function(value) Math.Abs(value))
        Dim tolerance = 32 * Epsilon * Math.Max(matrix.GetLength(0), matrix.GetLength(1)) * maxValue
        Dim decomposition = MatrixDecompositionCore.DecomposeQr(matrix, tolerance)
        For j = 0 To decomposition.R.GetUpperBound(0)
            If Not (Math.Abs(decomposition.R(j, j)) > tolerance) Then Throw New ArgumentException("The requested design or hypothesis is rank deficient.")
        Next
        Return decomposition
    End Function

    Private Shared Function SliceRows(matrix As Double(,), start As Integer, count As Integer) As Double(,)
        Dim result(count - 1, matrix.GetUpperBound(1)) As Double
        For i = 0 To count - 1
            For j = 0 To matrix.GetUpperBound(1)
                result(i, j) = matrix(start + i, j)
            Next
        Next
        Return result
    End Function

    Private Shared Sub Symmetrize(matrix As Double(,))
        For j = 0 To matrix.GetUpperBound(0)
            For i = 0 To j - 1
                matrix(i, j) = matrix(j, i)
            Next
        Next
    End Sub

    Private Shared Function OriginalSscp(matrix As Double(,), scale As Double()) As Double(,)
        Dim answer(matrix.GetUpperBound(0), matrix.GetUpperBound(1)) As Double
        For i = 0 To matrix.GetUpperBound(0)
            For j = 0 To matrix.GetUpperBound(1)
                answer(i, j) = (matrix(i, j) * Math.Max(scale(i), scale(j))) * Math.Min(scale(i), scale(j))
            Next
        Next
        Return answer
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class
