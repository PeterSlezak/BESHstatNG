Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Linq

''' <summary>
''' Portable histogram binning and Gaussian-overlay calculations formerly housed in
''' the Windows ChartingFunc module. Return array shapes and legacy bin rules are preserved.
''' These helpers intentionally retain the existing input-array mutation by QuartilesComp
''' for Freedman-Diaconis binning and Gaussian overlays.
''' </summary>
Public NotInheritable Class HistogramBinningCore
    Private Sub New()
    End Sub

        Public Shared Function HistogramBinsComputation(arInput() As Double, strType As String) As Object(,)
            Dim edges() As Double = Nothing
            Return ComputeBins(arInput, strType, edges)
        End Function

        Public Shared Function ComputeWithEdges(arInput() As Double, strType As String) As HistogramBinningData
            Dim edges() As Double = Nothing
            Dim bins = ComputeBins(DirectCast(arInput.Clone(), Double()), strType, edges)
            Return New HistogramBinningData(bins, edges, edges(1) - edges(0), True, strType, strType, String.Empty)
        End Function

    ''' <summary>Maximum allocation for explicitly requested raw bins only.</summary>
    Public Const MaximumRawBins As Integer = 10000

    Public Shared Function HistogramBinsComputation(values() As Double, rule As String, prettyBreaks As Boolean) As Object(,)
        If prettyBreaks Then Return HistogramBinsComputation(values, rule)
        Return ComputeRaw(values, rule).Bins
    End Function

    Public Shared Function ComputeWithEdges(values() As Double, rule As String, prettyBreaks As Boolean) As HistogramBinningData
        If prettyBreaks Then Return ComputeWithEdges(values, rule)
        Return ComputeRaw(values, rule)
    End Function

    ''' <summary>Stored-edge intervals are left-closed/right-open; the last is right-closed. No outside clamping.</summary>
    Public Shared Function FindBin(value As Double, edges() As Double) As Integer
        If edges Is Nothing OrElse edges.Length < 2 Then Throw New ArgumentException("At least two stored bin edges are required.", NameOf(edges))
        If Not Finite(value) OrElse value < edges(0) OrElse value > edges(edges.Length - 1) Then Throw New ArgumentOutOfRangeException(NameOf(value), "The observation is outside the stored histogram edges.")
        For index = 0 To edges.Length - 2
            If Not Finite(edges(index)) OrElse Not Finite(edges(index + 1)) OrElse edges(index) >= edges(index + 1) Then Throw New ArgumentException("Stored histogram edges must be finite and strictly increasing.", NameOf(edges))
        Next
        Return FindBinInValidatedEdges(value, edges)
    End Function

    Friend Shared Function FindBinInValidatedEdges(value As Double, edges() As Double) As Integer
        If Not Finite(value) OrElse value < edges(0) OrElse value > edges(edges.Length - 1) Then Throw New ArgumentOutOfRangeException(NameOf(value), "The observation is outside the stored histogram edges.")
        If value = edges(edges.Length - 1) Then Return edges.Length - 2
        Dim low = 0, high = edges.Length - 1
        While high - low > 1
            Dim middle = low + (high - low) \ 2
            If value < edges(middle) Then
                high = middle
            Else
                low = middle
            End If
        End While
        Return low
    End Function

    Private Shared Function ComputeRaw(values() As Double, rule As String) As HistogramBinningData
        Select Case rule
            Case "(Sturges)", "(Doane)", "(Scott)", "(Freedman-Diaconis)"
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(rule), "The raw histogram binning rule is not defined.")
        End Select
        If values Is Nothing OrElse values.Length = 0 Then Throw New ArgumentException("Raw histogram bins require an admitted finite sample.", NameOf(values))
        If values.Any(Function(value) Not Finite(value)) Then Throw New ArgumentException("Raw histogram observations must all be finite.", NameOf(values))
        Dim minimum = values.Min(), maximum = values.Max(), count = values.Length
        Dim effectiveRule = rule, diagnostic = String.Empty, width As Double, edges() As Double
        If minimum = maximum Then
            'A deterministic bin of width max(1,abs(value)); no jitter and no clipping.
            Dim halfWidth = Math.Max(1.0R, Math.Abs(minimum)) / 2.0R
            edges = {minimum - halfWidth, maximum + halfWidth}
            width = halfWidth * 2.0R
            diagnostic = "Constant/singleton sample: one enclosing raw bin of width max(1, abs(value))."
        Else
            'Shift by the minimum where its actual range is representable. This
            'retains adjacent large input differences and tiny sample scales.
            Dim sampleRange = maximum - minimum
            Dim scale = If(Finite(sampleRange), sampleRange, Math.Max(Math.Abs(minimum), Math.Abs(maximum)))
            If Not Finite(scale) OrElse scale <= 0 Then Throw RawGeometryFailure()
            Dim scaled = values.Select(Function(value) If(Finite(sampleRange), (value - minimum) / scale, value / scale)).ToArray()
            Dim binCount As Integer = 0
            Select Case rule
                Case "(Sturges)"
                    binCount = SturgesCount(count)
                Case "(Doane)"
                    If count <= 2 Then
                        effectiveRule = "(Sturges)" : diagnostic = "Doane skewness correction is undefined for n <= 2; raw Sturges fallback."
                        binCount = SturgesCount(count)
                    Else
                        Dim skewness = StatFunc.Skewness(scaled)
                        Dim sampleSize = CDbl(count)
                        Dim denominator = Math.Sqrt(6.0R * (sampleSize - 2.0R) / ((sampleSize + 1.0R) * (sampleSize + 3.0R)))
                        If Not Finite(skewness) OrElse Not Finite(denominator) OrElse denominator <= 0 Then Throw RawGeometryFailure()
                        binCount = Math.Max(1, Convert.ToInt32(Math.Round(1.0R + Math.Log(sampleSize, 2.0R) + Math.Log(1.0R + Math.Abs(skewness) / denominator, 2.0R))))
                    End If
                Case "(Scott)"
                    Dim sampleSpread = StatFunc.stDev(scaled)
                    If Not Finite(sampleSpread) OrElse sampleSpread <= 0 Then Throw RawGeometryFailure()
                    width = (3.5R * sampleSpread / Math.Pow(CDbl(count), 1.0R / 3.0R)) * scale
                Case "(Freedman-Diaconis)"
                    Dim quartiles = StatFunc.QuartilesComp(scaled)
                    Dim spread = quartiles.Q3 - quartiles.Q1
                    If spread = 0.0R Then
                        'Do not confuse loss of a nonzero original IQR with tied
                        'quartiles when a remote outlier overwhelms normalization.
                        Dim original = StatFunc.QuartilesComp(DirectCast(values.Clone(), Double()))
                        If Not Finite(original.Q1) OrElse Not Finite(original.Q3) OrElse original.Q3 <> original.Q1 Then Throw RawGeometryFailure()
                        effectiveRule = "(Sturges)" : diagnostic = "Freedman-Diaconis IQR is zero; raw Sturges fallback."
                        binCount = SturgesCount(count)
                    Else
                        width = (2.0R * spread / Math.Pow(CDbl(count), 1.0R / 3.0R)) * scale
                    End If
            End Select
            If binCount > 0 Then
                If binCount > MaximumRawBins Then Throw RawResourceFailure()
                width = RangePerBin(minimum, maximum, binCount)
                ReDim edges(binCount)
                For index = 0 To binCount
                    'Convex interpolation avoids an overflowing whole range.
                    Dim fraction = CDbl(index) / binCount
                    edges(index) = If(Finite(sampleRange), minimum + sampleRange * fraction, minimum * (1.0R - fraction) + maximum * fraction)
                Next
                edges(0) = minimum : edges(binCount) = maximum
            Else
                If Not Finite(width) OrElse width <= 0.0R Then Throw RawGeometryFailure()
                'Reject before quotient conversion/allocation. Do not cap/change h.
                If width < RangePerBin(minimum, maximum, MaximumRawBins) AndAlso RawBoundary(minimum, width, MaximumRawBins) < maximum Then Throw RawResourceFailure()
                Dim ratio = If(Finite(sampleRange), sampleRange / width, maximum / width - minimum / width)
                If Not Finite(ratio) OrElse ratio > MaximumRawBins + 1.0R Then Throw RawResourceFailure()
                binCount = Math.Max(1, Convert.ToInt32(Math.Ceiling(ratio)))
                'A quotient rounded just above an integer must not add a bin if
                'the actually constructed prior boundary already encloses max.
                While binCount > 1 AndAlso RawBoundary(minimum, width, binCount - 1) >= maximum
                    binCount -= 1
                End While
                While RawBoundary(minimum, width, binCount) < maximum
                    binCount += 1
                    If binCount > MaximumRawBins Then Throw RawResourceFailure()
                End While
                If binCount > MaximumRawBins Then Throw RawResourceFailure()
                ReDim edges(binCount)
                For index = 0 To binCount
                    edges(index) = RawBoundary(minimum, width, index)
                Next
            End If
        End If
        If Not Finite(width) OrElse width <= 0 Then Throw RawGeometryFailure()
        Dim bins(edges.Length - 2, 1) As Object
        Dim previousMidpoint = Double.NegativeInfinity
        For index = 0 To edges.Length - 2
            If Not Finite(edges(index)) OrElse Not Finite(edges(index + 1)) OrElse edges(index + 1) <= edges(index) Then Throw RawGeometryFailure()
            Dim midpoint = SafeMidpoint(edges(index), edges(index + 1))
            If Not Finite(midpoint) OrElse midpoint <= previousMidpoint OrElse midpoint <= edges(index) OrElse midpoint >= edges(index + 1) Then Throw RawGeometryFailure()
            bins(index, 0) = midpoint : bins(index, 1) = 0 : previousMidpoint = midpoint
        Next
        If edges(0) > minimum OrElse edges(edges.Length - 1) < maximum Then Throw RawGeometryFailure()
        For Each value In values
            Dim index = FindBinInValidatedEdges(value, edges)
            bins(index, 1) = CInt(bins(index, 1)) + 1
        Next
        Return New HistogramBinningData(bins, edges, width, False, rule, effectiveRule, diagnostic)
    End Function

    Private Shared Function SturgesCount(count As Integer) As Integer
        Return Math.Max(1, Convert.ToInt32(Math.Round(1.0R + Math.Log(CDbl(count), 2.0R))))
    End Function

    Private Shared Function RangePerBin(minimum As Double, maximum As Double, count As Integer) As Double
        Dim span = maximum - minimum
        Return If(Finite(span), span / count, maximum / count - minimum / count)
    End Function

    Private Shared Function RawBoundary(minimum As Double, width As Double, index As Integer) As Double
        Dim offset = width * index
        Dim result = If(Finite(offset), minimum + offset, (minimum / 2.0R + (width / 2.0R) * index) * 2.0R)
        If Not Finite(result) Then Throw RawGeometryFailure()
        Return result
    End Function

    Private Shared Function SafeMidpoint(left As Double, right As Double) As Double
        Dim span = right - left
        Return If(Finite(span), left + span / 2.0R, left / 2.0R + right / 2.0R)
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared Function RawGeometryFailure() As InvalidOperationException
        Return New InvalidOperationException("Raw histogram geometry is not representable as finite, strictly increasing edges and distinct interior midpoints; no snapping, clipping or numerical fallback was applied.")
    End Function

    Private Shared Function RawResourceFailure() As InvalidOperationException
        Return New InvalidOperationException("The requested raw histogram exceeds the 10,000-bin resource limit; the theoretical width was not changed.")
    End Function

    ''' <summary>Width-aware raw overlay; legacy midpoint overload remains unchanged.</summary>
    Public Shared Function GaussOverlayComputation(values() As Double, binWidth As Double) As Double(,)
        If values Is Nothing OrElse values.Length < 2 OrElse values.Any(Function(value) Not Finite(value)) OrElse Not Finite(binWidth) OrElse binWidth <= 0 Then Throw New InvalidOperationException("The requested raw normal overlay requires a finite sample and positive nominal bin width.")
        Dim quartiles = StatFunc.QuartilesComp(values)
        Dim centre = (quartiles.Q3 + quartiles.Q1) / 2.0R
        Dim spread = (quartiles.Q3 - quartiles.Q1) / 1.34898R
        If Not Finite(centre) OrElse Not Finite(spread) OrElse spread <= 0 Then Throw New InvalidOperationException("The raw histogram bins are valid, but the quartile-fitted normal overlay has undefined or unrepresentable spread.")
        Dim minimum = values.Min(), stepSize = (values.Max() - minimum) / 99.0R
        If Not Finite(stepSize) OrElse stepSize <= 0 Then Throw New InvalidOperationException("The raw normal overlay x coordinates are not representable.")
        Dim output(99, 1) As Double
        For index = 0 To 99
            output(index, 0) = minimum + stepSize * index
            Dim standardDensity = Global.BESHStatNG.Core.distributions.DNorm((output(index, 0) - centre) / spread)
            'Scale the existing density in logarithms to avoid density*n or
            'n*h overflow when the final raw frequency remains representable.
            output(index, 1) = If(standardDensity = 0.0R, 0.0R, Math.Exp(Math.Log(standardDensity) + Math.Log(CDbl(values.Length)) + Math.Log(binWidth) - Math.Log(spread)))
            If Not Finite(output(index, 0)) OrElse Not Finite(output(index, 1)) Then Throw New InvalidOperationException("The raw normal overlay density coordinates are not representable.")
        Next
        Return output
    End Function

        Private Shared Function ComputeBins(arInput() As Double, strType As String, ByRef capturedEdges() As Double) As Object(,)

        Dim iNoBins As Integer, sBinSize As Double, i As Integer
        Dim sDenominator As Double, out(,) As Object
        Dim Quartiles As udQuartiles
        Dim nn As Integer = arInput.Length

        'select method used for Bin number determination
        Dim min As Double = arInput.Min()
        Select Case strType
            Case Is = "(Sturges)"
                iNoBins = Convert.ToInt32(Math.Round(1 + Math.Log(nn, 2)))
                sBinSize = (arInput.Max() - min) / iNoBins

            Case Is = "(Doane)"
                sDenominator = Math.Sqrt(6 * (nn - 2) / ((nn + 1) * (nn + 3)))
                iNoBins = Convert.ToInt32(Math.Round(1 + Math.Log(nn, 2) + Math.Log(1.0 + (Math.Abs(StatFunc.Skewness(arInput)) / sDenominator), 2)))
                sBinSize = (arInput.Max() - min) / iNoBins

            Case Is = "(Scott)"
                sBinSize = 3.5 * StatFunc.stDev(arInput) / Math.Pow(nn, 1.0R / 3.0R)
                iNoBins = Convert.ToInt32(Math.Round((arInput.Max() - min) / sBinSize))

            Case Is = "(Freedman-Diaconis)"
                'compute quartiles with user defined function
                Quartiles = StatFunc.QuartilesComp(arInput)

                sBinSize = 2.0 * (Quartiles.Q3 - Quartiles.Q1) / Math.Pow(nn, 1.0R / 3.0R)
                iNoBins = Convert.ToInt32(Math.Round((arInput.Max() - min) / sBinSize))
        End Select


        If iNoBins < 1 Then iNoBins = 1

        'Snap bin edges to "pretty" rounded numbers (R-style pretty())
        Dim dMax As Double = arInput.Max()
        Dim breaks() As Double = PrettyBreaks(min, dMax, iNoBins)

        'Update min/bin size/bin count to the snapped breaks
        min = breaks(0)
        iNoBins = breaks.Length - 1
        If iNoBins < 1 Then iNoBins = 1
        sBinSize = breaks(1) - breaks(0)

        ReDim out(iNoBins - 1, 1)
        Dim digs As Integer = DecimalsForStep(sBinSize)

        ' Midpoints may require more decimals than the bin width (e.g. step=1 => midpoint ends with .5)
        Dim midDigs As Integer = digs
        Dim halfStep As Double = sBinSize / 2.0
        If Math.Abs(halfStep - Math.Round(halfStep, midDigs)) > 0.000000000001 Then
            midDigs += 1
        End If

        'Midpoints and initialize frequencies
        For i = 0 To iNoBins - 1
            out(i, 0) = Math.Round((breaks(i) + breaks(i + 1)) / 2.0, midDigs)
            out(i, 1) = 0
        Next

        'Count frequencies (include the right-most edge in the last bin)
        For i = 0 To nn - 1
            Dim x As Double = arInput(i)
            Dim idx As Integer

            If x >= breaks(breaks.Length - 1) Then
                idx = iNoBins - 1
            Else
                idx = Convert.ToInt32(Math.Floor((x - min) / sBinSize))
                If idx < 0 Then idx = 0
                If idx > iNoBins - 1 Then idx = iNoBins - 1
            End If

            out(idx, 1) = Convert.ToInt32(out(idx, 1)) + 1
        Next

        capturedEdges = DirectCast(breaks.Clone(), Double())
        Return out
    End Function

    ''' <summary>
    ''' Returns a "nice" step size close to <paramref name="rawStep"/> using the common 1-2-5-10 rule.
    ''' </summary>
    ''' <param name="rawStep">
    ''' The raw (unrounded) step size, typically computed as (max - min) / targetBins.
    ''' The sign is ignored; the result is always positive.
    ''' </param>
    ''' <returns>
    ''' A positive "nice" step size of the form {1, 2, 5, 10} × 10^k that is greater than or equal to
    ''' the magnitude of <paramref name="rawStep"/> (except for 0, which yields 1).
    ''' </returns>
    ''' <remarks>
    ''' This mirrors the idea used by major statistical tools when producing human-friendly axis ticks
    ''' and histogram breaks. The chosen step is intentionally simple (powers of ten scaled by 1/2/5/10).
    ''' </remarks>
    Private Shared Function NiceStep125(rawStep As Double) As Double
            rawStep = Math.Abs(rawStep)
            If rawStep = 0 Then Return 1.0

            Dim exponent As Double = Math.Floor(Math.Log10(rawStep))
            Dim fraction As Double = rawStep / (Math.Pow(10.0R, exponent))

            Dim niceFraction As Double
            If fraction <= 1.0 Then
                niceFraction = 1.0
            ElseIf fraction <= 2.0 Then
                niceFraction = 2.0
            ElseIf fraction <= 5.0 Then
                niceFraction = 5.0
            Else
                niceFraction = 10.0
            End If

            Return niceFraction * (Math.Pow(10.0R, exponent))
        End Function

        ''' <summary>
        ''' Determines a reasonable number of decimal digits for rounding values that lie on a given step size.
        ''' </summary>
        ''' <param name="stepSize">The step size used for breaks (bin width). The sign is ignored.</param>
        ''' <returns>
        ''' The number of decimal digits to use with <see cref="Math.Round(Double, Integer)"/>.
        ''' For steps &gt;= 1 returns 0; for steps like 0.1 returns 1; for 0.01 returns 2; etc.
        ''' </returns>
        ''' <remarks>
        ''' This is a pragmatic helper to keep computed breaks and midpoints visually clean.
        ''' It assumes the step is a decimal-friendly number produced by <see cref="NiceStep125(Double)"/>.
        ''' </remarks>
        Private Shared Function DecimalsForStep(stepSize As Double) As Integer
            stepSize = Math.Abs(stepSize)
            If stepSize = 0 Then Return 0
            Dim exp As Integer = Convert.ToInt32(Math.Floor(Math.Log10(stepSize)))
            If exp >= 0 Then
                Return 0
            Else
                'e.g. step=0.01 -> exp=-2 -> 2 decimals
                Return -exp
            End If
        End Function

        ''' <summary>
        ''' Computes "pretty" histogram breakpoints that expand <paramref name="dMin"/> and <paramref name="dMax"/>
        ''' to clean rounded edges and use a human-friendly step size.
        ''' </summary>
        ''' <param name="dMin">Minimum data value (may be greater than <paramref name="dMax"/>; values will be swapped).</param>
        ''' <param name="dMax">Maximum data value.</param>
        ''' <param name="targetBins">Requested (approximate) number of bins. The returned number of bins may differ.</param>
        ''' <returns>
        ''' An array of breakpoints of length (numberOfBins + 1). The first element is the snapped minimum edge and the last
        ''' element is the snapped maximum edge. Consecutive differences define the bin width.
        ''' </returns>
        ''' <remarks>
        ''' The algorithm:
        ''' <list type="number">
        '''   <item><description>Compute a raw step ≈ (dMax - dMin) / targetBins.</description></item>
        '''   <item><description>Round the step to a "nice" value via the 1-2-5-10 rule.</description></item>
        '''   <item><description>Expand the min/max outward to multiples of the nice step.</description></item>
        '''   <item><description>Generate equally spaced breaks between the expanded bounds.</description></item>
        ''' </list>
        ''' This is similar in spirit to R's approach where a target bin count is computed first (e.g., Sturges/Scott/FD),
        ''' then breaks are snapped to "pretty" values for readability.
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' Dim br = PrettyBreaks(2.13, 9.92, 7)
        ''' ' Might yield breaks like: 2, 3, 4, 5, 6, 7, 8, 9, 10 (step = 1)
        ''' </code>
        ''' </example>
        Private Shared Function PrettyBreaks(dMin As Double, dMax As Double, targetBins As Integer) As Double()
            If targetBins < 1 Then targetBins = 1
            If Double.IsNaN(dMin) OrElse Double.IsNaN(dMax) Then
                Return New Double() {0.0, 1.0}
            End If

            ' Ensure min <= max
            If dMax < dMin Then
                Dim tmp As Double = dMin : dMin = dMax : dMax = tmp
            End If

            Dim niceStep As Double
            Dim digs As Integer

            If dMax = dMin Then
                ' Degenerate range: build a tiny symmetric range
                niceStep = NiceStep125(Math.Abs(dMin))
                If niceStep = 0 Then niceStep = 1.0
                digs = DecimalsForStep(niceStep)
                Return New Double() {Math.Round(dMin - niceStep, digs), Math.Round(dMax + niceStep, digs)}
            End If

            Dim rawStep As Double = (dMax - dMin) / Convert.ToDouble(targetBins)
            niceStep = NiceStep125(rawStep)
            If niceStep = 0 Then niceStep = 1.0

            Dim graphMin As Double = Math.Floor(dMin / niceStep) * niceStep
            Dim graphMax As Double = Math.Ceiling(dMax / niceStep) * niceStep

            ' Ensure at least 2 breaks (1 bin)
            Dim nBins As Integer = Convert.ToInt32(Math.Round((graphMax - graphMin) / niceStep))
            If nBins < 1 Then nBins = 1

            digs = DecimalsForStep(niceStep)
            Dim breaks(nBins) As Double
            For i As Integer = 0 To nBins
                breaks(i) = Math.Round(graphMin + i * niceStep, digs)
            Next

            Return breaks
        End Function



        ''' <summary>
        ''' Computes a Gaussian overlay curve for a histogram using robust estimates of
        ''' mean and standard deviation based on quartiles:
        ''' <code>
        ''' mean ≈ (Q1 + Q3) / 2
        ''' sd   ≈ (Q3 − Q1) / 1.34898
        ''' </code>
        '''
        ''' The function generates 100 points spanning the data range and returns:
        ''' <list type="bullet">
        '''   <item><description>Column 0: X‑values</description></item>
        '''   <item><description>Column 1: Scaled Gaussian density values</description></item>
        ''' </list>
        '''
        ''' The scaling factor <c>n × binWidth</c> ensures the curve is comparable to
        ''' histogram frequencies.
        '''
        ''' External dependencies:
        ''' <list type="bullet">
        '''   <item><description><c>QuartilesComp</c></description></item>
        '''   <item><description><c>DNorm</c> — normal density function</description></item>
        ''' </list>
        ''' </summary>
        ''' <param name="arData">Raw data values.</param>
        ''' <param name="arBinMidVal">Histogram bin midpoints.</param>
        ''' <returns>A 100×2 matrix of Gaussian overlay coordinates.</returns>
        Public Shared Function GaussOverlayComputation(arData() As Double, arBinMidVal() As Double) As Double(,)

            Dim dBinSize As Double
            Dim out(99, 1) As Double, arNormInv(99) As Double
            Dim n As Integer = arData.Length
            Dim Quartiles As udQuartiles = StatFunc.QuartilesComp(arData)
            Dim dMean As Double = (Quartiles.Q3 + Quartiles.Q1) / 2.0
            'because gaussian dist has Q1 and Q2 at mean +/- 0.67449 so denominator is 2 * this value
            Dim dSD As Double = (Quartiles.Q3 - Quartiles.Q1) / 1.34898

            Dim mids = arBinMidVal.Distinct().OrderBy(Function(x) x).ToArray()
            If mids.Length >= 2 Then
                dBinSize = mids(1) - mids(0)
            Else
                dBinSize = 1.0
            End If

            'calculate 100 values for superimposed gaussian curve
            Dim dMin As Double = arData.Min()
            Dim dStep As Double = (arData.Max() - dMin) / 99.0
            For i = 0 To 99
                out(i, 0) = dMin + (dStep * i)
                arNormInv(i) = Global.BESHStatNG.Core.distributions.DNorm(out(i, 0), dMean, dSD)
                out(i, 1) = arNormInv(i) * n * dBinSize
            Next

            Return out
        End Function

End Class

Public NotInheritable Class HistogramBinningData
    Private ReadOnly binData(,) As Object, edgeData() As Double
    Friend Sub New(bins(,) As Object, edges() As Double)
        binData = DirectCast(bins.Clone(), Object(,)) : edgeData = DirectCast(edges.Clone(), Double())
    End Sub
    Friend Sub New(bins(,) As Object, edges() As Double, binWidth As Double, prettyBreaks As Boolean, requestedRule As String, effectiveRule As String, diagnostic As String)
        Me.New(bins, edges)
        Me.BinWidth = binWidth : Me.PrettyBreaks = prettyBreaks
        Me.RequestedRule = requestedRule : Me.EffectiveRule = effectiveRule : Me.Diagnostic = diagnostic
    End Sub
    Public ReadOnly Property BinWidth As Double
    Public ReadOnly Property PrettyBreaks As Boolean = True
    Public ReadOnly Property RequestedRule As String = String.Empty
    Public ReadOnly Property EffectiveRule As String = String.Empty
    Public ReadOnly Property Diagnostic As String = String.Empty
    Public ReadOnly Property Bins As Object(,)
        Get
            Return DirectCast(binData.Clone(), Object(,))
        End Get
    End Property
    Public ReadOnly Property Edges As Double()
        Get
            Return DirectCast(edgeData.Clone(), Double())
        End Get
    End Property
End Class
