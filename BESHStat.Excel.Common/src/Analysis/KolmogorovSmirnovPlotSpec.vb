Option Explicit On
Option Strict On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic
Imports System.Collections.ObjectModel
Imports System.Globalization
Imports System.Linq
Imports System.Text
Imports System.Xml.Linq
Imports BESHStatNG.Excel.Common.ChartPreparation.CdfSeries


    Public Enum KolmogorovSmirnovPlotSeriesKind
        Empirical = 0
        Reference = 1
        DPlus = 2
        DMinus = 3
    End Enum
    ''' <summary>One precomputed XY line in the existing CDF chart34 payload contract.</summary>
    Public NotInheritable Class KolmogorovSmirnovPlotSeries
        Public Sub New(name As String, payload As SeriesPayload, color As Integer, dashed As Boolean, weight As Single)
            Me.New(name, payload, color, dashed, weight, KolmogorovSmirnovPlotSeriesKind.Empirical)
        End Sub
        Public Sub New(name As String, payload As SeriesPayload, color As Integer, dashed As Boolean, weight As Single, kind As KolmogorovSmirnovPlotSeriesKind)
            If payload Is Nothing Then Throw New ArgumentNullException(NameOf(payload))
            Me.Name = name
            Me.Payload = payload
            Me.Color = color
            Me.Dashed = dashed
            Me.Weight = weight
            Me.Kind = kind
        End Sub
        Public ReadOnly Property Name As String
        Public ReadOnly Property Payload As SeriesPayload
        Public ReadOnly Property Color As Integer
        Public ReadOnly Property Dashed As Boolean
        Public ReadOnly Property Weight As Single
        Public ReadOnly Property Kind As KolmogorovSmirnovPlotSeriesKind
    End Class

    ''' <summary>Immutable chart geometry from the stored tested sample/null snapshot.
    ''' No fitting, KS recomputation, row-provenance invention or native host work occurs.
    ''' A known stored fitted/fixed normal or uniform snapshot always supplies its own
    ''' evaluator. The optional delegate is used only for other immutable tested nulls;
    ''' it is consumed while building points and is never retained.</summary>
    Public NotInheritable Class KolmogorovSmirnovPlotSpec
        Public Const MaximumPoints As Integer = 50000
        Private ReadOnly _series As IReadOnlyList(Of KolmogorovSmirnovPlotSeries)
        Private Sub New(statistic As KsResult, groupId As String, groupLabel As String, nullMode As String,
                        calibrationLabel As String, probability As Double?, title As String, xmin As Double,
                        xmax As Double, series As IEnumerable(Of KolmogorovSmirnovPlotSeries), available As Boolean, diagnostic As String,
                        Optional fitted As FittedNormalKsResult = Nothing)
            Me.Statistic = statistic
            Me.GroupId = groupId
            Me.GroupLabel = groupLabel
            Me.NullMode = nullMode
            Me.CalibrationLabel = calibrationLabel
            Me.PValue = probability
            Me.Title = title
            Me.XMinimum = xmin
            Me.XMaximum = xmax
            Me.Available = available
            Me.Diagnostic = diagnostic
            Me.FittedResult = fitted
            _series = New ReadOnlyCollection(Of KolmogorovSmirnovPlotSeries)(series.ToList())
        End Sub
        Public ReadOnly Property Available As Boolean
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property GroupId As String
        Public ReadOnly Property GroupLabel As String
        Public ReadOnly Property NullMode As String
        Public ReadOnly Property CalibrationLabel As String
        Public ReadOnly Property PValue As Double?
        Public ReadOnly Property Title As String
        Public ReadOnly Property XMinimum As Double
        Public ReadOnly Property XMaximum As Double
        Public ReadOnly Property Statistic As KsResult
        Public ReadOnly Property FittedResult As FittedNormalKsResult
        Public ReadOnly Property Fit As FittedNormalParameters
            Get
                If FittedResult Is Nothing Then Return Nothing
                Return FittedResult.Fit
            End Get
        End Property
        Public ReadOnly Property CalibrationAvailable As Boolean
            Get
                If FittedResult IsNot Nothing Then Return FittedResult.CalibrationAvailable
                Return Statistic IsNot Nothing AndAlso Statistic.CalibrationAvailable
            End Get
        End Property
        Public ReadOnly Property DecisionAvailable As Boolean
            Get
                If FittedResult IsNot Nothing Then Return FittedResult.DecisionAvailable
                Return Statistic IsNot Nothing AndAlso Statistic.DecisionAvailable
            End Get
        End Property
        Public ReadOnly Property Reject As Boolean?
            Get
                If FittedResult IsNot Nothing Then Return FittedResult.Reject
                If Statistic Is Nothing Then Return Nothing
                Return Statistic.Reject
            End Get
        End Property
        Public Function AccessibleDescription() As String
                If Not Available Then Return Diagnostic
                Dim alpha=If(FittedResult Is Nothing,Statistic.Alpha,FittedResult.Alpha)
                Dim decision=If(Not DecisionAvailable OrElse Not Reject.HasValue,"decision unavailable",If(Reject.Value,"nominal reject","nominal do not reject"))
                Dim meaning="Right-continuous ECDF, reference CDF, and stored D+/D- maximum separation witnesses; no CDF confidence band. " &
                    NullMode & "; calibration: " & CalibrationLabel & "; alpha=" & alpha.ToString("G17",CultureInfo.InvariantCulture) & "; " & decision & "."
                Dim warning=If(FittedResult Is Nothing,Statistic.Diagnostic,FittedResult.Diagnostic)
                If Statistic.HasTies Then meaning &= " Continuous-reference approximate calibration with ties; nominal decisions require this qualification."
                If FittedResult IsNot Nothing Then
                    meaning &= " Refitted-normal Monte Carlo with plus-one p; B=" & FittedResult.B.ToString(CultureInfo.InvariantCulture) &
                        "; seed=" & FittedResult.Seed.ToString(CultureInfo.InvariantCulture) & ". " & FittedResult.UncertaintyMethod & "."
                    If FittedResult.UncertaintyLower.HasValue AndAlso FittedResult.UncertaintyUpper.HasValue Then meaning &=
                        " Simulation uncertainty [" & FittedResult.UncertaintyLower.Value.ToString("G17",CultureInfo.InvariantCulture) & ", " &
                        FittedResult.UncertaintyUpper.Value.ToString("G17",CultureInfo.InvariantCulture) & "]; this concerns the simulated exceedance probability, not a CDF confidence band."
                    If FittedResult.NearAlpha Then meaning &= " Boundary-uncertain Monte Carlo decision: the simulation interval includes alpha."
                End If
                Return ChartSemanticDescription.Create(Title,"Original measurement","Probability 0..1",meaning,warning,_series.Select(Function(item) item.Name))
        End Function
        Public ReadOnly Property Series As IReadOnlyList(Of KolmogorovSmirnovPlotSeries)
            Get
                Return _series
            End Get
        End Property
        Public Shared Function Build(statistic As KsResult, groupId As String, groupLabel As String,
                                     nullMode As String, calibrationLabel As String, pValue As Double?,
                                     Optional reference As Func(Of Double, Double) = Nothing,
                                     Optional fitted As FittedNormalKsResult = Nothing) As KolmogorovSmirnovPlotSpec
            groupId = If(groupId, String.Empty)
            groupLabel = If(groupLabel, String.Empty)
            nullMode = If(nullMode, String.Empty)
            calibrationLabel = If(calibrationLabel, String.Empty)
            Dim unavailable As Func(Of String, KolmogorovSmirnovPlotSpec) = Function(reason) New KolmogorovSmirnovPlotSpec(statistic, groupId, groupLabel, nullMode, calibrationLabel, pValue, String.Empty, Double.NaN, Double.NaN, Array.Empty(Of KolmogorovSmirnovPlotSeries)(), False, reason, fitted)
            If statistic Is Nothing OrElse Not statistic.StatisticAvailable Then Return unavailable("KS chart unavailable: no valid stored statistic/geometry; valid report components are retained.")
            If fitted IsNot Nothing AndAlso Not Object.ReferenceEquals(fitted.Statistic, statistic) Then Return unavailable("KS chart unavailable: fitted calibration does not reference this exact immutable tested statistic.")
            If pValue.HasValue AndAlso (Not Finite(pValue.Value) OrElse pValue.Value < 0 OrElse pValue.Value > 1) Then Return unavailable("KS chart unavailable: invalid supplied calibration metadata.")
            Dim storedP = If(fitted Is Nothing, statistic.PValue, fitted.PValue)
            If storedP.HasValue <> pValue.HasValue OrElse (pValue.HasValue AndAlso storedP.GetValueOrDefault() <> pValue.Value) Then Return unavailable("KS chart unavailable: probability metadata does not match the stored inference result.")
            Dim values = statistic.SortedValues, f = statistic.CdfValues
            If values.Length = 0 OrElse values.Length <> f.Length Then Return unavailable("KS chart unavailable: incomplete immutable observation/CDF snapshot.")
            Dim xmin As Double, xmax As Double
            If Not Bounds(values(0), values(values.Length - 1), xmin, xmax) Then Return unavailable("KS chart unavailable: a finite representable axis with honest outer ECDF levels cannot be formed.")
            Dim normalKnot As Func(Of Double, Double) = Nothing
            If fitted IsNot Nothing AndAlso fitted.Fit IsNot Nothing Then
                Dim fit = fitted.Fit
                reference = AddressOf fit.Evaluate
                normalKnot = Function(z) Affine(fit.Origin, fit.Scale, fit.ScaledMean + z * fit.ScaledStandardDeviation)
            ElseIf statistic.Mean.HasValue AndAlso statistic.StandardDeviation.HasValue Then
                Dim normal As New FixedNormalCdf(statistic.Mean.Value, statistic.StandardDeviation.Value)
                reference = AddressOf normal.Evaluate
                normalKnot = Function(z) Affine(normal.Mean, normal.StandardDeviation, z)
            ElseIf statistic.UniformLower.HasValue AndAlso statistic.UniformUpper.HasValue Then
                Dim uniform As New FixedUniformCdf(statistic.UniformLower.Value, statistic.UniformUpper.Value)
                reference = AddressOf uniform.Evaluate
            ElseIf reference Is Nothing Then
                Return unavailable("KS chart unavailable: this null has no supplied immutable reference-curve evaluator; its statistic/report remain available.")
            End If
            Try
                Dim empiricalX As New List(Of Double), empiricalY As New List(Of Double)
                empiricalX.Add(xmin) : empiricalY.Add(0)
                Dim first = 0
                While first < values.Length
                    Dim last = first
                    While last + 1 < values.Length AndAlso values(last + 1) = values(first)
                        last += 1
                    End While
                    empiricalX.Add(values(first)) : empiricalY.Add(first / CDbl(values.Length))
                    empiricalX.Add(values(first)) : empiricalY.Add((last + 1) / CDbl(values.Length))
                    first = last + 1
                End While
                empiricalX.Add(xmax) : empiricalY.Add(1)
                Dim curve As New SortedDictionary(Of Double, Double)()
                For i = 0 To 240
                    Dim t = i / 240.0R
                    Dim x = If(i = 0, xmin, If(i = 240, xmax, xmin + (xmax - xmin) * t))
                    If Not Finite(x) Then Return unavailable("KS chart unavailable: nonfinite sampled reference geometry.")
                    If Not curve.ContainsKey(x) Then curve.Add(x, reference(x))
                Next
                'A wide measurement axis must not spread a narrow normal transition
                'over one coarse axis-grid interval. Add normal-scale knots from the
                'exact stored fit, without changing any observation or witness x.
                If normalKnot IsNot Nothing Then
                    For i = -80 To 80
                        Dim x = normalKnot(i / 10.0R)
                        If Finite(x) AndAlso x >= xmin AndAlso x <= xmax Then curve(x) = reference(x)
                    Next
                End If
                'Observed/witness values override every sampled knot with the exact
                'CDF values already used by inference; no KS statistic is recomputed.
                For i = 0 To values.Length - 1
                    curve(values(i)) = f(i)
                Next
                Dim previous = -1.0R
                For Each point In curve
                    If Not Finite(point.Value) OrElse point.Value < 0 OrElse point.Value > 1 OrElse point.Value < previous Then Return unavailable("KS chart unavailable: reference-curve evaluations were nonfinite, out of range or nonmonotone.")
                    previous = point.Value
                Next
                Dim count = empiricalX.Count + curve.Count + 4
                If count > MaximumPoints Then Return unavailable("KS chart unavailable: the explicit 50000-point budget would be exceeded; no observations or witness points were dropped.")
                Dim plus = statistic.PositiveWitness, minus = statistic.NegativeWitness
                Dim plusName = "D+ (ECDF right - CDF) = " & statistic.DPlus.ToString("G8", CultureInfo.InvariantCulture) & If(plus.IsGlobalMaximum, " (global D)", "")
                Dim minusName = "D- magnitude (CDF - ECDF left) = " & statistic.DMinus.ToString("G8", CultureInfo.InvariantCulture) & If(minus.IsGlobalMaximum, " (global D)", "")
                Dim lines As KolmogorovSmirnovPlotSeries() = {
                    New KolmogorovSmirnovPlotSeries("Empirical CDF (right-continuous)", New SeriesPayload(empiricalX.ToArray(), empiricalY.ToArray()), &HD59B5B, False, 1.5F, KolmogorovSmirnovPlotSeriesKind.Empirical),
                    New KolmogorovSmirnovPlotSeries("Reference CDF: " & nullMode, New SeriesPayload(curve.Keys.ToArray(), curve.Values.ToArray()), &H317DED, True, 1.5F, KolmogorovSmirnovPlotSeriesKind.Reference),
                    New KolmogorovSmirnovPlotSeries(plusName, New SeriesPayload({plus.X, plus.X}, {plus.Reference, plus.Empirical}), &H408000, False, If(plus.IsGlobalMaximum, 3.0F, 1.25F), KolmogorovSmirnovPlotSeriesKind.DPlus),
                    New KolmogorovSmirnovPlotSeries(minusName, New SeriesPayload({minus.X, minus.X}, {minus.Empirical, minus.Reference}), &H800080, True, If(minus.IsGlobalMaximum, 3.0F, 1.25F), KolmogorovSmirnovPlotSeriesKind.DMinus)}
                Dim probability = If(pValue.HasValue, If(statistic.HasTies, "p (approx.; ties)=", "p=") & pValue.GetValueOrDefault().ToString("G8", CultureInfo.InvariantCulture), "p unavailable")
                Dim title = String.Format(CultureInfo.InvariantCulture, "KS ECDF / reference - {0} [{1}]; {2}; N={3}; D={4:G8}; {5}", groupLabel, groupId, nullMode, statistic.N, statistic.D, probability)
                Dim alpha=If(fitted Is Nothing,statistic.Alpha,fitted.Alpha),decisionAvailable=If(fitted Is Nothing,statistic.DecisionAvailable,fitted.DecisionAvailable)
                Dim reject=If(fitted Is Nothing,statistic.Reject,fitted.Reject)
                title &= "; alpha=" & alpha.ToString("G6",CultureInfo.InvariantCulture) & "; " &
                    If(Not decisionAvailable OrElse Not reject.HasValue,"decision unavailable",If(reject.GetValueOrDefault(),"nominal reject","nominal do not reject"))
                If fitted IsNot Nothing AndAlso fitted.NearAlpha Then title &= "; boundary-uncertain MC"
                Return New KolmogorovSmirnovPlotSpec(statistic, groupId, groupLabel, nullMode, calibrationLabel, pValue, title, xmin, xmax, lines, True, "Stored KS snapshot; straight sampled reference segments, no refitting or native visibility claim." & If(statistic.HasTies," " & If(fitted IsNot Nothing,fitted.Diagnostic,statistic.Diagnostic),""), fitted)
            Catch ex As OperationCanceledException
                Throw
            Catch ex As Exception
                Return unavailable("KS chart unavailable: bounded reference-curve preparation failed; statistical output is retained.")
            End Try
        End Function
        Private Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
        Private Shared Function Affine(origin As Double, scale As Double, value As Double) As Double
            Dim result = origin + scale * value
            If Finite(result) Then Return result
            'Only a geometric knot is being formed. Half-scaled arithmetic can
            'resolve cancellation when the intermediate product would overflow.
            Return (origin / 2.0R + (scale / 2.0R) * value) * 2.0R
        End Function
        Private Shared Function Bounds(low As Double, high As Double, ByRef xmin As Double, ByRef xmax As Double) As Boolean
            If Not Finite(low) OrElse Not Finite(high) OrElse high < low Then Return False
            Dim width = high - low
            If Not Finite(width) Then Return False
            Dim padding = If(width > 0, width * 0.05R, Math.Max(1.0R, Math.Abs(low) * 0.05R))
            xmin = low - padding : xmax = high + padding
            If Not Finite(xmin) OrElse xmin >= low Then xmin = NextDown(low)
            If Not Finite(xmax) OrElse xmax <= high Then xmax = NextUp(high)
            Return Finite(xmin) AndAlso Finite(xmax) AndAlso xmin < low AndAlso xmax > high AndAlso Finite(xmax - xmin) AndAlso xmax > xmin
        End Function
        Private Shared Function NextUp(value As Double) As Double
            If value = 0 Then Return Double.Epsilon
            Dim bits = BitConverter.DoubleToInt64Bits(value)
            Return BitConverter.Int64BitsToDouble(If(value > 0, bits + 1, bits - 1))
        End Function
        Private Shared Function NextDown(value As Double) As Double
            Return -NextUp(-value)
        End Function
        ''' <summary>Portable documentation/review illustration only, from this exact spec.
        ''' This SVG is not a native screenshot or a second production chart route.</summary>
        Private Shared Function TitleLines(value As String) As IReadOnlyList(Of String)
            Dim lines As New List(Of String),line As New StringBuilder(),count=0
            Dim elements=StringInfo.GetTextElementEnumerator(value)
            While elements.MoveNext()
                If count=100 Then
                    lines.Add(line.ToString()) : line.Clear() : count=0
                    If lines.Count=128 Then Throw New InvalidOperationException("KS portable title exceeds the bounded header layout; native chart and statistical result are retained.")
                End If
                line.Append(elements.GetTextElement()) : count+=1
            End While
            If line.Length>0 Then lines.Add(line.ToString())
            Return lines.AsReadOnly()
        End Function
        Public Function ToSvg() As String
            If Not Available Then Throw New InvalidOperationException(Diagnostic)
            Dim heading=TitleLines(Title),offset=Math.Max(0,heading.Count-1)*18
            Dim ns As XNamespace = "http://www.w3.org/2000/svg"
            Dim svg As New XElement(ns + "svg", New XAttribute("viewBox", "0 0 960 " & (600+offset).ToString(CultureInfo.InvariantCulture)), New XAttribute("role", "img"), New XAttribute("data-native", "NOT_RUN"), New XElement(ns + "title", Title))
            svg.Add(New XAttribute("aria-label",Title),New XElement(ns + "desc",AccessibleDescription()))
            svg.Add(New XElement(ns + "rect", New XAttribute("width", 960), New XAttribute("height", 600+offset), New XAttribute("fill", "white")))
            For i=0 To heading.Count-1
                svg.Add(New XElement(ns+"text",New XAttribute("data-role","chart-heading"),New XAttribute("x",30),New XAttribute("y",28+18*i),New XAttribute("font-size",13),New XAttribute("font-family","monospace"),
                    New XAttribute("textLength",New StringInfo(heading(i)).LengthInTextElements*8),New XAttribute("lengthAdjust","spacingAndGlyphs"),heading(i)))
            Next
            Dim drawing As New XElement(ns+"g",New XAttribute("data-role","plot-body"),New XAttribute("transform","translate(0 " & offset.ToString(CultureInfo.InvariantCulture) & ")"))
            svg.Add(drawing)
            drawing.Add(New XElement(ns + "path", New XAttribute("d", "M 70 60 L 70 430 L 920 430"), New XAttribute("fill", "none"), New XAttribute("stroke", "#444")))
            For i = 0 To _series.Count - 1
                Dim item = _series(i), x = item.Payload.XValues, y = item.Payload.YValues, path As New StringBuilder()
                For j = 0 To x.Length - 1
                    Dim px = 70 + 850 * ((x(j) - XMinimum) / (XMaximum - XMinimum)), py = 430 - 370 * y(j)
                    path.Append(If(j = 0, "M ", " L ")).Append(px.ToString("G17", CultureInfo.InvariantCulture)).Append(" ").Append(py.ToString("G17", CultureInfo.InvariantCulture))
                Next
                Dim color = "#" & (item.Color And &HFF).ToString("X2", CultureInfo.InvariantCulture) & ((item.Color >> 8) And &HFF).ToString("X2", CultureInfo.InvariantCulture) & ((item.Color >> 16) And &HFF).ToString("X2", CultureInfo.InvariantCulture)
                Dim line As New XElement(ns + "path", New XAttribute("d", path.ToString()), New XAttribute("fill", "none"), New XAttribute("stroke", color), New XAttribute("stroke-width", item.Weight.ToString(CultureInfo.InvariantCulture)))
                If item.Dashed Then line.Add(New XAttribute("stroke-dasharray", "6 4"))
                drawing.Add(line)
                drawing.Add(New XElement(ns + "text", New XAttribute("x", 70), New XAttribute("y", 475 + i * 22), New XAttribute("font-size", 13), New XAttribute("fill", "#222222"), item.Name))
            Next
            drawing.Add(New XElement(ns + "text", New XAttribute("x", 470), New XAttribute("y", 455), "Original measurement"), New XElement(ns + "text", New XAttribute("x", 10), New XAttribute("y", 55), "Probability 0..1"))
            Return svg.ToString(SaveOptions.DisableFormatting)
        End Function
    End Class
