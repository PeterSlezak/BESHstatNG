Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common.ChartPreparation.CdfSeries

Partial Public NotInheritable Class PortableOutputCodec
    Private Const KsPlotSchema As String = "beshstat.plot.ks"

    ''' <summary>Transports stored KS inference, calibration and geometry. No evaluator, fit or random-generator state is transported.</summary>
    Public Shared Function WriteKolmogorovSmirnovPlot(plot As KolmogorovSmirnovPlotSpec) As String
        If plot Is Nothing Then Throw New ArgumentNullException(NameOf(plot))
        Dim budget As New Budget(), data As New WireKsPlot With {
            .Available = plot.Available, .Diagnostic = KsText(plot.Diagnostic, budget), .GroupId = KsText(plot.GroupId, budget),
            .GroupLabel = KsText(plot.GroupLabel, budget), .NullMode = KsText(plot.NullMode, budget),
            .CalibrationLabel = KsText(plot.CalibrationLabel, budget), .PValue = KsProbability(plot.PValue),
            .Title = KsText(plot.Title, budget), .XMinimum = DoubleBits(plot.XMinimum), .XMaximum = DoubleBits(plot.XMaximum),
            .Statistic = EncodeKs(plot.Statistic, budget), .Fitted = EncodeFittedKs(plot.FittedResult, plot.Statistic, budget),
            .Series = plot.Series.Select(Function(item) EncodeKsSeries(item, budget)).ToArray()}
        ValidateKsPlot(data, plot.Statistic)
        Return Serialize(New WireKsEnvelope With {.Schema = KsPlotSchema, .Version = 1, .TextEncoding = TextEncoding, .Plot = data})
    End Function

    Public Shared Function ReadKolmogorovSmirnovPlot(json As String) As KolmogorovSmirnovPlotSpec
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim wire = Deserialize(Of WireKsEnvelope)(json, "ks-envelope", AddressOf KsMemberShape)
            ValidateEnvelope(wire.Schema, wire.Version, wire.TextEncoding, KsPlotSchema)
            If wire.Plot Is Nothing OrElse wire.Plot.Series Is Nothing Then Throw Invalid("Null KS plot.")
            Dim budget As New Budget(), data = wire.Plot, statistic = DecodeKs(data.Statistic, budget)
            Dim fitted = DecodeFittedKs(data.Fitted, statistic, budget)
            ValidateKsPlot(data, statistic)
            Dim series As New List(Of KolmogorovSmirnovPlotSeries)()
            For Each item In data.Series
                series.Add(DecodeKsSeries(item, budget))
            Next
            Return New KolmogorovSmirnovPlotSpec(statistic, KsReadText(data.GroupId, budget), KsReadText(data.GroupLabel, budget),
                KsReadText(data.NullMode, budget), KsReadText(data.CalibrationLabel, budget), KsReadProbability(data.PValue),
                KsReadText(data.Title, budget), ReadDouble(data.XMinimum), ReadDouble(data.XMaximum), series, data.Available,
                KsReadText(data.Diagnostic, budget), fitted)
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable KS plot.", ex)
        End Try
    End Function

    Private Shared Function KsText(value As String, budget As Budget) As String
        Return If(value Is Nothing, Nothing, EncodeText(value, budget))
    End Function

    Private Shared Function KsReadText(value As String, budget As Budget) As String
        Return If(value Is Nothing, Nothing, DecodeText(value, budget))
    End Function

    Private Shared Function KsProbability(value As Double?) As String
        Return If(value.HasValue, DoubleBits(value.GetValueOrDefault()), Nothing)
    End Function

    Private Shared Function KsReadProbability(value As String) As Double?
        If value Is Nothing Then Return Nothing
        Return ReadDouble(value)
    End Function

    Private Shared Function EncodeWitness(value As KsWitness, budget As Budget) As WireKsWitness
        If value Is Nothing Then Return Nothing
        budget.AddMetadata(value.Ordinals.Length)
        Return New WireKsWitness With {.X = DoubleBits(value.X), .Empirical = DoubleBits(value.Empirical),
            .Reference = DoubleBits(value.Reference), .Direction = KsText(value.Direction, budget), .Ordinals = value.Ordinals,
            .GlobalMaximum = value.IsGlobalMaximum}
    End Function

    Private Shared Function DecodeWitness(value As WireKsWitness, budget As Budget) As KsWitness
        If value Is Nothing Then Return Nothing
        If value.Ordinals Is Nothing Then Throw Invalid("Null KS witness ordinals.")
        budget.AddMetadata(value.Ordinals.Length)
        Return New KsWitness(ReadDouble(value.X), ReadDouble(value.Empirical), ReadDouble(value.Reference),
            KsReadText(value.Direction, budget), value.Ordinals, value.GlobalMaximum)
    End Function

    Private Shared Function EncodeKs(value As KsResult, budget As Budget) As WireKsResult
        If value Is Nothing Then Return Nothing
        Dim original = value.OriginalValues, sorted = value.SortedValues, cdf = value.CdfValues
        budget.AddValues(CLng(original.Length) + sorted.Length + cdf.Length) : budget.AddMetadata(value.SortedOrdinals.Length)
        Dim data As New WireKsResult With {.Original = EncodeDoubles(original), .Sorted = EncodeDoubles(sorted), .Cdf = EncodeDoubles(cdf),
            .Ordinals = value.SortedOrdinals, .N = value.N, .Alpha = DoubleBits(value.Alpha), .DPlus = DoubleBits(value.DPlus),
            .DMinus = DoubleBits(value.DMinus), .D = DoubleBits(value.D), .Ties = value.HasTies, .PValue = KsProbability(value.PValue),
            .Reject = value.Reject, .StatisticAvailable = value.StatisticAvailable, .CalibrationAvailable = value.CalibrationAvailable,
            .DecisionAvailable = value.DecisionAvailable, .NullIdentity = KsText(value.NullIdentity, budget),
            .NullParameters = KsText(value.NullParameters, budget), .NullProvenance = KsText(value.NullProvenance, budget),
            .Mean = KsProbability(value.Mean), .Sd = KsProbability(value.StandardDeviation), .UniformLower = KsProbability(value.UniformLower),
            .UniformUpper = KsProbability(value.UniformUpper), .Positive = EncodeWitness(value.PositiveWitness, budget),
            .Negative = EncodeWitness(value.NegativeWitness, budget), .CalibrationMethod = KsText(value.CalibrationMethod, budget),
            .Diagnostic = KsText(value.Diagnostic, budget)}
        ValidateKsArrays(data)
        Return data
    End Function

    Private Shared Function DecodeKs(data As WireKsResult, budget As Budget) As KsResult
        If data Is Nothing Then Return Nothing
        ValidateKsArrays(data)
        budget.AddValues(CLng(data.Original.Length) + data.Sorted.Length + data.Cdf.Length) : budget.AddMetadata(data.Ordinals.Length)
        Dim descriptor As New KsNullDescriptor With {.Identity = KsReadText(data.NullIdentity, budget),
            .Parameters = KsReadText(data.NullParameters, budget), .Provenance = KsReadText(data.NullProvenance, budget),
            .Mean = KsReadProbability(data.Mean), .StandardDeviation = KsReadProbability(data.Sd),
            .UniformLower = KsReadProbability(data.UniformLower), .UniformUpper = KsReadProbability(data.UniformUpper)}
        Dim result As New KsResult(DecodeDoubles(data.Original), DecodeDoubles(data.Sorted), data.Ordinals, DecodeDoubles(data.Cdf),
            ReadDouble(data.Alpha), descriptor, DecodeWitness(data.Positive, budget), DecodeWitness(data.Negative, budget),
            ReadDouble(data.DPlus), ReadDouble(data.DMinus), data.Ties, KsReadProbability(data.PValue),
            KsReadText(data.CalibrationMethod, budget), KsReadText(data.Diagnostic, budget))
        'The owning constructor derives only D and availability/decision flags. Compare all stored fields,
        'including their IEEE representations, rather than recalculating a KS statistic or probability.
        If Serialize(data) <> Serialize(EncodeKs(result, New Budget())) Then Throw Invalid("Inconsistent derived KS fields.")
        Return result
    End Function

    Private Shared Sub ValidateKsArrays(data As WireKsResult)
        If data.Original Is Nothing OrElse data.Sorted Is Nothing OrElse data.Cdf Is Nothing OrElse data.Ordinals Is Nothing Then Throw Invalid("Null KS snapshot.")
        If data.N <> data.Original.Length OrElse data.N > MaximumValues Then Throw Invalid("Invalid KS count.")
        If Not data.StatisticAvailable Then
            If data.Positive IsNot Nothing OrElse data.Negative IsNot Nothing OrElse data.Sorted.Length <> 0 OrElse data.Cdf.Length <> 0 OrElse
                data.Ordinals.Length <> 0 OrElse data.PValue IsNot Nothing Then Throw Invalid("Invalid unavailable KS snapshot.")
            Return
        End If
        If data.N < 1 OrElse data.N > KolmogorovSmirnov.MaximumObservations OrElse data.Sorted.Length <> data.N OrElse
            data.Cdf.Length <> data.N OrElse data.Ordinals.Length <> data.N OrElse data.Positive Is Nothing OrElse data.Negative Is Nothing Then Throw Invalid("Invalid available KS shape.")
        Dim alpha = ReadDouble(data.Alpha), plus = ReadDouble(data.DPlus), minus = ReadDouble(data.DMinus)
        If Not NormalFinite(alpha) OrElse alpha <= 0 OrElse alpha >= 1 OrElse Not KsUnit(plus) OrElse Not KsUnit(minus) Then Throw Invalid("Invalid KS probabilities.")
        Dim seen(data.N - 1) As Boolean, prior As Double = Double.NegativeInfinity, priorCdf As Double = 0, ties As Boolean = False
        For i = 0 To data.N - 1
            Dim ordinal = data.Ordinals(i), x = ReadDouble(data.Sorted(i)), f = ReadDouble(data.Cdf(i))
            If ordinal < 1 OrElse ordinal > data.N OrElse seen(ordinal - 1) Then Throw Invalid("Invalid KS ordinal permutation.")
            seen(ordinal - 1) = True
            If data.Sorted(i) <> data.Original(ordinal - 1) OrElse Not NormalFinite(x) OrElse x < prior OrElse Not KsUnit(f) OrElse f < priorCdf Then Throw Invalid("Invalid KS sorted/CDF snapshot.")
            If i > 0 AndAlso x = prior Then
                ties = True
                If ordinal < data.Ordinals(i - 1) Then Throw Invalid("KS ties must retain admitted source order.")
            End If
            prior = x : priorCdf = f
        Next
        If ties <> data.Ties Then Throw Invalid("Inconsistent KS tie flag.")
        ValidateWitness(data.Positive, "+", data, plus >= minus)
        ValidateWitness(data.Negative, "-", data, minus >= plus)
        If data.PValue IsNot Nothing AndAlso Not KsUnit(ReadDouble(data.PValue)) Then Throw Invalid("Invalid KS p value.")
    End Sub

    Private Shared Sub ValidateWitness(witness As WireKsWitness, direction As String, data As WireKsResult, globalMaximum As Boolean)
        If witness.Ordinals Is Nothing OrElse witness.Ordinals.Length = 0 OrElse witness.Ordinals.Length > data.N OrElse
            witness.Direction <> Convert.ToBase64String(System.Text.Encoding.Unicode.GetBytes(direction)) OrElse witness.GlobalMaximum <> globalMaximum Then Throw Invalid("Invalid KS witness.")
        Dim x = ReadDouble(witness.X), empirical = ReadDouble(witness.Empirical), reference = ReadDouble(witness.Reference)
        If Not NormalFinite(x) OrElse Not KsUnit(empirical) OrElse Not KsUnit(reference) Then Throw Invalid("Invalid KS witness coordinates.")
        Dim seen As New HashSet(Of Integer)()
        For Each ordinal In witness.Ordinals
            If ordinal < 1 OrElse ordinal > data.N OrElse Not seen.Add(ordinal) OrElse ReadDouble(data.Original(ordinal - 1)) <> x Then Throw Invalid("Invalid KS tied-witness ordinals.")
        Next
        Dim first = Array.FindIndex(data.Sorted, Function(token) ReadDouble(token) = x)
        If first < 0 Then Throw Invalid("Missing KS witness tie block.")
        Dim last = first
        While last + 1 < data.N AndAlso ReadDouble(data.Sorted(last + 1)) = x
            last += 1
        End While
        If last - first + 1 <> witness.Ordinals.Length OrElse witness.Reference <> data.Cdf(first) Then Throw Invalid("Incomplete KS witness tie block.")
        For i = first To last
            If Not seen.Contains(data.Ordinals(i)) Then Throw Invalid("KS witness does not own its full tie block.")
        Next
        Dim rank = If(direction = "+", last + 1, first) / CDbl(data.N)
        If DoubleBits(rank) <> witness.Empirical OrElse DoubleBits(If(direction = "+", empirical - reference, reference - empirical)) <>
            If(direction = "+", data.DPlus, data.DMinus) Then Throw Invalid("Inconsistent KS witness ranks/separation.")
    End Sub

    Private Shared Function KsUnit(value As Double) As Boolean
        Return NormalFinite(value) AndAlso value >= 0 AndAlso value <= 1
    End Function

    Private Shared Function EncodeFittedKs(value As FittedNormalKsResult, rootStatistic As KsResult, budget As Budget) As WireFittedKs
        If value Is Nothing Then Return Nothing
        Dim mode = If(value.Statistic Is Nothing, "null", If(Object.ReferenceEquals(value.Statistic, rootStatistic), "shared", "separate"))
        Dim fit = value.Fit
        Return New WireFittedKs With {.N = value.N, .StatisticMode = mode, .Statistic = If(mode = "separate", EncodeKs(value.Statistic, budget), Nothing),
            .Fit = If(fit Is Nothing, Nothing, New WireKsFit With {.Origin = DoubleBits(fit.Origin), .Scale = DoubleBits(fit.Scale),
                .ScaledMean = DoubleBits(fit.ScaledMean), .ScaledSd = DoubleBits(fit.ScaledStandardDeviation), .Mean = DoubleBits(fit.Mean), .Sd = DoubleBits(fit.StandardDeviation)}),
            .B = value.B, .Seed = value.Seed.ToString(Invariant), .Version = KsText(value.Version, budget), .Alpha = DoubleBits(value.Alpha),
            .Diagnostic = KsText(value.Diagnostic, budget), .StatisticAvailable = value.StatisticAvailable,
            .CalibrationAvailable = value.CalibrationAvailable, .DecisionAvailable = value.DecisionAvailable,
            .PValue = KsProbability(value.PValue), .Reject = value.Reject, .Exceedances = value.Exceedances,
            .UncertaintyLower = KsProbability(value.UncertaintyLower), .UncertaintyUpper = KsProbability(value.UncertaintyUpper),
            .NearAlpha = value.NearAlpha, .Resolution = DoubleBits(value.Resolution), .CalibrationMethod = KsText(value.CalibrationMethod, budget),
            .UncertaintyMethod = KsText(value.UncertaintyMethod, budget), .NullMode = KsText(value.NullMode, budget)}
    End Function

    Private Shared Function DecodeFittedKs(data As WireFittedKs, rootStatistic As KsResult, budget As Budget) As FittedNormalKsResult
        If data Is Nothing Then Return Nothing
        If data.N < 0 Then Throw Invalid("Invalid fitted KS count.")
        Dim statistic As KsResult = Nothing
        Select Case data.StatisticMode
            Case "shared"
                If rootStatistic Is Nothing OrElse data.Statistic IsNot Nothing Then Throw Invalid("Invalid shared KS reference.")
                statistic = rootStatistic
            Case "separate"
                If data.Statistic Is Nothing Then Throw Invalid("Missing separate KS reference.")
                statistic = DecodeKs(data.Statistic, budget)
            Case "null"
                If data.Statistic IsNot Nothing Then Throw Invalid("Invalid null KS reference.")
            Case Else : Throw Invalid("Unknown KS reference mode.")
        End Select
        If statistic IsNot Nothing AndAlso statistic.N <> data.N Then Throw Invalid("Inconsistent fitted KS sample count.")
        If statistic IsNot Nothing AndAlso DoubleBits(statistic.Alpha) <> data.Alpha Then Throw Invalid("Fitted KS alpha must match its own stored statistic.")
        Dim seed As UInteger
        If data.Seed Is Nothing OrElse Not UInteger.TryParse(data.Seed, Globalization.NumberStyles.None, Invariant, seed) OrElse seed.ToString(Invariant) <> data.Seed Then Throw Invalid("Invalid KS seed.")
        Dim options As New FittedNormalKsOptions(data.B, seed), fit As FittedNormalParameters = Nothing
        If data.Fit IsNot Nothing Then
            fit = New FittedNormalParameters(ReadDouble(data.Fit.Origin), ReadDouble(data.Fit.Scale), ReadDouble(data.Fit.ScaledMean), ReadDouble(data.Fit.ScaledSd))
            If Not NormalFinite(fit.Origin) OrElse Not NormalFinite(fit.Scale) OrElse fit.Scale <= 0 OrElse Not NormalFinite(fit.ScaledMean) OrElse
                Not NormalFinite(fit.ScaledStandardDeviation) OrElse fit.ScaledStandardDeviation <= 0 OrElse Not NormalFinite(fit.Mean) OrElse Not NormalFinite(fit.StandardDeviation) OrElse fit.StandardDeviation <= 0 OrElse
                DoubleBits(fit.Mean) <> data.Fit.Mean OrElse DoubleBits(fit.StandardDeviation) <> data.Fit.Sd Then Throw Invalid("Inconsistent compensated normal fit.")
        End If
        Dim summary As FittedNormalKsSummary = Nothing
        If data.CalibrationAvailable Then
            Dim alpha = ReadDouble(data.Alpha)
            If data.N < 5 OrElse data.N > 10000 OrElse Not NormalFinite(alpha) OrElse alpha <= 0 OrElse alpha >= 1 OrElse
                statistic Is Nothing OrElse Not statistic.StatisticAvailable OrElse fit Is Nothing OrElse Not data.Exceedances.HasValue OrElse
                data.Exceedances.Value < 0 OrElse data.Exceedances.Value > data.B OrElse data.PValue Is Nothing OrElse data.UncertaintyLower Is Nothing OrElse data.UncertaintyUpper Is Nothing Then Throw Invalid("Incomplete fitted calibration.")
            Dim p = ReadDouble(data.PValue), lower = ReadDouble(data.UncertaintyLower), upper = ReadDouble(data.UncertaintyUpper)
            If Not KsUnit(p) OrElse Not KsUnit(lower) OrElse Not KsUnit(upper) OrElse lower > upper Then Throw Invalid("Invalid stored Monte Carlo probabilities.")
            summary = New FittedNormalKsSummary(data.Exceedances.Value, p, lower, upper)
        End If
        Dim result As New FittedNormalKsResult(data.N, statistic, fit, options, ReadDouble(data.Alpha), KsReadText(data.Diagnostic, budget), summary)
        If Serialize(data) <> Serialize(EncodeFittedKs(result, rootStatistic, New Budget())) Then Throw Invalid("Inconsistent fitted KS derived fields.")
        Return result
    End Function

    Private Shared Function EncodeKsSeries(value As KolmogorovSmirnovPlotSeries, budget As Budget) As WireKsSeries
        If value Is Nothing OrElse value.Payload Is Nothing Then Throw Invalid("Null KS series.")
        Dim payload = value.Payload, x = payload.XValues, y = payload.YValues, amounts = payload.Amounts, labels = payload.Labels
        budget.AddValues(CLng(x.Length) + amounts.Length) : budget.AddMetadata(labels.Length) : budget.AddMetadata(payload.SourceOrdinals.Length)
        Return New WireKsSeries With {.Name = KsText(value.Name, budget), .Kind = CInt(value.Kind), .Color = value.Color, .Dashed = value.Dashed,
            .Weight = BitConverter.ToInt32(BitConverter.GetBytes(value.Weight), 0).ToString("X8", Invariant), .X = EncodeDoubles(x), .Y = EncodeDoubles(y),
            .Amounts = EncodeDoubles(amounts), .Labels = labels.Select(Function(label) New WireKsText With {.Value = KsText(label, budget)}).ToArray(),
            .SourceOrdinals = payload.SourceOrdinals, .Visible = payload.Visible}
    End Function

    Private Shared Function DecodeKsSeries(data As WireKsSeries, budget As Budget) As KolmogorovSmirnovPlotSeries
        If data Is Nothing OrElse data.X Is Nothing OrElse data.Y Is Nothing OrElse data.Amounts Is Nothing OrElse data.Labels Is Nothing OrElse data.SourceOrdinals Is Nothing Then Throw Invalid("Null KS series arrays.")
        budget.AddValues(CLng(data.X.Length) + data.Amounts.Length) : budget.AddMetadata(data.Labels.Length) : budget.AddMetadata(data.SourceOrdinals.Length)
        ValidateHex(data.Weight, 8)
        Dim weight = BitConverter.ToSingle(BitConverter.GetBytes(Integer.Parse(data.Weight, Globalization.NumberStyles.AllowHexSpecifier, Invariant)), 0)
        Return New KolmogorovSmirnovPlotSeries(KsReadText(data.Name, budget), New SeriesPayload(DecodeDoubles(data.X), DecodeDoubles(data.Y),
            DecodeDoubles(data.Amounts), data.Labels.Select(Function(label) DecodeKsLabel(label, budget)).ToArray(), data.SourceOrdinals, data.Visible),
            data.Color, data.Dashed, weight, CType(data.Kind, KolmogorovSmirnovPlotSeriesKind))
    End Function

    Private Shared Function DecodeKsLabel(data As WireKsText, budget As Budget) As String
        If data Is Nothing Then Throw Invalid("Null KS label wrapper.")
        Return KsReadText(data.Value, budget)
    End Function

    Private Shared Sub ValidateKsPlot(data As WireKsPlot, statistic As KsResult)
        If data.Series Is Nothing OrElse data.Series.Length > 4 Then Throw Invalid("Invalid KS series count.")
        If Not data.Available Then
            If data.Series.Length <> 0 Then Throw Invalid("Unavailable KS plot contains geometry.")
            Return
        End If
        Dim xmin = ReadDouble(data.XMinimum), xmax = ReadDouble(data.XMaximum)
        If statistic Is Nothing OrElse Not statistic.StatisticAvailable OrElse Not NormalFinite(xmin) OrElse Not NormalFinite(xmax) OrElse xmin >= xmax OrElse data.Series.Length <> 4 Then Throw Invalid("Invalid available KS plot.")
        Dim storedProbability = If(data.Fitted Is Nothing, data.Statistic.PValue, data.Fitted.PValue)
        If storedProbability <> data.PValue OrElse (data.Fitted IsNot Nothing AndAlso data.Fitted.StatisticMode <> "shared") Then Throw Invalid("Available KS chart inference metadata must match its stored result.")
        Dim count As Long = 0
        For i = 0 To data.Series.Length - 1
            Dim item = data.Series(i)
            If item Is Nothing OrElse item.Kind <> i OrElse item.X Is Nothing OrElse item.Y Is Nothing OrElse item.Amounts Is Nothing OrElse item.Labels Is Nothing OrElse item.SourceOrdinals Is Nothing OrElse
                item.X.Length = 0 OrElse item.X.Length <> item.Y.Length OrElse (item.Amounts.Length <> 0 AndAlso item.Amounts.Length <> item.X.Length) OrElse
                (item.Labels.Length <> 0 AndAlso item.Labels.Length <> item.X.Length) OrElse (item.SourceOrdinals.Length <> 0 AndAlso item.SourceOrdinals.Length <> item.X.Length) OrElse item.Color < 0 OrElse item.Color > &HFFFFFF Then Throw Invalid("Invalid KS series shape/style.")
            ValidateHex(item.Weight, 8)
            Dim weight = BitConverter.ToSingle(BitConverter.GetBytes(Integer.Parse(item.Weight, Globalization.NumberStyles.AllowHexSpecifier, Invariant)), 0)
            If Single.IsNaN(weight) OrElse Single.IsInfinity(weight) OrElse weight <= 0 Then Throw Invalid("Invalid KS series weight.")
            count += item.X.Length
            If count > KolmogorovSmirnovPlotSpec.MaximumPoints Then Throw Invalid("KS chart point budget exceeded.")
            Dim prior = Double.NegativeInfinity
            For j = 0 To item.X.Length - 1
                Dim x = ReadDouble(item.X(j)), y = ReadDouble(item.Y(j))
                If Not NormalFinite(x) OrElse x < xmin OrElse x > xmax OrElse x < prior OrElse Not KsUnit(y) Then Throw Invalid("Invalid KS chart coordinates.")
                prior = x
            Next
        Next
    End Sub

    Private Shared Function KsMemberShape(owner As String, name As String) As String
        Select Case owner
            Case "ks-envelope"
                Select Case name
                    Case "schema", "textEncoding" : Return "string"
                    Case "version" : Return "number"
                    Case "plot" : Return "object:ks-plot"
                End Select
            Case "ks-plot"
                Select Case name
                    Case "available" : Return "boolean"
                    Case "diagnostic", "groupId", "groupLabel", "nullMode", "calibrationLabel", "pValue", "title" : Return "string?"
                    Case "xmin", "xmax" : Return "string"
                    Case "statistic" : Return "object:ks-result?"
                    Case "fitted" : Return "object:ks-fitted?"
                    Case "series" : Return "array:ks-series"
                End Select
            Case "ks-result"
                Select Case name
                    Case "original", "sorted", "cdf" : Return "array:string"
                    Case "ordinals" : Return "array:number"
                    Case "n" : Return "number"
                    Case "alpha", "dplus", "dminus", "d" : Return "string"
                    Case "ties", "statisticAvailable", "calibrationAvailable", "decisionAvailable" : Return "boolean"
                    Case "reject" : Return "boolean?"
                    Case "pValue", "nullIdentity", "nullParameters", "nullProvenance", "mean", "sd", "uniformLower", "uniformUpper", "calibrationMethod", "diagnostic" : Return "string?"
                    Case "positive", "negative" : Return "object:ks-witness?"
                End Select
            Case "ks-witness"
                Select Case name
                    Case "x", "empirical", "reference" : Return "string"
                    Case "direction" : Return "string?"
                    Case "ordinals" : Return "array:number"
                    Case "global" : Return "boolean"
                End Select
            Case "ks-fitted"
                Select Case name
                    Case "n", "b" : Return "number"
                    Case "exceedances" : Return "number?"
                    Case "statisticMode", "seed", "version", "alpha", "resolution", "calibrationMethod", "uncertaintyMethod", "nullMode" : Return "string"
                    Case "diagnostic", "pValue", "uncertaintyLower", "uncertaintyUpper" : Return "string?"
                    Case "statisticAvailable", "calibrationAvailable", "decisionAvailable", "nearAlpha" : Return "boolean"
                    Case "reject" : Return "boolean?"
                    Case "statistic" : Return "object:ks-result?"
                    Case "fit" : Return "object:ks-fit?"
                End Select
            Case "ks-fit"
                If {"origin", "scale", "scaledMean", "scaledSD", "mean", "sd"}.Contains(name) Then Return "string"
            Case "ks-text"
                If name = "value" Then Return "string?"
            Case "ks-series"
                Select Case name
                    Case "name" : Return "string?"
                    Case "kind", "color" : Return "number"
                    Case "dashed", "visible" : Return "boolean"
                    Case "weight" : Return "string"
                    Case "x", "y", "amounts" : Return "array:string"
                    Case "labels" : Return "array:ks-text"
                    Case "sourceOrdinals" : Return "array:number"
                End Select
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="ks-text", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireKsText
        <DataMember(Name:="value", Order:=0, IsRequired:=True)> Public Property Value As String
    End Class

    <DataContract(Name:="ks-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireKsEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="plot", Order:=3, IsRequired:=True)> Public Property Plot As WireKsPlot
    End Class

    <DataContract(Name:="ks-plot", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireKsPlot
        <DataMember(Name:="available", Order:=0, IsRequired:=True)> Public Property Available As Boolean
        <DataMember(Name:="diagnostic", Order:=1, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="groupId", Order:=2, IsRequired:=True)> Public Property GroupId As String
        <DataMember(Name:="groupLabel", Order:=3, IsRequired:=True)> Public Property GroupLabel As String
        <DataMember(Name:="nullMode", Order:=4, IsRequired:=True)> Public Property NullMode As String
        <DataMember(Name:="calibrationLabel", Order:=5, IsRequired:=True)> Public Property CalibrationLabel As String
        <DataMember(Name:="pValue", Order:=6, IsRequired:=True)> Public Property PValue As String
        <DataMember(Name:="title", Order:=7, IsRequired:=True)> Public Property Title As String
        <DataMember(Name:="xmin", Order:=8, IsRequired:=True)> Public Property XMinimum As String
        <DataMember(Name:="xmax", Order:=9, IsRequired:=True)> Public Property XMaximum As String
        <DataMember(Name:="statistic", Order:=10, IsRequired:=True)> Public Property Statistic As WireKsResult
        <DataMember(Name:="fitted", Order:=11, IsRequired:=True)> Public Property Fitted As WireFittedKs
        <DataMember(Name:="series", Order:=12, IsRequired:=True)> Public Property Series As WireKsSeries()
    End Class

    <DataContract(Name:="ks-result", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireKsResult
        <DataMember(Name:="original", Order:=0, IsRequired:=True)> Public Property Original As String()
        <DataMember(Name:="sorted", Order:=1, IsRequired:=True)> Public Property Sorted As String()
        <DataMember(Name:="cdf", Order:=2, IsRequired:=True)> Public Property Cdf As String()
        <DataMember(Name:="ordinals", Order:=3, IsRequired:=True)> Public Property Ordinals As Integer()
        <DataMember(Name:="n", Order:=4, IsRequired:=True)> Public Property N As Integer
        <DataMember(Name:="alpha", Order:=5, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="dplus", Order:=6, IsRequired:=True)> Public Property DPlus As String
        <DataMember(Name:="dminus", Order:=7, IsRequired:=True)> Public Property DMinus As String
        <DataMember(Name:="d", Order:=8, IsRequired:=True)> Public Property D As String
        <DataMember(Name:="ties", Order:=9, IsRequired:=True)> Public Property Ties As Boolean
        <DataMember(Name:="pValue", Order:=10, IsRequired:=True)> Public Property PValue As String
        <DataMember(Name:="reject", Order:=11, IsRequired:=True)> Public Property Reject As Boolean?
        <DataMember(Name:="statisticAvailable", Order:=12, IsRequired:=True)> Public Property StatisticAvailable As Boolean
        <DataMember(Name:="calibrationAvailable", Order:=13, IsRequired:=True)> Public Property CalibrationAvailable As Boolean
        <DataMember(Name:="decisionAvailable", Order:=14, IsRequired:=True)> Public Property DecisionAvailable As Boolean
        <DataMember(Name:="nullIdentity", Order:=15, IsRequired:=True)> Public Property NullIdentity As String
        <DataMember(Name:="nullParameters", Order:=16, IsRequired:=True)> Public Property NullParameters As String
        <DataMember(Name:="nullProvenance", Order:=17, IsRequired:=True)> Public Property NullProvenance As String
        <DataMember(Name:="mean", Order:=18, IsRequired:=True)> Public Property Mean As String
        <DataMember(Name:="sd", Order:=19, IsRequired:=True)> Public Property Sd As String
        <DataMember(Name:="uniformLower", Order:=20, IsRequired:=True)> Public Property UniformLower As String
        <DataMember(Name:="uniformUpper", Order:=21, IsRequired:=True)> Public Property UniformUpper As String
        <DataMember(Name:="positive", Order:=22, IsRequired:=True)> Public Property Positive As WireKsWitness
        <DataMember(Name:="negative", Order:=23, IsRequired:=True)> Public Property Negative As WireKsWitness
        <DataMember(Name:="calibrationMethod", Order:=24, IsRequired:=True)> Public Property CalibrationMethod As String
        <DataMember(Name:="diagnostic", Order:=25, IsRequired:=True)> Public Property Diagnostic As String
    End Class

    <DataContract(Name:="ks-witness", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireKsWitness
        <DataMember(Name:="x", Order:=0, IsRequired:=True)> Public Property X As String
        <DataMember(Name:="empirical", Order:=1, IsRequired:=True)> Public Property Empirical As String
        <DataMember(Name:="reference", Order:=2, IsRequired:=True)> Public Property Reference As String
        <DataMember(Name:="direction", Order:=3, IsRequired:=True)> Public Property Direction As String
        <DataMember(Name:="ordinals", Order:=4, IsRequired:=True)> Public Property Ordinals As Integer()
        <DataMember(Name:="global", Order:=5, IsRequired:=True)> Public Property GlobalMaximum As Boolean
    End Class

    <DataContract(Name:="ks-fitted", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireFittedKs
        <DataMember(Name:="n", Order:=0, IsRequired:=True)> Public Property N As Integer
        <DataMember(Name:="statisticMode", Order:=1, IsRequired:=True)> Public Property StatisticMode As String
        <DataMember(Name:="statistic", Order:=2, IsRequired:=True)> Public Property Statistic As WireKsResult
        <DataMember(Name:="fit", Order:=3, IsRequired:=True)> Public Property Fit As WireKsFit
        <DataMember(Name:="b", Order:=4, IsRequired:=True)> Public Property B As Integer
        <DataMember(Name:="seed", Order:=5, IsRequired:=True)> Public Property Seed As String
        <DataMember(Name:="version", Order:=6, IsRequired:=True)> Public Property Version As String
        <DataMember(Name:="alpha", Order:=7, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="diagnostic", Order:=8, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="statisticAvailable", Order:=9, IsRequired:=True)> Public Property StatisticAvailable As Boolean
        <DataMember(Name:="calibrationAvailable", Order:=10, IsRequired:=True)> Public Property CalibrationAvailable As Boolean
        <DataMember(Name:="decisionAvailable", Order:=11, IsRequired:=True)> Public Property DecisionAvailable As Boolean
        <DataMember(Name:="pValue", Order:=12, IsRequired:=True)> Public Property PValue As String
        <DataMember(Name:="reject", Order:=13, IsRequired:=True)> Public Property Reject As Boolean?
        <DataMember(Name:="exceedances", Order:=14, IsRequired:=True)> Public Property Exceedances As Integer?
        <DataMember(Name:="uncertaintyLower", Order:=15, IsRequired:=True)> Public Property UncertaintyLower As String
        <DataMember(Name:="uncertaintyUpper", Order:=16, IsRequired:=True)> Public Property UncertaintyUpper As String
        <DataMember(Name:="nearAlpha", Order:=17, IsRequired:=True)> Public Property NearAlpha As Boolean
        <DataMember(Name:="resolution", Order:=18, IsRequired:=True)> Public Property Resolution As String
        <DataMember(Name:="calibrationMethod", Order:=19, IsRequired:=True)> Public Property CalibrationMethod As String
        <DataMember(Name:="uncertaintyMethod", Order:=20, IsRequired:=True)> Public Property UncertaintyMethod As String
        <DataMember(Name:="nullMode", Order:=21, IsRequired:=True)> Public Property NullMode As String
    End Class

    <DataContract(Name:="ks-fit", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireKsFit
        <DataMember(Name:="origin", Order:=0, IsRequired:=True)> Public Property Origin As String
        <DataMember(Name:="scale", Order:=1, IsRequired:=True)> Public Property Scale As String
        <DataMember(Name:="scaledMean", Order:=2, IsRequired:=True)> Public Property ScaledMean As String
        <DataMember(Name:="scaledSD", Order:=3, IsRequired:=True)> Public Property ScaledSd As String
        <DataMember(Name:="mean", Order:=4, IsRequired:=True)> Public Property Mean As String
        <DataMember(Name:="sd", Order:=5, IsRequired:=True)> Public Property Sd As String
    End Class

    <DataContract(Name:="ks-series", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireKsSeries
        <DataMember(Name:="name", Order:=0, IsRequired:=True)> Public Property Name As String
        <DataMember(Name:="kind", Order:=1, IsRequired:=True)> Public Property Kind As Integer
        <DataMember(Name:="color", Order:=2, IsRequired:=True)> Public Property Color As Integer
        <DataMember(Name:="dashed", Order:=3, IsRequired:=True)> Public Property Dashed As Boolean
        <DataMember(Name:="weight", Order:=4, IsRequired:=True)> Public Property Weight As String
        <DataMember(Name:="x", Order:=5, IsRequired:=True)> Public Property X As String()
        <DataMember(Name:="y", Order:=6, IsRequired:=True)> Public Property Y As String()
        <DataMember(Name:="amounts", Order:=7, IsRequired:=True)> Public Property Amounts As String()
        <DataMember(Name:="labels", Order:=8, IsRequired:=True)> Public Property Labels As WireKsText()
        <DataMember(Name:="sourceOrdinals", Order:=9, IsRequired:=True)> Public Property SourceOrdinals As Integer()
        <DataMember(Name:="visible", Order:=10, IsRequired:=True)> Public Property Visible As Boolean
    End Class

End Class
