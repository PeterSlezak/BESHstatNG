Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common.ChartPreparation
Imports BESHStatNG.Excel.Common.ChartPreparation.CdfSeries

''' <summary>Bind stored distribution geometry without reranking observations or evaluating fitted curves.</summary>
Friend NotInheritable Class DistributionCurveProjection
    Private Sub New()
    End Sub

    Friend Shared Function Cdf(id As String, results As CumulativeDistributionPlotResult(), labels As String(),
                              groupOrdinals As Integer(), options As DistributionCurveOptions,
                              cancellation As CancellationToken) As ChartDescription
        Dim settings As New CdfChartSettings
        Dim axes = CdfChartPreparation.ResolveAxisContext(results, settings)
        Dim colors = CdfColors(options.Palette)
        Dim series As New List(Of ChartSeries), legend As New List(Of ChartLabel)
        Dim formatter As CdfPercentileLabelFormatter = Nothing
        If options.ShowPercentileLines AndAlso options.ShowPercentileLabels Then
            Dim labelValues As New List(Of CumulativeDistributionPercentile)
            Dim labelPointCount As Long = 0
            For Each result In results
                cancellation.ThrowIfCancellationRequested()
                Dim entries = result.Percentiles
                CountPoints(labelPointCount, entries.Length * 3, id)
                labelValues.AddRange(entries)
            Next
            formatter = New CdfPercentileLabelFormatter(labelValues)
        End If
        Dim count As Long = 0
        For g = 0 To results.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim result = results(g), label = labels(g)
            Dim group = "group-" & DistributionCurveApplication.IndexKey(groupOrdinals(g))
            Dim color = ToRgb(colors(If(options.SeparateCharts, 0, g Mod colors.Length)))
            Dim ex = result.EmpiricalX, ey = result.EmpiricalY, fx = result.FittedX, fy = result.FittedY
            Dim legends = SpecialtyLegendPolicy.CdfLegendChoice(options.ShowLegend, options.AllCurvesInLegend, ex.Length > 0, fx.Length > 0)
            If ex.Length > 0 Then
                If options.ExtendEmpirical Then
                    Dim extended As New CumulativeStepSeriesData(ex, ey, axes.XMinimum, axes.XMaximum)
                    ex = extended.XValues : ey = extended.YValues
                End If
                CountPoints(count, ex.Length, id)
                Dim key = group & "-ecdf"
                Dim seriesName = If(options.AllCurvesInLegend, label & " – ECDF", label)
                series.Add(Line(key, seriesName, ChartSeriesRole.Observation, ex, ey, cancellation, group, label, color, emphasis:=True))
                If legends.KeepEmpirical Then legend.Add(New ChartLabel(key, seriesName))
            End If
            If fx.Length > 0 Then
                CountPoints(count, fx.Length, id)
                Dim key = group & "-fit"
                Dim seriesName = If(options.AllCurvesInLegend, label & " – " & CdfChartPreparation.DistributionShortName(options.Distribution) & " fit", label)
                series.Add(Line(key, seriesName, ChartSeriesRole.Fit, fx, fy, cancellation, group, label, color, dashed:=True))
                If legends.KeepFitted Then legend.Add(New ChartLabel(key, seriesName))
            End If
            Dim percentiles = result.Percentiles
            For p = 0 To percentiles.Length - 1
                Dim percentile = percentiles(p)
                Dim lineData = CdfSeriesPreparation.PercentileReference(percentile.XValue, percentile.YValue, axes.XMinimum, axes.YMinimum)
                If lineData Is Nothing Then Continue For
                CountPoints(count, 3, id)
                Dim pointLabel As String = Nothing
                If formatter IsNot Nothing Then
                    pointLabel = formatter.InvariantLabel(percentile)
                    If results.Length > 1 Then pointLabel = label & ": " & pointLabel
                End If
                series.Add(Line(group & "-percentile-" & DistributionCurveApplication.IndexKey(p), "Percentile reference",
                    ChartSeriesRole.Reference, lineData.XValues, lineData.YValues, cancellation, group, label, color,
                    dashed:=True, middleLabel:=pointLabel))
            Next
        Next
        Const reference As String = "cdf-curve"
        Dim title = CdfChartPreparation.ResolveChartTitle(results, settings, True)
        If options.SeparateCharts Then title &= " – " & labels(0)
        If Not series.Any(Function(item) item.Role = ChartSeriesRole.Observation OrElse item.Role = ChartSeriesRole.Fit) Then Return Unavailable(id, reference, title, "The selected distribution has no drawable fit.")
        Return New ChartDescription(id, id, reference, title, title, "Cumulative distribution",
            "The empirical staircase is solid. A fitted distribution uses a dashed curve. Optional percentile references connect their prepared value and probability.",
            ChartKind.XY, ChartAvailability.Available,
            New ChartAxis(ChartScale.Linear, "Value", minimum:=axes.XMinimum, maximum:=axes.XMaximum, majorUnit:=axes.XMajorUnit),
            New ChartAxis(ChartScale.Linear, axes.YAxisTitle, minimum:=axes.YMinimum, maximum:=axes.YMaximum, majorUnit:=axes.YMajorUnit),
            series, showLegend:=options.ShowLegend, legend:=If(options.ShowLegend, legend, Nothing))
    End Function

    Friend Shared Function Roc(id As String, prepared As RocPlotSeriesData, positiveIndex As Integer,
                               positive As String, positiveSource As String, negative As String, negativeSource As String,
                               lowerScores As Boolean, cancellation As CancellationToken) As ChartDescription
        Const title As String = "ROC curve (diagonal = chance)"
        Const reference As String = "roc-curve"
        Dim count As Long = 0
        CountPoints(count, prepared.PointCount + 2, id)
        Dim series = {
            Line("roc", "ROC curve", ChartSeriesRole.Observation, prepared.X, prepared.Y, cancellation,
                 If(lowerScores, "lower-positive-", "higher-positive-") & DistributionCurveApplication.IndexKey(positiveIndex),
                 positive, &H646464, emphasis:=True, marker:=ChartMarker.Point),
            Line("chance", "Chance diagonal", ChartSeriesRole.Reference, prepared.ReferenceX, prepared.ReferenceY, cancellation,
                 color:=0, emphasis:=True)}
        Dim xAxis As New ChartAxis(ChartScale.Linear, "1 - Specificity", minimum:=prepared.AxisMinimum,
                                   maximum:=prepared.AxisMaximum, majorUnit:=prepared.AxisMajorUnit)
        Dim yAxis As New ChartAxis(ChartScale.Linear, "Sensitivity", minimum:=prepared.AxisMinimum,
                                   maximum:=prepared.AxisMaximum, majorUnit:=prepared.AxisMajorUnit)
        Dim classification = {
            New ChartLabel("roc-positive-class", positive),
            New ChartLabel("roc-positive-source", positiveSource),
            New ChartLabel("roc-negative-class", negative),
            New ChartLabel("roc-negative-source", negativeSource)}
        Dim description = "Positive class: " & positive & " (" & positiveSource & "). Negative class: " & negative &
            " (" & negativeSource & "). Decision at cutoff c: " & DistributionCurveApplication.RocScoreRule(lowerScores) &
            ". The straight diagonal represents chance."
        Return New ChartDescription(id, id, reference, title, title, "Receiver operating characteristic",
            description,
            ChartKind.XY, ChartAvailability.Available, xAxis, yAxis, series, showLegend:=True,
            legend:=series.Select(Function(item) New ChartLabel(item.Id, item.Name)),
            annotations:=classification,
            dependencies:={New ChartTableDependency(OutputDocument.DistributionRocSummaryTableId, 1, 1, 7, 2)})
    End Function

    Friend Shared Function Normal(id As String, groupLabel As String, groupId As String, prepared As NormalPlotSeriesData,
                                  sources As IEnumerable(Of UnivariateObservationSource), detrended As Boolean,
                                  reason As String, cancellation As CancellationToken) As ChartDescription
        Dim reference = If(detrended, "detrended-normal-qq", "normal-qq")
        Dim heading = If(detrended, "Detrended Normal Q-Q Plot", "Normal Q-Q Plot")
        Dim caption = heading & " – " & groupLabel
        If prepared Is Nothing Then
            Return Unavailable(id, reference, caption, reason,
                               If(reason.Contains("capacity"), ChartAvailability.TransportUnavailable, ChartAvailability.ScientificUnavailable))
        End If
        Dim x = prepared.X, y = prepared.Y, order = prepared.SortedToSource
        Dim refX = prepared.ReferenceX, refY = prepared.ReferenceY
        If detrended Then
            Dim spec = DetrendedNormalPlotSpec.Build(DetrendedNormalPlot.Build(prepared))
            If Not spec.Available Then Return Unavailable(id, reference, caption, spec.Diagnostic)
            x = spec.X : y = spec.Delta : order = spec.SourceOrdinals : refX = spec.ZeroLineX : refY = spec.ZeroLineY
        End If
        Dim lookup = sources.ToDictionary(Function(s) s.ObservationIndex)
        Dim points(x.Length - 1) As ChartPoint
        For i = 0 To x.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim source As UnivariateObservationSource = Nothing
            lookup.TryGetValue(order(i), source)
            Dim key = "observed-" & DistributionCurveApplication.IndexKey(order(i))
            If source IsNot Nothing AndAlso source.WorksheetColumn > 0 AndAlso source.WorksheetRow > 0 Then
                key &= " " & SpreadsheetRangeAddress.ColumnLetters(source.WorksheetColumn) & DistributionCurveApplication.IndexKey(source.WorksheetRow)
            End If
            points(i) = New ChartPoint(x(i), y(i),
                sourceRow:=If(source IsNot Nothing AndAlso source.WorksheetRow > 0, CType(source.WorksheetRow, Integer?), Nothing),
                observationKey:=key)
        Next
        Dim refName = If(detrended, "Zero reference", "Descriptive reference: " & prepared.LineMethod)
        Dim series = {
            New ChartSeries("observations", groupLabel, ChartSeriesRole.Observation, ChartConnection.Disconnected,
                ChartMarker.Point, points, groupId, groupLabel, color:=&H646464, cancellation:=cancellation),
            Line("reference-" & prepared.ScoreMethod & "-" & prepared.LineMethod, refName,
                 ChartSeriesRole.Reference, refX, refY, cancellation, color:=&HFF0000, emphasis:=True)}
        Dim scoreInfo = prepared.ScoreMethod & " scores / " & prepared.LineMethod & " reference"
        Dim description = If(detrended,
            "Observed values against the signed normal-score deviation. Zero is a descriptive reference.",
            "Observed values against normal expected scores with a descriptive reference line.")
        Dim yTitle = If(detrended, "Deviation from normal (signed delta, normal-score units)", "Normal expected scores")
        Return New ChartDescription(id, id, reference, caption & " – " & scoreInfo, caption, heading, description,
            ChartKind.XY, ChartAvailability.Available, New ChartAxis(ChartScale.Linear, "Observed: " & groupLabel),
            New ChartAxis(ChartScale.Linear, yTitle), series)
    End Function

    Friend Shared Function KolmogorovSmirnov(artifact As OutputPlotArtifact, data As OutputPlotData,
                                             dependencies As IEnumerable(Of ChartTableDependency),
                                             warnings As IEnumerable(Of ChartLabel),
                                             cancellation As CancellationToken) As ChartDescription
        Try
            Dim spec = PortableOutputCodec.ReadKolmogorovSmirnovPlot(data.Payload)
            If spec Is Nothing OrElse Not spec.Available Then
                Return Unavailable(artifact.Id, artifact.ReferenceKey, artifact.Caption, If(spec?.Diagnostic, data.Diagnostic),
                                   warnings:=warnings, dependencies:=dependencies)
            End If
            Dim series As New List(Of ChartSeries)
            For Each stored In spec.Series
                cancellation.ThrowIfCancellationRequested()
                Dim id As String
                Dim role As ChartSeriesRole
                Select Case stored.Kind
                    Case KolmogorovSmirnovPlotSeriesKind.Empirical : id = "ecdf" : role = ChartSeriesRole.Observation
                    Case KolmogorovSmirnovPlotSeriesKind.Reference : id = If(spec.FittedResult IsNot Nothing, "fitted", "fixed") : role = ChartSeriesRole.Reference
                    Case KolmogorovSmirnovPlotSeriesKind.DPlus : id = "d-plus" : role = ChartSeriesRole.Reference
                    Case KolmogorovSmirnovPlotSeriesKind.DMinus : id = "d-minus" : role = ChartSeriesRole.Reference
                    Case Else : Throw New ArgumentException("Unrecognized KS geometry.")
                End Select
                series.Add(Line(id, stored.Name, role, stored.Payload.XValues, stored.Payload.YValues, cancellation,
                    If(id = "ecdf", spec.GroupId, Nothing), If(id = "ecdf", spec.GroupLabel, Nothing),
                    ToRgb(stored.Color), stored.Dashed, emphasis:=stored.Weight >= 1.5))
            Next
            Dim qualification As New List(Of ChartLabel)(If(warnings, Enumerable.Empty(Of ChartLabel)()))
            If spec.Statistic.HasTies Then
                qualification.Add(New ChartLabel("ks.ties", "Continuous-reference calibration is approximate with ties."))
            End If
            If spec.FittedResult IsNot Nothing AndAlso spec.FittedResult.NearAlpha Then
                qualification.Add(New ChartLabel("ks.uncertain", "The Monte Carlo uncertainty interval includes alpha."))
            End If
            Dim alpha = If(spec.FittedResult Is Nothing, spec.Statistic.Alpha, spec.FittedResult.Alpha)
            Dim info = "N=" & spec.Statistic.N.ToString(CultureInfo.InvariantCulture) & "; D=" &
                spec.Statistic.D.ToString("G8", CultureInfo.InvariantCulture) & "; α=" & alpha.ToString("G6", CultureInfo.InvariantCulture)
            If spec.PValue.HasValue Then info &= "; p=" & spec.PValue.Value.ToString("G8", CultureInfo.InvariantCulture)
            Dim caption = "KS ECDF – " & spec.GroupLabel
            Return New ChartDescription("chart." & artifact.Id, artifact.Id, artifact.ReferenceKey, caption & " (" & info & ")",
                caption, artifact.Purpose, spec.AccessibleDescription(), ChartKind.XY, ChartAvailability.Available,
                New ChartAxis(ChartScale.Linear, "Original measurement", minimum:=spec.XMinimum, maximum:=spec.XMaximum),
                New ChartAxis(ChartScale.Linear, "Probability", minimum:=0, maximum:=1, majorUnit:=0.2R),
                series, showLegend:=True, legend:=series.Select(Function(item) New ChartLabel(item.Id, item.Name)),
                warnings:=qualification, dependencies:=dependencies)
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is FormatException
            Return Unavailable(artifact.Id, artifact.ReferenceKey, artifact.Caption, "Stored KS chart geometry is invalid.",
                               ChartAvailability.InvalidData, warnings, dependencies)
        End Try
    End Function

    Friend Shared Function Unavailable(id As String, reference As String, title As String, reason As String,
                                       Optional availability As ChartAvailability = ChartAvailability.ScientificUnavailable,
                                       Optional warnings As IEnumerable(Of ChartLabel) = Nothing,
                                       Optional dependencies As IEnumerable(Of ChartTableDependency) = Nothing) As ChartDescription
        Return New ChartDescription(id, id, reference, title, title, title, "", ChartKind.XY, availability, Nothing, Nothing,
                                    Nothing, diagnostic:=reason, warnings:=warnings, dependencies:=dependencies)
    End Function

    Private Shared Sub CountPoints(ByRef count As Long, addition As Integer, id As String)
        count += addition
        If count > ChartDocument.MaximumPoints Then Throw New ChartContractException("chart.resource-limit", id)
    End Sub

    Private Shared Function Line(id As String, name As String, role As ChartSeriesRole, x As Double(), y As Double(),
                                 cancellation As CancellationToken, Optional group As String = Nothing,
                                 Optional label As String = Nothing, Optional color As Integer? = Nothing,
                                 Optional dashed As Boolean = False, Optional emphasis As Boolean = False,
                                 Optional middleLabel As String = Nothing, Optional marker As ChartMarker = ChartMarker.NoMarker) As ChartSeries
        Dim points(x.Length - 1) As ChartPoint
        For i = 0 To x.Length - 1
            cancellation.ThrowIfCancellationRequested()
            points(i) = New ChartPoint(x(i), y(i), label:=If(i = 1, middleLabel, Nothing))
        Next
        Return New ChartSeries(id, name, role, ChartConnection.Straight, marker, points, group, label,
                               color, dashed, emphasis, cancellation:=cancellation)
    End Function

    Private Shared Function ToRgb(bgr As Integer) As Integer
        Return ((bgr And &HFF) << 16) Or (bgr And &HFF00) Or ((bgr >> 16) And &HFF)
    End Function

    Private Shared Function CdfColors(palette As CdfPlotPalette) As Integer()
        Select Case palette
            Case CdfPlotPalette.OkabeIto
                Return {&H9FE6, &HE9B456, &H739E00, &H42E4F0, &HB27200, &H5ED5, &HA779CC, 0}
            Case CdfPlotPalette.ColorBrewerSet1
                Return {&H1C1AE4, &HB87E37, &H4AAF4D, &HA34E98, &H7FFF, &H33FFFF, &H2856A6, &HBF81F7, &H999999}
            Case CdfPlotPalette.Grayscale
                Return {&H404040, &H606060, &H808080, &HA0A0A0, &HC0C0C0, &HE0E0E0}
            Case Else
                Return {&HB4771F, &HE7FFF, &H2CA02C, &H2827D6, &HBD6794, &H4B568C, &HC277E3, &H7F7F7F, &H22BDBC, &HCFBE17}
        End Select
    End Function
End Class
