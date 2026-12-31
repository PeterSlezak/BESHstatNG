Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.StatisticalProcessControl

Friend NotInheritable Class SpcWorksheetReport
    Private ReadOnly artifacts As New List(Of OutputArtifact)
    Private ReadOnly options As SpcWorksheetOptions
    Private ReadOnly token As CancellationToken
    Private Const StatisticColor As Integer = &H254F91
    Private Const CenterColor As Integer = &H396C53
    Private Const LimitColor As Integer = &H855B15
    Private Const SignalColor As Integer = &HA92131
    Private Const ExcludedColor As Integer = &H69617A
    Private Const ReferenceColor As Integer = &H687480

    Friend Sub New(frame As SpreadsheetRectangularDataFrameInput, options As SpcWorksheetOptions, token As CancellationToken)
        Me.options = options
        Me.token = token
        Dim first = frame.Cell(0, 0)
        Dim last = frame.Cell(frame.RowCount - 1, frame.ColumnCount - 1)
        AddRows("spc-source", T("Control chart source", "Zdroj regulačného diagramu"),
            {T("Item", "Položka"), T("Value", "Hodnota")},
            {R(T("Workbook", "Zošit"), frame.WorkbookName), R(T("Worksheet", "Hárok"), frame.WorksheetName),
             R(T("Selection", "Výber"), frame.SourceAddress), R(T("First data row", "Prvý riadok údajov"), first.WorksheetRow),
             R(T("Last data row", "Posledný riadok údajov"), last.WorksheetRow), R(T("Captured data rows", "Zachytené riadky údajov"), frame.RowCount)})
    End Sub

    Friend Sub AddPointExclusions(map As SpcSourcePointMap, exclusions As SpcExclusionDefinition(), stages As SpcStageRowIntent())
        Dim sorted = stages.OrderBy(Function(stage) stage.FirstPoint).ToArray()
        Dim entries As New List(Of Object())(exclusions.Length)
        Dim stageIndex = 0
        For Each exclusion In exclusions
            token.ThrowIfCancellationRequested()
            Dim point = map.Points(exclusion.PointIndex)
            While stageIndex < sorted.Length AndAlso sorted(stageIndex).LastPoint < point.DisplayPoint
                stageIndex += 1
            End While
            Dim stage = If(stageIndex < sorted.Length AndAlso sorted(stageIndex).FirstPoint <= point.DisplayPoint, sorted(stageIndex), Nothing)
            Dim sourceRows = String.Join(", ", point.SourceRowIndices.Select(Function(row) row.ToString(CultureInfo.InvariantCulture)))
            entries.Add(R(point.DisplayPoint, point.SubgroupId, sourceRows, If(stage?.StageId, "Stage1"),
                If(stage?.Phase = SpcPhase.PhaseII, "II", "I"), ScopeText(exclusion.Scope), exclusion.Reason))
        Next
        AddRows("spc-exclusion-scopes", T("Resolved point exclusions", "Rozsahy vylúčenia bodov"),
            {T("Chart point", "Bod grafu"), T("Subgroup ID", "ID podskupiny"), T("Worksheet rows", "Riadky hárka"),
             T("Stage ID", "ID etapy"), T("Phase", "Fáza"), T("Exclusion scope", "Rozsah vylúčenia"), T("Reason", "Dôvod")}, entries)
    End Sub

    Friend Sub AddSourceRows(map As SpcSourcePointMap, measurements As Double(,))
        Dim entries As New List(Of Object())(map.SourceRowIndices.Count)
        For row = 0 To map.SourceRowIndices.Count - 1
            token.ThrowIfCancellationRequested()
            Dim point = map.Points(map.PointIndexByRow(row))
            Dim missing As Integer = 0
            For column = 0 To measurements.GetLength(1) - 1
                If Double.IsNaN(measurements(row, column)) Then missing += 1
            Next
            entries.Add(R(map.SourceRowIndices(row), point.DisplayPoint, point.SubgroupId, missing))
        Next
        AddRows("spc-source-rows", T("Worksheet row-to-point map", "Mapovanie riadkov hárka na body"),
            {T("Worksheet row", "Riadok hárka"), T("Chart point", "Bod grafu"), T("Subgroup ID", "ID podskupiny"),
             T("Missing measurements or counts", "Chýbajúce merania alebo počty")}, entries)
    End Sub

    Friend Sub AddUnivariate(fit As SpcFitResult)
        AddTables("spc-summary", SpcResultTables.BuildSummaryTables(fit))
        Dim data = AddTable("spc-chart-data", SpcResultTables.BuildPointDataTable(fit))
        AddTables("spc-signals", SpcResultTables.BuildSignalTables(fit))
        AddTables("spc-audit", SpcResultTables.BuildAuditTables(fit))
        If options.IncludePlot Then AddCharts(SpcUnivariateChartProjectionPolicy.Project(fit, options.UseSequenceAxis), data)
    End Sub

    Friend Sub AddMultivariate(fit As SpcMultivariateFitResult)
        Dim report As New SpcMultivariateReportProjection(fit)
        AddTables("spc-summary", report.BuildSummaryTables())
        AddTables("spc-in-control-model", report.BuildModelTables())
        Dim data = AddTable("spc-chart-data", report.BuildChartDataTable())
        AddTable("spc-signals", report.BuildSignalsTable())
        AddTables("spc-diagnostics", report.BuildDiagnosticTables(False))
        Dim caption = SpcChartText.Caption(options.Chart, SpcWorksheetApplicationService.IsSlovak(options))
        AddTables("spc-audit", report.BuildAuditTables(New SpcMultivariateAuditView(caption, "", XTitle(), options.UseSequenceAxis, 640D, 320D)))
        If Not options.IncludePlot Then Return
        Dim rendering = SpcMultivariateChartProjectionPolicy.Prepare(report, New SpcMultivariateChartIntent(caption, "", caption))
        AddCharts(rendering.ProjectSeries(options.UseSequenceAxis), data)
    End Sub

    Friend Sub AddCapability(fit As SpcFitResult, values As Double(,), map As SpcSourcePointMap)
        Dim cancel As Func(Of Boolean) = Function() token.IsCancellationRequested
        ' Phase I defines the capability population. Rule-only exclusion does not change it.
        Dim baseline = fit.Panels(0).Points.Where(Function(point) point.Phase = SpcPhase.PhaseI AndAlso point.HasFiniteValue AndAlso
            (point.ExclusionScope And SpcExclusionScope.ParameterEstimation) = SpcExclusionScope.None).ToArray()
        If baseline.Length = 0 Then
            Throw New ArgumentException(T("Capability requires eligible Phase I observations.", "Spôsobilosť vyžaduje prípustné pozorovania z fázy I."))
        End If
        Dim data = fit.Request.Data
        If SpcRequestPreparation.IsAttributeChart(fit.ChartType) Then
            Dim counts = data.Counts
            Dim numerator = baseline.Select(Function(point) CInt(counts(point.PointIndex))).ToArray()
            Dim result As SpcAttributeCapabilityResult
            If fit.ChartType = SpcChartType.PChart OrElse fit.ChartType = SpcChartType.NpChart Then
                Dim sizes = data.SampleSizes
                result = SpcCapability.Analyze(New SpcBinomialCapabilityRequest(numerator,
                    baseline.Select(Function(point) CInt(sizes(point.PointIndex))).ToArray(), options.CapabilityConfidence), cancel)
            Else
                Dim exposures = data.Exposures
                result = SpcCapability.Analyze(New SpcPoissonCapabilityRequest(numerator,
                    baseline.Select(Function(point) If(exposures Is Nothing, 1.0, exposures(point.PointIndex))).ToArray(),
                    options.CapabilityConfidence), cancel)
            End If
            AddRows("spc-capability", T("Attribute capability", "Atribútová spôsobilosť"),
                {T("Item", "Položka"), T("Value", "Hodnota")},
                {R(T("Population", "Populácia"), T("Eligible Phase I points", "Prípustné body fázy I")),
                 R(T("Model", "Model"), If(result.Model = SpcAttributeCapabilityModel.Binomial, T("Binomial", "Binomický"), T("Poisson", "Poissonov"))), R(T("Points", "Body"), result.RowCount),
                 R(T("Total count", "Celkový počet"), result.TotalEvents), R(T("Total opportunity", "Celková expozícia"), result.TotalOpportunity),
                 R(T("Rate", "Miera"), result.Rate), R(T("Lower confidence limit", "Dolná hranica spoľahlivosti"), result.LowerConfidenceLimit),
                 R(T("Upper confidence limit", "Horná hranica spoľahlivosti"), result.UpperConfidenceLimit),
                 R(T("Confidence level", "Úroveň spoľahlivosti"), result.ConfidenceLevel),
                 R(T("Yield probability", "Pravdepodobnosť zhody"), result.YieldProbability),
                 R(T("Parts per million", "Častí na milión"), result.PartsPerMillion), R("Z bench", result.ZBench)})
            AddCapabilityWarnings(result.Warnings)
            Return
        End If

        Dim measurements As New List(Of Double)
        Dim grouped = data.Layout = SpcDataLayout.StackedObservations OrElse data.Layout = SpcDataLayout.WideSubgroups
        Dim ids As New List(Of String)
        Dim usesMovingRange = Not grouped AndAlso options.CapabilityMethod = SpcContinuousCapabilityMethod.Normal AndAlso
            (options.Estimator = SpcWithinSigmaEstimator.Automatic OrElse options.Estimator = SpcWithinSigmaEstimator.MovingRange OrElse
             options.Estimator = SpcWithinSigmaEstimator.MedianMovingRange)
        Dim previous As SpcPointResult = Nothing
        Dim breaks = 0
        For Each point In baseline
            token.ThrowIfCancellationRequested()
            If usesMovingRange AndAlso previous IsNot Nothing AndAlso (point.PointIndex <> previous.PointIndex + 1 OrElse
                Not String.Equals(point.StageId, previous.StageId, StringComparison.OrdinalIgnoreCase)) Then
                ' Core excludes this separator from the population and restarts the moving-range window.
                measurements.Add(Double.NaN)
                breaks += 1
            End If
            previous = point
            Dim key = point.PointIndex.ToString(CultureInfo.InvariantCulture)
            For Each row In map.Points(point.PointIndex).InputRowIndices
                For column = 0 To values.GetLength(1) - 1
                    Dim value = values(row, column)
                    If Double.IsNaN(value) Then Continue For
                    measurements.Add(value)
                    If grouped Then ids.Add(key)
                Next
            Next
        Next
        Dim request As New SpcContinuousCapabilityRequest(measurements.ToArray(), fit.Request.SpecificationLimits, options.CapabilityMethod,
            If(grouped, ids.ToArray(), Nothing), options.Estimator, options.MovingRangeLength, options.BiasCorrection,
            omitMissing:=breaks > 0, confidenceLevel:=options.CapabilityConfidence)
        Dim capability = SpcCapability.Analyze(request, cancel)
        AddRows("spc-capability", T("Continuous capability", "Spôsobilosť spojitých údajov"),
            {T("Item", "Položka"), T("Value", "Hodnota")},
            {R(T("Population", "Populácia"), T("Measurements in eligible Phase I points", "Merania v prípustných bodoch fázy I")),
             R(T("Method", "Metóda"), If(capability.Method = SpcContinuousCapabilityMethod.Normal, T("Normal", "Normálne rozdelenie"), T("Nonnormal percentiles", "Nenormálne percentily"))), R(T("Measurements", "Merania"), capability.SampleCount),
             R(T("Process mean", "Priemer procesu"), capability.ProcessMean),
             R(T("Within sigma", "Vnútroskupinová sigma"), capability.WithinSigma),
             R(T("Within estimator", "Vnútroskupinový odhad"), capability.WithinSigmaMethod),
             R(T("Overall sample sigma", "Celková výberová sigma"), capability.OverallSigma),
             R("LSL", options.LowerSpecification), R("USL", options.UpperSpecification),
             R(T("Target", "Cieľ"), options.Target), R(T("Confidence level", "Úroveň spoľahlivosti"), options.CapabilityConfidence)})
        AddRows("spc-capability-indices", T("Capability indices", "Indexy spôsobilosti"),
            {T("Index", "Index"), T("Basis", "Základ"), T("Estimate", "Odhad"),
             T("Lower confidence limit", "Dolná hranica spoľahlivosti"), T("Upper confidence limit", "Horná hranica spoľahlivosti")},
            capability.Indices.Select(Function(index) R(index.Name, index.Basis, index.Estimate, index.LowerConfidenceLimit, index.UpperConfidenceLimit)))
        AddRows("spc-capability-performance", T("Nonconformance", "Nezhoda"),
            {T("Basis", "Základ"), T("Below LSL", "Pod LSL"), T("Above USL", "Nad USL"), T("Total", "Spolu"), "PPM"},
            capability.Performance.Select(Function(performance) R(performance.Basis.ToString(), performance.BelowLowerSpecification,
                performance.AboveUpperSpecification, performance.TotalNonconforming, performance.TotalPpm)))
        Dim warnings = capability.Warnings
        If breaks > 0 Then
            Dim separatorNotice = breaks.ToString(CultureInfo.InvariantCulture) &
                If(breaks = 1, " missing measurement was", " missing measurements were") & " omitted from the capability analysis."
            warnings = warnings.Where(Function(message) Not String.Equals(message, separatorNotice, StringComparison.Ordinal)).Concat({
                T("Moving ranges restart at stage boundaries and across missing or excluded observations.",
                  "Kĺzavé rozpätia sa začínajú znova na hraniciach etáp a po chýbajúcich alebo vylúčených pozorovaniach.")}).ToArray()
        End If
        AddCapabilityWarnings(warnings)
    End Sub

    Private Sub AddCapabilityWarnings(warnings As String())
        If warnings.Length = 0 Then Return
        AddRows("spc-capability-warnings", T("Capability diagnostics", "Diagnostika spôsobilosti"),
            {T("Message", "Správa")}, warnings.Select(Function(message) R(If(SpcWorksheetApplicationService.IsSlovak(options),
                SpcWorksheetReportText.WarningText(message), message))))
    End Sub

    Private Sub AddCharts(projection As SpcUnivariateChartProjection, dependency As ChartTableDependency)
        Dim axis = projection.Axis
        If axis.Count = 0 Then Return
        Dim x = axis.Select(Function(point, index) If(options.UseSequenceAxis, point.Point.SequenceValue.GetValueOrDefault(), CDbl(point.Point.PointIndex + 1))).ToArray()
        If options.UseSequenceAxis AndAlso (axis.Any(Function(point) Not point.Point.SequenceValue.HasValue) OrElse
            Enumerable.Range(1, x.Length - 1).Any(Function(i) x(i) <= x(i - 1))) Then
            artifacts.Add(New OutputDiagnosticArtifact("spc-plot-sequence", OutputDiagnosticSeverity.Warning, "spc-plot-sequence",
                T("The plot uses point order because the retained sequence values are incomplete or not strictly increasing.",
                  "Graf používa poradie bodov, pretože hodnoty poradia chýbajú alebo nie sú striktne rastúce.")))
            x = axis.Select(Function(point) CDbl(point.Point.PointIndex + 1)).ToArray()
        End If
        ' All panels share the full admitted logical axis, even if a panel has missing end samples.
        Dim first = x.Min(), last = x.Max()
        Dim ordinalAxis = x.Select(Function(value, i) value = axis(i).Point.PointIndex + 1.0R).All(Function(matches) matches)
        Dim pointAxis As New ChartAxis(ChartScale.Linear, XTitle(),
            minimum:=If(first = last, CType(Nothing, Double?), first),
            maximum:=If(first = last, CType(Nothing, Double?), last),
            majorUnit:=If(ordinalAxis, CType(Math.Max(1.0R, Math.Ceiling((last - first) / 10.0R)), Double?), Nothing))
        Dim geometry As New List(Of Object())
        For Each boundary In projection.StageBoundaries
            geometry.Add(R(axis(boundary.Ordinal - 1).Point.PointIndex + 1, axis(boundary.Ordinal).Point.PointIndex + 1,
                           Midpoint(x(boundary.Ordinal - 1), x(boundary.Ordinal)),
                           boundary.PreviousStageId, boundary.NextStageId))
        Next
        If geometry.Count > 0 Then AddRows("spc-plot-stages", T("Chart stage boundaries", "Hranice etáp v grafe"),
            {T("Previous point", "Predchádzajúci bod"), T("Next point", "Nasledujúci bod"), "X", T("Previous stage", "Predchádzajúca etapa"),
             T("Next stage", "Nasledujúca etapa")}, geometry)

        For index = 0 To projection.Panels.Count - 1
            token.ThrowIfCancellationRequested()
            Dim panel = projection.Panels(index)
            Dim chartId = "spc-panel-" & (index + 1).ToString(CultureInfo.InvariantCulture)
            Dim caption = SpcChartText.Caption(panel.Panel.PanelType, SpcWorksheetApplicationService.IsSlovak(options))
            Dim series As New List(Of ChartSeries)
            AddChannel(series, panel, x, SpcChartChannel.Statistic, "statistic", caption,
                       ChartSeriesRole.Observation, ChartConnection.Straight, ChartMarker.Point, StatisticColor)
            AddChannel(series, panel, x, SpcChartChannel.CenterLine, "centre", T("Center", "Stred"),
                       ChartSeriesRole.Centre, ChartConnection.Straight, ChartMarker.NoMarker, CenterColor)
            AddChannel(series, panel, x, SpcChartChannel.LowerControlLimit, "lcl", "LCL",
                       ChartSeriesRole.LowerControl, ChartConnection.Straight, ChartMarker.NoMarker, LimitColor)
            AddChannel(series, panel, x, SpcChartChannel.UpperControlLimit, "ucl", "UCL",
                       ChartSeriesRole.UpperControl, ChartConnection.Straight, ChartMarker.NoMarker, LimitColor)
            AddChannel(series, panel, x, SpcChartChannel.Signal, "signals", T("Signals", "Signály"),
                       ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Diamond, SignalColor)
            AddChannel(series, panel, x, SpcChartChannel.Excluded, "excluded", T("Excluded", "Vylúčené"),
                       ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Plus, ExcludedColor)
            If IsLocationPanel(panel.Panel.PanelType) Then
                ReferenceLine(series, x, options.LowerSpecification, "lsl", "LSL")
                ReferenceLine(series, x, options.UpperSpecification, "usl", "USL")
                ReferenceLine(series, x, options.Target, "target", T("Target", "Cieľ"))
            End If
            Dim extent = series.SelectMany(Function(item) item.Points).Where(Function(point) point.Y.HasValue).
                Select(Function(point) point.Y.Value).ToArray()
            If extent.Length > 0 AndAlso extent.Min() <> extent.Max() AndAlso geometry.Count > 0 Then
                Dim low = extent.Min(), high = extent.Max()
                Dim coordinates As New List(Of ChartPoint)
                For Each row In geometry
                    Dim pos = CDbl(row(2))
                    If coordinates.Count > 0 Then coordinates.Add(New ChartPoint(pos, Nothing))
                    coordinates.Add(New ChartPoint(pos, low))
                    coordinates.Add(New ChartPoint(pos, high))
                Next
                series.Add(New ChartSeries("stages", T("Stages", "Etapy"), ChartSeriesRole.Reference, ChartConnection.Straight,
                    ChartMarker.NoMarker, coordinates, color:=ReferenceColor, dashed:=True, cancellation:=token))
            End If
            If series.Count = 0 Then Continue For
            Dim purpose = T("Statistical process control", "Štatistické riadenie procesu")
            Dim description = T("Process points, control limits and marked signals. Gaps interrupt the connected series.",
                                "Body procesu, regulačné medze a označené signály. Medzery prerušujú spojnice.")
            Dim legend = series.Select(Function(item) New ChartLabel(item.Id, item.Name)).ToArray()
            Dim chart As New ChartDescription(chartId, chartId, chartId, caption, caption, purpose, description, ChartKind.XY,
                ChartAvailability.Available, pointAxis, New ChartAxis(ChartScale.Linear, caption),
                series, showLegend:=True, legend:=legend, dependencies:={dependency})
            artifacts.Add(New OutputPlotArtifact(chartId, chartId, purpose, OutputPlotData.FromPreparedXY(chart, token), caption, description))
        Next
    End Sub

    Private Sub AddChannel(series As List(Of ChartSeries), panel As SpcPanelSeriesProjection, x As Double(), channel As SpcChartChannel,
                           id As String, name As String, role As ChartSeriesRole, connection As ChartConnection, marker As ChartMarker,
                           color As Integer)
        Dim values = panel.Channels(CInt(channel))
        If Not values.Any(Function(value) value.HasValue) Then Return
        Dim intent As IReadOnlyList(Of SpcChartLabelIntent) = If(channel = SpcChartChannel.Signal, panel.SignalLabels,
            If(channel = SpcChartChannel.Excluded, panel.ExclusionLabels, panel.PointLabels))
        Dim labelByIndex = intent.ToDictionary(Function(item) item.SeriesIndex, Function(item) item.Text)
        Dim points As New List(Of ChartPoint)
        For i = 0 To values.Count - 1
            token.ThrowIfCancellationRequested()
            Dim point = panel.Points(i)
            Dim value = values(i)
            Dim sourceRow As Integer? = Nothing
            Dim label As String = Nothing
            Dim key = (i + 1).ToString(CultureInfo.InvariantCulture)
            If point IsNot Nothing Then
                sourceRow = point.SourceRowIndices.FirstOrDefault()
                If sourceRow <= 0 Then sourceRow = Nothing
                If channel = SpcChartChannel.Statistic AndAlso point.IsExplicitlyExcluded Then value = Nothing
                If (channel = SpcChartChannel.Signal OrElse channel = SpcChartChannel.Excluded OrElse (channel = SpcChartChannel.Statistic AndAlso options.ShowPointLabels)) AndAlso
                    value.HasValue Then labelByIndex.TryGetValue(i, label)
                If options.ExclusionScopeColumn > 0 AndAlso channel = SpcChartChannel.Excluded AndAlso value.HasValue Then
                    label = ScopeText(point.ExclusionScope)
                    If point.ExclusionReason.Length > 0 Then label &= " · " & point.ExclusionReason
                End If
            End If
            If connection = ChartConnection.Straight AndAlso i > 0 AndAlso point IsNot Nothing AndAlso panel.Points(i - 1) IsNot Nothing AndAlso
               (SpcUnivariateChartProjectionPolicy.BreaksConnection(panel.Points(i - 1), point) OrElse
                 (channel = SpcChartChannel.Statistic AndAlso options.ResetAfterSignal AndAlso
                  (options.Chart = SpcChartType.Mewma OrElse options.Chart = SpcChartType.Mcusum) AndAlso panel.Points(i - 1).IsSignalled)) Then
                points.Add(New ChartPoint(Midpoint(x(i - 1), x(i)), Nothing))
            End If
            If value.HasValue OrElse connection = ChartConnection.Straight Then
                points.Add(New ChartPoint(x(i), value, label:=label, sourceRow:=sourceRow, observationKey:=key))
            End If
        Next
        If points.Any(Function(point) point.Y.HasValue) Then
            series.Add(New ChartSeries(id, name, role, connection, marker, points, color:=color,
                                       dashed:=role = ChartSeriesRole.LowerControl OrElse role = ChartSeriesRole.UpperControl, cancellation:=token))
        End If
    End Sub

    Private Sub ReferenceLine(series As List(Of ChartSeries), x As Double(), value As Double?, id As String, name As String)
        If Not value.HasValue Then Return
        series.Add(New ChartSeries(id, name, ChartSeriesRole.Reference, ChartConnection.Straight,
            ChartMarker.NoMarker, {New ChartPoint(x.First(), value), New ChartPoint(x.Last(), value)},
            color:=ReferenceColor, dashed:=True, cancellation:=token))
    End Sub

    Private Shared Function IsLocationPanel(panel As SpcPanelType) As Boolean
        Return panel = SpcPanelType.IndividualValue OrElse panel = SpcPanelType.SubgroupMean OrElse
               panel = SpcPanelType.Ewma OrElse panel = SpcPanelType.MovingAverage
    End Function

    Private Shared Function Midpoint(left As Double, right As Double) As Double
        Return left / 2 + right / 2
    End Function

    Private Function XTitle() As String
        Return If(options.UseSequenceAxis, T("Sequence / point", "Poradie / bod"), T("Point", "Bod"))
    End Function

    Private Sub AddTables(id As String, tables As IEnumerable(Of ResultTable))
        Dim index = 0
        For Each table In tables
            index += 1
            AddTable(id & "-" & index.ToString(CultureInfo.InvariantCulture), table)
        Next
    End Sub

    Private Function AddTable(id As String, table As ResultTable) As ChartTableDependency
        token.ThrowIfCancellationRequested()
        Dim model = table.ToOutputModel()
        If SpcWorksheetApplicationService.IsSlovak(options) Then SpcWorksheetReportText.Localize(model)
        For row = 0 To model.RowCount - 1
            token.ThrowIfCancellationRequested()
            For column = 0 To model.ColumnCount - 1
                Dim value = model.Values(row, column)
                If TypeOf value Is Double AndAlso (Double.IsNaN(CDbl(value)) OrElse Double.IsInfinity(CDbl(value))) Then model.Values(row, column) = Nothing
            Next
        Next
        Dim title = Convert.ToString(model.Values(0, 0), CultureInfo.InvariantCulture)
        artifacts.Add(New OutputTableArtifact(id, model, title))
        Return New ChartTableDependency(id, 1, 1, model.RowCount, model.ColumnCount)
    End Function

    Private Sub AddRows(id As String, title As String, headings As String(), rows As IEnumerable(Of Object()))
        Dim table As New ResultTable
        table.AddTitle(title)
        table.AddHeaderTopRow(headings)
        Dim data = rows.ToArray()
        If data.Length > 0 Then
            Dim body(data.Length - 1, headings.Length - 1) As Object
            For row = 0 To data.Length - 1
                token.ThrowIfCancellationRequested()
                For column = 0 To headings.Length - 1
                    body(row, column) = data(row)(column)
                Next
            Next
            table.SetBody(body)
        End If
        AddTable(id, table)
    End Sub

    Friend Function Document() As OutputDocument
        Return New OutputDocument(artifacts)
    End Function

    Private Shared Function R(ParamArray values As Object()) As Object()
        Return values
    End Function

    Private Function T(english As String, slovak As String) As String
        Return If(SpcWorksheetApplicationService.IsSlovak(options), slovak, english)
    End Function

    Private Function ScopeText(scope As SpcExclusionScope) As String
        Select Case scope
            Case SpcExclusionScope.ParameterEstimation : Return T("Parameter estimation", "Odhad parametrov")
            Case SpcExclusionScope.RuleEvaluation : Return T("Rule evaluation", "Vyhodnotenie pravidiel")
            Case SpcExclusionScope.EstimationAndRules : Return T("Estimation and rules", "Odhad aj pravidlá")
            Case Else : Return T("None", "Žiadny")
        End Select
    End Function
End Class
