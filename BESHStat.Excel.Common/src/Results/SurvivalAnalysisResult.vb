Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.survival

Public NotInheritable Class KaplanMeierPlotArtifactData
    Private ReadOnly _options As SurvivalOptions

    Friend Sub New(data As KaplanMeierPlotData, options As SurvivalOptions, stratified As Boolean)
        _options = options.Copy()
        Geometry = SurvivalCurveSeries.Project(data, options)
        Me.Stratified = stratified
    End Sub

    Public ReadOnly Property Options As SurvivalOptions
        Get
            Return _options.Copy()
        End Get
    End Property
    Public ReadOnly Property Geometry As IReadOnlyList(Of SurvivalCurveSeries)
    Public ReadOnly Property Stratified As Boolean
End Class

''' <summary>One ordered series, projected by the shared KM geometry at the requested alpha.</summary>
Public NotInheritable Class SurvivalCurveSeries
    Private Sub New(series As KaplanMeierSeries, data As KaplanMeierPlotData)
        Dim ordinal = series.SourceGroupOrdinal
        Role = series.Role
        Group = data.GroupLabels(ordinal)
        GroupOrdinal = ordinal
        Name = SurvivalChartPresentation.SeriesName(data, ordinal, Role)
        Dim slots = series.XSourceSlots
        Dim capturedTimes = series.XValues
        Dim capturedValues = series.YValues
        Dim x As New List(Of Double)
        Dim y As New List(Of Double?)
        Dim confidence = Role = KaplanMeierSeriesRole.LowerConfidence OrElse Role = KaplanMeierSeriesRole.UpperConfidence
        For i = 0 To slots.Length - 1
            Dim slot = slots(i)
            If slot = -2 Then Continue For
            x.Add(capturedTimes(i))
            Dim available = Not confidence OrElse
                (slot >= 0 AndAlso data.SurvivalProbability(slot, ordinal) > 0 AndAlso data.SurvivalProbability(slot, ordinal) < 1)
            y.Add(If(available AndAlso SurvivalWorkflowPolicy.Finite(capturedValues(i)), CType(capturedValues(i), Double?), Nothing))
        Next
        Times = x.AsReadOnly()
        Probabilities = y.AsReadOnly()
    End Sub

    Public ReadOnly Property Name As String
    Public ReadOnly Property Group As String
    Public ReadOnly Property GroupOrdinal As Integer
    Public ReadOnly Property Role As KaplanMeierSeriesRole
    Public ReadOnly Property Times As IReadOnlyList(Of Double)
    Public ReadOnly Property Probabilities As IReadOnlyList(Of Double?)

    Friend Shared Function Project(data As KaplanMeierPlotData, options As SurvivalOptions) As IReadOnlyList(Of SurvivalCurveSeries)
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        Dim output As New List(Of SurvivalCurveSeries)
        Dim groups = Enumerable.Range(0, data.GroupLabels.Length).ToArray()
        output.AddRange(groups.Select(Function(group) New SurvivalCurveSeries(KaplanMeierSeriesGeometry.Survival(data, group), data)))
        output.AddRange(groups.Where(Function(group) data.CensoredCountByGroup(group) > 0).
            Select(Function(group) New SurvivalCurveSeries(KaplanMeierSeriesGeometry.Censor(data, group), data)))
        If options.PlotConfidenceIntervals Then
            output.AddRange(groups.Select(Function(group) New SurvivalCurveSeries(KaplanMeierSeriesGeometry.Confidence(data, group, True), data)))
            output.AddRange(groups.Select(Function(group) New SurvivalCurveSeries(KaplanMeierSeriesGeometry.Confidence(data, group, False), data)))
        End If
        Return output.AsReadOnly()
    End Function
End Class

''' <summary>Completed portable survival analysis. Tables and chart points share one fitted snapshot.</summary>
Public NotInheritable Class SurvivalAnalysisResult
    Private Const Binary64UnitRoundoff As Double = 1.1102230246251565E-16
    Private Const RelativeTailAgreement As Double = 2.0E-10
    Private Sub New(document As AnalysisResultDocument, plot As KaplanMeierCurvePayload,
                    input As PreparedSurvivalInput, artifact As OutputPlotArtifact)
        Me.Document = document
        Me.Plot = plot
        Me.Geometry = SurvivalCurveSeries.Project(plot.ToCoreData(), plot.Options)
        Me.Input = input
        Me.PlotArtifact = artifact
    End Sub

    Public ReadOnly Property Document As AnalysisResultDocument
    Public ReadOnly Property Plot As KaplanMeierCurvePayload
    Public ReadOnly Property Geometry As IReadOnlyList(Of SurvivalCurveSeries)
    Public ReadOnly Property Input As PreparedSurvivalInput
    Public ReadOnly Property PlotArtifact As OutputPlotArtifact

    Friend Shared Function Create(prepared As PreparedSurvivalInput, intent As SurvivalWorkflowIntent,
                                  validation As SpreadsheetValidationReport, cancellation As CancellationToken) As SurvivalAnalysisResult
        Dim options = intent.Options
        Dim records = SurvivalWorkflowPolicy.CreateRecords(intent.Input, intent.Mode)
        Dim byGroup = records.GroupBy(Function(record) record.Group).OrderBy(Function(group) group.Key).ToArray()
        Dim strata = intent.Input.Strata IsNot Nothing
        Dim warnings = validation.Issues.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning).
            Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()

        CoreServices.Logger.Debug("Survival Office fit started.")
        Try
            cancellation.ThrowIfCancellationRequested()
            Dim model As New Survival_KM_LR(records)
            Dim tables As New List(Of ResultTable) From {SummaryTable(prepared, byGroup, options, strata)}
            cancellation.ThrowIfCancellationRequested()
            Dim medians = model.BrookmeyerCrowleyMedianSurvivalCI(options.Alpha)
            Dim detail = model.SurvivalCurveTabularOutput(options.Alpha)
            tables.Add(MedianTable(intent.Input.GroupLabels, medians, detail, byGroup, options, warnings))

            If intent.RunWeightedTest Then tables.Add(ComparisonTable(model, records, byGroup, options, strata, warnings))
            cancellation.ThrowIfCancellationRequested()
            If intent.RunMedianTest Then tables.Add(MedianComparisonTable(model, records, byGroup, strata, warnings))

            If intent.RunFixedTimeTest Then tables.Add(FixedTimeTable(model, detail, byGroup, strata, warnings))
            If options.DetailedTable Then tables.Add(DetailTable(detail, byGroup, options.Alpha))

            Dim plot = SurvivalReportPolicy.Plot(model, options.Alpha, options)
            cancellation.ThrowIfCancellationRequested()
            Dim artifact As OutputPlotArtifact = Nothing
            Try
                Dim title = If(strata, "Kaplan–Meier curves pooled across strata", "Kaplan–Meier curves")
                artifact = New OutputPlotArtifact("plot-kaplan-meier", "kaplan-meier", title, OutputPlotData.FromKaplanMeier(plot, strata),
                    title, "Step curves, observed follow-up and censor marks by group")
            Catch ex As ArgumentException When GroupedPlotTransportPolicy.IsLimitFailure(ex) OrElse
                GroupedPlotTransportPolicy.IsOversizedTextFailure(ex, {options.Title, options.XUnits}.Concat(intent.Input.GroupLabels))
                Warn(warnings, "plot.unavailable", GroupedPlotTransportPolicy.UnavailableMessage)
            End Try
            Dim id = If(intent.Mode = SurvivalAnalysisMode.LogRank, "survival.logrank", "survival.kaplan-meier")
            Dim document = New AnalysisResultDocument(id, tables.Select(Function(table) table.ToOutputModel()),
                Array.Empty(Of KeyValuePair(Of String, Double))(), Nothing, warnings)
            Return New SurvivalAnalysisResult(document, plot, prepared, artifact)
        Finally
            CoreServices.Logger.Debug("Survival Office fit finished.")
        End Try
    End Function

    Private Shared Function SummaryTable(input As PreparedSurvivalInput, groups As IGrouping(Of Integer, SurvivalRecord)(),
                                         options As SurvivalOptions, stratified As Boolean) As ResultTable
        Dim summary(groups.Length - 1, 3) As Object
        For i = 0 To groups.Length - 1
            Dim group = groups(i)
            Dim events = group.Count(Function(record) record.Censorship = 1)
            summary(i, 0) = group.First().strGroup
            summary(i, 1) = group.Count()
            summary(i, 2) = events
            summary(i, 3) = group.Count() - events
        Next
        Dim table = CreateTable("Survival summary", {"Group", "Observations", "Events", "Censored"}, summary)
        table.AddFootnote("Alpha = " & options.Alpha.ToString("R", CultureInfo.InvariantCulture))
        Dim excluded = input.ExcludedRowIds
        table.AddFootnote("Excluded rows: " & excluded.Count.ToString(CultureInfo.InvariantCulture))
        If excluded.Count > 0 Then table.AddFootnote("Excluded worksheet rows: " & String.Join(", ", excluded.Take(30)) &
            If(excluded.Count > 30, ", …", String.Empty))
        If stratified Then table.AddFootnote("Curves and group summaries pool strata. Only the weighted log-rank test uses strata.")
        Return table
    End Function

    Private Shared Function MedianTable(labels As String(), results As Object(,), detail As Object(),
                                       groups As IGrouping(Of Integer, SurvivalRecord)(),
                                       options As SurvivalOptions, warnings As List(Of AnalysisWarning)) As ResultTable
        Dim width = If(options.MedianConfidenceInterval, 4, 2)
        Dim rows(labels.Length - 1, width - 1) As Object
        Dim limitsWithheld As Boolean
        Dim ambiguousMedian As Boolean
        Dim z = distributions.ZCritTwoSided(options.Alpha)
        For i = 0 To labels.Length - 1
            rows(i, 0) = labels(i)
            Dim curve = DirectCast(detail(i), List(Of SurvivalTableRecord))
            ' Each risk fraction and product can round once. Around 0.5 an error on
            ' that scale can move the native median to the next observed time.
            Dim roundingMargin = 2.0R * Binary64UnitRoundoff * groups(i).Count(Function(record) record.Censorship = 1)
            Dim ambiguous = curve.Any(Function(point) point.Prob > 0.5R AndAlso point.Prob - 0.5R <= roundingMargin)
            If Not ambiguous Then rows(i, 1) = Number(results(i, 0))
            ambiguousMedian = ambiguousMedian OrElse ambiguous
            If width > 2 Then
                Dim lower = Number(results(i, 1)), upper = Number(results(i, 2))
                ' Validate published native limits against the available interior Greenwood values.
                ' A terminal plateau or stale zero-variance contrast is not a finite crossing.
                If lower IsNot Nothing AndAlso curve.Any(Function(point) point.Time = CDbl(lower) AndAlso
                    point.Prob > 0 AndAlso point.Prob < 1 AndAlso point.SE > 0 AndAlso (point.Prob - 0.5R) / point.SE <= z) Then
                    rows(i, 2) = lower
                End If
                If upper IsNot Nothing AndAlso curve.Any(Function(point) point.Time >= CDbl(upper) AndAlso
                    point.Prob > 0 AndAlso point.Prob < 1 AndAlso point.SE > 0 AndAlso (point.Prob - 0.5R) / point.SE < -z) Then
                    rows(i, 3) = upper
                End If
                limitsWithheld = limitsWithheld OrElse (lower IsNot Nothing AndAlso rows(i, 2) Is Nothing) OrElse
                    (upper IsNot Nothing AndAlso rows(i, 3) Is Nothing)
            End If
        Next
        Dim confidence = ConfidenceLabel(options.Alpha)
        Dim table = CreateTable("Median survival time",
            If(width = 4, {"Group", "Median survival time", confidence & " lower", confidence & " upper"}, {"Group", "Median survival time"}), rows)
        table.AddFootnote("Blank values indicate an unreached median or unavailable limit.")
        If limitsWithheld Then Warn(warnings, "median.limit.unavailable", "Median limits without a supported Greenwood crossing are unavailable.")
        If ambiguousMedian Then Warn(warnings, "median.crossing.unavailable", "A median is unavailable because rounding can change the first crossing of 0.5.")
        Return table
    End Function

    Private Shared Function ComparisonTable(model As Survival_KM_LR, records As List(Of SurvivalRecord),
                                            groups As IGrouping(Of Integer, SurvivalRecord)(), options As SurvivalOptions,
                                            stratified As Boolean, warnings As List(Of AnalysisWarning)) As ResultTable
        Dim method As String = Nothing
        SurvivalWorkflowPolicy.TryWeightName(options.Weight, method)
        Dim comparison As TestResult = Nothing
        Dim comparisonModel = model
        Dim reason As String = Nothing
        Dim eventStrata As New HashSet(Of String)(records.Where(Function(record) record.Censorship = 1).
            Select(Function(record) record.Stratum), StringComparer.Ordinal)
        Dim eligibleRecords = records.Where(Function(record) eventStrata.Contains(record.Stratum)).ToList()
        If groups.Any(Function(group) Not group.Any(Function(record) record.Censorship = 1)) Then
            reason = "The native comparison is unavailable when any selected group has no events."
        ElseIf Not ConnectedInformation(eligibleRecords, groups.Length) Then
            reason = "Risk sets provide insufficient independent information across the selected groups."
        Else
            ' An event-free stratum contributes zero by definition. Exclude it from this call because
            ' the native weighted test can reuse the previous stratum's event-time index.
            If eligibleRecords.Count <> records.Count Then comparisonModel = New Survival_KM_LR(eligibleRecords)
            Try
                comparison = comparisonModel.WeightedLogRankTest(method, options.Alpha)
            Catch ex As Exception When TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is ArithmeticException OrElse
                ex.GetType() Is GetType(ApplicationException)
                reason = "The selected comparison could not be estimated from these risk sets."
            End Try
        End If
        Dim statistic = ValidStatistic(comparison)
        Dim pValue = ValidPValue(comparison, groups.Length - 1)
        If statistic Is Nothing OrElse pValue Is Nothing Then
            Warn(warnings, "comparison.unavailable", If(reason,
                "The selected comparison did not return finite inference or its native upper-tail probability lost precision."))
        End If
        Dim methodName = If(options.Weight = SurvivalWeight.Logrank, "Log-rank",
            If(options.Weight = SurvivalWeight.ModifiedPeto, "Modified Peto", method))
        Dim body(If(groups.Length = 2, 6, 3), 1) As Object
        body(0, 0) = "Weights" : body(0, 1) = methodName
        body(1, 0) = "Chi-square" : body(1, 1) = statistic
        body(2, 0) = "Degrees of freedom" : body(2, 1) = If(statistic Is Nothing, Nothing, CObj(groups.Length - 1))
        body(3, 0) = "Two-sided p-value" : body(3, 1) = pValue
        If groups.Length = 2 Then
            Dim ratio = If(comparison Is Nothing, Nothing, comparisonModel.LogRankObservedExpectedRatio)
            body(4, 0) = $"Observed/expected ratio ({groups(0).First().strGroup} vs {groups(1).First().strGroup})"
            body(4, 1) = PositiveNumber(ratio?.Estimate)
            body(5, 0) = "Approximate " & ConfidenceLabel(options.Alpha) & " lower"
            body(5, 1) = PositiveNumber(ratio?.LowerLimit)
            body(6, 0) = "Approximate " & ConfidenceLabel(options.Alpha) & " upper"
            body(6, 1) = PositiveNumber(ratio?.UpperLimit)
        End If
        Dim table = CreateTable(If(stratified, "Stratified log-rank test", "Log-rank test"), {"Measure", "Value"}, body)
        If groups.Length = 2 Then table.AddFootnote("The approximate two-group hazard ratio uses unweighted observed/expected event ratios.")
        table.AddPvalueCellToFormat(4, 2)
        Return table
    End Function

    ' Each informative tied event contributes information within its set of at-risk groups.
    ' Connectivity checks rank eligibility without computing scores, covariances or inference.
    Private Shared Function ConnectedInformation(records As IEnumerable(Of SurvivalRecord), groupCount As Integer) As Boolean
        Dim parents = Enumerable.Range(0, groupCount).ToArray()
        For Each stratum In records.GroupBy(Function(record) record.Stratum, StringComparer.Ordinal)
            Dim risk As New HashSet(Of Integer)
            Dim total = 0
            For Each instant In stratum.GroupBy(Function(record) record.Time).OrderByDescending(Function(time) time.Key)
                Dim events = 0
                For Each record In instant
                    risk.Add(record.Group)
                    total += 1
                    events += record.Censorship
                Next
                If events = 0 OrElse events = total OrElse risk.Count < 2 Then Continue For
                Dim anchor = Root(parents, risk.First())
                For Each group In risk
                    parents(Root(parents, group)) = anchor
                Next
            Next
        Next
        Dim head = Root(parents, 0)
        Return parents.Select(Function(parent) Root(parents, parent)).All(Function(parent) parent = head)
    End Function

    Private Shared Function Root(parents As Integer(), group As Integer) As Integer
        While parents(group) <> group
            group = parents(group)
        End While
        Return group
    End Function

    Private Shared Function MedianComparisonTable(model As Survival_KM_LR, records As List(Of SurvivalRecord),
                                                  groups As IGrouping(Of Integer, SurvivalRecord)(), stratified As Boolean,
                                                  warnings As List(Of AnalysisWarning)) As ResultTable
        Dim test As TestResult = Nothing
        Dim counts = groups.Select(Function(group) group.Count()).ToArray()
        Dim timeOrderedCounts = records.OrderBy(Function(record) record.Time).ThenByDescending(Function(record) record.Censorship).
            ThenBy(Function(record) record.Group).GroupBy(Function(record) record.Group).Select(Function(group) group.Count())
        Dim compatibleGroups = Not stratified AndAlso counts.SequenceEqual(timeOrderedCounts)
        Dim ambiguous = compatibleGroups AndAlso PooledMedianNearHalf(records)
        If compatibleGroups AndAlso Not ambiguous Then test = model.EqualityOfMedianTest()
        Dim statistic = ValidStatistic(test)
        Dim pValue = ValidPValue(test, groups.Length - 1)
        If statistic Is Nothing Then Warn(warnings, "median.test.unavailable", If(stratified,
            "Equality of medians is an unstratified comparison and is withheld when strata are selected.",
            If(ambiguous, "Equality of medians is unavailable because rounding can change the pooled crossing of 0.5.",
                "Equality of medians is unavailable for these observations or native group order.")))
        If statistic IsNot Nothing AndAlso pValue Is Nothing Then
            Warn(warnings, "median.test.tail", "The native equality-of-medians upper-tail probability lost precision.")
        End If
        Dim table = CreateTable("Test for equality of median survival times", {"Measure", "Value"},
            {{"Chi-square", statistic},
             {"Degrees of freedom", If(statistic Is Nothing, Nothing, CObj(test.DF1))},
             {"Two-sided p-value", pValue}})
        table.AddPvalueCellToFormat(3, 2)
        table.AddFootnote("Native convention uses fractional pseudocounts in a Pearson comparison.")
        Return table
    End Function

    Private Shared Function PooledMedianNearHalf(records As List(Of SurvivalRecord)) As Boolean
        Dim pooled = SurvivalWorkflowPolicy.CopyRecords(records)
        For i = 0 To pooled.Count - 1
            Dim record = pooled(i)
            record.Group = 0
            record.strGroup = "0"
            pooled(i) = record
        Next
        Dim model As New Survival_KM_LR(pooled)
        Dim curve = DirectCast(model.SurvivalCurveTabularOutput()(0), List(Of SurvivalTableRecord))
        Dim margin = 2.0R * Binary64UnitRoundoff * pooled.Where(Function(record) record.Censorship = 1).Count()
        Return curve.Any(Function(point) Math.Abs(point.Prob - 0.5R) <= margin)
    End Function

    Private Shared Function FixedTimeTable(model As Survival_KM_LR, detail As Object(),
                                           groups As IGrouping(Of Integer, SurvivalRecord)(), stratified As Boolean,
                                           warnings As List(Of AnalysisWarning)) As ResultTable
        Dim body As Object(,) = Nothing
        If Not stratified Then
            Dim points = model.CompareCurveFixTimePoint()
            ' The native routine selects the eligible event times internally. Use its result only
            ' when it covers every time with supported post-event probabilities in both groups.
            Dim expected = EligibleFixedTimes(detail, groups)
            Dim verified As New Dictionary(Of Double, Object())
            For row = 0 To points.GetLength(0) - 1
                Dim time = Number(points(row, 0)), difference = Number(points(row, 1)), pValue = Number(points(row, 2))
                Dim expectedDifference As Double
                If time IsNot Nothing AndAlso difference IsNot Nothing AndAlso
                    expected.TryGetValue(CDbl(time), expectedDifference) AndAlso expectedDifference = CDbl(difference) Then
                    ' Native fixed-time output has only the subtracted tail and no statistic.
                    ' At this scale one CDF rounding error can exceed relative agreement.
                    Dim reliable = pValue IsNot Nothing AndAlso CDbl(pValue) >= Binary64UnitRoundoff / RelativeTailAgreement AndAlso CDbl(pValue) <= 1
                    verified(CDbl(time)) = {time, difference, If(reliable, pValue, Nothing)}
                End If
            Next
            If verified.Count > 0 Then
                ReDim body(verified.Count - 1, 2)
                Dim row = 0
                For Each entry In verified.OrderBy(Function(item) item.Key)
                    For column = 0 To 2
                        body(row, column) = entry.Value(column)
                    Next
                    row += 1
                Next
            End If
            If verified.Count <> points.GetLength(0) OrElse expected.Count <> verified.Count OrElse
                verified.Values.Any(Function(row) row(2) Is Nothing) Then
                Warn(warnings, "fixed-time.partial", "Native fixed-time rows were omitted when the result did not match the supported post-event time or difference, or a probability was unavailable.")
            End If
        End If
        If body Is Nothing Then Warn(warnings, "fixed-time.unavailable", If(stratified,
            "Fixed-time curve comparisons are unstratified and are withheld when strata are selected.",
            "No complete and supported set of native fixed-time comparisons is available."))
        Dim title = $"Survival difference ({groups(0).First().strGroup} vs {groups(1).First().strGroup})"
        Dim table = CreateTable("Comparison of curves at fixed time points", {"Time", title, "Two-sided p-value"}, body)
        If body IsNot Nothing Then table.AddPvalueToFormat(3)
        Return table
    End Function

    Private Shared Function EligibleFixedTimes(detail As Object(), groups As IGrouping(Of Integer, SurvivalRecord)()) As Dictionary(Of Double, Double)
        Dim left = DirectCast(detail(0), List(Of SurvivalTableRecord))
        Dim right = DirectCast(detail(1), List(Of SurvivalTableRecord))
        Dim endTime = groups.Min(Function(group) group.Max(Function(record) record.Time))
        Dim events = groups.SelectMany(Function(group) group).Where(Function(record) record.Censorship = 1 AndAlso record.Time <= endTime).
            Select(Function(record) record.Time).Distinct().OrderBy(Function(time) time)
        Dim eligible As New Dictionary(Of Double, Double)
        Dim i = -1, j = -1
        For Each time In events
            While i + 1 < left.Count AndAlso left(i + 1).Time <= time
                i += 1
            End While
            While j + 1 < right.Count AndAlso right(j + 1).Time <= time
                j += 1
            End While
            If i >= 0 AndAlso j >= 0 AndAlso left(i).Prob > 0 AndAlso left(i).Prob < 1 AndAlso left(i).SE > 0 AndAlso
                right(j).Prob > 0 AndAlso right(j).Prob < 1 AndAlso right(j).SE > 0 Then eligible.Add(time, left(i).Prob - right(j).Prob)
        Next
        Return eligible
    End Function

    Private Shared Function DetailTable(detail As Object(), groups As IGrouping(Of Integer, SurvivalRecord)(), alpha As Double) As ResultTable
        Dim rows As New List(Of Object())
        For i = 0 To detail.Length - 1
            Dim eventsByTime = groups(i).GroupBy(Function(record) record.Time).
                ToDictionary(Function(instant) instant.Key, Function(instant) (Total:=instant.Count(), Events:=instant.Count(Function(record) record.Censorship = 1)))
            For Each point In DirectCast(detail(i), List(Of SurvivalTableRecord))
                Dim counts = eventsByTime(point.Time)
                Dim limits = point.Prob > 0 AndAlso point.Prob < 1
                rows.Add(New Object() {point.Time, point.strGroup, point.AtRisk, counts.Events, counts.Total - counts.Events,
                    Number(point.Prob), If(limits OrElse point.Prob = 1.0R, Number(point.SE), Nothing),
                    If(limits, Number(point.ProbCILL), Nothing), If(limits, Number(point.ProbCIUL), Nothing)})
            Next
        Next
        Dim body(rows.Count - 1, 8) As Object
        For i = 0 To rows.Count - 1
            For column = 0 To 8
                body(i, column) = rows(i)(column)
            Next
        Next
        Dim confidence = ConfidenceLabel(alpha)
        Return CreateTable("Survival curve table", {"Time", "Group", "At risk", "Events", "Censored", "Survival", "SE",
            confidence & " lower", confidence & " upper"}, body)
    End Function

    Private Shared Function CreateTable(title As String, headers As String(), body As Object(,)) As ResultTable
        Dim table As New ResultTable
        table.AddTitle(title)
        table.AddHeaderTopRow(headers)
        If body IsNot Nothing Then table.SetBody(body)
        Return table
    End Function

    Private Shared Function ConfidenceLabel(alpha As Double) As String
        Return (100.0R * (1.0R - alpha)).ToString("0.##", CultureInfo.InvariantCulture) & "%"
    End Function

    Private Shared Function Number(value As Object) As Object
        If value Is Nothing Then Return Nothing
        Dim numberValue = CDbl(value)
        Return If(SurvivalWorkflowPolicy.Finite(numberValue), CObj(numberValue), Nothing)
    End Function

    Private Shared Function PositiveNumber(value As Double?) As Object
        If Not value.HasValue OrElse value.GetValueOrDefault() <= 0 Then Return Nothing
        Return Number(value.GetValueOrDefault())
    End Function

    Private Shared Function ValidStatistic(test As TestResult) As Object
        If test Is Nothing OrElse test.TestStatistics1 < 0 Then Return Nothing
        Return Number(test.TestStatistics1)
    End Function

    Private Shared Function ValidPValue(test As TestResult, degreesOfFreedom As Integer) As Object
        If test Is Nothing OrElse test.Pvalue <= 0 OrElse test.Pvalue > 1 Then Return Nothing
        Dim reference = nonparametric.BlockedChiSquareTail.Survival(test.TestStatistics1, degreesOfFreedom)
        ' Verify the legacy 1 - CDF tail without replacing the reported value.
        If Not SurvivalWorkflowPolicy.Finite(reference) OrElse reference <= 0 OrElse
            Math.Abs(test.Pvalue - reference) / reference > RelativeTailAgreement Then Return Nothing
        Return Number(test.Pvalue)
    End Function

    Private Shared Sub Warn(warnings As List(Of AnalysisWarning), code As String, message As String)
        warnings.Add(New AnalysisWarning("survival." & code, message))
    End Sub
End Class
