Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.StatisticalProcessControl

''' <summary>Compiles a complete worksheet rectangle into the same Core request families used on Windows.</summary>
Public NotInheritable Class SpcWorksheetApplicationService
    Private Sub New()
    End Sub

    Public Shared Function IsMultivariate(chart As SpcChartType) As Boolean
        Select Case chart
            Case SpcChartType.HotellingT2, SpcChartType.GeneralizedVariance, SpcChartType.PcaT2,
                 SpcChartType.PcaQ, SpcChartType.Mewma, SpcChartType.Mcusum
                Return True
            Case Else
                Return False
        End Select
    End Function

    Public Shared Function Run(input As SpreadsheetRangeData, options As SpcWorksheetOptions,
                               Optional cancellation As CancellationToken = Nothing) As OutputDocument
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        Dim selected = options.Copy()
        Try
            Dim source As New Source(input, selected, cancellation)
            Dim report As New SpcWorksheetReport(source.Frame, selected, cancellation)
            Dim cancel As Func(Of Boolean) = Function() cancellation.IsCancellationRequested
            If IsMultivariate(selected.Chart) Then
                report.AddMultivariate(SpcMultivariate.Fit(source.MultivariateRequest(), cancel))
            Else
                Dim request = source.UnivariateRequest()
                Dim fit = SpcEngine.Fit(request, cancel)
                report.AddUnivariate(fit)
                If selected.IncludeCapability Then report.AddCapability(fit, source.Values, source.Map)
            End If
            report.AddSourceRows(source.Map, source.Values)
            source.AppendExclusions(report)
            cancellation.ThrowIfCancellationRequested()
            Return report.Document()
        Catch ex As SpreadsheetInputValidationException
            Throw
        Catch ex As ArgumentException
            Throw Fault("settings", If(IsSlovak(selected), SpcWorksheetReportText.FaultText(ex, False), ex.Message), "options")
        Catch ex As InvalidOperationException
            Throw Fault("fit", If(IsSlovak(selected), SpcWorksheetReportText.FaultText(ex, True), ex.Message), "chart")
        End Try
    End Function

    Public Shared Function Validate(input As SpreadsheetRangeData, options As SpcWorksheetOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        Dim selected = options.Copy()
        Try
            Dim source As New Source(input, selected, cancellation)
            If IsMultivariate(selected.Chart) Then
                source.MultivariateRequest()
            Else
                source.UnivariateRequest()
            End If
            Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
        Catch ex As SpreadsheetInputValidationException
            Return ex.Report
        Catch ex As ArgumentException
            Return Fault("settings", If(IsSlovak(selected), SpcWorksheetReportText.FaultText(ex, False), ex.Message), "options").Report
        End Try
    End Function

    Friend Shared Function IsSlovak(options As SpcWorksheetOptions) As Boolean
        Return If(options.Culture, String.Empty).StartsWith("sk", StringComparison.OrdinalIgnoreCase)
    End Function

    Private Shared Function Fault(code As String, message As String, field As String,
                                  Optional cell As SpreadsheetFrameCell = Nothing,
                                  Optional slovakLocation As Boolean = False) As SpreadsheetInputValidationException
        Dim issue As SpreadsheetValidationIssue
        If cell Is Nothing Then
            issue = New SpreadsheetValidationIssue("spc-" & code, SpreadsheetValidationSeverity.Error, message, field)
        Else
            Dim location = If(slovakLocation, " Riadok hárka {0}, stĺpec {1}.", " Worksheet row {0}, column {1}.")
            issue = New SpreadsheetValidationIssue("spc-" & code, SpreadsheetValidationSeverity.Error,
                                                   message & String.Format(CultureInfo.InvariantCulture, location, cell.WorksheetRow, cell.WorksheetColumn), field,
                                                   cell.SelectedRow, cell.SelectedColumn, cell.WorksheetRow, cell.WorksheetColumn)
        End If
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({issue}))
    End Function

    Private NotInheritable Class Source
        Private ReadOnly options As SpcWorksheetOptions
        Private ReadOnly cancellation As CancellationToken
        Private ReadOnly multivariate As Boolean
        Private ReadOnly attributeChart As Boolean
        Private ReadOnly grouped As Boolean
        Private ReadOnly usesDenominator As Boolean
        Private ReadOnly layout As SpcDataLayout
        Private ReadOnly names As String()
        Private ReadOnly rows As Integer()
        Private ReadOnly ids As String()
        Private ReadOnly labels As String()
        Private ReadOnly sequences As Double()
        Private ReadOnly stages As String()
        Private ReadOnly phases As String()
        Private ReadOnly denominators As Double()
        Private ReadOnly exclusions As SpcExclusionDefinition()
        Public ReadOnly Frame As SpreadsheetRectangularDataFrameInput
        Public ReadOnly Map As SpcSourcePointMap
        Public ReadOnly Values As Double(,)

        Public Sub New(input As SpreadsheetRangeData, selected As SpcWorksheetOptions, token As CancellationToken)
            options = selected
            cancellation = token
            cancellation.ThrowIfCancellationRequested()
            If input Is Nothing OrElse CLng(input.RowCount) * input.ColumnCount > 250000L Then
                Throw Fault("source", T("Capture a complete worksheet range within 250,000 cells.", "Vyberte úplný rozsah do 250 000 buniek."), "range")
            End If
            Dim captured = RectangularCategoricalParsers.ParseDataFrame(input,
                New SpreadsheetDataFrameParseOptions With {.Header = options.Header, .RejectDuplicateNames = False}, cancellation)
            If Not captured.Success Then Throw New SpreadsheetInputValidationException(captured.Validation)
            Frame = captured.Data
            If Frame.RowCount = 0 OrElse Frame.Cell(0, 0).WorksheetRow <= 0 OrElse Frame.Cell(0, 0).WorksheetColumn <= 0 Then
                Throw Fault("source", T("Select worksheet data with known cell addresses.", "Vyberte údaje na hárku so známymi adresami buniek."), "range")
            End If
            multivariate = IsMultivariate(options.Chart)
            If Not multivariate AndAlso Not SpcEngine.IsImplemented(options.Chart) Then
                Throw Fault("chart", T("Choose an implemented control chart.", "Vyberte dostupný regulačný diagram."), "chart")
            End If
            If multivariate AndAlso options.ParameterSource = SpcParameterSource.DefinedByStage Then
                Throw Fault("parameter-source", T("Choose Phase I estimation or a supplied historical model.", "Vyberte odhad z fázy I alebo zadajte historický model."), "parameter-source")
            End If
            attributeChart = SpcRequestPreparation.IsAttributeChart(options.Chart)
            usesDenominator = options.Chart = SpcChartType.PChart OrElse options.Chart = SpcChartType.NpChart OrElse options.Chart = SpcChartType.UChart
            grouped = If(multivariate, options.SubgroupColumn > 0, SpcRequestPreparation.IsSubgroupChart(options.Chart) AndAlso options.Stacked)
            layout = If(attributeChart, SpcDataLayout.AggregatedCounts, If(grouped, SpcDataLayout.StackedObservations,
                If(SpcRequestPreparation.IsSubgroupChart(options.Chart), SpcDataLayout.WideSubgroups, SpcDataLayout.IndividualSequence)))
            If options.IncludeCapability AndAlso (multivariate OrElse SpcRequestPreparation.IsTimeWeightedChart(options.Chart) OrElse
                                                   options.Chart = SpcChartType.MovingRange) Then
                Throw Fault("capability-chart", T("Choose an individuals, subgroup, or attribute chart for capability.",
                    "Pre spôsobilosť vyberte graf jednotlivých hodnôt, podskupín alebo atribútov."), "capability")
            End If
            Dim columns = CheckRoles()
            names = columns.Select(Function(column) Frame.Columns(column).Name).ToArray()
            If multivariate AndAlso names.Distinct(StringComparer.OrdinalIgnoreCase).Count() <> names.Length Then
                Throw Fault("variable-labels", T("Give the selected variables distinct headings.", "Vybraným premenným priraďte rôzne hlavičky."), "measurements")
            End If

            rows = Enumerable.Range(0, Frame.RowCount).Select(Function(row) Frame.Cell(row, 0).WorksheetRow).ToArray()
            Values = New Double(Frame.RowCount - 1, columns.Length - 1) {}
            For row = 0 To Frame.RowCount - 1
                cancellation.ThrowIfCancellationRequested()
                For j = 0 To columns.Length - 1
                    Values(row, j) = Number(Frame.Cell(row, columns(j)), options.Missing <> SpcMissingValuePolicy.Reject, "measurements")
                Next
            Next
            If grouped Then ids = TextColumn(options.SubgroupColumn, "subgroup", True)
            labels = TextColumn(options.LabelColumn, "label")
            stages = TextColumn(options.StageColumn, "stage", True)
            phases = TextColumn(options.PhaseColumn, "phase", True)
            If phases IsNot Nothing Then
                For row = 0 To phases.Length - 1
                    Try
                        SpcPhaseStagePolicy.ParsePhaseText(phases(row))
                    Catch ex As ArgumentException
                        Throw CellFault("phase", T("Enter I or II for the phase.", "Pre fázu zadajte I alebo II."), "phase", Frame.Cell(row, options.PhaseColumn - 1))
                    End Try
                Next
            End If
            sequences = NumberColumn(options.SequenceColumn, "sequence", True)
            denominators = NumberColumn(options.DenominatorColumn, "denominator", options.Missing <> SpcMissingValuePolicy.Reject)
            If attributeChart Then CheckAttributes(columns(0))
            Map = SpcInputPointPolicy.FromRows(layout, rows, ids)
            exclusions = ResolveExclusions()
            CheckCapacity()
        End Sub

        Private Function CheckRoles() As Integer()
            Dim compatibility = If(multivariate, SpcMultivariateRequestPolicy.Compatibility(options.Chart), Nothing)
            If (Not grouped AndAlso options.SubgroupColumn <> 0) OrElse
                (grouped AndAlso options.SubgroupColumn <= 0) OrElse
                (multivariate AndAlso ((grouped AndAlso Not compatibility.AllowsSubgroups) OrElse
                                       (Not grouped AndAlso compatibility.RequiresSubgroups))) Then
                Throw Fault("subgroup-role", T("Check whether this layout and chart require a subgroup column.", "Skontrolujte, či rozloženie a graf vyžadujú stĺpec podskupín."), "subgroup")
            End If
            If usesDenominator <> (options.DenominatorColumn > 0) Then
                Throw Fault("denominator-role", T("Provide a sample-size or exposure column for the selected chart.", "Pre vybraný graf uveďte stĺpec veľkosti vzorky alebo expozície."), "denominator")
            End If
            If options.ExclusionColumn = 0 AndAlso options.ExclusionScopeColumn = 0 AndAlso options.ExclusionReasonColumn <> 0 Then
                Throw Fault("exclusion-role", T("Select an exclusion indicator or scope column first.", "Najprv vyberte stĺpec príznaku alebo rozsahu vylúčenia."), "exclusions")
            End If
            If options.LastPhaseIPoint.HasValue AndAlso (options.StageColumn <> 0 OrElse options.PhaseColumn <> 0) Then
                Throw Fault("phase-role", T("Use phase and stage columns or a last Phase I point.", "Použite stĺpce fázy a etapy alebo posledný bod fázy I."), "phase")
            End If
            If options.UseSequenceAxis AndAlso options.SequenceColumn = 0 Then
                Throw Fault("sequence-role", T("Select the numeric sequence column for this axis.", "Pre túto os vyberte číselný stĺpec poradia."), "sequence")
            End If
            If options.StageDefinitions IsNot Nothing AndAlso options.StageDefinitions.Length > 0 AndAlso
               (options.StageColumn <> 0 OrElse options.PhaseColumn <> 0 OrElse options.LastPhaseIPoint.HasValue) Then
                Throw Fault("stage-role", T("Use one stage setup: manual stages, worksheet columns, or a Phase I endpoint.",
                    "Použite jeden spôsob určenia etáp: ručne, stĺpcami hárka alebo koncom fázy I."), "stages")
            End If
            Dim auxiliary = {options.SubgroupColumn, options.LabelColumn, options.SequenceColumn, options.StageColumn,
                options.PhaseColumn, options.ExclusionColumn, options.ExclusionScopeColumn, options.ExclusionReasonColumn, options.DenominatorColumn}
            Dim oneMeasurement = Not multivariate AndAlso layout <> SpcDataLayout.WideSubgroups
            Dim active As New HashSet(Of Integer)
            For Each role In auxiliary
                If role = 0 Then Continue For
                AddRole(role, active)
            Next
            Dim columns = options.MeasurementColumns
            If columns Is Nothing Then
                Dim remaining = Enumerable.Range(1, Frame.ColumnCount).Where(Function(index) Not active.Contains(index))
                columns = If(oneMeasurement, remaining.Take(1), remaining).ToArray()
            End If
            If columns.Length < If(multivariate OrElse layout = SpcDataLayout.WideSubgroups, 2, 1) OrElse (oneMeasurement AndAlso columns.Length <> 1) Then
                Throw Fault("measurement-roles", T("Select the required number of measurement columns for this chart.", "Vyberte počet meracích stĺpcov potrebný pre tento graf."), "measurements")
            End If
            For Each column In columns
                AddRole(column, active)
            Next
            Return columns.Select(Function(column) column - 1).ToArray()
        End Function

        Private Sub AddRole(column As Integer, active As HashSet(Of Integer))
            If column < 1 OrElse column > Frame.ColumnCount OrElse Not active.Add(column) Then
                Throw Fault("column-role", T("Use distinct column numbers within the selected range.", "Použite rôzne čísla stĺpcov vo vybranom rozsahu."), "columns")
            End If
        End Sub

        Private Sub CheckCapacity()
            ' Report projections retain source rows, diagnostics, and chart values. Bound them before fitting.
            Dim width = Values.GetLength(1)
            Dim chartPoints = Map.PointCount
            Dim panelCount = If(options.Chart = SpcChartType.IndividualsMovingRange OrElse options.Chart = SpcChartType.XBarR OrElse
                                options.Chart = SpcChartType.XBarS OrElse options.Chart = SpcChartType.Cusum, 2, 1)
            Dim ruleCount = If(options.RulePreset = SpcRulePreset.Custom, If(options.CustomRules?.Length, 0),
                If(options.RulePreset = SpcRulePreset.None, 0, If(options.RulePreset = SpcRulePreset.RuleOneOnly, 1, 8)))
            Dim predicted = 55L * chartPoints * panelCount + 4L * rows.Length
            If options.ExclusionScopeColumn > 0 Then predicted += 7L * exclusions.Length
            If multivariate Then
                predicted += (16L + 6L * width) * chartPoints + 10L * width * width
                If width > 64 OrElse CLng(rows.Length) * width * width > 50000000L Then predicted = Long.MaxValue
            Else
                predicted += 13L * ruleCount * chartPoints * panelCount
            End If
            If predicted > 450000L Then
                Throw Fault("capacity", T("The complete report exceeds the control chart capacity. Select a smaller complete series or fewer variables.",
                                         "Úplný výstup prekračuje kapacitu diagramu. Vyberte menšiu úplnú sériu alebo menej premenných."), "range")
            End If
        End Sub

        Private Sub CheckAttributes(countColumn As Integer)
            For row = 0 To Frame.RowCount - 1
                Dim count = Values(row, 0)
                If Not Double.IsNaN(count) AndAlso (count < 0 OrElse count <> Math.Truncate(count) OrElse count > Integer.MaxValue) Then
                    Throw CellFault("count", T("Enter a nonnegative whole count.", "Zadajte nezáporný celý počet."), "counts", Frame.Cell(row, countColumn))
                End If
                If Not usesDenominator OrElse Double.IsNaN(denominators(row)) Then Continue For
                Dim denominator = denominators(row)
                If denominator <= 0 OrElse (options.Chart <> SpcChartType.UChart AndAlso
                    (denominator <> Math.Truncate(denominator) OrElse denominator > Integer.MaxValue OrElse count > denominator)) Then
                    Throw CellFault("denominator", T("Use positive exposure or a positive whole sample size no smaller than the count.",
                                                "Použite kladnú expozíciu alebo kladnú celú veľkosť vzorky aspoň rovnú počtu."),
                                "denominator", Frame.Cell(row, options.DenominatorColumn - 1))
                End If
            Next
        End Sub

        Public Function UnivariateRequest() As SpcFitRequest
            Dim counts As Double() = Nothing
            If attributeChart Then counts = Enumerable.Range(0, rows.Length).Select(Function(row) Values(row, 0)).ToArray()
            Dim data As New SpcInputData(layout, measurements:=If(attributeChart, Nothing, Values), counts:=counts,
                sampleSizes:=If(options.Chart = SpcChartType.UChart, Nothing, denominators),
                exposures:=If(options.Chart = SpcChartType.UChart, denominators, Nothing),
                subgroupIds:=ids, labels:=labels, sequenceValues:=sequences, sourceRowIndices:=rows,
                measurementColumnNames:=If(attributeChart, Nothing, names))
            Dim stageDefinitions = SpcPhaseStagePolicy.FinishManual(
                StageRows().Select(Function(row) SpcPhaseStagePolicy.Manual(row, Map.PointCount)), options.ParameterSource)
            Dim ruleRows As SpcRuleDefinition() = Nothing
            If options.RulePreset = SpcRulePreset.Custom AndAlso Not SpcRequestPreparation.IsTimeWeightedChart(options.Chart) Then
                If options.CustomRules Is Nothing OrElse options.CustomRules.Any(Function(rule) rule Is Nothing) Then
                    Throw Fault("rules", T("Add a complete custom rule.", "Pridajte úplné vlastné pravidlo."), "rules")
                End If
                ruleRows = SpcRuleRequest.FinishCustom(options.CustomRules.Select(Function(rule) rule.ToCore()), False)
            End If
            Dim limits As New SpcLimitRequest(options.ParameterSource, options.LimitMethod, options.SigmaMultiplier, options.Estimator,
                                               options.NaturalLimits, options.MovingRangeLength, options.BiasCorrection)
            Dim rules As New SpcRuleRequest(options.RulePreset, options.RulePhaseScope, options.Gap, options.Marking, ruleRows)
            Dim analysis = SpcRequestPreparation.Analysis(options.Missing, limits, rules, options.Chart, stageDefinitions, exclusions)
            Dim historical = History(stageDefinitions)
            Dim specs As SpcSpecificationLimits = Nothing
            If options.IncludeCapability AndAlso Not attributeChart AndAlso Not options.LowerSpecification.HasValue AndAlso Not options.UpperSpecification.HasValue Then
                Throw Fault("specification", T("Capability requires a lower or upper specification limit.",
                                               "Spôsobilosť vyžaduje dolnú alebo hornú špecifikačnú medzu."), "specifications")
            End If
            If options.LowerSpecification.HasValue OrElse options.UpperSpecification.HasValue OrElse options.Target.HasValue Then
                specs = New SpcSpecificationLimits(lowerSpecificationLimit:=options.LowerSpecification,
                    target:=options.Target, upperSpecificationLimit:=options.UpperSpecification)
            End If
            Dim parameters As SpcChartParameters = Nothing
            Select Case options.Chart
                Case SpcChartType.Cusum
                    parameters = New SpcChartParameters(cusumReferenceValue:=options.ReferenceValue,
                        cusumDecisionInterval:=options.DecisionInterval, headStart:=options.HeadStart)
                Case SpcChartType.Ewma
                    parameters = New SpcChartParameters(ewmaLambda:=options.Lambda, useSteadyStateLimits:=options.SteadyState)
                Case SpcChartType.MovingAverage
                    parameters = New SpcChartParameters(movingAverageSpan:=options.MovingAverageSpan, useSteadyStateLimits:=options.SteadyState)
            End Select
            Return SpcRequestPreparation.Create(options.Chart, data, analysis, historical, specs, parameters,
                T("Control Charts", "Regulačné diagramy"), Nothing, Nothing)
        End Function

        Private Function History(definitions As SpcStageDefinition()) As SpcHistoricalParameters()
            Dim selected = New List(Of SpcHistoricalParameters)
            Dim defaultHistory = options.Historical
            If defaultHistory IsNot Nothing Then
                Dim parameter = SpcRequestPreparation.HistoricalRow(String.Empty, defaultHistory.Mean, defaultHistory.Sigma,
                    defaultHistory.Proportion, defaultHistory.MeanCount, defaultHistory.MeanRate)
                If parameter IsNot Nothing Then selected.Add(parameter)
            End If
            If options.HistoricalStages IsNot Nothing Then
                Dim available = definitions.Where(Function(stage) stage.LimitMode = SpcStageLimitMode.UseHistoricalParameters).
                    Select(Function(stage) stage.StageId).ToArray()
                For Each h In options.HistoricalStages
                    Dim id = If(h?.StageId, String.Empty).Trim()
                    If Not available.Contains(id, StringComparer.OrdinalIgnoreCase) Then
                        Throw Fault("history-stage", T("Enter a defined stage ID that uses historical limits.",
                            "Zadajte ID existujúcej etapy, ktorá používa historické medze."), "historical")
                    End If
                    selected.Add(SpcRequestPreparation.HistoricalRow(id, h.Mean, h.Sigma, h.Proportion, h.MeanCount, h.MeanRate))
                Next
            End If
            If selected.Count = 0 AndAlso (options.ParameterSource = SpcParameterSource.UseHistoricalParameters OrElse
                definitions.Any(Function(stage) stage.LimitMode = SpcStageLimitMode.UseHistoricalParameters)) Then
                Throw Fault("history", T("Enter historical process parameters.", "Zadajte historické parametre procesu."), "historical")
            End If
            Return selected.ToArray()
        End Function

        Public Function MultivariateRequest() As SpcMultivariateRequest
            Dim source = If(options.ParameterSource = SpcParameterSource.UseHistoricalParameters,
                SpcMultivariateModelSource.UseHistoricalParameters, SpcMultivariateModelSource.EstimateFromPhaseI)
            Dim historicalMean As Double() = Nothing
            Dim covariance As Double(,) = Nothing
            If source = SpcMultivariateModelSource.UseHistoricalParameters Then
                historicalMean = options.HistoricalMean
                Dim size = names.Length
                If options.Chart = SpcChartType.GeneralizedVariance AndAlso historicalMean?.Length = 0 Then historicalMean = Nothing
                Dim needsMean = options.Chart <> SpcChartType.GeneralizedVariance
                If (historicalMean Is Nothing AndAlso needsMean) OrElse (historicalMean IsNot Nothing AndAlso historicalMean.Length <> size) OrElse
                    options.HistoricalCovariance Is Nothing OrElse options.HistoricalCovariance.Length <> size OrElse
                    options.HistoricalCovariance.Any(Function(row) row Is Nothing OrElse row.Length <> size) Then
                    Throw Fault("historical-shape", T("Match the mean vector and square covariance matrix to the ordered variables.",
                                                     "Zlaďte vektor priemerov a štvorcovú kovariančnú maticu s poradím premenných."), "historical")
                End If
                ReDim covariance(size - 1, size - 1)
                For row = 0 To size - 1
                    For column = 0 To size - 1
                        covariance(row, column) = options.HistoricalCovariance(row)(column)
                    Next
                Next
            End If
            Dim model As New SpcMultivariateModelIntent(names, source, historicalMean, covariance)
            Dim settings As New SpcMultivariateOptions(missingValuePolicy:=options.Missing, controlLimitAlpha:=options.ControlAlpha,
                useLowerHotellingLimit:=options.LowerHotellingLimit, covarianceRegularization:=options.CovarianceRidge,
                allowPseudoInverse:=options.AllowPseudoInverse, pcaUseCorrelationMatrix:=options.PcaUseCorrelation,
                pcaComponentCount:=options.PcaComponentCount, pcaCumulativeVariance:=options.PcaCumulativeVariance,
                mewmaLambda:=options.Lambda, mewmaControlLimit:=options.MewmaLimit, mcusumReferenceValue:=options.ReferenceValue,
                mcusumDecisionInterval:=options.McusumInterval, generalizedVarianceSigmaMultiplier:=options.GvMultiplier,
                resetAtStageBoundary:=options.ResetAtStageBoundary, resetAtPhaseBoundary:=options.ResetAtPhaseBoundary,
                resetAfterSignal:=options.ResetAfterSignal, requestLabel:=T("Multivariate Control Charts", "Viacrozmerné regulačné diagramy"),
                sequenceGapBehavior:=options.Gap)
            Dim pointMap = SpcMultivariatePointMapPolicy.FromRows(rows, grouped, ids)
            Dim stageBuilder As New SpcMultivariateStageBuilder(Map.PointCount)
            For Each row In StageRows()
                stageBuilder.BeginStage(row.StageId)
                stageBuilder.ValidateRange(row.StageId, row.FirstPoint, row.LastPoint)
                stageBuilder.Assign(row.StageId, row.FirstPoint, row.LastPoint, row.Phase)
            Next
            Dim exclusionBuilder As New SpcMultivariateExclusionBuilder(Map.PointCount)
            For Each item In exclusions
                exclusionBuilder.IncludeScope(item.PointIndex, item.Scope)
                exclusionBuilder.IncludeReason(item.PointIndex, item.Reason)
            Next
            Dim metadata = pointMap.Expand(stageBuilder.Finish(), exclusionBuilder.Finish())
            Dim pointLabels = labels
            Dim order = sequences
            If grouped Then pointMap.NormalizeGroupedMetadata(pointLabels, order)
            Return SpcMultivariateRequestPolicy.Create(options.Chart, Values, model, settings, ids, pointLabels,
                metadata.Phases.ToArray(), metadata.StageIds.ToArray(), order, rows, metadata.ExclusionScopes.ToArray(),
                metadata.ExclusionReasons.ToArray())
        End Function

        Private Function StageRows() As IEnumerable(Of SpcStageRowIntent)
            If options.StageDefinitions IsNot Nothing AndAlso options.StageDefinitions.Length > 0 Then
                If options.StageDefinitions.Any(Function(stage) stage Is Nothing) Then
                    Throw Fault("manual-stages", T("Complete every manual stage row.", "Vyplňte každý riadok ručného nastavenia etáp."), "stages")
                End If
                Return options.StageDefinitions.Select(Function(stage) stage.ToIntent())
            End If
            If phases IsNot Nothing OrElse stages IsNot Nothing Then
                Return SpcPhaseStagePolicy.ImportedRows(SpcPhaseStagePolicy.Collapse(Map, stages, phases), options.ParameterSource)
            End If
            If options.LastPhaseIPoint.HasValue Then Return SpcPhaseStagePolicy.Quick(Map.PointCount, False, options.LastPhaseIPoint.Value, options.ParameterSource)
            Return Array.Empty(Of SpcStageRowIntent)()
        End Function

        Public Sub AppendExclusions(report As SpcWorksheetReport)
            If options.ExclusionScopeColumn > 0 AndAlso exclusions.Length > 0 Then
                report.AddPointExclusions(Map, exclusions, StageRows().ToArray())
            End If
        End Sub

        Private Function ResolveExclusions() As SpcExclusionDefinition()
            If options.ExclusionColumn = 0 AndAlso options.ExclusionScopeColumn = 0 Then Return Array.Empty(Of SpcExclusionDefinition)()
            Dim flags(Frame.RowCount - 1) As Boolean
            Dim scopes(Map.PointCount - 1) As SpcExclusionScope
            Dim firstFalse(Map.PointCount - 1) As SpreadsheetFrameCell
            For row = 0 To flags.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim point = Map.PointIndexByRow(row)
                Dim indicator = If(options.ExclusionColumn > 0, Frame.Cell(row, options.ExclusionColumn - 1), Nothing)
                Dim flag As Boolean? = If(indicator Is Nothing, Nothing, ReadIndicator(indicator))
                If flag.HasValue AndAlso Not flag.Value AndAlso firstFalse(point) Is Nothing Then firstFalse(point) = indicator
                flags(row) = flag.GetValueOrDefault()
                If options.ExclusionScopeColumn = 0 Then Continue For
                Dim cell = Frame.Cell(row, options.ExclusionScopeColumn - 1)
                Dim scope = ReadScope(cell)
                If scope = SpcExclusionScope.None Then Continue For
                If scopes(point) <> SpcExclusionScope.None AndAlso scopes(point) <> scope Then
                    Throw CellFault("exclusion-scope-conflict", T("Use one explicit exclusion scope per point or subgroup.",
                        "Pre každý bod alebo podskupinu použite jeden výslovný rozsah vylúčenia."), "exclusion-scope", cell)
                End If
                scopes(point) = scope
                flags(row) = True
            Next
            For point = 0 To scopes.Length - 1
                If scopes(point) <> SpcExclusionScope.None AndAlso firstFalse(point) IsNot Nothing Then
                    Throw CellFault("exclusion-indicator-conflict", T("A false indicator conflicts with the explicit scope for this point or subgroup.",
                        "Záporný príznak je v rozpore s výslovným rozsahom vylúčenia tohto bodu alebo podskupiny."), "exclusion", firstFalse(point))
                End If
            Next
            Dim imported = SpcExclusionPolicy.Import(Map, flags, TextColumn(options.ExclusionReasonColumn, "exclusion-reason"))
            Return imported.Select(Function(item)
                                       Dim point = item.DisplayPoint - 1
                                       Dim scope = scopes(point)
                                       Return New SpcExclusionDefinition(point, If(scope = SpcExclusionScope.None, options.ExclusionScope, scope), item.Reason)
                                   End Function).ToArray()
        End Function

        Private Function ReadIndicator(cell As SpreadsheetFrameCell) As Boolean?
            Select Case cell.Kind
                Case SpreadsheetCellKind.Blank
                    Return Nothing
                Case SpreadsheetCellKind.Bool
                    Return cell.BooleanValue
                Case SpreadsheetCellKind.Number
                    If cell.NumberValue = 0 OrElse cell.NumberValue = 1 Then Return cell.NumberValue = 1
                Case SpreadsheetCellKind.Text
                    Select Case cell.TextValue.Trim().ToUpperInvariant()
                        Case "" : Return Nothing
                        Case "NO", "FALSE", "0", "NIE" : Return False
                        Case "YES", "TRUE", "1", "ÁNO", "ANO" : Return True
                    End Select
                Case SpreadsheetCellKind.CellError
                    Throw ErrorCell(cell, "exclusion")
            End Select
            Throw CellFault("exclusion-indicator", T("Use true/false or 1/0 for exclusions.", "Pre vylúčenie použite pravda/nepravda alebo 1/0."), "exclusion", cell)
        End Function

        Private Function ReadScope(cell As SpreadsheetFrameCell) As SpcExclusionScope
            If cell.Kind = SpreadsheetCellKind.CellError Then Throw ErrorCell(cell, "exclusion-scope")
            If cell.Kind = SpreadsheetCellKind.Blank Then Return SpcExclusionScope.None
            If cell.Kind = SpreadsheetCellKind.Text Then
                Select Case cell.TextValue.Trim().ToUpperInvariant()
                    Case "" : Return SpcExclusionScope.None
                    Case "ESTIMATION", "ODHAD" : Return SpcExclusionScope.ParameterEstimation
                    Case "RULES", "PRAVIDLÁ", "PRAVIDLA" : Return SpcExclusionScope.RuleEvaluation
                    Case "BOTH", "OBOJE" : Return SpcExclusionScope.EstimationAndRules
                End Select
            End If
            Throw CellFault("exclusion-scope", T("Enter estimation, rules or both, or leave this cell blank.",
                "Zadajte odhad, pravidlá alebo oboje, prípadne nechajte bunku prázdnu."), "exclusion-scope", cell)
        End Function

        Private Function TextColumn(column As Integer, field As String, Optional required As Boolean = False) As String()
            If column <= 0 Then Return Nothing
            Dim result(Frame.RowCount - 1) As String
            For row = 0 To result.Length - 1
                Dim cell = Frame.Cell(row, column - 1)
                If cell.Kind = SpreadsheetCellKind.CellError Then Throw ErrorCell(cell, field)
                result(row) = CorrespondenceApplicationService.CellText(cell)
                If required AndAlso String.IsNullOrWhiteSpace(result(row)) Then
                    Throw CellFault("required-cell", T("Enter a value for this column.", "Zadajte hodnotu do tohto stĺpca."), field, cell)
                End If
            Next
            Return result
        End Function

        Private Function NumberColumn(column As Integer, field As String, missingAllowed As Boolean) As Double()
            If column <= 0 Then Return Nothing
            Dim result(Frame.RowCount - 1) As Double
            For row = 0 To result.Length - 1
                result(row) = Number(Frame.Cell(row, column - 1), missingAllowed, field)
            Next
            Return result
        End Function

        Private Function Number(cell As SpreadsheetFrameCell, missingAllowed As Boolean, field As String) As Double
            If cell.Kind = SpreadsheetCellKind.CellError Then Throw ErrorCell(cell, field)
            If cell.Kind = SpreadsheetCellKind.Number Then Return cell.NumberValue
            If missingAllowed AndAlso (cell.Kind = SpreadsheetCellKind.Blank OrElse
                                       (cell.Kind = SpreadsheetCellKind.Text AndAlso String.IsNullOrWhiteSpace(cell.TextValue))) Then Return Double.NaN
            Throw CellFault("numeric-cell", T("Enter a finite number in this cell.", "Do bunky zadajte konečné číslo."), field, cell)
        End Function

        Private Function ErrorCell(cell As SpreadsheetFrameCell, field As String) As SpreadsheetInputValidationException
            Return CellFault("native-error", T("Resolve the worksheet cell error: ", "Vyriešte chybu v bunke hárka: ") &
                         If(cell.NativeErrorCode.Length = 0, cell.TextValue, cell.NativeErrorCode), field, cell)
        End Function

        Private Function CellFault(code As String, message As String, field As String, cell As SpreadsheetFrameCell) As SpreadsheetInputValidationException
            Return Fault(code, message, field, cell, IsSlovak(options))
        End Function

        Private Function T(english As String, slovak As String) As String
            Return If(IsSlovak(options), slovak, english)
        End Function
    End Class
End Class
