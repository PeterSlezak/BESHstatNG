Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.CausalInference

Public NotInheritable Partial Class PsmApplicationService
    Private Shared Function ValidateInference(options As PsmAnalysisOptions, prepared As Prepared, intent As PsmControlIntent) As Boolean
        If Not Finite(options.SmdThreshold) OrElse options.SmdThreshold <= 0.0R OrElse
            Not Finite(options.ExtremeWeightCutoff) OrElse options.ExtremeWeightCutoff <= 0.0R Then
            Issue(prepared, "diagnostic-threshold", options.Text("Enter a positive finite diagnostic threshold.",
                "Zadajte kladnú konečnú hranicu diagnostiky."), "options.diagnostics")
            Return False
        End If
        If options.IncludeSensitivity AndAlso (options.OutcomeColumn < 0 OrElse Not intent.Matching OrElse options.Replacement OrElse options.Ratio <> 1 OrElse
            Not Finite(options.MaxGamma) OrElse options.MaxGamma < 1 OrElse Not Finite(options.GammaStep) OrElse options.GammaStep <= 0 OrElse
            (options.MaxGamma - 1) / options.GammaStep > 1000 OrElse 1.0R + options.GammaStep = 1.0R OrElse
            Not [Enum].IsDefined(GetType(PsmSensitivityAlternative), options.SensitivityAlternative)) Then
            Issue(prepared, "sensitivity-design", options.Text("Rosenbaum sensitivity requires an outcome, 1:1 matching without replacement, and a valid Gamma grid.",
                "Rosenbaumova citlivosť vyžaduje výsledok, párovanie 1:1 bez opakovania a platné hodnoty gama."), "options.sensitivity")
            Return False
        End If
        If options.BootstrapReplicates <> 0 AndAlso (options.Method <> PsmBackendRunMethod.WeightingOnly OrElse options.OutcomeColumn < 0 OrElse
            options.BootstrapReplicates < 2 OrElse options.BootstrapReplicates > 1000) Then
            Issue(prepared, "bootstrap-design", options.Text("Case resampling requires a weighting design, an outcome and 2 to 1,000 replicates.",
                "Bootstrap riadkov vyžaduje váženie, výsledok a 2 až 1 000 opakovaní."), "options.bootstrap")
            Return False
        End If
        Return True
    End Function

    Private Shared Sub AddInference(artifacts As List(Of OutputArtifact), options As PsmAnalysisOptions, prepared As Prepared,
                                    fit As PsmComprehensiveResult, design As PsmFinalDesign, token As CancellationToken,
                                    progress As Action(Of Integer))
        Dim data = prepared.Data
        Dim result = fit.Result
        If options.IncludeBalance OrElse options.IncludeLovePlot Then
            If options.IncludeBalance Then
                Dim table = PsmBackendTables.BalanceTable(result)
                SlovakHeadings(options, table, {"Vzorka", "Premenná", "Priemer liečených", "Priemer kontrol", "Rozptyl liečených", "Rozptyl kontrol",
                    "SMD", "Pomer rozptylov", "Priemerný rozdiel eCDF", "Maximálny rozdiel eCDF", "Stav"})
                artifacts.Add(NewTable("psm-balance", options.Text("Covariate balance · pooled within-sample SD",
                    "Rovnováha kovariát · spoločná SD v danej vzorke"), table))
            End If
            If options.IncludeLovePlot Then
                Dim rows = PsmAdvancedDiagnostics.BuildLovePlotRows(result)
                AddLovePlot(artifacts, options, New PsmLovePlotProjection(rows), token)
            End If
        End If
        If options.IncludeWeightDiagnostics Then
            Dim diagnostics = PsmAdvancedDiagnostics.ComputeWeightDiagnostics(data, design.Weights, fit.RunMethod.ToString(), options.ExtremeWeightCutoff)
            Dim table = PsmAdvancedTables.WeightDiagnosticsTable(diagnostics)
            SlovakHeadings(options, table, {"Vzorka", "Skupina", "N", "Počet nenulových", "Súčet váh", "Priemer váh", "Minimálna váha",
                "Maximálna váha", "CV", "ESS", "ESS/N", "Počet extrémnych váh", "Stav"})
            artifacts.Add(NewTable("psm-weights", options.Text("Final design weight diagnostics", "Diagnostika váh konečného dizajnu"),
                table))
        End If
        token.ThrowIfCancellationRequested()
        If design.Effect Is Nothing Then Return

        Dim effect = design.Effect
        Dim reportUncertainty = design.InferenceUnavailableReason Is Nothing
        Dim uncertainty = If(reportUncertainty,
            options.Text("Normal approximation conditional on the fixed design", "Normálna aproximácia podmienená pevným dizajnom"),
            PsmWorksheetDiagnosticText.ForCulture(design.InferenceUnavailableReason, options.Culture))
        artifacts.Add(NewTable("psm-effect", options.Text("Outcome effect for the final design", "Efekt výsledku pre konečný dizajn"), {
            {options.Text("Estimand", "Cieľový efekt"), options.Text("Difference", "Rozdiel"), options.Text("Standard error", "Štandardná chyba"),
                options.Text("95% lower", "Dolná 95 %"), options.Text("95% upper", "Horná 95 %"), options.Text("Uncertainty", "Neistota")},
            {effect.Estimand.ToString(), effect.Estimate, If(reportUncertainty, CObj(effect.StandardError), Nothing),
                If(reportUncertainty, CObj(effect.LowerConfidenceLimit), Nothing), If(reportUncertainty, CObj(effect.UpperConfidenceLimit), Nothing), uncertainty}
        }))

        If options.IncludeAipw AndAlso fit.DoublyRobustResult?.Effect IsNot Nothing Then
            Dim aipw = PsmAdvancedTables.DoublyRobustEffectTable(fit.DoublyRobustResult)
            SlovakHeadings(options, aipw, {"Metóda", "Cieľový efekt", "Odhad", "Štandardná chyba", "Dolná 95 %", "Horná 95 %", "Priemer liečených", "Priemer kontrol", "N liečených", "N kontrol"})
            artifacts.Add(NewTable("psm-aipw", options.Text("Augmented weighting for the same cohort", "Rozšírené váženie tej istej skupiny"), aipw))
        End If
        If options.IncludeSensitivity Then
            Try
                Dim sensitivity = PsmSensitivityAnalysis.RosenbaumMatchedPairs(data, result.Matches,
                    options.MaxGamma, options.GammaStep, alternative:=options.SensitivityAlternative)
                Dim summary = PsmSensitivityTables.RosenbaumSummaryTable(sensitivity)
                SlovakHeadings(options, summary, {"Ukazovateľ", "Hodnota"})
                If options.Culture = "sk" Then
                    Dim labels = {"Alternatíva", "Informatívne páry", "Kladné rozdiely", "Záporné rozdiely",
                                  "Nulové rozdiely", "Priemerný rozdiel", "Medián rozdielu", "Hraničná hodnota Gamma"}
                    For i = 0 To labels.Length - 1
                        summary(i + 1, 0) = labels(i)
                    Next
                End If
                artifacts.Add(NewTable("psm-sensitivity-summary", options.Text("Rosenbaum sign-test summary", "Súhrn Rosenbaumovho znamienkového testu"), summary))
                If sensitivity.Rows.Count > 0 Then
                    Dim bounds = PsmSensitivityTables.RosenbaumTable(sensitivity)
                    SlovakHeadings(options, bounds, {"Gamma", "Dolná pravdepodobnosť", "Horná pravdepodobnosť", "Dolná p-hodnota",
                                                   "Horná p-hodnota", "Medián rozdielu", "Alfa", "Stav"})
                    If options.Culture = "sk" Then
                        For i = 1 To bounds.GetLength(0) - 1
                            bounds(i, 7) = If(sensitivity.Rows(i - 1).UpperBoundPValue <= sensitivity.Alpha,
                                "Robustné pri zvolenej hladine alfa", "Citlivé pri zvolenej hladine alfa")
                        Next
                    End If
                    artifacts.Add(NewTable("psm-sensitivity", options.Text("Rosenbaum Gamma bounds", "Rosenbaumove hranice gama"), bounds))
                End If
                For Each warning In sensitivity.Warnings
                    AddInferenceWarning(artifacts, "sensitivity-" & artifacts.Count.ToString(CultureInfo.InvariantCulture),
                        PsmWorksheetDiagnosticText.ForCulture(warning, options.Culture))
                Next
            Catch ex As InvalidOperationException
                AddInferenceWarning(artifacts, "sensitivity", options.Text("The exact sensitivity grid exceeded the computation limit. Reduce the Gamma grid.",
                    "Presná analýza citlivosti prekročila výpočtový limit. Zúžte rozsah hodnôt gama."))
            End Try
        End If
        If options.BootstrapReplicates > 0 Then
            token.ThrowIfCancellationRequested()
            Dim bootstrap = PsmBootstrapRunner.BootstrapRetainedWeighting(data, result.Options, effect.Estimate,
                options.BootstrapReplicates, options.BootstrapSeed, token, progress)
            artifacts.Add(NewTable("psm-bootstrap", options.Text("Weighting bootstrap diagnostics and inference", "Diagnostika a inferencia bootstrapu váženia"), {
                {options.Text("Item", "Položka"), options.Text("Value", "Hodnota")},
                {options.Text("Sampling unit", "Jednotka výberu"), options.Text("Complete worksheet row before weighting", "Úplný riadok hárka pred vážením")},
                {options.Text("Scores", "Skóre"), If(options.ScoreMethod = PsmScoreMethod.Supplied, options.Text("Resampled supplied scores", "Výber zadaných skóre"),
                    options.Text("Logistic refit in each replicate", "Nový logistický odhad v každom opakovaní"))},
                {options.Text("Design", "Dizajn"), options.Text("Repeat the selected eligibility, refit and weighting steps in each draw", "V každom opakovaní zopakovať vybrané obmedzenia, opätovný odhad a výpočet váh")},
                {options.Text("Interval", "Interval"), BootstrapIntervalMessage(options, bootstrap.IntervalStatus)},
                {options.Text("Seed", "Počiatočné číslo generátora"), bootstrap.Seed},
                {options.Text("Requested", "Požadované"), bootstrap.ReplicationsRequested},
                {options.Text("Successful", "Úspešné"), bootstrap.ReplicationsUsed},
                {options.Text("Failed", "Zlyhané"), bootstrap.ReplicationsFailed},
                {options.Text("Original estimate", "Pôvodný odhad"), bootstrap.EstimateOriginal},
                {options.Text("Diagnostic mean", "Diagnostický priemer"), bootstrap.BootstrapMean},
                {options.Text("Diagnostic standard deviation", "Diagnostická smerodajná odchýlka"), bootstrap.BootstrapStandardError},
                {options.Text("Lower percentile", "Dolný percentil"), bootstrap.PercentileLower95},
                {options.Text("Upper percentile", "Horný percentil"), bootstrap.PercentileUpper95},
                {options.Text("Attempted", "Vykonané"), bootstrap.ReplicationsAttempted},
                {options.Text("Minimum successful draws", "Minimálny počet úspešných opakovaní"), PsmBootstrapRunner.MinimumSuccessfulReplications},
                {options.Text("Minimum success fraction", "Minimálny podiel úspešných opakovaní"), PsmBootstrapRunner.MinimumSuccessPercent / 100.0R},
                {options.Text("Estimand", "Cieľový efekt"), result.Options.Estimand.ToString()}
            }))
            Dim draws(bootstrap.Draws.Count, 2) As Object
            draws(0, 0) = options.Text("Draw", "Opakovanie")
            draws(0, 1) = options.Text("Estimate", "Odhad")
            draws(0, 2) = options.Text("Failure reason", "Dôvod zlyhania")
            For Each draw In bootstrap.Draws
                draws(draw.Number, 0) = draw.Number
                draws(draw.Number, 1) = draw.Estimate
                If draw.Failure.HasValue Then draws(draw.Number, 2) = BootstrapFailureMessage(options, draw.Failure.Value)
            Next
            artifacts.Add(NewTable("psm-bootstrap-draws", options.Text("Case resampling draws", "Výsledky opakovaného výberu riadkov"), draws))
            If bootstrap.IntervalStatus <> PsmBootstrapIntervalStatus.Qualified Then
                AddInferenceWarning(artifacts, "bootstrap", BootstrapIntervalMessage(options, bootstrap.IntervalStatus))
            End If
        End If
    End Sub

    Private Shared Function BootstrapFailureMessage(options As PsmAnalysisOptions, failure As PsmBootstrapFailure) As String
        Select Case failure
            Case PsmBootstrapFailure.MissingArm
                Return options.Text("One treatment arm is absent.", "Chýba jedna skupina.")
            Case PsmBootstrapFailure.UnqualifiedEffect
                Return options.Text("The score fit or effect was not qualified.", "Odhad skóre alebo efektu nespĺňa podmienky.")
            Case Else
                Return options.Text("The resampled data do not support the requested fit.", "Opakovaný výber údajov neumožňuje požadovaný odhad.")
        End Select
    End Function

    Private Shared Function BootstrapIntervalMessage(options As PsmAnalysisOptions, status As PsmBootstrapIntervalStatus) As String
        Dim slovak As String
        Select Case status
            Case PsmBootstrapIntervalStatus.Qualified
                slovak = "Kvalifikovaný 95 % percentilový interval z opakovaných výberov riadkov."
            Case PsmBootstrapIntervalStatus.InsufficientSuccesses
                slovak = "Na percentilový interval je príliš málo úspešných opakovaní."
            Case PsmBootstrapIntervalStatus.LowSuccessRate
                slovak = "Podiel úspešných opakovaní je na percentilový interval príliš nízky."
            Case PsmBootstrapIntervalStatus.Degenerate
                slovak = "Výsledky opakovaných výberov neposkytujú odlišné hranice intervalu."
            Case Else
                slovak = "Percentilový interval pre tento dizajn nie je dostupný."
        End Select
        Return options.Text(PsmBootstrapRunner.IntervalStatusMessage(status), slovak)
    End Function

    Private Shared Sub AddLovePlot(artifacts As List(Of OutputArtifact), options As PsmAnalysisOptions,
                                   projection As PsmLovePlotProjection, token As CancellationToken)
        Const tableId As String = "psm-love-data"
        Const plotId As String = "psm-love"
        Dim title = options.Text("Love plot · absolute standardized mean differences", "Love graf · absolútne štandardizované rozdiely priemerov")
        Dim data = projection.BuildDataTable()
        SlovakHeadings(options, data, {"Pozícia v grafe", "Premenná", "|SMD| pred úpravou", "|SMD| po párovaní", "|SMD| po vážení", "Hranica", "Stav"})
        Dim table = NewTable(tableId, title, data)
        artifacts.Add(table)
        Dim spec As New PsmLoveChartSpec(projection)
        If projection.Count = 0 Then Return
        Dim channelValues = {spec.Before, spec.AfterMatching, spec.AfterWeighting}
        Dim markers = {ChartMarker.Point, ChartMarker.Plus, ChartMarker.Diamond}
        Dim names = {options.Text("Before", "Pred úpravou"), options.Text("After matching", "Po párovaní"), options.Text("After weighting", "Po vážení")}
        Dim y = spec.YValues
        Dim labels = spec.Labels
        Dim series As New List(Of ChartSeries)
        For Each channel In spec.Channels
            token.ThrowIfCancellationRequested()
            Dim points As New List(Of ChartPoint)
            For i = 0 To y.Length - 1
                Dim x = channelValues(channel)(i)
                If Not Finite(x) Then Continue For
                Dim plotRow = i
                Dim lastChannel = spec.Channels.Last(Function(c) Finite(channelValues(c)(plotRow)))
                points.Add(New ChartPoint(x, y(i), label:=If(lastChannel = channel, labels(i), Nothing),
                    observationKey:="covariate-" & (i + 1).ToString(CultureInfo.InvariantCulture)))
            Next
            series.Add(New ChartSeries("psm-channel-" & channel.ToString(CultureInfo.InvariantCulture),
                names(channel), ChartSeriesRole.Observation, ChartConnection.Disconnected, markers(channel), points,
                colorKey:="psm-" & channel.ToString(CultureInfo.InvariantCulture), cancellation:=token))
        Next
        series.Add(New ChartSeries("threshold", options.Text("Imbalance guideline", "Hranica nerovnováhy"), ChartSeriesRole.Reference,
            ChartConnection.Straight, ChartMarker.NoMarker,
            {New ChartPoint(spec.Threshold, spec.MinimumY), New ChartPoint(spec.Threshold, spec.MaximumY)}, dashed:=True, colorKey:="threshold"))
        ' Dedicated row labels include covariates that have no finite SMD in any channel.
        Dim legend = series.Select(Function(item) New ChartLabel(item.Id, item.Name)).ToArray()
        Dim labelAnchors As New List(Of ChartPoint)
        For i = 0 To y.Length - 1
            token.ThrowIfCancellationRequested()
            If i > 0 Then labelAnchors.Add(New ChartPoint(0.0R, Nothing))
            labelAnchors.Add(New ChartPoint(0.0R, y(i), label:=labels(i),
                observationKey:="covariate-" & (i + 1).ToString(CultureInfo.InvariantCulture)))
        Next
        series.Add(New ChartSeries("covariate-labels", options.Text("Covariates", "Kovariáty"), ChartSeriesRole.Reference,
            ChartConnection.Straight, ChartMarker.NoMarker, labelAnchors, cancellation:=token))
        Dim description = options.Text("The vertical reference is a descriptive imbalance threshold. Blank values have no plotted marker. Covariates use the same positions as the accompanying data.",
            "Zvislá čiara je opisná hranica nerovnováhy. Chýbajúce hodnoty nemajú značku. Kovariáty majú rovnaké polohy ako v sprievodných údajoch.")
        Dim chart As New ChartDescription(plotId, plotId, plotId, title, title, title, description, ChartKind.XY,
            ChartAvailability.Available,
            New ChartAxis(ChartScale.Linear, options.Text("Absolute standardized mean difference", "Absolútny štandardizovaný rozdiel priemerov"),
                minimum:=spec.MinimumX, maximum:=spec.MaximumX),
            New ChartAxis(ChartScale.Linear, options.Text("Covariate position", "Pozícia kovariáty"), minimum:=spec.MinimumY,
                maximum:=spec.MaximumY, majorUnit:=Math.Max(1, Math.Ceiling(y.Length / 12.0R)), order:=ChartAxisOrder.Reverse),
            series, showLegend:=True, legend:=legend,
            dependencies:={New ChartTableDependency(tableId, 3, 1, table.Model.RowCount, table.Model.ColumnCount)})
        artifacts.Add(New OutputPlotArtifact(plotId, plotId, title, OutputPlotData.FromPreparedXY(chart, token), title, description))
    End Sub

    Private Shared Sub AddOverlap(artifacts As List(Of OutputArtifact), options As PsmAnalysisOptions,
                                  overlap As PsmOverlapDiagnosticsResult, token As CancellationToken)
        Const tableId As String = "psm-overlap-bins"
        Const plotId As String = "psm-score-distribution"
        Dim summary = PsmAdvancedTables.OverlapSummaryTable(overlap)
        SlovakHeadings(options, summary, {"Skupina", "N", "Minimum", "Q1", "Medián", "Q3", "Maximum", "Priemer",
            "SD", "Pod prekrytím", "Nad prekrytím", "Extrémne skóre", "Stav"})
        artifacts.Add(NewTable("psm-overlap", options.Text("Scored cohort overlap", "Prekrytie skóre v hodnotenej skupine"), summary))
        Dim bins = PsmAdvancedTables.OverlapBinsTable(overlap)
        SlovakHeadings(options, bins, {"Interval", "Dolná hranica", "Horná hranica", "Počet liečených", "Počet kontrol",
            "Váha liečených", "Váha kontrol"})
        Dim title = options.Text("Propensity score distribution by group", "Rozdelenie skóre náchylnosti podľa skupiny")
        Dim table = NewTable(tableId, title, bins)
        artifacts.Add(table)
        If overlap.Bins.Count = 0 Then Return
        Dim treated As New List(Of ChartPoint)
        Dim control As New List(Of ChartPoint)
        For Each bin In overlap.Bins
            token.ThrowIfCancellationRequested()
            Dim midpoint = (bin.LowerBound + bin.UpperBound) / 2.0R
            treated.Add(New ChartPoint(midpoint, bin.TreatedN))
            control.Add(New ChartPoint(midpoint, bin.ControlN))
        Next
        Dim series = {
            New ChartSeries("treated", options.Text("Treated", "Liečení"), ChartSeriesRole.Observation,
                ChartConnection.Disconnected, ChartMarker.Plus, treated, colorKey:="treated", cancellation:=token),
            New ChartSeries("control", options.Text("Control", "Kontroly"), ChartSeriesRole.Observation,
                ChartConnection.Disconnected, ChartMarker.Point, control, colorKey:="control", cancellation:=token)}
        Dim description = options.Text("Raw arm counts at probability-bin midpoints. The source table also gives final design weight sums.",
            "Počty v skupinách v stredoch intervalov pravdepodobnosti. Tabuľka obsahuje aj súčty konečných váh dizajnu.")
        Dim chart As New ChartDescription(plotId, plotId, plotId, title, title, title, description, ChartKind.XY, ChartAvailability.Available,
            New ChartAxis(ChartScale.Linear, options.Text("Propensity probability", "Pravdepodobnosť liečby"), minimum:=0, maximum:=1),
            New ChartAxis(ChartScale.Linear, options.Text("Rows per bin", "Riadky v intervale"), minimum:=0),
            series, showLegend:=True, legend:=series.Select(Function(item) New ChartLabel(item.Id, item.Name)),
            dependencies:={New ChartTableDependency(tableId, 3, 1, table.Model.RowCount, table.Model.ColumnCount)})
        artifacts.Add(New OutputPlotArtifact(plotId, plotId, title, OutputPlotData.FromPreparedXY(chart, token), title, description))
    End Sub

    Private Shared Function Subclasses(options As PsmAnalysisOptions, rows As List(Of PsmSubclassRow),
                                        input As PsmInputData, design As PsmFinalDesign) As OutputTableArtifact
        Dim weights = Enumerable.Range(0, design.Weights.Length).GroupBy(Function(i) design.Strata(i)).
            ToDictionary(Function(indices) indices.Key,
                Function(indices) (Treated := indices.Where(Function(i) input.Treatment(i) = 1).Sum(Function(i) design.Weights(i)),
                                   Control := indices.Where(Function(i) input.Treatment(i) = 0).Sum(Function(i) design.Weights(i))))
        Dim values(rows.Count, 9) As Object
        Dim headings = {options.Text("Subclass", "Podtrieda"), options.Text("Lower score (exclusive)", "Dolné skóre (bez hranice)"),
            options.Text("Upper score (inclusive)", "Horné skóre (s hranicou)"), options.Text("Treated count", "Počet liečených"),
            options.Text("Control count", "Počet kontrol"), options.Text("Treated outcome mean", "Priemer výsledku liečených"),
            options.Text("Control outcome mean", "Priemer výsledku kontrol"), options.Text("Outcome difference", "Rozdiel výsledku"),
            options.Text("Final treated weight", "Konečná váha liečených"), options.Text("Final control weight", "Konečná váha kontrol")}
        For i = 0 To headings.Length - 1
            values(0, i) = headings(i)
        Next
        For i = 0 To rows.Count - 1
            Dim row = rows(i)
            Dim totals As (Treated As Double, Control As Double)
            weights.TryGetValue(row.Stratum, totals)
            values(i + 1, 0) = row.Stratum
            values(i + 1, 1) = row.LowerScore
            values(i + 1, 2) = row.UpperScore
            values(i + 1, 3) = row.TreatedN
            values(i + 1, 4) = row.ControlN
            values(i + 1, 5) = row.TreatedOutcomeMean
            values(i + 1, 6) = row.ControlOutcomeMean
            values(i + 1, 7) = row.Effect
            values(i + 1, 8) = totals.Treated
            values(i + 1, 9) = totals.Control
        Next
        Return NewTable("psm-subclasses", options.Text("Subclassification and final design weights", "Podtriedy a konečné váhy dizajnu"), values)
    End Function

    Private Shared Sub AddInferenceWarning(artifacts As List(Of OutputArtifact), code As String, message As String)
        artifacts.Add(New OutputDiagnosticArtifact("psm-inference-" & code, OutputDiagnosticSeverity.Warning, "psm." & code, message))
    End Sub
End Class
