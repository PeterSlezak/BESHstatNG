Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core

Partial Friend NotInheritable Class ManovaReport
    Private Sub MeansCharts()
        Dim swapped = options.Output.HasFlag(ManovaOutput.SwapAxes) AndAlso bCount > 1
        Dim levels = If(options.Repeated, names, If(swapped, input.B.ToArray(), input.A.ToArray()))
        Dim count = If(options.Repeated, cellCounts.Length, If(swapped, input.A.Count, bCount))
        Dim width = If(options.Repeated, 1, names.Length)
        For j = 0 To width - 1
            Dim series As New List(Of ChartSeries), legend As New List(Of ChartLabel)
            For group = 0 To count - 1
                token.ThrowIfCancellationRequested()
                Dim name = If(options.Repeated, input.FactorKeys(group), If(swapped, input.A(group), input.B(group)))
                If name.Length = 0 Then name = T("Fitted means", "Vyrovnané priemery")
                Dim key = "cell-" & group.ToString(CultureInfo.InvariantCulture)
                Dim profile As New List(Of ChartPoint), intervals As New List(Of ChartPoint)
                For x = 0 To levels.Length - 1
                    Dim cell = If(options.Repeated, group, If(swapped, group * bCount + x, x * bCount + group))
                    Dim response = If(options.Repeated, x, j)
                    Dim mean = fit.Estimate(fit.CellWeights(cell))
                    Dim y = mean.Estimate(response), half = critical * mean.StandardError(response)
                    Dim position = x + 1.0
                    profile.Add(New ChartPoint(position, y))
                    If AncovaInput.Finite(half) Then
                        intervals.Add(New ChartPoint(position, y - half))
                        intervals.Add(New ChartPoint(position, y + half))
                        intervals.Add(New ChartPoint(position, Nothing))
                    End If
                Next
                series.Add(New ChartSeries(key, name, ChartSeriesRole.Observation, ChartConnection.Straight,
                    ChartMarker.Point, profile, colorKey:=key, cancellation:=token))
                If intervals.Count > 0 Then
                    series.Add(New ChartSeries("ci-" & key, name, ChartSeriesRole.Reference, ChartConnection.Straight,
                        ChartMarker.NoMarker, intervals, colorKey:=key, cancellation:=token))
                End If
                legend.Add(New ChartLabel(key, name))
            Next
            Dim level = (1 - options.Alpha).ToString("P2", CultureInfo.InvariantCulture)
            Dim responseName = If(options.Repeated, T("Measurement", "Meranie"), names(j))
            Dim title = responseName & " · " & T("Fitted profiles", "Vyrovnané profily")
            Dim axis = If(options.Repeated, T("Occasion", "Meranie"), input.ColumnNames(If(swapped, options.FactorB, options.FactorA)))
            Dim mapping = String.Join(", ", levels.Select(Function(label, i) $"{i + 1} = {label}"))
            AddChart("means-" & j.ToString(CultureInfo.InvariantCulture), title,
                     level & " " & T("pointwise intervals", "bodové intervaly") & ". " & mapping,
                     New ChartAxis(ChartScale.Linear, axis & " · " & mapping, minimum:=0.5, maximum:=levels.Length + 0.5, majorUnit:=1),
                     New ChartAxis(ChartScale.Linear, responseName), series, legend)
        Next
    End Sub

    Private Sub ContrastCharts(family As String, pairs As IReadOnlyList(Of ManovaPair))
        For j = 0 To names.Length - 1
            Dim markers As New List(Of ChartPoint), intervals As New List(Of ChartPoint)
            For i = 0 To pairs.Count - 1
                Dim pair = pairs(i)
                Dim value = pair.Mean.Estimate(j), half = pair.BonferroniHalfWidths(j)
                If Not AncovaInput.Finite(value) OrElse Not AncovaInput.Finite(half) Then Continue For
                markers.Add(New ChartPoint(i + 1, value))
                IntervalVertices(intervals, i + 1, value - half, value + half)
            Next
            If markers.Count = 0 Then Continue For
            Dim title = names(j) & " · " & T("Bonferroni intervals", "Bonferroniho intervaly") & " · " & family
            Dim series = {
                New ChartSeries("estimate", T("Estimate", "Odhad"), ChartSeriesRole.Observation, ChartConnection.Disconnected,
                    ChartMarker.Point, markers, colorKey:="difference"),
                New ChartSeries("interval", "Bonferroni", ChartSeriesRole.Reference, ChartConnection.Straight,
                    ChartMarker.NoMarker, intervals, colorKey:="difference"),
                New ChartSeries("zero", "0", ChartSeriesRole.Reference, ChartConnection.Straight, ChartMarker.NoMarker,
                    {New ChartPoint(0.5, 0), New ChartPoint(pairs.Count + 0.5, 0)})
            }
            AddChart(family & "-interval-" & j.ToString(CultureInfo.InvariantCulture), title,
                T("Positions follow the contrast table. Vertical intervals are Bonferroni component intervals.",
                  "Pozície zodpovedajú tabuľke kontrastov. Zvislé intervaly sú Bonferroniho intervaly pre zložky."),
                New ChartAxis(ChartScale.Linear, T("Contrast number", "Číslo kontrastu"), minimum:=0.5, maximum:=pairs.Count + 0.5, majorUnit:=1),
                New ChartAxis(ChartScale.Linear, T("Signed difference", "Rozdiel so znamienkom")), series)
        Next
    End Sub

    Private Shared Sub IntervalVertices(points As List(Of ChartPoint), x As Double, low As Double, high As Double)
        points.Add(New ChartPoint(x - 0.08, low))
        points.Add(New ChartPoint(x + 0.08, low))
        points.Add(New ChartPoint(x, Nothing))
        If high <> low Then
            points.Add(New ChartPoint(x, low))
            points.Add(New ChartPoint(x, high))
            points.Add(New ChartPoint(x, Nothing))
            points.Add(New ChartPoint(x - 0.08, high))
            points.Add(New ChartPoint(x + 0.08, high))
            points.Add(New ChartPoint(x, Nothing))
        End If
    End Sub

    Private Sub Diagnostics()
        Dim distances = fit.WithinDistances(options.Alpha, token)
        If options.Output.HasFlag(ManovaOutput.Diagnostics) Then DiagnosticTables(distances)
        If options.Output.HasFlag(ManovaOutput.DiagnosticCharts) Then DiagnosticPlots(distances)
    End Sub

    Private Sub DiagnosticTables(distances As IReadOnlyList(Of ManovaDistance))
        Dim rows As New List(Of Object())
        Dim box = fit.BoxM()
        For Each result In box
            rows.Add({result.Key, If(result.Item >= 0, input.FactorKeys(result.Item), ""), result.Statistic, result.Df1,
                      result.Df2, Probability(result.P), result.Detail})
        Next
        For Each result In fit.BrownForsythe(token).Concat(fit.HenzeZirkler(token))
            Dim label = If(result.Key = "Brown–Forsythe", names(result.Item), input.FactorKeys(result.Item))
            rows.Add({result.Key, label, result.Statistic, result.Df1, result.Df2, Probability(result.P),
                      If(result.Detail = "pair-work", T("Pair calculation exceeds the diagnostic work allowance.", "Počet dvojíc prekračuje rozsah diagnostického výpočtu."), result.Detail)})
        Next
        Table("diagnostics", T("Assumption checks", "Kontroly predpokladov"), {T("Test", "Test"), T("Scope", "Rozsah"), T("Statistic", "Štatistika"),
              "df1", "df2", "p", T("Availability", "Dostupnosť")}, rows, {6},
              T("Box M compares actual cell covariances using an F approximation and is sensitive to nonnormality. HZ uses within-cell ML covariance and lognormal calibration.",
                "Boxov M test porovnáva kovariancie kombinácií pomocou aproximácie F a je citlivý na nenormalitu. HZ používa ML kovarianciu a lognormálnu kalibráciu."))
        Table("distances", T("Within-cell Mahalanobis screening", "Mahalanobisov skríning v kombináciách"),
            {T("Source row", "Riadok hárka"), T("Label", "Označenie"), T("Cell", "Kombinácia"), "D²", T("Cutoff", "Hranica"), T("Flag", "Príznak")},
            distances.Select(Function(item) New Object() {input.Rows(item.Row).Row, input.Rows(item.Row).Label,
                input.FactorKeys(item.Cell), item.Squared, item.Cutoff, If(AncovaInput.Finite(item.Cutoff), CObj(item.Squared > item.Cutoff), Nothing)}),
            note:=T("Internally estimated sample covariance and cell mean. Screening uses the scaled beta reference under multivariate normality. Flags never remove observations.",
                    "Kovariancia a priemer sú odhadnuté v kombinácii. Skríning používa škálované beta rozdelenie pri viacrozmernej normalite. Označené pozorovania sa neodstraňujú."))
    End Sub

    Private Sub DiagnosticPlots(distances As IReadOnlyList(Of ManovaDistance))
        Dim x = options.DiagnosticX, y = options.DiagnosticY
        Dim points = distances.Where(Function(item) AncovaInput.Finite(item.Squared)).OrderBy(Function(item) item.Squared).ToArray()
        If points.Length > 0 Then
            Dim coordinates = points.Select(Function(item, i) New ChartPoint(
                Distributions.ChiSquareInv((i + 0.5) / points.Length, names.Length), item.Squared))
            AddChart("distance-qq", T("Mahalanobis Q–Q screen", "Mahalanobisov Q–Q skríning"),
                T("Approximate χ² visual reference. The flag table uses a scaled beta cutoff.",
                  "Približná vizuálna referencia χ². Tabuľka príznakov používa škálované beta rozdelenie."),
                New ChartAxis(ChartScale.Linear, "χ²"), New ChartAxis(ChartScale.Linear, "D²"),
                {New ChartSeries("observed", "D²", ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point, coordinates, cancellation:=token)})
        End If
        Dim scatter As New List(Of ChartSeries), legend As New List(Of ChartLabel)
        For Each cell In input.Rows.GroupBy(Function(row) row.A * bCount + row.B)
            Dim key = "cell-" & cell.Key.ToString(CultureInfo.InvariantCulture)
            Dim name = input.FactorKeys(cell.Key)
            scatter.Add(New ChartSeries(key, name, ChartSeriesRole.Observation, ChartConnection.Disconnected,
                ChartMarker.Point, cell.Select(Function(row) New ChartPoint(row.Values(x), row.Values(y))), colorKey:=key, cancellation:=token))
            scatter.Add(New ChartSeries("center-" & key, name, ChartSeriesRole.Reference, ChartConnection.Disconnected,
                ChartMarker.Plus, {New ChartPoint(fit.RawMean(cell.Key, x), fit.RawMean(cell.Key, y))}, colorKey:=key))
            legend.Add(New ChartLabel(key, name))
        Next
        AddChart("observed-pair", T("Observed response pair", "Dvojica pozorovaných odoziev"),
            T("Points are admitted observations. Pluses mark observed cell centroids.", "Body sú zahrnuté pozorovania. Krížiky označujú centroidy kombinácií."),
            New ChartAxis(ChartScale.Linear, names(x)), New ChartAxis(ChartScale.Linear, names(y)), scatter, legend)
        For j = 0 To names.Length - 1
            Dim coordinate = j
            Dim residual = Enumerable.Range(0, fit.SampleSize).Select(Function(i) New ChartPoint(fit.FittedValue(i, coordinate), fit.Residual(i, coordinate)))
            AddChart("residual-" & j.ToString(CultureInfo.InvariantCulture), names(j) & " · " & T("Residuals versus fitted", "Rezíduá a vyrovnané hodnoty"),
                T("Residuals are observed minus fitted values.", "Rezíduá sú rozdiel pozorovaných a vyrovnaných hodnôt."),
                New ChartAxis(ChartScale.Linear, T("Fitted", "Vyrovnaná hodnota")), New ChartAxis(ChartScale.Linear, T("Residual", "Rezíduum")),
                {New ChartSeries("residuals", names(j), ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point, residual, cancellation:=token)})
        Next
    End Sub

    Private Sub AddChart(suffix As String, title As String, description As String, x As ChartAxis, y As ChartAxis,
                         series As IEnumerable(Of ChartSeries), Optional legend As IEnumerable(Of ChartLabel) = Nothing)
        Dim id = "manova-" & suffix
        Try
            Dim chart As New ChartDescription(id, id, id, title, title, "MANOVA", description, ChartKind.XY,
                ChartAvailability.Available, x, y, series, showLegend:=legend IsNot Nothing, legend:=legend)
            artifacts.Add(New OutputPlotArtifact(id, id, "MANOVA", OutputPlotData.FromPreparedXY(chart, token), title, description))
        Catch ex As ChartContractException
            Warn("manova.chart", title & " · " & T("Chart unavailable. See the table.", "Graf nie je dostupný. Pozrite tabuľku."))
        End Try
    End Sub
End Class
