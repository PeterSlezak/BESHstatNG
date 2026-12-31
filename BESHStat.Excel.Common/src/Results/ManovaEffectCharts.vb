Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core

Partial Friend NotInheritable Class ManovaReport
    Private Sub EffectCharts(effects As ManovaEffect())
        Dim selected = effects.FirstOrDefault(Function(effect) effect.Key = options.PlotEffect)
        If selected Is Nothing AndAlso options.PlotEffect = "A" Then selected = effects.FirstOrDefault()
        If selected Is Nothing Then
            Warn("manova.chart-effect", T("The selected effect has no plot in this design.", "Zvolený efekt nemá graf v tomto usporiadaní."))
            Return
        End If
        If options.Output.HasFlag(ManovaOutput.CanonicalChart) Then CanonicalChart(selected)
        If options.Output.HasFlag(ManovaOutput.HypothesisErrorChart) Then HeChart(selected)
    End Sub

    Private Sub CanonicalChart(effect As ManovaEffect)
        Dim view = fit.CanonicalDisplay(effect, token)
        If view Is Nothing Then
            Warn("manova.canonical", EffectName(effect.Key) & " · " &
                T("No positive, estimable canonical axes.", "Žiadne kladné odhadnuteľné kanonické osi."))
            Return
        End If
        Dim axes = view.Coordinates.GetLength(1)
        Dim series As New List(Of ChartSeries), legend As New List(Of ChartLabel), centroids As New List(Of Object())
        Dim total = effect.Roots.Sum()
        Dim namesX = "CV1 (" & (effect.Roots(0) / total).ToString("P2", CultureInfo.InvariantCulture) & ")"
        Dim namesY = If(axes = 2, "CV2 (" & (effect.Roots(Math.Min(1, effect.Roots.Length - 1)) / total).ToString("P2", CultureInfo.InvariantCulture) & ")", T("Cell", "Kombinácia"))
        For Each group In Enumerable.Range(0, input.Rows.Count).GroupBy(Function(i) input.Rows(i).A * bCount + input.Rows(i).B)
            token.ThrowIfCancellationRequested()
            Dim id = "cell-" & group.Key.ToString(CultureInfo.InvariantCulture)
            Dim label = input.FactorKeys(group.Key)
            Dim level = CDbl(group.Key + 1)
            Dim points = group.Select(Function(i) New ChartPoint(view.Coordinates(i, 0), If(axes = 2, view.Coordinates(i, 1), level))).ToArray()
            Dim x = points.Average(Function(point) point.X.Value), y = points.Average(Function(point) point.Y.Value)
            centroids.Add({label, group.Count(), x, y})
            series.Add(New ChartSeries(id, label, ChartSeriesRole.Observation, ChartConnection.Disconnected,
                ChartMarker.Point, points, colorKey:=id, cancellation:=token))
            series.Add(New ChartSeries("center-" & id, label, ChartSeriesRole.Reference, ChartConnection.Disconnected,
                ChartMarker.Plus, {New ChartPoint(x, y)}, colorKey:=id))
            legend.Add(New ChartLabel(id, label))
        Next
        Table("canonical-coefficients", T("Canonical coefficients", "Kanonické koeficienty") & " · " & EffectName(effect.Key),
              {T("Response", "Odozva"), namesX, namesY}, CanonicalNames().Select(Function(name, i) New Object() {name,
                   view.Coefficients(i, 0), If(axes = 2, CObj(view.Coefficients(i, 1)), Nothing)}))
        Table("canonical-centroids", T("Canonical cell centroids", "Kanonické centroidy kombinácií"),
              {T("Cell", "Kombinácia"), "n", namesX, namesY}, centroids)
        Dim yAxis = If(axes = 2, New ChartAxis(ChartScale.Linear, namesY), New ChartAxis(ChartScale.Linear, namesY, majorUnit:=1))
        AddChart("canonical", T("Observed canonical scores", "Pozorované kanonické skóre") & " · " & EffectName(effect.Key),
            T("Observed responses centered at their overall means. Scores use unit pooled residual variance. Pluses show observed cell centroids.",
              "Pozorované odozvy sú centrované celkovými priemermi. Skóre má jednotkový spoločný reziduálny rozptyl. Krížiky označujú centroidy kombinácií."),
            New ChartAxis(ChartScale.Linear, namesX), yAxis, series, legend)
    End Sub

    Private Function CanonicalNames() As IEnumerable(Of String)
        If Not options.Repeated Then Return names
        Return names.Skip(1).Select(Function(name, i) name & " − " & names(i)).
            Concat({T("Subject average", "Priemer subjektu")})
    End Function

    Private Sub HeChart(effect As ManovaEffect)
        Dim x = options.PlotX, y = options.PlotY, p = effect.Hypothesis.GetLength(0)
        If x < 0 OrElse y < 0 OrElse x >= p OrElse y >= p OrElse x = y Then
            Warn("manova.he-coordinates", T("Select two distinct coordinates of the effect for the H and E plot.",
                "Pre graf H a E vyberte dve rôzne súradnice efektu."))
            Return
        End If
        Dim labels = If(options.Repeated, names.Skip(1).Select(Function(name, i) name & " − " & names(i)).ToArray(), names)
        Dim h = ManovaFit.SscpContour(effect.Hypothesis, x, y, effect.Rank)
        Dim e = ManovaFit.SscpContour(effect.ErrorSscp, x, y, fit.ResidualDf)
        If h Is Nothing OrElse e Is Nothing Then
            Warn("manova.he-scale", T("Finite two-dimensional H and E contours are unavailable.", "Konečné dvojrozmerné kontúry H a E nie sú dostupné."))
            Return
        End If
        Dim contours = {HeSeries("error", "E / v", e), HeSeries("hypothesis", "H / q", h)}
        Dim caption = T("Hypothesis and error contours", "Kontúry hypotézy a chyby") & " · " & EffectName(effect.Key)
        AddChart("hypothesis-error", caption, T("Unit contours in common response units. H is divided by hypothesis rank and E by residual df. The contours describe spread.",
            "Jednotkové kontúry v spoločných jednotkách odoziev. H je delená hodnosťou hypotézy a E reziduálnym df. Kontúry opisujú rozptýlenie."),
            New ChartAxis(ChartScale.Linear, labels(x)), New ChartAxis(ChartScale.Linear, labels(y)),
            contours, contours.Select(Function(s) New ChartLabel(s.Id, s.Name)))
    End Sub

    Private Function HeSeries(id As String, label As String, coordinates As Double(,)) As ChartSeries
        Dim n = coordinates.GetLength(0)
        Dim geometry = Enumerable.Range(0, n).Select(Function(i) New ChartPoint(coordinates(i, 0), coordinates(i, 1)))
        Return New ChartSeries(id, label, ChartSeriesRole.Reference, If(n = 1, ChartConnection.Disconnected, ChartConnection.Straight),
            If(n = 1, ChartMarker.Point, ChartMarker.NoMarker), geometry, colorKey:=id, cancellation:=token)
    End Function
End Class
