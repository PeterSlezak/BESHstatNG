Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq

Friend NotInheritable Partial Class AncovaReport
    Private Sub PlanCharts()
        If options.Output.HasFlag(AncovaOutput.MeansChart) Then
            If Not model.HasCellGrid Then
                Warn("ancova.chart-grid", T("The adjusted means chart requires the complete adjusted means table."))
            ElseIf fit.HasErrorVariance Then
                PlanChart(AncovaOutput.MeansChart, 10L * groups.Length, 2L * input.B.Count, T("Adjusted means chart"),
                    Math.Max(2, input.A.Count), input.B.Count + 3L * groups.Length)
            Else
                Warn("ancova.chart-variance", T("The adjusted means chart requires available confidence intervals."))
            End If
        End If
        If options.Output.HasFlag(AncovaOutput.FitChart) Then
            PlanChart(AncovaOutput.FitChart, input.Rows.Count + 2L * input.Cells.Count, 2L * input.Cells.Count, T("Fitted lines chart"),
                Math.Max(2, input.Cells.Max(Function(cell) cell.Count())), 2L * input.Cells.Count)
        End If
        If options.Output.HasFlag(AncovaOutput.ResidualChart) AndAlso includeResiduals Then
            PlanChart(AncovaOutput.ResidualChart, input.Rows.Count + 2L, 2, T("Residuals chart"), input.Rows.Count, 2)
        End If
    End Sub

    Private Sub PlanChart(flag As AncovaOutput, points As Long, series As Long, label As String, helperRows As Long, helperSeries As Long)
        If series > ChartDocument.MaximumItems OrElse points > ChartDocument.MaximumPoints Then
            Warn("ancova.chart-capacity", T("{0} is unavailable because the complete geometry exceeds the chart capacity.", label))
            Return
        End If
        If ReserveReport(helperRows, AncovaCapacity.ChartBytes(points, series, helperRows, helperSeries), "chart-capacity", label) Then
            charts = charts Or flag
        End If
    End Sub

    Private Sub AppendCharts(grid As GridPoint(), residuals As Double())
        If charts.HasFlag(AncovaOutput.MeansChart) Then GuardChart(Sub() MeansChart(grid))
        If charts.HasFlag(AncovaOutput.FitChart) Then GuardChart(AddressOf FitChart)
        If charts.HasFlag(AncovaOutput.ResidualChart) Then GuardChart(Sub() ResidualChart(residuals))
    End Sub

    Private Sub GuardChart(build As Action)
        Try
            build()
        Catch ex As ChartContractException
            Warn("ancova.chart-unavailable", T("A requested chart could not represent the complete geometry. Its numerical tables remain available."))
        End Try
    End Sub

    Private Sub MeansChart(grid As GridPoint())
        Dim series As New List(Of ChartSeries), legend As New List(Of ChartLabel)
        For b = 0 To input.B.Count - 1
            Dim key = $"b-{b + 1}"
            Dim markers As New List(Of ChartPoint), intervals As New List(Of ChartPoint)
            Dim name = If(twoWay, input.B(b), T("Adjusted mean"))
            Dim band = 0.6 / input.B.Count
            For a = 0 To input.A.Count - 1
                Dim g = grid(a * input.B.Count + b)
                Dim values = Estimate(g.Label, g.Vector, critical)
                Dim position = a + 1 + (b - (input.B.Count - 1) / 2) * band
                markers.Add(New ChartPoint(position, CDbl(values(1))))
                Dim low = CDbl(values(4)), high = CDbl(values(5)), cap = band / 4
                intervals.AddRange({New ChartPoint(position - cap, low), New ChartPoint(position + cap, low),
                    New ChartPoint(position, Nothing), New ChartPoint(position, low), New ChartPoint(position, high),
                    New ChartPoint(position, Nothing), New ChartPoint(position - cap, high), New ChartPoint(position + cap, high),
                    New ChartPoint(position, Nothing)})
            Next
            series.Add(New ChartSeries(key, name, ChartSeriesRole.Observation, ChartConnection.Disconnected,
                ChartMarker.Point, markers, colorKey:=key, cancellation:=token))
            series.Add(New ChartSeries("ci-" & key, name, ChartSeriesRole.Reference, ChartConnection.Straight,
                ChartMarker.NoMarker, intervals, colorKey:=key, cancellation:=token))
            legend.Add(New ChartLabel(key, name))
        Next
        Dim mapping = String.Join(", ", input.A.Select(Function(label, i) $"{i + 1} = {label}"))
        Dim level = (1 - options.Alpha).ToString("P2", CultureInfo.InvariantCulture)
        Dim title = T("Adjusted means with {0} pointwise confidence intervals", level)
        Dim reference = References(-1)
        AddChart("ancova-adjusted", title, T("Pointwise adjusted mean intervals. Positions: {0}. References: {1}.", mapping, reference),
            New ChartAxis(ChartScale.Linear, $"{input.ColumnNames(options.FactorA)} ({mapping})", minimum:=0.5,
                maximum:=input.A.Count + 0.5, majorUnit:=1),
            New ChartAxis(ChartScale.Linear, input.ColumnNames(options.Response)), series, If(twoWay, legend, Nothing),
            If(twoWay, "cell-means", "a-means"), 6, grid.Length)
    End Sub

    Private Sub FitChart()
        Dim x = options.PlotCovariate
        Dim series As New List(Of ChartSeries), legend As New List(Of ChartLabel)
        Dim i = 0
        For Each g In groups
            Dim cell = input.Cells(g)
            If Not cell.Any() Then Continue For
            i += 1
            Dim id = $"group-{i}"
            Dim label = GroupLabel(g.A, g.B)
            series.Add(New ChartSeries(id, label, ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point,
                cell.Select(Function(row) New ChartPoint(row.X(x), row.Y, sourceRow:=row.Row)),
                colorKey:=id, cancellation:=token))
            Dim low = cell.Min(Function(row) row.X(x)), high = cell.Max(Function(row) row.X(x))
            Dim predicted = {low, high}.Distinct().Select(
                Function(value) New ChartPoint(value, fit.Estimate(model.GridAt(g.A, g.B, x, value)))).ToArray()
            series.Add(New ChartSeries("fit-" & id, T("{0} fit", label), ChartSeriesRole.Fit,
                If(low = high, ChartConnection.Disconnected, ChartConnection.Straight),
                If(low = high, ChartMarker.Plus, ChartMarker.NoMarker), predicted, colorKey:=id, cancellation:=token))
            legend.Add(New ChartLabel(id, label))
        Next
        Dim reference = References(x)
        AddChart("ancova-response", T("Observed responses and fitted lines"),
            T("Markers are raw observed responses. Lines are selected-model predictions over observed group ranges.") &
            If(reference.Length = 0, "", T(" Other covariates are held at {0}.", reference)),
            New ChartAxis(ChartScale.Linear, covariateNames(x)), New ChartAxis(ChartScale.Linear, input.ColumnNames(options.Response)),
            series, legend, "fit", 10, 1)
    End Sub

    Private Sub ResidualChart(residuals As Double())
        Dim fitted = input.Rows.Select(Function(r, i) r.Y - residuals(i)).ToArray()
        Dim low = fitted.Min(), high = fitted.Max()
        Dim points = input.Rows.Select(Function(r, i) New ChartPoint(fitted(i), residuals(i), sourceRow:=r.Row))
        Dim series As New List(Of ChartSeries) From {
            New ChartSeries("residuals", T("Residuals"), ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point,
                points, colorKey:="residuals", cancellation:=token)}
        If low < high Then series.Add(New ChartSeries("zero", T("Zero"), ChartSeriesRole.Reference, ChartConnection.Straight,
            ChartMarker.NoMarker, {New ChartPoint(low, 0), New ChartPoint(high, 0)}, dashed:=True, color:=0))
        AddChart("ancova-residuals", T("Residuals versus fitted"),
            T("Residuals are observed minus fitted responses. The horizontal reference marks zero."),
            New ChartAxis(ChartScale.Linear, T("Fitted response")), New ChartAxis(ChartScale.Linear, T("Residual")),
            series, Nothing, "residuals", 5, input.Rows.Count)
    End Sub

    Private Function References(exclude As Integer) As String
        Return String.Join(", ", covariateNames.Select(Function(name, index) (name, index)).
            Where(Function(entry) entry.index <> exclude).
            Select(Function(entry) entry.name & " = " & input.Reference(entry.index).ToString("R", CultureInfo.InvariantCulture)))
    End Function

    Private Sub AddChart(id As String, title As String, description As String, x As ChartAxis, y As ChartAxis,
                         series As IEnumerable(Of ChartSeries), legend As IEnumerable(Of ChartLabel),
                         tableId As String, columns As Integer, rows As Integer)
        Dim purpose = T("Analysis of covariance")
        Dim dependency As New ChartTableDependency("table-ancova-" & tableId, 1, 1, rows + 2, columns)
        Dim chart As New ChartDescription(id, id, id, title, title, purpose, description, ChartKind.XY,
            ChartAvailability.Available, x, y, series, showLegend:=legend IsNot Nothing, legend:=legend, dependencies:={dependency})
        artifacts.Add(New OutputPlotArtifact(id, id, purpose, OutputPlotData.FromPreparedXY(chart, token), title, description))
    End Sub
End Class
