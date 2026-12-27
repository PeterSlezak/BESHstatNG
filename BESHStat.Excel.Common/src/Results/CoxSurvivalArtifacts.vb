Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival

''' <summary>Projects the originating fit into bounded tables and renderer-neutral step vertices.</summary>
Friend NotInheritable Class CoxSurvivalArtifacts
    Private Const MaximumOutputCells As Long = 10000
    ' ComputeBaseline traverses each fitted stratum once per distinct event time.
    Private Const MaximumRiskScans As Long = 2000000
    Private Const OverallKey As String = "0"
    Private Const BaselineColumns As Integer = 4
    Private Const ObservationColumns As Integer = 5
    Private Const PredictionColumns As Integer = 10
    Private Const VertexColumns As Integer = 6
    Friend Const PlotId As String = "plot-cox-survival"
    Private Const PlotReference As String = "cox-survival"
    Private Const PlotTitle As String = "Fitted Cox survival curve"
    Private Const BaselineDescription As String = "Baseline survival for the fitted zero-covariate profile. Each curve ends at the last observed follow-up in its stratum."
    Private Const ProfileDescription As String = "Solid lines show fitted baseline survival. Dashed lines show adjusted survival for the selected profiles. Each curve ends at the last observed follow-up in its stratum."

    Private Sub New()
    End Sub

    Friend Shared Sub Append(artifacts As List(Of OutputArtifact), input As PreparedCoxInput, options As CoxOptions,
                             model As CoxPH, strata As IGrouping(Of String, SurvivalRecord)(),
                             request As CoxPredictionRequest, cancellation As CancellationToken)
        If Fits(artifacts, input.Model.SourceRows.Count, ObservationColumns) Then
            artifacts.Add(ObservationTable(input))
        Else
            CoxAnalysisResult.Warning(artifacts, "observations.budget", "The retained observation key table exceeds the report budget.")
        End If
        Dim riskScans As Long = 0
        Dim baselineRows As Integer = 0
        For Each group In strata
            cancellation.ThrowIfCancellationRequested()
            Dim eventTimes = group.Where(Function(row) row.Censorship = 1).Select(Function(row) row.Time).Distinct().ToArray()
            riskScans += CLng(group.Count()) * (1L + eventTimes.Length + group.Count(Function(row) row.Censorship = 1))
            baselineRows += eventTimes.Length
            If eventTimes.Length = 0 OrElse group.Max(Function(row) row.Time) > eventTimes.Max() Then baselineRows += 1
        Next
        If riskScans > MaximumRiskScans OrElse Not Fits(artifacts, baselineRows, BaselineColumns) Then
            Const message = "The fitted baseline and dependent survival predictions exceed the calculation or report budget."
            CoxAnalysisResult.Warning(artifacts, "baseline.budget", message)
            artifacts.Add(UnavailablePlot(ChartAvailability.TransportUnavailable, message, cancellation))
            Return
        End If

        Dim snapshot As CoxStratifiedPrediction
        Dim curves As New Dictionary(Of String, Double(,))(StringComparer.Ordinal)
        Try
            snapshot = model.CreateStratifiedPredictionSnapshot()
            For Each group In strata
                cancellation.ThrowIfCancellationRequested()
                curves.Add(group.Key, snapshot.GetBaseline(group.Key))
            Next
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse TypeOf ex Is InvalidOperationException
            Const message = "The fitted baseline is unavailable, so survival predictions are also unavailable."
            CoxAnalysisResult.Warning(artifacts, "baseline.unavailable", message)
            artifacts.Add(UnavailablePlot(ChartAvailability.ScientificUnavailable, message, cancellation))
            Return
        End Try
        Dim stratified = input.Roles.Input.Strata IsNot Nothing
        Dim baseline(baselineRows - 1, BaselineColumns - 1) As Object
        Dim index As Integer = 0
        For Each group In strata
            Dim curve = curves(group.Key)
            For row = 0 To curve.GetLength(0) - 1
                baseline(index, 0) = DisplayLabel(group.Key, stratified)
                baseline(index, 1) = curve(row, 0)
                baseline(index, 2) = curve(row, 2)
                baseline(index, 3) = curve(row, 1)
                index += 1
            Next
        Next
        Dim basis = If(options.Ties = TieMethod.Exact, "Exact coefficient fit with Breslow baseline approximation",
                       options.Ties.ToString() & " fitted-coefficient baseline")
        artifacts.Add(CoxAnalysisResult.Table("baseline", "Cox fitted baseline survival",
            {"Stratum", "Time", "Cumulative hazard", "Survival"}, baseline,
            note:=basis & ". All expanded covariates are zero for this profile. The terminal row marks the last observed follow-up in each stratum."))

        Dim profiles As RegressionPredictionRows = Nothing
        Dim labels As String() = Nothing
        If request IsNot Nothing Then
            CaptureProfiles(artifacts, input, snapshot, curves, request, profiles, labels, cancellation)
        End If
        AppendVertices(artifacts, snapshot, curves, strata.Select(Function(group) group.Key),
                       stratified, profiles, labels, cancellation)
    End Sub

    Friend Shared Function ObservationTable(input As PreparedCoxInput) As OutputTableArtifact
        Dim admitted = input.Model.SourceRows
        Dim survival = input.Roles.Input
        Dim times = survival.Time.Values
        Dim status = survival.Status.Values
        Dim labels = survival.Strata?.Values
        Dim body(admitted.Count - 1, ObservationColumns - 1) As Object
        For i = 0 To admitted.Count - 1
            body(i, 0) = admitted(i).WorksheetRow
            body(i, 1) = admitted(i).SelectedRow
            body(i, 2) = times(i)
            body(i, 3) = CInt(status(i))
            body(i, 4) = If(labels Is Nothing, "Overall", labels(i))
        Next
        Return CoxAnalysisResult.Table("observations", "Retained Cox observations",
            {"Worksheet row", "Selected row", "Time", "Status", "Stratum"}, body,
            note:="Rows identify the fitted source observations in selected-range order.")
    End Function

    Friend Shared Sub CaptureProfiles(artifacts As List(Of OutputArtifact), input As PreparedCoxInput, snapshot As CoxStratifiedPrediction,
                                       curves As Dictionary(Of String, Double(,)), request As CoxPredictionRequest,
                                       ByRef profiles As RegressionPredictionRows, ByRef labels As String(), cancellation As CancellationToken)
        Dim times = request.Times
        Dim source = request.Profiles.Input
        If Not Fits(artifacts, CLng(source.RowCount - 1) * times.Length, PredictionColumns) Then
            CoxAnalysisResult.Warning(artifacts, "prediction.budget", "Select fewer profiles or time slots to fit the survival prediction report budget.")
            Return
        End If
        Dim design As RegressionPredictionRows
        Dim strata As String()
        Dim values As Double(,)
        Try
            If source.StartRow <= 0 OrElse source.StartColumn <= 0 OrElse
               (Not String.IsNullOrEmpty(input.Model.WorkbookId) AndAlso
                Not String.Equals(input.Model.WorkbookId, source.WorkbookId, StringComparison.Ordinal)) Then
                Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report("cox.prediction.source",
                    "Select profiles with physical worksheet coordinates in the fitted workbook.", "prediction"))
            End If
            design = RegressionPredictionDesign.Prepare(input.Model, request.Profiles, cancellation)
            strata = BindStrata(input.Roles.Input.Strata, design.Source, curves)
            cancellation.ThrowIfCancellationRequested()
            values = snapshot.Predict(design.Expanded, strata, times)
        Catch ex As SpreadsheetInputValidationException
            Dim issue = ex.Report.Issues.First()
            Dim code = If(issue.Code.StartsWith("cox.", StringComparison.Ordinal), issue.Code.Substring(4), "prediction.design")
            CoxAnalysisResult.Warning(artifacts, code, issue.Message)
            Return
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException
            CoxAnalysisResult.Warning(artifacts, "prediction.precision", "The fitted model cannot represent survival for one or more requested profiles.")
            Return
        End Try
        Dim body(values.GetLength(0) - 1, PredictionColumns - 1) As Object
        For row = 0 To values.GetLength(0) - 1
            Dim profile = CInt(values(row, 0))
            Dim cell = design.Source.Cell(profile - 1, 0)
            Dim stratum = strata(profile - 1)
            Dim curve = curves(stratum)
            body(row, 0) = profile
            body(row, 1) = design.Source.WorksheetName
            body(row, 2) = cell.WorksheetRow
            body(row, 3) = cell.SelectedRow
            body(row, 4) = DisplayLabel(stratum, input.Roles.Input.Strata IsNot Nothing)
            body(row, 5) = (row Mod times.Length) + 1
            body(row, 6) = values(row, 1)
            body(row, 7) = values(row, 2)
            body(row, 8) = values(row, 3)
            body(row, 9) = values(row, 1) > curve(curve.GetLength(0) - 1, 0)
        Next
        artifacts.Add(CoxAnalysisResult.Table("profile-predictions", "Cox survival for supplied profiles",
            {"Profile", "Prediction worksheet", "Worksheet row", "Selected row", "Stratum", "Time slot", "Time",
             "Cumulative hazard", "Survival", "Beyond observed follow-up"}, body,
            note:="Supplied time and profile order is retained. Beyond observed follow-up, the last fitted value is carried forward. Uncertainty bands are unavailable."))
        profiles = design
        labels = strata
    End Sub

    Private Shared Function BindStrata(trained As SurvivalLabels, frame As SpreadsheetRectangularDataFrameInput,
                                       curves As Dictionary(Of String, Double(,))) As String()
        If trained Is Nothing Then Return Enumerable.Repeat(OverallKey, frame.RowCount).ToArray()
        Dim column = Array.FindIndex(frame.Columns.Select(Function(item) item.Name).ToArray(),
                                     Function(name) String.Equals(name, trained.Key, StringComparison.Ordinal))
        If column < 0 Then
            Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report("cox.prediction.stratum-header",
                "Include the fitted stratum column with its training header.", "prediction.stratum"))
        End If
        Dim labels(frame.RowCount - 1) As String
        For row = 0 To labels.Length - 1
            Dim cell = frame.Cell(row, column)
            Dim label As String = Nothing
            If cell.Kind = SpreadsheetCellKind.Text OrElse cell.Kind = SpreadsheetCellKind.Number OrElse cell.Kind = SpreadsheetCellKind.Bool Then
                label = New SpreadsheetCategoryValue(cell.ToCellValue()).DisplayText
            End If
            If String.IsNullOrWhiteSpace(label) OrElse Not curves.ContainsKey(label) Then
                Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report("cox.prediction.stratum",
                    "Enter an exact fitted stratum label for every profile.", "prediction.stratum", cell))
            End If
            labels(row) = label
        Next
        Return labels
    End Function

    Friend Shared Sub AppendVertices(artifacts As List(Of OutputArtifact), snapshot As CoxStratifiedPrediction,
                                      curves As Dictionary(Of String, Double(,)), orderedStrata As IEnumerable(Of String),
                                      stratified As Boolean, profiles As RegressionPredictionRows, labels As String(),
                                      cancellation As CancellationToken)
        Dim strata = orderedStrata.ToArray()
        Dim ordinals = Enumerable.Range(0, strata.Length).ToDictionary(Function(i) strata(i), Function(i) i, StringComparer.Ordinal)
        Dim baselineCount = curves.Values.Sum(Function(curve) 1L + 2L * curve.GetLength(0))
        Dim baselineTableFits = Fits(artifacts, baselineCount, VertexColumns)
        If Not baselineTableFits Then
            CoxAnalysisResult.Warning(artifacts, "vertices.budget", "The fitted tables are available. The step-curve vertices exceed the report budget.")
        End If

        Const capacityMessage = "The complete Cox survival curves exceed the chart transport budget."
        If strata.Length > ChartDocument.MaximumItems OrElse baselineCount > ChartDocument.MaximumPoints Then
            artifacts.Add(UnavailablePlot(ChartAvailability.TransportUnavailable, capacityMessage, cancellation))
            Return
        End If
        Dim series As New List(Of ChartSeries)
        Dim points = If(baselineTableFits, New List(Of Object()), Nothing)
        For Each stratum In strata
            cancellation.ThrowIfCancellationRequested()
            Dim groupKey = "stratum-" & ordinals(stratum).ToString(CultureInfo.InvariantCulture)
            Dim vertices = CoxCurveGeometry.StepVertices(curves(stratum))
            series.Add(MakeSeries("baseline-" & groupKey, SurvivalChartPresentation.BaselineName, groupKey,
                              If(stratified, stratum, Nothing), vertices, False, cancellation))
            If points IsNot Nothing Then AddVertices(points, vertices, 0, DisplayLabel(stratum, stratified))
        Next

        If profiles IsNot Nothing Then
            Dim profileCount = labels.Sum(Function(label) 1L + 2L * curves(label).GetLength(0))
            Dim profileTableFits = baselineTableFits AndAlso Fits(artifacts, baselineCount + profileCount, VertexColumns)
            If baselineTableFits AndAlso Not profileTableFits Then
                CoxAnalysisResult.Warning(artifacts, "vertices.profile-budget", "The profile prediction table is available. The profile step-curve vertices exceed the report budget.")
            End If
            If strata.Length + labels.Length <= ChartDocument.MaximumItems AndAlso baselineCount + profileCount <= ChartDocument.MaximumPoints Then
                Dim adjusted As New List(Of ChartSeries)
                Dim adjustedPoints = If(profileTableFits, New List(Of Object()), Nothing)
                Try
                    For i = 0 To labels.Length - 1
                        cancellation.ThrowIfCancellationRequested()
                        Dim curve = curves(labels(i))
                        Dim times = Enumerable.Range(0, curve.GetLength(0)).Select(Function(row) curve(row, 0)).ToArray()
                        Dim x(0, profiles.Expanded.GetLength(1) - 1) As Double
                        For column = 0 To x.GetLength(1) - 1
                            x(0, column) = profiles.Expanded(i, column)
                        Next
                        Dim predicted = snapshot.Predict(x, {labels(i)}, times)
                        Dim profileCurve(times.Length - 1, 2) As Double
                        For row = 0 To times.Length - 1
                            profileCurve(row, 0) = times(row)
                            profileCurve(row, 1) = predicted(row, 3)
                            profileCurve(row, 2) = predicted(row, 2)
                        Next
                        Dim vertices = CoxCurveGeometry.StepVertices(profileCurve)
                        Dim sourceRow = profiles.Source.Cell(i, 0).WorksheetRow
                        Dim key = "profile-" & sourceRow.ToString(CultureInfo.InvariantCulture)
                        Dim name = "Profile " & (i + 1).ToString(CultureInfo.InvariantCulture)
                        Dim groupKey = "stratum-" & ordinals(labels(i)).ToString(CultureInfo.InvariantCulture)
                        adjusted.Add(MakeSeries(key, name, groupKey, If(stratified, labels(i), Nothing), vertices, True, cancellation))
                        If adjustedPoints IsNot Nothing Then AddVertices(adjustedPoints, vertices, i + 1, DisplayLabel(labels(i), stratified))
                    Next
                    series.AddRange(adjusted)
                    If adjustedPoints IsNot Nothing Then points.AddRange(adjustedPoints)
                Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException
                    CoxAnalysisResult.Warning(artifacts, "vertices.precision", "One or more complete profile curves exceed finite precision. Valid predictions at the requested time slots are retained.")
                End Try
            Else
                CoxAnalysisResult.Warning(artifacts, "plot.profile-budget", "The complete profile curves exceed the chart transport budget. The baseline curves remain available.")
            End If
        End If

        If points IsNot Nothing Then
            Dim body(points.Count - 1, VertexColumns - 1) As Object
            For row = 0 To points.Count - 1
                For column = 0 To VertexColumns - 1
                    body(row, column) = points(row)(column)
                Next
            Next
            artifacts.Add(CoxAnalysisResult.Table("survival-vertices", "Cox survival step vertices",
                {"Profile", "Stratum", "Vertex", "Time", "Cumulative hazard", "Survival"}, body,
                note:="Profile 0 is the fitted baseline. Connect the ordered vertices within each profile and stratum."))
        End If

        Try
            Dim timeMaximum = curves.Values.Max(Function(curve) curve(curve.GetUpperBound(0), 0))
            Dim scaled = CoxCurveGeometry.Axis({timeMaximum})
            Dim maximum As Double? = Nothing
            If CoxFitAvailability.Finite(scaled.Max) AndAlso scaled.Max >= timeMaximum AndAlso scaled.Max > 0 Then maximum = scaled.Max
            Dim description = If(series.Any(Function(item) item.Dashed), ProfileDescription, BaselineDescription)
            Dim chart As New ChartDescription(PlotId, PlotId, PlotReference, PlotTitle, PlotTitle, PlotTitle,
                description, ChartKind.XY, ChartAvailability.Available,
                New ChartAxis(ChartScale.Linear, SurvivalChartPresentation.CoxTimeTitle, minimum:=0, maximum:=maximum),
                New ChartAxis(ChartScale.Linear, SurvivalChartPresentation.ProbabilityTitle, minimum:=0,
                              maximum:=SurvivalChartPresentation.MaximumProbability, majorUnit:=SurvivalChartPresentation.ProbabilityMajorUnit),
                series, showLegend:=series.Count > 1, legend:=series.Select(Function(item) New ChartLabel(item.Id, item.Name)))
            artifacts.Add(Plot(chart, cancellation))
        Catch ex As ChartContractException When ex.Code = "chart.empty-geometry"
            artifacts.Add(UnavailablePlot(ChartAvailability.ScientificUnavailable, "The fitted Cox curves have no drawable segment.", cancellation))
        Catch ex As ChartContractException When ex.Code = "chart.resource-limit"
            artifacts.Add(UnavailablePlot(ChartAvailability.TransportUnavailable, capacityMessage, cancellation))
        Catch ex As ArgumentException When GroupedPlotTransportPolicy.IsLimitFailure(ex) OrElse
            GroupedPlotTransportPolicy.IsOversizedTextFailure(ex, strata)
            artifacts.Add(UnavailablePlot(ChartAvailability.TransportUnavailable, capacityMessage, cancellation))
        End Try
    End Sub

    Private Shared Function MakeSeries(key As String, name As String, groupKey As String, groupLabel As String,
                                   vertices As Double(,), adjusted As Boolean, cancellation As CancellationToken) As ChartSeries
        Dim points(vertices.GetUpperBound(0)) As ChartPoint
        For i = 0 To points.Length - 1
            cancellation.ThrowIfCancellationRequested()
            points(i) = New ChartPoint(vertices(i, 0), vertices(i, 1))
        Next
        Return New ChartSeries(key, If(groupLabel Is Nothing, name, name & " · " & groupLabel), ChartSeriesRole.Survival,
            ChartConnection.RightContinuousStep, ChartMarker.NoMarker, points, groupKey, groupLabel,
            dashed:=adjusted, emphasis:=Not adjusted, colorKey:=key, cancellation:=cancellation)
    End Function

    Private Shared Sub AddVertices(target As List(Of Object()), vertices As Double(,), profile As Integer, stratum As String)
        For i = 0 To vertices.GetLength(0) - 1
            target.Add({CObj(profile), stratum, i + 1, vertices(i, 0), vertices(i, 2), vertices(i, 1)})
        Next
    End Sub

    Friend Shared Function UnavailablePlot(availability As ChartAvailability, reason As String,
                                           cancellation As CancellationToken) As OutputPlotArtifact
        Return Plot(New ChartDescription(PlotId, PlotId, PlotReference, PlotTitle, PlotTitle, PlotTitle,
            BaselineDescription, ChartKind.XY, availability, Nothing, Nothing, Nothing, diagnostic:=reason), cancellation)
    End Function

    Private Shared Function Plot(chart As ChartDescription, cancellation As CancellationToken) As OutputPlotArtifact
        Return New OutputPlotArtifact(PlotId, PlotReference, PlotTitle, OutputPlotData.FromPreparedXY(chart, cancellation),
                                      PlotTitle, chart.Description)
    End Function

    Friend Shared Function DisplayLabel(key As String, stratified As Boolean) As String
        Return If(stratified, key, "Overall")
    End Function

    Private Shared Function Fits(artifacts As List(Of OutputArtifact), bodyRows As Long, columns As Integer) As Boolean
        Return (bodyRows + 2) * columns + artifacts.OfType(Of OutputTableArtifact)().
            Sum(Function(table) CLng(table.RowCount) * table.ColumnCount) <= MaximumOutputCells
    End Function
End Class
