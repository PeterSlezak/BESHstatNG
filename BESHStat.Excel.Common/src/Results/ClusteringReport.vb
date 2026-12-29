Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate

Friend NotInheritable Class ClusteringReport
    Friend Const PlotId As String = "hierarchical-dendrogram"
    Private Const AssignmentsId As String = "cluster-source-assignments"
    Private Const ScheduleId As String = "cluster-complete-schedule"

    Private Sub New()
    End Sub

    Friend Shared Function Create(input As PreparedClusteringInput, options As ClusteringAnalysisOptions,
                                  projection As MultivariateClusteringProjection, original As Object(,),
                                  km As KMeansClusterResult, hc As HierarchicalClusterResult, cut As MultivariateClusterCutRequest,
                                  cancellation As CancellationToken) As OutputDocument
        Dim artifacts As New List(Of OutputArtifact)
        Dim active = projection.Observations.Where(Function(row) row.ActiveOrdinal.HasValue).Count()
        Dim summary As Object(,) = {
            {"Source workbook", MultivariateSourcePresentation.WorkbookDisplayName(input.Frame.WorkbookName)},
            {"Source worksheet", input.Frame.WorksheetName}, {"Source range", input.Frame.SourceAddress},
            {"Label range", input.LabelFrame?.SourceAddress}, {"Starting-center range", input.CentersFrame?.SourceAddress},
            {"Requested observations", Math.Max(options.RequestedObservationRows, projection.Observations.Count)},
            {"Acquired observations", projection.Observations.Count},
            {"Excluded by Office Input limit", Math.Max(0, options.RequestedObservationRows - projection.Observations.Count)},
            {"Analyzed observations", active},
            {"Core listwise deletions", projection.Observations.Count - active}, {"Features", input.Variables.Length}}
        artifacts.Add(Table("cluster-source", "Clustering source and sample", summary, 0))

        Dim assignments = AssignmentTable(input, projection, km, cancellation)
        artifacts.Add(assignments)
        If hc IsNot Nothing Then artifacts.Add(Schedule(projection, cancellation))
        Dim modelIndex As Integer = 0
        For Each item In projection.Report.Document.Tables
            cancellation.ThrowIfCancellationRequested()
            modelIndex += 1
            ' Office publishes the linked assignments, leaf positions and complete schedule below.
            ' The historical Core sections use input ordinals under the OriginalRow caption.
            Dim title = projection.Sections(modelIndex - 1).Title
            If title IsNot Nothing AndAlso (title.Contains("Assignment") OrElse title.Contains("Membership") OrElse
                title.Contains("Agglomeration") OrElse title.Contains("Leaf Order") OrElse title.Contains("Removed")) Then Continue For
            artifacts.Add(New OutputTableArtifact("cluster-model-" & Number(modelIndex), item.Model, title))
        Next
        If km IsNot Nothing Then
            Dim starts As Object(,) = {{"Starts evaluated", km.StartsEvaluated}, {"Selected start (one-based)", km.SelectedStart},
                {"Effective seed", km.RandomSeedUsed}, {"Iterations in selected start", km.Iterations}, {"Converged", km.Converged}}
            artifacts.Add(Table("cluster-replay", "K-means replay", starts, 0))
            Dim sizes = Grid(km.ClusterSizes.Length, {"Cluster", "Size", "Within-cluster SS"})
            For i = 0 To km.ClusterSizes.Length - 1
                sizes(i + 1, 0) = i + 1
                sizes(i + 1, 1) = km.ClusterSizes(i)
                sizes(i + 1, 2) = km.WithinClusterSSByCluster(i)
            Next
            artifacts.Add(Table("cluster-sizes", "Cluster sizes and within-cluster sums of squares", sizes))
            If km.ClusterSizes.Contains(0) Then artifacts.Add(New OutputDiagnosticArtifact("cluster-empty", OutputDiagnosticSeverity.Warning,
                "clustering.empty-clusters", "At least one fitted cluster contains no observations. Review the cluster sizes and recovery policy.", "clusters"))
        End If
        Dim variableMap = Grid(input.Variables.Length, {"Feature position", "Column key", "Selected column", "Worksheet column", "Name", "Location", "Scale"})
        Dim locations = If(km Is Nothing, hc?.StandardizationLocations, km.StandardizationLocations)
        Dim scales = If(km Is Nothing, hc?.StandardizationScales, km.StandardizationScales)
        For i = 0 To input.Variables.Length - 1
            Dim cell = input.Frame.Cell(0, input.Variables(i))
            variableMap(i + 1, 0) = i + 1
            variableMap(i + 1, 1) = projection.Variables(i).SourceKey
            variableMap(i + 1, 2) = cell.SelectedColumn
            variableMap(i + 1, 3) = cell.WorksheetColumn
            variableMap(i + 1, 4) = projection.Variables(i).Name
            variableMap(i + 1, 5) = locations(i)
            variableMap(i + 1, 6) = scales(i)
        Next
        artifacts.Add(Table("cluster-features", "Feature identities and fitted preprocessing", variableMap))
        artifacts.Add(Table("cluster-original", "Original selected feature values", original))
        artifacts.Add(WorkingValues(input, projection, options.Standardization, locations, scales, active, cancellation))
        If input.Centers IsNot Nothing Then artifacts.Add(StartingCenters(input, projection, cancellation))

        If hc IsNot Nothing Then
            Dim inverted = hc.HasMergeInversion()
            Dim tied = options.Cut = HierarchicalMembershipDisplayMode.ByClusterCount AndAlso hc.CountCutSplitsTiedHeights(options.Clusters)
            If inverted Then artifacts.Add(Warning("cluster-inversion", "clustering.inversion",
                HierarchicalClusterResult.InversionWarning))
            If tied Then artifacts.Add(Warning("cluster-tied-cut", "clustering.tied-cut",
                HierarchicalClusterResult.TiedCutWarning))
            If options.Plot Then
                cancellation.ThrowIfCancellationRequested()
                Dim scheduleTable = artifacts.OfType(Of OutputTableArtifact)().Single(Function(item) item.Id = ScheduleId)
                artifacts.Add(Dendrogram(options, hc, cut, projection, assignments, scheduleTable, cancellation))
            End If
        End If
        Return New OutputDocument(artifacts)
    End Function

    Private Shared Function WorkingValues(input As PreparedClusteringInput, projection As MultivariateClusteringProjection,
                                          scaling As ClusterStandardizationMode, locations As Double(), scales As Double(),
                                          active As Integer, cancellation As CancellationToken) As OutputTableArtifact
        Dim values = Grid(active, {"Observation key", "Worksheet row"}.Concat(projection.Variables.Select(Function(item) item.Name)).ToArray())
        For Each row In projection.Observations
            cancellation.ThrowIfCancellationRequested()
            If Not row.ActiveOrdinal.HasValue Then Continue For
            Dim destination = row.ActiveOrdinal.Value
            values(destination, 0) = RowKey(row.InputOrdinal, input.FirstRow)
            values(destination, 1) = row.SourceRowId
            For feature = 0 To input.Variables.Length - 1
                values(destination, feature + 2) = ClusterAnalysisHelpers.TransformValue(
                    input.Data(row.InputOrdinal - 1, feature), scaling, locations(feature), scales(feature))
            Next
        Next
        Return Table("cluster-working", "Analyzed feature values (working scale)", values)
    End Function

    Private Shared Function StartingCenters(input As PreparedClusteringInput, projection As MultivariateClusteringProjection,
                                            cancellation As CancellationToken) As OutputTableArtifact
        Dim values = Grid(input.Centers.GetLength(0), {"Center", "Worksheet row"}.Concat(
            projection.Variables.Select(Function(item) item.Name)).ToArray())
        For row = 0 To input.Centers.GetUpperBound(0)
            cancellation.ThrowIfCancellationRequested()
            values(row + 1, 0) = row + 1
            values(row + 1, 1) = input.CentersFrame.Cell(row, 0).WorksheetRow
            For feature = 0 To input.Variables.Length - 1
                values(row + 1, feature + 2) = input.Centers(row, feature)
            Next
        Next
        Return Table("cluster-starting-centers", "Supplied starting centers (original scale)", values)
    End Function

    Private Shared Function AssignmentTable(input As PreparedClusteringInput, projection As MultivariateClusteringProjection,
                                        km As KMeansClusterResult, cancellation As CancellationToken) As OutputTableArtifact
        Dim values = Grid(projection.Observations.Count,
            {"Observation key", "Selected row", "Worksheet row", "Label", "Status", "Blank feature keys",
             "Active position", "Cluster", If(km Is Nothing, "Leaf position", "Distance to center"), "Label worksheet column"})
        For Each row In projection.Observations
            cancellation.ThrowIfCancellationRequested()
            Dim index = row.InputOrdinal
            Dim cell = input.Frame.Cell(index - 1 + input.FirstRow, input.Variables(0))
            values(index, 0) = RowKey(index, input.FirstRow)
            values(index, 1) = cell.SelectedRow
            values(index, 2) = row.SourceRowId
            values(index, 3) = row.DisplayLabel
            values(index, 4) = If(row.ActiveOrdinal.HasValue, "Analyzed", "Removed by Core listwise deletion")
            values(index, 5) = input.MissingColumns(index - 1)
            values(index, 6) = row.ActiveOrdinal
            values(index, 7) = row.Membership
            values(index, 8) = If(km Is Nothing, CObj(row.LeafPosition),
                If(row.ActiveOrdinal.HasValue, CObj(km.DistanceToAssignedCenter(row.ActiveOrdinal.GetValueOrDefault() - 1)), Nothing))
            If input.LabelFrame IsNot Nothing Then values(index, 9) = input.LabelFrame.Cell(index - 1, 0).WorksheetColumn
        Next
        Return Table(AssignmentsId, "Observation assignments and exclusions", values)
    End Function

    Private Shared Function Schedule(projection As MultivariateClusteringProjection, cancellation As CancellationToken) As OutputTableArtifact
        Dim values = Grid(projection.Merges.Count, {"Step", "Left child", "Right child", "Parent", "Size", "Height"})
        For Each merge In projection.Merges
            cancellation.ThrowIfCancellationRequested()
            Dim row = merge.StepNumber
            values(row, 0) = row
            values(row, 1) = merge.LeftId
            values(row, 2) = merge.RightId
            values(row, 3) = merge.InternalId
            values(row, 4) = merge.Size
            values(row, 5) = merge.Height
        Next
        Return Table(ScheduleId, "Agglomeration schedule", values)
    End Function

    Private Shared Function Dendrogram(options As ClusteringAnalysisOptions, fit As HierarchicalClusterResult,
                                       cut As MultivariateClusterCutRequest, projection As MultivariateClusteringProjection,
                                       assignments As OutputTableArtifact, schedule As OutputTableArtifact,
                                       cancellation As CancellationToken) As OutputPlotArtifact
        Dim request As New MultivariateDendrogramRequest(options.HeightMode, options.Orientation, options.LabelMode, cut)
        Dim layout = request.CreateDrawingLayout(fit, cancellation)
        cancellation.ThrowIfCancellationRequested()
        Dim geometry As New DendrogramChartGeometry(layout)
        Dim presentation As New DendrogramChartPresentation(geometry, request.LabelMode)
        Dim series As New List(Of ChartSeries) From {LineSeries("tree", presentation.BaseSeries(), &H39475B, False, cancellation)}
        For Each cluster In presentation.Clusters()
            Dim slot = cluster.SourceOrdinals(0)
            Dim ole = ClusterAnalysisHelpers.GetClusterSeriesColor(slot)
            Dim rgb = ((ole And &HFF) << 16) Or (ole And &HFF00) Or ((ole >> 16) And &HFF)
            series.Add(LineSeries("cluster-" & Number(slot + 1), cluster, rgb, False, cancellation))
        Next
        Dim marker = presentation.CutSeries()
        If marker IsNot Nothing Then series.Add(LineSeries("cut", marker, &H566375, True, cancellation))

        Dim leaves = presentation.LeafSeries()
        If leaves IsNot Nothing Then
            Dim points As New List(Of ChartPoint)
            Dim x = leaves.XValues, y = leaves.YValues, labels = leaves.Labels, ordinals = leaves.SourceOrdinals
            For i = 0 To x.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim row = projection.Observations(ordinals(i) - 1)
                Dim key = RowKey(ordinals(i), If(options.Header = SpreadsheetHeaderMode.Required, 1, 0))
                points.Add(New ChartPoint(x(i), y(i), label:=labels(i), sourceRow:=row.SourceRowId, observationKey:=key))
            Next
            series.Add(New ChartSeries("leaves", "Observations", ChartSeriesRole.Observation, ChartConnection.Disconnected,
                                       ChartMarker.Point, points, cancellation:=cancellation))
        End If

        Dim bounds = geometry.Bounds()
        Dim vertical = options.Orientation = DendrogramOrientation.Top OrElse options.Orientation = DendrogramOrientation.Bottom
        Dim observationTitle = If(options.LabelMode = DendrogramLabelMode.AxisTitle, geometry.SuggestedAxisTitle(), "")
        Dim heightTitle = presentation.DistanceTitle(DendrogramChartPresentation.HeightTitle(options.HeightMode, options.Linkage, options.Distance))
        Dim heightAxis = geometry.HeightAxis()
        Dim id = PlotId & "-" & options.Orientation.ToString().ToLowerInvariant()
        If Not ClusterAnalysisHelpers.IsFiniteNumber(bounds.XMax - bounds.XMin) OrElse
            Not ClusterAnalysisHelpers.IsFiniteNumber(bounds.YMax - bounds.YMin) Then
            Dim unavailable As New ChartDescription(id, id, id, request.Title, request.Title, "Hierarchical clustering",
                "The chart bounds exceed the drawing coordinate range.", ChartKind.XY, ChartAvailability.TransportUnavailable,
                Nothing, Nothing, Nothing, diagnostic:="clustering.chart-bounds")
            Return New OutputPlotArtifact(id, id, unavailable.Purpose, OutputPlotData.FromPreparedXY(unavailable, cancellation),
                                          unavailable.Caption, unavailable.Description)
        End If
        Dim xAxis As New ChartAxis(ChartScale.Linear, If(vertical, observationTitle, heightTitle), minimum:=bounds.XMin, maximum:=bounds.XMax,
                                   majorUnit:=If(vertical, Nothing, CType(heightAxis.MajorUnit, Double?)))
        Dim yAxis As New ChartAxis(ChartScale.Linear, If(vertical, heightTitle, observationTitle), minimum:=bounds.YMin, maximum:=bounds.YMax,
                                   majorUnit:=If(vertical, CType(heightAxis.MajorUnit, Double?), Nothing))
        Dim description = "Branches show the fitted merge sequence. Use observation assignments for the selected membership."
        Dim chart As New ChartDescription(id, id, id, request.Title, request.Title, "Hierarchical clustering", description,
            ChartKind.XY, ChartAvailability.Available, xAxis, yAxis, series,
            dependencies:={Dependency(assignments), Dependency(schedule)})
        Return New OutputPlotArtifact(id, id, chart.Purpose, OutputPlotData.FromPreparedXY(chart, cancellation), chart.Caption, description)
    End Function

    Private Shared Function LineSeries(id As String, line As MultivariatePointSeries, color As Integer, dashed As Boolean,
                                       cancellation As CancellationToken) As ChartSeries
        Dim x = line.XValues, y = line.YValues
        Return New ChartSeries(id, line.Name, If(dashed, ChartSeriesRole.Reference, ChartSeriesRole.Unspecified),
            ChartConnection.Straight, ChartMarker.NoMarker,
            Enumerable.Range(0, x.Length).Select(Function(i) New ChartPoint(x(i), y(i))),
            color:=color, dashed:=dashed, cancellation:=cancellation)
    End Function

    Private Shared Function Dependency(table As OutputTableArtifact) As ChartTableDependency
        Return New ChartTableDependency(table.Id, table.Model.TitleRows + table.Model.HeaderTopRows + 1, 1,
                                        table.RowCount, table.ColumnCount)
    End Function

    Private Shared Function Table(id As String, title As String, values As Object(,), Optional headers As Integer = 1) As OutputTableArtifact
        Dim result(values.GetLength(0), values.GetUpperBound(1)) As Object
        result(0, 0) = title
        Array.Copy(values, 0, result, values.GetLength(1), values.Length)
        Return New OutputTableArtifact(id, New ResultTableOutputModel(result, titleRows:=1, headerTopRows:=headers), title)
    End Function

    Private Shared Function Grid(rows As Integer, headers As String()) As Object(,)
        Dim values(rows, headers.Length - 1) As Object
        For column = 0 To headers.Length - 1
            values(0, column) = headers(column)
        Next
        Return values
    End Function

    Private Shared Function Warning(id As String, code As String, message As String) As OutputDiagnosticArtifact
        Return New OutputDiagnosticArtifact(id, OutputDiagnosticSeverity.Warning, code, message, "cut")
    End Function

    Private Shared Function RowKey(inputOrdinal As Integer, headerRows As Integer) As String
        Return "row-" & Number(inputOrdinal + headerRows)
    End Function

    Private Shared Function Number(value As Integer) As String
        Return ClusteringApplicationService.Number(value)
    End Function
End Class
