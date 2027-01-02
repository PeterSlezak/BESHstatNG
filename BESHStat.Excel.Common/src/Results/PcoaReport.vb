Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate

Public NotInheritable Class PcoaReport
    Public Const MapId As String = "pcoa-map"
    Public Const ShepardId As String = "pcoa-shepard"
    Public Const ScoresId As String = "pcoa-scores-table"
    Public Const SummaryId As String = "pcoa-summary"
    Private Const GroupsLimit As Integer = 24
    Public Const DescriptorOverlayLimit As Integer = 24
    Public Const MaximumMapSeries As Integer = GroupsLimit + DescriptorOverlayLimit
    Public Const OverlayLimitNotice As String = "The map shows objects only because more than 24 descriptors have correlations on both axes. Use the complete descriptor table or select up to 24 descriptors."
    Public Const OverlayNoTipsNotice As String = "The map shows objects only because no descriptor has a resolved correlation on both selected axes. See the descriptor table for statuses."
    Public Const OverlayDescription As String = "Supplementary rays show weighted Pearson correlations multiplied by the largest absolute object coordinate on the two displayed axes. The table gives unscaled correlations."
    Public Const MapDescription As String = "Distances on this map use the selected positive axes. The effective distances may include a correction."
    Private Const ChartPointsLimit As Integer = 5000

    Private Sub New()
    End Sub

    Public Shared Function Create(model As PcoaAnalysisResult, options As PcoaAnalysisOptions,
                                  Optional cancellation As CancellationToken = Nothing,
                                  Optional descriptors As SpreadsheetRangeData = Nothing,
                                  Optional descriptorHeaders As Boolean = True) As OutputDocument
        Dim artifacts As New List(Of OutputArtifact) From {
            Table(SummaryId, "Principal Coordinates Analysis", PcoaWorksheetContract.Summary(model)),
            Table("pcoa-original-spectrum", "Original signed spectrum", PcoaWorksheetContract.Spectrum(model, True)),
            Table("pcoa-effective-spectrum", "Effective signed spectrum", PcoaWorksheetContract.Spectrum(model, False)),
            Table(ScoresId, "Retained positive object coordinates", PcoaWorksheetContract.Scores(model, False, True, cancellation)),
            Table("pcoa-source-roles", "Retained objects and source roles", SourceRoles(model))}
        If options.ShowNegativeAxes Then
            artifacts.Add(Table("pcoa-negative-axes", "Material negative-axis coordinates",
                                PcoaWorksheetContract.Scores(model, True, True, cancellation)))
        End If
        If options.ShowMatrix.HasValue Then
            Dim kind = options.ShowMatrix.Value
            artifacts.Add(Table("pcoa-matrix", MatrixCaption(kind), PcoaWorksheetContract.Matrix(model, kind, True, cancellation)))
        End If
        Dim pairCount = model.Fit.ObjectCount * (model.Fit.ObjectCount - 1) \ 2
        Dim canDrawShepard = options.ShowShepard AndAlso pairCount <= ChartPointsLimit
        Dim pairs As Object(,) = Nothing
        If options.ShowPairs OrElse options.ShowShepard Then
            pairs = PcoaWorksheetContract.Pairs(model, cancellation)
            artifacts.Add(Table("pcoa-pairs", "Dissimilarity pairs and residuals", pairs))
        End If
        Dim vectors As Object(,) = Nothing
        If options.ShowVectors Then
            vectors = PcoaWorksheetContract.Vectors(model, descriptors, descriptorHeaders, cancellation)
            artifacts.Add(Table("pcoa-vectors", "Supplementary descriptor correlations", vectors))
        End If
        If options.ShowMap Then artifacts.Add(Map(model, options.AxisX, options.AxisY, options.ShowLabels, vectors, cancellation))
        If options.ShowScree Then artifacts.Add(SpectrumPlot(model, False, cancellation))
        If options.ShowCumulative Then artifacts.Add(SpectrumPlot(model, True, cancellation))
        If options.ShowShepard Then
            artifacts.Add(If(canDrawShepard, Shepard(pairs, cancellation),
                Unavailable(ShepardId, "Shepard plot", "The full pair set exceeds the 5,000 point chart allowance.", cancellation)))
        End If
        Return New OutputDocument(artifacts)
    End Function

    Private Shared Function MatrixCaption(kind As PcoaMatrix) As String
        Select Case kind
            Case PcoaMatrix.Original : Return "Original unsquared dissimilarities"
            Case PcoaMatrix.Effective : Return "Effective unsquared dissimilarities"
            Case PcoaMatrix.CenteredGram : Return "Weighted-centered Gram matrix B"
            Case PcoaMatrix.WeightedGram : Return "Weighted eigensolver matrix S"
            Case PcoaMatrix.CenteredSquaredDistances : Return "Doubly centered squared distances −2B"
            Case PcoaMatrix.WeightedCenteredSquaredDistances : Return "Weighted doubly centered squared distances −2S"
            Case PcoaMatrix.Fitted : Return "Fitted distances from the retained positive axes"
            Case PcoaMatrix.Residuals : Return "Residuals (effective distance − fitted distance)"
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(kind))
        End Select
    End Function

    Private Shared Function SourceRoles(model As PcoaAnalysisResult) As Object(,)
        Dim result(model.Fit.ObjectCount, 4) As Object
        Dim header = {"Object ID", "Input object", "Source row", "Case weight", "Group"}
        For j = 0 To header.Length - 1
            result(0, j) = header(j)
        Next
        For i = 0 To model.Fit.ObjectCount - 1
            result(i + 1, 0) = model.Ids(i)
            result(i + 1, 1) = model.Cohort(i) + 1
            If model.SourceRows(i) > 0 Then result(i + 1, 2) = model.SourceRows(i)
            result(i + 1, 3) = model.Weights(i)
            result(i + 1, 4) = model.Groups(i)
        Next
        Return result
    End Function

    Public Shared Function ReprojectMap(document As OutputDocument, x As Integer, y As Integer, labels As Boolean,
                                        Optional cancellation As CancellationToken = Nothing) As OutputDocument
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToDictionary(Function(table) table.Id)
        Dim scoreTable = tables(ScoresId)
        Dim scores = scoreTable.Model.Values
        Dim roles = tables("pcoa-source-roles").Model.Values
        Dim vectors As Object(,) = Nothing
        Dim vectorTable As OutputTableArtifact = Nothing
        If tables.TryGetValue("pcoa-vectors", vectorTable) Then
            Dim titled = vectorTable.Model.Values
            ReDim vectors(titled.GetLength(0) - 2, titled.GetUpperBound(1))
            Array.Copy(titled, titled.GetLength(1), vectors, 0, vectors.Length)
        End If
        Dim replacement = Map(scores.GetLength(0) - 2, scores.GetLength(1) - 1, x, y, labels, vectors,
            Function(row, axis) CDbl(scores(row + 2, axis + 1)),
            Function(row) roles(row + 2, 0), Function(row) roles(row + 2, 4),
            Function(row) If(roles(row + 2, 2) Is Nothing, Nothing, CType(CInt(roles(row + 2, 2)), Integer?)),
            Function(row) CInt(roles(row + 2, 1)), cancellation)
        Return New OutputDocument(document.Artifacts.Select(Function(artifact) If(artifact.Id = MapId, replacement, artifact)))
    End Function

    Private Shared Function Map(model As PcoaAnalysisResult, x As Integer, y As Integer, labels As Boolean,
                                vectors As Object(,), cancellation As CancellationToken) As OutputPlotArtifact
        Return Map(model.Fit.ObjectCount, model.Fit.RetainedDimensions, x, y, labels, vectors,
            AddressOf model.Fit.PositiveCoordinate, Function(row) model.Ids(row), Function(row) model.Groups(row),
            Function(row) If(model.SourceRows(row) = 0, Nothing, CType(model.SourceRows(row), Integer?)),
            Function(row) model.Cohort(row) + 1, cancellation)
    End Function

    Private Shared Function Map(count As Integer, dimensions As Integer, x As Integer, y As Integer, labels As Boolean,
                                vectors As Object(,), coordinate As Func(Of Integer, Integer, Double),
                                objectId As Func(Of Integer, Object), grouping As Func(Of Integer, Object),
                                sourceRow As Func(Of Integer, Integer?), selectionRow As Func(Of Integer, Integer),
                                cancellation As CancellationToken) As OutputPlotArtifact
        Const title As String = "Principal coordinates object map"
        If dimensions < 2 Then Return Unavailable(MapId, title, "The fit retained one positive axis. Use the object coordinate table.", cancellation)
        If x < 1 OrElse y < 1 OrElse x = y OrElse x > dimensions OrElse y > dimensions Then
            Return Unavailable(MapId, title, "Choose two distinct retained positive axes.", cancellation)
        End If
        Dim groups As New Dictionary(Of Object, List(Of ChartPoint))
        Dim groupOrder As New List(Of Object)
        Dim blank As New Object()
        For i = 0 To count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim group = If(grouping(i), blank)
            Dim points As List(Of ChartPoint) = Nothing
            If Not groups.TryGetValue(group, points) Then
                If groups.Count = GroupsLimit Then Return Unavailable(MapId, title, "The complete map exceeds the 24 group chart allowance.", cancellation)
                points = New List(Of ChartPoint)()
                groups.Add(group, points)
                groupOrder.Add(group)
            End If
            points.Add(New ChartPoint(coordinate(i, x - 1), coordinate(i, y - 1),
                label:=If(labels, Convert.ToString(objectId(i), CultureInfo.InvariantCulture), Nothing),
                sourceRow:=sourceRow(i), observationKey:="object-" & selectionRow(i).ToString(CultureInfo.InvariantCulture)))
        Next
        Dim series As New List(Of ChartSeries)
        Dim legend As New List(Of ChartLabel)
        For i = 0 To groupOrder.Count - 1
            Dim group = groupOrder(i)
            Dim id = "group-" & i.ToString(CultureInfo.InvariantCulture)
            Dim caption = If(group Is blank, "Objects", Convert.ToString(group, CultureInfo.InvariantCulture))
            series.Add(New ChartSeries(id, caption, ChartSeriesRole.Observation, ChartConnection.Disconnected,
                                       ChartMarker.Point, groups(group), groupKey:=If(group Is blank, Nothing, id), colorKey:=id, cancellation:=cancellation))
            If groupOrder.Count > 1 OrElse group IsNot blank Then legend.Add(New ChartLabel(id, caption))
        Next
        Dim description = MapDescription
        Dim warning As String = Nothing
        If vectors IsNot Nothing Then
            Dim eligible = Enumerable.Range(1, vectors.GetLength(0) - 1).
                Where(Function(row) TypeOf vectors(row, x + 1) Is Double AndAlso TypeOf vectors(row, y + 1) Is Double).
                Take(DescriptorOverlayLimit + 1).ToArray()
            If eligible.Length > DescriptorOverlayLimit Then
                warning = OverlayLimitNotice
            ElseIf eligible.Length = 0 Then
                warning = OverlayNoTipsNotice
            Else
                Dim size = series.SelectMany(Function(item) item.Points).
                    Max(Function(point) Math.Max(Math.Abs(point.X.Value), Math.Abs(point.Y.Value)))
                If legend.Count = 0 Then legend.Add(New ChartLabel(series(0).Id, series(0).Name))
                For Each row In eligible
                    Dim id = "supplementary-" & row.ToString(CultureInfo.InvariantCulture)
                    Dim name = Convert.ToString(vectors(row, 0), CultureInfo.InvariantCulture)
                    Dim points = {New ChartPoint(0.0, 0.0), New ChartPoint(CDbl(vectors(row, x + 1)) * size, CDbl(vectors(row, y + 1)) * size)}
                    series.Add(New ChartSeries(id, name, ChartSeriesRole.Fit, ChartConnection.Straight,
                                               ChartMarker.NoMarker, points, colorKey:=id, cancellation:=cancellation))
                    legend.Add(New ChartLabel(id, name))
                Next
                description &= " " & OverlayDescription
            End If
        End If
        If warning IsNot Nothing Then description &= " " & warning
        Return Chart(MapId, title, description,
            New ChartAxis(ChartScale.Linear, $"Positive axis {x}"), New ChartAxis(ChartScale.Linear, $"Positive axis {y}"),
            series, legend, New ChartTableDependency(ScoresId, 3, 1, count + 2, Math.Max(x, y) + 1), cancellation, warning)
    End Function

    Private Shared Function SpectrumPlot(model As PcoaAnalysisResult, cumulative As Boolean,
                                         cancellation As CancellationToken) As OutputPlotArtifact
        Dim fit = model.Fit
        Dim spectrum = fit.EffectiveSpectrum
        Dim id = If(cumulative, "pcoa-cumulative", "pcoa-scree")
        Dim title = If(cumulative, "Cumulative positive inertia", "Effective signed scree plot")
        Dim points As New List(Of ChartPoint)
        Dim total = 0.0
        Dim count = If(cumulative, spectrum.PositiveCount, spectrum.Count)
        For i = 0 To count - 1
            total += spectrum.PositiveShare(i)
            points.Add(New ChartPoint(i + 1, If(cumulative, total, spectrum.Eigenvalue(i))))
        Next
        Dim series As New ChartSeries(id, title, ChartSeriesRole.Fit,
                                      If(count = 1, ChartConnection.Disconnected, ChartConnection.Straight),
                                      If(count = 1, ChartMarker.Point, ChartMarker.NoMarker), points)
        Return Chart(id, title, title, New ChartAxis(ChartScale.Linear, "Ordered axis"),
            New ChartAxis(ChartScale.Linear, If(cumulative, "Positive inertia fraction", "Signed eigenvalue")), {series}, Nothing,
            New ChartTableDependency("pcoa-effective-spectrum", 3, 1, count + 2, If(cumulative, 5, 2)), cancellation)
    End Function

    Private Shared Function Shepard(pairs As Object(,), cancellation As CancellationToken) As OutputPlotArtifact
        Const title As String = "Shepard plot"
        Dim points As New List(Of ChartPoint)
        Dim maximum = 0.0
        For i = 1 To pairs.GetUpperBound(0)
            cancellation.ThrowIfCancellationRequested()
            Dim effective = CDbl(pairs(i, 3))
            Dim fitted = CDbl(pairs(i, 4))
            maximum = Math.Max(maximum, Math.Max(effective, fitted))
            points.Add(New ChartPoint(effective, fitted))
        Next
        Dim series = {
            New ChartSeries("pairs", "Object pairs", ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point, points),
            New ChartSeries("identity", "Identity line", ChartSeriesRole.Fit, ChartConnection.Straight, ChartMarker.NoMarker,
                            {New ChartPoint(0.0, 0.0), New ChartPoint(maximum, maximum)})}
        Return Chart(ShepardId, title, "Effective versus fitted distance for each unordered pair.",
                     New ChartAxis(ChartScale.Linear, "Effective distance", minimum:=0.0, maximum:=maximum),
                     New ChartAxis(ChartScale.Linear, "Fitted distance", minimum:=0.0, maximum:=maximum), series,
                     {New ChartLabel("pairs", "Object pairs"), New ChartLabel("identity", "Identity line")},
                     New ChartTableDependency("pcoa-pairs", 3, 4, pairs.GetLength(0) + 1, 5), cancellation)
    End Function

    Private Shared Function Chart(id As String, title As String, description As String, x As ChartAxis, y As ChartAxis,
                                  series As IEnumerable(Of ChartSeries), legend As IReadOnlyCollection(Of ChartLabel),
                                  dependency As ChartTableDependency, cancellation As CancellationToken,
                                  Optional warning As String = Nothing) As OutputPlotArtifact
        Dim specification As New ChartDescription(id, id, id, title, title, title, description, ChartKind.XY,
            ChartAvailability.Available, x, y, series, showLegend:=legend IsNot Nothing AndAlso legend.Count > 0,
            legend:=legend, warnings:=If(warning Is Nothing, Nothing, {New ChartLabel("pcoa.overlay", warning)}),
            dependencies:={dependency})
        Return New OutputPlotArtifact(id, id, title, OutputPlotData.FromPreparedXY(specification, cancellation), title, description)
    End Function

    Private Shared Function Unavailable(id As String, title As String, reason As String,
                                        cancellation As CancellationToken) As OutputPlotArtifact
        Dim specification As New ChartDescription(id, id, id, title, title, title, reason, ChartKind.XY,
                                                  ChartAvailability.ScientificUnavailable, Nothing, Nothing, Nothing, diagnostic:=reason)
        Return New OutputPlotArtifact(id, id, title, OutputPlotData.FromPreparedXY(specification, cancellation), title, reason)
    End Function

    Private Shared Function Table(id As String, caption As String, body As Object(,)) As OutputTableArtifact
        Dim titled(body.GetLength(0), body.GetUpperBound(1)) As Object
        titled(0, 0) = caption
        Array.Copy(body, 0, titled, body.GetLength(1), body.Length)
        Return New OutputTableArtifact(id, New ResultTableOutputModel(titled, titleRows:=1, headerTopRows:=1), caption)
    End Function
End Class
