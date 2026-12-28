Option Strict On

Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
<DoNotParallelize>
Public Class ChartVectorGeometryTests
    <TestMethod>
    Public Sub PreparedStepsKeepIndicesAndGaps()
        Dim source = New ChartSeries("path", "Path", ChartSeriesRole.Survival,
            ChartConnection.RightContinuousStep, ChartMarker.NoMarker,
            {New ChartPoint(1, 0), New ChartPoint(10, 0), New ChartPoint(10, 3),
             New ChartPoint(20, Nothing), New ChartPoint(100, 4), New ChartPoint(1000, 4)}, groupKey:="A")
        Dim runs = ChartVectorGeometry.Runs(source, Function(p) p.X.Value).ToArray()
        Dim x = New ChartVectorAxis(1, 1000, 40, 400, True, ChartAxisOrder.Reverse)
        Dim y = New ChartVectorAxis(0, 5, 130, 30, False, ChartAxisOrder.Forward)
        Assert.AreEqual(2, runs.Length)
        CollectionAssert.AreEqual(New Integer?() {0, 1, 2}, runs(0).Vertices.Select(Function(v) v.PointIndex).ToArray())
        CollectionAssert.AreEqual(New Integer?() {4, 5}, runs(1).Vertices.Select(Function(v) v.PointIndex).ToArray())
        CollectionAssert.AreEqual({400.0, 280.0, 280.0, 160.0, 40.0},
                                  runs.SelectMany(Function(run) run.Vertices.Select(Function(v) x.Map(v.Position.X))).ToArray())
        CollectionAssert.AreEqual({130.0, 130.0, 70.0, 50.0, 50.0},
                                  runs.SelectMany(Function(run) run.Vertices.Select(Function(v) y.Map(v.Position.Y))).ToArray())
        Assert.IsTrue(runs.All(Function(run) Not run.Closed AndAlso run.GroupKey = "A" AndAlso run.SeriesId = "path"))
        Assert.ThrowsException(Of ChartContractException)(Sub() x.Map(0))
    End Sub

    <TestMethod>
    Public Sub ImplicitCornerIsNotAnObservation()
        Dim source = New ChartSeries("path", "Path", ChartSeriesRole.Survival,
            ChartConnection.RightContinuousStep, ChartMarker.NoMarker, {New ChartPoint(1, 0), New ChartPoint(10, 3)})
        Dim run = ChartVectorGeometry.Runs(source, Function(p) p.X.Value).Single()
        Assert.AreEqual(3, run.Vertices.Count)
        Assert.AreEqual(10.0, run.Vertices(1).Position.X)
        Assert.AreEqual(0.0, run.Vertices(1).Position.Y)
        Assert.IsFalse(run.Vertices(1).PointIndex.HasValue)
        Assert.AreEqual(1, run.Vertices(2).PointIndex.Value)
    End Sub

    <TestMethod>
    Public Sub MalformedRingCannotCloseAcrossMissingData()
        Dim source = New ChartSeries("box", "Box", ChartSeriesRole.Observation,
            ChartConnection.FilledPolygon, ChartMarker.NoMarker,
            {New ChartPoint(0, 0), New ChartPoint(4, 0), New ChartPoint(4, Nothing), New ChartPoint(0, 0)})
        Dim failure = Assert.ThrowsException(Of ChartContractException)(
            Sub() ChartVectorGeometry.Runs(source, Function(p) p.X.Value).ToArray())
        Assert.AreEqual("chart.invalid-polygon", failure.Code)
    End Sub

    <TestMethod>
    Public Sub ExactCubicKeepsControlsAndEndpoints()
        Dim connector = New ChartVectorConnector(New ChartVectorPoint(0, 0), New ChartVectorPoint(2, 0),
            New ChartVectorPoint(0, 2), New ChartVectorPoint(2, 2))
        Assert.AreEqual(0.0, connector.At(0).X)
        Assert.AreEqual(2.0, connector.At(1).X)
        Assert.AreEqual(1.0, connector.At(0.5).X)
        Assert.AreEqual(1.5, connector.At(0.5).Y)
        Assert.AreEqual(0.0, connector.FirstControl.Value.X - connector.Start.X)
        Assert.AreEqual(6.0, 3 * (connector.FirstControl.Value.Y - connector.Start.Y))
        Assert.AreEqual(0.0, connector.Finish.X - connector.SecondControl.Value.X)
        Assert.AreEqual(-6.0, 3 * (connector.Finish.Y - connector.SecondControl.Value.Y))
        Dim line = New ChartVectorConnector(connector.Start, connector.Finish)
        Assert.IsFalse(line.FirstControl.HasValue)
        Assert.AreEqual(0.0, line.At(0.5).Y)
    End Sub

    <TestMethod>
    Public Sub ProtectedPlacementUsesFreeSpaceInsideADiagonalMarksBounds()
        Dim region As New ChartLabelBounds(0, 0, 210, 210)
        Dim anchor As New ChartVectorPoint(100, 100)
        Dim request As New ChartLabelRequest("fitted", anchor, 55, 25, region, ChartLabelPosition.Callout)
        Dim marks = {New ChartLabelStroke(New ChartVectorPoint(0, 0), New ChartVectorPoint(210, 210), 1.5),
                     New ChartLabelStroke(New ChartVectorPoint(162, 85), New ChartVectorPoint(162, 85), 4)}
        Dim placement = ChartLabelPlacement.PlaceProtected({request}, marks, region)
        Assert.IsNotNull(placement)
        Dim panel = placement(0).Bounds
        Assert.IsTrue(panel.Right < panel.Y OrElse panel.Bottom < panel.X)
        Assert.AreEqual(anchor, placement(0).Leader.Value.Start)
        Dim blocked = {New ChartLabelStroke(anchor, anchor, 220)}
        Assert.IsNull(ChartLabelPlacement.PlaceProtected({request}, blocked, region))
        Using cancelled As New CancellationTokenSource()
            cancelled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() ChartLabelPlacement.PlaceProtected({request}, marks, region, cancelled.Token))
        End Using
    End Sub

    <TestMethod>
    Public Sub LabelPlacementKeepsSemanticOrderAndReservedRegions()
        Dim allowed = New ChartLabelBounds(0, 0, 140, 180)
        Dim anchor = New ChartVectorPoint(70, 90)
        Dim requests = {New ChartLabelRequest("B", anchor, 55, 20, allowed, ChartLabelPosition.Callout),
                        New ChartLabelRequest("A", anchor, 55, 20, allowed, ChartLabelPosition.Callout),
                        New ChartLabelRequest("legend", New ChartVectorPoint(10, 150), 75, 20,
                                              allowed, ChartLabelPosition.AlignedStart)}
        Dim reserved = {New ChartLabelBounds(75, 60, 60, 28)}
        Dim placement = ChartLabelPlacement.Place(requests, reserved)
        Assert.IsNotNull(placement)
        CollectionAssert.AreEqual({"B", "A", "legend"}, placement.Select(Function(item) item.Id).ToArray())
        Assert.AreEqual(55.0, placement(0).Bounds.Width)
        Assert.AreEqual(anchor, placement(0).Leader.Value.Start)
        Assert.AreEqual(anchor, placement(1).Leader.Value.Start)
        Assert.AreNotEqual(placement(0).Bounds, placement(1).Bounds)
        Assert.IsFalse(placement(2).Leader.HasValue)
        Assert.IsNull(ChartLabelPlacement.Place(requests, {allowed}))
        Using cancelled As New CancellationTokenSource()
            cancelled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() ChartLabelPlacement.Place(requests, reserved, cancelled.Token))
            Dim series = New ChartSeries("path", "Path", ChartSeriesRole.Observation,
                ChartConnection.Straight, ChartMarker.NoMarker, {New ChartPoint(0, 0), New ChartPoint(1, 1)})
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() ChartVectorGeometry.Runs(series, Function(p) p.X.Value, cancelled.Token).ToArray())
        End Using
    End Sub
End Class
