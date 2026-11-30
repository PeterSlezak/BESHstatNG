Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Globalization
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG, BESHStatNG.Core

<TestClass>
Public Class ViolinConnections49Tests
    Public Shared Function Sample() As ViolinPlotResult
        Return ViolinPlotCore.Compute({1, 3, 10, 12, 14, -4, 0}, {"Z", "Z", "A", "A", "A", "M", "M"})
    End Function

    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)>
    Public Sub ExistingStatisticsExactCentresOrderProvenanceAndCopies(roleNumber As Integer)
        Dim result = Sample(), role = CType(roleNumber, ViolinSummaryRole)
        Dim positions = {3.0, 1.0, 9.0}
        Dim density = result.Series.Select(Function(s) s.Density).ToArray()
        Dim widths = result.Series.Select(Function(s) s.ScaledHalfWidths).ToArray()
        Dim path = ViolinSummaryPaths.Build(result, positions, role)
        Dim expected = New Double()() {New Double() {2, 12, -2}, New Double() {1, 10, -4}, New Double() {3, 14, 0}}
        CollectionAssert.AreEqual(expected(roleNumber), path.Anchors.Select(Function(a) a.Y.Value).ToArray())
        CollectionAssert.AreEqual({"Z", "A", "M"}, path.Anchors.Select(Function(a) a.GroupName).ToArray())
        CollectionAssert.AreEqual(positions, path.Anchors.Select(Function(a) a.X).ToArray())
        CollectionAssert.AreEqual({True, False, False}, path.Anchors.Select(Function(a) a.StartsSegment).ToArray())
        For i As Integer = 0 To 2
            Assert.AreEqual(i, path.Anchors(i).GroupOrdinal)
            CollectionAssert.AreEqual(result.Series(i).SourceObservationOrdinals, path.Anchors(i).SourceObservationOrdinals)
            Dim copy = path.Anchors(i).SourceObservationOrdinals : copy(0) = -100
            CollectionAssert.AreEqual(result.Series(i).SourceObservationOrdinals, path.Anchors(i).SourceObservationOrdinals)
            CollectionAssert.AreEqual(density(i), result.Series(i).Density)
            CollectionAssert.AreEqual(widths(i), result.Series(i).ScaledHalfWidths)
        Next
        Dim anchors = path.Anchors : anchors(0) = Nothing : positions(0) = 77
        Assert.AreEqual(3.0, path.Anchors(0).X)
        CollectionAssert.AreEqual(expected(roleNumber), ViolinSummaryPaths.Build(result, {3, 1, 9}, role).Anchors.Select(Function(a) a.Y.Value).ToArray())
    End Sub

    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub CurrentMissingAndCategoryIdentitySemanticsAreNotRegrouped(culture As String)
        Dim old = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim r = ViolinPlotCore.Compute({Double.NaN, 1, 3, 5, 7, 9, 11, 13, 100, 101, 103},
                New Object() {"empty", " Z ", "Z", 1, "1", "1.0", "z", "z", Nothing, "", DBNull.Value})
            Assert.AreEqual(3, r.GroupCount)
            Dim path = ViolinSummaryPaths.Build(r, New ViolinPlotDomainData(r).GroupPositions, ViolinSummaryRole.Mean)
            CollectionAssert.AreEqual({"Z", "1", "z"}, path.Anchors.Select(Function(a) a.GroupName).ToArray())
            Assert.AreEqual("System.Int32", path.Anchors(1).GroupValueType)
            Assert.AreEqual("1", path.Anchors(1).GroupValueText)
            CollectionAssert.AreEqual({3, 4, 5}, path.Anchors(1).SourceObservationOrdinals)
            CollectionAssert.AreEqual({2.0, 7.0, 12.0}, path.Anchors.Select(Function(a) a.Y.Value).ToArray())
            'NaN continuous rows are omitted. Current Core admits numeric NaN labels
            'as a category: record the actual policy rather than silently changing it.
            Dim nanLabel = ViolinPlotCore.Compute({1, 3}, New Object() {Double.NaN, Double.NaN})
            Assert.AreEqual(1, nanLabel.GroupCount)
            Assert.AreEqual(2.0, ViolinSummaryPaths.Build(nanLabel, {1}, ViolinSummaryRole.Mean).Anchors(0).Y.Value)
        Finally
            CultureInfo.CurrentCulture = old
        End Try
    End Sub

    <TestMethod>
    Public Sub OmittedGroupsSingletonTiesAndSingleGroupDoNotInventAnchors()
        Dim r = ViolinPlotCore.Compute({Double.NaN, 5, 2, 2, Double.NaN}, {"empty", "single", "constant", "constant", "empty2"})
        For Each role In {ViolinSummaryRole.Mean, ViolinSummaryRole.Minimum, ViolinSummaryRole.Maximum}
            Dim path = ViolinSummaryPaths.Build(r, New ViolinPlotDomainData(r).GroupPositions, role)
            CollectionAssert.AreEqual({1.0, 2.0}, path.Anchors.Select(Function(a) a.X).ToArray())
            CollectionAssert.AreEqual({5.0, 2.0}, path.Anchors.Select(Function(a) a.Y.Value).ToArray())
        Next
        Dim one = ViolinPlotCore.Compute({5}, {"single"})
        Assert.AreEqual(1, ViolinSummaryPaths.Build(one, {1}, ViolinSummaryRole.Mean).Anchors.Length)
        Assert.ThrowsException(Of ArgumentException)(Sub() ViolinPlotCore.Compute({Double.NaN, 1}, {"a", Nothing}))
        Assert.ThrowsException(Of ArgumentException)(Sub() ViolinPlotCore.Compute(New Double() {}, New Object() {}))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() ViolinPlotCore.Compute({Double.PositiveInfinity}, {"a"}))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() ViolinPlotCore.Compute({Double.NegativeInfinity}, {"a"}))
        'Missing group admission precedes the infinite-continuous rejection.
        Assert.AreEqual(1, ViolinPlotCore.Compute({Double.PositiveInfinity, 2}, {Nothing, "a"}).UsableObservationCount)
    End Sub

    <TestMethod>
    Public Sub AdmittedNonfiniteMeanRetainsItsSlotAndBreaksBothEdges()
        Dim r = ViolinPlotCore.Compute({1, 3, 1.0E308, 1.0E308, 10, 12}, {"a", "a", "b", "b", "c", "c"},
            New ViolinPlotOptions With {.BandwidthRule = ViolinBandwidthRule.Manual, .ManualBandwidth = 1.0E294, .GridPoints = 32})
        Assert.IsTrue(Double.IsInfinity(r.Series(1).Mean))
        Dim means = ViolinSummaryPaths.Build(r, {1, 2, 3}, ViolinSummaryRole.Mean)
        Assert.IsFalse(means.Anchors(1).Y.HasValue)
        Assert.AreEqual(2.0, means.Anchors(1).X)
        CollectionAssert.AreEqual({True, True, True}, means.Anchors.Select(Function(a) a.StartsSegment).ToArray())
        For Each role In {ViolinSummaryRole.Minimum, ViolinSummaryRole.Maximum}
            Assert.AreEqual(1.0E308, ViolinSummaryPaths.Build(r, {1, 2, 3}, role).Anchors(1).Y.Value)
        Next
    End Sub

    <TestMethod>
    Public Sub InvalidBuilderInputsAreRejected()
        Assert.ThrowsException(Of ArgumentNullException)(Sub() ViolinSummaryPaths.Build(Nothing, {1}, ViolinSummaryRole.Mean))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() ViolinSummaryPaths.Build(Sample(), Nothing, ViolinSummaryRole.Mean))
        Assert.ThrowsException(Of ArgumentException)(Sub() ViolinSummaryPaths.Build(Sample(), {1}, ViolinSummaryRole.Mean))
        Assert.ThrowsException(Of ArgumentException)(Sub() ViolinSummaryPaths.Build(Sample(), {1, Double.NaN, 3}, ViolinSummaryRole.Mean))
        Assert.ThrowsException(Of ArgumentException)(Sub() ViolinSummaryPaths.Build(Sample(), {1, 2, Double.PositiveInfinity}, ViolinSummaryRole.Mean))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() ViolinSummaryPaths.Build(Sample(), {1, 2, 3}, CType(99, ViolinSummaryRole)))
    End Sub

    <TestMethod>
    Public Sub ClipUsesIntersectionsAndDoesNotFabricateBoundaryLines()
        Dim edge = ViolinSummaryPaths.ClipEdge(1, -4, 3, 8, 0, 2)
        Assert.AreEqual(1 + 2.0 / 3, edge.X(0), 0.000000000001)
        Assert.AreEqual(2.0, edge.X(1), 0.000000000001)
        CollectionAssert.AreEqual({0.0, 2.0}, edge.Y)
        Assert.IsNull(ViolinSummaryPaths.ClipEdge(1, 3, 2, 7, 0, 2))
        Assert.IsNull(ViolinSummaryPaths.ClipEdge(1, -3, 2, -7, 0, 2))
        CollectionAssert.AreEqual({2.0, 2.0}, ViolinSummaryPaths.ClipEdge(1, 2, 2, 2, 0, 2).Y)
        Assert.ThrowsException(Of ArgumentException)(Sub() ViolinSummaryPaths.ClipEdge(1, 2, 2, 2, 2, 2))
        Assert.ThrowsException(Of ArgumentException)(Sub() ViolinSummaryPaths.ClipEdge(1, Double.NaN, 2, 2, 0, 2))
        Dim tiny = ViolinSummaryPaths.ClipEdge(1, -1.0E-308, 2, 1.0E-308, -1.0E308, 0)
        CollectionAssert.AreEqual({1.0, 1.5}, tiny.X)
        Assert.AreEqual(0.0, tiny.Y(1))
        Dim huge = ViolinSummaryPaths.ClipEdge(1, -1.0E308, 2, 1.0E308, -1, 1)
        CollectionAssert.AreEqual({1.5, 1.5}, huge.X)
        CollectionAssert.AreEqual({-1.0, 1.0}, huge.Y)
    End Sub

    <DataTestMethod><DataRow(1.0E16)><DataRow(1.0E308)>
    Public Sub NarrowVisibleSpanSurvivesEqualRoundedFractionsAndX(magnitude As Double)
        Dim forward = ViolinSummaryPaths.ClipEdge(1, -magnitude, 2, magnitude, -1, 1)
        CollectionAssert.AreEqual({1.5, 1.5}, forward.X)
        CollectionAssert.AreEqual({-1.0, 1.0}, forward.Y)
        Dim reverse = ViolinSummaryPaths.ClipEdge(2, magnitude, 1, -magnitude, -1, 1)
        CollectionAssert.AreEqual({1.5, 1.5}, reverse.X)
        CollectionAssert.AreEqual({1.0, -1.0}, reverse.Y)
    End Sub

    <TestMethod>
    Public Sub NearbyOffsetValuesUseActualBinary64Differences()
        Dim low = 1.0E9 + 2.0E-7, high = 1.0E9 + 6.0E-7
        Dim forward = ViolinSummaryPaths.ClipEdge(1, 1.0E9, 2, 1.0E9 + 1.0E-6, low, high)
        CollectionAssert.AreEqual({1.25, 1.625}, forward.X)
        CollectionAssert.AreEqual({low, high}, forward.Y)
        Dim reverse = ViolinSummaryPaths.ClipEdge(2, 1.0E9 + 1.0E-6, 1, 1.0E9, low, high)
        CollectionAssert.AreEqual({1.625, 1.25}, reverse.X)
        CollectionAssert.AreEqual({high, low}, reverse.Y)
    End Sub

    <TestMethod>
    Public Sub UnclippedEndpointsBoundaryHorizontalsAndPointContacts()
        Dim firstX = -0.0R, firstY = -0.0R, lastX = 1.0000000000000002R, lastY = 0.75R
        Dim unchanged = ViolinSummaryPaths.ClipEdge(firstX, firstY, lastX, lastY, -1, 1)
        CollectionAssert.AreEqual({BitConverter.DoubleToInt64Bits(firstX), BitConverter.DoubleToInt64Bits(lastX)}, unchanged.X.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray())
        CollectionAssert.AreEqual({BitConverter.DoubleToInt64Bits(firstY), BitConverter.DoubleToInt64Bits(lastY)}, unchanged.Y.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray())
        For Each y In {-1.0, 0.0, 1.0}
            Dim horizontal = ViolinSummaryPaths.ClipEdge(2, y, 1, y, -1, 1)
            CollectionAssert.AreEqual({2.0, 1.0}, horizontal.X)
            CollectionAssert.AreEqual({y, y}, horizontal.Y)
        Next
        For Each ys In {New Double() {2, 1}, New Double() {1, 2}, New Double() {-2, -1}, New Double() {-1, -2}}
            Assert.IsNull(ViolinSummaryPaths.ClipEdge(1, ys(0), 2, ys(1), -1, 1))
        Next
        Assert.IsNull(ViolinSummaryPaths.ClipEdge(1, 2, 2, 2, -1, 1))
        Assert.IsNull(ViolinSummaryPaths.ClipEdge(1, -2, 2, -2, -1, 1))
        Assert.IsNull(ViolinSummaryPaths.ClipEdge(1, 0, 1, 0, -1, 1))
    End Sub
End Class
