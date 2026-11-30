Option Explicit On
Option Strict On
Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG, BESHStatNG.Core

<TestClass>
Public Class DetrendedNormalPlot68Tests

    Private Shared Function RefLine(x0 As Double, y0 As Double, x1 As Double, y1 As Double) As Double(,)
        Dim m(1, 1) As Double
        m(0, 0) = x0 : m(0, 1) = y0 : m(1, 0) = x1 : m(1, 1) = y1
        Return m
    End Function

    Private Shared Function Projected(x() As Double, y() As Double, line(,) As Double, score As String, lineMethod As String) As NormalPlotSeriesData
        Return NormalPlotSeriesData.Project(New NormalPlotObservationOrder(x), Nothing, y, score, line, lineMethod)
    End Function

    Private Shared Sub AssertUnavailable(d As DetrendedNormalPlot68, expectedFragment As String)
        Assert.IsNotNull(d)
        Assert.IsFalse(d.Available, "expected unavailable: " & expectedFragment)
        Assert.IsTrue(d.Diagnostic.Contains(expectedFragment), "diagnostic '" & d.Diagnostic & "' should contain '" & expectedFragment & "'")
        Assert.AreEqual(0, d.PointCount)
        Assert.AreEqual(0, d.X.Length) : Assert.AreEqual(0, d.Y.Length)
        Assert.AreEqual(0, d.ReferenceY.Length) : Assert.AreEqual(0, d.Delta.Length)
        Assert.AreEqual(0, d.SortedToSource.Length) : Assert.AreEqual(0, d.SourceToSorted.Length)
        Assert.IsNull(d.ReferenceLine)
    End Sub

    <TestMethod>
    Public Sub ExactLinearLineKnownSignedDeltas()
        ' Documented convention example: sorted X = 1,2,3; line endpoints (1,3),(3,7); Y = 4,4,8.
        Dim source = Projected({1.0R, 2.0R, 3.0R}, {4.0R, 4.0R, 8.0R}, RefLine(1, 3, 3, 7), "Blom", "OLS")
        Dim d = DetrendedNormalPlot68.Build(source)
        Assert.IsTrue(d.Available, d.Diagnostic) : Assert.AreEqual("", d.Diagnostic)
        Assert.AreEqual(3, d.PointCount)
        Assert.AreEqual("Blom", d.ScoreMethod) : Assert.AreEqual("OLS", d.LineMethod)
        EqualBits({1, 2, 3}, d.X) : EqualBits({4, 4, 8}, d.Y)
        ' yRef: x=1 -> stored y0=3 exactly; x=2 -> 3 + (7-3)*(2-1)/(3-1) = 5; x=3 -> stored y1=7 exactly.
        EqualBits({3, 5, 7}, d.ReferenceY)
        EqualBits({1, -1, 1}, d.Delta)
        CollectionAssert.AreEqual({0, 1, 2}, d.SortedToSource)
        CollectionAssert.AreEqual({0, 1, 2}, d.SourceToSorted)
        EqualBits({1, 3, 3, 7}, Graphics30Tests.Flat(d.ReferenceLine))
        ' Returned reference matrix is an independent copy.
        Dim m = d.ReferenceLine : m(0, 1) = 999
        EqualBits({1, 3, 3, 7}, Graphics30Tests.Flat(d.ReferenceLine))
    End Sub

    <TestMethod>
    Public Sub ZeroResidualsAreLegitimate()
        Dim source = Projected({1.0R, 2.0R, 3.0R}, {3.0R, 5.0R, 7.0R}, RefLine(1, 3, 3, 7), "Rankit", "R")
        Dim d = DetrendedNormalPlot68.Build(source)
        Assert.IsTrue(d.Available, d.Diagnostic)
        EqualBits({0, 0, 0}, d.Delta)
        EqualBits({3, 5, 7}, d.ReferenceY)
    End Sub

    <TestMethod>
    Public Sub EndpointReusesStoredReferenceYExactlyEvenWhenFormulaRounds()
        ' y0 + (y1-y0) would round to 0 here, but x = x1 must reuse the stored y1 = 1 exactly.
        Dim source = Projected({1.0R, 2.0R, 3.0R}, {0.0R, 0.0R, 5.0R}, RefLine(1, -1.0E+300, 3, 1.0R), "Van Der Waerden", "SPSS")
        Dim d = DetrendedNormalPlot68.Build(source)
        Assert.IsTrue(d.Available, d.Diagnostic)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(1.0R), BitConverter.DoubleToInt64Bits(d.ReferenceY(2)))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(-1.0E+300), BitConverter.DoubleToInt64Bits(d.ReferenceY(0)))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(4.0R), BitConverter.DoubleToInt64Bits(d.Delta(2)))
    End Sub

    <DataTestMethod>
    <DataRow("Blom", "SPSS")><DataRow("Blom", "OLS")><DataRow("Blom", "R")>
    <DataRow("Rankit", "SPSS")><DataRow("Rankit", "OLS")><DataRow("Rankit", "R")>
    <DataRow("Van Der Waerden", "SPSS")><DataRow("Van Der Waerden", "OLS")><DataRow("Van Der Waerden", "R")>
    Public Sub NineCombinationsMatchExistingLineExactly(scoreMethod As String, lineMethod As String)
        Dim values = {250.0R, 0.5R, -3.0R, 1.25R, 2.0R, 2.0R, 8.0R, 40.0R, -0.75R, 12.5R}
        Dim series = NormalPlotSeriesData.Compute(values, scoreMethod, lineMethod)
        Dim d = DetrendedNormalPlot68.Build(series)
        Assert.IsTrue(d.Available, scoreMethod & "/" & lineMethod & ": " & d.Diagnostic)
        Assert.AreEqual(scoreMethod, d.ScoreMethod) : Assert.AreEqual(lineMethod, d.LineMethod)
        Assert.AreEqual(series.PointCount, d.PointCount)
        EqualBits(series.X, d.X) : EqualBits(series.Y, d.Y)
        CollectionAssert.AreEqual(series.SortedToSource, d.SortedToSource)
        CollectionAssert.AreEqual(series.SourceToSorted, d.SourceToSorted)
        ' Independent expectation from the actual existing line endpoints, not from the new helper.
        Dim x = series.X, y = series.Y, rl = series.ReferenceLine
        Dim x0 = rl(0, 0), x1 = rl(1, 0), y0 = rl(0, 1), y1 = rl(1, 1)
        Dim dx = x1 - x0, dy = y1 - y0
        Dim expectedRef(x.Length - 1) As Double, expectedDelta(x.Length - 1) As Double
        For i As Integer = 0 To x.Length - 1
            If x(i) = x0 Then
                expectedRef(i) = y0
            ElseIf x(i) = x1 Then
                expectedRef(i) = y1
            Else
                expectedRef(i) = y0 + dy * ((x(i) - x0) / dx)
            End If
            expectedDelta(i) = y(i) - expectedRef(i)
        Next
        EqualBits(expectedRef, d.ReferenceY)
        EqualBits(expectedDelta, d.Delta)
        ' Legacy lines anchor at min/max X, so the first/last slots reuse the stored endpoint y exactly.
        Assert.AreEqual(x(0), x0) : Assert.AreEqual(x(x.Length - 1), x1)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(y0), BitConverter.DoubleToInt64Bits(d.ReferenceY(0)))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(y1), BitConverter.DoubleToInt64Bits(d.ReferenceY(x.Length - 1)))
        ' Convenience entry calls the existing Compute once and derives from that snapshot.
        Dim direct = DetrendedNormalPlot68.Compute(values, scoreMethod, lineMethod)
        Assert.IsTrue(direct.Available, direct.Diagnostic)
        EqualBits(d.X, direct.X) : EqualBits(d.Y, direct.Y) : EqualBits(d.ReferenceY, direct.ReferenceY) : EqualBits(d.Delta, direct.Delta)
        CollectionAssert.AreEqual(d.SortedToSource, direct.SortedToSource)
    End Sub

    <TestMethod>
    Public Sub UnsortedTiesPermutationAndNoAliasing()
        Dim input = {4.0R, 1, 4, 2, 1}, before = DirectCast(input.Clone(), Double())
        Dim d = DetrendedNormalPlot68.Compute(input, "Blom", "OLS")
        Assert.IsTrue(d.Available, d.Diagnostic)
        CollectionAssert.AreEqual({1, 4, 3, 0, 2}, d.SortedToSource)
        CollectionAssert.AreEqual({3, 0, 4, 2, 1}, d.SourceToSorted)
        EqualBits({1, 1, 2, 4, 4}, d.X)
        For i As Integer = 0 To d.PointCount - 1
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(before(d.SortedToSource(i))), BitConverter.DoubleToInt64Bits(d.X(i)))
        Next
        ' Mutate the caller input and every returned array; the snapshot must stay intact.
        Dim xa = d.X, ya = d.Y, ra = d.ReferenceY, da = d.Delta, s2s = d.SortedToSource, sts = d.SourceToSorted
        input(0) = 999 : xa(0) = 999 : ya(0) = 999 : ra(0) = 999 : da(0) = 999 : s2s(0) = 999 : sts(0) = 999
        Dim again = DetrendedNormalPlot68.Compute(before, "Blom", "OLS")
        EqualBits(again.X, d.X) : EqualBits(again.Y, d.Y) : EqualBits(again.ReferenceY, d.ReferenceY) : EqualBits(again.Delta, d.Delta)
        CollectionAssert.AreEqual({1, 4, 3, 0, 2}, d.SortedToSource)
        CollectionAssert.AreEqual({3, 0, 4, 2, 1}, d.SourceToSorted)
    End Sub

    <TestMethod>
    Public Sub SignedZeroTiesRetainExistingOrderWhenValid()
        Dim input = {0.0R, -0.0R, 1.0R}
        Dim d = DetrendedNormalPlot68.Compute(input, "Blom", "SPSS")
        Assert.IsTrue(d.Available, d.Diagnostic)
        Assert.AreEqual(3, d.PointCount)
        For i As Integer = 0 To d.PointCount - 1
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(input(d.SortedToSource(i))), BitConverter.DoubleToInt64Bits(d.X(i)), "slot " & i)
        Next
        ' The two signed zeros keep distinct slots and the permutation is a valid inverse pair.
        CollectionAssert.AreEquivalent({0, 1, 2}, d.SortedToSource)
        For i As Integer = 0 To 2
            Assert.AreEqual(i, d.SourceToSorted(d.SortedToSource(i)))
        Next
    End Sub

    <TestMethod>
    Public Sub UnavailableSnapshotsReturnDiagnosticsAndNoPartialSeries()
        Dim goodLine = RefLine(1, 0, 3, 4)
        AssertUnavailable(DetrendedNormalPlot68.Build(Nothing), "missing")
        ' Unknown (including case-sensitive fallback and missing) method labels.
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, 2, 3}, goodLine, Nothing, Nothing)), "unknown score method")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, 2, 3}, goodLine, "blom", "OLS")), "unknown score method")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, 2, 3}, goodLine, "unknown", "OLS")), "unknown score method")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, 2, 3}, goodLine, "Blom", "r")), "unknown line method")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, 2, 3}, goodLine, "Blom", Nothing)), "unknown line method")
        ' Missing / mismatched score vector and pre-score projections.
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, Nothing, goodLine, "Blom", "OLS")), "score vector")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1.0R}, goodLine, "Blom", "OLS")), "score vector")
        ' Missing / invalid 2x2 endpoints.
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, 2, 3}, Nothing, "Blom", "OLS")), "endpoints")
        Dim badShape(2, 1) As Double
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, 2, 3}, badShape, "Blom", "OLS")), "endpoints")
        ' Empty, singleton and constant domains.
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected(New Double() {}, New Double() {}, goodLine, "Blom", "OLS")), "no observations")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({3.0R}, {1.0R}, RefLine(3, 0, 3, 1), "Blom", "OLS")), "distinct")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({2.0R, 2.0R, 2.0R, 2.0R}, {1, 2, 3, 4}, goodLine, "Blom", "OLS")), "distinct")
        ' Non-finite needed coordinates.
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, Double.NaN, 3.0R}, {1, 2, 3}, RefLine(1, 0, 3, 4), "Blom", "OLS")), "non-finite")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, Double.PositiveInfinity, 3}, RefLine(1, 0, 3, 4), "Blom", "OLS")), "non-finite")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, 2, 3}, RefLine(1, Double.NaN, 3, 4), "Blom", "OLS")), "non-finite")
        ' Invalid span, outside-domain and unrepresentable extreme finite cases.
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, 2, 3}, RefLine(2, 0, 2, 4), "Blom", "OLS")), "span")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({-1.0E+308, 1.0E+308}, {0, 1}, RefLine(-1.7E+308, 0, 1.7E+308, 1), "Blom", "OLS")), "span")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, 2, 3}, RefLine(2, 0, 3, 4), "Blom", "OLS")), "outside")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({1.0R, 2.0R, 3.0R}, {1, 2, 3}, RefLine(1, 1.0E+308, 3, -1.0E+308), "Blom", "OLS")), "not representable")
        AssertUnavailable(DetrendedNormalPlot68.Build(Projected({0.0R, 1.0R}, {1.7E+308, 0}, RefLine(0, -1.7E+308, 1, 0), "Blom", "OLS")), "not representable")
    End Sub
End Class
