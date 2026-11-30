Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common

<TestClass>
Public Class DetrendedNormalPlotSpec68Tests

    Private Shared Sub EqualBits(expected() As Double, actual() As Double)
        Assert.IsNotNull(actual)
        Assert.AreEqual(expected.Length, actual.Length)
        For i As Integer = 0 To expected.Length - 1
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected(i)), BitConverter.DoubleToInt64Bits(actual(i)), "IEEE slot " & i)
        Next
    End Sub

    Private Shared Function RefLine(x0 As Double, y0 As Double, x1 As Double, y1 As Double) As Double(,)
        Dim m(1, 1) As Double
        m(0, 0) = x0 : m(0, 1) = y0 : m(1, 0) = x1 : m(1, 1) = y1
        Return m
    End Function

    Private Shared Function CoreExample(y() As Double) As DetrendedNormalPlot68
        Dim source = NormalPlotSeriesData.Project(New NormalPlotObservationOrder({1.0R, 2.0R, 3.0R}), Nothing, y, "Blom", RefLine(1, 3, 3, 7), "OLS")
        Return DetrendedNormalPlot68.Build(source)
    End Function

    <TestMethod>
    Public Sub SpecCarriesCorePointsLabelsOrdinalsAndExplicitZeroLine()
        Dim core = CoreExample({4.0R, 4.0R, 8.0R})
        Dim spec = DetrendedNormalPlotSpec68.Build(core)
        Assert.IsTrue(spec.Available, spec.Diagnostic) : Assert.AreEqual("", spec.Diagnostic)
        Assert.AreEqual(3, spec.PointCount)
        Assert.AreEqual("Blom", spec.ScoreMethod) : Assert.AreEqual("OLS", spec.LineMethod)
        EqualBits({1, 2, 3}, spec.X)
        EqualBits({1, -1, 1}, spec.Delta)
        CollectionAssert.AreEqual({0, 1, 2}, spec.SourceOrdinals)
        EqualBits({1, 3}, spec.ZeroLineX)
        EqualBits({0, 0}, spec.ZeroLineY)
        Assert.AreEqual("Detrended Normal Q-Q Plot", spec.ChartTitle)
        Assert.AreEqual("Observed value (x)", spec.XAxisTitle)
        Assert.AreEqual("Signed delta y - yRef(x) (normal-score units)", spec.YAxisTitle)
    End Sub

    <TestMethod>
    Public Sub ZeroResidualSeriesKeepsZeroReferenceLineFromMinToMaxX()
        Dim spec = DetrendedNormalPlotSpec68.Build(CoreExample({3.0R, 5.0R, 7.0R}))
        Assert.IsTrue(spec.Available, spec.Diagnostic)
        EqualBits({0, 0, 0}, spec.Delta)
        EqualBits({1, 3}, spec.ZeroLineX)
        EqualBits({0, 0}, spec.ZeroLineY)
    End Sub

    <TestMethod>
    Public Sub UnavailableCoreYieldsUnavailableSpecWithoutFalseZeroLine()
        Dim constant = DetrendedNormalPlot68.Build(NormalPlotSeriesData.Project(New NormalPlotObservationOrder({2.0R, 2.0R, 2.0R}), Nothing, {1.0R, 2.0R, 3.0R}, "Blom", RefLine(2, 0, 2, 1), "OLS"))
        Assert.IsFalse(constant.Available)
        Dim spec = DetrendedNormalPlotSpec68.Build(constant)
        Assert.IsFalse(spec.Available)
        Assert.AreEqual(constant.Diagnostic, spec.Diagnostic)
        Assert.AreEqual(0, spec.PointCount)
        Assert.AreEqual(0, spec.X.Length) : Assert.AreEqual(0, spec.Delta.Length) : Assert.AreEqual(0, spec.SourceOrdinals.Length)
        Assert.AreEqual(0, spec.ZeroLineX.Length) : Assert.AreEqual(0, spec.ZeroLineY.Length)
        Dim missing = DetrendedNormalPlotSpec68.Build(Nothing)
        Assert.IsFalse(missing.Available)
        Assert.IsTrue(missing.Diagnostic.Contains("missing"))
        Assert.AreEqual(0, missing.ZeroLineX.Length)
    End Sub

    <TestMethod>
    Public Sub SpecIsCopySafeAgainstCoreResultAndCallers()
        Dim core = CoreExample({4.0R, 4.0R, 8.0R})
        Dim spec = DetrendedNormalPlotSpec68.Build(core)
        Dim xa = spec.X, da = spec.Delta, za = spec.ZeroLineX, ords = spec.SourceOrdinals
        Dim cx = core.X, cd = core.Delta
        xa(0) = 999 : da(0) = 999 : za(0) = 999 : ords(0) = 999 : cx(0) = 999 : cd(0) = 999
        EqualBits({1, 2, 3}, spec.X)
        EqualBits({1, -1, 1}, spec.Delta)
        EqualBits({1, 3}, spec.ZeroLineX)
        CollectionAssert.AreEqual({0, 1, 2}, spec.SourceOrdinals)
        Dim rebuilt = DetrendedNormalPlotSpec68.Build(core)
        EqualBits(spec.X, rebuilt.X) : EqualBits(spec.Delta, rebuilt.Delta)
    End Sub

    <TestMethod>
    Public Sub PointOrderReusesOrderedPlotGroupsPermutationOnly()
        Dim values = {4.0R, 1, 4, 2, 1}
        Dim rows = {47, 12, 99, 31, 18}
        Dim sources = Enumerable.Range(0, values.Length).Select(Function(i) New UnivariateObservationSource(1, i, i + 1, 1, rows(i), 4, "", "", "", "")).ToArray()
        Dim groups As New OrderedPlotGroups(New GroupedNumericData({"duplicate", "duplicate"}, New Double()() {New Double() {7}, values}), observationSources:=sources)
        Dim core = DetrendedNormalPlot68.Compute(values, "Blom", "OLS")
        Dim spec = DetrendedNormalPlotSpec68.Build(core)
        Assert.IsTrue(spec.Available, spec.Diagnostic)
        CollectionAssert.AreEqual(core.SortedToSource, spec.SourceOrdinals)
        Dim points = spec.PointOrder(groups, 1)
        CollectionAssert.AreEqual({12, 18, 31, 47, 99}, points.Select(Function(p) p.PhysicalRowId.Value).ToArray())
        CollectionAssert.AreEqual({1, 4, 3, 0, 2}, points.Select(Function(p) p.ObservationIndex).ToArray())
        CollectionAssert.AreEqual({0, 1, 2, 3, 4}, points.Select(Function(p) p.ChartIndex).ToArray())
        For Each point In points
            Assert.AreEqual(1, point.GroupOrdinal)
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(groups.Data.Groups(1)(point.ObservationIndex)), BitConverter.DoubleToInt64Bits(spec.X(point.ChartIndex)))
        Next
        spec.SourceOrdinals(0) = 999
        Dim pointsAgain = spec.PointOrder(groups, 1)
        CollectionAssert.AreEqual({1, 4, 3, 0, 2}, pointsAgain.Select(Function(p) p.ObservationIndex).ToArray())
    End Sub

    <DataTestMethod>
    <DataRow("Blom", "SPSS")><DataRow("Blom", "OLS")><DataRow("Blom", "R")>
    <DataRow("Rankit", "SPSS")><DataRow("Rankit", "OLS")><DataRow("Rankit", "R")>
    <DataRow("Van Der Waerden", "SPSS")><DataRow("Van Der Waerden", "OLS")><DataRow("Van Der Waerden", "R")>
    Public Sub NineCombinationsSpecAgreesWithCore(scoreMethod As String, lineMethod As String)
        Dim values = {250.0R, 0.5R, -3.0R, 1.25R, 2.0R, 2.0R, 8.0R, 40.0R, -0.75R, 12.5R}
        Dim core = DetrendedNormalPlot68.Compute(values, scoreMethod, lineMethod)
        Dim spec = DetrendedNormalPlotSpec68.Build(core)
        Assert.IsTrue(spec.Available, scoreMethod & "/" & lineMethod & ": " & spec.Diagnostic)
        Assert.AreEqual(scoreMethod, spec.ScoreMethod) : Assert.AreEqual(lineMethod, spec.LineMethod)
        Assert.AreEqual(core.PointCount, spec.PointCount)
        EqualBits(core.X, spec.X) : EqualBits(core.Delta, spec.Delta)
        CollectionAssert.AreEqual(core.SortedToSource, spec.SourceOrdinals)
        EqualBits({core.X(0), core.X(core.X.Length - 1)}, spec.ZeroLineX)
        EqualBits({0, 0}, spec.ZeroLineY)
    End Sub
End Class
