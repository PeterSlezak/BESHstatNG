Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class OrdinalAssociationPlotTests
    Private Shared Function Intervals() As ConfidenceIntervalSnapshot()
        Return {
            New ConfidenceIntervalSnapshot("ordinal.tau-b", "Kendall's tau-b", 0.2, 0, 0.4, 0.05, 0.1),
            New ConfidenceIntervalSnapshot("ordinal.tau-c", "Kendall's tau-c", -0.3, -0.5, -0.1, 0.05, 0.1),
            New ConfidenceIntervalSnapshot("ordinal.gamma", "Goodman-Kruskal's Gamma", 0.8, 0.6, 1, 0.05, 0.1),
            New ConfidenceIntervalSnapshot("ordinal.somers", "Somers' D (columns as dependent variable)", 0.4, 0.2, 0.6, 0.05, 0.1)}
    End Function

    <DataTestMethod> <DataRow("en-US")> <DataRow("sk-SK")>
    Public Sub FourStoredMeasuresKeepReportOrderAndCoefficientAxisInBothCultures(culture As String)
        Dim old = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim snapshots = Intervals(), plots = OrdinalAssociationPlot.Build(snapshots.Reverse())
            CollectionAssert.AreEqual(snapshots.Select(Function(item) item.Id).ToArray(), plots.Select(Function(item) item.Key).ToArray())
            Assert.AreEqual(4, plots.Count)
            For index = 0 To snapshots.Length - 1
                Dim snapshot = snapshots(index), plot = plots(index)
                Assert.IsTrue(plot.Available, plot.Diagnostic)
                Assert.IsFalse(plot.Logarithmic)
                Assert.AreEqual(-1.0, plot.XMinimum) : Assert.AreEqual(1.0, plot.XMaximum)
                Assert.AreEqual(0.5, plot.XMajorUnit)
                Assert.AreEqual(snapshot.Estimate, plot.Series.Single(Function(item) item.Markers).XValues.Single())
                Assert.AreEqual(snapshot.LowerLimit, plot.Series(0).XValues.First())
                Assert.AreEqual(snapshot.UpperLimit, plot.Series(0).XValues.Last())
                Assert.IsFalse(plot.Series.Single(Function(item) item.Markers).Connect)
                Assert.IsTrue(plot.Series.All(Function(item) Not item.Emphasis))
                CollectionAssert.AreEqual(New Double() {0, 0}, plot.Series.Last().XValues)
                Assert.IsTrue(plot.Series.Last().Dashed)
                StringAssert.Contains(plot.XAxisTitle, "Association coefficient")
                StringAssert.Contains(plot.Title, "95% CI")
                StringAssert.Contains(plot.Title, "original untruncated Wald")
            Next
            StringAssert.Contains(plots.Last().Title, "columns as dependent variable")
        Finally
            CultureInfo.CurrentCulture = old
        End Try
    End Sub

    <TestMethod>
    Public Sub UntruncatedLegacyEndpointsExpandOneSharedAxisAndShowTheoreticalBounds()
        Dim snapshots = {
            New ConfidenceIntervalSnapshot("ordinal.tau-b", "Kendall's tau-b", 0.6, 0, 1.2, 0.05, 0.3),
            New ConfidenceIntervalSnapshot("ordinal.tau-c", "Kendall's tau-c", 0.3, 0, 0.6, 0.05, 0.15),
            New ConfidenceIntervalSnapshot("ordinal.gamma", "Goodman-Kruskal's Gamma", 0.8, -0.1, 1.7, 0.05, 0.45),
            New ConfidenceIntervalSnapshot("ordinal.somers", "Somers' D (columns as dependent variable)", -0.2, -1.6, 1.2, 0.05, 0.7)}
        Dim plots = OrdinalAssociationPlot.Build(snapshots)
        For index = 0 To plots.Count - 1
            Dim plot = plots(index)
            Assert.IsTrue(plot.Available, plot.Diagnostic)
            Assert.AreEqual(-1.6, plot.XMinimum) : Assert.AreEqual(1.7, plot.XMaximum)
            Assert.AreEqual(5, plot.Series.Count)
            Assert.AreEqual(snapshots(index).LowerLimit, plot.Series(0).XValues.First())
            Assert.AreEqual(snapshots(index).UpperLimit, plot.Series(0).XValues.Last())
            CollectionAssert.AreEqual(New Double() {-1, -1}, plot.Series(3).XValues)
            CollectionAssert.AreEqual(New Double() {1, 1}, plot.Series(4).XValues)
            StringAssert.Contains(plot.Diagnostic, "not possible parameter values")
            Assert.IsTrue(plot.Series.SelectMany(Function(item) item.XValues).All(Function(value) value >= plot.XMinimum AndAlso value <= plot.XMaximum))
        Next
    End Sub

    <TestMethod>
    Public Sub ZeroStandardErrorRetainsExactZeroAndBoundaryPointIntervalsWithoutInventingWidth()
        Dim snapshots = {
            New ConfidenceIntervalSnapshot("ordinal.tau-b", "tau-b", 1, 1, 1, 0.01, 0),
            New ConfidenceIntervalSnapshot("ordinal.tau-c", "tau-c", -1, -1, -1, 0.01, 0),
            New ConfidenceIntervalSnapshot("ordinal.gamma", "Gamma", 0, 0, 0, 0.01, 0),
            New ConfidenceIntervalSnapshot("ordinal.somers", "Somers", 0.5, 0.5, 0.5, 0.01, 0)}
        Dim plots = OrdinalAssociationPlot.Build(snapshots)
        For index = 0 To plots.Count - 1
            Dim inindex As Integer = index
            Assert.IsTrue(plots(index).Available, plots(index).Diagnostic)
            Assert.IsTrue(plots(index).Series(0).XValues.All(Function(value) value = snapshots(inindex).Estimate))
            Assert.AreEqual(snapshots(index).Estimate, plots(index).Series.Single(Function(item) item.Markers).XValues.Single())
            StringAssert.Contains(plots(index).Title, "99% CI")
        Next
    End Sub

    <DataTestMethod>
    <DataRow("point-high")> <DataRow("point-low")> <DataRow("nan-point")> <DataRow("missing-SE")>
    <DataRow("negative-SE")> <DataRow("nan-SE")> <DataRow("infinite-endpoint")> <DataRow("reversed")>
    <DataRow("point-outside-CI")> <DataRow("collapsed-positive-SE")> <DataRow("inconsistent-zero-SE")>
    <DataRow("invalid-alpha")> <DataRow("declared-unavailable")>
    Public Sub InvalidMeasureRetainsItsOrderedUnavailableSlotAndOtherValidPlots(kind As String)
        Dim estimate = -0.3, lower = -0.5, upper = -0.1, alpha = 0.05, available = True
        Dim se As Double? = 0.1
        Select Case kind
            Case "point-high" : estimate = 1.0000000000000002
            Case "point-low" : estimate = -1.0000000000000002
            Case "nan-point" : estimate = Double.NaN
            Case "missing-SE" : se = Nothing
            Case "negative-SE" : se = -0.1
            Case "nan-SE" : se = Double.NaN
            Case "infinite-endpoint" : upper = Double.PositiveInfinity
            Case "reversed" : lower = 0
            Case "point-outside-CI" : lower = -0.2
            Case "collapsed-positive-SE" : lower = estimate : upper = estimate
            Case "inconsistent-zero-SE" : se = 0
            Case "invalid-alpha" : alpha = 1
            Case "declared-unavailable" : available = False
        End Select
        Dim snapshots = Intervals()
        snapshots(1) = New ConfidenceIntervalSnapshot("ordinal.tau-c", "Kendall's tau-c", estimate, lower, upper, alpha, se, "stored unavailable reason", available)
        Dim plots = OrdinalAssociationPlot.Build(snapshots)
        Assert.AreEqual(4, plots.Count)
        Assert.AreEqual("ordinal.tau-c", plots(1).Key)
        Assert.IsFalse(plots(1).Available)
        Assert.AreEqual(0, plots(1).Series.Count)
        Assert.IsTrue(plots.Where(Function(item, index) index <> 1).All(Function(item) item.Available))
        Assert.IsTrue(plots.Where(Function(item) item.Available).All(Function(item) item.XMinimum = -1 AndAlso item.XMaximum = 1))
        If Not available Then StringAssert.Contains(plots(1).Diagnostic, "stored unavailable reason")
    End Sub

    <TestMethod>
    Public Sub MissingAndDuplicateIdentitiesAreNotSilentlyDroppedOrSelectedArbitrarily()
        Dim absent = OrdinalAssociationPlot.Build(Nothing)
        Assert.AreEqual(4, absent.Count)
        Assert.IsTrue(absent.All(Function(item) Not item.Available AndAlso item.Series.Count = 0))
        Dim values = Intervals()
        Dim duplicate = OrdinalAssociationPlot.Build(values.Concat({values.Last()}))
        Assert.IsTrue(duplicate.Take(3).All(Function(item) item.Available))
        Assert.IsFalse(duplicate.Last().Available)
        StringAssert.Contains(duplicate.Last().Diagnostic, "Duplicate")
    End Sub

    <TestMethod>
    Public Sub FiniteVeryWideEndpointsUseScaledMajorArithmeticWithoutClamping()
        Dim values = Intervals()
        values(0) = New ConfidenceIntervalSnapshot("ordinal.tau-b", "tau-b", 0, -Double.MaxValue, Double.MaxValue, 0.05, 1)
        Dim plots = OrdinalAssociationPlot.Build(values)
        Assert.IsTrue(plots.All(Function(item) item.Available))
        For Each plot In plots
            Assert.AreEqual(-Double.MaxValue, plot.XMinimum)
            Assert.AreEqual(Double.MaxValue, plot.XMaximum)
            Assert.IsTrue(plot.XMajorUnit > 0 AndAlso Not Double.IsInfinity(plot.XMajorUnit))
        Next
        Assert.AreEqual(-Double.MaxValue, plots(0).Series(0).XValues.First())
        Assert.AreEqual(Double.MaxValue, plots(0).Series(0).XValues.Last())
    End Sub

    <TestMethod>
    Public Sub DiagnosticTextDoesNotOverrideTypedOriginalAvailability()
        Dim values = Intervals()
        values(0) = New ConfidenceIntervalSnapshot("ordinal.tau-b", "tau-b", 0.2, 0, 0.4, 0.05, 0.1, "A note containing unavailable is not a status field.")
        Dim plots = OrdinalAssociationPlot.Build(values)
        Assert.IsTrue(plots(0).Available, plots(0).Diagnostic)
        StringAssert.Contains(plots(0).Diagnostic, "not a status field")
    End Sub
End Class
