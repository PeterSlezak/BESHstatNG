Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ContingencyForestPlotTests
    Private Shared Function Woolf() As ConfidenceIntervalSnapshot
        Return New ConfidenceIntervalSnapshot("or.woolf", "Woolf", 3.5, 0.944789570471642, 12.9658501563314, 0.05)
    End Function
    Private Shared Function Conditional() As ConfidenceIntervalSnapshot
        Return New ConfidenceIntervalSnapshot("or.cornfield", "Conditional mid-p (Cornfield)", 3.5, 0.8, 15, 0.05)
    End Function

    <TestMethod>
    Public Sub OddsRowsUseCanonicalReportOrderRawCoordinatesAndExactCaps()
        Dim woolf = ContingencyForestPlotTests.Woolf(), conditional = ContingencyForestPlotTests.Conditional()
        Dim spec = ContingencyForestPlot.BuildOddsRatio({conditional, woolf})
        Assert.IsTrue(spec.Available, spec.Diagnostic)
        Assert.IsTrue(spec.Logarithmic)
        Assert.AreEqual(5, spec.Series.Count)
        Dim markers = spec.Series.Where(Function(item) item.Markers).ToArray()
        StringAssert.Contains(markers(0).Name, "Woolf")
        StringAssert.Contains(markers(1).Name, "Conditional mid-p")
        Assert.AreEqual(2.0, markers(0).YValues.Single())
        Assert.AreEqual(1.0, markers(1).YValues.Single())
        Assert.AreEqual(woolf.Estimate, markers(0).XValues.Single())
        Assert.AreEqual(conditional.Estimate, markers(1).XValues.Single())
        CollectionAssert.AreEqual(New Double() {woolf.LowerLimit, woolf.LowerLimit, woolf.LowerLimit, woolf.UpperLimit, woolf.UpperLimit, woolf.UpperLimit}, spec.Series(0).XValues)
        Assert.AreEqual(2.08, spec.Series(0).YValues.First())
        Assert.AreEqual(1.92, spec.Series(0).YValues(1))
        Assert.AreEqual(2.0, spec.Series(0).YValues(2))
        Assert.AreEqual(2.0, spec.Series(0).YValues(3))
        Assert.IsFalse(spec.Series(0).Markers)
        Assert.IsTrue(spec.Series(0).Connect)
        Dim reference = spec.Series.Last()
        CollectionAssert.AreEqual(New Double() {1, 1}, reference.XValues)
        Assert.IsTrue(reference.Dashed)
        Assert.IsTrue(spec.XMinimum > 0 AndAlso spec.XMinimum <= woolf.LowerLimit AndAlso spec.XMaximum >= conditional.UpperLimit)
        Assert.IsTrue(spec.XMinimum < 1 AndAlso spec.XMaximum > 1)
        StringAssert.Contains(markers(0).Labels.Single(), "95% CI")
        StringAssert.Contains(spec.Title, "Single-table")
        Assert.IsFalse(spec.Title.Contains("unavailable:"))
    End Sub

    <TestMethod>
    Public Sub RiskRatioUsesStoredColumnConventionPointAndSelectedConfidenceLevel()
        Dim interval As New ConfidenceIntervalSnapshot("rr", "Risk ratio (log-normal/Wald)", 11.0 / 6, 0.964685823597378, 3.48415103538819, 0.05)
        Dim spec = ContingencyForestPlot.BuildRiskRatio({Woolf(), interval})
        Assert.IsTrue(spec.Available, spec.Diagnostic)
        Assert.AreEqual(3, spec.Series.Count)
        Assert.AreEqual(interval.Estimate, spec.Series.Single(Function(item) item.Markers).XValues.Single())
        Assert.AreEqual(interval.LowerLimit, spec.Series(0).XValues.First())
        Assert.AreEqual(interval.UpperLimit, spec.Series(0).XValues.Last())
        StringAssert.Contains(spec.Title, "column-based risks")
        StringAssert.Contains(spec.Title, "95% CI")
        Dim otherLevel = ContingencyForestPlot.BuildRiskRatio({New ConfidenceIntervalSnapshot("rr", "RR", 2, 0.5, 6, 0.01)})
        StringAssert.Contains(otherLevel.Title, "99% CI")
        Assert.AreEqual(0.5, otherLevel.Series(0).XValues.First())
        Assert.AreEqual(6.0, otherLevel.Series(0).XValues.Last())
    End Sub

    <DataTestMethod>
    <DataRow("zero-point")> <DataRow("negative-point")> <DataRow("nan-point")> <DataRow("infinite-point")>
    <DataRow("zero-lower")> <DataRow("negative-lower")> <DataRow("nan-lower")> <DataRow("infinite-upper")>
    <DataRow("reversed")> <DataRow("degenerate")> <DataRow("invalid-alpha")> <DataRow("declared-unavailable")>
    Public Sub InvalidMethodIsDiagnosedWithoutSuppressingTheOtherMethod(kind As String)
        Dim estimate = 3.5, lower = 0.9, upper = 13.0, alpha = 0.05, available = True
        Select Case kind
            Case "zero-point" : estimate = 0
            Case "negative-point" : estimate = -1
            Case "nan-point" : estimate = Double.NaN
            Case "infinite-point" : estimate = Double.PositiveInfinity
            Case "zero-lower" : lower = 0
            Case "negative-lower" : lower = -1
            Case "nan-lower" : lower = Double.NaN
            Case "infinite-upper" : upper = Double.PositiveInfinity
            Case "reversed" : lower = 20
            Case "degenerate" : upper = lower
            Case "invalid-alpha" : alpha = 0
            Case "declared-unavailable" : available = False
        End Select
        Dim spec = ContingencyForestPlot.BuildOddsRatio({New ConfidenceIntervalSnapshot("or.woolf", "Woolf", estimate, lower, upper, alpha, diagnostic:="stored status", available:=available), Conditional()})
        Assert.IsTrue(spec.Available, spec.Diagnostic)
        Dim marker = spec.Series.Single(Function(item) item.Markers)
        StringAssert.Contains(marker.Name, "Conditional mid-p")
        StringAssert.Contains(spec.Diagnostic, "Woolf")
        StringAssert.Contains(spec.Title, "unavailable: Woolf")
        Select Case kind
            Case "zero-point", "negative-point", "nan-point", "infinite-point"
                StringAssert.Contains(spec.Title, "Woolf (nonfinite/nonpositive estimate)")
            Case "zero-lower", "negative-lower", "nan-lower", "infinite-upper"
                StringAssert.Contains(spec.Title, "Woolf (nonfinite/nonpositive endpoint)")
            Case "reversed", "degenerate"
                StringAssert.Contains(spec.Title, "Woolf (reversed/degenerate interval)")
            Case "invalid-alpha"
                StringAssert.Contains(spec.Title, "Woolf (invalid stored alpha)")
            Case "declared-unavailable"
                StringAssert.Contains(spec.Title, "Woolf (original calculation unavailable)")
        End Select
        Assert.IsTrue(spec.Series.SelectMany(Function(item) item.XValues).All(Function(value) value > 0 AndAlso Not Double.IsInfinity(value) AndAlso Not Double.IsNaN(value)))
        If Not available Then StringAssert.Contains(spec.Diagnostic, "stored status")
    End Sub

    <TestMethod>
    Public Sub AllInvalidMethodsHaveExplicitReasonsAndNoPartialChart()
        Dim spec = ContingencyForestPlot.BuildOddsRatio({New ConfidenceIntervalSnapshot("or.woolf", "Woolf", 0, 0, Double.PositiveInfinity, 0.05),
                                                       New ConfidenceIntervalSnapshot("or.cornfield", "Conditional mid-p (Cornfield)", Double.NaN, 0, Double.PositiveInfinity, 0.05)})
        Assert.IsFalse(spec.Available)
        Assert.AreEqual(0, spec.Series.Count)
        StringAssert.Contains(spec.Diagnostic, "Woolf")
        StringAssert.Contains(spec.Diagnostic, "Conditional mid-p")
        Assert.IsFalse(ContingencyForestPlot.BuildRiskRatio(Nothing).Available)
    End Sub

    <TestMethod>
    Public Sub PointOutsideConditionalIntervalRemainsAnIndependentUnchangedMarker()
        Dim conditional As New ConfidenceIntervalSnapshot("or.cornfield", "Conditional mid-p (Cornfield)", 3.5, 4, 8, 0.05)
        Dim spec = ContingencyForestPlot.BuildOddsRatio({Woolf(), conditional})
        Assert.IsTrue(spec.Available, spec.Diagnostic)
        Dim marker = spec.Series.Single(Function(item) item.Markers AndAlso item.Name.StartsWith("Conditional", StringComparison.Ordinal))
        Assert.AreEqual(3.5, marker.XValues.Single())
        Assert.IsFalse(marker.Connect)
        Dim interval = spec.Series.Single(Function(item) item.Connect AndAlso item.Name.StartsWith("Conditional", StringComparison.Ordinal))
        CollectionAssert.AreEqual(New Double() {4, 4, 4, 8, 8, 8}, interval.XValues)
        StringAssert.Contains(spec.Diagnostic, "outside the stored interval")
        StringAssert.Contains(marker.Labels.Single(), "outside stored interval")
    End Sub

    <TestMethod>
    Public Sub WideAndExtremeFiniteIntervalsUseRawPositiveBoundsWithoutSyntheticCaps()
        For Each snapshot In {New ConfidenceIntervalSnapshot("rr", "RR", 1, 1.0E-300, 1.0E+300, 0.05),
                              New ConfidenceIntervalSnapshot("rr", "RR", 1, Double.Epsilon, Double.MaxValue, 0.05)}
            Dim spec = ContingencyForestPlot.BuildRiskRatio({snapshot})
            Assert.IsTrue(spec.Available, spec.Diagnostic)
            Assert.IsTrue(spec.Logarithmic AndAlso spec.XMinimum > 0 AndAlso spec.XMaximum > spec.XMinimum)
            Assert.IsTrue(spec.XMinimum <= snapshot.LowerLimit AndAlso spec.XMaximum >= snapshot.UpperLimit)
            Assert.AreEqual(snapshot.LowerLimit, spec.Series(0).XValues.First())
            Assert.AreEqual(snapshot.UpperLimit, spec.Series(0).XValues.Last())
            Assert.AreEqual(1.0, spec.Series.Single(Function(item) item.Markers).XValues.Single())
        Next
    End Sub

    <TestMethod>
    Public Sub DuplicateMethodIdentityIsNotResolvedByTakingTheFirstRecord()
        Dim spec = ContingencyForestPlot.BuildOddsRatio({Woolf(), Woolf(), Conditional()})
        Assert.IsTrue(spec.Available)
        StringAssert.Contains(spec.Diagnostic, "duplicate")
        StringAssert.Contains(spec.Title, "Woolf (duplicate result identities)")
        StringAssert.Contains(spec.Series.Single(Function(item) item.Markers).Name, "Conditional")
        Dim missing = ContingencyForestPlot.BuildOddsRatio({Conditional()})
        Assert.IsTrue(missing.Available)
        StringAssert.Contains(missing.Title, "Woolf (no stored result)")
    End Sub

    <TestMethod>
    Public Sub DiagnosticTextIsNotParsedAsAnAvailabilityFlag()
        Dim interval As New ConfidenceIntervalSnapshot("rr", "RR", 2, 1, 3, 0.05, diagnostic:="The note contains the word unavailable but the typed status is available.")
        Dim spec = ContingencyForestPlot.BuildRiskRatio({interval})
        Assert.IsTrue(spec.Available, spec.Diagnostic)
        StringAssert.Contains(spec.Diagnostic, interval.Diagnostic)
        Assert.IsFalse(spec.Title.Contains("unavailable:"))
    End Sub
End Class
