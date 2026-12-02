Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ChartSemanticDescriptionTests
    <TestMethod>
    Public Sub DisplayFactsAndWarningsSurviveWithoutMakingAnInference()
        Dim actual = ChartSemanticDescription.Create("Σ <A & B>", "Treatment minus control", "Group [identity]",
            "Two-sided single-step simultaneous CI; confidence=90%; alpha=0.1; null=0.",
            "Boundary unresolved; non-rejection is not equivalence.", {"A [g1]: reject", "A [g2]: do not reject", "A [g1]: reject"})
        StringAssert.Contains(actual, "Σ <A & B>")
        StringAssert.Contains(actual, "horizontal: Treatment minus control")
        StringAssert.Contains(actual, "confidence=90%; alpha=0.1; null=0")
        StringAssert.Contains(actual, "Boundary unresolved; non-rejection is not equivalence")
        StringAssert.Contains(actual, "[1] A [g1]: reject; [2] A [g2]: do not reject; [3] A [g1]: reject")
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ExistingSpecNumbersOrderNamedReferenceAndDiagnosticAreUntouched(logarithmic As Boolean)
        Dim lower = If(logarithmic, 0.125R, -1.25R), reference = If(logarithmic, 1.0R, 0.0R)
        Dim series = {New StatisticalPlotSeries("Stored interval; Woolf CI", {lower, 3.75R}, {1.0R, 1.0R}, False, True),
                      New StatisticalPlotSeries("No effect=" & reference.ToString(Globalization.CultureInfo.InvariantCulture), {reference, reference}, {0.5R, 1.5R}, False, True, dashed:=True)}
        Dim spec As New StatisticalPlotSpec("raw", "Stored 90% interval", "Original units", "Method", If(logarithmic, 0.1R, -2.0R), 4, 1, 0.5, 1.5, 1, logarithmic, series,
            "Conditional mid-p qualification; unavailable fields are not zero.")
        Dim beforeBits = BitConverter.DoubleToInt64Bits(spec.Series(0).XValues(0))
        Dim actual = ChartSemanticDescription.ForStatisticalPlot(spec)
        StringAssert.Contains(actual, If(logarithmic, "logarithmic scale", "linear scale"))
        StringAssert.Contains(actual, "Stored interval; Woolf CI")
        StringAssert.Contains(actual, "No effect=" & reference.ToString(Globalization.CultureInfo.InvariantCulture))
        StringAssert.Contains(actual, "Conditional mid-p qualification; unavailable fields are not zero")
        Assert.AreEqual(beforeBits, BitConverter.DoubleToInt64Bits(spec.Series(0).XValues(0)))
        Assert.AreSame(series(0), spec.Series(0))
        Assert.AreEqual(2, spec.Series.Count)
    End Sub

    <TestMethod>
    Public Sub UnavailableRemainsUnavailableAndAllSuppliedSeriesKeepTheirOrdinals()
        Dim unavailable = StatisticalPlotSpec.Unavailable("x", "Interval chart", "Endpoint is infinite; interval omitted.")
        Dim actual = ChartSemanticDescription.ForStatisticalPlot(unavailable)
        StringAssert.Contains(actual, "Chart unavailable; no zero result is implied")
        StringAssert.Contains(actual, "Endpoint is infinite; interval omitted")
        Assert.IsFalse(actual.Contains("scale"))
        Dim bounded = ChartSemanticDescription.Create("Chart", "x", "y", "Descriptive geometry.", seriesNames:=CountedNames())
        StringAssert.Contains(bounded, "group20")
        StringAssert.Contains(bounded, "[21] group21")
        Assert.IsFalse(bounded.Contains("report"))
    End Sub

    Private Shared Iterator Function CountedNames() As IEnumerable(Of String)
        For i = 1 To 21
            Yield "group" & i
        Next
    End Function

    <TestMethod>
    Public Sub ATitleAloneCannotPretendToDescribeChartMeaning()
        Assert.ThrowsException(Of ArgumentException)(Sub() ChartSemanticDescription.Create("Chart", "x", "y", ""))
        Assert.ThrowsException(Of ArgumentException)(Sub() ChartSemanticDescription.Create("", "x", "y", "Descriptive"))
    End Sub
End Class
