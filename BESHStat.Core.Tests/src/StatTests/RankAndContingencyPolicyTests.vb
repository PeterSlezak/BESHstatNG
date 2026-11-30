Option Strict On
Option Explicit On
Imports BESHStatNG.Core.contingencytable

Imports System.Globalization
Imports BESHStatNG, BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Core.CausalInference
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class RankAndContingencyPolicyTests
    Private Shared Function Culture(name As String) As CultureInfo
        Return If(name = "Invariant", CultureInfo.InvariantCulture, CultureInfo.GetCultureInfo(name))
    End Function

    Private Shared Function PairU(x As Double(), y As Double()) As Double
        Dim result As Double = 0.0R
        For Each a In x
            For Each b In y
                result += If(a > b, 1.0R, If(a = b, 0.5R, 0.0R))
            Next
        Next
        Return result
    End Function

    <DataTestMethod, DataRow("Invariant"), DataRow("sk-SK")>
    Public Sub MannWhitneyConditionalIndexedLabelsAndSwaps(name As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = Culture(name)
            Dim pooled As Double() = {1, 1, 2, 3, 3}
            For first As Integer = 0 To 3
                For second As Integer = first + 1 To 4
                    Dim x = {pooled(first), pooled(second)}
                    Dim y = Enumerable.Range(0, 5).Where(Function(i) i <> first AndAlso i <> second).Select(Function(i) pooled(i)).ToArray()
                    Dim observed = PairU(x, y), lower As Integer = 0, upper As Integer = 0
                    For a As Integer = 0 To 3
                        For b As Integer = a + 1 To 4
                            Dim u = PairU({pooled(a), pooled(b)}, Enumerable.Range(0, 5).Where(Function(i) i <> a AndAlso i <> b).Select(Function(i) pooled(i)).ToArray())
                            If u <= observed Then lower += 1
                            If u >= observed Then upper += 1
                        Next
                    Next
                    Dim result = New MannWhitney({x, y}, "first", "second").Compute()
                    Dim swap = New MannWhitney({y, x}, "second", "first").Compute()
                    Assert.AreEqual(observed, result.TestStatistics1)
                    Assert.AreEqual(6.0R - observed, result.TestStatistics2)
                    Assert.AreEqual(lower / 10.0R, result.pValueExactLowerSide, 2.0E-15R)
                    Assert.AreEqual(upper / 10.0R, result.pValueExactUpperSide, 2.0E-15R)
                    Assert.AreEqual(Math.Min(1.0R, 2.0R * Math.Min(lower, upper) / 10.0R), result.PvalueExact, 2.0E-15R)
                    Assert.AreEqual(result.pValueExactLowerSide, swap.pValueExactUpperSide, 2.0E-15R)
                    Assert.AreEqual(result.pValueExactUpperSide, swap.pValueExactLowerSide, 2.0E-15R)
                Next
            Next
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <DataTestMethod, DataRow("Invariant"), DataRow("sk-SK")>
    Public Sub MannWhitneyExact50AndApproximate51Boundary(name As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = Culture(name)
            Dim x = Enumerable.Range(0, 25).Select(Function(i) CDbl(i)).ToArray()
            Dim y = Enumerable.Range(25, 25).Select(Function(i) CDbl(i)).ToArray()
            Dim result = New MannWhitney({x, y}, "x", "y").Compute()
            Assert.IsTrue(result.bExactAvailable)
            Assert.AreEqual(1.0R / 126410606437752.0R, result.pValueExactLowerSide, 2.0E-28R)
            Assert.AreEqual(1.0R, result.pValueExactUpperSide)
            Dim tied = New MannWhitney({Enumerable.Repeat(1.0R, 25).ToArray(), Enumerable.Repeat(1.0R, 25).ToArray()}, "x", "y").Compute()
            Assert.AreEqual(1.0R, tied.pValueExactLowerSide)
            Assert.AreEqual(1.0R, tied.pValueExactUpperSide)
            Assert.AreEqual(1.0R, tied.PvalueExact)
            Dim approximate = New MannWhitney({New Double() {0}, Enumerable.Range(1, 50).Select(Function(i) CDbl(i)).ToArray()}, "x", "y").Compute()
            Assert.IsFalse(approximate.bExactAvailable)
            Assert.AreEqual(0.0R, approximate.TestStatistics1)
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    Private NotInheritable Class ReentrantReporter
        Implements IProgressReporter
        Public ReadOnly Values As New List(Of Integer)()
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            Values.Add(percent)
            If Values.Count = 1 Then
                Dim nested = New MannWhitney({New Double() {1, 2}, New Double() {3, 4}}, "x", "y").Compute()
                Assert.AreEqual(1.0R / 3.0R, nested.PvalueExact, 2.0E-15R)
            End If
        End Sub
    End Class

    <TestMethod>
    Public Sub MannWhitneyReporterReentryDoesNotChangeInstanceResult()
        Dim reporter As New ReentrantReporter()
        Dim result = New MannWhitney({New Double() {1, 2, 3, 4, 5}, New Double() {6, 7, 8, 9, 10}}, "x", "y").Compute(reporter)
        Assert.AreEqual(2.0R / 252.0R, result.PvalueExact, 2.0E-15R)
        Assert.AreEqual(100, reporter.Values.Last())
        ' Characterization of these callbacks only; the legacy progress algorithm is unchanged.
        Assert.IsTrue(reporter.Values.All(Function(value) value >= 0 AndAlso value <= 100))
    End Sub

    <DataTestMethod, DataRow("Invariant"), DataRow("sk-SK")>
    Public Sub MantelHaenszelApprovedSmallScorePolicy(name As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = Culture(name)
            For Each cells In New Double()() {New Double() {1, 1, 1, 1}, New Double() {1, 2, 1, 4}, New Double() {1, 1, 1, 5}}
                Dim result = Global.BESHStatNG.Core.contingencytable.ContingencyTable.MantelHaenszel(New Double(,) {{cells(0), cells(1)}, {cells(2), cells(3)}})
                Assert.AreEqual(0.0R, result.Item1.TestStatistics1)
                Assert.AreEqual(1.0R, result.Item1.Pvalue)
            Next
            Dim empty = Global.BESHStatNG.Core.contingencytable.ContingencyTable.MantelHaenszel(DirectCast(Array.CreateInstance(GetType(Double), 0, 2), Double(,)))
            Assert.IsTrue(Double.IsNaN(empty.Item1.TestStatistics1))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <DataTestMethod, DataRow("Invariant"), DataRow("sk-SK")>
    Public Sub OddsRatioPromotesCountsBeforeProductsAndSums(name As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = Culture(name)
            For Each n In New Integer() {50000, 1000000}
                Dim result = Global.BESHStatNG.Core.contingencytable.ContingencyTable.OddsRatio(New Integer(,) {{n, 2 * n}, {3 * n, 4 * n}})
                Assert.AreEqual(2.0R / 3.0R, result.Item1.Estimate, 5.0E-15R)
                Assert.AreEqual(result.Item1.Estimate, result.Item2.Estimate)
            Next
            Dim boundary = Global.BESHStatNG.Core.contingencytable.ContingencyTable.OddsRatio(New Integer(,) {{Integer.MaxValue, Integer.MaxValue}, {Integer.MaxValue, Integer.MaxValue}})
            Assert.AreEqual(1.0R, boundary.Item1.Estimate)
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <DataTestMethod, DataRow("Invariant"), DataRow("sk-SK")>
    Public Sub RosenbaumApprovedSignsTiesAndConservativeEnvelope(name As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = Culture(name)
            Dim differences As Double() = {1, 2, 3, 4, 5, 0.000000000001R, -0.000000000001R}
            Dim outcome(13) As Double, treatment(13) As Double
            Dim links As New List(Of PsmMatchLink)()
            For i As Integer = 0 To differences.Length - 1
                treatment(2 * i) = 1.0R : outcome(2 * i) = differences(i)
                links.Add(New PsmMatchLink With {.SetId = i, .TreatedRowIndex = 2 * i, .ControlRowIndex = 2 * i + 1})
            Next
            Dim input As New PsmInputData With {.Outcome = outcome, .Treatment = treatment}
            For Each alternative In New PsmSensitivityAlternative() {PsmSensitivityAlternative.Greater, PsmSensitivityAlternative.Less, PsmSensitivityAlternative.TwoSided}
                Dim result = PsmSensitivityAnalysis.RosenbaumMatchedPairs(input, links, 2.0R, 1.0R, 0.05R, alternative)
                Assert.AreEqual(5, result.InformativePairs)
                Assert.AreEqual(2, result.TiedDifferences)
                Assert.AreEqual(2, result.Rows.Count)
                Dim expected = If(alternative = PsmSensitivityAlternative.Less, 1.0R, If(alternative = PsmSensitivityAlternative.Greater, 1.0R / 32.0R, 1.0R / 16.0R))
                Assert.AreEqual(expected, result.Rows(0).LowerBoundPValue, 2.0E-13R)
                Assert.AreEqual(expected, result.Rows(0).UpperBoundPValue, 2.0E-13R)
            Next
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub
End Class
