Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG, BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class RawHistogramTests
    'Independent stdlib/Fraction references frozen before implementation.
    'Widths: relative 4e-13 plus four ulps of width, never of a shifted input.
    'Edges/mids: four ulps of their input scale plus relative 4e-13.
    'Counts and classification against stored edges are exact.
    Private Shared ReadOnly Rules As String() = {"(Sturges)", "(Doane)", "(Scott)", "(Freedman-Diaconis)"}

    Private Shared Function Compute(values() As Double, rule As String) As HistogramBinningData
        Return HistogramBinningCore.ComputeWithEdges(values, rule, False)
    End Function

    Private Shared Sub Close(expected As Double, actual As Double)
        Dim nextValue = Adjacent(expected, True)
        Dim ulp = Math.Abs(nextValue - expected)
        Assert.AreEqual(expected, actual, Math.Abs(expected) * 0.0000000000004R + 4.0R * ulp)
    End Sub

    Private Shared Function Adjacent(value As Double, positive As Boolean) As Double
        If value = 0 Then Return If(positive, Double.Epsilon, -Double.Epsilon)
        Dim bits = BitConverter.DoubleToInt64Bits(value)
        bits += If((value > 0) = positive, 1L, -1L)
        Return BitConverter.Int64BitsToDouble(bits)
    End Function

    Private Shared Function Counts(partition As HistogramBinningData) As Integer()
        Dim table = partition.Bins
        Return Enumerable.Range(0, table.GetLength(0)).Select(Function(index) CInt(table(index, 1))).ToArray()
    End Function

    <TestMethod>
    Public Sub SturgesUsesNearestCountAndUnroundedEdges()
        Dim partition = Compute({0, 1, 2, 3, 4, 5, 6, 7}, "(Sturges)")
        Assert.IsFalse(partition.PrettyBreaks)
        Assert.AreEqual("(Sturges)", partition.RequestedRule)
        Assert.AreEqual("(Sturges)", partition.EffectiveRule)
        Assert.AreEqual("", partition.Diagnostic)
        Assert.AreEqual(1.75R, partition.BinWidth)
        CollectionAssert.AreEqual(New Double() {0, 1.75, 3.5, 5.25, 7}, partition.Edges)
        Dim bins = partition.Bins
        CollectionAssert.AreEqual(New Double() {0.875, 2.625, 4.375, 6.125}, Enumerable.Range(0, 4).Select(Function(index) CDbl(bins(index, 0))).ToArray())
        CollectionAssert.AreEqual(New Integer() {2, 2, 2, 2}, Counts(partition))
        Dim five = Compute({0, 1, 2, 3, 4}, "(Sturges)")
        Assert.AreEqual(3, five.Bins.GetLength(0))
        Close(4.0R / 3.0R, five.BinWidth)
        CollectionAssert.AreEqual(New Integer() {2, 1, 2}, Counts(five))
    End Sub

    <DataTestMethod>
    <DataRow("(Doane)", 1.75R, 4, 2, 2)>
    <DataRow("(Scott)", 4.286607049870562R, 2, 5, 3)>
    <DataRow("(Freedman-Diaconis)", 4.0R, 2, 4, 4)>
    Public Sub FourRulesMatchIndependentWidthsAndCoverage(rule As String, width As Double, binCount As Integer, firstCount As Integer, lastCount As Integer)
        Dim partition = Compute({0, 1, 2, 3, 4, 5, 6, 7}, rule)
        Close(width, partition.BinWidth)
        Assert.AreEqual(binCount, partition.Bins.GetLength(0))
        Assert.AreEqual(firstCount, Counts(partition)(0))
        Assert.AreEqual(lastCount, Counts(partition)(binCount - 1))
        Assert.IsTrue(partition.Edges.Last() >= 7)
        Assert.AreEqual(8, Counts(partition).Sum())
    End Sub

    <TestMethod>
    Public Sub ScottAndFreedmanDiaconisRetainTheoreticalWidthsWhenNearestCountWouldUndercover()
        For Each rule In New String() {"(Scott)", "(Freedman-Diaconis)"}
            Dim partition = Compute({0, 1, 2, 3, 4}, rule)
            Assert.AreEqual(2, partition.Bins.GetLength(0))
            Assert.IsTrue(partition.Edges.Last() > 4)
            Assert.AreNotEqual(2.0R, partition.BinWidth)
            Assert.AreEqual(5, Counts(partition).Sum())
        Next
    End Sub

    <DataTestMethod>
    <DataRow("(Sturges)", 2.45R, "7,1,0,1")>
    <DataRow("(Doane)", 1.6333333333333335R, "6,1,1,0,0,1")>
    <DataRow("(Scott)", 5.4487193050763105R, "8,1")>
    <DataRow("(Freedman-Diaconis)", 1.4422495703074083R, "6,1,0,1,0,0,1")>
    Public Sub SkewedNonintegralReferenceRetainsZeroBinsAndExpectedRule(rule As String, width As Double, frequencies As String)
        Dim values As Double() = {0, 0.1, 0.2, 0.3, 0.5, 0.9, 1.7, 4.4, 9.8}
        Dim partition = Compute(values, rule)
        Dim expected = frequencies.Split(","c).Select(Function(value) Integer.Parse(value, CultureInfo.InvariantCulture)).ToArray()
        Close(width, partition.BinWidth)
        CollectionAssert.AreEqual(expected, Counts(partition))
        Assert.AreEqual(rule, partition.EffectiveRule)
        Assert.AreEqual(values.Length, Counts(partition).Sum())
    End Sub

    <TestMethod>
    Public Sub ExactIntegralFreedmanDiaconisCoverageDoesNotAddBin()
        Dim partition = Compute({0, 0, 2, 2, 4, 4, 6, 8}, "(Freedman-Diaconis)")
        Assert.AreEqual(4.0R, partition.BinWidth)
        CollectionAssert.AreEqual(New Double() {0, 4, 8}, partition.Edges)
        CollectionAssert.AreEqual(New Integer() {4, 4}, Counts(partition))
    End Sub

    <TestMethod>
    Public Sub ExactAndAdjacentStoredEdgesUseHalfOpenIntervalsAndClosedLastEdge()
        Dim partition = Compute({0, 1, 2, 3, 4, 5, 6, 7}, "(Sturges)")
        Dim edges = partition.Edges
        For index = 1 To edges.Length - 2
            Assert.AreEqual(index - 1, HistogramBinningCore.FindBin(Adjacent(edges(index), False), edges))
            Assert.AreEqual(index, HistogramBinningCore.FindBin(edges(index), edges))
            Assert.AreEqual(index, HistogramBinningCore.FindBin(Adjacent(edges(index), True), edges))
        Next
        Assert.AreEqual(0, HistogramBinningCore.FindBin(edges(0), edges))
        Assert.AreEqual(3, HistogramBinningCore.FindBin(edges.Last(), edges))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() HistogramBinningCore.FindBin(Adjacent(edges(0), False), edges))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() HistogramBinningCore.FindBin(Adjacent(edges.Last(), True), edges))
        Assert.ThrowsException(Of ArgumentException)(Sub() HistogramBinningCore.FindBin(0, {0.0R, 1.0R, 1.0R, 2.0R}))
    End Sub

    <DataTestMethod>
    <DataRow(0.0R, 1.0R)>
    <DataRow(5.0R, 5.0R)>
    <DataRow(-5.0R, 5.0R)>
    Public Sub ConstantAndSingletonHaveDeterministicFiniteEnclosingWidth(value As Double, width As Double)
        For Each rule In Rules
            For Each observations In New Double()() {New Double() {value}, New Double() {value, value, value}}
                Dim partition = Compute(observations, rule)
                Assert.AreEqual(width, partition.BinWidth)
                CollectionAssert.AreEqual(New Double() {value - width / 2, value + width / 2}, partition.Edges)
                Assert.AreEqual(observations.Length, Counts(partition)(0))
                StringAssert.Contains(partition.Diagnostic, "Constant/singleton")
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub UndefinedDoaneAndZeroIqrUseExplicitRawSturgesFallback()
        Dim two = Compute({0, 2}, "(Doane)")
        Assert.AreEqual("(Doane)", two.RequestedRule)
        Assert.AreEqual("(Sturges)", two.EffectiveRule)
        StringAssert.Contains(two.Diagnostic, "undefined")
        Dim tied = Compute({0, 0, 0, 0, 0, 0, 0, 0, 0, 10}, "(Freedman-Diaconis)")
        Assert.AreEqual("(Freedman-Diaconis)", tied.RequestedRule)
        Assert.AreEqual("(Sturges)", tied.EffectiveRule)
        StringAssert.Contains(tied.Diagnostic, "IQR is zero")
        CollectionAssert.AreEqual(Compute({0, 0, 0, 0, 0, 0, 0, 0, 0, 10}, "(Sturges)").Edges, tied.Edges)
    End Sub

    <TestMethod>
    Public Sub NonzeroUnderflowAndCollapsedGeometryAreNotStatisticalFallbacks()
        Assert.ThrowsException(Of InvalidOperationException)(Sub() Compute({0, Double.Epsilon}, "(Sturges)"))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() Compute({Double.MaxValue}, "(Sturges)"))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() Compute({1.0E+300R, Adjacent(1.0E+300R, True)}, "(Sturges)"))
    End Sub

    <TestMethod>
    Public Sub RawLimitRejectsBeforeAllocationWithoutChangingWidth()
        Dim observations = Enumerable.Repeat(0.0R, 199).Concat(Enumerable.Repeat(1.0R, 199)).Concat({100000000.0R}).ToArray()
        Dim failure = Assert.ThrowsException(Of InvalidOperationException)(Sub() Compute(observations, "(Freedman-Diaconis)"))
        StringAssert.Contains(failure.Message, "10,000-bin")
        Assert.AreEqual(10000, HistogramBinningCore.MaximumRawBins)
    End Sub

    <TestMethod>
    Public Sub InvalidAndNonfiniteRawRequestsFailClearly()
        Assert.ThrowsException(Of ArgumentException)(Sub() Compute(Array.Empty(Of Double)(), "(Sturges)"))
        Assert.ThrowsException(Of ArgumentException)(Sub() Compute({0, Double.NaN}, "(Sturges)"))
        Assert.ThrowsException(Of ArgumentException)(Sub() Compute({0, Double.PositiveInfinity}, "(Sturges)"))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() Compute({0, 1}, "unknown"))
    End Sub

    <TestMethod>
    Public Sub TinyAndHugeFiniteSamplesUseScaledMomentArithmetic()
        For Each magnitude In New Double() {1.0E-250R, 1.0E+250R}
            For Each rule In Rules
                Dim values = Enumerable.Range(0, 8).Select(Function(index) index * magnitude).ToArray()
                Dim partition = Compute(values, rule)
                Assert.AreEqual(8, Counts(partition).Sum())
                Assert.IsTrue(partition.BinWidth > 0)
                Assert.IsTrue(partition.Edges.All(Function(value) Not Double.IsInfinity(value)))
                Assert.AreEqual(rule, partition.EffectiveRule)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub NonrepresentableWholeRangeCanStillHaveFiniteRawCountBins()
        Dim partition = Compute({-1.6E+308R, -1.0E+308R, 0, 1.0E+308R, 1.6E+308R}, "(Sturges)")
        Assert.AreEqual(3, partition.Bins.GetLength(0))
        Assert.IsTrue(Double.IsPositiveInfinity(partition.Edges.Last() - partition.Edges.First()))
        Assert.IsFalse(Double.IsInfinity(partition.BinWidth))
        Assert.AreEqual(5, Counts(partition).Sum())
    End Sub

    <TestMethod>
    Public Sub DoaneCorrectionDoesNotOverflowNormalLargeSampleCount()
        Dim values = Enumerable.Range(0, 50000).Select(Function(index) CDbl(index Mod 11)).ToArray()
        Dim partition = Compute(values, "(Doane)")
        Assert.AreEqual(50000, Counts(partition).Sum())
        Assert.AreEqual("(Doane)", partition.EffectiveRule)
    End Sub

    <TestMethod>
    Public Sub RawInputsAndPartitionArraysAreDefensiveCopies()
        Dim values As Double() = {8, 2, 7, 1, 6, 3, 5, 4}, original = DirectCast(values.Clone(), Double())
        Dim partition = Compute(values, "(Freedman-Diaconis)")
        CollectionAssert.AreEqual(original, values)
        Dim edges = partition.Edges : edges(0) = -999
        Dim bins = partition.Bins : bins(0, 0) = -999.0R : bins(0, 1) = 999
        Assert.AreNotEqual(-999.0R, partition.Edges(0))
        Assert.AreNotEqual(-999.0R, partition.Bins(0, 0))
        Assert.AreEqual(8, Counts(partition).Sum())
    End Sub

    <TestMethod>
    Public Sub PrettyOmittedAndTrueRetainExactTablesTypesMutationAndOldErrors()
        For Each rule In Rules
            Dim values As Double() = {1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 9, 20, 50}
            Dim original = HistogramBinningCore.HistogramBinsComputation(DirectCast(values.Clone(), Double()), rule)
            Dim explicitOn = HistogramBinningCore.HistogramBinsComputation(DirectCast(values.Clone(), Double()), rule, True)
            Assert.AreEqual(original.GetLength(0), explicitOn.GetLength(0))
            For index = 0 To original.GetLength(0) - 1
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(original(index, 0))), BitConverter.DoubleToInt64Bits(CDbl(explicitOn(index, 0))))
                Assert.AreEqual(original(index, 1), explicitOn(index, 1))
                Assert.IsInstanceOfType(explicitOn(index, 0), GetType(Double))
                Assert.IsInstanceOfType(explicitOn(index, 1), GetType(Integer))
            Next
        Next
        Dim unsorted As Double() = {8, 2, 4, 1, 7, 3, 6, 5}
        HistogramBinningCore.HistogramBinsComputation(unsorted, "(Freedman-Diaconis)", True)
        CollectionAssert.AreEqual(Enumerable.Range(1, 8).Select(Function(value) CDbl(value)).ToArray(), unsorted)
        Assert.ThrowsException(Of OverflowException)(Sub() HistogramBinningCore.ComputeWithEdges({1.0R, 1.0R, 1.0R, 1.0R}, "(Freedman-Diaconis)", True))
    End Sub

    <TestMethod>
    Public Sub RawPlotAxesOverlayAndBoxUseSameAuthoritativeEdges()
        Dim values As Double() = {0, 1, 2, 3, 4, 5, 6, 7}
        Dim plot = HistogramPlotDataCore.Compute(values, True, "(Sturges)", True, False)
        Assert.AreEqual(0.0R, plot.Axis.XMinimum)
        Assert.AreEqual(7.0R, plot.Axis.XMaximum)
        Assert.AreEqual(1.75R, plot.BinWidth)
        Assert.IsTrue(plot.HasOverlay) : Assert.IsTrue(plot.HasBoxSummary)
        Dim unitWidth = HistogramDataCore.OverlayCopy(values, 1.0R)
        For index = 0 To 99
            Assert.AreEqual(unitWidth(index, 0), plot.NormalX(index))
            Close(unitWidth(index, 1) * 1.75R, plot.NormalY(index))
        Next
        Dim withoutBox = plot.WithBoxDrawing(False)
        Assert.IsFalse(withoutBox.DrawBoxSummary)
        Assert.IsTrue(withoutBox.HasBoxSummary)
        CollectionAssert.AreEqual(plot.ClassificationEdges, withoutBox.ClassificationEdges)
        CollectionAssert.AreEqual(plot.NormalY, withoutBox.NormalY)
    End Sub

    <TestMethod>
    Public Sub OneBinNormalOverlayUsesActualNonunitTheoreticalWidth()
        Dim values As Double() = {0, 2}
        Dim plot = HistogramPlotDataCore.Compute(values, True, "(Scott)", False, False)
        Assert.AreEqual(1, plot.Frequencies.Length)
        Close(3.928617169082806R, plot.BinWidth)
        Assert.AreEqual(plot.ClassificationEdges.First(), plot.Axis.XMinimum)
        Assert.AreEqual(plot.ClassificationEdges.Last(), plot.Axis.XMaximum)
        Dim unitWidth = HistogramDataCore.OverlayCopy(values, 1.0R)
        Close(unitWidth(50, 1) * plot.BinWidth, plot.NormalY(50))
    End Sub

    <TestMethod>
    Public Sub UndefinedOverlayDoesNotInvalidateConstantOrZeroIqrRawBins()
        For Each values In New Double()() {New Double() {5, 5, 5, 5}, New Double() {0, 0, 0, 0, 0, 0, 0, 0, 0, 10}}
            Dim plot = HistogramPlotDataCore.Compute(values, True, "(Freedman-Diaconis)", True, False)
            Assert.AreEqual(values.Length, plot.Frequencies.Sum())
            Assert.IsFalse(plot.HasOverlay)
            Assert.IsTrue(plot.OverlayDiagnostic.Length > 0)
            Assert.IsTrue(plot.HasBoxSummary)
        Next
    End Sub

    <TestMethod>
    Public Sub FiniteOverlayWithUnrepresentableVerticalEnclosureIsOmittedWithoutClippingBins()
        Dim values As Double() = {0, 0, 0, 0, 0, 5.0E-309R, 5.0E-309R, 1}
        Dim curve = HistogramDataCore.OverlayCopy(values, 0.25R)
        Assert.IsTrue(curve(0, 1) > 1.6E+308R)
        Assert.IsFalse(Double.IsInfinity(curve(0, 1)))
        Dim plot = HistogramPlotDataCore.Compute(values, True, "(Sturges)", True, False)
        Assert.IsFalse(plot.HasOverlay)
        StringAssert.Contains(plot.OverlayDiagnostic, "vertical scale")
        Assert.IsTrue(plot.HasBoxSummary)
        CollectionAssert.AreEqual(New Integer() {7, 0, 0, 1}, plot.Frequencies)
        Assert.IsTrue(plot.Axis.YMaximum >= 7)
    End Sub

    <TestMethod>
    Public Sub NegativeShiftAndOrderReversalRetainCountsAndSourceArray()
        Dim values As Double() = {-9, -8.8, -8.4, -7.9, -7.3, -6.2, -4.5, -0.3}
        For Each rule In Rules
            Dim original = Compute(values, rule)
            Dim reversed = Compute(values.Reverse().ToArray(), rule)
            Assert.AreEqual(original.Edges.Length, reversed.Edges.Length)
            For index = 0 To original.Edges.Length - 1
                Close(original.Edges(index), reversed.Edges(index))
            Next
            CollectionAssert.AreEqual(Counts(original), Counts(reversed))
            Assert.AreEqual(values.Length, Counts(original).Sum())
        Next
    End Sub

    <DataTestMethod>
    <DataRow("en-US")>
    <DataRow("sk-SK")>
    Public Sub RawCategoricalPooledEdgesCountsDensitiesAndOptionsAreShared(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim values As Double() = {0, 1, 2, 3, 4, 5, 6, 7}
            Dim groups As String() = {"A", "B", "A", "B", "A", "B", "A", "B"}
            Dim pooled = Compute(values, "(Sturges)")
            For Each mode In CType([Enum].GetValues(GetType(CategoricalHistogramPlotType)), CategoricalHistogramPlotType())
                For Each orientation In CType([Enum].GetValues(GetType(CategoricalHistogramComparativeOrientation)), CategoricalHistogramComparativeOrientation())
                    Dim options As New CategoricalHistogramOptions With {.PrettyBreaks = False, .PlotType = mode, .ComparativeOrientation = orientation}
                    Dim result = CategoricalHistogramCore.Compute(values, groups, options)
                    CollectionAssert.AreEqual(pooled.Edges, result.Edges)
                    Assert.AreEqual(1.75R, result.BinWidth)
                    Assert.AreEqual(0.0R, result.BinMinimum) : Assert.AreEqual(7.0R, result.BinMaximum)
                    Assert.IsFalse(result.Options.PrettyBreaks)
                    For Each series In result.Series
                        CollectionAssert.AreEqual(New Double() {1, 1, 1, 1}, series.Counts)
                        Close(1.0R, series.PerGroupDensity.Sum() * result.BinWidth)
                        Close(0.5R, series.PooledDensityContribution.Sum() * result.BinWidth)
                        Close(100.0R, series.PerGroupPercent.Sum())
                        Assert.IsTrue(series.PlotValues.All(Function(value) value >= 0))
                    Next
                    Dim copy = result.Options : copy.PrettyBreaks = True
                    Assert.IsFalse(result.Options.PrettyBreaks)
                    Dim edgeCopy = result.Edges : edgeCopy(0) = -999
                    Assert.AreEqual(0.0R, result.Edges(0))
                Next
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub RawCategoricalMissingUnequalGroupsRetainAdmissionCountsAndTotals()
        Dim values As Double() = {0, 1, 2, 3, 4, Double.NaN, 6, 7, 8, 9}
        Dim groups As Object() = {"A", "B", "A", "B", "A", "A", Nothing, "A", "C", "A"}
        For Each rule As CategoricalHistogramBinningRule In [Enum].GetValues(GetType(CategoricalHistogramBinningRule))
            Dim result = CategoricalHistogramCore.Compute(values, groups, New CategoricalHistogramOptions With {.PrettyBreaks = False, .BinningRule = rule})
            Assert.AreEqual(10, result.SourceObservationCount)
            Assert.AreEqual(8, result.UsableObservationCount)
            Assert.AreEqual(2, result.ExcludedObservationCount)
            CollectionAssert.AreEqual(New String() {"A", "B", "C"}, result.Series.Select(Function(series) series.Name).ToArray())
            For Each series In result.Series
                Assert.AreEqual(CDbl(series.SampleSize), series.Counts.Sum())
                Close(1.0R, series.PerGroupDensity.Sum() * result.BinWidth)
                Close(100.0R, series.PerGroupPercent.Sum())
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub RawCategoricalOneBinDensityUsesActualWidth()
        Dim result = CategoricalHistogramCore.Compute({0.0R, 2.0R}, New String() {"A", "B"}, New CategoricalHistogramOptions With {.PrettyBreaks = False, .BinningRule = CategoricalHistogramBinningRule.Scott})
        Assert.AreEqual(1, result.BinCount)
        Close(3.928617169082806R, result.BinWidth)
        Close(1.0R / result.BinWidth, result.Series(0).PerGroupDensity(0))
        Close(0.5R / result.BinWidth, result.Series(0).PooledDensityContribution(0))
    End Sub

    <TestMethod>
    Public Sub SwappingGroupIdentityRetainsPooledBinsAndMovesSameCounts()
        Dim values As Double() = {0, 1, 2, 3, 4, 5, 6, 7}
        Dim groups As String() = {"A", "B", "A", "B", "A", "B", "A", "B"}
        Dim swapped = groups.Select(Function(value) If(value = "A", "B", "A")).ToArray()
        Dim options As New CategoricalHistogramOptions With {.PrettyBreaks = False, .PlotType = CategoricalHistogramPlotType.Comparative}
        Dim first = CategoricalHistogramCore.Compute(values, groups, options)
        Dim second = CategoricalHistogramCore.Compute(values, swapped, options)
        CollectionAssert.AreEqual(first.Edges, second.Edges)
        Assert.AreEqual("A", first.Series(0).Name)
        Assert.AreEqual("B", second.Series(0).Name)
        CollectionAssert.AreEqual(first.Series(0).Counts, second.Series(0).Counts)
        CollectionAssert.AreEqual(first.Series(1).Counts, second.Series(1).Counts)
    End Sub
End Class
