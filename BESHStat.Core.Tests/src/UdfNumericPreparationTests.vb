Option Explicit On
Option Strict On
Imports BESHStatNG.Core.distributions

Imports System
Imports System.Threading.Tasks
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core.WorksheetCompatibility

<TestClass>
Public Class UdfNumericPreparationTests
    <TestMethod>
    Public Sub PercentGuardsRetainUdfNegativeAndNonfiniteSemantics()
        CollectionAssert.AreEqual(New Double() {-25.0, -75.0}, UdfNumericPreparation.PercentOfTotal({1.0, 3.0}, -4.0))
        For Each total As Double In {0.0, Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity}
            CollectionAssert.AreEqual(New Double() {0.0, 0.0}, UdfNumericPreparation.PercentOfTotal({1.0, 3.0}, total))
        Next
        Assert.IsNull(UdfNumericPreparation.PercentOfTotal(Nothing, 1.0))
    End Sub

    <TestMethod>
    Public Sub DistinctEventRateRulesAreNotInterchanged()
        Dim y As Double() = {0.25, 0.75}
        Assert.AreEqual(0.5, UdfNumericPreparation.ComputeWeightedEventRate(y, Nothing))
        Assert.AreEqual(0.5, UdfNumericPreparation.ComputeBinaryEventRate(y, Nothing))
        Assert.AreEqual(0.75, UdfNumericPreparation.ComputeWeightedEventRate(y, {1.0, 3.0}))
        Assert.AreEqual(0.625, UdfNumericPreparation.ComputeBinaryEventRate(y, {1.0, 3.0}))
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() UdfNumericPreparation.ComputeWeightedEventRate(y, {1.0}))
        Assert.AreEqual(0.5, UdfNumericPreparation.ComputeBinaryEventRate(y, {1.0}))
    End Sub

    <TestMethod>
    Public Sub PredictorRetainsOffsetAndCoefficientOrdering()
        Dim x As Double(,) = {{2.0, 3.0}, {-4.0, 5.0}}
        Assert.AreEqual(12.0, UdfNumericPreparation.ComputeLinearPredictor(x, 0, {1.0, 2.0, 1.0}, True, {4.0, 8.0}))
        Assert.AreEqual(5.0, UdfNumericPreparation.ComputeLinearPredictor(x, 1, {2.0, 1.0}, False, {4.0, 8.0}))
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() UdfNumericPreparation.ComputeLinearPredictor(x, -1, {1.0, 2.0}, False, Nothing))
    End Sub

    <TestMethod>
    Public Sub PatternStructureProductIsNotSquaredPattern()
        CollectionAssert.AreEqual(New Double() {26.0, 44.0}, UdfNumericPreparation.ColumnSumsOfSquares(New Double(,) {{1, 2}, {3, 4}}, New Double(,) {{5, 6}, {7, 8}}))
        Assert.IsNull(UdfNumericPreparation.ColumnSumsOfSquares(Nothing, New Double(,) {{1.0}}))
    End Sub

    <TestMethod>
    Public Sub IntegerTotalsKeepCheckedOverflow()
        Assert.ThrowsException(Of OverflowException)(Sub() UdfNumericPreparation.TableTotal(New Integer(,) {{Integer.MaxValue, 1}}))
        Assert.AreEqual(0, UdfNumericPreparation.TableTotal(New Integer(0, -1) {}))
    End Sub

    <TestMethod>
    Public Sub StepLookupKeepsLegacyNanAndEmptyBehavior()
        Dim values As Double(,) = {{1.0, 0.8}, {3.0, 0.4}}
        Assert.AreEqual(1.0, UdfNumericPreparation.LookupStepValue(values, 0.0, 1))
        Assert.AreEqual(0.8, UdfNumericPreparation.LookupStepValue(values, 2.0, 1))
        Assert.AreEqual(0.4, UdfNumericPreparation.LookupStepValue(values, Double.NaN, 1))
        Assert.AreEqual(1.0, UdfNumericPreparation.LookupStepValue(New Double(-1, 1) {}, 1.0, 1))
    End Sub

    <TestMethod>
    Public Sub ReturnedArraysDoNotShareInputsOrRepeatedResults()
        Dim input As Double(,) = {{1.0, 2.0}, {3.0, 4.0}}
        Dim first As Double(,) = UdfNumericPreparation.AddInterceptIfRequested(input, False)
        first(0, 0) = 999.0
        Assert.AreEqual(1.0, input(0, 0))
        Assert.AreEqual(1.0, UdfNumericPreparation.AddInterceptIfRequested(input, False)(0, 0))
        Dim source As Double() = {BitConverter.Int64BitsToDouble(Long.MinValue), 2.0}
        Dim copied As Double() = UdfNumericPreparation.CloneDoubleArray(source)
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(copied(0)))
        copied(0) = 7.0
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(source(0)))
    End Sub

    <TestMethod>
    Public Sub ConcurrentPreparationHasNoSharedResultState()
        Dim inputs As Double() = {1.0, 2.0, 3.0}
        Parallel.For(0, 40, Sub(i)
                                Dim result As Double() = UdfNumericPreparation.Cumulative(inputs)
                                Assert.AreEqual(6.0, result(2))
                                result(2) = CDbl(i)
                            End Sub)
        CollectionAssert.AreEqual(New Double() {1.0, 2.0, 3.0}, inputs)
        CollectionAssert.AreEqual(New Double() {1.0, 3.0, 6.0}, UdfNumericPreparation.Cumulative(inputs))
    End Sub

    <TestMethod>
    Public Sub ProfileAveragingRetainsObservationOrderAndReturnsDetachedVector()
        Dim design As Double(,) = {{1.0, 2.0}, {1.0, 4.0}, {1.0, 8.0}}
        Dim count As Integer
        Dim result As Double() = UdfProfilePreparation.AverageDesign(design, {0.0, 0.0, 1.0}, True, 0.0,
            New Integer() {}, Function(column) column, Function(column) 0.0,
            Function(a, b) a = b, count)
        Assert.AreEqual(2, count)
        CollectionAssert.AreEqual(New Double() {1.0, 3.0}, result)
        result(1) = 99.0
        Assert.AreEqual(2.0, design(0, 1))
    End Sub

    <TestMethod>
    Public Sub ProfileAverageSkipsUnavailableTimeRowsBeforeProfileEnumeration()
        Dim count As Integer = 7
        Dim result As Double() = UdfProfilePreparation.AverageDesign(Of Integer)(New Double(,) {{1.0}}, Nothing,
            True, 0.0, Nothing, Function(column) column, Function(column) 0.0, Function(a, b) a = b, count)
        Assert.IsNull(result)
        Assert.AreEqual(0, count)
    End Sub

    <TestMethod>
    Public Sub DistributionPreparationRetainsEngineBitsAndTailOrder()
        For Each tuple As Double() In New Double()() {New Double() {0.0, 20.0, 5.0}, New Double() {3.5, 20.0, 5.0}, New Double() {0.2, 2.5, 2.0}}
            Dim fault As Integer
            Dim raw As Double = Global.BESHStatNG.Core.distributions.Distributions.PRTRNG(tuple(0), tuple(1), tuple(2), fault)
            Assert.AreEqual(0, fault)
            Dim cdf = UdfNumericPreparation.PrepareStudentizedRangeCdf(tuple(0), tuple(1), tuple(2))
            Assert.IsTrue(cdf.HasValue)
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(raw), BitConverter.DoubleToInt64Bits(cdf.Value))
            ' The direct upper-tail engine is the preparation authority. A separately
            ' rounded complement is an independent computation, not a bit projection.
            Dim expected As Double = Global.BESHStatNG.Core.distributions.Distributions.StudentizedRangeUpperTail(tuple(0), tuple(1), tuple(2), fault)
            Assert.AreEqual(0, fault)
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected), BitConverter.DoubleToInt64Bits(UdfNumericPreparation.PrepareStudentizedRangeTail(tuple(0), tuple(1), tuple(2)).Value))
            Assert.AreEqual(1.0R, raw + expected, 0.00000000001R)
        Next
        Dim density = Global.BESHStatNG.Core.distributions.Distributions.F_PDF(1.25, 5.0, 10.0)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(density), BitConverter.DoubleToInt64Bits(UdfNumericPreparation.PrepareFDistributionDensity(1.25, 5.0, 10.0).Value))
    End Sub

    <DataTestMethod>
    <DataRow(3.5R, 20.0R, 5.0R, 0.136502351570404009R)>
    <DataRow(0.7385489458759964R, 3.0R, 3.0R, 0.866601334387567475R)>
    <DataRow(5.169842621131975R, 3.0R, 3.0R, 0.070224529046785749R)>
    Public Sub PreparedRangeTailMatchesIndependentLawAtOriginalPrecision(q As Double, df As Double, groups As Double, expected As Double)
        ' Independent Decimal normal-range/chi-square mixture (r5,df20), and
        ' planar-rotation closed-form survival (r3,df3), with bounded reference error.
        ' This is the existing method-specific 1e-11 relative integration budget.
        Dim actual = UdfNumericPreparation.PrepareStudentizedRangeTail(q, df, groups)
        Assert.IsTrue(actual.HasValue)
        Assert.AreEqual(expected, actual.Value, expected * 0.00000000001R)
        Assert.AreEqual(expected < 0.05R, actual.Value < 0.05R)
    End Sub

    <TestMethod>
    Public Sub DistributionPreparationKeepsZeroOverridesAndEngineFaults()
        For Each invalid As Double() In New Double()() {New Double() {Double.NaN, 20.0, 5.0}, New Double() {1.0, Double.NaN, 5.0}, New Double() {1.0, 20.0, Double.NaN}, New Double() {-1.0, 20.0, 5.0}, New Double() {1.0, 0.0, 5.0}, New Double() {1.0, 20.0, 1.0}, New Double() {1.0, 0.25, 5.0}}
            Assert.IsFalse(UdfNumericPreparation.PrepareStudentizedRangeCdf(invalid(0), invalid(1), invalid(2)).HasValue)
            Assert.IsFalse(UdfNumericPreparation.PrepareStudentizedRangeTail(invalid(0), invalid(1), invalid(2)).HasValue)
        Next
        Assert.AreEqual(1.0, UdfNumericPreparation.PrepareFDistributionDensity(-0.0, 2.0, Double.PositiveInfinity).Value)
        Assert.AreEqual(0.0, UdfNumericPreparation.PrepareFDistributionDensity(0.0, Double.PositiveInfinity, 10.0).Value)
        Assert.IsFalse(UdfNumericPreparation.PrepareFDistributionDensity(0.0, 1.0, 10.0).HasValue)
        Assert.IsFalse(UdfNumericPreparation.PrepareFDistributionDensity(0.0, 2.0, Double.NaN).HasValue)
        Assert.IsFalse(UdfNumericPreparation.PrepareFDistributionDensity(Double.PositiveInfinity, 2.0, 10.0).HasValue)
    End Sub

    <TestMethod>
    Public Sub InversionPreparedPhasePropagatesEngineFaultAndPreservesValidationOrder()
        Dim rows As Integer = 17
        Dim cols As Integer = 19
        Assert.IsFalse(UdfNumericPreparation.TryGetSquareMatrixDimensions(Nothing, rows, cols))
        Assert.AreEqual(17, rows)
        Assert.AreEqual(19, cols)
        Assert.IsFalse(UdfNumericPreparation.TryGetSquareMatrixDimensions(New Double(1, 2) {}, rows, cols))
        Assert.AreEqual(2, rows)
        Assert.AreEqual(3, cols)
        Dim singular As Double(,) = {{1.0, 2.0}, {2.0, 4.0}}
        Dim inverse As Double(,) = {{42.0}}
        Assert.ThrowsException(Of ApplicationException)(Sub() UdfNumericPreparation.TryInvertPreparedSquareMatrix(singular, 2, 2, inverse))
        Assert.AreEqual(42.0, inverse(0, 0))
        Assert.IsFalse(UdfNumericPreparation.TryInvertMatrix(singular, inverse))
        Assert.IsNull(inverse)
    End Sub

    <TestMethod>
    Public Sub BoxPreparationRetainsCovariancesOrderAndEarlyFailure()
        Dim groups As New System.Collections.Generic.List(Of Double(,)) From {
            New Double(,) {{1.0R, 2.0R}, {3.0R, 6.0R}, {5.0R, 4.0R}},
            New Double(,) {{2.0R, 1.0R}, {6.0R, 5.0R}}}
        Dim cube(,,) As Double = Nothing, sizes() As Integer = Nothing
        Assert.IsTrue(UdfNumericPreparation.TryBuildBoxCovariances(groups, cube, sizes))
        CollectionAssert.AreEqual(New Integer() {3, 2}, sizes)
        Assert.AreEqual(4.0R, cube(0, 0, 0))
        Assert.AreEqual(2.0R, cube(0, 0, 1))
        Assert.AreEqual(8.0R, cube(1, 1, 1))
        Assert.AreEqual(1.0R, groups(0)(0, 0))
        groups(1) = New Double(,) {{99.0R, 88.0R}}
        Assert.IsFalse(UdfNumericPreparation.TryBuildBoxCovariances(groups, cube, sizes))
        CollectionAssert.AreEqual(New Integer() {3, 0}, sizes)
        Assert.AreEqual(4.0R, cube(0, 0, 0))
        Assert.AreEqual(0.0R, cube(1, 0, 0))
        groups(1) = New Double(,) {{1.0R}, {2.0R}}
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() UdfNumericPreparation.TryBuildBoxCovariances(groups, cube, sizes))
        CollectionAssert.AreEqual(New Integer() {3, 2}, sizes)
        Assert.AreEqual(0.5R, cube(1, 0, 0))
    End Sub

End Class
