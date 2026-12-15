Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement.Agreement
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class AgreementCorrectionTests
    <TestMethod>
    Public Sub PassingBablokKeepsAValidPointWhenOnlyConfidenceRanksAreUnsupported()
        Dim result = New PassinbBablok({1.0R, 2.0R}, {3.0R, 5.0R}, "X", "Y").PassingBablokCI()
        Assert.AreEqual(2.0R, result.SlopeCI.Estimate)
        Assert.AreEqual(1.0R, result.InterceptCI.Estimate)
        Assert.IsTrue(Double.IsNaN(result.SlopeCI.LowerLimit))
        Assert.IsTrue(Double.IsNaN(result.InterceptCI.UpperLimit))
    End Sub

    <TestMethod>
    Public Sub PassingBablokRefusesUnsupportedMedianAndPreservesTheCapacityBoundary()
        Dim x = Enumerable.Range(1, 8).Select(Function(i) CDbl(i)).ToArray()
        Dim y = x.Select(Function(value) 30.0R - 2.0R * value).ToArray()
        Dim unsupported = Assert.ThrowsException(Of InvalidOperationException)(
            Function() New PassinbBablok(x, y, "X", "Y").PassingBablokCI())
        StringAssert.Contains(unsupported.Message, "shifted median")
        Assert.ThrowsException(Of InvalidOperationException)(
            Function() New PassinbBablok(Enumerable.Repeat(1.0R, 8).ToArray(), y, "X", "Y").PassingBablokCI())
        Dim excessive(46341) As Double
        Assert.ThrowsException(Of ArgumentException)(
            Function() New PassinbBablok(excessive, excessive, "X", "Y").PassingBablokCI())
    End Sub

    <TestMethod>
    Public Sub PassingBablokVerticalPairsPreserveExtendedLimitsWhenRowsMove()
        Dim x = {1.0R, 1.0R, 1.0R, 1.0R, 2.0R, 3.0R, 4.0R, 5.0R}
        Dim y = {3.0R, 4.0R, 5.0R, 6.0R, 6.0R, 8.0R, 10.0R, 12.0R}
        Dim order = Enumerable.Range(0, x.Length).ToArray()
        Dim random As New Random(28168)
        For attempt = 0 To 99
            Dim fit = New PassinbBablok(order.Select(Function(i) x(i)).ToArray(),
                                        order.Select(Function(i) y(i)).ToArray(), "X", "Y").PassingBablokCI()
            Assert.AreEqual(2.0R, fit.SlopeCI.Estimate)
            Assert.AreEqual(1.5R, fit.SlopeCI.LowerLimit)
            Assert.AreEqual(Double.PositiveInfinity, fit.SlopeCI.UpperLimit)
            Assert.AreEqual(2.0R, fit.InterceptCI.Estimate)
            Assert.AreEqual(Double.NegativeInfinity, fit.InterceptCI.LowerLimit)
            Assert.AreEqual(3.5R, fit.InterceptCI.UpperLimit)
            For j = order.Length - 1 To 1 Step -1
                Dim k = random.Next(j + 1), old = order(j)
                order(j) = order(k)
                order(k) = old
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub PassingBablokOrdersMonotoneInterceptLimitsAndQualifiesMixedSigns()
        Dim x = Enumerable.Range(-19, 8).Select(Function(i) CDbl(i)).ToArray()
        Dim y = {2.0R, 5.0R, 5.0R, 8.0R, 7.0R, 10.0R, 9.0R, 13.0R}
        Dim negative = New PassinbBablok(x, y, "X", "Y").PassingBablokCI()
        Assert.AreEqual(17.0R / 12.0R, negative.SlopeCI.Estimate, 1.0E-14R)
        Assert.AreEqual(707.0R / 24.0R, negative.InterceptCI.Estimate, 1.0E-14R)
        Assert.AreEqual(22.5R, negative.InterceptCI.LowerLimit)
        Assert.AreEqual(38.5R, negative.InterceptCI.UpperLimit)
        Dim mixed = New PassinbBablok({1.0R, -6.0R, -1.0R, 5.0R, 6.0R},
            {6.0R, -10.0R, 3.0R, 13.0R, 17.0R}, "X", "Y").PassingBablokCI()
        Assert.AreEqual(1.5R, mixed.SlopeCI.LowerLimit)
        Assert.AreEqual(4.0R, mixed.SlopeCI.UpperLimit)
        Assert.IsFalse(Double.IsNaN(mixed.InterceptCI.Estimate))
        Assert.IsTrue(Double.IsNaN(mixed.InterceptCI.LowerLimit))
        Assert.IsTrue(Double.IsNaN(mixed.InterceptCI.UpperLimit))
    End Sub

    <TestMethod>
    Public Sub IccConditionalIntervalChecksThePoleIncludingItsEndpoint()
        Dim engine As New IntraclassCorrelation
        Dim inside = engine.ICC2k({{0.0R, 0.0R}, {1.0R, -1.0R}, {0.0R, 2.0R}, {0.0R, 0.0R}})
        Assert.AreEqual(-5.0R, inside.Estimate, 1.0E-13R)
        Assert.IsTrue(Double.IsNaN(inside.LowerLimit) AndAlso Double.IsNaN(inside.UpperLimit))
        Dim unsupported = engine.ICC2k({{0.0R, 1.0R}, {1.0R, 0.0R}})
        Assert.IsTrue(Double.IsNaN(unsupported.Estimate) AndAlso Double.IsNaN(unsupported.LowerLimit))
        Dim endpoint As Double(,) = {{-2.0R, 0.0R}, {2.0R, 0.0R}, {0.0R, 0.0R}}
        Assert.IsTrue(Double.IsNaN(engine.ICC2k(endpoint, 0.4999999R).LowerLimit))
        Assert.IsTrue(Double.IsNaN(engine.ICC2k(endpoint, 0.5R).LowerLimit))
        Dim above = engine.ICC2k(endpoint, 0.5000001R)
        Assert.AreEqual(-7499998.503947669R, above.LowerLimit, 0.15R)
        Assert.AreEqual(0.7499999249999926R, above.UpperLimit, 1.0E-12R)
        Assert.IsTrue(Double.IsNaN(engine.ICC2k({{-3.0R, 1.0R}, {3.0R, -1.0R}, {0.0R, 0.0R}, {0.0R, 0.0R}}).Estimate))
    End Sub

    <TestMethod>
    Public Sub IccCenteredMomentsPreserveTheBinary64InteractionAndExactZero()
        Dim shifted As Double(,) = {{100000000.0R, 100000004.0R, 100000009.0R},
            {100000001.0R, 100000005.0R, 100000010.0R}, {100000002.0R, 100000006.0R, 100000011.0R},
            {100000003.0R, 100000007.0R, 100000012.00000003R}}
        Dim jagged = Enumerable.Range(0, 4).Select(Function(i) Enumerable.Range(0, 3).Select(Function(j) shifted(i, j)).ToArray()).ToArray()
        Dim engine As New IntraclassCorrelation
        Assert.AreEqual(-0.335766422736022R, engine.ICC11(jagged).Estimate, 1.0E-14R)
        Assert.AreEqual(-3.06666664938132R, engine.ICC1k(jagged).Estimate, 1.0E-13R)
        Dim rc = engine.RepeatabilityCoefficient_TwoWay(shifted, False, False)
        Assert.AreEqual(1.0R / 13510798882111488.0R, rc.StdErr ^ 2, 1.0E-30R)
        Assert.AreEqual(2.38463862556E-8R, rc.Estimate, 1.0E-18R)
        Assert.AreEqual(1.5366454106116866E-8R, rc.LowerLimit, 1.0E-18R)
        Assert.AreEqual(5.2511319086707466E-8R, rc.UpperLimit, 1.0E-18R)
        Dim additive As Double(,) = {{1.0R, 2.0R, 5.0R}, {2.0R, 3.0R, 6.0R},
            {4.0R, 5.0R, 8.0R}, {8.0R, 9.0R, 12.0R}}
        Dim point = engine.ICC31(additive)
        Assert.AreEqual(1.0R, point.Estimate)
        Assert.IsTrue(Double.IsNaN(point.LowerLimit))
        Dim exactZero = engine.RepeatabilityCoefficient_TwoWay(additive, False, False)
        Assert.AreEqual(0.0R, exactZero.Estimate)
        Assert.AreEqual(0.0R, exactZero.StdErr)
        Assert.AreEqual(0.0R, exactZero.LowerLimit)
        Assert.AreEqual(0.0R, exactZero.UpperLimit)
    End Sub

    <TestMethod>
    Public Sub IccRepeatabilityPreservesSmallWithinVariationAcrossDistantTargets()
        Dim engine As New IntraclassCorrelation
        Dim result = engine.RepeatabilityCoefficient_OneWay({New Double() {0.0R, 1.0R}, New Double() {1.0E200R, 1.0E200R}}, False)
        Assert.AreEqual(0.5R, result.StdErr, 1.0E-14R)
        Assert.AreEqual(1.38590382434968R, result.Estimate, 1.0E-13R)
        Dim matrix As Double(,) = {{0.0R, 1.0R}, {1.0E200R, 1.0E200R}}
        For Each includeRaterVariance In {False, True}
            result = engine.RepeatabilityCoefficient_TwoWay(matrix, includeRaterVariance, False)
            Assert.AreEqual(0.5R, result.StdErr, 1.0E-14R)
            Assert.AreEqual(1.38590382434968R, result.Estimate, 1.0E-13R)
        Next
    End Sub

    <DataTestMethod>
    <DataRow(46340, 0.2499838149291094R, 4.800911676355311R)>
    <DataRow(46341, 0.24998752436848912R, 4.800937576199544R)>
    <DataRow(46342, 0.24999898873547446R, 4.8010239055827775R)>
    Public Sub IccGroupAndRaterProductsRemainFiniteAboveInt32SquareBoundary(count As Integer, expectedPoint As Double, expectedRc As Double)
        Dim first = Enumerable.Range(1, count).Select(Function(i) CDbl(i Mod 7 + i Mod 5)).ToArray()
        Dim second = Enumerable.Range(1, count).Select(Function(i) CDbl(i Mod 7 + (2 * i) Mod 5 + 2)).ToArray()
        Dim engine As New IntraclassCorrelation
        Dim point = engine.ICC11({first, second})
        Assert.AreEqual(expectedPoint, point.Estimate, 2.0E-12R)
        Dim matrix(count - 1, 1) As Double
        For i = 0 To count - 1
            matrix(i, 0) = first(i)
            matrix(i, 1) = second(i)
        Next
        Dim rc = engine.RepeatabilityCoefficient_TwoWay(matrix, True, False)
        Assert.IsTrue(rc.LowerLimit > 0.0R AndAlso rc.UpperLimit > rc.LowerLimit)
        Assert.AreEqual(expectedRc, rc.Estimate, 2.0E-12R)
    End Sub
End Class
