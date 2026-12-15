Option Explicit On
Option Strict On

Imports System
Imports System.Numerics
Imports System.Threading
Imports BESHStatNG.Core.contingencytable
Imports BESHStatNG.Core.equivalencetests
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ProportionInferenceTests
    <TestMethod>
    Public Sub IndependentProportionWaldTailsStayPositiveAndReflect()
        Dim ni = EquivalenceNonInferiorityMethods.TestIndependentProportionsNonInferiority(5000, 10000, 5000, 10000, 0.1)
        AssertRelative(1.04424379188123E-45, ni.PValue)
        Dim eq = EquivalenceNonInferiorityMethods.TestIndependentProportionsEquivalence(5050, 10000, 5000, 10000, -0.1, 0.1)
        Dim reflected = EquivalenceNonInferiorityMethods.TestIndependentProportionsEquivalence(5000, 10000, 5050, 10000, -0.1, 0.1)
        AssertRelative(1.87607529052382E-41, eq.LowerComponentPValue)
        AssertRelative(3.49853696641749E-50, eq.UpperComponentPValue)
        Assert.AreEqual(eq.LowerComponentPValue, eq.TostPValue)
        Assert.AreEqual(eq.LowerComponentPValue, reflected.UpperComponentPValue)
        Assert.AreEqual(eq.UpperComponentPValue, reflected.LowerComponentPValue)
        Assert.AreEqual(eq.TostPValue, reflected.TostPValue)
    End Sub

    <TestMethod>
    Public Sub IndependentProportionWaldTailsRoundRepresentableSubnormals()
        Dim se = Math.Sqrt(0.00005)
        Dim oneQuantum = EquivalenceNonInferiorityMethods.TestIndependentProportionsNonInferiority(5000, 10000, 5000, 10000, 38.48 * se)
        Dim roundedQuantum = EquivalenceNonInferiorityMethods.TestIndependentProportionsNonInferiority(5000, 10000, 5000, 10000, 38.46 * se)
        Dim thirteenQuanta = EquivalenceNonInferiorityMethods.TestIndependentProportionsNonInferiority(5000, 10000, 5000, 10000, 38.4 * se)
        Assert.AreEqual(Double.Epsilon, oneQuantum.PValue)
        Assert.AreEqual(Double.Epsilon, roundedQuantum.PValue)
        Assert.AreEqual(13.0 * Double.Epsilon, thirteenQuanta.PValue)
        Dim boundary = EquivalenceNonInferiorityMethods.TestIndependentProportionsEquivalence(5000, 10000, 5000, 10000, -38.48 * se, 38.48 * se)
        Assert.AreEqual(Double.Epsilon, boundary.LowerComponentPValue)
        Assert.AreEqual(Double.Epsilon, boundary.UpperComponentPValue)
    End Sub

    <TestMethod>
    Public Sub IndependentProportionWaldBoundariesRetainExistingApplicability()
        Dim niAtLimit = EquivalenceNonInferiorityMethods.TestIndependentProportionsNonInferiority(3, 8, 1, 8, 0.25, 0.1)
        Assert.AreEqual(0.0, niAtLimit.ZStatistic)
        Assert.AreEqual(0.5, niAtLimit.PValue)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() EquivalenceNonInferiorityMethods.TestIndependentProportionsEquivalence(3, 8, 1, 8, -0.25, 0.25))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() EquivalenceNonInferiorityMethods.TestIndependentProportionsEquivalence(3, 8, 0, 8, -0.25, 0.25))
        Assert.ThrowsException(Of InvalidOperationException)(
            Sub() EquivalenceNonInferiorityMethods.TestIndependentProportionsNonInferiority(0, 10, 0, 10, 0.1))
        Assert.ThrowsException(Of InvalidOperationException)(
            Sub() EquivalenceNonInferiorityMethods.TestIndependentProportionsEquivalence(10, 10, 10, 10, -0.1, 0.1))
    End Sub

    <TestMethod>
    Public Sub EquivalenceWaldDecisionAndNewcombeContainmentAreIndependent()
        Dim eq = EquivalenceNonInferiorityMethods.TestIndependentProportionsEquivalence(0, 10, 1, 10, -0.3, 0.3, 0.05)
        Assert.IsTrue(eq.SupportsEquivalence)
        Assert.IsFalse(eq.CiAssessment.IsConfidenceIntervalWithinMargins)
        Assert.AreEqual(-0.1265604554, eq.EquivalentConfidenceInterval.LowerLimit, 1.0E-9)
        Assert.AreEqual(0.3477186673, eq.EquivalentConfidenceInterval.UpperLimit, 1.0E-9)
        Assert.AreEqual(0.01750749, eq.TostPValue, 1.0E-8)
        Assert.AreEqual("The two one-sided Wald tests support equivalence.", eq.Conclusion)
    End Sub

    <TestMethod>
    Public Sub ExactFairBinomialMatchesExhaustiveIntegerCountsThrough128()
        Dim coefficients As BigInteger() = {BigInteger.One}
        For n = 1 To 128
            ' Independent Pascal triangle enumeration of each mass numerator.
            Dim row(n) As BigInteger
            row(0) = BigInteger.One
            row(n) = BigInteger.One
            For i = 1 To n - 1
                row(i) = coefficients(i - 1) + coefficients(i)
            Next
            coefficients = row
            Dim cumulative = BigInteger.Zero
            For x = 0 To n \ 2
                cumulative += coefficients(x)
                Dim expected = Math.Min(1.0, CDbl(cumulative) / Math.Pow(2.0, n - 1.0))
                Dim lower = ExactOneProportionTest.PValue(x, n)
                AssertRelative(expected, lower)
                Assert.AreEqual(lower, ExactOneProportionTest.PValue(n - x, n))
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub ExactFairBinomialHandlesLargeNearCenterAndSubnormalProbabilities()
        Const total As Integer = 10000000
        Dim nearCenter = ExactOneProportionTest.PValue(4999999, total)
        Assert.AreEqual(0.999747686754107, nearCenter, 2.0E-13)
        Assert.IsTrue(ExactOneProportionTest.PValue(4999998, total) < nearCenter)
        Assert.AreEqual(1.0, ExactOneProportionTest.PValue(5000000, total))
        Assert.AreEqual(1.0, ExactOneProportionTest.PValue(5000000, total + 1))
        Dim subnormal = ExactOneProportionTest.PValue(4939999, total)
        Assert.IsTrue(subnormal > 0.0)
        Dim expectedBits = BitConverter.DoubleToInt64Bits(4.14677358E-315)
        Assert.IsTrue(Math.Abs(expectedBits - BitConverter.DoubleToInt64Bits(subnormal)) <= 4L)
        Assert.AreEqual(Double.Epsilon, ExactOneProportionTest.PValue(0, 1075))
        Assert.AreEqual(0.0, ExactOneProportionTest.PValue(0, 1076))
        Assert.AreEqual(Double.Epsilon, ExactOneProportionTest.PValue(3099, 9999))
        Assert.AreEqual(Double.Epsilon, ExactOneProportionTest.PValue(3100, 10001))
        Assert.AreEqual(Double.Epsilon, ExactOneProportionTest.PValue(6901, 10001))
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() ExactOneProportionTest.PValue(4999999, total, New CancellationToken(True)))
    End Sub

    Private Shared Sub AssertRelative(expected As Double, actual As Double)
        Assert.IsTrue(actual > 0.0 AndAlso Math.Abs(actual / expected - 1.0) <= 1.0E-10,
                      $"Expected {expected:R}, received {actual:R}")
    End Sub
End Class
