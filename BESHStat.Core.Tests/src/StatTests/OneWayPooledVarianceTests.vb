Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class OneWayPooledVarianceTests
    Private Shared ReadOnly Names As String() = {"Control", "Catalyst 1", "Catalyst 2", "Catalyst 3"}

    Private Shared Function Catalyst() As Double()()
        Return {New Double() {50.7, 51.5, 49.2, 53.1, 52.7},
                New Double() {54.1, 53.8, 53.1, 52.5, 54},
                New Double() {52.7, 53.9, 57, 54.1, 52.5},
                New Double() {51.2, 50.8, 49.7, 48, 47.2}}
    End Function

    <DataTestMethod>
    <DataRow(0.0, 1.0)> <DataRow(-50.0, 1.0)> <DataRow(-100.0, 1.0)>
    <DataRow(1000.0, 1.0)> <DataRow(0.0, 8.0)>
    Public Sub ClassicalCatalystUsesWithinGroupErrorAndIndependentTotal(shift As Double, scale As Double)
        Dim groups = Catalyst().Select(Function(g) g.Select(Function(x) x * scale + shift).ToArray()).ToArray()
        Dim result = New OneWayANOVA(groups, Names).compute()
        Dim scaleSquared = scale * scale
        Assert.AreEqual(67.786 * scaleSquared, CDbl(result(0, 0)), 1.0E-11 * scaleSquared)
        Assert.AreEqual(36.812 * scaleSquared, CDbl(result(1, 0)), 1.0E-11 * scaleSquared)
        Assert.AreEqual(104.598 * scaleSquared, CDbl(result(2, 0)), 1.0E-11 * scaleSquared)
        Assert.AreEqual(3, CInt(result(0, 1)))
        Assert.AreEqual(16, CInt(result(1, 1)))
        Assert.AreEqual(19, CInt(result(2, 1)))
        Assert.AreEqual(2.30075 * scaleSquared, CDbl(result(1, 2)), 1.0E-12 * scaleSquared)
        Assert.AreEqual(9.820855518128146, CDbl(result(0, 3)), 1.0E-10)
        Assert.AreEqual(0.000651134373146146, CDbl(result(0, 4)), 1.0E-14)
    End Sub

    <TestMethod>
    Public Sub LargeOffsetUsesRepresentedInputsAndRetainsSubUlpContrasts()
        Const origin As Double = 1125899906842624.0
        Dim groups = Catalyst().Select(Function(g) g.Select(Function(x) x + origin).Reverse().ToArray()).Reverse().ToArray()
        Dim result = New OneWayANOVA(groups, Names.Reverse().ToArray()).compute()

        ' Binary64 spacing here is 1/4. Use exact integer numerators for
        ' the represented inputs and calculate total SS directly across all 20 points.
        Dim quarterUnits = groups.Select(Function(g) g.Select(Function(x) CLng(4 * (x - origin))).ToArray()).ToArray()
        Dim total = quarterUnits.SelectMany(Function(g) g).ToArray()
        Dim grandSum = total.Sum()
        Dim independentTotal = total.Sum(Function(x) (20 * x - grandSum) ^ 2) / (20.0 ^ 2 * 16)
        Dim within = quarterUnits.Sum(Function(g) g.Sum(Function(x) (5 * x - g.Sum()) ^ 2)) / (25 * 16)
        Dim between = 5 * quarterUnits.Sum(Function(g) (4 * g.Sum() - grandSum) ^ 2) / (20.0 ^ 2 * 16)
        Assert.AreEqual(independentTotal, CDbl(result(2, 0)), 1.0E-12)
        Assert.AreEqual(within / 16, CDbl(result(1, 2)), 1.0E-12)
        Assert.AreEqual(between, CDbl(result(0, 0)), 1.0E-12)
        Assert.AreEqual((between / 3) / (within / 16), CDbl(result(0, 3)), 1.0E-10)

        Dim summaries = groups.Select(Function(g, i) Dunnett.Summarize(i.ToString(), Names(3 - i), g)).ToArray()
        Dim dunnettResult = Dunnett.Analyze(summaries, "3", admittedAnovaMse:=CDbl(result(1, 2)))
        Assert.IsTrue(dunnettResult.Available, dunnettResult.Diagnostic)
        For i = 0 To 2
            Assert.AreEqual((quarterUnits(i).Sum() - quarterUnits(3).Sum()) / 20.0, dunnettResult.Comparisons(i).Difference, 1.0E-12)
        Next
    End Sub

    <TestMethod>
    Public Sub UnequalDyadicGroupsKeepSmallResidualsAndMeanContrasts()
        Const origin As Double = 1125899906842624.0
        Dim groups As Double()() = {New Double() {0, 0.25}, New Double() {0, 0.25, 0.25}, New Double() {0, 0.5}}
        For Each shift In {0.0, origin}
            Dim translated = groups.Select(Function(g) g.Select(Function(x) x + shift).ToArray()).ToArray()
            Dim model As New OneWayANOVA(translated, {"a", "control", "b"})
            Dim result = model.compute()
            Assert.AreEqual((1.0 / 32 + 1.0 / 24 + 1.0 / 8) / 4, CDbl(result(1, 2)), 1.0E-15)
            Assert.AreEqual(3.0 / 14, CDbl(result(2, 0)), 1.0E-15)
            model.FisherLSD()
            model.TukeyKramer()
            Assert.AreEqual(-1.0 / 24, model.FisherLSDPlotData.Estimates(0), 1.0E-15)
            Assert.AreEqual(-1.0 / 24, model.TukeyKramerPlotData.Estimates(0), 1.0E-15)
            Dim summaries = translated.Select(Function(g, i) Dunnett.Summarize(i.ToString(), "", g)).ToArray()
            Dim dn = Dunnett.Analyze(summaries, "1", admittedAnovaMse:=CDbl(result(1, 2)))
            Assert.IsTrue(dn.Available, dn.Diagnostic)
            Assert.AreEqual(-1.0 / 24, dn.Comparisons(0).Difference, 1.0E-15)
            Dim hi = HsuMcb.Analyze(summaries, BestDirection.HighestMean, admittedAnovaMse:=CDbl(result(1, 2)))
            Dim lo = HsuMcb.Analyze(summaries, BestDirection.LowestMean, admittedAnovaMse:=CDbl(result(1, 2)))
            Assert.IsTrue(hi.Available, hi.Diagnostic)
            Assert.IsTrue(lo.Available, lo.Diagnostic)
            Assert.AreEqual("2", hi.Comparisons(0).BestOtherIds.Single())
            Assert.AreEqual("1", lo.Comparisons(0).BestOtherIds.Single())
            Assert.AreEqual(-1.0 / 8, hi.Comparisons(0).Estimate, 1.0E-15)
            Assert.AreEqual(-1.0 / 24, lo.Comparisons(0).Estimate, 1.0E-15)
        Next
    End Sub

    <TestMethod>
    Public Sub SmallWithinGroupErrorSurvivesLargeBetweenGroupVariation()
        Dim groups As Double()() = {New Double() {-1.0E12, -1.0E12 + 0.25}, New Double() {1.0E12, 1.0E12 + 0.5}}
        Dim result = New OneWayANOVA(groups, {"a", "b"}).compute()
        Assert.AreEqual(0.15625, CDbl(result(1, 0)), 1.0E-15)
        Assert.AreEqual(0.078125, CDbl(result(1, 2)), 1.0E-15)
        Assert.AreEqual(1.0, CDbl(result(0, 0)) / (2.0E12 + 0.125) ^ 2, 1.0E-15)
    End Sub

    <TestMethod>
    Public Sub ClassicalZeroAndNonrepresentableErrorHaveDistinctOutcomes()
        Dim constant = New OneWayANOVA({New Double() {1, 1}, New Double() {2, 2}}, {"a", "b"}).compute()
        Assert.AreEqual(0.0, CDbl(constant(1, 2)))
        Assert.AreEqual(Double.PositiveInfinity, CDbl(constant(0, 3)))
        Assert.AreEqual(0.0, CDbl(constant(0, 4)))
        For Each magnitude In {1.0E200, 1.0E-200}
            Dim groups = {New Double() {0, magnitude}, New Double() {0, magnitude}}
            Assert.ThrowsException(Of ArithmeticException)(Function() New OneWayANOVA(groups, {"a", "b"}).compute())
        Next
    End Sub

    <TestMethod>
    Public Sub SuppliedVarianceMustAgreeAtTheOriginalBoundary()
        Dim groups = {New DunnettGroup("c", "control", 2, 0, 1), New DunnettGroup("t", "treatment", 2, 2, 1)}
        ' At MSE 1 the bound is 256 ulps, including the small supplied-scale correction.
        Dim inside = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(1.0) + 256)
        Dim outside = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(1.0) + 257)
        For Each mse In {1.0, inside, outside, 2.0, 0.0, -1.0, Double.NaN, Double.PositiveInfinity}
            Dim dn = Dunnett.Analyze(groups, "c", admittedAnovaMse:=mse)
            Dim hs = HsuMcb.Analyze(groups, BestDirection.HighestMean, admittedAnovaMse:=mse)
            If mse = 1.0 OrElse mse = inside Then
                Assert.IsTrue(dn.Available, dn.Diagnostic)
                Assert.IsTrue(hs.Available, hs.Diagnostic)
                Assert.AreEqual(mse, dn.MeanSquareError)
                Assert.AreEqual(mse, hs.MeanSquareError)
                Assert.AreEqual(Math.Sqrt(mse), dn.Comparisons(0).StandardError)
            Else
                StringAssert.StartsWith(dn.Diagnostic, "DUNNETT_POOLED_DISAGREEMENT:")
                StringAssert.StartsWith(hs.Diagnostic, "HSU_MCB_POOLED_DISAGREEMENT:")
                Assert.AreEqual(0, dn.Comparisons.Length)
                Assert.AreEqual(0, hs.Comparisons.Count)
            End If
        Next
        Dim incompatible = {groups(0), New DunnettGroup("t", "treatment", 1, 2, 1)}
        StringAssert.StartsWith(Dunnett.Analyze(incompatible, "c", admittedAnovaMse:=1).Diagnostic, "DUNNETT_SUMMARY:")
        StringAssert.StartsWith(HsuMcb.Analyze(incompatible, BestDirection.LowestMean, admittedAnovaMse:=1).Diagnostic, "HSU_MCB_SUMMARY:")
    End Sub
End Class
