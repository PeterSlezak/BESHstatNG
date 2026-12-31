Option Strict On

Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.assumptions
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FittedNormalTestsTests
    <DataTestMethod>
    <DataRow(10, 10, 0.9865768494104318R, 0.9952832028920645R, 0.01820044015852066R, 0.9756084917711185R)>
    <DataRow(10, 16, 0.8974111855616999R, 0.1736809953864411R, 0.04404313112909919R, 0.5684979976846483R)>
    <DataRow(10, 18, 0.8476001039703431R, 0.05178624776731518R, 0.06959446955159079R, 0.2550188608838335R)>
    <DataRow(10, 30, 0.6417650865088533R, 0.0009240118010129455R, 0.2297584150862725R, 0.001656683994558712R)>
    <DataRow(20, 1000, 0.2285982149181116R, 3.533397205314354E-8R, 1.407818993946013R, -1.0R)>
    Public Sub AgreesWithIndependentReference(n As Integer, last As Integer, sfStatistic As Double, sfP As Double,
                                               cvmStatistic As Double, cvmP As Double)
        Dim values = Enumerable.Range(1, n - 1).Select(Function(i) CDbl(i)).Append(CDbl(last)).ToArray()
        Dim result = FittedNormalTests.Run(values)
        Assert.AreEqual(sfStatistic, result.ShapiroFrancia.Statistic.Value, 1.0E-12R)
        Assert.AreEqual(sfP, result.ShapiroFrancia.Probability.Value, If(sfP < 1.0E-5R, sfP * 1.0E-7R, 1.0E-10R))
        Assert.AreEqual(cvmStatistic, result.CramerVonMises.Statistic.Value, 1.0E-12R)
        If cvmP < 0.0R Then
            Assert.AreEqual(FittedNormalTestStatus.ApproximationLimit, result.CramerVonMises.Status)
            Assert.IsFalse(result.CramerVonMises.Probability.HasValue)
        Else
            Assert.AreEqual(cvmP, result.CramerVonMises.Probability.Value, 1.0E-10R)
        End If
        Console.WriteLine(FormattableString.Invariant(
            $"n={n} last={last} sfW={result.ShapiroFrancia.Statistic:R} sfP={result.ShapiroFrancia.Probability:R} cvmW={result.CramerVonMises.Statistic:R} cvmP={result.CramerVonMises.Probability:R} cvmStatus={result.CramerVonMises.Status}"))
    End Sub

    <DataTestMethod>
    <DataRow(4, False, False)> <DataRow(5, True, False)> <DataRow(7, True, False)>
    <DataRow(8, True, True)> <DataRow(9, True, True)> <DataRow(4999, True, True)>
    <DataRow(5000, True, True)> <DataRow(5001, False, True)> <DataRow(8193, False, True)>
    Public Sub GatesAreIndependent(n As Integer, sf As Boolean, cvm As Boolean)
        Dim values = Enumerable.Range(1, n).Select(Function(i) distributions.QNorm((i - 0.375R) / (n + 0.25R), 0.0R, 1.0R)).ToArray()
        Dim result = FittedNormalTests.Run(values)
        Assert.AreEqual(sf, result.ShapiroFrancia.Statistic.HasValue)
        Assert.AreEqual(cvm, result.CramerVonMises.Statistic.HasValue)
        If sf Then
            Assert.AreEqual(1.0R, result.ShapiroFrancia.Statistic.Value, 1.0E-15R)
            Assert.AreEqual(1.0R, result.ShapiroFrancia.Probability.Value)
        Else
            Assert.AreEqual(FittedNormalTestStatus.Inapplicable, result.ShapiroFrancia.Status)
        End If
        Assert.AreEqual(If(cvm, FittedNormalTestStatus.ProbabilityAvailable, FittedNormalTestStatus.Inapplicable), result.CramerVonMises.Status)
    End Sub

    <TestMethod>
    Public Sub ScaleLocationReflectionAndOrderPreserveBothTests()
        Dim values = {8.0R, 1.0R, 4.0R, 3.0R, 4.0R, 7.0R, 5.0R, 2.0R, 15.0R, 6.0R}
        Dim original = DirectCast(values.Clone(), Double())
        Dim reference = FittedNormalTests.Run(values)
        For Each transformed In {
            values.Reverse().ToArray(),
            values.Select(Function(x) -x).ToArray(),
            values.Select(Function(x) Math.Pow(2, 1020) + x * Math.Pow(2, 968)).ToArray(),
            values.Select(Function(x) x * Double.Epsilon).ToArray(),
            values.Select(Function(x) (x - 8.0R) * Math.Pow(2, 1021)).ToArray()}
            Dim actual = FittedNormalTests.Run(transformed)
            Assert.IsTrue(actual.ShapiroFrancia.HasTies AndAlso actual.CramerVonMises.HasTies)
            Assert.AreEqual(reference.ShapiroFrancia.Statistic.Value, actual.ShapiroFrancia.Statistic.Value, 1.0E-14R)
            Assert.AreEqual(reference.ShapiroFrancia.Probability.Value, actual.ShapiroFrancia.Probability.Value, 1.0E-12R)
            Assert.AreEqual(reference.CramerVonMises.Statistic.Value, actual.CramerVonMises.Statistic.Value, 1.0E-14R)
            Assert.AreEqual(reference.CramerVonMises.Probability.Value, actual.CramerVonMises.Probability.Value, 1.0E-12R)
        Next
        CollectionAssert.AreEqual(original, values)
    End Sub

    <TestMethod>
    Public Sub ConstantNonfiniteAndCancellationDoNotProduceInference()
        Dim values = Enumerable.Repeat(2.0R, 10).ToArray()
        Dim constant = FittedNormalTests.Run(values)
        Assert.AreEqual(FittedNormalTestStatus.ConstantSample, constant.ShapiroFrancia.Status)
        Assert.AreEqual(FittedNormalTestStatus.ConstantSample, constant.CramerVonMises.Status)
        Assert.IsFalse(constant.ShapiroFrancia.Statistic.HasValue OrElse constant.CramerVonMises.Probability.HasValue)
        For Each invalid In {Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity}
            values(1) = invalid
            Dim failed = FittedNormalTests.Run(values)
            Assert.AreEqual(FittedNormalTestStatus.InvalidInput, failed.ShapiroFrancia.Status)
            Assert.AreEqual(FittedNormalTestStatus.InvalidInput, failed.CramerVonMises.Status)
            Assert.IsFalse(failed.ShapiroFrancia.Probability.HasValue OrElse failed.CramerVonMises.Statistic.HasValue)
        Next
        Assert.ThrowsException(Of ArgumentNullException)(Sub() FittedNormalTests.Run(Nothing))
        Using cancellation As New CancellationTokenSource
            cancellation.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() FittedNormalTests.Run(values, cancellation.Token))
        End Using
    End Sub

    <TestMethod>
    Public Sub CalibrationSelectsThePublishedBranchAtEachJoin()
        Dim thresholds = {0.0275R, 0.051R, 0.092R, 1.1R}
        Dim expectedLeft = {0.8790162224852946R, 0.4971298483392381R, 0.14503099627395113R, 7.369655267020718E-10R}
        Dim expectedRight = {0.8789344400685170R, 0.4974417060588127R, 0.14505330955871165R}
        For i = 0 To thresholds.Length - 1
            Dim point = thresholds(i)
            Dim bits = BitConverter.DoubleToInt64Bits(point)
            Dim left = FittedNormalTests.CalibrateCramerVonMises(0.1R, BitConverter.Int64BitsToDouble(bits - 1), False)
            Assert.AreEqual(expectedLeft(i), left.Probability.Value, Math.Max(1.0E-16R, expectedLeft(i) * 1.0E-12R), "Left of " & point)
            For Each t In {point, BitConverter.Int64BitsToDouble(bits + 1)}
                Dim right = FittedNormalTests.CalibrateCramerVonMises(0.1R, t, False)
                Assert.AreEqual(0.1R, right.Statistic.Value)
                If i = expectedRight.Length Then
                    Assert.AreEqual(FittedNormalTestStatus.ApproximationLimit, right.Status)
                    Assert.IsFalse(right.Probability.HasValue)
                Else
                    Assert.AreEqual(expectedRight(i), right.Probability.Value, 1.0E-12R, "At or right of " & point)
                End If
            Next
        Next
    End Sub
End Class
