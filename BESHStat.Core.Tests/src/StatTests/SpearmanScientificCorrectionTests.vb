Option Explicit On
Option Strict On

Imports System.Diagnostics
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.nonparametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports SpearmanTestResult = BESHStatNG.Core.TestResult

<TestClass>
Public Class SpearmanScientificCorrectionTests
    Public Property TestContext As TestContext

    <DataTestMethod>
    <DataRow(0)>
    <DataRow(1)>
    Public Sub InsufficientPairsHaveNoNumericInference(pairCount As Integer)
        Dim data = Enumerable.Repeat(1.0R, pairCount).ToArray()
        Dim method = New SpearmanRho(data, data, "X", "Y")
        Dim result = method.Compute()

        Assert.AreEqual(pairCount, method.SampleSize)
        Assert.AreEqual(SpearmanUnavailableReason.InsufficientPairs, method.UnavailableReason)
        AssertUnavailable(method, result)
    End Sub

    <DataTestMethod>
    <DataRow(True, False)>
    <DataRow(False, True)>
    <DataRow(True, True)>
    Public Sub ConstantRanksHaveNoNumericInference(constantX As Boolean, constantY As Boolean)
        Dim constant As Double() = {7, 7, 7, 7, 7, 7}
        Dim varying As Double() = {1, 2, 3, 4, 5, 6}
        Dim method = New SpearmanRho(If(constantX, constant, varying),
                                     If(constantY, constant, varying), "X", "Y")
        Dim result = method.Compute()

        Assert.AreEqual(SpearmanUnavailableReason.ConstantRanks, method.UnavailableReason)
        AssertUnavailable(method, result)
        Dim native = method.wrapResults()(0)
        Dim portable = method.wrapResults(useBlankUnavailable:=True)(0)
        Assert.AreEqual(8, native.TotalRows)
        Assert.AreEqual("A rank vector is constant.", native.returnSelf()(0, 1))
        Assert.AreEqual("NE", native.returnSelf()(2, 1))
        Assert.AreEqual("NE", native.returnSelf()(7, 1))
        Assert.AreEqual(4, native.PvalCells.Count)
        Assert.AreEqual("", portable.returnSelf()(0, 1))
        Assert.IsNull(portable.returnSelf()(2, 1))
        Assert.IsNull(portable.returnSelf()(7, 1))
        Assert.AreEqual(0, portable.PvalCells.Count)
    End Sub

    <DataTestMethod>
    <DataRow(1)>
    <DataRow(-1)>
    Public Sub TwoPairsHaveCoefficientAndInclusiveExactTails(direction As Integer)
        Dim method = New SpearmanRho({3.0R, 5.0R}, {7.0R, 7.0R + direction}, "X", "Y")
        Dim result = method.Compute()

        Assert.AreEqual(CDbl(direction), method.correlCoef)
        Assert.IsTrue(method.RhoAvailable)
        Assert.IsTrue(method.ExactAvailable)
        Assert.IsFalse(method.TAvailable)
        Assert.IsFalse(method.HasConfidenceInterval)
        Assert.IsTrue(Double.IsNaN(result.Pvalue))
        Assert.IsTrue(Double.IsNaN(result.DF1))
        AssertTails(result, If(direction > 0, 1.0R, 0.5R), If(direction > 0, 0.5R, 1.0R), 1.0R)
        Dim portable = method.wrapResults(useBlankUnavailable:=True)(0)
        Assert.AreEqual(10, portable.TotalRows)
        Assert.IsNull(portable.returnSelf()(4, 1))
        CollectionAssert.AreEqual({7, 8, 9}, portable.PvalCells.Select(Function(cell) cell.BodyRow).ToArray())
    End Sub

    <TestMethod>
    Public Sub ThreePairsHavePrimaryAndExactInferenceWithoutFisherInterval()
        Dim method = New SpearmanRho({1.0R, 2.0R, 3.0R}, {1.0R, 3.0R, 2.0R}, "X", "Y")
        Dim result = method.Compute()

        Assert.AreEqual(0.5R, method.correlCoef)
        Assert.AreEqual(2.0R / 3.0R, method.pvalue, 0.00000000000001R)
        Assert.AreEqual(1.0R, result.DF1)
        Assert.IsFalse(method.HasConfidenceInterval)
        Assert.IsTrue(Double.IsNaN(method.ConfidenceLower))
        Assert.IsTrue(Double.IsNaN(method.ConfidenceUpper))
        AssertTails(result, 5.0R / 6.0R, 0.5R, 1.0R)
    End Sub

    <TestMethod>
    Public Sub TiedAsymmetricNullUsesInclusiveAbsoluteTailAndPreservesExchangeAndReflection()
        Dim x As Double() = {1, 1, 1, 1, 2}
        Dim y As Double() = {1, 1, 1, 2, 2}
        Dim direct = New SpearmanRho(x, y, "X", "Y").Compute()
        Dim exchanged = New SpearmanRho(y, x, "Y", "X").Compute()
        Dim reflected = New SpearmanRho(x, y.Select(Function(value) -value).ToArray(), "X", "Y").Compute()
        Dim order = {4, 1, 0, 3, 2}
        Dim permuted = New SpearmanRho(order.Select(Function(i) x(i)).ToArray(),
                                       order.Select(Function(i) y(i) * y(i)).ToArray(), "X", "Y").Compute()

        ' Independently enumerated labelled lower, upper and absolute tails are 120, 48, 48 of 120.
        Assert.AreEqual(15.0R / Math.Sqrt(600.0R), direct.TestStatistics1, 0.00000000000001R)
        AssertTails(direct, 1.0R, 0.4R, 0.4R)
        AssertTails(exchanged, 1.0R, 0.4R, 0.4R)
        AssertTails(reflected, 0.4R, 1.0R, 0.4R)
        AssertTails(permuted, 1.0R, 0.4R, 0.4R)
        Assert.AreEqual(direct.TestStatistics1, exchanged.TestStatistics1)
        Assert.AreEqual(-direct.TestStatistics1, reflected.TestStatistics1)
        Assert.AreEqual(direct.TestStatistics1, permuted.TestStatistics1)
    End Sub

    <TestMethod>
    Public Sub ZeroRhoIsAvailableForVariableRanks()
        Dim method = New SpearmanRho({1.0R, 2.0R, 3.0R, 4.0R}, {2.0R, 4.0R, 1.0R, 3.0R}, "X", "Y")
        Dim result = method.Compute()

        Assert.AreEqual(0.0R, method.correlCoef)
        Assert.IsTrue(method.RhoAvailable)
        Assert.IsTrue(method.TAvailable)
        Assert.AreEqual(1.0R, method.pvalue)
        Assert.AreEqual(1.0R, result.PvalueExact)
        Assert.IsTrue(method.HasConfidenceInterval)
    End Sub

    <TestMethod>
    Public Sub SignedZeroTiesAndExtremeFiniteValuesUseTheirMidranks()
        Dim x As Double() = {-0.0R, 0.0R, 1.0R, 2.0R, 3.0R, 3.0R}
        Dim y As Double() = {2, 1, 1, 3, 4, 4}
        Dim original = New SpearmanRho(x, y, "X", "Y").Compute()
        x(2) = 6.0E307
        x(3) = 1.2E308
        x(4) = Double.MaxValue
        x(5) = Double.MaxValue
        Dim transformed = New SpearmanRho(x, y, "X", "Y").Compute()

        Assert.AreEqual(19.0R / 22.0R, original.TestStatistics1, 0.00000000000001R)
        Assert.AreEqual(original.TestStatistics1, transformed.TestStatistics1)
        Assert.AreEqual(original.Pvalue, transformed.Pvalue)
        Assert.AreEqual(48.0R / 720.0R, original.PvalueExact)
        Assert.AreEqual(original.PvalueExact, transformed.PvalueExact)
    End Sub

    <TestMethod>
    Public Sub FisherIntervalRespondsToAlphaAndPreservesOtherInference()
        Dim method = New SpearmanRho({1.0R, 2.0R, 3.0R, 4.0R, 5.0R, 6.0R},
                                     {1.0R, 3.0R, 2.0R, 6.0R, 4.0R, 5.0R}, "X", "Y")
        Dim first = method.Compute(alpha:=0.05R)
        Assert.IsTrue(method.HasConfidenceInterval)
        Assert.AreEqual(0.05R, method.Alpha)
        Assert.AreEqual(-0.10732436824253741R, method.ConfidenceLower, 0.00000000000001R)
        Assert.AreEqual(0.97351163763440285R, method.ConfidenceUpper, 0.00000000000001R)
        Dim second = method.Compute(alpha:=0.10R)
        Assert.AreEqual(0.10R, method.Alpha)
        Assert.AreEqual(0.07405392006372255R, method.ConfidenceLower, 0.00000000000001R)
        Assert.AreEqual(0.9621069418431174R, method.ConfidenceUpper, 0.00000000000001R)
        Assert.AreEqual(first.TestStatistics1, second.TestStatistics1)
        Assert.AreEqual(first.Pvalue, second.Pvalue)
        Assert.AreEqual(first.PvalueExact, second.PvalueExact)
    End Sub

    <TestMethod>
    Public Sub TenTiedPairsMatchAllLabelledTailCounts()
        Dim x As Double() = {1, 1, 2, 2, 3, 3, 4, 4, 5, 5}
        Dim y As Double() = {2, 1, 1, 4, 3, 3, 5, 4, 5, 2}
        Dim result = New SpearmanRho(x, y, "X", "Y").Compute()

        Assert.AreEqual(0.6R, result.TestStatistics1)
        Assert.AreEqual(0.066688R, result.Pvalue, 0.00000000000001R)
        AssertTails(result, 3525824.0R / 3628800.0R, 156704.0R / 3628800.0R, 313408.0R / 3628800.0R)
    End Sub

    <TestMethod>
    <Timeout(30000)>
    Public Sub TenUntiedPairsCompleteTheirBoundedExactRun()
        Dim x = Enumerable.Range(1, 10).Select(Function(value) CDbl(value)).ToArray()
        Dim method = New SpearmanRho(x, x, "X", "Y")
        Dim clock = Stopwatch.StartNew()
        Dim result = method.Compute()
        clock.Stop()
        TestContext.WriteLine($"10 untied pairs, 3628800 labelled permutations, {clock.Elapsed.TotalMilliseconds:F3} ms")

        AssertTails(result, 1.0R, 1.0R / 3628800.0R, 2.0R / 3628800.0R)
        Assert.AreEqual(0.0R, result.Pvalue)
        Assert.IsFalse(method.HasConfidenceInterval)
    End Sub

    <TestMethod>
    Public Sub CancellationDuringExactEnumerationRetiresAllNumericResults()
        Dim x = Enumerable.Range(1, 9).Select(Function(value) CDbl(value)).ToArray()
        Dim method = New SpearmanRho(x, x, "X", "Y")
        Dim previous = method.Compute()
        Assert.IsTrue(method.ExactAvailable)
        Using cancellation As New CancellationTokenSource()
            Dim cancelAtProgress As New CancellingReporter(cancellation)
            Dim failure = Assert.ThrowsException(Of OperationCanceledException)(
                Sub() method.Compute(cancelAtProgress, 0.05R, cancellation.Token))

            Assert.AreEqual(cancellation.Token, failure.CancellationToken)
            Assert.IsTrue(cancelAtProgress.ReportedPercent > 0 AndAlso cancelAtProgress.ReportedPercent < 100)
            Assert.AreEqual(SpearmanUnavailableReason.NotComputed, method.UnavailableReason)
            Assert.IsFalse(method.RhoAvailable)
            Assert.IsFalse(method.TAvailable)
            Assert.IsFalse(method.ExactAvailable)
            Assert.IsFalse(method.HasConfidenceInterval)
            Assert.IsTrue(previous.bExactAvailable)
        End Using
    End Sub

    <DataTestMethod>
    <DataRow(11)>
    <DataRow(12)>
    <DataRow(21)>
    <DataRow(28)>
    <DataRow(29)>
    <DataRow(30)>
    Public Sub LargePerfectInputsRetainThePrimaryLimitWithoutExactOrInterval(pairs As Integer)
        Dim x = Enumerable.Range(1, pairs).Select(Function(value) CDbl(value)).ToArray()
        For Each direction As Integer In {-1, 1}
            Dim y = x.Select(Function(value) direction * value).ToArray()
            Dim method = New SpearmanRho(x, y, "X", "Y")
            Dim result = method.Compute()

            Assert.AreEqual(CDbl(direction), method.correlCoef)
            Assert.AreEqual(0.0R, result.Pvalue)
            Assert.AreEqual(If(direction > 0, 0.0R, 1.0R), result.PvalueUpperSide)
            Assert.AreEqual(If(direction > 0, 1.0R, 0.0R), result.PvalueLowerSide)
            Assert.IsFalse(method.HasConfidenceInterval)
            AssertNoExact(result)
        Next
    End Sub

    <TestMethod>
    Public Sub SecondaryInferenceIsAbsentRegardlessOfReflectionAndWhichColumnTies()
        Dim x = Enumerable.Range(1, 11).Select(Function(value) CDbl(value)).ToArray()
        Dim y As Double() = {1, 3, 2, 6, 4, 5, 7, 9, 8, 11, 10}
        Dim tiedX As Double() = {1, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10}
        Dim tiedY As Double() = {2, 1, 3, 5, 4, 6, 8, 7, 9, 11, 10}
        Dim positive = New SpearmanRho(x, y, "X", "Y").Compute()
        Dim negative = New SpearmanRho(x, y.Select(Function(value) 12.0R - value).ToArray(), "X", "Y").Compute()
        Dim tiesInX = New SpearmanRho(tiedX, tiedY, "X", "Y").Compute()
        Dim tiesInY = New SpearmanRho(tiedY, tiedX, "Y", "X").Compute()

        Assert.AreEqual(0.000011183037701493202R, positive.Pvalue, 0.00000000000000001R)
        Assert.AreEqual(positive.Pvalue, negative.Pvalue)
        Assert.AreEqual(-positive.TestStatistics1, negative.TestStatistics1)
        Assert.AreEqual(0.0000007419726550680071R, tiesInX.Pvalue, 0.000000000000000001R)
        Assert.AreEqual(tiesInX.Pvalue, tiesInY.Pvalue)
        For Each result As SpearmanTestResult In {positive, negative, tiesInX, tiesInY}
            AssertNoExact(result)
        Next
    End Sub

    <TestMethod>
    Public Sub InteriorNearPerfectCoefficientKeepsItsFisherInterval()
        Dim x = Enumerable.Range(1, 200).Select(Function(value) CDbl(value)).ToArray()
        Dim y = DirectCast(x.Clone(), Double())
        y(99) += 1.0R
        y(100) -= 1.0R
        Dim method = New SpearmanRho(x, y, "X", "Y")
        Dim result = method.Compute()

        Assert.AreEqual(1.0R - 12.0R / (200.0R * (200.0R ^ 2 - 1.0R)), result.TestStatistics1, 0.000000000000001R)
        Assert.IsTrue(result.TestStatistics1 < 1.0R)
        Assert.IsTrue(method.HasConfidenceInterval)
        AssertNoExact(result)
    End Sub

    <TestMethod>
    Public Sub MalformedVectorsAndAlphaCannotPublishValidResults()
        Dim method = New SpearmanRho({1.0R, 2.0R}, {2.0R, 3.0R}, "X", "Y")
        Assert.IsTrue(method.Compute(alpha:=0.0001R).bExactAvailable)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() method.Compute(alpha:=Double.NaN))
        Assert.IsFalse(method.RhoAvailable)
        Assert.IsFalse(method.ExactAvailable)
        Dim nonfinite = New SpearmanRho({1.0R, Double.PositiveInfinity}, {2.0R, 3.0R}, "X", "Y")
        Dim unpaired = New SpearmanRho({1.0R, 2.0R}, {3.0R}, "X", "Y")
        Assert.ThrowsException(Of ArgumentException)(Sub() nonfinite.Compute())
        Assert.ThrowsException(Of ArgumentException)(Sub() unpaired.Compute())
    End Sub

    Private Shared Sub AssertTails(result As SpearmanTestResult, lower As Double, upper As Double, twoSided As Double)
        Assert.IsTrue(result.bExactAvailable)
        Assert.AreEqual(lower, result.pValueExactLowerSide, 0.00000000000001R)
        Assert.AreEqual(upper, result.pValueExactUpperSide, 0.00000000000001R)
        Assert.AreEqual(twoSided, result.PvalueExact, 0.00000000000001R)
    End Sub

    Private Shared Sub AssertNoExact(result As SpearmanTestResult)
        Assert.IsFalse(result.bExactAvailable)
        Assert.IsTrue(Double.IsNaN(result.PvalueExact))
        Assert.IsTrue(Double.IsNaN(result.pValueExactLowerSide))
        Assert.IsTrue(Double.IsNaN(result.pValueExactUpperSide))
    End Sub

    Private Shared Sub AssertUnavailable(method As SpearmanRho, result As SpearmanTestResult)
        Assert.IsFalse(method.RhoAvailable)
        Assert.IsFalse(method.TAvailable)
        Assert.IsFalse(method.HasConfidenceInterval)
        Assert.IsTrue(Double.IsNaN(result.TestStatistics1))
        Assert.IsTrue(Double.IsNaN(result.Pvalue))
        Assert.IsTrue(Double.IsNaN(result.PvalueLowerSide))
        Assert.IsTrue(Double.IsNaN(result.PvalueUpperSide))
        Assert.IsTrue(Double.IsNaN(method.ConfidenceLower))
        Assert.IsTrue(Double.IsNaN(method.ConfidenceUpper))
        AssertNoExact(result)
    End Sub

    Private NotInheritable Class CancellingReporter
        Implements IProgressReporter

        Private ReadOnly source As CancellationTokenSource
        Public Property ReportedPercent As Integer

        Public Sub New(source As CancellationTokenSource)
            Me.source = source
        End Sub

        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            ReportedPercent = percent
            If percent > 0 Then source.Cancel()
        End Sub
    End Class
End Class
