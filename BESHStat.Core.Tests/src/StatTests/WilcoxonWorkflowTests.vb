Option Explicit On
Option Strict On
Option Infer On

Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.nonparametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class WilcoxonWorkflowTests

    <TestMethod>
    Public Sub ReflectingOrPermutingPairsPreservesTwoSidedInferenceAndReflectsShift()
        Dim direct = FromDifferences(1, 2, 3, 4, 5, 6)
        Dim reflected = FromDifferences(-1, -2, -3, -4, -5, -6)
        Dim permuted = FromDifferences(4, 1, 6, 3, 5, 2)
        Dim directTest = direct.Compute()
        Dim reflectedTest = reflected.Compute()
        Dim permutedTest = permuted.Compute()

        Assert.AreEqual(2.096569673443837, directTest.TestStatistics1, 1.0E-14)
        Assert.AreEqual(-directTest.TestStatistics1, reflectedTest.TestStatistics1, 0.0)
        Assert.AreEqual(directTest.TestStatistics1, permutedTest.TestStatistics1, 0.0)
        Assert.AreEqual(0.03603168621823355, directTest.Pvalue, 1.0E-14)
        Assert.AreEqual(directTest.Pvalue, reflectedTest.Pvalue, 0.0)
        Assert.AreEqual(directTest.Pvalue, permutedTest.Pvalue, 0.0)
        AssertCounts(direct, 2L, 64L, 1L, 64L)
        AssertCounts(reflected, 2L, 1L, 64L, 64L)
        AssertCounts(permuted, 2L, 64L, 1L, 64L)

        Dim positiveShift = direct.ComputeShift(0.05)
        Dim negativeShift = reflected.ComputeShift(0.05)
        Assert.AreEqual(3.5, positiveShift.Estimate, 0.0)
        Assert.AreEqual(1.0, positiveShift.LowerLimit, 0.0)
        Assert.AreEqual(6.0, positiveShift.UpperLimit, 0.0)
        Assert.AreEqual(0.96875, direct.AttainedConfidenceLevel.Value, 0.0)
        Assert.AreEqual(-positiveShift.Estimate, negativeShift.Estimate, 0.0)
        Assert.AreEqual(-positiveShift.UpperLimit, negativeShift.LowerLimit, 0.0)
        Assert.AreEqual(-positiveShift.LowerLimit, negativeShift.UpperLimit, 0.0)
        Assert.AreEqual(direct.AttainedConfidenceLevel, reflected.AttainedConfidenceLevel)
        Assert.AreEqual(0.03125, direct.signTest().Pvalue, 1.0E-14)
        Assert.AreEqual(0.03125, reflected.signTest().Pvalue, 1.0E-14)
    End Sub

    <TestMethod>
    Public Sub TiedMidranksAndZeroDifferencesShareOnePreparedSample()
        Dim model = FromDifferences(0, 1, -1, 2, -2, 3, 3, -4, 0)
        Dim result = model.Compute()
        Dim shift = model.ComputeShift()
        Dim signs = model.signTest()

        Assert.AreEqual(9, model.SampleSize)
        Assert.AreEqual(7, model.NonzeroDifferenceCount)
        Assert.AreEqual(4, model.PositiveDifferenceCount)
        Assert.AreEqual(3, model.NegativeDifferenceCount)
        CollectionAssert.AreEqual(New Double() {0, 1.5, 1.5, 3.5, 3.5, 5.5, 5.5, 7, 0}, model.SignedRanks)
        Assert.AreEqual(16.0, model.PositiveRankSum, 0.0)
        Assert.AreEqual(0.7987883078617406, result.Pvalue, 1.0E-14)
        AssertCounts(model, 102L, 85L, 51L, 128L)
        Assert.AreEqual(0.5, shift.Estimate, 0.0)
        Assert.AreEqual(WilcoxonShiftUnavailableReason.TiesOrZeros, model.ShiftUnavailableReason)
        Assert.IsTrue(Double.IsNaN(shift.LowerLimit))
        Assert.IsTrue(Double.IsNaN(shift.UpperLimit))
        Assert.AreEqual(1.0, signs.Pvalue, 1.0E-15)
        Assert.AreEqual(4.0, signs.TestStatistics1, 0.0)
        Assert.AreEqual(3.0, signs.TestStatistics2, 0.0)
    End Sub

    <TestMethod>
    Public Sub SignedZeroBitsAndTinyNonzeroDifferencesArePreserved()
        Dim negativeZero As Double = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim model = FromDifferences(0, negativeZero, 1.0E-14, -2.0E-14, 3.0E-14)
        Dim test = model.Compute()
        Dim shift = model.ComputeShift()

        Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(model.Differences(0)))
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(model.Differences(1)))
        Assert.AreEqual(3, model.NonzeroDifferenceCount)
        CollectionAssert.AreEqual(New Double() {0, 0, 1, 2, 3}, model.SignedRanks)
        Assert.AreEqual(0.7892680261342813, test.Pvalue, 1.0E-14)
        AssertCounts(model, 6L, 6L, 3L, 8L)
        Assert.AreEqual(4.999999999999999E-15, shift.Estimate, 1.0E-30)
    End Sub

    <DataTestMethod>
    <DataRow(4, 2.5)>
    <DataRow(5, 3.0)>
    Public Sub SmallUntiedSamplesHaveAnEstimateWithoutAnUnattainableInterval(count As Integer, estimate As Double)
        Dim model = FromRange(count)
        Dim shift = model.ComputeShift(0.05)
        Assert.IsTrue(model.HasShiftEstimate)
        Assert.AreEqual(estimate, shift.Estimate, 0.0)
        Assert.AreEqual(WilcoxonIntervalMethod.None, model.ShiftIntervalMethod)
        Assert.AreEqual(WilcoxonShiftUnavailableReason.UnattainableLevel, model.ShiftUnavailableReason)
        Assert.IsFalse(model.AttainedConfidenceLevel.HasValue)
        Assert.IsTrue(Double.IsNaN(shift.LowerLimit))
        Assert.IsTrue(Double.IsNaN(shift.UpperLimit))
    End Sub

    <DataTestMethod>
    <DataRow(0.001, Double.NaN, Double.NaN, Double.NaN)>
    <DataRow(0.01, Double.NaN, Double.NaN, Double.NaN)>
    <DataRow(0.05, 1.0, 6.0, 0.96875)>
    <DataRow(0.1, 2.0, 5.0, 0.90625)>
    <DataRow(0.5, 3.0, 4.0, 0.5625)>
    <DataRow(0.999, 3.5, 3.5, 0.15625)>
    Public Sub ExactIntervalsUseSelectedAlphaAndReportAttainedCoverage(alpha As Double, lower As Double,
                                                                      upper As Double, coverage As Double)
        Dim model = FromRange(6)
        Dim shift = model.ComputeShift(alpha)
        Assert.AreEqual(alpha, shift.alpha, 0.0)
        Assert.AreEqual(3.5, shift.Estimate, 0.0)
        If Double.IsNaN(coverage) Then
            Assert.AreEqual(WilcoxonIntervalMethod.None, model.ShiftIntervalMethod)
            Assert.IsFalse(model.AttainedConfidenceLevel.HasValue)
            Assert.IsTrue(Double.IsNaN(shift.LowerLimit))
            Assert.IsTrue(Double.IsNaN(shift.UpperLimit))
        Else
            Assert.AreEqual(WilcoxonIntervalMethod.Exact, model.ShiftIntervalMethod)
            Assert.AreEqual(lower, shift.LowerLimit, 0.0)
            Assert.AreEqual(upper, shift.UpperLimit, 0.0)
            Assert.AreEqual(coverage, model.AttainedConfidenceLevel.Value, 0.0)
        End If
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub SixtyNonzerosKeepLosslessTinyExactTailsEvenWithTiesOrExtraZeros(tied As Boolean)
        Dim differences = Enumerable.Range(1, 60).Select(Function(value) If(tied, 1.0, CDbl(value))).Concat({0.0}).ToArray()
        Dim model = FromDifferences(differences)
        Dim test = model.Compute()
        Const assignments As Long = 1152921504606846976L
        Assert.AreEqual(61, model.SampleSize)
        Assert.AreEqual(60, model.NonzeroDifferenceCount)
        AssertCounts(model, 2L, assignments, 1L, assignments)
        Assert.AreEqual(2.0 / assignments, test.PvalueExact, 0.0)
        Assert.AreEqual(1.0 / assignments, test.pValueExactUpperSide, 0.0)
        Assert.AreEqual(2.0 / assignments, model.signTest().Pvalue, 1.0E-30)
    End Sub

    <TestMethod>
    Public Sub AboveExactLimitUsesSymmetricApproximateIntervalWithoutExactCoverage()
        Dim direct = FromRange(61)
        Dim reflected = FromDifferences(Enumerable.Range(1, 61).Select(Function(value) -CDbl(value)).ToArray())
        Dim test = direct.Compute()
        Dim positiveShift = direct.ComputeShift(0.05)
        Dim negativeShift = reflected.ComputeShift(0.05)
        Assert.IsFalse(test.bExactAvailable)
        Assert.IsNull(direct.ExactCounts)
        Assert.IsTrue(Double.IsNaN(test.PvalueExact))
        Assert.AreEqual(1.1391709252448849E-11, test.Pvalue, 1.0E-23)
        Assert.AreEqual(WilcoxonIntervalMethod.NormalApproximation, direct.ShiftIntervalMethod)
        Assert.IsFalse(direct.AttainedConfidenceLevel.HasValue)
        Assert.AreEqual(26.0, positiveShift.LowerLimit, 0.0)
        Assert.AreEqual(36.0, positiveShift.UpperLimit, 0.0)
        Assert.AreEqual(-36.0, negativeShift.LowerLimit, 0.0)
        Assert.AreEqual(-26.0, negativeShift.UpperLimit, 0.0)
    End Sub

    <TestMethod>
    Public Sub NoPairsAndOverflowCannotProduceFiniteProbabilities()
        Dim noPairs = FromDifferences()
        Dim noPairsTest = noPairs.Compute()
        Assert.AreEqual(WilcoxonInferenceStatus.NoCompletePairs, noPairs.InferenceStatus)
        Assert.IsTrue(Double.IsNaN(noPairsTest.Pvalue))
        Assert.IsTrue(Double.IsNaN(noPairs.signTest().Pvalue))
        Assert.IsTrue(Double.IsNaN(noPairs.ComputeShift().Estimate))
        Assert.AreEqual(WilcoxonShiftUnavailableReason.NoCompletePairs, noPairs.ShiftUnavailableReason)

        Dim overflow As New WilcoxonTest(New Double(,) {{1.0E308, -1.0E308}, {1, 0}}, "First", "Second")
        Dim test = overflow.Compute()
        Assert.AreEqual(2, overflow.SampleSize)
        Assert.AreEqual(WilcoxonInferenceStatus.NonfiniteDifference, overflow.InferenceStatus)
        Assert.IsTrue(Double.IsNaN(test.Pvalue))
        Assert.IsTrue(Double.IsNaN(overflow.signTest().Pvalue))
        Assert.IsTrue(Double.IsNaN(overflow.ComputeShift().Estimate))
        Assert.AreEqual(WilcoxonShiftUnavailableReason.NonfiniteDifference, overflow.ShiftUnavailableReason)
        Assert.IsNull(overflow.ExactCounts)
    End Sub

    <TestMethod>
    Public Sub AllZeroReportLabelsTheConventionAndOmitsUnavailableRoles()
        Dim model = FromDifferences(0, 0, 0, 0)
        model.Compute()
        Dim shift = model.ComputeShift()
        Dim sign = model.signTest()
        Dim native = model.wrapResults()
        Dim portable = model.wrapResults(usePortableValues:=True)

        Assert.AreEqual(0.0, shift.Estimate, 0.0)
        Assert.AreEqual(1.0, sign.Pvalue, 0.0)
        StringAssert.Contains(sign.strSpecialInformation, "no-information convention")
        Assert.AreEqual("NE", native(0).returnSelf()(4, 1))
        Assert.IsNull(portable(0).returnSelf()(4, 1))
        Assert.IsNull(portable(0).returnSelf()(6, 1))
        Assert.AreEqual(1, portable(0).PvalCells.Count)
        Assert.AreEqual(5, portable(0).PvalCells(0).BodyRow)
        Assert.AreEqual(0, portable(1).PvalCells.Count)
        Assert.AreEqual(1, portable(2).PvalCells.Count)
        Assert.AreEqual(3, portable(2).PvalCells(0).BodyRow)
    End Sub

    <TestMethod>
    Public Sub FiniteSameSignWalshAveragesAndSubnormalMedianStayRepresentable()
        Dim large = FromDifferences(1.0E308, 1.5E308, 1.7E308)
        large.Compute()
        Dim shift = large.ComputeShift()
        Assert.AreEqual(1.425E308, shift.Estimate, 2.0E292)
        Assert.IsFalse(CStr(large.wrapResults()(1).returnSelf()(1, 1)).Contains("Infinity"))
        Dim subnormal = FromDifferences(Double.Epsilon, Double.Epsilon, 2.0 * Double.Epsilon)
        Assert.AreEqual(2.0 * Double.Epsilon, subnormal.ComputeShift().Estimate, 0.0,
                        "The two middle Walsh averages round to 1 and 2 subnormal steps. Their midpoint rounds to the even step.")
        Assert.AreEqual(Double.Epsilon, FromDifferences(Double.Epsilon).ComputeShift().Estimate, 0.0)
    End Sub

    <TestMethod>
    Public Sub LargeRankVarianceAndWalshBoundAreIndependent()
        Dim large = FromRange(1024)
        Dim test = large.Compute()
        Assert.AreEqual(27.71952179834634, test.TestStatistics1, 1.0E-13)
        Assert.AreEqual(4.06214366347208E-169, test.Pvalue, 4.1E-179)
        Assert.AreEqual(512.5, large.ComputeShift().Estimate, 0.0)

        Dim bounded = FromRange(4096)
        Assert.IsTrue(bounded.Compute().TestStatistics1 > 0.0)
        Assert.IsTrue(Double.IsNaN(bounded.ComputeShift().Estimate))
        Assert.AreEqual(WilcoxonShiftUnavailableReason.WalshResourceLimit, bounded.ShiftUnavailableReason)
        Assert.AreEqual(0.0, FromDifferences(New Double(4095) {}).ComputeShift().Estimate, 0.0)
    End Sub

    <TestMethod>
    Public Sub RepeatedComputeClearsSupplementsAndUsesImmutableInput()
        ' The legacy Core constructor uses the first two columns even if more are supplied.
        Dim pairs As Double(,) = {{1, 0, Double.NaN}, {2, 0, 100}, {3, 0, 90}, {4, 0, 80}, {5, 0, 70}, {6, 0, 60}}
        Dim model As New WilcoxonTest(pairs, "First", "Second")
        pairs(0, 0) = -100.0
        Dim first = model.Compute()
        model.Differences(0) = -100.0
        model.SignedRanks(0) = 6.0
        model.ComputeShift(0.1)
        model.signTest()
        Assert.AreEqual(3, model.wrapResults().Count)

        Dim second = model.Compute()
        Assert.AreEqual(first.TestStatistics1, second.TestStatistics1, 0.0)
        Assert.AreEqual(first.Pvalue, second.Pvalue, 0.0)
        AssertCounts(model, 2L, 64L, 1L, 64L)
        Assert.AreEqual(1.0, model.Differences(0), 0.0)
        Assert.AreEqual(1.0, model.SignedRanks(0), 0.0)
        Assert.AreEqual(1, model.wrapResults().Count)
        Assert.AreEqual(WilcoxonShiftUnavailableReason.NotComputed, model.ShiftUnavailableReason)
        Assert.IsFalse(model.HasShiftEstimate)
    End Sub

    <DataTestMethod>
    <DataRow(1)>
    <DataRow(6)>
    Public Sub SmallExactComputationsReachProgressCompletion(count As Integer)
        Dim model = FromRange(count)
        Dim progress As New RecordingProgress()
        model.Compute(progress)
        Assert.AreEqual(100, progress.Values.Last())
        CollectionAssert.AreEqual(progress.Values.OrderBy(Function(value) value).ToArray(), progress.Values.ToArray())
    End Sub

    <TestMethod>
    Public Sub ExactAndWalshCancellationDoNotPublishPartialResults()
        Dim model = FromRange(60)
        Using cancellation As New CancellationTokenSource()
            Dim progress As New RecordingProgress(Sub(percent)
                                                       If percent >= 10 Then cancellation.Cancel()
                                                   End Sub)
            Dim failure = Assert.ThrowsException(Of OperationCanceledException)(Sub() model.Compute(progress, cancellation.Token))
            Assert.AreEqual(cancellation.Token, failure.CancellationToken)
            Assert.AreEqual(WilcoxonInferenceStatus.NotComputed, model.InferenceStatus)
            Assert.IsNull(model.ExactCounts)
            Assert.IsFalse(progress.Values.Contains(100))
        End Using

        Assert.IsTrue(model.Compute().bExactAvailable)
        Using cancellation As New CancellationTokenSource()
            Dim progress As New RecordingProgress(Sub(percent)
                                                       If percent >= 10 Then cancellation.Cancel()
                                                   End Sub)
            Dim failure = Assert.ThrowsException(Of OperationCanceledException)(Sub() model.ComputeShift(0.05, progress, cancellation.Token))
            Assert.AreEqual(cancellation.Token, failure.CancellationToken)
            Assert.AreEqual(WilcoxonShiftUnavailableReason.NotComputed, model.ShiftUnavailableReason)
            Assert.IsFalse(model.HasShiftEstimate)
            Assert.IsTrue(model.Compute().bExactAvailable)
        End Using
        Assert.AreEqual(30.5, model.ComputeShift().Estimate, 0.0)
    End Sub

    <DataTestMethod>
    <DataRow(0.0)>
    <DataRow(1.0)>
    <DataRow(Double.NaN)>
    Public Sub InvalidAlphaCannotPublishAnInterval(alpha As Double)
        Dim model = FromRange(6)
        Assert.AreEqual(3.5, model.ComputeShift().Estimate, 0.0)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() model.ComputeShift(alpha))
        Assert.IsFalse(model.HasShiftEstimate)
        Assert.AreEqual(WilcoxonShiftUnavailableReason.NotComputed, model.ShiftUnavailableReason)
    End Sub

    Private Shared Sub AssertCounts(model As WilcoxonTest, twoSided As Long, lower As Long, upper As Long, total As Long)
        Assert.IsNotNull(model.ExactCounts)
        Assert.AreEqual(twoSided, model.ExactCounts.TwoSided)
        Assert.AreEqual(lower, model.ExactCounts.Lower)
        Assert.AreEqual(upper, model.ExactCounts.Upper)
        Assert.AreEqual(total, model.ExactCounts.Total)
    End Sub

    Private Shared Function FromRange(count As Integer) As WilcoxonTest
        Return FromDifferences(Enumerable.Range(1, count).Select(Function(value) CDbl(value)).ToArray())
    End Function

    Private Shared Function FromDifferences(ParamArray values As Double()) As WilcoxonTest
        Dim pairs(values.Length - 1, 1) As Double
        For row As Integer = 0 To values.Length - 1
            pairs(row, 0) = values(row)
        Next
        Return New WilcoxonTest(pairs, "First", "Second")
    End Function

    Private NotInheritable Class RecordingProgress
        Implements IProgressReporter

        Public ReadOnly Values As New List(Of Integer)()
        Private ReadOnly onReport As Action(Of Integer)

        Public Sub New(Optional onReport As Action(Of Integer) = Nothing)
            Me.onReport = onReport
        End Sub

        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            Values.Add(percent)
            onReport?.Invoke(percent)
        End Sub
    End Class
End Class
