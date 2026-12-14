Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text.Json
Imports BESHStatNG.Core
Imports BESHStatNG.Core.assumptions
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class RosnerResultTests
    <DataTestMethod>
    <DataRow(0.05R)>
    <DataRow(0.1R)>
    Public Sub StrongExtremesKeepOriginalIndicesAndLegacyValues(alpha As Double)
        Dim sample = WithBaseline(50, -40)
        Dim original = DirectCast(sample.Clone(), Double())
        Dim detailed = RosnerDetailed(sample, alpha)
        Assert.AreEqual(30, detailed.SampleSize)
        Assert.AreEqual(alpha, detailed.Alpha)
        Assert.IsTrue(detailed.StatisticAvailable)
        Assert.AreEqual(10, detailed.Steps.Count)
        Assert.AreEqual(2, detailed.RejectedCount)
        CollectionAssert.AreEqual(New Double() {50, -40}, detailed.ToLegacyValues())
        CollectionAssert.AreEqual(detailed.ToLegacyValues(), Rosner(sample, alpha))
        CollectionAssert.AreEqual(original, sample)
        CollectionAssert.AreEqual(Enumerable.Range(1, 10).ToArray(), detailed.Steps.Select(Function(stepValue) stepValue.Iteration).ToArray())
        CollectionAssert.AreEqual(Enumerable.Range(21, 10).Reverse().ToArray(),
                                  detailed.Steps.Select(Function(stepValue) stepValue.RemainingCount).ToArray())
        Assert.AreEqual(0, detailed.Steps(0).ObservationIndex)
        Assert.AreEqual(1, detailed.Steps(1).ObservationIndex)
        Assert.AreEqual(4.122795064847906R, detailed.Steps(0).ObservedStatistic, 1.0E-12R)
        Assert.AreEqual(5.020655030084706R, detailed.Steps(1).ObservedStatistic, 1.0E-12R)
        Assert.IsTrue(detailed.Steps(0).IsSignificant)
        Assert.IsTrue(detailed.Steps(1).IsSignificant)
        Assert.IsFalse(detailed.Steps(2).IsSignificant)
    End Sub

    <TestMethod>
    Public Sub RecordsLaterSignificantMaskedCandidateAndFlagsTheRemovalPrefix()
        Dim sample = WithBaseline(8, -8.1R)
        Dim result = RosnerDetailed(sample, 0.05R)
        Assert.AreEqual(1, result.Steps(0).ObservationIndex)
        Assert.AreEqual(0, result.Steps(1).ObservationIndex)
        Assert.AreEqual(2.8050984353920883R, result.Steps(0).ObservedStatistic, 1.0E-12R)
        Assert.AreEqual(3.1003645812062923R, result.Steps(1).ObservedStatistic, 1.0E-12R)
        Assert.IsFalse(result.Steps(0).IsSignificant)
        Assert.IsTrue(result.Steps(1).IsSignificant)
        Assert.AreEqual(2, result.RejectedCount)
        Assert.IsTrue(result.Steps(0).IsFinalRemoval)
        Assert.IsTrue(result.Steps(1).IsFinalRemoval)
        Assert.IsFalse(result.Steps(2).IsFinalRemoval)
        Assert.IsTrue(result.IsConfirmed(1))
        Assert.IsTrue(result.IsConfirmed(0))
        CollectionAssert.AreEqual(New Double() {-8.1R, 8}, result.ToLegacyValues())
        CollectionAssert.AreEqual(result.ToLegacyValues(), Rosner(sample, 0.05R))
    End Sub

    <TestMethod>
    Public Sub CapturesAcceptedThresholdAndItsUnroundedDecision()
        Dim sample = WithBaseline(7.3R, -8.3R)
        Dim result = RosnerDetailed(sample, 0.05R)
        Assert.AreEqual(2.917200235954208R, result.Steps(1).ObservedStatistic, 1.0E-12R)
        Assert.AreEqual(2.892704711228970R, result.Steps(1).CriticalStatistic, 1.0E-12R)
        Assert.IsTrue(result.Steps(1).IsSignificant)
        Assert.AreEqual(2, result.RejectedCount)
        CollectionAssert.AreEqual(New Double() {-8.3R, 7.3R}, result.ToLegacyValues())
        CollectionAssert.AreEqual(result.ToLegacyValues(), Rosner(sample, 0.05R))
    End Sub

    <TestMethod>
    Public Sub DuplicateCandidatesAndExhaustedVarianceKeepDistinctIdentityFacts()
        Dim sample = {100.0R, 100.0R}.Concat(Enumerable.Repeat(0.0R, 18)).ToArray()
        Dim result = RosnerDetailed(sample)
        Assert.AreEqual(2, result.RejectedCount)
        CollectionAssert.AreEqual(New Double() {100, 100}, result.ToLegacyValues())
        Assert.AreEqual(0, result.Steps(0).ObservationIndex)
        Assert.AreEqual(1, result.Steps(1).ObservationIndex)
        CollectionAssert.AreEqual(New Integer() {0, 1}, result.Steps(0).CandidateIndices.ToArray())
        CollectionAssert.AreEqual(New Integer() {1}, result.Steps(1).CandidateIndices.ToArray())
        Assert.AreEqual(2, result.Steps.Count)
        Assert.AreEqual(RosnerTermination.ExhaustedVariance, result.Termination)
        Assert.IsTrue(result.IsConfirmed(0))
        Assert.IsTrue(result.IsConfirmed(1))
        Assert.IsFalse(result.IsAmbiguous(0))
        Assert.IsFalse(result.IsAmbiguous(1))
        Dim original = DirectCast(result.OriginalValues, IList(Of Double))
        Dim candidates = DirectCast(result.Steps(0).CandidateIndices, IList(Of Integer))
        Assert.ThrowsException(Of NotSupportedException)(Sub() original(0) = -99)
        Assert.ThrowsException(Of NotSupportedException)(Sub() candidates(0) = 99)
        sample(0) = -99
        Assert.AreEqual(100.0R, result.OriginalValues(0))
        Dim returnedValues = result.ToLegacyValues()
        returnedValues(0) = -99
        CollectionAssert.AreEqual(New Double() {100, 100}, result.ToLegacyValues())
    End Sub

    <DataTestMethod>
    <DataRow(14, 0)>
    <DataRow(15, 10)>
    <DataRow(25, 10)>
    Public Sub SizeBoundaryAndConstantSamplesRetainLegacyAvailability(n As Integer, steps As Integer)
        Dim constSample = Enumerable.Repeat(0.0R, n).ToArray()
        Dim constant = RosnerDetailed(constSample)
        Assert.AreEqual(0, constant.Steps.Count)
        Assert.AreEqual(If(n < 15, RosnerTermination.InsufficientSample, RosnerTermination.ExhaustedVariance), constant.Termination)
        Assert.IsFalse(constant.StatisticAvailable)
        Assert.AreEqual(0, constant.RejectedCount)
        Assert.IsNull(constant.ToLegacyValues())
        Assert.IsNull(Rosner(constSample))
        Dim varyingSample = {100.0R}.Concat(Enumerable.Range(0, n - 1).Select(Function(i) CDbl(i))).ToArray()
        Dim varying = RosnerDetailed(varyingSample)
        Assert.AreEqual(steps, varying.Steps.Count)
        Assert.AreEqual(n >= 15, varying.StatisticAvailable)
        If n >= 15 Then
            Assert.AreEqual(0, varying.Steps(0).ObservationIndex)
            CollectionAssert.AreEqual(New Double() {100}, varying.ToLegacyValues())
        Else
            Assert.IsNull(varying.ToLegacyValues())
        End If
    End Sub

    <DataTestMethod>
    <DataRow("strong")>
    <DataRow("strong-larger-alpha")>
    <DataRow("masking")>
    <DataRow("threshold")>
    <DataRow("nist-fixed-ten")>
    <DataRow("two-tied-final")>
    <DataRow("opposite-tied-final")>
    <DataRow("tie-straddles-cap")>
    <DataRow("distinct-cap")>
    <DataRow("constant-zero")>
    <DataRow("constant-nonzero")>
    <DataRow("small-spread")>
    <DataRow("large-offset")>
    <DataRow("large-opposite-sign")>
    <DataRow("no-rejection")>
    <DataRow("seeded-n14")>
    <DataRow("seeded-n15")>
    <DataRow("seeded-n24")>
    <DataRow("seeded-n25")>
    <DataRow("seeded-n30")>
    <DataRow("seeded-n67")>
    Public Sub GeneralizedEsdMatchesIndependentStepReference(name As String)
        Dim referencePath = Path.Combine(AppContext.BaseDirectory, "TestData", "Rosner", "generalized-esd.json")
        Using document = JsonDocument.Parse(File.ReadAllBytes(referencePath))
            Dim fixture = document.RootElement.GetProperty(name)
            Dim sample = fixture.GetProperty("input").EnumerateArray().Select(Function(value) value.GetDouble()).ToArray()
            Dim alpha = fixture.GetProperty("alpha").GetDouble()
            Dim originalBits = fixture.GetProperty("inputBits").EnumerateArray().Select(Function(value) value.GetString()).ToArray()
            Dim result = RosnerDetailed(sample, alpha)
            Dim referenceSteps = fixture.GetProperty("steps").EnumerateArray().ToArray()
            Dim expectedK = fixture.GetProperty("k").GetInt32()
            Assert.AreEqual(expectedK, result.RejectedCount, name)
            Assert.AreEqual(fixture.GetProperty("termination").GetString(), result.Termination.ToString(), name)
            Assert.AreEqual(referenceSteps.Length, result.Steps.Count, name)
            Assert.AreEqual(referenceSteps.Length > 0, result.StatisticAvailable, name)
            Assert.AreEqual(sample.Length >= 15 AndAlso sample.Length < 25, result.SmallSampleWarning, name)
            CollectionAssert.AreEqual(originalBits, sample.Select(AddressOf WitnessBits).ToArray())
            CollectionAssert.AreEqual(originalBits, result.OriginalValues.Select(AddressOf WitnessBits).ToArray())

            For index = 0 To referenceSteps.Length - 1
                Dim expected = referenceSteps(index)
                Dim actual = result.Steps(index)
                Dim stepName = $"{name}, step {index + 1}"
                Assert.AreEqual(expected.GetProperty("step").GetInt32(), actual.Iteration, stepName)
                Assert.AreEqual(expected.GetProperty("remaining").GetInt32(), actual.RemainingCount, stepName)
                Assert.AreEqual(expected.GetProperty("selected").GetInt32(), actual.ObservationIndex, stepName)
                CollectionAssert.AreEqual(expected.GetProperty("candidates").EnumerateArray().Select(Function(value) value.GetInt32()).ToArray(),
                                          actual.CandidateIndices.ToArray(), stepName)
                Assert.AreEqual(WitnessBits(expected.GetProperty("value").GetDouble()), WitnessBits(actual.Value), stepName)
                AssertMoment(expected, "mean", actual.Mean, stepName)
                AssertMoment(expected, "sd", actual.SampleStandardDeviation, stepName)
                AssertMoment(expected, "r", actual.ObservedStatistic, stepName)
                AssertMoment(expected, "critical", actual.CriticalStatistic, stepName)
                Assert.AreEqual(expected.GetProperty("significant").GetBoolean(), actual.IsSignificant, stepName)
                Assert.AreEqual(expected.GetProperty("finalRemoval").GetBoolean(), actual.IsFinalRemoval, stepName)
            Next
            Dim expectedValues = fixture.GetProperty("returnedValues").EnumerateArray().Select(Function(value) value.GetDouble()).ToArray()
            If expectedK = 0 Then
                Assert.IsNull(result.ToLegacyValues(), name)
                Assert.IsNull(Rosner(sample, alpha), name)
            Else
                CollectionAssert.AreEqual(expectedValues, result.ToLegacyValues(), name)
                CollectionAssert.AreEqual(expectedValues, Rosner(sample, alpha), name)
            End If
        End Using
    End Sub

    <DataTestMethod>
    <DataRow("opposite-extremes", 2, 2)>
    <DataRow("equal-extremes-at-cap", 10, 11)>
    Public Sub TiedFinalRowsAreAmbiguousWhenMembershipIsUnresolved(kind As String, k As Integer, ambiguousCount As Integer)
        Dim values = If(kind = "opposite-extremes",
                        {100.0R, -100.0R}.Concat(Enumerable.Repeat(0.0R, 18)).ToArray(),
                        Enumerable.Repeat(100.0R, 11).Concat(Enumerable.Range(0, 196).Select(Function(i) CDbl(i Mod 7 - 3))).ToArray())
        Dim result = RosnerDetailed(values)
        Assert.AreEqual(k, result.RejectedCount)
        Assert.IsTrue(result.StatisticAvailable)
        CollectionAssert.AreEqual(Enumerable.Range(0, ambiguousCount).ToArray(),
                                  Enumerable.Range(0, values.Length).Where(AddressOf result.IsAmbiguous).ToArray())
        Assert.IsFalse(Enumerable.Range(0, values.Length).Any(AddressOf result.IsConfirmed))

        Dim permuted = values.Reverse().ToArray()
        Dim reversed = RosnerDetailed(permuted)
        Assert.AreEqual(k, reversed.RejectedCount)
        CollectionAssert.AreEqual(Enumerable.Range(values.Length - ambiguousCount, ambiguousCount).ToArray(),
                                  Enumerable.Range(0, values.Length).Where(AddressOf reversed.IsAmbiguous).ToArray())
    End Sub

    <TestMethod>
    Public Sub CriticalComparisonIsStrictAtAdjacentBinary64Values()
        Const critical As Double = 2.892704711228970R
        Dim below As New RosnerRemovalStep(2, 29, {7}, 12, 0, 1, Math.BitDecrement(critical), critical)
        Dim equal As New RosnerRemovalStep(2, 29, {7}, 12, 0, 1, critical, critical)
        Dim above As New RosnerRemovalStep(2, 29, {7}, 12, 0, 1, Math.BitIncrement(critical), critical)
        Assert.IsFalse(below.IsSignificant)
        Assert.IsFalse(equal.IsSignificant)
        Assert.IsTrue(above.IsSignificant)
    End Sub

    <TestMethod>
    Public Sub InvalidInputsAndUnrepresentableStatisticsAreUnavailable()
        Dim sample = WithBaseline(50, -40)
        For Each alpha In {Double.NaN, Double.NegativeInfinity, -0.05R, 0.0R, 1.0R, Double.PositiveInfinity}
            AssertUnavailable(RosnerDetailed(sample, alpha), RosnerTermination.InvalidAlpha)
            Assert.IsNull(Rosner(sample, alpha))
        Next
        For Each value In {Double.NaN, Double.NegativeInfinity, Double.PositiveInfinity}
            AssertUnavailable(RosnerDetailed(WithBaseline(value, -40)), RosnerTermination.NonfiniteSample)
        Next
        Dim subnormal = Enumerable.Repeat(0.0R, 30).ToArray()
        subnormal(0) = Double.Epsilon
        AssertUnavailable(RosnerDetailed(subnormal), RosnerTermination.NumericalFailure)
        AssertUnavailable(RosnerDetailed(sample, Double.Epsilon), RosnerTermination.NumericalFailure)
        Dim overflowSample = Enumerable.Repeat(Double.MaxValue, 15).Concat(Enumerable.Repeat(-Double.MaxValue, 15)).ToArray()
        AssertUnavailable(RosnerDetailed(overflowSample), RosnerTermination.NumericalFailure)
        Assert.IsTrue(RosnerDetailed(sample, 0.001R).StatisticAvailable)
        Assert.IsTrue(RosnerDetailed(sample, 0.999R).StatisticAvailable)
        Assert.IsTrue(RosnerDetailed(sample, Math.BitDecrement(1.0R)).StatisticAvailable)
    End Sub

    Private Shared Sub AssertUnavailable(result As RosnerResult, reason As RosnerTermination)
        Assert.IsFalse(result.StatisticAvailable)
        Assert.AreEqual(reason, result.Termination)
        Assert.AreEqual(0, result.RejectedCount)
        Assert.AreEqual(0, result.Steps.Count)
        Assert.IsNull(result.ToLegacyValues())
    End Sub

    Private Shared Function WitnessBits(value As Double) As String
        Return BitConverter.DoubleToInt64Bits(value).ToString("x16", CultureInfo.InvariantCulture)
    End Function

    Private Shared Sub AssertMoment(reference As JsonElement, field As String, actual As Double, context As String)
        Dim expected = reference.GetProperty(field).GetDouble()
        ' The reference uses Python sample moments and SciPy's independent Student t quantile.
        Dim tolerance = Math.Max(Double.Epsilon, Math.Abs(expected) * 2.0E-13R)
        Assert.AreEqual(expected, actual, tolerance, context & " " & field)
    End Sub


    Private Shared Function WithBaseline(first As Double, second As Double) As Double()
        Return {first, second}.Concat(Enumerable.Range(0, 28).Select(Function(i) CDbl(i Mod 7 - 3))).ToArray()
    End Function
End Class
