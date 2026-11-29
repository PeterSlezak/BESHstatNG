Option Strict On
Imports System
Imports System.Linq
Imports System.Threading
Imports System.Reflection
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FittedNormalKs63Tests
    Private Shared ReadOnly Five As Double() = {-0.3, -0.2, -0.1, 0, 4}
    Private Shared ReadOnly Twenty As Double() = {-2.4, -1.4, -1.1, -0.9, -0.8, -0.7, -0.5, -0.4, -0.2, -0.1, 0, 0.1, 0.2, 0.4, 0.5, 0.7, 0.8, 1.2, 1.7, 2.5}
    <TestMethod>
    Public Sub VersionedRngMatchesIndependentRUintAndNormalKnownVectors()
        Dim expected As UInteger() = {2205979300UI, 875256880UI, 2852327206UI, 3071471733UI, 3399007131UI, 1620908206UI, 2996802602UI, 1128558791UI, 1724005193UI, 348813340UI, 586377976UI, 3123046638UI}
        Dim normals As Double() = {0.330497710132118, 1.10603619765011, -0.196633998635919, -0.883149196346848, -0.490924706964015, 0.476354989874391, -0.0679632530282102, 0.845681403315834, 1.17901440767066, 0.659933738365273, -0.285640572036469, -1.97506423136991}
        Dim integers As New KsNormalGenerator63(FittedNormalKs63Options.DefaultSeed), generated As New KsNormalGenerator63(FittedNormalKs63Options.DefaultSeed)
        For i = 0 To expected.Length - 1
            Assert.AreEqual(expected(i), integers.NextUInt32())
            Assert.AreEqual(normals(i), generated.NextStandardNormal(), 3.0E-14)
        Next
        Assert.AreEqual("KS63-Xorshift32-13-17-5-BoxMuller-1", New FittedNormalKs63Options().Version)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub()
            Dim unused As New KsNormalGenerator63(0UI)
        End Sub)
    End Sub
    <DataTestMethod> <DataRow(5)> <DataRow(20)>
    Public Sub SameDrawRefittedMonteCarloMatchesIndependentExecutedRCounts(n As Integer)
        Dim values = If(n = 5, Five, Twenty)
        Dim result = FittedNormalKs63.Compute(values, New FittedNormalKs63Options(1999))
        Assert.IsTrue(result.StatisticAvailable, result.Diagnostic)
        Assert.IsTrue(result.CalibrationAvailable, result.Diagnostic)
        Assert.AreEqual(If(n = 5, 0.68, -0.02), result.Mean.Value, 2E-13)
        Assert.AreEqual(If(n = 5, 1.85930094390338, 1.11194471653566), result.StandardDeviation.Value, 2E-13)
        Assert.AreEqual(If(n = 5, 0.442716292712018, 0.0804253620189072), result.Statistic.D, 2E-13)
        Assert.AreEqual(If(n = 5, 1, 1967), result.Exceedances.Value)
        Assert.AreEqual(If(n = 5, 0.001, 0.984), result.PValue.Value)
        Assert.AreEqual(result.PValue.Value <= 0.05, result.Reject.Value)
        Assert.IsFalse(result.Statistic.CalibrationAvailable, "Fitted statistic must never carry an ordinary known-parameter KS p-value.")
        Assert.IsFalse(result.Statistic.PValue.HasValue)
        Assert.AreEqual(1999, result.B)
        Assert.AreEqual(0.0005, result.Resolution)
        Assert.IsTrue(result.UncertaintyLower.Value >= 0 AndAlso result.UncertaintyUpper.Value <= 1)
        StringAssert.Contains(result.UncertaintyMethod, "Wilson")
        For i = 0 To result.Statistic.N - 1
            Assert.AreEqual(result.Statistic.CdfValues(i), result.Fit.Evaluate(result.Statistic.SortedValues(i)), 2E-13)
        Next
    End Sub
    <TestMethod>
    Public Sub InclusiveExceedanceAndPlusOneEndpointsAreFiniteAndNeverZero()
        Dim summarize = GetType(FittedNormalKs63).GetMethod("Summarize", BindingFlags.Static Or BindingFlags.NonPublic)
        Dim distances As Double() = {0.1, 0.2, 0.2, 0.4}
        For Each threshold In New Double() {0, 0.2, 1}
            Dim summary = summarize.Invoke(Nothing, {DirectCast(threshold, Object), distances})
            Dim b = CInt(summary.GetType().GetField("Exceedances", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(summary))
            Dim p = CDbl(summary.GetType().GetField("PValue", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(summary))
            Dim lower = CDbl(summary.GetType().GetField("Lower", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(summary))
            Dim upper = CDbl(summary.GetType().GetField("Upper", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(summary))
            Assert.AreEqual(If(threshold = 0, 4, If(threshold = 0.2, 3, 0)), b)
            Assert.AreEqual((b + 1.0) / 5.0, p)
            Assert.IsTrue(p > 0 AndAlso p <= 1 AndAlso lower >= 0 AndAlso upper <= 1 AndAlso lower <= upper)
        Next
    End Sub
    <TestMethod>
    Public Sub PerRequestReuseKeyAndTotalBudgetDoNotDowngradePreset()
        Dim options As New FittedNormalKs63Options(1999), session As New FittedNormalKs63Session(10000)
        Dim first = FittedNormalKs63.Compute(Five, options, session:=session)
        Dim second = FittedNormalKs63.Compute(Twenty.Take(5).ToArray(), options, session:=session)
        Assert.IsTrue(first.CalibrationAvailable AndAlso second.CalibrationAvailable)
        Assert.AreEqual(9995L, session.GeneratedObservationCount)
        Assert.AreEqual(1, session.CachedCalibrationCount)
        For Each changed In {New FittedNormalKs63Options(9999), New FittedNormalKs63Options(1999, FittedNormalKs63Options.DefaultSeed + 1UI)}
            Dim unavailable = FittedNormalKs63.Compute(Five, changed, session:=session)
            Assert.IsTrue(unavailable.StatisticAvailable)
            Assert.IsFalse(unavailable.CalibrationAvailable OrElse unavailable.DecisionAvailable)
            Assert.IsFalse(unavailable.PValue.HasValue OrElse unavailable.Reject.HasValue)
            Assert.AreEqual(changed.B, unavailable.B)
            StringAssert.Contains(unavailable.Diagnostic, "budget")
        Next
        Dim distinctN = FittedNormalKs63.Compute(Twenty.Take(6).ToArray(), options, session:=session)
        Assert.IsFalse(distinctN.CalibrationAvailable)
        Assert.AreEqual(9995L, session.GeneratedObservationCount)
        Assert.AreEqual(1, session.CachedCalibrationCount)
        Dim separate = FittedNormalKs63.Compute(Five, options)
        Assert.AreEqual(first.Exceedances, separate.Exceedances)
        Assert.AreEqual(first.PValue, separate.PValue)
    End Sub
    <TestMethod>
    Public Sub ObservedSnapshotPermutationTranslationScaleAndStoredFitAreStable()
        Dim values As Double() = {-3, -2, -1, 0, 1, 2, 4}
        Dim options As New FittedNormalKs63Options(1999), session As New FittedNormalKs63Session()
        Dim result = FittedNormalKs63.Compute(values, options, session:=session)
        For Each other In {values.Reverse().ToArray(), values.Select(Function(x) x * 8 + Math.Pow(2, 40)).ToArray(), values.Select(Function(x) Math.Pow(2, 500) + x * Math.Pow(2, 450)).ToArray()}
            Dim actual = FittedNormalKs63.Compute(other, options, session:=session)
            Assert.AreEqual(result.Statistic.DPlus, actual.Statistic.DPlus, 2E-13)
            Assert.AreEqual(result.Statistic.DMinus, actual.Statistic.DMinus, 2E-13)
            Assert.AreEqual(result.PValue, actual.PValue)
        Next
        Dim old = result.Statistic.D
        values(0) = 123456
        Assert.AreEqual(old, result.Statistic.D)
        Assert.AreEqual(1, session.CachedCalibrationCount)
        Assert.AreEqual(13993L, session.GeneratedObservationCount)
        Dim fit = result.Fit
        Assert.AreSame(fit, result.Fit)
    End Sub
    <TestMethod>
    Public Sub InvalidConstantInsufficientTieAndWorkLimitRemainDistinct()
        Dim options As New FittedNormalKs63Options(1999)
        For Each values In {Nothing, New Double() {}, New Double() {1, 2, 3, 4}, New Double() {7, 7, 7, 7, 7}, New Double() {1, 2, 3, 4, Double.NaN}, New Double() {-Double.MaxValue, -Double.MaxValue, Double.MaxValue, Double.MaxValue, Double.MaxValue}}
            Dim result = FittedNormalKs63.Compute(values, options)
            Assert.IsFalse(result.StatisticAvailable OrElse result.CalibrationAvailable OrElse result.DecisionAvailable)
            Assert.IsFalse(result.PValue.HasValue)
            Assert.IsFalse(String.IsNullOrEmpty(result.Diagnostic))
        Next
        Dim tied = FittedNormalKs63.Compute(New Double() {1, 1, 2, 3, 4}, options)
        Assert.IsTrue(tied.StatisticAvailable AndAlso tied.Statistic.HasTies)
        Assert.IsFalse(tied.CalibrationAvailable OrElse tied.PValue.HasValue OrElse tied.Reject.HasValue)
        Dim noWork = FittedNormalKs63.Compute(Five, options, session:=New FittedNormalKs63Session(0))
        Assert.IsTrue(noWork.StatisticAvailable)
        Assert.IsFalse(noWork.CalibrationAvailable)
        For Each alpha In New Double() {0, 1, Double.NaN, Double.PositiveInfinity}
            Assert.IsFalse(FittedNormalKs63.Compute(Five, options, alpha).DecisionAvailable)
        Next
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub()
            Dim unused As New FittedNormalKs63Options(19)
        End Sub)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub()
            Dim unused As New FittedNormalKs63Options(1999, 0UI)
        End Sub)
    End Sub
    Private NotInheritable Class CancelOnce
        Implements IProgressReporter
        Friend Source As CancellationTokenSource
        Private _done As Boolean
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            If Not _done Then
                _done = True
                Source.Cancel()
            End If
        End Sub
    End Class
    <TestMethod>
    Public Sub CancellationNeverReturnsOrCachesPartialCalibration()
        Using source As New CancellationTokenSource()
            Dim progress As New CancelOnce With {.Source = source}
            Dim session As New FittedNormalKs63Session(progress:=progress), options As New FittedNormalKs63Options(1999)
            Assert.ThrowsException(Of OperationCanceledException)(Sub() FittedNormalKs63.Compute(Five, options, session:=session, cancellation:=CancelToken()))
            Assert.AreEqual(0L, session.GeneratedObservationCount)
            Assert.ThrowsException(Of OperationCanceledException)(Sub() FittedNormalKs63.Compute(Five, options, session:=session, cancellation:=source.Token))
            Assert.AreEqual(160L, session.GeneratedObservationCount)
            Assert.AreEqual(0, session.CachedCalibrationCount)
            Dim actual = FittedNormalKs63.Compute(Five, options, session:=session)
            Assert.IsTrue(actual.CalibrationAvailable)
            Assert.AreEqual(1, actual.Exceedances.Value)
            Assert.AreEqual(10155L, session.GeneratedObservationCount)
            Assert.AreEqual(1, session.CachedCalibrationCount)
        End Using
    End Sub
    Private Shared Function CancelToken() As CancellationToken
        Return New CancellationToken(True)
    End Function
    <TestMethod>
    Public Sub StoredPDecisionUsesEqualityAndReportsNearThresholdUncertainty()
        Dim result = FittedNormalKs63.Compute(Five, New FittedNormalKs63Options(1999), 0.001)
        Assert.IsTrue(result.Reject.Value)
        Assert.AreEqual(0.001, result.PValue.Value)
        Assert.IsTrue(result.NearAlpha)
        StringAssert.Contains(result.Diagnostic, "uncertainty straddles")
        Dim below = FittedNormalKs63.Compute(Five, New FittedNormalKs63Options(1999), 0.0009999999999999998)
        Assert.IsFalse(below.Reject.Value)
    End Sub
End Class
