Option Strict On
Imports System
Imports System.Linq
Imports System.Threading
Imports System.Reflection
Imports BESHStatNG, BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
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
    Public Sub InvalidConstantInsufficientAndWorkLimitRemainDistinctFromApproximateTies()
        Dim options As New FittedNormalKs63Options(1999)
        For Each values In {Nothing, New Double() {}, New Double() {1, 2, 3, 4}, New Double() {7, 7, 7, 7, 7}, New Double() {1, 2, 3, 4, Double.NaN}, New Double() {-Double.MaxValue, -Double.MaxValue, Double.MaxValue, Double.MaxValue, Double.MaxValue}}
            Dim result = FittedNormalKs63.Compute(values, options)
            Assert.IsFalse(result.StatisticAvailable OrElse result.CalibrationAvailable OrElse result.DecisionAvailable)
            Assert.IsFalse(result.PValue.HasValue)
            Assert.IsFalse(String.IsNullOrEmpty(result.Diagnostic))
        Next
        Dim tied = FittedNormalKs63.Compute(New Double() {1, 1, 2, 3, 4}, options)
        Assert.IsTrue(tied.StatisticAvailable AndAlso tied.Statistic.HasTies)
        Assert.IsTrue(tied.CalibrationAvailable AndAlso tied.PValue.HasValue AndAlso tied.Reject.HasValue)
        Assert.AreEqual(1194,tied.Exceedances.Value) : Assert.AreEqual(0.5975,tied.PValue.Value)
        StringAssert.Contains(tied.CalibrationMethod,"Approximate")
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
    <TestMethod>
    Public Sub SyntheticRounded36DefaultPresetMatchesIndependentAllReplicateReference()
        Dim x As Double()={.05,.05,.08,.08,.10,.10,.11,.12,.12,.13,.13,.14,.14,.15,.15,.16,.16,.17,.18,.18,.19,.19,.20,.20,.21,.22,.23,.24,.25,.27,.29,.31,.35,.39,.44,.50}
        Dim result=FittedNormalKs63.Compute(x,alpha:=0.0558)
        Assert.IsTrue(result.Statistic.HasTies AndAlso result.CalibrationAvailable)
        Assert.AreEqual(9999,result.B) : Assert.AreEqual(2731263UI,result.Seed)
        Assert.AreEqual(557,result.Exceedances.Value) : Assert.AreEqual(0.0558,result.PValue.Value)
        Assert.AreEqual(0.1938888888888889,result.Mean.Value,2E-13)
        Assert.AreEqual(0.10382066344774608,result.StandardDeviation.Value,2E-13)
        Assert.AreEqual(0.14319760551916916,result.Statistic.D,2E-13)
        Assert.AreEqual(0.05137837522248087,result.UncertaintyLower.Value,2E-13)
        Assert.AreEqual(0.06037401667761873,result.UncertaintyUpper.Value,2E-13)
        Assert.IsTrue(result.Reject.Value AndAlso result.NearAlpha)
        StringAssert.Contains(result.Diagnostic,"uncertainty straddles")
        StringAssert.Contains(result.Diagnostic,"unrounded continuous reference")
        StringAssert.Contains(result.Diagnostic,"not the potentially larger model error")
        Assert.IsFalse(result.Statistic.PValue.HasValue)
    End Sub
    <DataTestMethod> <DataRow(True)> <DataRow(False)>
    Public Sub TiedAndUntiedShareCompletedCacheButEachComparesOwnD(tiedFirst As Boolean)
        Dim tied As Double()={1,1,2,3,4},options As New FittedNormalKs63Options(1999),session As New FittedNormalKs63Session(9995)
        Dim a=FittedNormalKs63.Compute(If(tiedFirst,tied,Five),options,session:=session)
        Dim b=FittedNormalKs63.Compute(If(tiedFirst,Five,tied),options,session:=session)
        Assert.AreEqual(9995L,session.GeneratedObservationCount) : Assert.AreEqual(1,session.CachedCalibrationCount)
        Assert.AreEqual(If(tiedFirst,1194,1),a.Exceedances.Value)
        Assert.AreEqual(If(tiedFirst,1,1194),b.Exceedances.Value)
        Dim exhausted=FittedNormalKs63.Compute({1.0,1,2,3,4,5},options,session:=session)
        Assert.IsFalse(exhausted.CalibrationAvailable OrElse exhausted.PValue.HasValue)
        StringAssert.Contains(exhausted.Diagnostic,"budget") : StringAssert.Contains(exhausted.Diagnostic,"ties")
        Assert.AreEqual("Unavailable refitted-normal Monte Carlo (ties)",exhausted.CalibrationMethod)
    End Sub
    <TestMethod>
    Public Sub NewlyEligibleTiesConsumeBudgetInOriginalGroupOrderAndConstantsDoNot()
        Dim options As New FittedNormalKs63Options(1999),session As New FittedNormalKs63Session(11994)
        Dim constant=FittedNormalKs63.Compute({1.0,1,1,1,1},options,session:=session)
        Assert.IsFalse(constant.StatisticAvailable) : Assert.AreEqual(0L,session.GeneratedObservationCount)
        Assert.IsTrue(FittedNormalKs63.Compute({1.0,1,2,3,4},options,session:=session).CalibrationAvailable)
        Dim later=FittedNormalKs63.Compute({1.0,2,3,4,5,6},options,session:=session)
        Assert.IsFalse(later.CalibrationAvailable) : StringAssert.Contains(later.Diagnostic,"budget")
        Dim untiedOnly=FittedNormalKs63.Compute({1.0,2,3,4,5,6},options,session:=New FittedNormalKs63Session(11994))
        Assert.IsTrue(untiedOnly.CalibrationAvailable)
        Using source As New CancellationTokenSource()
            Dim progress As New CancelOnce With {.Source=source},cancelled As New FittedNormalKs63Session(progress:=progress)
            Assert.ThrowsException(Of OperationCanceledException)(Sub() FittedNormalKs63.Compute({1.0,1,2,3,4},options,session:=cancelled,cancellation:=source.Token))
            Assert.AreEqual(0,cancelled.CachedCalibrationCount)
            Dim retry=FittedNormalKs63.Compute({1.0,1,2,3,4},options,session:=cancelled)
            Assert.AreEqual(1194,retry.Exceedances.Value) : Assert.AreEqual(1,cancelled.CachedCalibrationCount)
        End Using
    End Sub
    Private NotInheritable Class FailProgress
        Implements IProgressReporter
        Public Sub Report(percent As Integer,Optional message As String=Nothing) Implements IProgressReporter.Report
            Throw New InvalidOperationException("synthetic progress fault")
        End Sub
    End Class
    <TestMethod>
    Public Sub TiedFailedRunCannotPublishOrCachePartialCalibration()
        Dim session As New FittedNormalKs63Session(progress:=New FailProgress())
        Assert.ThrowsException(Of InvalidOperationException)(Sub() FittedNormalKs63.Compute({1.0,1,2,3,4},New FittedNormalKs63Options(1999),session:=session))
        Assert.AreEqual(0,session.CachedCalibrationCount) : Assert.AreEqual(160L,session.GeneratedObservationCount)
    End Sub
End Class
