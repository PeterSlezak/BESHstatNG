Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class Nb2FitLifecycleTests
    Private Shared Function FullData() As Double(,)
        Dim root As New DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory)
        While root IsNot Nothing
            Dim path As String = IO.Path.Combine(root.FullName, "BESHStat.Core.Tests", "TestData", "glm_nb2_full.csv")
            If File.Exists(path) Then
                Dim lines As String() = File.ReadAllLines(path)
                Dim values(lines.Length - 2, 2) As Double
                For i As Integer = 1 To lines.Length - 1
                    Dim parts As String() = lines(i).Split(","c)
                    For j As Integer = 0 To 2 : values(i - 1, j) = Double.Parse(parts(j + 1), CultureInfo.InvariantCulture) : Next
                Next
                Return values
            End If
            root = root.Parent
        End While
        Throw New FileNotFoundException("Original glm_nb2_full.csv is required.")
    End Function

    Private Shared Function Model(Optional explicitVectors As Boolean = True, Optional alpha As Double = 0.05,
                                  Optional iterations As Integer = 200) As GLM_NB
        Dim data As Double(,) = FullData(), fit As New GLM_NB(New Log()) With {.bReturnCov = True, .bComputeResiduals = True}
        fit.setVarNames({"y", "x1", "x2"})
        If explicitVectors Then
            fit.data(data, Offset:=New Double(data.GetLength(0) - 1) {}, Weights:=Enumerable.Repeat(1.0, data.GetLength(0)).ToArray())
        Else
            fit.data(data)
        End If
        fit.settingInputs(alpha, iterations, 0.000000000001)
        Return fit
    End Function

    Private Shared Sub AssertReference(fit As GLM_NB)
        Assert.IsTrue(fit.Converged)
        Assert.AreEqual("FINITE_POSITIVE_LOCAL_ESTIMATE_AVAILABLE", fit.FitAvailabilityCandidate)
        Assert.AreEqual(1.0483394164531767, fit.NBalpha, 0.00000002)
        Assert.AreEqual(-166.67746014798863, fit.LogLikelihood, 0.00000001)
        Dim beta As Double() = {0.9022339061269381, 0.15236608166737403, -0.028313810414366689}
        Dim se As Double() = {0.135073670303233, 0.128527649767416, 0.18968129787289}
        For j As Integer = 0 To 2
            Assert.AreEqual(beta(j), fit.results.Coeffs_est(j), 0.00000002, "independent beta " & j)
            Assert.AreEqual(se(j), fit.results.Coeffs_SEs(j), 0.00000002, "conditional expected Fisher SE " & j)
        Next
        Assert.AreEqual(1.0, fit.ScaleSECoef, 0.0)
        Assert.AreEqual(77, fit.DFresid)
        Assert.IsTrue(Double.IsNaN(fit.AICc))
        Assert.AreEqual("UNAVAILABLE_NULL_DISPERSION_NOT_REFITTED", fit.GetJointInferenceCandidate().LRStatus)
    End Sub

    Private Shared Sub AssertUnavailable(fit As GLM_NB, status As String)
        Assert.IsFalse(fit.Converged)
        Assert.AreEqual(status, fit.FitAvailabilityCandidate)
        Assert.IsNull(fit.results)
        Assert.IsFalse(fit.HasReportData)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(fit.NBalpha))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(fit.VarCovar))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(fit.PredictedResponses))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(fit.LinPred))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(fit.ObservedResponses))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(fit.ObservationWeights))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(fit.AllResiduals))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(fit.LogLikelihood))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(fit.GetJointInferenceCandidate()))
    End Sub

    Private NotInheritable Class ProfileProgress
        Implements IProgressReporter
        Public ReadOnly Messages As New List(Of String)
        Public Property FirstEvaluation As Action
        Public Property Finalizing As Action
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            Messages.Add(message)
            If message.StartsWith("NB9 bounded profile evaluation 1", StringComparison.Ordinal) AndAlso Messages.Count = 1 Then
                If FirstEvaluation IsNot Nothing Then FirstEvaluation.Invoke()
            End If
            If message.StartsWith("NB9 finite-interior local profile candidate finalizing", StringComparison.Ordinal) Then
                If Finalizing IsNot Nothing Then Finalizing.Invoke()
            End If
        End Sub
    End Class

    ' The independent reference uses R dnbinom/digamma joint score roots, not
    ' this estimator's finite grid/profile implementation. The immutable CSVs
    ' retain their historical values; alpha here is significance, not NBalpha.
    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub DefaultAndExplicitUnitVectorsKeepFitAndConfidenceLevelDistinct(explicitVectors As Boolean)
        Dim fit As GLM_NB = Model(explicitVectors), same As GLM_NB = Model(Not explicitVectors, 0.03)
        fit.Fit(1) : same.Fit(1)
        AssertReference(fit) : AssertReference(same)
        CollectionAssert.AreEqual(fit.results.Coeffs_est, same.results.Coeffs_est)
        CollectionAssert.AreEqual(fit.results.Coeffs_SEs, same.results.Coeffs_SEs)
        CollectionAssert.AreEqual(fit.results.Coeffs_PvaluesZ, same.results.Coeffs_PvaluesZ)
        CollectionAssert.AreEqual(fit.PredictedResponses, same.PredictedResponses)
        Assert.AreEqual(0.05, fit.results.alpha, 0.0) : Assert.AreEqual(0.03, same.results.alpha, 0.0)
        Assert.AreEqual(0.637494377072963, fit.results.Coeffs_CIlowZ(0), 0.0000002)
        Assert.AreEqual(1.16697343518091, fit.results.Coeffs_CIhighZ(0), 0.0000002)
        Assert.AreEqual(0.609111833936862, same.results.Coeffs_CIlowZ(0), 0.0000002)
        Assert.AreEqual(1.19535597831701, same.results.Coeffs_CIhighZ(0), 0.0000002)
        Assert.IsTrue(same.results.Coeffs_CIlowZ(0) < fit.results.Coeffs_CIlowZ(0))
        Dim covariance As Double(,) = fit.VarCovar, predictions As Double() = fit.PredictedResponses
        Dim joint As Nb2InferenceCandidate = fit.GetJointInferenceCandidate()
        Assert.AreEqual(0.0182527539582319, joint.JointCovariance(0, 0), 0.00000002)
        Assert.AreEqual(0.0657859756756247, joint.JointCovariance(3, 3), 0.00000002)
        covariance(0, 0) = -123 : predictions(0) = -123
        Assert.AreEqual(0.0182448964091866, fit.VarCovar(0, 0), 0.00000002)
        Assert.IsTrue(fit.PredictedResponses(0) > 0)
    End Sub

    <DataTestMethod><DataRow("iteration")><DataRow("alpha-zero")><DataRow("alpha-one")>
    <DataRow("alpha-nan")><DataRow("alpha-infinity")><DataRow("epsilon-zero")><DataRow("epsilon-nan")>
    <DataRow("epsilon-infinity")><DataRow("start-size")><DataRow("start-nonfinite")>
    Public Sub InvalidPreAdmissionRequestsPreserveCompletedTerminal(kind As String)
        Dim fit As GLM_NB = Model() : fit.Fit(1) : AssertReference(fit)
        Dim before As Double() = fit.PredictedResponses, likelihood As Double = fit.LogLikelihood
        Dim supplied As Boolean = False
        Select Case kind
            Case "iteration" : fit.settingInputs(0.05, 7, 0.000000000001)
            Case "alpha-zero" : fit.settingInputs(0.0, 200, 0.000000000001)
            Case "alpha-one" : fit.settingInputs(1.0, 200, 0.000000000001)
            Case "alpha-nan" : fit.settingInputs(Double.NaN, 200, 0.000000000001)
            Case "alpha-infinity" : fit.settingInputs(Double.PositiveInfinity, 200, 0.000000000001)
            Case "epsilon-zero" : fit.settingInputs(0.05, 200, 0.0)
            Case "epsilon-nan" : fit.settingInputs(0.05, 200, Double.NaN)
            Case "epsilon-infinity" : fit.settingInputs(0.05, 200, Double.PositiveInfinity)
            Case "start-size" : supplied = True : fit.startParams = {0.0}
            Case "start-nonfinite" : supplied = True : fit.startParams = {0.0, Double.NaN, 0.0}
            Case Else : Assert.Fail(kind)
        End Select
        If supplied Then
            Dim ex As ArgumentException = Assert.ThrowsException(Of ArgumentException)(Sub() fit.Fit(1, True))
            StringAssert.Contains(ex.Message, If(kind = "start-size", "dimension", "finite"))
        Else
            Dim ex As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Sub() fit.Fit(1))
            Assert.AreEqual("NB9 fit controls are outside the explicit candidate domain.", ex.Message)
        End If
        AssertReference(fit)
        Assert.AreEqual(likelihood, fit.LogLikelihood, 0.0)
        CollectionAssert.AreEqual(before, fit.PredictedResponses)
        fit.settingInputs(0.05, 200, 0.000000000001) : fit.Fit(1) : AssertReference(fit)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub AdmittedProfileInterruptionAndCancellationDiscardTerminalThenRetry(cancel As Boolean)
        Dim fit As GLM_NB = Model() : fit.Fit(1)
        Dim progress As New ProfileProgress(), armed As Boolean = False
        progress.FirstEvaluation = Sub() armed = True
        Dim oldCancel As Func(Of Boolean) = CoreServices.Regression.CancellationRequested
        Dim oldInterrupt As Func(Of Boolean) = CoreServices.Regression.InterruptionRequested
        Try
            CoreServices.Regression.CancellationRequested = Function() cancel AndAlso armed
            CoreServices.Regression.InterruptionRequested = Function() Not cancel AndAlso armed
            If cancel Then
                Dim ex As OperationCanceledException = Assert.ThrowsException(Of OperationCanceledException)(Sub() fit.Fit(1, progress:=progress))
                Assert.AreEqual("NB9 profile evaluation cancelled.", ex.Message)
            Else
                Dim ex As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Sub() fit.Fit(1, progress:=progress))
                Assert.AreEqual("NB9 profile interrupted; terminal result unavailable.", ex.Message)
            End If
        Finally
            CoreServices.Regression.CancellationRequested = oldCancel
            CoreServices.Regression.InterruptionRequested = oldInterrupt
        End Try
        Assert.AreEqual(1, progress.Messages.Count)
        Assert.AreEqual("NB9 bounded profile evaluation 1", progress.Messages(0))
        AssertUnavailable(fit, "INTERRUPTED_ACCEPTED_FIT")
        fit.Fit(1) : AssertReference(fit)
    End Sub

    <TestMethod>
    Public Sub FinalizingCallbackFailureNeverPublishesTerminalAndRetrySucceeds()
        Dim fit As GLM_NB = Model() : fit.Fit(1)
        Dim progress As New ProfileProgress With {.Finalizing = Sub() Throw New ApplicationException("deliberate test callback failure")}
        Dim ex As ApplicationException = Assert.ThrowsException(Of ApplicationException)(Sub() fit.Fit(1, progress:=progress))
        Assert.AreEqual("deliberate test callback failure", ex.Message)
        Assert.IsTrue(progress.Messages.Last().StartsWith("NB9 finite-interior local profile candidate finalizing", StringComparison.Ordinal))
        AssertUnavailable(fit, "FINITE_POSITIVE_ESTIMATE_UNAVAILABLE")
        fit.Fit(1) : AssertReference(fit)
    End Sub

    <TestMethod>
    Public Sub ReentrantFitAndRequestMutationAreRejectedWhileCurrentWorkerCompletes()
        Dim fit As GLM_NB = Model(), progress As New ProfileProgress(), observed As Boolean = False
        progress.FirstEvaluation = Sub()
                                       observed = True
                                       Assert.AreEqual("IN_PROGRESS", fit.FitAvailabilityCandidate)
                                       Assert.IsFalse(fit.Converged)
                                       Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(fit.VarCovar))
                                       Dim ex As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Sub() fit.Fit(1))
                                       Assert.AreEqual("NB8 overlapping or reentrant Fit rejected before mutation.", ex.Message)
                                       Assert.ThrowsException(Of InvalidOperationException)(Sub() fit.settingInputs(0.2, 200, 0.0001))
                                       Assert.ThrowsException(Of InvalidOperationException)(Sub() fit.data(FullData()))
                                       Assert.ThrowsException(Of InvalidOperationException)(Sub() fit.setVarNames({"bad"}))
                                   End Sub
        fit.Fit(1, progress:=progress)
        Assert.IsTrue(observed) : AssertReference(fit)
        Assert.AreEqual(0.05, fit.results.alpha, 0.0)
    End Sub

    <DataTestMethod><DataRow(8)><DataRow(9)>
    Public Sub MinimumAdmittedIterationControlsRetainIndependentFit(iterations As Integer)
        Dim fit As GLM_NB = Model(iterations:=iterations)
        fit.Fit(1) : AssertReference(fit)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ValidFiniteStartIterationExhaustionWithholdsTerminalAndRetries(reused As Boolean)
        Dim fit As GLM_NB = Model()
        If reused Then fit.Fit(1) : AssertReference(fit)
        Dim starts As Double() = {50.0, 0.0, 0.0}
        fit.startParams = DirectCast(starts.Clone(), Double())
        fit.settingInputs(0.05, 8, 0.000000000001)
        Dim ex As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Sub() fit.Fit(1, True))
        Assert.AreEqual("NB9 initial conditional mean fit failed; grid incomplete at alpha=0", ex.Message)
        AssertUnavailable(fit, "FINITE_POSITIVE_ESTIMATE_UNAVAILABLE")
        CollectionAssert.AreEqual(starts, fit.startParams, "An admitted failed fit does not rewrite the caller's supplied vector.")
        fit.settingInputs(0.05, 200, 0.000000000001)
        fit.Fit(1, True) : AssertReference(fit)
        CollectionAssert.AreEqual(starts, fit.startParams)
    End Sub

    <DataTestMethod><DataRow("negative-count")><DataRow("fractional-count")><DataRow("count-cap")>
    <DataRow("work-cap")><DataRow("negative-weight")><DataRow("zero-total-weight")>
    <DataRow("nonfinite-weight")><DataRow("nonfinite-offset")><DataRow("weight-size")>
    <DataRow("offset-size")><DataRow("nonfinite-predictor")>
    Public Sub InvalidInputDomainPreservesPriorCompletedFitAndCanRetry(kind As String)
        Dim fit As GLM_NB = Model() : fit.Fit(1)
        Dim before As Double() = fit.PredictedResponses, input As Double(,) = FullData()
        Dim weights As Double() = Enumerable.Repeat(1.0, input.GetLength(0)).ToArray(), offsets(input.GetLength(0) - 1) As Double
        Dim expected As String
        Select Case kind
            Case "negative-count" : input(0, 0) = -1 : expected = "integer counts 0..4096"
            Case "fractional-count" : input(0, 0) = 0.5 : expected = "integer counts 0..4096"
            Case "count-cap" : input(0, 0) = 4097 : expected = "integer counts 0..4096"
            Case "work-cap"
                For i As Integer = 0 To input.GetLength(0) - 1 : input(i, 0) = 1000 : Next
                expected = "total finite-count work cap"
            Case "negative-weight" : weights(0) = -1 : expected = "finite nonnegative weights and finite offsets"
            Case "zero-total-weight" : Array.Clear(weights, 0, weights.Length) : expected = "finite positive total weight"
            Case "nonfinite-weight" : weights(0) = Double.PositiveInfinity : expected = "finite nonnegative weights and finite offsets"
            Case "nonfinite-offset" : offsets(0) = Double.NaN : expected = "finite nonnegative weights and finite offsets"
            Case "weight-size" : weights = {1} : expected = "matched weight and offset arrays"
            Case "offset-size" : offsets = {0} : expected = "matched weight and offset arrays"
            Case "nonfinite-predictor" : input(0, 1) = Double.NaN : expected = "finite input cells"
            Case Else : Throw New ArgumentException(kind)
        End Select
        fit.data(input, Offset:=offsets, Weights:=weights)
        Dim ex As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Sub() fit.Fit(1))
        StringAssert.Contains(ex.Message, expected)
        AssertReference(fit)
        CollectionAssert.AreEqual(before, fit.PredictedResponses)
        input = FullData() : fit.data(input, Offset:=New Double(input.GetLength(0) - 1) {}, Weights:=Enumerable.Repeat(1.0, input.GetLength(0)).ToArray())
        fit.Fit(1) : AssertReference(fit)
    End Sub

    <TestMethod>
    Public Sub PrivateProfileEvaluationBudgetGuardRejectsBeforeNumericalWork()
        ' Deliberately manufactured private-worker counter state, not an ordinary
        ' data failure or public-fit reproduction. Public admitted-failure
        ' invalidation is exercised separately through real callback failures.
        Dim fit As GLM_NB = Model() : fit.Fit(1)
        Dim flags As BindingFlags = BindingFlags.Instance Or BindingFlags.NonPublic
        Dim worker As GLM_NB = DirectCast(GetType(GLM_NB).GetMethod("CreateWorkerCandidate", flags).Invoke(fit, Nothing), GLM_NB)
        GetType(GLM_NB).GetField("pNb9Evaluations", flags).SetValue(worker, 256)
        Dim evaluator As MethodInfo = GetType(GLM_NB).GetMethod("NegativeBinomialEvaluate", flags)
        Dim ex As TargetInvocationException = Assert.ThrowsException(Of TargetInvocationException)(
            Sub() evaluator.Invoke(worker, New Object() {0.0, 1, Nothing, New List(Of Double())(), Nothing}))
        Assert.IsInstanceOfType(ex.InnerException, GetType(InvalidOperationException))
        Assert.AreEqual("NB9 profile evaluation budget exhausted.", ex.InnerException.Message)
        AssertReference(fit)
    End Sub
End Class
