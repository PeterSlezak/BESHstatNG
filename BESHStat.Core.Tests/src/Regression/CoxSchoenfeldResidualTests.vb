Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.survival
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class CoxSchoenfeldResidualTests
    ' Independent scalar risk-set score/information and survival::coxph 3.8.3.
    ' Scaled residuals here are centered: events * naive covariance * raw residual.
    ' R's type="scaledsch" additionally includes beta, which this API does not.
    Private Const FitTolerance As Double = 0.0000001R
    Private Const ResidualTolerance As Double = 0.00000001R

    Private Shared Function Records(swapped As Boolean, Optional untied As Boolean = False) As List(Of SurvivalRecord)
        Dim result As New List(Of SurvivalRecord) From {
            New SurvivalRecord With {.Index = 101, .Time = 1, .Censorship = 1, .Covariates = {0.0R}, .Stratum = "s", .strStratum = "s"},
            New SurvivalRecord With {.Index = 104, .Time = If(untied, 1.125R, 1.0R), .Censorship = 1, .Covariates = {2.0R}, .Stratum = "s", .strStratum = "s"},
            New SurvivalRecord With {.Index = 107, .Time = 2, .Censorship = 1, .Covariates = {-1.0R}, .Stratum = "s", .strStratum = "s"},
            New SurvivalRecord With {.Index = 110, .Time = 3, .Censorship = 1, .Covariates = {1.0R}, .Stratum = "s", .strStratum = "s"}}
        If swapped Then
            Dim first = result(0)
            result(0) = result(1)
            result(1) = first
        End If
        Return result
    End Function

    Private Shared Function Model(rows As List(Of SurvivalRecord), robust As Boolean) As CoxPH
        Return New CoxPH(rows, {"x"}, 100, 0.000000000001R) With {
            .bRobustVariance = robust, .bReturnCov = True, .bComputeAllResiduals = True}
    End Function

    <DataTestMethod>
    <DataRow("Breslow", False)>
    <DataRow("Breslow", True)>
    <DataRow("Efron", False)>
    <DataRow("Efron", True)>
    Public Sub TiedResidualsAndInferenceMatchIndependentRiskSets(ties As String, robust As Boolean)
        Dim saved = CultureInfo.CurrentCulture
        Try
            For Each culture In {"", "sk-SK"}
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                For Each swapped In {False, True}
                    Dim efron = ties = "Efron", method = If(efron, TieMethod.Efron, TieMethod.Breslow)
                    Dim model = CoxSchoenfeldResidualTests.Model(Records(swapped), robust), fitted = model.Fit(method)
                    Assert.IsTrue(fitted.Converged)
                    Assert.AreEqual(If(efron, 0.048008318184522593R, 0.0R), fitted.Coefficients(0), FitTolerance)
                    Assert.AreEqual(If(efron, -3.1740538249832078R, -3.4657359027997265R), fitted.LogLikelihood, FitTolerance)
                    Assert.AreEqual(If(efron, 0.2882971823618985R, 0.2857142857142857R), fitted.VarCov(0, 0), FitTolerance)
                    If robust Then Assert.AreEqual(If(efron, 0.12706970216749691R, 0.1020408163265306R), fitted.VarCovRobust(0, 0), FitTolerance)
                    Dim expected = If(efron,
                        New Double() {-0.4760142655061389R, 1.523985734493861R, -1.0479714689877222R, 0.0R},
                        New Double() {-0.5R, 1.5R, -1.0R, 0.0R})
                    Dim expectedScaled = If(efron,
                        New Double() {-0.54893428603795402R, 1.7574431728572339R, -1.2085088868192799R, 0.0R},
                        New Double() {-0.5714285714285714R, 1.7142857142857142R, -1.1428571428571428R, 0.0R})
                    Dim raw = model.Residuals(ResidualType.Schoenfeld), scaled = model.Residuals(ResidualType.SchoenfeldScaled)
                    CollectionAssert.AreEquivalent(New Integer() {101, 104, 107, 110}, raw.Keys.ToArray())
                    CollectionAssert.AreEquivalent(raw.Keys.ToArray(), scaled.Keys.ToArray())
                    For i = 0 To 3
                        Dim id = 101 + 3 * i
                        Assert.AreEqual(expected(i), raw(id)(0), ResidualTolerance, ties & " raw source " & id.ToString(CultureInfo.InvariantCulture))
                        Assert.AreEqual(expectedScaled(i), scaled(id)(0), ResidualTolerance, ties & " centered scaled source " & id.ToString(CultureInfo.InvariantCulture))
                    Next
                    Assert.AreEqual(0.0R, raw.Values.Sum(Function(v) v(0)), FitTolerance, "Residual sum equals the converged partial-likelihood score.")
                Next
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub TiedEventPermutationPreservesEachSubjectResidual(robust As Boolean)
        Dim first = Model(Records(False), robust), second = Model(Records(True), robust)
        Dim a = first.Fit(TieMethod.Efron), b = second.Fit(TieMethod.Efron)
        Assert.AreEqual(a.LogLikelihood, b.LogLikelihood, FitTolerance)
        Assert.AreEqual(a.Coefficients(0), b.Coefficients(0), FitTolerance)
        Assert.AreEqual(a.VarCov(0, 0), b.VarCov(0, 0), FitTolerance)
        For Each kind In {ResidualType.Schoenfeld, ResidualType.SchoenfeldScaled}
            Dim x = first.Residuals(kind), y = second.Residuals(kind)
            For Each id In x.Keys
                Assert.AreEqual(x(id)(0), y(id)(0), ResidualTolerance, kind.ToString() & " source " & id.ToString(CultureInfo.InvariantCulture))
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub DistinctEventTimesKeepBreslowAndEfronResidualsEquivalent()
        Dim first = Model(Records(False, True), True), second = Model(Records(False, True), True)
        Dim a = first.Fit(TieMethod.Breslow), b = second.Fit(TieMethod.Efron)
        Assert.IsTrue(a.Converged AndAlso b.Converged)
        Assert.AreEqual(a.Coefficients(0), b.Coefficients(0), FitTolerance)
        For Each kind In {ResidualType.Schoenfeld, ResidualType.SchoenfeldScaled, ResidualType.Score}
            Dim x = first.Residuals(kind), y = second.Residuals(kind)
            For Each id In x.Keys
                Assert.AreEqual(x(id)(0), y(id)(0), ResidualTolerance)
            Next
        Next
    End Sub

    Private Shared Sub AssertResidualTablesEqual(expected As List(Of Object(,)), actual As List(Of Object(,)))
        Assert.AreEqual(expected.Count, actual.Count, "Only this fit's requested diagnostic blocks may be retained.")
        For i = 0 To expected.Count - 1
            Assert.AreEqual(expected(i).GetLength(0), actual(i).GetLength(0))
            Assert.AreEqual(expected(i).GetLength(1), actual(i).GetLength(1))
            For r = 0 To expected(i).GetLength(0) - 1
                For c = 0 To expected(i).GetLength(1) - 1
                    Dim a = expected(i)(r, c), b = actual(i)(r, c)
                    If a Is Nothing Then
                        Assert.IsNull(b)
                    Else
                        Assert.IsNotNull(b)
                        Assert.AreEqual(a.GetType(), b.GetType())
                        If TypeOf a Is Double Then
                            If Double.IsNaN(CDbl(a)) Then
                                Assert.IsTrue(Double.IsNaN(CDbl(b)))
                            Else
                                Assert.AreEqual(CDbl(a), CDbl(b), ResidualTolerance)
                            End If
                        Else
                            Assert.AreEqual(a, b)
                        End If
                    End If
                Next
            Next
        Next
    End Sub

    <DataTestMethod>
    <DataRow("Breslow")>
    <DataRow("Efron")>
    Public Sub RefitDropsEarlierOptionalCovarianceAndResidualCaches(ties As String)
        Dim rows = Records(False), reused = Model(rows, True)
        Dim previous = reused.Fit(TieMethod.Efron), previousVariance = previous.VarCovRobust(0, 0)
        rows.Clear()
        rows.AddRange(Records(False, True))
        reused.bRobustVariance = False
        reused.bComputeAllResiduals = False
        reused.bComputePHScoreTest = True
        Dim fresh = Model(Records(False, True), False)
        fresh.bComputeAllResiduals = False
        fresh.bComputePHScoreTest = True
        Dim method = If(ties = "Efron", TieMethod.Efron, TieMethod.Breslow)
        Dim actual = reused.Fit(method), expected = fresh.Fit(method)
        Assert.IsTrue(actual.Converged AndAlso expected.Converged)
        Assert.IsNull(expected.VarCovRobust)
        Assert.IsNull(actual.VarCovRobust, "A naive refit must not publish the earlier robust covariance.")
        Assert.AreEqual(expected.Coefficients(0), actual.Coefficients(0), FitTolerance)
        Assert.AreEqual(expected.VarCov(0, 0), actual.VarCov(0, 0), FitTolerance)
        AssertResidualTablesEqual(fresh.wrapResiduals(), reused.wrapResiduals())
        Dim expectedScaled = fresh.Residuals(ResidualType.SchoenfeldScaled), actualScaled = reused.Residuals(ResidualType.SchoenfeldScaled)
        For Each id In expectedScaled.Keys
            Assert.AreEqual(expectedScaled(id)(0), actualScaled(id)(0), ResidualTolerance)
        Next
        Assert.AreEqual(previousVariance, previous.VarCovRobust(0, 0), 0.0R, "Replacing a model cache does not mutate an earlier returned fit.")
    End Sub

    <DataTestMethod>
    <DataRow("Breslow")>
    <DataRow("Efron")>
    <DataRow("Exact")>
    Public Sub IterationLimitReportsOnlyTheCompletedNewtonStep(ties As String)
        Dim method = DirectCast([Enum].Parse(GetType(TieMethod), ties), TieMethod)
        Dim model As New CoxPH(Records(False, True), {"x"}, 1, 0.000000000001R) With {.bReturnCov = True, .bIterationDetails = True}
        Dim result = model.Fit(method)
        Assert.IsFalse(result.Converged)
        Assert.AreEqual(1, result.Iterations, "The single completed step is not followed by a phantom iteration.")
        Dim info = model.wrapResults()(1).returnSelf()
        Dim row = Enumerable.Range(0, info.GetLength(0)).Single(Function(i) Convert.ToString(info(i, 0), CultureInfo.InvariantCulture) = "Number of iterations")
        Assert.AreEqual(1, Convert.ToInt32(info(row, 1), CultureInfo.InvariantCulture))
    End Sub

    Private NotInheritable Class StopAfterFirstCoxStep
        Implements IProgressReporter
        Public Armed As Boolean
        Public ReadOnly Messages As New List(Of String)
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            If Not String.IsNullOrEmpty(message) Then
                Messages.Add(message)
                Armed = True
            End If
        End Sub
    End Class

    <TestMethod>
    Public Sub InterruptionReturnsOneCurrentStepAndCanRetry()
        Dim model = CoxSchoenfeldResidualTests.Model(Records(False, True), True)
        model.bIterationDetails = True
        model.Fit(TieMethod.Efron)
        Dim reporter As New StopAfterFirstCoxStep()
        Dim oldCancel = CoreServices.Regression.CancellationRequested, oldInterrupt = CoreServices.Regression.InterruptionRequested
        Dim partialResult As CoxResult
        Try
            CoreServices.Regression.CancellationRequested = Nothing
            CoreServices.Regression.InterruptionRequested = Function() reporter.Armed
            partialResult = model.Fit(TieMethod.Efron, reporter)
        Finally
            CoreServices.Regression.CancellationRequested = oldCancel
            CoreServices.Regression.InterruptionRequested = oldInterrupt
        End Try
        Assert.AreEqual(1, reporter.Messages.Count)
        StringAssert.Contains(reporter.Messages(0), "Iterations: 1")
        Assert.IsFalse(partialResult.Converged)
        Assert.AreEqual(1, partialResult.Iterations)
        Dim trace = model.wrapResults().Select(Function(t) t.returnSelf()).Single(Function(t) t.GetLength(0) = 4 AndAlso
            Convert.ToString(t(1, 0), CultureInfo.InvariantCulture) = "x" AndAlso
            Convert.ToString(t(3, 0), CultureInfo.InvariantCulture) = "LogLikelihood Change")
        Assert.AreEqual(2, trace.GetLength(1), "An interrupted trace contains only the completed step, without unexecuted zero columns.")
        Assert.AreEqual(partialResult.Coefficients(0), CDbl(trace(1, 1)), FitTolerance)
        Assert.AreEqual(partialResult.LogLikelihood, CDbl(trace(2, 1)), FitTolerance)
        Dim limit As New CoxPH(Records(False, True), {"x"}, 1, 0.000000000001R)
        Dim expectedPartial = limit.Fit(TieMethod.Efron)
        Assert.AreEqual(expectedPartial.Coefficients(0), partialResult.Coefficients(0), FitTolerance)
        Assert.AreEqual(expectedPartial.VarCov(0, 0), partialResult.VarCov(0, 0), FitTolerance)
        Assert.IsTrue(model.Fit(TieMethod.Efron).Converged)
    End Sub

    <TestMethod>
    Public Sub CancellationClearsEarlierOptionalDiagnosticsAndRetrySucceeds()
        Dim model = CoxSchoenfeldResidualTests.Model(Records(False, True), True)
        model.Fit(TieMethod.Efron)
        Assert.IsTrue(model.wrapResiduals().Count > 0)
        Dim reporter As New StopAfterFirstCoxStep()
        Dim oldCancel = CoreServices.Regression.CancellationRequested, oldInterrupt = CoreServices.Regression.InterruptionRequested
        Try
            CoreServices.Regression.CancellationRequested = Function() reporter.Armed
            CoreServices.Regression.InterruptionRequested = Nothing
            Assert.ThrowsException(Of OperationCanceledException)(Sub() model.Fit(TieMethod.Efron, reporter))
        Finally
            CoreServices.Regression.CancellationRequested = oldCancel
            CoreServices.Regression.InterruptionRequested = oldInterrupt
        End Try
        Assert.AreEqual(1, reporter.Messages.Count)
        Assert.AreEqual(0, model.wrapResiduals().Count, "Cancelled current work must not retain an earlier optional residual block.")
        Dim retry = model.Fit(TieMethod.Efron), fresh = CoxSchoenfeldResidualTests.Model(Records(False, True), True)
        Dim expected = fresh.Fit(TieMethod.Efron)
        Assert.IsTrue(retry.Converged)
        Assert.AreEqual(expected.Coefficients(0), retry.Coefficients(0), FitTolerance)
        AssertResidualTablesEqual(fresh.wrapResiduals(), model.wrapResiduals())
    End Sub
End Class
