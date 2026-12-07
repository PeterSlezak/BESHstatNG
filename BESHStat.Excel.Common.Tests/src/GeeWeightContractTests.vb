Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeWeightContractTests
    Public Property TestContext As TestContext
    ' Frozen independent scalar budgets: arithmetic fit/covariance 2e-10 absolute;
    ' neither weighted GEE nor an intercept-off model is requested by these tests.
    Private Const Budget As Double = 0.0000000002

    Private Shared Function Intent(weighted As Boolean, Optional requestedIntercept As Boolean = True) As GeeWorkflowIntent
        Dim response As Double(,) = {{1.0}, {3.0}, {3.0}, {1.0}, {4.0}, {6.0}, {6.0}, {4.0}}
        Dim rows As Integer() = {41, 43, 47, 53, 61, 67, 71, 79}
        Dim groups As Object() = {"a", "a", "b", "b", "c", "c", "d", "d"}
        Dim weights As Double() = {1, 1, 1, 1, 8, 8, 8, 8}
        Dim request As New RegressionRequest(RegressionAnalysisKind.GeneralizedLinearModel, "y",
            New RegressionComponent(response, {"y"}, rows, New RegressionEffectModel(includeIntercept:=requestedIntercept), {"y"}),
            New RegressionOptions With {.Family = RegressionFamily.Gaussian, .Link = RegressionLink.Identity,
                .Alpha = 0.1, .MaximumIterations = 50, .Epsilon = 0.000000001, .Residuals = True},
            weights:=If(weighted, New RegressionVector("weight", weights, rows), Nothing))
        Return GeeWorkflowPolicy.Project(request, New GeeClusterVector("cluster", groups, rows),
            options:=New GeeWorkflowOptions With {.Correlation = "Independence", .RequestedIntercept = requestedIntercept})
    End Function

    Private Shared Function Diagnostic(fit As GEE, label As String) As Double
        Dim i As Integer = Array.IndexOf(fit.results.ModelTableLabels, label)
        Assert.IsTrue(i >= 0, label)
        Return Convert.ToDouble(fit.results.ModelTableVals(i, 0), Globalization.CultureInfo.InvariantCulture)
    End Function

    Private NotInheritable Class IterationWitness
        Implements IProgressReporter
        Public Property Calls As Integer
        Public Property CompletionCalls As Integer
        Public Property TotalCalls As Integer
        Public ReadOnly Messages As New List(Of String)
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            TotalCalls += 1
            If String.IsNullOrEmpty(message) Then
                CompletionCalls += 1
            Else
                Calls += 1
                Messages.Add(message)
            End If
        End Sub
    End Class

    Private Shared Sub AssertActualStatusProjection(intentValue As GeeWorkflowIntent, fit As GEE, converged As Boolean)
        Dim report = GeeReportPolicy.Compose(intentValue, fit.wrapResults(), fit.PredictedResponses,
            fit.AllResiduals, fit.ObservedResponses, fit.ObservationWeights, fit.WorkingCorrelationMatrix)
        Assert.AreEqual(If(converged, RegressionConvergence.Converged, RegressionConvergence.NotConverged), report.Convergence)
        Dim nextRow As Integer
        Dim prefix = UdfCoxGeeReportPreparation.BuildGeeTestsPrefix(fit.results.ModelTableLabels, fit.results.ModelTableVals, True, nextRow)
        Assert.AreEqual("Item", prefix(0, 0))
        Assert.AreEqual(fit.results.ModelTableLabels.Length + 1, nextRow)
        For Each label In {"Converged?", "Cluster score numeric rank", "Stationary sandwich rank upper bound", "Full-rank robust joint inference available?"}
            Dim i As Integer = Array.IndexOf(fit.results.ModelTableLabels, label)
            Assert.IsTrue(i >= 0, label)
            Assert.AreEqual(label, prefix(i + 1, 0))
            Assert.AreEqual(fit.results.ModelTableVals(i, 0), prefix(i + 1, 1), label)
            Assert.AreEqual(fit.results.ModelTableVals(i, 1), prefix(i + 1, 2), label)
        Next
        Assert.AreEqual(converged.ToString(), prefix(Array.IndexOf(fit.results.ModelTableLabels, "Converged?") + 1, 1))
        Assert.AreEqual(1, Convert.ToInt32(prefix(Array.IndexOf(fit.results.ModelTableLabels, "Cluster score numeric rank") + 1, 1)))
        Assert.AreEqual(1, Convert.ToInt32(prefix(Array.IndexOf(fit.results.ModelTableLabels, "Stationary sandwich rank upper bound") + 1, 1)))
        Assert.AreEqual(converged.ToString(), prefix(Array.IndexOf(fit.results.ModelTableLabels, "Full-rank robust joint inference available?") + 1, 1))
        Assert.AreEqual(converged, fit.FullRankRobustJointInferenceAvailable)
        Dim fullRankCovariance As Double(,) = Nothing
        Assert.AreEqual(converged, fit.TryGetFullRankRobustJointCovariance(fullRankCovariance))
        If converged Then
            Assert.IsNotNull(fullRankCovariance)
        Else
            Assert.IsNull(fullRankCovariance)
        End If
        CollectionAssert.AreEqual(intentValue.MeanRequest.Primary.RowIds, report.Rows.RowIds)
        GeeWorkflowPolicyTests.SameTables(fit.wrapResults(), report.LegacyTables())
    End Sub

    <TestMethod>
    Public Sub CoreConvergedInterruptedRetryStateReachesTypedReportAndWorksheetTestsPrefix()
        Dim intentValue = Intent(False), fit = intentValue.CreateCoreModel()
        fit.Fit(False)
        AssertActualStatusProjection(intentValue, fit, True)
        Dim coordinator = Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Regression
        Dim cancel = coordinator.CancellationRequested
        Dim interrupt = coordinator.InterruptionRequested
        Dim witness As New IterationWitness()
        Dim callbackCalls As Integer = 0
        Dim callbackTrace As New List(Of String)
        Dim stopAfterProgress As Func(Of Boolean) = Function()
                                                       callbackCalls += 1
                                                       Dim requested As Boolean = witness.Calls > 0
                                                       callbackTrace.Add("check=" & callbackCalls.ToString() & "; GEE reports=" & witness.Calls.ToString() & "; requested=" & requested.ToString())
                                                       Return requested
                                                   End Function
        Try
            coordinator.CancellationRequested = Nothing
            coordinator.InterruptionRequested = stopAfterProgress
            Assert.AreSame(stopAfterProgress, coordinator.InterruptionRequested, "Install the callback on the actual Core coordinator.")
            ' Reporter is passed only to the actual GEE; its auxiliary GLM has no
            ' reporter. Request interruption after exactly one genuine GEE step.
            fit.Fit(False, progress:=witness)
            Assert.AreSame(stopAfterProgress, coordinator.InterruptionRequested, "The admitted fit must not replace the caller's callback.")
            Assert.IsTrue(callbackCalls > 0, "The interruption callback must actually be consulted.")
            Assert.AreEqual(1, witness.Calls, String.Join(Environment.NewLine, witness.Messages))
            Assert.AreEqual(1, witness.CompletionCalls, "Fit also publishes one final progress.Report(100) without an iteration message.")
            Assert.AreEqual(2, witness.TotalCalls, "Preserve both the real iteration and completion progress observations.")
            StringAssert.Contains(witness.Messages(0), "Iter 1")
            Assert.AreEqual(3.5, fit.results.Coeffs_est(0), Budget)
            Assert.AreEqual(1, fit.ClusterScoreNumericRank)
            AssertActualStatusProjection(intentValue, fit, False)
        Finally
            If TestContext IsNot Nothing Then
                TestContext.WriteLine("Actual model assembly: " & fit.GetType().Assembly.Location)
                TestContext.WriteLine("Actual coordinator assembly: " & coordinator.GetType().Assembly.Location)
                TestContext.WriteLine("Coordinator identity retained: " & Object.ReferenceEquals(coordinator, Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Regression).ToString())
                TestContext.WriteLine("Interruption callback identity retained: " & Object.ReferenceEquals(stopAfterProgress, coordinator.InterruptionRequested).ToString())
                TestContext.WriteLine("Progress messages: " & String.Join(Environment.NewLine, witness.Messages))
                TestContext.WriteLine("Progress counts: iterations=" & witness.Calls.ToString() & "; completions=" & witness.CompletionCalls.ToString() & "; raw total=" & witness.TotalCalls.ToString())
                TestContext.WriteLine("Interruption checks: " & String.Join(Environment.NewLine, callbackTrace))
            End If
            coordinator.CancellationRequested = cancel
            coordinator.InterruptionRequested = interrupt
        End Try
        fit.Fit(False)
        AssertActualStatusProjection(intentValue, fit, True)
    End Sub

    <TestMethod>
    Public Sub RetainedWeightsLeaveGaussianMeanCovarianceScaleAndQicUnweighted()
        Dim weightedIntent = Intent(True), unweightedIntent = Intent(False)
        Dim fit = weightedIntent.CreateCoreModel(), other = unweightedIntent.CreateCoreModel()
        fit.Fit(False) : other.Fit(False)
        ' Mean = 28/8. A frequency-weighted mean would instead be 168/36.
        Assert.AreEqual(3.5, fit.results.Coeffs_est(0), Budget)
        Assert.IsTrue(Math.Abs(fit.results.Coeffs_est(0) - 168.0 / 36.0) > 1.0)
        Assert.AreEqual(other.results.Coeffs_est(0), fit.results.Coeffs_est(0), Budget)
        ' Residual SSE=26; four cluster residual sums are -3,-3,+3,+3.
        ' phi=26/8; B=8; naive=phi/8; robust=36/64.
        Assert.AreEqual(3.25, Diagnostic(fit, "Scale"), Budget)
        Assert.AreEqual(0.40625, fit.GetParameterCovarianceMatrix("naive")(0, 0), Budget)
        Assert.AreEqual(0.5625, fit.GetParameterCovarianceMatrix("robust")(0, 0), Budget)
        ' Each two-observation cluster has H=ones(2,2)/8. Solving
        ' (I-H)r* = r multiplies its residual sum by 4/3; MD=64/64=1.
        Assert.AreEqual(1.0, fit.GetParameterCovarianceMatrix("biasreduced")(0, 0), Budget)
        Assert.AreEqual(-13.0, Diagnostic(fit, "Quasi Likelihood"), Budget)
        Assert.AreEqual(28.0, Diagnostic(fit, "QICu"), Budget)
        Assert.AreEqual(35.0, Diagnostic(fit, "QIC"), Budget)
        For Each name In {"naive", "robust", "biasreduced"}
            Assert.AreEqual(other.GetParameterCovarianceMatrix(name)(0, 0), fit.GetParameterCovarianceMatrix(name)(0, 0), Budget, name)
        Next
        For Each label In {"Scale", "Quasi Likelihood", "QICu", "QIC"}
            Assert.AreEqual(Diagnostic(other, label), Diagnostic(fit, label), Budget, label)
        Next
        CollectionAssert.AreEqual(New Double() {1, 1, 1, 1, 8, 8, 8, 8}, fit.ObservationWeights)
        CollectionAssert.AreEqual(New Double() {1, 1, 1, 1, 1, 1, 1, 1}, other.ObservationWeights)
    End Sub

    <TestMethod>
    Public Sub TypedReportPreservesWeightAndImplicitInterceptDiagnosticsWithRowIdentity()
        Dim intentValue = Intent(True, requestedIntercept:=False), fit = intentValue.CreateCoreModel()
        Assert.IsTrue(intentValue.Validation.IsValid)
        Assert.IsTrue(intentValue.EffectiveIntercept)
        Assert.IsFalse(intentValue.WeightsEnterEstimatingEquations)
        Assert.AreEqual(1, intentValue.ExpectedParameterCount)
        fit.Fit(False)
        Assert.AreEqual(3.5, fit.results.Coeffs_est(0), Budget)
        Dim report = GeeReportPolicy.Compose(intentValue, fit.wrapResults(), fit.PredictedResponses,
            fit.AllResiduals, fit.ObservedResponses, fit.ObservationWeights, fit.WorkingCorrelationMatrix)
        For Each code In {"gee.weights.estimating-equations", "gee.intercept.implicit"}
            Assert.IsTrue(intentValue.Validation.Diagnostics.Any(Function(d) d.Code = code AndAlso Not d.Blocking), code)
            Assert.IsTrue(report.Document.Warnings.Any(Function(w) w.Code = code AndAlso w.Message.Length > 0), code)
        Next
        CollectionAssert.AreEqual(intentValue.MeanRequest.Primary.RowIds, report.Rows.RowIds)
        CollectionAssert.AreEqual(fit.ObservationWeights, report.ObservationWeights)
        GeeWorkflowPolicyTests.SameTables(fit.wrapResults(), report.LegacyTables())
        Dim returnedWeights = report.ObservationWeights : returnedWeights(0) = -99
        Assert.AreEqual(1.0, report.ObservationWeights(0))
    End Sub

    <TestMethod>
    Public Sub ExplicitWeightedResidualProjectionDoesNotRefitTheMean()
        Dim fit = Intent(True).CreateCoreModel() : fit.Fit(False)
        Dim unweightedRaw = fit.RawResiduals, unweightedPearson = fit.PearsonResiduals
        Dim unweightedDeviance = fit.DevianceResiduals, unweightedWorking = fit.WorkingResiduals
        Dim scale = Diagnostic(fit, "Scale"), qic = Diagnostic(fit, "QIC")
        fit.Residuals(useWeights:=True, scaleResiduals:=True)
        For i As Integer = 0 To 7
            Dim weightRoot As Double = If(i < 4, 1.0, Math.Sqrt(8.0))
            Assert.AreEqual(unweightedRaw(i), fit.RawResiduals(i), Budget)
            Assert.AreEqual(unweightedPearson(i) * weightRoot, fit.PearsonResiduals(i), Budget)
            Assert.AreEqual(unweightedDeviance(i) * weightRoot, fit.DevianceResiduals(i), Budget)
            Assert.AreEqual(unweightedWorking(i) * weightRoot, fit.WorkingResiduals(i), Budget)
        Next
        Assert.AreEqual(3.5, fit.results.Coeffs_est(0), Budget)
        Assert.AreEqual(scale, Diagnostic(fit, "Scale"), Budget)
        Assert.AreEqual(qic, Diagnostic(fit, "QIC"), Budget)
        fit.Residuals()
        CollectionAssert.AreEqual(unweightedRaw, fit.RawResiduals)
        CollectionAssert.AreEqual(unweightedPearson, fit.PearsonResiduals)
    End Sub
End Class
