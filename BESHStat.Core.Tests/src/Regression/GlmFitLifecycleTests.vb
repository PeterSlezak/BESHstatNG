Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class GlmFitLifecycleTests
    Private NotInheritable Class LifecycleGlm
        Inherits GLM

        Public Sub New(family As Family, link As Link)
            MyBase.New(family, link)
        End Sub

        Public ReadOnly Property FitWarning As String
            Get
                Return strError
            End Get
        End Property
    End Class

    Private Shared Function Input(design As String) As Double(,)
        Return PriorWeightedGlmReferenceTests.Data(If(design.StartsWith("Gaussian", StringComparison.Ordinal),
            "glm_gaussian_full.csv", If(design.StartsWith("Binomial", StringComparison.Ordinal),
            "glm_binomial_full.csv", "glm_poisson_full.csv")))
    End Function

    Private Shared Function Model(design As String) As LifecycleGlm
        Dim family As Family, link As Link
        Select Case design
            Case "GaussianIdentity" : family = New Gaussian() : link = New Identity()
            Case "GaussianLog" : family = New Gaussian() : link = New Log()
            Case "BinomialLogit" : family = New Binomial() : link = New Logit()
            Case "BinomialProbit" : family = New Binomial() : link = New Probit()
            Case "PoissonLog" : family = New Poisson() : link = New Log()
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(design))
        End Select
        Dim fit As New LifecycleGlm(family, link) With {.bComputeResiduals = True, .bReturnCov = True, .bIterationDetails = True}
        fit.setVarNames({"y", "x1", "x2"})
        fit.settingInputs(0.05R, 100, 0.000001R)
        Return fit
    End Function

    Private Shared Sub Request(fit As GLM, data As Double(,), Optional shortRequest As Boolean = False)
        Dim count = data.GetLength(0)
        Dim ids = Enumerable.Range(0, count).Select(Function(i) If(shortRequest, 901 + i, 7 + 3 * i)).ToArray()
        Dim offset = Enumerable.Range(1, count).Select(Function(i) 0.03R * (i Mod 3)).ToArray()
        Dim weights = Enumerable.Range(1, count).Select(Function(i) 1.0R + (i Mod 2)).ToArray()
        fit.data(data, ids, offset, weights)
    End Sub

    Private Shared Function Outcome(query As Func(Of Object)) As Object
        Try
            Return query()
        Catch ex As NullReferenceException
            ' Preserve the established fresh unavailable-getter contract; no new API policy.
            Return ex.GetType()
        End Try
    End Function

    Private Shared Sub SameValue(expected As Object, actual As Object, message As String)
        If expected Is Nothing Then
            Assert.IsNull(actual, message)
            Return
        End If
        Assert.IsNotNull(actual, message)
        Assert.AreEqual(expected.GetType(), actual.GetType(), message)
        Dim expectedArray = TryCast(expected, Array), actualArray = TryCast(actual, Array)
        If expectedArray Is Nothing Then
            Assert.AreEqual(expected, actual, message)
            Return
        End If
        Assert.AreEqual(expectedArray.Rank, actualArray.Rank, message)
        For axis = 0 To expectedArray.Rank - 1
            Assert.AreEqual(expectedArray.GetLength(axis), actualArray.GetLength(axis), message)
        Next
        Dim e = expectedArray.GetEnumerator(), a = actualArray.GetEnumerator()
        While e.MoveNext()
            Assert.IsTrue(a.MoveNext(), message)
            If TypeOf e.Current Is Double Then
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(e.Current)), BitConverter.DoubleToInt64Bits(CDbl(a.Current)), message)
            Else
                Assert.AreEqual(e.Current, a.Current, message)
            End If
        End While
        Assert.IsFalse(a.MoveNext(), message)
    End Sub

    Private Shared Sub SameAvailablePayload(expected As GLM, actual As GLM)
        Assert.AreEqual(expected.Converged, actual.Converged)
        Assert.AreEqual(expected.HasReportData, actual.HasReportData)
        SameValue(expected.results.Coeffs_est, actual.results.Coeffs_est, "current coefficients")
        SameValue(expected.results.Coeffs_SEs, actual.results.Coeffs_SEs, "current inference")
        ' These are availability/default/exception parity checks when no report exists,
        ' not scientific claims that a failed fit has meaningful inferential statistics.
        SameValue(Outcome(Function() expected.LogLikelihood), Outcome(Function() actual.LogLikelihood), "scaled likelihood generation")
        SameValue(Outcome(Function() expected.LogLikelihoodUnscaled), Outcome(Function() actual.LogLikelihoodUnscaled), "unscaled likelihood generation")
        SameValue(Outcome(Function() expected.ScaleSECoef), Outcome(Function() actual.ScaleSECoef), "reporting scale generation")
        SameValue(Outcome(Function() expected.DFresid), Outcome(Function() actual.DFresid), "current residual df")
        SameValue(Outcome(Function() expected.DevianceGOFchisq), Outcome(Function() actual.DevianceGOFchisq), "current final deviance scale")
        SameValue(Outcome(Function() expected.DevianceG2chisq), Outcome(Function() actual.DevianceG2chisq), "current null versus final deviance")
        SameValue(Outcome(Function() expected.DevianceG2df), Outcome(Function() actual.DevianceG2df), "current null contrast df")
        SameValue(Outcome(Function() expected.PearsonGOFchisq), Outcome(Function() actual.PearsonGOFchisq), "current Pearson statistic availability")
        SameValue(Outcome(Function() expected.DispestionParameterPhi), Outcome(Function() actual.DispestionParameterPhi), "current dispersion availability")
        SameValue(Outcome(Function() expected.PseudoR2), Outcome(Function() actual.PseudoR2), "current null deviance comparison")
        SameValue(Outcome(Function() expected.ObservedResponses), Outcome(Function() actual.ObservedResponses), "observed response generation")
        SameValue(Outcome(Function() expected.ObservationWeights), Outcome(Function() actual.ObservationWeights), "request prior weights")
        SameValue(Outcome(Function() expected.PredictedResponses), Outcome(Function() actual.PredictedResponses), "predictions")
        SameValue(Outcome(Function() expected.Xdata), Outcome(Function() actual.Xdata), "design")
        SameValue(Outcome(Function() expected.LinPred), Outcome(Function() actual.LinPred), "linear predictor")
        SameValue(Outcome(Function() expected.AllResiduals), Outcome(Function() actual.AllResiduals), "residual generation")
        SameValue(Outcome(Function() expected.VarCovar), Outcome(Function() actual.VarCovar), "raw covariance availability")
    End Sub

    Private Shared Function ReportText(fit As GLM) As String
        Return String.Join("|", fit.wrapResults().SelectMany(Function(t) t.returnSelf().Cast(Of Object)()).
            Select(Function(v) Convert.ToString(v, CultureInfo.InvariantCulture)))
    End Function

    <DataTestMethod>
    <DataRow("GaussianIdentity")><DataRow("GaussianLog")><DataRow("BinomialLogit")><DataRow("BinomialProbit")><DataRow("PoissonLog")>
    Public Sub InsufficientRefitClearsEarlierDerivedPayloadAndSuccessfulRetry(design As String)
        Dim full = Input(design), reused = Model(design)
        Request(reused, full)
        reused.Fit(1)
        Assert.IsTrue(reused.Converged)
        Assert.IsTrue(reused.HasReportData)
        Assert.IsNotNull(reused.AllResiduals)
        Dim retainedOld = DirectCast(reused.AllResiduals.Clone(), Object(,))
        Dim small(2, 2) As Double
        For i = 0 To 2
            For j = 0 To 2 : small(i, j) = full(i, j) : Next
        Next
        Request(reused, small, True)
        reused.Fit(1)
        Dim fresh = Model(design)
        Request(fresh, small, True)
        fresh.Fit(1)
        Assert.IsFalse(reused.Converged)
        Assert.IsFalse(reused.HasReportData)
        SameAvailablePayload(fresh, reused)
        StringAssert.Contains(ReportText(reused), "Insufficient observations to complete analysis.")
        CollectionAssert.AreEqual(New Double() {2, 1, 2}, reused.ObservationWeights, "The admitted request survives output invalidation.")
        Request(reused, full)
        reused.Fit(1)
        Dim successfulFresh = Model(design)
        Request(successfulFresh, full)
        successfulFresh.Fit(1)
        SameAvailablePayload(successfulFresh, reused)
        Assert.AreEqual(successfulFresh.FitWarning, reused.FitWarning, "A successful retry has the same current warning state as a fresh fit.")
        Assert.IsTrue(reused.Converged)
        Assert.IsFalse(ReportText(reused).Contains("Insufficient observations"), "An earlier failed request is not the successful retry's warning.")
        Assert.IsFalse(If(reused.FitWarning, String.Empty).Contains("Insufficient observations"))
        SameValue(retainedOld, reused.AllResiduals, "A returned old residual array does not become the short failed generation.")
    End Sub

    Private NotInheritable Class StopAfterReportedStep
        Implements IProgressReporter
        Public Armed As Boolean
        Public Messages As Integer
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            If Not String.IsNullOrEmpty(message) Then
                Armed = True
                Messages += 1
            End If
        End Sub
    End Class

    <DataTestMethod>
    <DataRow(False)><DataRow(True)>
    Public Sub CurrentInterruptedOrCancelledFitCanRetryWithoutEarlierResiduals(cancel As Boolean)
        Dim full = Input("GaussianLog"), reused = Model("GaussianLog")
        Request(reused, full)
        reused.Fit(1)
        Dim previousResiduals = reused.AllResiduals
        Dim oldCancel = CoreServices.Regression.CancellationRequested, oldInterrupt = CoreServices.Regression.InterruptionRequested
        Dim fresh = Model("GaussianLog")
        For Each fit In {reused, fresh}
            Request(fit, full)
            fit.settingInputs(0.05R, 100, 0.000000000001R)
            Dim reporter As New StopAfterReportedStep()
            Try
                CoreServices.Regression.CancellationRequested = Function() cancel AndAlso reporter.Armed
                CoreServices.Regression.InterruptionRequested = Function() Not cancel AndAlso reporter.Armed
                If cancel Then
                    Assert.ThrowsException(Of OperationCanceledException)(Sub() fit.Fit(1, progress:=reporter))
                    Assert.IsFalse(fit.HasReportData)
                    Assert.IsNull(fit.AllResiduals)
                Else
                    fit.Fit(1, progress:=reporter)
                    Assert.IsTrue(fit.HasReportData, "A completed current partial covariance/report remains available.")
                    Assert.IsNotNull(fit.AllResiduals)
                    StringAssert.Contains(fit.FitWarning, " Calculation interrupted by user; latest accepted IRLS estimates returned.")
                    Assert.IsFalse(ReportText(fit).Contains("GLM results unavailable"))
                End If
                Assert.IsFalse(fit.Converged)
                Assert.AreEqual(1, reporter.Messages, "The existing deterministic progress callback arms the stop.")
            Finally
                CoreServices.Regression.CancellationRequested = oldCancel
                CoreServices.Regression.InterruptionRequested = oldInterrupt
            End Try
        Next
        SameAvailablePayload(fresh, reused)
        Assert.AreNotSame(previousResiduals, reused.AllResiduals)
        Request(reused, full)
        reused.settingInputs(0.05R, 100, 0.000001R)
        reused.Fit(1)
        Dim retryReference = Model("GaussianLog")
        Request(retryReference, full)
        retryReference.Fit(1)
        SameAvailablePayload(retryReference, reused)
        Assert.AreEqual(retryReference.FitWarning, reused.FitWarning)
        Assert.IsTrue(reused.Converged)
        Assert.IsFalse(ReportText(reused).Contains("interrupted"))
        Assert.IsFalse(If(reused.FitWarning, String.Empty).Contains("interrupted"))
    End Sub

    <TestMethod>
    Public Sub IterationLimitReturnsCurrentPartialPayloadAndRetryClearsWarning()
        Dim full = Input("GaussianLog"), reused = Model("GaussianLog"), fresh = Model("GaussianLog")
        Request(reused, full)
        reused.Fit(1)
        For Each fit In {reused, fresh}
            Request(fit, full)
            fit.settingInputs(0.05R, 1, 0.000000000001R)
            fit.Fit(1)
            Assert.IsFalse(fit.Converged)
            Assert.IsTrue(fit.HasReportData, "The established limited-fit current payload is legitimate partial output.")
            StringAssert.Contains(fit.FitWarning, " Algorithm failed To converge. Results may be misleading. Excessive iterations Of IRLS algorithm In .Fit. ")
            Assert.IsFalse(ReportText(fit).Contains("GLM results unavailable"))
        Next
        SameAvailablePayload(fresh, reused)
        Request(reused, full)
        reused.settingInputs(0.05R, 100, 0.000001R)
        reused.Fit(1)
        Assert.IsTrue(reused.Converged)
        Assert.IsFalse(ReportText(reused).Contains("Excessive iterations"))
        Assert.IsFalse(If(reused.FitWarning, String.Empty).Contains("Excessive iterations"))
        Dim retryReference = Model("GaussianLog")
        Request(retryReference, full)
        retryReference.Fit(1)
        Assert.AreEqual(retryReference.FitWarning, reused.FitWarning)
    End Sub
End Class
