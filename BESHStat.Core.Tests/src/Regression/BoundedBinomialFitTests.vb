Option Strict On
Option Explicit On

Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class BoundedBinomialFitTests
    Private Const Slope As Double = 0.84162123366624212438R
    Private Const Tail As Double = 8.311724861321232E-12R
    Private Const Likelihood As Double = -10.00804847078038104R

    <DataTestMethod>
    <DataRow("original")>
    <DataRow("starts")>
    <DataRow("reversed")>
    <DataRow("mirrored")>
    <DataRow("rescaled")>
    <DataRow("weighted")>
    <DataRow("offset")>
    <DataRow("no-intercept")>
    Public Sub ProbitFitsFiniteTailControl(variation As String)
        Dim data = Control()
        Dim weights(21) As Double, offsets(21) As Double
        Dim scale = If(variation = "rescaled", 1024.0R, 1.0R)
        Dim sign = If(variation = "mirrored", -1.0R, 1.0R)
        Dim shift = If(variation = "offset", 0.25R, 0.0R)
        Dim w = If(variation = "weighted", 3.0R, 1.0R)
        Dim intercept = If(variation = "no-intercept", 0, 1)
        For row As Integer = 0 To 21
            data(row, 1) *= scale
            If sign < 0 Then data(row, 0) = 1.0R - data(row, 0)
            weights(row) = w
            offsets(row) = shift
        Next
        If variation = "reversed" Then data = Reverse(data)
        Dim model = Fit(data, True, intercept, weights, offsets, If(variation = "starts", {0.25R, -2.0R}, Nothing))
        Assert.IsTrue(model.Converged, model.strError)
        Assert.IsFalse(model.bSeparation OrElse model.bQuasiSeparation)
        Assert.IsTrue(model.HasReportData)
        If intercept = 1 Then
            Assert.AreEqual(-shift, model.results.Coeffs_est(0), 1.0E-9R)
            Assert.AreEqual(0.319481731546779R / Math.Sqrt(w), model.results.Coeffs_SEs(0), 1.0E-9R)
        End If
        Assert.AreEqual(sign * Slope, model.results.Coeffs_est(intercept) * scale, 1.0E-9R)
        Assert.AreEqual(Likelihood, model.LogLikelihood, 1.0E-9R)
        Assert.AreEqual(-2.0R * Likelihood, model.pFinalDeviance, 2.0E-9R)
        Assert.AreEqual(44.0R * Math.Log(2.0R), model.pNullDeviance, 1.0E-9R)
        Assert.AreEqual(0.319481730739569R / Math.Sqrt(w) / scale, model.results.Coeffs_SEs(intercept), 1.0E-9R / scale)
        Assert.AreEqual(model.results.Coeffs_SEs(intercept) ^ 2, model.VarCovar(intercept, intercept), 1.0E-12R)
        Dim tailRow = Array.IndexOf(model.LinPred, model.LinPred.Min())
        Dim upperRow = Array.IndexOf(model.LinPred, model.LinPred.Max())
        Assert.AreEqual(Tail, model.PredictedResponses(tailRow), Tail * 1.0E-6R)
        Assert.AreEqual(Tail, New Probit().inverse(-model.LinPred(upperRow)), Tail * 1.0E-6R)
        Assert.AreEqual(Tail, model.pRaw_res(upperRow), Tail * 1.0E-6R)
        Assert.AreEqual(-Tail, model.pRaw_res(tailRow), Tail * 1.0E-6R)
        Assert.IsTrue(model.results.CoeffsZ_vals(intercept, 4) < model.results.Coeffs_est(intercept))
        Assert.IsTrue(model.results.CoeffsZ_vals(intercept, 5) > model.results.Coeffs_est(intercept))
    End Sub

    <DataTestMethod>
    <DataRow(6.0R, False)>
    <DataRow(7.0R, True)>
    Public Sub OrdinaryOverlapSpansOldThreshold(endpoint As Double, below As Boolean)
        Dim model = Fit(Control(endpoint), True)
        Assert.IsTrue(model.Converged, model.strError)
        Assert.IsFalse(model.bSeparation OrElse model.bQuasiSeparation)
        Assert.AreEqual(below, model.PredictedResponses(0) < 1.0E-8R)
        Assert.IsTrue(model.PredictedResponses(0) > 0.0R)
    End Sub

    <TestMethod>
    Public Sub OpposedObservationUsesFiniteLogTailAfterUnderflow()
        Dim data As Double(,) = {{0.0R, -1.0R}, {1.0R, -1.0R}, {0.0R, 1.0R}, {1.0R, 1.0R}, {1.0R, 0.0R}}
        Dim model = Fit(data, True, 1, {1.0R, 1.0R, 1.0R, 1.0R, 0.0001R}, {0.0R, 0.0R, 0.0R, 0.0R, -40.0R})
        Assert.IsTrue(model.Converged, model.strError)
        Assert.AreEqual(0.0R, model.PredictedResponses(4))
        Assert.IsTrue(model.LinPred(4) < -39.9R)
        Assert.IsTrue(model.LogLikelihood < -800.0R AndAlso model.LogLikelihood > -815.0R)
        Assert.IsTrue(model.pDeviance_res(4) > 40.0R AndAlso model.pDeviance_res(4) < 41.0R)
        Assert.AreEqual(1.0R, model.pRaw_res(4))
        Assert.IsFalse(Double.IsInfinity(model.pPearsChisq_res(4)))
        Assert.AreEqual(model.LogLikelihood, model.pNullLogLikelihood, 1.0E-9R)
        Dim probit As New Probit
        Assert.AreEqual(6.220960574271784E-16R, probit.inverse(-8.0R), 1.0E-28R)
        Assert.IsTrue(probit.inverse(-38.0R) > 0.0R)
        Assert.AreEqual(1.0R, probit.inverse(40.0R))
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub ClassifiesBothLinksAndClearsPreviousFitState(probit As Boolean)
        Dim link As Link = If(probit, DirectCast(New Probit(), Link), New Logit())
        Dim model As New GLM(New Binomial(), link)
        For Each kind In {"complete", "quasi", "overlap", "all successes", "all failures", "overlap", "exhausted"}
            Dim data As Double(,)
            Select Case kind
                Case "complete" : data = {{0.0R, -2.0R}, {0.0R, -1.0R}, {1.0R, 1.0R}, {1.0R, 2.0R}}
                Case "quasi" : data = {{0.0R, -1.0R}, {0.0R, 0.0R}, {1.0R, 0.0R}, {1.0R, 1.0R}}
                Case "all successes" : data = {{1.0R, -1.0R}, {1.0R, 0.0R}, {1.0R, 0.0R}, {1.0R, 1.0R}}
                Case "all failures" : data = {{0.0R, -1.0R}, {0.0R, 0.0R}, {0.0R, 0.0R}, {0.0R, 1.0R}}
                Case "exhausted" : data = Control()
                Case Else : data = {{0.0R, -1.0R}, {1.0R, -1.0R}, {0.0R, 1.0R}, {1.0R, 1.0R}}
            End Select
            model.data(data)
            model.startParams = {0.2R, 0.2R}
            model.settingInputs(0.05R, If(kind = "exhausted", 0, 100), 1.0E-6R)
            model.Fit(1, kind <> "complete")
            Assert.AreEqual(kind = "complete" OrElse kind.StartsWith("all", StringComparison.Ordinal), model.bSeparation, kind)
            Assert.AreEqual(kind = "quasi", model.bQuasiSeparation, kind)
            Assert.AreEqual(kind = "overlap", model.Converged, model.strError)
            Assert.AreEqual(model.Converged, model.HasReportData, kind)
            If Not model.Converged Then
                Assert.IsNull(model.VarCovar, kind)
                Assert.IsNull(model.PredictedResponses, kind)
                Assert.IsTrue(Double.IsNaN(model.LogLikelihood), kind)
            End If
            If kind = "exhausted" Then StringAssert.Contains(model.strError, "exhausted the iteration limit")
        Next
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub GroupedWeightsFactorsRankAndNumericalBoundary(probit As Boolean)
        ' Opposing outcomes at the first two levels force d = 0 there. The last
        ' level can improve strictly while its counterexample has weight zero.
        Dim grouped As Double(,) = {{0.25R, 0.0R, 0.0R}, {0.5R, 1.0R, 0.0R}, {1.0R, 0.0R, 4.0R},
                                   {0.0R, 0.0R, 4.0R}, {0.25R, 0.0R, 0.0R}}
        Dim weights = {4.0R, 8.0R, 3.0R, 0.0R, 4.0R}
        Dim fitResult = Fit(grouped, probit, 1, weights, {-9.0R, 9.0R, -1.0R, 1.0R, 0.0R})
        Assert.IsTrue(fitResult.bQuasiSeparation, fitResult.strError)
        weights(3) = 2.0R
        fitResult = Fit(Reverse(grouped), probit, 1, weights.Reverse().ToArray())
        Assert.IsTrue(fitResult.Converged, fitResult.strError)
        Dim rankDeficient As Double(,) = {{0.0R, -1.0R, -2.0R}, {1.0R, -1.0R, -2.0R},
                                           {0.0R, 1.0R, 2.0R}, {1.0R, 1.0R, 2.0R}, {0.0R, 1.0R, 2.0R}}
        fitResult = Fit(rankDeficient, probit)
        Assert.IsFalse(fitResult.bSeparation OrElse fitResult.bQuasiSeparation)
        Assert.IsFalse(fitResult.HasReportData)
        StringAssert.Contains(fitResult.strError, "numerical difficulty")
        Dim near As Double(,) = {{0.0R, -1.0R}, {0.0R, 1.0E-12R}, {1.0R, 0.0R}, {1.0R, 1.0R}}
        fitResult = Fit(near, probit)
        Assert.IsFalse(fitResult.bSeparation OrElse fitResult.bQuasiSeparation)
    End Sub

    <TestMethod>
    Public Sub CancelledRepeatedFitCannotExposeAnEarlierReport()
        Dim model = Fit(Control(), True)
        Using cancelled As New CancellationTokenSource()
            cancelled.Cancel()
            Using CoreServices.Regression.UseRequestCancellation(cancelled.Token)
                Assert.ThrowsException(Of OperationCanceledException)(Sub() model.Fit(1))
            End Using
        End Using
        Assert.IsFalse(model.HasReportData)
        Assert.IsFalse(model.bSeparation OrElse model.bQuasiSeparation)
        Assert.IsNull(model.PredictedResponses)
        model.Fit(1)
        Assert.IsTrue(model.Converged, model.strError)
    End Sub

    Private Shared Function Fit(data As Double(,), probit As Boolean, Optional intercept As Integer = 1,
                                Optional weights As Double() = Nothing, Optional offsets As Double() = Nothing,
                                Optional start As Double() = Nothing) As GLM
        Dim link As Link = If(probit, DirectCast(New Probit(), Link), New Logit())
        Dim model As New GLM(New Binomial(), link) With {.bReturnCov = True, .bComputeResiduals = True,
                                                        .bHosmerLemeshow = False, .startParams = start}
        model.data(data, Offset:=offsets, Weights:=weights)
        model.settingInputs(0.05R, 100, 1.0E-6R)
        model.Fit(intercept, start IsNot Nothing)
        Return model
    End Function

    Private Shared Function Control(Optional endpoint As Double = 8.0R) As Double(,)
        Dim data(21, 1) As Double
        For row As Integer = 0 To 21
            data(row, 0) = If((row >= 9 AndAlso row <= 10) OrElse row >= 13, 1.0R, 0.0R)
            data(row, 1) = If(row = 0, -endpoint, If(row < 11, -1.0R, If(row < 21, 1.0R, endpoint)))
        Next
        Return data
    End Function

    Private Shared Function Reverse(values As Double(,)) As Double(,)
        Dim last = values.GetUpperBound(0), columns = values.GetUpperBound(1)
        Dim data(last, columns) As Double
        For row As Integer = 0 To last
            For col As Integer = 0 To columns
                data(row, col) = values(last - row, col)
            Next
        Next
        Return data
    End Function
End Class
