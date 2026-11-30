Option Strict On
Option Explicit On
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG, BESHStatNG.Core
Imports BESHStatNG.Core.regression

<TestClass>
Public Class WeightedGlmScientificCorrectionTests
    <DataTestMethod>
    <DataRow("Gaussian", False)>
    <DataRow("Gaussian", True)>
    <DataRow("Binomial", False)>
    <DataRow("Binomial", True)>
    <DataRow("Poisson", False)>
    <DataRow("Poisson", True)>
    <DataRow("Gamma", False)>
    <DataRow("Gamma", True)>
    <DataRow("Negative Binomial", False)>
    <DataRow("Negative Binomial", True)>
    Public Sub WeightedInterceptFit_MatchesAnalyticalScoreAndInformation(familyName As String, withOffset As Boolean)
        Dim y() As Double = If(familyName = "Binomial", New Double() {0, 1, 1, 0, 0, 1}, New Double() {1, 1, 4, 2, 3, 8})
        Dim w() As Double = {1, 2, 4, 1, 3, 2}
        Dim sumW As Double = w.Sum(), weightedMean As Double = 0.0
        For i As Integer = 0 To y.Length - 1 : weightedMean += w(i) * y(i) / sumW : Next
        Dim data(y.Length - 1, 0) As Double
        For i As Integer = 0 To y.Length - 1 : data(i, 0) = y(i) : Next
        Dim family As Family = If(familyName = "Negative Binomial", DirectCast(New NegativeBinomial(0.3), Family), FamilyUtils.createFamily(familyName))
        Dim link As Link = If(familyName = "Gaussian", DirectCast(New Identity(), Link), If(familyName = "Binomial", DirectCast(New Logit(), Link), DirectCast(New Log(), Link)))
        Dim offset As Double = If(withOffset, 0.25, 0.0)
        Dim model As New GLM(family, link)
        model.data(data, Offset:=Enumerable.Repeat(offset, y.Length).ToArray(), Weights:=w)
        model.settingInputs(0.05, 1000, 0.000000000001)
        model.Fit(1)
        Assert.IsTrue(model.Converged)
        Dim expectedBeta As Double = If(familyName = "Gaussian", weightedMean, If(familyName = "Binomial", Math.Log(weightedMean / (1 - weightedMean)), Math.Log(weightedMean))) - offset
        Dim variance As Double = 1.0, derivative As Double = 1.0
        Select Case familyName
            Case "Binomial" : variance = weightedMean * (1 - weightedMean) : derivative = variance
            Case "Poisson" : variance = weightedMean : derivative = weightedMean
            Case "Gamma" : variance = weightedMean ^ 2 : derivative = weightedMean
            Case "Negative Binomial" : variance = weightedMean + 0.3 * weightedMean ^ 2 : derivative = weightedMean
        End Select
        Dim expectedInvInformation As Double = variance / (sumW * derivative ^ 2)
        Dim scale As Double = 1.0
        If familyName = "Gaussian" OrElse familyName = "Gamma" Then
            scale = 0.0
            For i As Integer = 0 To y.Length - 1 : scale += w(i) * (y(i) - weightedMean) ^ 2 / variance / (y.Length - 1) : Next
        End If
        Dim expectedSE As Double = Math.Sqrt(scale * expectedInvInformation)
        Assert.AreEqual(expectedBeta, model.results.Coeffs_est(0), 0.00000001)
        Assert.AreEqual(expectedInvInformation, model.VarCovar(0, 0), 0.000000001)
        Assert.AreEqual(expectedSE, model.results.Coeffs_SEs(0), 0.000000001)
        Assert.AreEqual(expectedSE, model.results.Coeffs_SEsT(0), 0.000000001)
    End Sub

    Private Class ScaleTestGlm
        Inherits GLM
        Public Sub New(family As Family, link As Link, scale As String)
            MyBase.New(family, link)
            Me.pScaleEstimation = scale
        End Sub
    End Class

    <DataTestMethod>
    <DataRow("Gaussian", "Pearson chisq", False)>
    <DataRow("Gaussian", "Pearson chisq", True)>
    <DataRow("Gaussian", "Deviance", False)>
    <DataRow("Gaussian", "Deviance", True)>
    <DataRow("Gamma", "Pearson chisq", False)>
    <DataRow("Gamma", "Pearson chisq", True)>
    <DataRow("Gamma", "Deviance", False)>
    <DataRow("Gamma", "Deviance", True)>
    Public Sub ContinuousCoefficientScale_UsesPriorWeightsAndExistingRowDegreesOfFreedom(familyName As String, scale As String, hasZeroWeight As Boolean)
        Dim y() As Double = {1, 1, 4, 2, 3, 8}, w() As Double = {1, 2, 4, 1, 3, 2}
        If hasZeroWeight Then w(0) = 0.0
        Dim mean As Double = 0.0, totalWeight As Double = w.Sum()
        For i As Integer = 0 To 5 : mean += w(i) * y(i) / totalWeight : Next
        Dim data(5, 0) As Double
        For i As Integer = 0 To 5 : data(i, 0) = y(i) : Next
        Dim link As Link = If(familyName = "Gaussian", DirectCast(New Identity(), Link), DirectCast(New Log(), Link))
        Dim model As New ScaleTestGlm(FamilyUtils.createFamily(familyName), link, scale)
        model.data(data, Weights:=w)
        model.settingInputs(0.05, 1000, 0.000000000001)
        model.Fit(1)
        Dim dispersion As Double = 0.0
        For i As Integer = 0 To 5
            Dim contribution As Double
            If familyName = "Gaussian" Then
                contribution = (y(i) - mean) ^ 2
            ElseIf scale = "Pearson chisq" Then
                contribution = (y(i) - mean) ^ 2 / mean ^ 2
            Else
                contribution = 2.0 * ((y(i) - mean) / mean - Math.Log(y(i) / mean))
            End If
            dispersion += w(i) * contribution / 5.0
        Next
        Assert.IsTrue(model.Converged)
        Assert.AreEqual(Math.Sqrt(dispersion / totalWeight), model.results.Coeffs_SEs(0), 0.000000001)
        Assert.AreEqual(5, model.DFresid, "Existing n-p includes zero-weight rows; R drop-zero df is a separate convention.")
    End Sub
End Class
