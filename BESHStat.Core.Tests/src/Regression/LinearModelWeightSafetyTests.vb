Option Strict On

Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class LinearModelWeightSafetyTests
    Private Shared ReadOnly Rows As Integer() = {12, 14, 17, 21, 28, 31}
    Private Shared ReadOnly Labels As String() = {"y", "x"}
    Private Shared ReadOnly AuxiliaryNames As String() = {"z"}

    <DataTestMethod>
    <DataRow(0.0R)>
    <DataRow(-1.0R)>
    <DataRow(Double.PositiveInfinity)>
    <DataRow(Double.NaN)>
    Public Sub SuppliedInvalidWeightIdentifiesSourceRow(value As Double)
        Dim supplied = {1.0R, 1.0R, value, 1.0R, 1.0R, 1.0R}
        Dim issue = Assert.ThrowsException(Of ArgumentException)(Sub()
            LinearModel.PrepareWeights(Observations(), Labels, Rows, True, Nothing, supplied, LinearModelWeightMethod.Supplied,
                LinearModelWeightScaling.Original)
        End Sub)
        StringAssert.Contains(issue.Message, "17")
    End Sub

    <DataTestMethod>
    <DataRow(0.0R)>
    <DataRow(1.0E-15R)>
    Public Sub LogVarianceRefusesNumericallyUnresolvedResiduals(perturbation As Double)
        Dim data = Observations()
        For i = 0 To Rows.Length - 1
            data(i, 0) = 2.0R * data(i, 1) + 3.0R
        Next
        data(0, 0) += perturbation
        Dim issue = Assert.ThrowsException(Of ArgumentException)(Sub()
            LinearModel.PrepareWeights(data, Labels, Rows, True, Nothing, Nothing, LinearModelWeightMethod.LogVariance,
                LinearModelWeightScaling.MeanOne, {{1.0R}, {2.0R}, {3.0R}, {4.0R}, {5.0R}, {6.0R}}, AuxiliaryNames)
        End Sub)
        StringAssert.Contains(issue.Message, "nonzero initial residual")
        StringAssert.Contains(issue.Message, "12")
        StringAssert.Contains(issue.Message, "31")
    End Sub

    <DataTestMethod>
    <DataRow(LinearModelWeightMethod.AbsoluteResidualSd)>
    <DataRow(LinearModelWeightMethod.SquaredResidualVariance)>
    Public Sub NonpositiveAuxiliaryPredictionRefusesFinalFit(method As LinearModelWeightMethod)
        Dim issue = Assert.ThrowsException(Of ArgumentException)(Sub()
            LinearModel.PrepareWeights(Observations(), Labels, Rows, True, Nothing, Nothing, method,
                LinearModelWeightScaling.MeanOne, {{-1.0R}, {0.0R}, {3.0R}, {4.0R}, {5.0R}, {6.0R}}, AuxiliaryNames, False)
        End Sub)
        StringAssert.Contains(issue.Message, "12, 14")
    End Sub

    <TestMethod>
    Public Sub SquaredFittedRejectsZeroAndAllowsNegativeFittedResponses()
        Dim data = Observations()
        Dim issue = Assert.ThrowsException(Of ArgumentException)(Sub()
            LinearModel.PrepareWeights(data, Labels, Rows, False, Nothing, Nothing, LinearModelWeightMethod.SquaredFittedResponse,
                LinearModelWeightScaling.MeanOne)
        End Sub)
        StringAssert.Contains(issue.Message, "12")
        For i = 0 To Rows.Length - 1
            data(i, 0) = -data(i, 0)
        Next
        Dim weights = LinearModel.PrepareWeights(data, Labels, Rows, True, Nothing, Nothing,
            LinearModelWeightMethod.SquaredFittedResponse, LinearModelWeightScaling.MeanOne)
        Assert.IsTrue(weights.InitialFitted.All(Function(fitted) fitted < 0))
        Assert.AreEqual(6.0R, weights.AppliedWeights.Sum(), 1.0E-12R)
    End Sub

    <DataTestMethod>
    <DataRow(LinearModelCovariance.HC2)>
    <DataRow(LinearModelCovariance.HC3)>
    Public Sub UnitLeverageOnlyWithholdsInference(method As LinearModelCovariance)
        Dim data = Observations()
        For i = 0 To Rows.Length - 1
            data(i, 1) = If(i = 2, 1.0R, 0.0R)
        Next
        Dim fit As New LinearModel With {.CoefficientCovariance = method, .bComputeResiduals = False, .bReturnCov = False}
        fit.Data(data, Labels, Rows)
        fit.Fit()
        StringAssert.Contains(fit.RobustInferenceDiagnostic, "17")
        Assert.IsTrue(fit.results.Coeffs_SEsT.All(AddressOf Double.IsNaN))
        Assert.IsTrue(fit.results.Coeffs_est.All(Function(value) Not Double.IsNaN(value)))
        Assert.IsNull(fit.Covariance)
        fit.bReturnCov = True
        fit.Fit()
        Dim cov = fit.wrapResults().Last().ToOutputModel()
        Dim first = cov.TitleRows + cov.HeaderTopRows
        Assert.IsNull(cov.Values(first, cov.HeaderLeftColumns))
    End Sub

    <TestMethod>
    Public Sub MeanOneCanRepresentWeightsWhenRawCannotBeDisplayed()
        Dim data = Observations()
        For i = 0 To Rows.Length - 1
            data(i, 0) *= 1.0E-180R
        Next
        Dim weights = LinearModel.PrepareWeights(data, Labels, Rows, True, Nothing, Nothing,
            LinearModelWeightMethod.SquaredFittedResponse, LinearModelWeightScaling.MeanOne)
        Assert.IsTrue(weights.RawWeights.All(AddressOf Double.IsNaN))
        Assert.IsTrue(weights.AppliedWeights.All(Function(value) value > 0.0R))
        Assert.AreEqual(6.0R, weights.AppliedWeights.Sum(), 1.0E-12R)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            LinearModel.PrepareWeights(data, Labels, Rows, True, Nothing, Nothing,
                LinearModelWeightMethod.SquaredFittedResponse, LinearModelWeightScaling.Original)
        End Sub)
    End Sub

    <TestMethod>
    Public Sub RequestCancellationPrecedesAuxiliaryAndFinalFits()
        Using scope = CoreServices.Regression.UseRequestCancellation(New CancellationToken(True))
            Assert.ThrowsException(Of OperationCanceledException)(Sub()
                LinearModel.PrepareWeights(Observations(), Labels, Rows, True, Nothing, Nothing,
                    LinearModelWeightMethod.SquaredFittedResponse, LinearModelWeightScaling.MeanOne)
            End Sub)
        End Using
    End Sub

    <TestMethod>
    Public Sub SuppliedWeightRescalingPreservesNoInterceptCoefficientAndHc3()
        Dim data = Observations()
        Dim scale = 16.0R
        Dim supplied = Enumerable.Range(1, Rows.Length).Select(Function(i) CDbl(i)).ToArray()
        Dim baseline As New LinearModel With {.CoefficientCovariance = LinearModelCovariance.HC3}
        Dim rescaled As New LinearModel With {.CoefficientCovariance = LinearModelCovariance.HC3}
        baseline.Data(data, Labels, Rows, supplied)
        rescaled.Data(data, Labels, Rows, supplied.Select(Function(weight) scale * weight).ToArray())
        baseline.Fit(False)
        rescaled.Fit(False)
        Assert.IsNull(baseline.RobustInferenceDiagnostic)
        Assert.IsNull(rescaled.RobustInferenceDiagnostic)
        Assert.AreEqual(1, baseline.results.Coeffs_est.Length)
        Assert.AreEqual(baseline.results.Coeffs_est(0), rescaled.results.Coeffs_est(0), 1.0E-12R)
        Assert.AreEqual(baseline.results.Coeffs_SEsT(0), rescaled.results.Coeffs_SEsT(0), 1.0E-12R)
        Assert.AreEqual(baseline.results.dfResid, rescaled.results.dfResid)
        Dim originalSse = baseline.WeightedResiduals().Sum(Function(r) r * r)
        Dim scaledSse = rescaled.WeightedResiduals().Sum(Function(r) r * r)
        Assert.AreEqual(scale * originalSse, scaledSse, 1.0E-10R)
        Assert.AreEqual(Math.Sqrt(scale) * Math.Sqrt(originalSse / baseline.results.dfResid),
                        Math.Sqrt(scaledSse / rescaled.results.dfResid), 1.0E-12R)
        Dim auxiliary = {{1.0R}, {2.0R}, {3.0R}, {4.0R}, {5.0R}, {6.0R}}
        Dim weights = LinearModel.PrepareWeights(data, Labels, Rows, False, Nothing, Nothing,
            LinearModelWeightMethod.AbsoluteResidualSd, LinearModelWeightScaling.MeanOne, auxiliary, AuxiliaryNames, True)
        Assert.IsTrue(weights.AuxiliaryIntercept.Value)
        Assert.AreEqual(0.0R, weights.InitialFitted(0), 1.0E-12R)
    End Sub

    Private Shared Function Observations() As Double(,)
        Return {{3.0R, 0.0R}, {5.0R, 1.0R}, {4.0R, 2.0R}, {10.0R, 3.0R}, {9.0R, 4.0R}, {13.0R, 5.0R}}
    End Function
End Class
