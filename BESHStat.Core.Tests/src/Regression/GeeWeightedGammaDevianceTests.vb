Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeWeightedGammaDevianceTests
    Public Property TestContext As TestContext
    Private Shared Function Example(intercept As Boolean, weighted As Boolean) As GEE
        Dim differences() As Double = {Math.Pow(2.0, -20), 0.125R, 0.0625R, 0.09375R}, data(7, If(intercept, 0, 1)) As Double
        For row As Integer = 0 To 7
            data(row, 0) = 1.5R + If(row Mod 2 = 0, -differences(row \ 2), differences(row \ 2))
            If Not intercept Then data(row, 1) = 1.0
        Next
        Dim model As New GEE(New Gamma(), New Identity(), New Independence(), "Naive")
        model.SetDataWithDesign(data, {"A", "A", "B", "B", "C", "C", "D", "D"}, intercept, {3, 7, 11, 15, 19, 23, 27, 31}, Weights:=If(weighted, New Double() {1, 1, 2, 2, 4, 4, 8, 8}, Nothing))
        model.setVarNames(If(intercept, New String() {"y"}, New String() {"y", "explicit constant"}), "cluster")
        model.settingInputs(0.05, 1000, 0.0000000000001R, False) : model.bComputeResiduals = True : model.Fit(False)
        Assert.AreEqual("True", Convert.ToString(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Converged?"), 0), CultureInfo.InvariantCulture))
        Return model
    End Function
    Private Sub Check(field As String, expected As Double, actual As Double, absolute As Double, relative As Double)
        Dim errorValue As Double = Math.Abs(expected - actual), allowed As Double = absolute + relative * Math.Abs(expected)
        TestContext.WriteLine("GAMMA_DEVIANCE_FIELD|{0}|expected={1:R}|actual={2:R}|error={3:R}|budget={4:R}", field, expected, actual, errorValue, allowed)
        Assert.IsTrue(Not Double.IsNaN(actual) AndAlso Not Double.IsInfinity(actual) AndAlso errorValue <= allowed, field)
    End Sub

    'Independent Decimal90 freeze c6342e2c78bb76dac71580f1b149ee5fd2abf131e55002573e0f92e2e04fdbea.
    'Paired dyadic responses and within-pair weights make beta=2 and phi=2^-52
    'exact. The residual expectation is the unchanged Gamma deviance integral.
    <DataTestMethod, DataRow(True), DataRow(False)>
    Public Sub WeightedNearEqualityGammaScaledDevianceMatchesIndependentIntegral(intercept As Boolean)
        Dim model As GEE = Example(intercept, True), phi As Double = 0.0034722222222491701R
        Check("beta", 1.5, model.results.Coeffs_est(0), 0.000000000001R, 0.0)
        Check("phi", phi, Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Scale"), 0), CultureInfo.InvariantCulture), 1.0E-30R, 1.0E-12R)
        Check("covModel", 0.0014756944444558973R, model.GetParameterCovarianceMatrix("Naive")(0, 0), 1.0E-30R, 1.0E-12R)
        Dim expected() As Double = {-1.0789595505360726e-05R, 1.0789590932134976e-05R, -1.4555250413545977R, 1.3767354066879767R, -0.71717355306959218R, 0.69751785377097653R, -1.0835996378884047R, 1.0393352845569841R}
        For row As Integer = 0 To 7
            Check("scaledDeviance[" & row & "]", expected(row), model.ScaledDevianceResiduals(row), 0.0000000001R, 0.000000001R)
            Check("rawDeviance[" & row & "]", expected(row) * Math.Sqrt(phi), model.DevianceResiduals(row), 0.0000000001R, 0.000000001R)
        Next
        model.Residuals(useWeights:=True, scaleResiduals:=False)
        Dim weights() As Double = {1, 1, 2, 2, 4, 4, 8, 8}
        For row As Integer = 0 To 7
            Check("weightedDeviance[" & row & "]", expected(row) * Math.Sqrt(phi * weights(row)), model.DevianceResiduals(row), 0.0000000001R, 0.000000001R)
        Next
    End Sub

    <DataTestMethod, DataRow(True), DataRow(False)>
    Public Sub UnitGammaResidualArithmeticKeepsItsAcceptedFamilyPrimitive(intercept As Boolean)
        Dim model As GEE = Example(intercept, False), family As New Gamma(), means() As Double = model.PredictedResponsesInInputOrder, observed() As Double = model.ObservedResponses
        Dim phi As Double = Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Scale"), 0), CultureInfo.InvariantCulture)
        For row As Integer = 0 To 7
            'This is an exact compatibility check of the accepted unit route,
            'not an independent numerical oracle for cancellation-prone arithmetic.
            Dim deviance As Double = family.residDev_(observed(row), means(row)), raw As Double = Math.Sign(observed(row) - means(row)) * Math.Sqrt(Math.Max(deviance, 0.0))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(raw), BitConverter.DoubleToInt64Bits(model.DevianceResiduals(row)))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(raw / Math.Sqrt(phi)), BitConverter.DoubleToInt64Bits(model.ScaledDevianceResiduals(row)))
        Next
    End Sub
End Class
