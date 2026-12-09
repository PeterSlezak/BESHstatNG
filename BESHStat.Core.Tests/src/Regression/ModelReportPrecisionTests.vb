Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ModelReportPrecisionTests
    <DataTestMethod>
    <DataRow(0.0R, 1.0R)>
    <DataRow(1.96R, 0.049995790296440856R)>
    <DataRow(8.0R, 1.2441921148543569E-15R)>
    <DataRow(12.0R, 3.5529642241553580E-33R)>
    <DataRow(20.0R, 5.5072482372124675E-89R)>
    <DataRow(37.0R, 1.1451142445049154E-299R)>
    Public Sub NormalCoefficientTailMatchesIndependentReferenceAndExactReportProjection(z As Double, expected As Double)
        ' Independent 100-digit Mills continued fraction and base-R ordinary tails.
        ' Retain the established 2e-13 relative normal-tail accuracy budget.
        Dim result As New LMresult With {.Coeffs_est = {z, -z}, .Coeffs_SEs = {1.0R, 1.0R},
            .bIntercept = False, .varNames = {"positive Ž", "negative α"}}
        Dim probabilities = result.Coeffs_PvaluesZ
        Assert.IsTrue(probabilities(0) > 0.0R)
        Assert.AreEqual(expected, probabilities(0), expected * 0.0000000000002R)
        Assert.AreEqual(expected < 0.05R, probabilities(0) < 0.05R)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(probabilities(0)), BitConverter.DoubleToInt64Bits(probabilities(1)))
        Dim direct = Global.BESHStatNG.Core.distributions.Erfc(Math.Abs(z) / Math.Sqrt(2.0R))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(direct), BitConverter.DoubleToInt64Bits(probabilities(0)))
        Dim raw = result.CoeffsZ_vals, printed = result.CoeffsZ_toPrint.returnSelf()
        For i As Integer = 0 To 1
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(probabilities(i)), BitConverter.DoubleToInt64Bits(raw(i, 3)))
            Assert.IsInstanceOfType(printed(i + 1, 4), GetType(Double))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(probabilities(i)), BitConverter.DoubleToInt64Bits(DirectCast(printed(i + 1, 4), Double)))
            Assert.AreEqual(result.Coeffs_est(i), DirectCast(printed(i + 1, 1), Double))
        Next
    End Sub

    <DataTestMethod>
    <DataRow(38.4R, 27L)>
    <DataRow(38.5R, 1L)>
    <DataRow(38.6R, 0L)>
    Public Sub NormalCoefficientSubnormalQuantumAndUnderflowMatchIndependentBounds(z As Double, expectedBits As Long)
        Dim result As New LMresult With {.Coeffs_est = {z, -z}, .Coeffs_SEs = {1.0R, 1.0R}}
        For Each value In result.Coeffs_PvaluesZ
            Assert.AreEqual(expectedBits, BitConverter.DoubleToInt64Bits(value))
        Next
    End Sub

    <TestMethod>
    Public Sub NormalCoefficientUndefinedAndInfiniteStatisticsRemainDistinct()
        Dim result As New LMresult With {.Coeffs_est = {Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity}, .Coeffs_SEs = {1.0R, 1.0R, 1.0R}}
        Dim values = result.Coeffs_PvaluesZ
        Assert.IsTrue(Double.IsNaN(values(0)))
        Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(values(1)))
        Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(values(2)))
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub BinomialExponentiationLabelsPreserveNumbersAndLogitInterpretation(cultureName As String)
        Dim prior = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            For Each link As Link In New Link() {New Logit(), New Probit(), New Identity()}
                Dim result As New LMresult With {.Coeffs_est = {0.0R, 0.25R}, .Coeffs_SEs = {1.0R, 0.5R}, .bIntercept = True,
                    .varNames = {"Variable", "dose Ž"}, .ModelTableLabels = {"Family"}, .ModelTableVals = New Object(,) {{"Binomial", "", ""}}}
                Dim model As New GLM(New Binomial(), link) With {.results = result, .bHosmerLemeshow = False}
                model.p = 2 : model.pbIntercept = True
                Dim original = result.ParameterOdds
                Dim table = model.wrapResults()(3), cells = table.returnSelf()
                Assert.AreEqual(If(TypeOf link Is Logit, "OR", "exp(coefficient)"), cells(0, 1))
                Assert.AreEqual(If(TypeOf link Is Logit, 0, 1), table.FootersCount)
                For column As Integer = 0 To 4
                    Assert.AreEqual(original(0, column), cells(1, column + 1), "Exponentiated body column " & column.ToString(CultureInfo.InvariantCulture))
                Next
                If Not TypeOf link Is Logit Then StringAssert.Contains(CStr(cells(cells.GetLength(0) - 1, 0)), "not an odds ratio")
            Next
        Finally
            CultureInfo.CurrentCulture = prior
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("Gaussian", True)>
    <DataRow("Gaussian", False)>
    <DataRow("NB2", True)>
    <DataRow("NB2-nonunit", True)>
    Public Sub ActualModelTraceUsesProducerNamesAndPreservesEveryNumericCell(modelKind As String, includeIntercept As Boolean)
        Dim isNb As Boolean = modelKind.StartsWith("NB2", StringComparison.Ordinal)
        Dim input = If(isNb, OriginalNbInput(), PriorWeightedGlmReferenceTests.Data("glm_gaussian_full.csv"))
        Dim fit As GLM = If(isNb, DirectCast(New GLM_NB(New Log()), GLM), New GLM(New Gaussian(), New Identity()))
        fit.setVarNames({"response", "x1 Ž", "x2 α"})
        fit.settingInputs(0.05R, 200, 0.000000000001R)
        fit.bIterationDetails = True
        fit.bHosmerLemeshow = False
        Dim ids = Enumerable.Range(0, input.GetLength(0)).Select(Function(i) 41 + i * 7).ToArray()
        Dim weights = Enumerable.Range(0, input.GetLength(0)).Select(Function(i) If(modelKind = "NB2-nonunit", 1.0R + (i Mod 2), 1.0R)).ToArray()
        fit.data(input, ids, New Double(input.GetLength(0) - 1) {}, weights)
        ' The NB2 fit is deliberately invoked through its existing GLM dispatch.
        fit.Fit(If(includeIntercept, 1, 0), False)
        Assert.IsTrue(fit.HasReportData)
        Dim source = DirectCast(fit.pItInfo.Clone(), Double(,))
        Dim coefficients = DirectCast(fit.results.Coeffs_est.Clone(), Double())
        Dim reports = fit.wrapResults(), trace = reports(2).returnSelf()
        Assert.AreEqual(source.GetLength(0) + 1, trace.GetLength(0))
        Assert.AreEqual(source.GetLength(1) + 1, trace.GetLength(1))
        For row As Integer = 0 To source.GetLength(0) - 1
            For column As Integer = 0 To source.GetLength(1) - 1
                Assert.IsInstanceOfType(trace(row + 1, column + 1), GetType(Double))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(source(row, column)), BitConverter.DoubleToInt64Bits(DirectCast(trace(row + 1, column + 1), Double)))
            Next
        Next
        Assert.AreEqual(If(includeIntercept, "Intercept", "x1 Ž"), trace(1, 0))
        Assert.AreEqual("x2 α", trace(fit.p, 0))
        If isNb Then
            Assert.AreEqual("Selected profile", trace(0, 1))
            Assert.AreEqual("Dispersion alpha", trace(fit.p + 1, 0))
            Assert.AreEqual("Unweighted log likelihood at selected profile", trace(fit.p + 2, 0))
            Assert.AreEqual("Maximum normalized joint score", trace(fit.p + 3, 0))
            Assert.AreEqual(1, source.GetLength(1))
            Assert.IsTrue(Double.IsNaN(fit.AICc))
            CollectionAssert.Contains(fit.results.ModelTableLabels, "AICc unavailable (NB2 correction unestablished)")
            Assert.AreEqual(fit.LogLikelihoodUnscaled, source(fit.p + 1, 0))
            If modelKind = "NB2-nonunit" Then
                Assert.AreNotEqual(source(fit.p + 1, 0), DirectCast(fit.results.ModelTableVals(4, 0), Double))
                CollectionAssert.Contains(fit.results.ModelTableLabels, "Weighted log likelihood (sum w log full NB2 mass)")
            End If
        Else
            Assert.AreEqual("Iteration 1", trace(0, 1))
            Assert.AreEqual("Unweighted deviance", trace(fit.p + 1, 0))
            Assert.AreEqual("Absolute objective deviance change", trace(fit.p + 2, 0))
            CollectionAssert.Contains(fit.results.ModelTableLabels, "Absolute objective deviance change")
            CollectionAssert.Contains(fit.results.ModelTableLabels, "Pseudo R² (deviance ratio)")
        End If
        CollectionAssert.AreEqual(coefficients, fit.results.Coeffs_est)
        CollectionAssert.AreEqual(ids, fit.pRowNums)
    End Sub

    Private Shared Function OriginalNbInput() As Double(,)
        Dim directory As New DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory)
        While directory IsNot Nothing
            Dim path = IO.Path.Combine(directory.FullName, "BESHStat.Core.Tests", "TestData", "glm_nb2_full.csv")
            If File.Exists(path) Then
                Dim lines = File.ReadAllLines(path)
                Assert.AreEqual(81, lines.Length, "The unchanged original80-row NB2 input is required.")
                Dim data(79, 2) As Double
                For i As Integer = 0 To 79
                    Dim cells = lines(i + 1).Split(","c)
                    For j As Integer = 0 To 2 : data(i, j) = Double.Parse(cells(j + 1), CultureInfo.InvariantCulture) : Next
                Next
                Return data
            End If
            directory = directory.Parent
        End While
        Throw New FileNotFoundException("Original glm_nb2_full.csv is required; no substitute reference is created.")
    End Function
End Class
