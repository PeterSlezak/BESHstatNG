Option Strict On
Option Explicit On
Imports BESHStatNG.Core

Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ScientificExactCorrectionTests
    <DataTestMethod>
    <DataRow(0, 0, 1.0)>
    <DataRow(2, 2, 1.0)>
    <DataRow(3, 2, 1.0)>
    <DataRow(4, 0, 0.125)>
    <DataRow(0, 4, 0.125)>
    <DataRow(5, 1, 0.21875)>
    Public Sub SignProbability_IsBoundedAndExact(positive As Integer, negative As Integer, expected As Double)
        ' Zero differences are deliberately interspersed, including the all-zero sample.
        Dim pairs(positive + negative + 1, 1) As Double
        For i As Integer = 0 To positive - 1 : pairs(i, 0) = 1.0 : Next
        For i As Integer = positive To positive + negative - 1 : pairs(i, 0) = -1.0 : Next
        Dim model As New WilcoxonTest(pairs, "synthetic-a", "synthetic-b")
        model.Compute()
        Assert.AreEqual(expected, model.signTest().Pvalue, 0.000000000001)
    End Sub

    <TestMethod>
    Public Sub ImageExtraction_EquicorrelationMatchesProjectionIdentity()
        Dim r(3, 3) As Double
        For i As Integer = 0 To 3
            For j As Integer = 0 To 3 : r(i, j) = If(i = j, 1.0, 0.5) : Next
        Next
        Dim extracted = FactorAnalysisAdvancedExtraction.ExtractImageFactors(r, r, 1, epsilon:=0.000000000001)
        Assert.AreEqual(15.0 / 4.0, extracted.ExtractionEigenvalues(0), 0.0000000001)
        For i As Integer = 0 To 3
            Assert.AreEqual(15.0 / 16.0, extracted.Loadings(i, 0) ^ 2, 0.0000000001)
            Assert.AreEqual(15.0 / 16.0, extracted.Communalities(i), 0.0000000001)
            Assert.AreEqual(1.0 / 16.0, extracted.Uniquenesses(i), 0.0000000001)
            For j As Integer = 0 To 3
                Assert.AreEqual(If(i = j, 1.0, 11.0 / 12.0), extracted.CorrelationScaleWorkingMatrix(i, j), 0.0000000001)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub ToeplitzPacf_SecondLagMatchesYuleWalkerIdentity()
        Dim x(2, 0) As Double
        For i As Integer = 0 To 2 : x(i, 0) = 1.0 : Next
        Dim data = MixedModelBlockData.FromArrays(New Double() {1, 2, 3}, x, New Object() {"synthetic", "synthetic", "synthetic"}, Nothing, New Double() {1, 2, 3}, True)
        Dim a As Double = 0.4, b As Double = -0.2
        Dim theta = New Double() {Math.Log(2.0), 0.5 * Math.Log((1 + a) / (1 - a)), 0.5 * Math.Log((1 + b) / (1 - b))}
        Dim r = (New ToeplitzR()).BuildRi(theta, data.GetBlock(0), data)
        Assert.AreEqual(2.0 * a, r(0, 1), 0.000000000001)
        Assert.AreEqual(2.0 * (a * a + b * (1.0 - a * a)), r(0, 2), 0.000000000001)
    End Sub
End Class
