Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ModelReportProjectionPrecisionTests
    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub NormalReportRoutesPreserveTinyProbabilitiesTypesNamesAndUnchangedFields(cultureName As String)
        Dim prior = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            Dim beta As Double() = {0.0R, 1.96R, 8.0R, -12.0R, 20.0R, 37.0R, 38.4R, 38.5R, 38.6R, Double.NaN, Double.PositiveInfinity}
            Dim se(beta.Length - 1) As Double, names(beta.Length - 1) As String
            For i As Integer = 0 To beta.Length - 1 : se(i) = 1.0R : names(i) = "Ž α row " & (41 + i * 7).ToString(CultureInfo.InvariantCulture) : Next
            Dim source As New LMresult With {.Coeffs_est = beta, .Coeffs_SEs = se, .bIntercept = False, .varNames = names}
            Dim probabilities = source.Coeffs_PvaluesZ
            Dim summaries As New List(Of Object(,)) From {
                UdfRegressionFamilyReportPreparation.BuildGlmCoefficientTable(beta, se, names, True, 0.05R, False),
                UdfCoxGeeReportPreparation.BuildGeeSummaryTable(beta, se, names, True, 0.05R, False),
                UdfExtendedModelReports.BuildMultinomialSummary(source, names, beta.Length, True, 0.05R, Function(value) CType(value, Object)),
                UdfExtendedModelReports.BuildOrdinalSummary(source, names, beta.Length, True, 0.05R, Function(value) CType(value, Object))}
            For Each summary As Object(,) In summaries
                Assert.AreEqual(beta.Length + 1, summary.GetLength(0))
                For i As Integer = 0 To beta.Length - 1
                    Assert.AreEqual(names(i), summary(i + 1, 0))
                    Assert.IsInstanceOfType(summary(i + 1, 2), GetType(Double))
                    Assert.AreEqual(BitConverter.DoubleToInt64Bits(beta(i)), BitConverter.DoubleToInt64Bits(DirectCast(summary(i + 1, 2), Double)))
                    Assert.AreEqual(1.0R, DirectCast(summary(i + 1, 3), Double))
                    Assert.AreEqual(BitConverter.DoubleToInt64Bits(probabilities(i)), BitConverter.DoubleToInt64Bits(DirectCast(summary(i + 1, 5), Double)))
                Next
            Next
            Dim covariance(beta.Length - 1, beta.Length - 1) As Double
            For i As Integer = 0 To beta.Length - 1 : covariance(i, i) = 1.0R : Next
            Dim cox As New CoxResult With {.Coefficients = beta, .VarCov = covariance}
            Dim coxTable = UdfCoxGeeReportPreparation.BuildCoxSummaryTable(True, beta.Length, names, cox, False, 2.0R, "95%", Function(value) CType(value, Object))
            Dim zip As New List(Of Object())
            UdfExtendedModelReports.AppendZipSummaryRows(zip, "Count Ž", names, beta, se, False, 0.05R)
            For i As Integer = 0 To beta.Length - 1
                Assert.AreEqual(names(i), coxTable(i + 1, 0))
                Assert.AreEqual(names(i), zip(i)(1))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(probabilities(i)), BitConverter.DoubleToInt64Bits(DirectCast(coxTable(i + 1, 4), Double)))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(probabilities(i)), BitConverter.DoubleToInt64Bits(DirectCast(zip(i)(6), Double)))
            Next
            Dim unavailable = UdfRegressionFamilyReportPreparation.BuildGlmCoefficientTable({12.0R}, {0.0R}, {"unavailable Ž"}, False, 0.05R, False)
            Assert.IsTrue(Double.IsNaN(DirectCast(unavailable(0, 5), Double)))
            Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(probabilities(8)))
            Assert.IsTrue(Double.IsNaN(probabilities(9)))
        Finally
            CultureInfo.CurrentCulture = prior
        End Try
    End Sub
End Class
