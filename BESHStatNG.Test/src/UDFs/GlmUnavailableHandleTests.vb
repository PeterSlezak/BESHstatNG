Option Explicit On
Option Strict On

Imports System
Imports System.Collections
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.WorksheetFunctions
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GlmUnavailableHandleTests
    <DataTestMethod>
    <DataRow("Logit", "en-US")><DataRow("Logit", "sk-SK")>
    <DataRow("Probit", "en-US")><DataRow("Probit", "sk-SK")>
    Public Sub NarrowGapAndTranslatedBoundaryNeverPublishWorksheetHandles(link As String, culture As String)
        Dim original = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim outcomes As Object(,) = {{0.0R}, {0.0R}, {1.0R}, {1.0R}}
            Dim gap As Object(,) = {{-1.0R}, {0.0R}, {1.0E-12R}, {1.0R}}
            Dim boundary As Object(,) = {{1.0R}, {3.0R}, {3.0R}, {5.0R}}
            Dim separated = GlmUDFs.GLM_FIT(outcomes, gap, "x", "Binomial", link, includeIntercept:=True)
            Dim quasi = GlmUDFs.GLM_FIT(outcomes, boundary, "x", "Binomial", link, includeIntercept:=True)
            Assert.AreEqual("Complete separation: a finite binomial maximum-likelihood estimate does not exist.", separated)
            StringAssert.StartsWith(CStr(quasi), "Quasi-complete separation")
            For Each response In {separated, quasi}
                Assert.AreEqual(ExcelError.ExcelErrorNA, GlmUDFs.GLM_SUMMARY(response))
                Assert.AreEqual(ExcelError.ExcelErrorNA, GlmUDFs.GLM_TESTS(response))
                Assert.AreEqual(ExcelError.ExcelErrorNA, GlmUDFs.GLM_RESID(response))
            Next
        Finally
            CultureInfo.CurrentCulture = original
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("", True)><DataRow("sk-SK", True)><DataRow("", False)><DataRow("sk-SK", False)>
    Public Sub FailedPayloadDoesNotPublishHandleButCurrentPartialPayloadRemainsAvailable(culture As String, constant As Boolean)
        Dim saved = CultureInfo.CurrentCulture
        Dim cache = DirectCast(GetType(GlmUDFs).GetField("_glmCache", BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing), IDictionary)
        Dim initialCount = cache.Count, originalKeys = cache.Keys.Cast(Of Object)().ToArray()
        Dim ownedHandle As String = Nothing
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim y(23, 0), x(23, 0) As Object
            For i = 0 To 23
                Dim xi = CDbl(i) - 11.5R
                x(i, 0) = xi
                y(i, 0) = If(constant, 1.0R, If(xi < 0, 0.0R, 1.0R))
            Next
            Dim fitted = GlmUDFs.GLM_FIT(y, x, "x", "Binomial", "Logit", includeIntercept:=True,
                maxIter:=1, tol:=0.00000000000001R, alpha:=0.1R)
            Assert.AreEqual("Complete separation: a finite binomial maximum-likelihood estimate does not exist.", fitted)
            Assert.AreEqual(initialCount, cache.Count, "A separated fit must not publish a worksheet handle.")
            Assert.AreEqual(ExcelError.ExcelErrorNA, GlmUDFs.GLM_SUMMARY(fitted))
            Assert.AreEqual(ExcelError.ExcelErrorNA, GlmUDFs.GLM_TESTS(fitted))
            Assert.AreEqual(ExcelError.ExcelErrorNA, GlmUDFs.GLM_RESID(fitted))
            If constant Then Return

            ' The partial-payload contract still applies to an ordinary fit that
            ' produces a report under the existing Gaussian/log iteration policy.
            For i = 0 To 23
                Dim xi = CDbl(x(i, 0))
                y(i, 0) = Math.Exp(0.65R + 0.07R * xi) + 0.3R * Math.Sin(1.1R * i)
            Next
            fitted = GlmUDFs.GLM_FIT(y, x, "x", "Gaussian", "Log", includeIntercept:=True,
                maxIter:=1, tol:=0.00000000000001R, alpha:=0.1R)
            ownedHandle = TryCast(fitted, String)
            Assert.IsNotNull(ownedHandle)
            Assert.IsTrue(ownedHandle.StartsWith("GLM:", StringComparison.Ordinal), ownedHandle)
            Assert.AreEqual(initialCount + 1, cache.Count)
            Dim entry = cache(ownedHandle)
            Dim model = DirectCast(entry.GetType().GetProperty("Model").GetValue(entry, Nothing), GLM)
            Assert.IsFalse(model.Converged, "The deliberately limited ordinary fit has not qualified convergence.")
            Assert.IsTrue(model.HasReportData, "A legitimately completed current partial payload remains queryable.")
            Dim summary = DirectCast(GlmUDFs.GLM_SUMMARY(ownedHandle), Object(,))
            Assert.AreEqual(3, summary.GetLength(0))
            Assert.AreEqual(8, summary.GetLength(1))
            Assert.AreEqual("90% CI Lower", summary(0, 6))
            For j = 0 To 1
                Assert.IsFalse(Double.IsNaN(model.results.Coeffs_est(j)) OrElse Double.IsInfinity(model.results.Coeffs_est(j)))
                Assert.IsTrue(model.results.Coeffs_SEs(j) > 0)
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(model.results.Coeffs_est(j)), BitConverter.DoubleToInt64Bits(CDbl(summary(j + 1, 2))))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(model.results.Coeffs_SEs(j)), BitConverter.DoubleToInt64Bits(CDbl(summary(j + 1, 3))))
            Next
            Dim tests = DirectCast(GlmUDFs.GLM_TESTS(ownedHandle), Object(,))
            Assert.IsTrue(tests.Cast(Of Object)().Any(Function(v) Convert.ToString(v, CultureInfo.InvariantCulture) = "Converged?"))
            Dim residual = DirectCast(GlmUDFs.GLM_RESID(ownedHandle, "all"), Object(,))
            Assert.AreEqual(25, residual.GetLength(0))
            Assert.AreEqual(7, residual.GetLength(1))
            Dim means = model.PredictedResponses
            For i = 0 To 23
                Assert.AreEqual(CDbl(y(i, 0)) - means(i), CDbl(residual(i + 1, 0)), 0.00000000000001R, "physical input row " & (i + 1).ToString(CultureInfo.InvariantCulture))
                Assert.AreEqual(CDbl(y(i, 0)), model.ObservedResponses(i))
            Next
            summary(1, 2) = -999.0R : residual(1, 0) = -999.0R
            Assert.AreEqual(model.results.Coeffs_est(0), CDbl(DirectCast(GlmUDFs.GLM_SUMMARY(ownedHandle), Object(,))(1, 2)))
            Assert.AreNotEqual(-999.0R, DirectCast(GlmUDFs.GLM_RESID(ownedHandle, "all"), Object(,))(1, 0))
            Assert.AreEqual(True, GlmUDFs.GLM_DROP(ownedHandle))
            Assert.AreEqual(ExcelError.ExcelErrorNA, GlmUDFs.GLM_SUMMARY(ownedHandle))
            Assert.AreEqual(ExcelError.ExcelErrorNA, GlmUDFs.GLM_TESTS(ownedHandle))
            Assert.AreEqual(ExcelError.ExcelErrorNA, GlmUDFs.GLM_RESID(ownedHandle))
            Assert.AreEqual(False, GlmUDFs.GLM_DROP(ownedHandle))
            Assert.AreEqual(initialCount, cache.Count)
        Finally
            If ownedHandle IsNot Nothing AndAlso ownedHandle.StartsWith("GLM:", StringComparison.Ordinal) Then GlmUDFs.GLM_DROP(ownedHandle)
            CultureInfo.CurrentCulture = saved
            Assert.AreEqual(initialCount, cache.Count, "Only this test's owned handle may be removed.")
            For Each key In originalKeys : Assert.IsTrue(cache.Contains(key), "An unrelated session handle was preserved.") : Next
        End Try
    End Sub
End Class
