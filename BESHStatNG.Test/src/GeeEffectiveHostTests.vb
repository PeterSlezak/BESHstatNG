Option Explicit On
Option Strict On
Imports System
Imports System.Collections
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.WorksheetFunctions
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeEffectiveHostTests
    Private Const Budget As Double = 0.0000000002
    Public Property TestContext As TestContext
    Private Sub RecordField(fixture As String, field As String, expected As Double, actual As Double, budgetValue As Double)
        TestContext.WriteLine("GEE_HOST_FIELD|" & fixture & "|" & field & "|" & expected.ToString("R", CultureInfo.InvariantCulture) & "|" & actual.ToString("R", CultureInfo.InvariantCulture) & "|" & Math.Abs(actual - expected).ToString("R", CultureInfo.InvariantCulture) & "|" & budgetValue.ToString("R", CultureInfo.InvariantCulture))
    End Sub
    Private Shared Function Cache() As IDictionary
        Return DirectCast(GetType(GEEUDFs).GetField("_geeCache", BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing), IDictionary)
    End Function
    Private Shared Function Table(value As Object) As Object(,)
        Assert.IsInstanceOfType(value, GetType(Object(,)), Convert.ToString(value, CultureInfo.InvariantCulture))
        Return DirectCast(value, Object(,))
    End Function
    Private Shared Sub AssertSummaryPrefixAndDiagnosticFooter(summary As Object(,), coefficientCount As Integer)
        Assert.AreEqual(8, summary.GetLength(1))
        Assert.IsTrue(summary.GetLength(0) > coefficientCount + 1, "Prospective GEE diagnostics are explicit footer rows, not hidden coefficient columns.")
        Assert.AreEqual("Parameter", summary(0, 0))
        For row = 1 To coefficientCount
            Assert.IsTrue(CStr(summary(row, 1)) = "Intercept" OrElse CStr(summary(row, 1)) = "Slope")
        Next
        For row = coefficientCount + 1 To summary.GetLength(0) - 1
            Assert.AreEqual("GEE diagnostic", summary(row, 0))
        Next
        Assert.AreEqual(1, summary.Cast(Of Object)().OfType(Of String)().Count(Function(value) value.StartsWith("Original admitted observations:", StringComparison.Ordinal)))
    End Sub
    Private Shared Sub Inputs(ByRef y As Object(,), ByRef x As Object(,), ByRef cluster As Object(,), ByRef weights As Object(,), ByRef offset As Object(,))
        y = New Object(,) {{3}, {7}, {8}, {11}, {14}, {16}, {19}, {21}}
        x = New Object(,) {{1}, {2}, {3}, {4}, {5}, {6}, {7}, {8}}
        cluster = New Object(,) {{"a"}, {"a"}, {"b"}, {"b"}, {"c"}, {"c"}, {"d"}, {"d"}}
        weights = New Object(,) {{1}, {0.5}, {2}, {1.5}, {1}, {3}, {0.75}, {2.25}}
        offset = New Object(,) {{1}, {1}, {1}, {1}, {1}, {1}, {1}, {1}}
    End Sub
    Private Shared Function IndependentBeta(y As Object(,), x As Object(,), weights As Object(,)) As Double
        Dim numerator As Double = 0, denominator As Double = 0
        For i = 0 To y.GetLength(0) - 1
            numerator += CDbl(weights(i, 0)) * CDbl(x(i, 0)) * (CDbl(y(i, 0)) - 1)
            denominator += CDbl(weights(i, 0)) * CDbl(x(i, 0)) ^ 2
        Next
        Return numerator / denominator
    End Function

    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub ActualWorksheetFitQueriesUseWeightedPredictorOnlyDesignAndDrop(culture As String)
        Dim previous = CultureInfo.CurrentCulture, handle As String = Nothing
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim y(,) As Object = Nothing, x(,) As Object = Nothing, cluster(,) As Object = Nothing, weights(,) As Object = Nothing, offset(,) As Object = Nothing
            Inputs(y, x, cluster, weights, offset)
            Dim before = Cache().Count
            Dim value = GEEUDFs.GEE_FIT(y, x, cluster, varNames:="x", family:="gaussian", link:="identity", offset:=offset,
                weights:=weights, formula:="0 + 'x'", formulaAddressing:="names", maxIter:=100, tol:=0.0000000001)
            Assert.IsInstanceOfType(value, GetType(String), Convert.ToString(value, CultureInfo.InvariantCulture))
            handle = CStr(value) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Assert.AreEqual(before + 1, Cache().Count)
            Dim beta = IndependentBeta(y, x, weights), summary = Table(GEEUDFs.GEE_SUMMARY(handle))
            AssertSummaryPrefixAndDiagnosticFooter(summary, 1) : Assert.AreEqual("x", summary(1, 0)) : Assert.AreEqual("Slope", summary(1, 1))
            Assert.AreEqual(beta, CDbl(summary(1, 2)), Budget)
            RecordField("weighted-no-intercept-offset", "beta", beta, CDbl(summary(1, 2)), Budget)
            Dim diagnostics = Table(GEEUDFs.GEE_TESTS(handle)).Cast(Of Object)().OfType(Of String)().ToArray()
            Assert.IsTrue(diagnostics.Any(Function(s) s.Contains("Weighted QIC/QICu are unavailable")))
            Assert.IsTrue(diagnostics.Any(Function(s) s.Contains("effective observations: 8")))
            Assert.IsFalse(diagnostics.Any(Function(s) s.Contains("do not weight") OrElse s.Contains("always includes")))
            For Each covariance In {"naive", "robust", "bias reduced"}
                Dim cov = Table(GEEUDFs.GEE_VCOV(handle, covariance, False))
                Assert.AreEqual(1, cov.GetLength(0)) : Assert.AreEqual(1, cov.GetLength(1))
                Assert.IsTrue(CDbl(cov(0, 0)) >= 0 AndAlso Not Double.IsNaN(CDbl(cov(0, 0))))
                cov(0, 0) = -99.0
                Assert.AreNotEqual(-99.0, CDbl(Table(GEEUDFs.GEE_VCOV(handle, covariance, False))(0, 0)))
            Next
            Dim correlation = Table(GEEUDFs.GEE_WCORR(handle, False))
            Assert.AreEqual(1.0, CDbl(correlation(0, 0)))
            Dim residual = Table(GEEUDFs.GEE_RESID(handle, "all", False)), prediction = Table(GEEUDFs.GEE_PRED(handle, x, offset, False))
            Assert.AreEqual(8, prediction.GetLength(0)) : Assert.AreEqual(8, residual.GetLength(0))
            For i = 0 To 7
                Dim eta = 1 + CDbl(x(i, 0)) * beta
                Assert.AreEqual(eta, CDbl(prediction(i, 0)), Budget) : Assert.AreEqual(eta, CDbl(prediction(i, 1)), Budget)
                Assert.AreEqual(CDbl(y(i, 0)) - eta, CDbl(residual(i, 0)), Budget)
                RecordField("weighted-no-intercept-offset", "prediction[" & i.ToString(CultureInfo.InvariantCulture) & "]", eta, CDbl(prediction(i, 0)), Budget)
                RecordField("weighted-no-intercept-offset", "rawResidual[" & i.ToString(CultureInfo.InvariantCulture) & "]", CDbl(y(i, 0)) - eta, CDbl(residual(i, 0)), Budget)
            Next
            Dim contrast = Table(GEEUDFs.GEE_LSMESTIMATE(handle, New Object(,) {{"label", "weight", "x"}, {"at one", 1, 1}}, "robust"))
            Assert.AreEqual(beta, CDbl(contrast(1, 1)), Budget)
            RecordField("weighted-no-intercept-offset", "observedDesignContrast", beta, CDbl(contrast(1, 1)), Budget)
            Assert.AreEqual(ExcelError.ExcelErrorValue, GEEUDFs.GEE_PRED(handle))
            Assert.AreEqual(True, GEEUDFs.GEE_DROP(handle))
            Assert.AreEqual(before, Cache().Count)
            Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_SUMMARY(handle))
            Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_VCOV(handle))
            Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_PRED(handle, x, offset))
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub ActualWorksheetFactorFitOmitsZeroRowsBeforeCodingAndReusesFittedLevels()
        Dim y As Object(,) = {{2}, {3}, {100}, {6}, {7}, {8}}, x As Object(,) = {{1}, {1}, {9}, {2}, {2}, {2}}
        Dim cluster As Object(,) = {{"a"}, {"a"}, {"x"}, {"b"}, {"c"}, {"d"}}, weights As Object(,) = {{1}, {2}, {0}, {1}, {0.5}, {1.5}}
        Dim handle As String = Nothing
        Try
            handle = TryCast(GEEUDFs.GEE_FIT(y, x, cluster, varNames:="category", family:="gaussian", link:="identity", weights:=weights,
                formula:="0 + factor(A)", maxIter:=100, tol:=0.0000000001), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Dim summary = Table(GEEUDFs.GEE_SUMMARY(handle))
            AssertSummaryPrefixAndDiagnosticFooter(summary, 2)
            For i = 1 To 2 : Assert.AreEqual("Slope", summary(i, 1)) : Assert.AreNotEqual("Intercept", summary(i, 0)) : Next
            Dim prediction = Table(GEEUDFs.GEE_PRED(handle, New Object(,) {{1}, {2}}, includeHeader:=False))
            Assert.AreEqual(8.0 / 3.0, CDbl(prediction(0, 0)), Budget)
            Assert.AreEqual(43.0 / 6.0, CDbl(prediction(1, 0)), Budget)
            RecordField("zero-category", "category1Mean", 8.0 / 3.0, CDbl(prediction(0, 0)), Budget)
            RecordField("zero-category", "category2Mean", 43.0 / 6.0, CDbl(prediction(1, 0)), Budget)
            Assert.AreEqual(5, Table(GEEUDFs.GEE_RESID(handle, "raw", False)).GetLength(0))
            Assert.IsFalse(TypeOf GEEUDFs.GEE_PRED(handle, New Object(,) {{9}}) Is Object(,))
            Dim diagnostics = Table(GEEUDFs.GEE_TESTS(handle)).Cast(Of Object)().OfType(Of String)().ToArray()
            Assert.IsTrue(diagnostics.Any(Function(s) s.Contains("zero-weight rows excluded before fit: 1")))
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
        End Try
    End Sub

    <DataTestMethod><DataRow("Autoregressive")><DataRow("Toeplitz")><DataRow("Unstructured")>
    Public Sub UnsupportedWeightedWorksheetAssociationNeverRegistersHandle(correlation As String)
        ' Historical method identity retained; D2 positive successors and exact old
        ' refusal clauses/source preimages are mapped in the private evidence.
        Dim saved = CultureInfo.CurrentCulture, handle As String = Nothing
        Try
            For Each culture In {"", "sk-SK"}
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                Dim y(,) As Object = Nothing, x(,) As Object = Nothing, cluster(,) As Object = Nothing, weights(,) As Object = Nothing, offset(,) As Object = Nothing
                Inputs(y, x, cluster, weights, offset)
                Dim before = Cache().Count
                ' Keep the exact original request/default controls as an actual route.
                handle = TryCast(GEEUDFs.GEE_FIT(y, x, cluster, family:="gaussian", link:="identity", weights:=weights, covariance:=correlation, formula:="A - 1"), String)
                Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
                Assert.AreEqual(before + 1, Cache().Count)
                Assert.AreEqual(8, Table(GEEUDFs.GEE_RESID(handle, "raw", False)).GetLength(0))
                Assert.AreEqual(2, Table(GEEUDFs.GEE_WCORR(handle, False)).GetLength(0))
                AssertSummaryPrefixAndDiagnosticFooter(Table(GEEUDFs.GEE_SUMMARY(handle)), 1)
                Assert.AreEqual(True, GEEUDFs.GEE_DROP(handle)) : handle = Nothing
                Assert.AreEqual(before, Cache().Count)

                ' Independently frozen identified counterpart, including the offset.
                handle = TryCast(GEEUDFs.GEE_FIT(y, x, cluster, family:="gaussian", link:="identity", weights:=weights, offset:=offset,
                    covariance:=correlation, formula:="A - 1", maxIter:=200, tol:=0.0000000001), String)
                Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
                Dim cached = Cache()(handle), fit = DirectCast(cached.GetType().GetProperty("Model").GetValue(cached), GEE)
                Assert.IsNull(fit.RawResiduals, "Worksheet fit keeps its existing lazy residual contract.")
                Assert.AreEqual(8, Table(GEEUDFs.GEE_RESID(handle, "all", False)).GetLength(0))
                Assert.IsNotNull(fit.RawResiduals, "The actual registered residual query prepares the current residual cache.")
                GeeWeightedHostReference.AssertCore(TestContext, correlation & "|UDF-offset-two-slots|" & culture, fit)
                Dim summary = Table(GEEUDFs.GEE_SUMMARY(handle)) : AssertSummaryPrefixAndDiagnosticFooter(summary, 1)
                Assert.AreEqual("Slope", summary(1, 1))
                GeeWeightedHostReference.Check(TestContext, correlation, "beta-summary", GeeWeightedHostReference.Beta, CDbl(summary(1, 2)))
                GeeWeightedHostReference.Check(TestContext, correlation, "SE-summary", GeeWeightedHostReference.RobustSE, CDbl(summary(1, 3)))
                GeeWeightedHostReference.Check(TestContext, correlation, "z-summary", GeeWeightedHostReference.RobustZ, CDbl(summary(1, 4)))
                GeeWeightedHostReference.Check(TestContext, correlation, "CIlo-summary", GeeWeightedHostReference.RobustLower95, CDbl(summary(1, 6)))
                GeeWeightedHostReference.Check(TestContext, correlation, "CIhi-summary", GeeWeightedHostReference.RobustUpper95, CDbl(summary(1, 7)))
                Dim kinds As String() = {"naive", "robust", "bias reduced"}
                For index = 0 To kinds.Length - 1
                    Dim covariance = Table(GEEUDFs.GEE_VCOV(handle, kinds(index), False))
                    GeeWeightedHostReference.Check(TestContext, correlation, "cov-" & kinds(index), GeeWeightedHostReference.ExpectedCovariance(index), CDbl(covariance(0, 0)))
                    covariance(0, 0) = -99.0
                    Assert.AreNotEqual(-99.0, CDbl(Table(GEEUDFs.GEE_VCOV(handle, kinds(index), False))(0, 0)))
                Next
                Dim working = Table(GEEUDFs.GEE_WCORR(handle))
                Dim labels = If(correlation = "Autoregressive", New String() {"position=1", "position=2"}, New String() {"t=0", "t=1"})
                For index = 0 To 1 : Assert.AreEqual(labels(index), working(0, index + 1)) : Assert.AreEqual(labels(index), working(index + 1, 0)) : Next
                GeeWeightedHostReference.Check(TestContext, correlation, "R-query", GeeWeightedHostReference.Rho, CDbl(working(1, 2)))
                Dim prediction = Table(GEEUDFs.GEE_PRED(handle, x, offset, False)), residual = Table(GEEUDFs.GEE_RESID(handle, "all", False))
                For row = 0 To 7
                    Dim expected = 1.0 + GeeWeightedHostReference.Beta * (row + 1)
                    GeeWeightedHostReference.Check(TestContext, correlation, "mu-query[" & row & "]", expected, CDbl(prediction(row, 0)))
                    GeeWeightedHostReference.Check(TestContext, correlation, "eta-query[" & row & "]", expected, CDbl(prediction(row, 1)))
                    GeeWeightedHostReference.Check(TestContext, correlation, "resRaw-query[" & row & "]", CDbl(y(row, 0)) - expected, CDbl(residual(row, 0)))
                Next
                Dim fittedPredictorName = CStr(summary(1, 0))
                Assert.AreEqual("X1", fittedPredictorName, "Omitted varNames retains the actual default fitted axis.")
                Dim contrast = Table(GEEUDFs.GEE_LSMESTIMATE(handle, New Object(,) {{"label", "weight", fittedPredictorName}, {"at one", 1, 1}}, "robust"))
                GeeWeightedHostReference.Check(TestContext, correlation, "observedDesignContrast", GeeWeightedHostReference.Beta, CDbl(contrast(1, 1)))
                Dim diagnostics = Table(GEEUDFs.GEE_TESTS(handle)).Cast(Of Object)().OfType(Of String)().ToArray()
                Assert.IsTrue(diagnostics.Any(Function(value) value.Contains("Weighted QIC/QICu are unavailable")))
                Assert.AreEqual(True, GEEUDFs.GEE_DROP(handle))
                Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_SUMMARY(handle)) : Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_WCORR(handle))
                handle = Nothing : Assert.AreEqual(before, Cache().Count)
            Next
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub CancelledActualWorksheetFitLeavesNoHandleAndCanRetry()
        Dim previous = Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Regression.CancellationRequested
        Dim handle As String = Nothing
        Try
            Dim y(,) As Object = Nothing, x(,) As Object = Nothing, cluster(,) As Object = Nothing, weights(,) As Object = Nothing, offset(,) As Object = Nothing
            Inputs(y, x, cluster, weights, offset)
            Dim before = Cache().Count
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Regression.CancellationRequested = Function() True
            Dim rejected = GEEUDFs.GEE_FIT(y, x, cluster, family:="gaussian", link:="identity", weights:=weights, formula:="A - 1")
            Assert.IsFalse(TypeOf rejected Is String AndAlso CStr(rejected).StartsWith("GEE:", StringComparison.Ordinal))
            Assert.AreEqual(before, Cache().Count)
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Regression.CancellationRequested = Nothing
            handle = TryCast(GEEUDFs.GEE_FIT(y, x, cluster, family:="gaussian", link:="identity", weights:=weights, formula:="A - 1", maxIter:=100), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
        Finally
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Regression.CancellationRequested = previous
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
        End Try
    End Sub

    <TestMethod>
    Public Sub ActualNoInterceptWorksheetStartsUsePredictorOnlyDimension()
        Dim y(,) As Object = Nothing, x(,) As Object = Nothing, cluster(,) As Object = Nothing, weights(,) As Object = Nothing, offset(,) As Object = Nothing
        Inputs(y, x, cluster, weights, offset)
        Dim before = Cache().Count, handle As String = Nothing
        Try
            Assert.AreEqual(ExcelError.ExcelErrorNum, GEEUDFs.GEE_FIT(y, x, cluster, family:="gaussian", link:="identity", weights:=weights,
                offset:=offset, formula:="A - 1", startParams:=New Object(,) {{0, 0}}))
            Assert.AreEqual(before, Cache().Count)
            handle = TryCast(GEEUDFs.GEE_FIT(y, x, cluster, family:="gaussian", link:="identity", weights:=weights,
                offset:=offset, formula:="A - 1", startParams:=New Object(,) {{0}}, maxIter:=100), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Assert.AreEqual(IndependentBeta(y, x, weights), CDbl(Table(GEEUDFs.GEE_SUMMARY(handle))(1, 2)), Budget)
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
        End Try
    End Sub

    Private NotInheritable Class MemoryWriter
        Inherits ResultTableWriterBase
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Protected Overrides Sub WriteOutputBlock(block As ResultTableOutputBlock)
            Blocks.Add(block)
        End Sub
    End Class

    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub ActualWeightedPredictorOnlyBinomialFitHasIndependentRootAndEvaluationOutputs(culture As String)
        Dim previous = CultureInfo.CurrentCulture, handle As String = Nothing
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim xv As Double() = {-2, -1, 0, 1, 2, -1.5, -0.5, 0.5, 1.5, 2.5, -2, -1, 0, 1, 2, -1.5, -0.5, 0.5, 1.5, 2.5, -2, -1, 0, 1}
            Dim yv As Double() = {0, 0, 1, 1, 0, 0, 1, 1, 0, 1, 1, 0, 0, 1, 1, 0, 0, 1, 1, 0, 0, 1, 0, 1}
            Dim y(23, 0), x(23, 0), cluster(23, 0), weights(23, 0) As Object
            Dim sumW As Double = 0
            For i = 0 To 23
                y(i, 0) = yv(i) : x(i, 0) = xv(i) : cluster(i, 0) = i \ 4 + 1
                weights(i, 0) = 0.5 + (i Mod 5) * 0.375 : sumW += CDbl(weights(i, 0))
            Next
            Dim low As Double = -8, high As Double = 8
            For iteration = 0 To 99
                Dim middle = (low + high) / 2, score As Double = 0
                For i = 0 To 23 : score += CDbl(weights(i, 0)) * xv(i) * (yv(i) - 1 / (1 + Math.Exp(-middle * xv(i)))) : Next
                If score > 0 Then low = middle Else high = middle
            Next
            Dim expectedBeta = (low + high) / 2
            handle = TryCast(GEEUDFs.GEE_FIT(y, x, cluster, varNames:="x", family:="binomial", link:="logit", weights:=weights,
                formula:="A - 1", maxIter:=200, tol:=0.0000000001), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Dim summary = Table(GEEUDFs.GEE_SUMMARY(handle)), prediction = Table(GEEUDFs.GEE_PRED(handle, x, includeHeader:=False))
            Assert.AreEqual(expectedBeta, CDbl(summary(1, 2)), 0.00000002)
            RecordField("weighted-binomial-predictor-only", "beta", expectedBeta, CDbl(summary(1, 2)), 0.00000002)
            Assert.AreEqual("Slope", summary(1, 1))
            Dim raw = Table(GEEUDFs.GEE_RESID(handle, "raw", False)), brier As Double = 0, eventWeight As Double = 0, predictedWeight As Double = 0
            Dim counts(3) As Double ' TN, FP, FN, TP; evaluation uses each case weight once.
            For i = 0 To 23
                Dim prob = 1 / (1 + Math.Exp(-expectedBeta * xv(i))), actual = CDbl(prediction(i, 0)), w = CDbl(weights(i, 0))
                Assert.AreEqual(prob, actual, 0.00000002)
                Assert.AreEqual(CDbl(summary(1, 2)) * xv(i), CDbl(prediction(i, 1)), Budget)
                Assert.AreEqual(yv(i) - actual, CDbl(raw(i, 0)), Budget)
                brier += w * (yv(i) - actual) ^ 2 : eventWeight += w * yv(i) : predictedWeight += w * actual
                Dim cell = If(yv(i) = 1, 2, 0) + If(actual >= 0.5, 1, 0) : counts(cell) += w
            Next
            Dim classification = Table(GEEUDFs.GEE_CLASS(handle, 0.5)), threshold = Table(GEEUDFs.GEE_THRESH(handle, 0.5))
            Assert.AreEqual(counts(0), CDbl(classification(1, 1)), Budget) : Assert.AreEqual(counts(1), CDbl(classification(1, 2)), Budget)
            Assert.AreEqual(counts(2), CDbl(classification(2, 1)), Budget) : Assert.AreEqual(counts(3), CDbl(classification(2, 2)), Budget)
            Assert.AreEqual(counts(3), CDbl(threshold(1, 1)), Budget) : Assert.AreEqual(counts(1), CDbl(threshold(1, 2)), Budget)
            Assert.AreEqual(counts(0), CDbl(threshold(1, 3)), Budget) : Assert.AreEqual(counts(2), CDbl(threshold(1, 4)), Budget)
            Dim brierTable = Table(GEEUDFs.GEE_BRIER(handle))
            Assert.AreEqual(brier / sumW, CDbl(brierTable(1, 1)), Budget)
            RecordField("weighted-binomial-predictor-only", "evaluationBrier", brier / sumW, CDbl(brierTable(1, 1)), Budget)
            Assert.AreEqual(24.0, CDbl(brierTable(2, 1))) : Assert.AreEqual(eventWeight / sumW, CDbl(brierTable(3, 1)), Budget)
            Dim calibration = Table(GEEUDFs.GEE_CALIB(handle, 4, "equalwidth")), admitted As Double = 0, aggregateProbability As Double = 0, aggregateEvents As Double = 0
            For i = 1 To calibration.GetLength(0) - 1
                Dim count = CDbl(calibration(i, 1))
                admitted += count
                If count > 0 Then aggregateProbability += count * CDbl(calibration(i, 2)) : aggregateEvents += count * CDbl(calibration(i, 3))
            Next
            Assert.AreEqual(sumW, admitted, Budget) : Assert.AreEqual(predictedWeight, aggregateProbability, Budget) : Assert.AreEqual(eventWeight, aggregateEvents, Budget)
            classification(1, 1) = -99.0 : Assert.AreEqual(counts(0), CDbl(Table(GEEUDFs.GEE_CLASS(handle, 0.5))(1, 1)), Budget)
            Assert.AreEqual(True, GEEUDFs.GEE_DROP(handle))
            For Each result In {GEEUDFs.GEE_CLASS(handle), GEEUDFs.GEE_THRESH(handle), GEEUDFs.GEE_CALIB(handle), GEEUDFs.GEE_BRIER(handle)} : Assert.AreEqual(ExcelError.ExcelErrorNA, result) : Next
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub ActualPredictorOnlyFullFactorInteractionsFitAndContrastUseAllFourColumns()
        Dim y(23, 0), x(23, 1), cluster(23, 0), weights(23, 0) As Object
        Dim sw(1), sx(1), sy(1), sxx(1), sxy(1) As Double
        For i = 0 To 23
            Dim category = i Mod 2, value = (i Mod 6) - 2.0, errorValue = ((i Mod 5) - 2) * 0.125
            Dim response = If(category = 0, 2 + 1.5 * value, 5 - 0.75 * value) + errorValue, weight = 0.5 + (i Mod 7) * 0.25
            y(i, 0) = response : x(i, 0) = category + 1 : x(i, 1) = value : cluster(i, 0) = i \ 3 + 1 : weights(i, 0) = weight
            sw(category) += weight : sx(category) += weight * value : sy(category) += weight * response
            sxx(category) += weight * value * value : sxy(category) += weight * value * response
        Next
        Dim intercept(1), slope(1) As Double
        For category = 0 To 1
            Dim determinant = sw(category) * sxx(category) - sx(category) ^ 2
            intercept(category) = (sy(category) * sxx(category) - sx(category) * sxy(category)) / determinant
            slope(category) = (sw(category) * sxy(category) - sx(category) * sy(category)) / determinant
        Next
        Dim handle As String = Nothing
        Try
            handle = TryCast(GEEUDFs.GEE_FIT(y, x, cluster, varNames:="category,x", family:="gaussian", link:="identity", weights:=weights,
                formula:="0 + factor(A, ref=2) + factor(A, ref=2):B", maxIter:=200, tol:=0.0000000001), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Dim summary = Table(GEEUDFs.GEE_SUMMARY(handle)), predicted = Table(GEEUDFs.GEE_PRED(handle, x, includeHeader:=False))
            AssertSummaryPrefixAndDiagnosticFooter(summary, 4)
            For i = 1 To 4 : Assert.AreEqual("Slope", summary(i, 1)) : Assert.AreNotEqual("Intercept", summary(i, 0)) : Next
            For i = 0 To 23
                Dim category = i Mod 2
                Assert.AreEqual(intercept(category) + slope(category) * CDbl(x(i, 1)), CDbl(predicted(i, 0)), 0.000000002)
                RecordField("weighted-gaussian-full-factor-interaction", "prediction[" & i.ToString(CultureInfo.InvariantCulture) & "]", intercept(category) + slope(category) * CDbl(x(i, 1)), CDbl(predicted(i, 0)), 0.000000002)
            Next
            Dim profile As Object(,) = {{"label", "weight", summary(1, 0), summary(2, 0), summary(3, 0), summary(4, 0)}, {"category one at zero", 1, 1, 0, 0, 0}}
            Dim contrast = Table(GEEUDFs.GEE_LSMESTIMATE(handle, profile, "robust"))
            Assert.AreEqual(intercept(0), CDbl(contrast(1, 1)), 0.000000002)
            RecordField("weighted-gaussian-full-factor-interaction", "observedDesignContrast", intercept(0), CDbl(contrast(1, 1)), 0.000000002)
            Dim newData As Object(,) = {{2, 0.5}, {1, 0.5}}, newPrediction = Table(GEEUDFs.GEE_PRED(handle, newData, includeHeader:=False))
            Assert.AreEqual(intercept(1) + 0.5 * slope(1), CDbl(newPrediction(0, 0)), 0.000000002)
            Assert.AreEqual(intercept(0) + 0.5 * slope(0), CDbl(newPrediction(1, 0)), 0.000000002)
            Assert.IsFalse(TypeOf GEEUDFs.GEE_PRED(handle, New Object(,) {{3, 0.5}}) Is Object(,))
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
        End Try
    End Sub

    <TestMethod>
    Public Sub ActualWeightedInterceptOnlyFormulaKeepsNoNewXPredictorPath()
        Dim handle As String = Nothing
        Try
            handle = TryCast(GEEUDFs.GEE_FIT(New Object(,) {{1}, {3}, {3}, {1}, {4}, {6}, {6}, {4}},
                New Object(,) {{1}, {1}, {1}, {1}, {1}, {1}, {1}, {1}}, New Object(,) {{1}, {1}, {2}, {2}, {3}, {3}, {4}, {4}},
                family:="gaussian", link:="identity", weights:=New Object(,) {{1}, {1}, {1}, {1}, {8}, {8}, {8}, {8}}, formula:="1", maxIter:=100), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Dim summary = Table(GEEUDFs.GEE_SUMMARY(handle)), prediction = Table(GEEUDFs.GEE_PRED(handle))
            Assert.AreEqual("Intercept", summary(1, 0)) : Assert.AreEqual("Intercept", summary(1, 1))
            Assert.AreEqual(14.0 / 3.0, CDbl(summary(1, 2)), Budget)
            RecordField("weighted-intercept-only-worksheet", "beta", 14.0 / 3.0, CDbl(summary(1, 2)), Budget)
            Assert.AreEqual(2, prediction.GetLength(0)) : Assert.AreEqual(14.0 / 3.0, CDbl(prediction(1, 0)), Budget)
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
        End Try
    End Sub

    <TestMethod>
    Public Sub ActualWindowsAdapterAndLegacyWriterPublishEffectiveRowsAndDiagnostics()
        Dim physical As Object(,) = {{3, 1, 1, 1, 1}, {7, 2, 1, 1, 0.5}, {100, 9, 9, 1, 0}, {8, 3, 2, 1, 2}, {11, 4, 2, 1, 1.5}, {14, 5, 3, 1, 1}, {16, 6, 3, 1, 3}, {19, 7, 4, 1, 0.75}, {21, 8, 4, 1, 2.25}}
        Dim raw As New geeData With {.bOffset = True, .bWeights = True}
        raw.DataImportRawMatrix(physical, {"y", "x", "cluster", "offset", "weight"}, 17)
        raw.ExcludeZeroWeightRows()
        Dim intent = WindowsGeeWorkflowAdapter.Capture("y", raw, raw.DataDbl, raw.varNames,
            New RegressionEffectModel({New RegressionAuthoredEffect("x", Nothing)}, False),
            New RegressionOptions With {.Family = RegressionFamily.Gaussian, .Link = RegressionLink.Identity, .Residuals = True, .MaximumIterations = 100, .Epsilon = 0.0000000001},
            New GeeWorkflowOptions With {.RequestedIntercept = False})
        Assert.IsTrue(intent.Validation.IsValid) : Assert.AreEqual(9, intent.AdmittedObservationCount)
        CollectionAssert.AreEqual(New Integer() {19}, intent.ExcludedZeroWeightRowIds)
        Assert.IsFalse(intent.MeanRequest.Primary.RowIds.Contains(19))
        Dim model = intent.CreateCoreModel() : model.Fit(False)
        Dim report = GeeReportPolicy.ComposeFromCore(intent, model), writer As New MemoryWriter
        Dim processor As New ProcessListofResultTables(report.LegacyTables())
        processor.writeToSheet(writer, True)
        Dim actual = writer.Blocks.SelectMany(Function(b) b.Model.Values.Cast(Of Object)()).OfType(Of String)().ToArray()
        Assert.IsTrue(actual.Contains("GEE fit and availability diagnostics"))
        Assert.IsTrue(actual.Any(Function(s) s.Contains("Original admitted observations: 9; effective observations: 8; effective clusters: 4; zero-weight rows excluded before fit: 1")))
        CollectionAssert.AreEqual(raw.RowIds, report.Rows.RowIds)
        Assert.AreEqual(8, report.Rows.Fitted.GetLength(0))
    End Sub
End Class
