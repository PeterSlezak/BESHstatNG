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
Public Class GeeWeightedWorkingAxisHostTests
    Public Property TestContext As TestContext
    Private Const ProjectionBudget As Double = 0.0000000002
    Private Shared Function Cache() As IDictionary
        Return DirectCast(GetType(GEEUDFs).GetField("_geeCache", BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing), IDictionary)
    End Function
    Private Shared Function Model(handle As String) As GEE
        Dim cached = Cache()(handle)
        Return DirectCast(cached.GetType().GetProperty("Model").GetValue(cached), GEE)
    End Function
    Private Shared Function Table(value As Object) As Object(,)
        Assert.IsInstanceOfType(value, GetType(Object(,)), Convert.ToString(value, CultureInfo.InvariantCulture))
        Return DirectCast(value, Object(,))
    End Function
    Private Shared Function Strings(values As Object(,)) As String()
        Return values.Cast(Of Object)().OfType(Of String)().ToArray()
    End Function
    Private Shared Sub Inputs(raw As geeData, mode As String, ByRef y As Object(,), ByRef x As Object(,), ByRef clusters As Object(,), ByRef times As Object(,), ByRef offsets As Object(,), ByRef weights As Object(,))
        ReDim y(raw.nRows - 1, 0), x(raw.nRows - 1, 0), clusters(raw.nRows - 1, 0), offsets(raw.nRows - 1, 0), weights(raw.nRows - 1, 0)
        If mode <> "omitted" Then ReDim times(raw.nRows - 1, 0)
        For row = 0 To raw.nRows - 1
            y(row, 0) = raw.FinalData(row, 0) : x(row, 0) = raw.FinalData(row, 1)
            clusters(row, 0) = raw.ClusterIdData(row) : offsets(row, 0) = raw.OffsetData(row) : weights(row, 0) = raw.WeightData(row)
            If times IsNot Nothing Then times(row, 0) = If(mode = "repeated", 7.0, raw.TimeData(row))
        Next
    End Sub
    Private Shared Function AxisDiagnostic(fit As GEE, correlation As String) As String
        Dim prefix = If(correlation = "Autoregressive", "Weighted AR(1) uses effective within-cluster setter occurrence positions", "Weighted " & correlation & " uses global sorted distinct effective observed time-label slots")
        Return fit.Diagnostics.Single(Function(message) message.StartsWith(prefix, StringComparison.Ordinal))
    End Function
    Private NotInheritable Class MemoryWriter
        Inherits ResultTableWriterBase
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Protected Overrides Sub WriteOutputBlock(block As ResultTableOutputBlock)
            Blocks.Add(block)
        End Sub
    End Class

    ' Axis expectations and exact input recipe were frozen before the three-structure candidate.
    ' Numeric references are separate; these checks inspect actual registered queries of one fit.
    <DataTestMethod>
    <DataRow("", "Autoregressive", "irregular")><DataRow("sk-SK", "Autoregressive", "irregular")>
    <DataRow("", "Autoregressive", "repeated")><DataRow("sk-SK", "Autoregressive", "repeated")>
    <DataRow("", "Autoregressive", "omitted")><DataRow("sk-SK", "Autoregressive", "omitted")>
    <DataRow("", "Toeplitz", "irregular")><DataRow("sk-SK", "Toeplitz", "irregular")>
    <DataRow("", "Unstructured", "irregular")><DataRow("sk-SK", "Unstructured", "irregular")>
    Public Sub ActualRegisteredQueriesExposeAuthoritativeWorkingAxis(culture As String, correlation As String, mode As String)
        Dim saved = CultureInfo.CurrentCulture, handle As String = Nothing
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim raw = GeeWorkflowFixture.Raw("Gaussian|Identity|" & correlation & "|Robust|irregular")
            Dim y As Object(,) = Nothing, x As Object(,) = Nothing, clusters As Object(,) = Nothing, times As Object(,) = Nothing, offsets As Object(,) = Nothing, weights As Object(,) = Nothing
            Inputs(raw, mode, y, x, clusters, times, offsets, weights)
            handle = TryCast(GEEUDFs.GEE_FIT(y, x, clusters, times, varNames:="dávka β", family:="gaussian", link:="identity", covariance:=correlation,
                offset:=offsets, weights:=weights, formula:="A", maxIter:=200, tol:=0.0000000001), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Dim fit = Model(handle), positional = correlation = "Autoregressive", diagnostic = AxisDiagnostic(fit, correlation)
            Assert.IsTrue(fit.HasNonUnitWeights) : Assert.AreEqual(positional, fit.WorkingCorrelationUsesObservationPositions)
            Dim expectedLabels = If(positional, New String() {"position=1", "position=2", "position=3", "position=4"}, New String() {"t=0", "t=2", "t=7", "t=11"})
            Dim working = Table(GEEUDFs.GEE_WCORR(handle)), matrix = fit.WorkingCorrelationMatrix
            Assert.AreEqual(5, working.GetLength(0)) : Assert.AreEqual(5, working.GetLength(1))
            For row = 0 To 3
                Assert.AreEqual(expectedLabels(row), working(0, row + 1)) : Assert.AreEqual(expectedLabels(row), working(row + 1, 0))
                For column = 0 To 3
                    Assert.AreEqual(BitConverter.DoubleToInt64Bits(matrix(row, column)), BitConverter.DoubleToInt64Bits(CDbl(working(row + 1, column + 1))), "Same prepared numeric matrix transport, not a second fit.")
                Next
            Next
            working(1, 1) = -99.0
            Assert.AreEqual(1.0, CDbl(Table(GEEUDFs.GEE_WCORR(handle, False))(0, 0)))
            Dim summary = Table(GEEUDFs.GEE_SUMMARY(handle)), tests = Table(GEEUDFs.GEE_TESTS(handle))
            Assert.AreEqual("Intercept", summary(1, 0)) : Assert.AreEqual("dávka β", summary(2, 0))
            Assert.AreEqual("GEE diagnostic", summary(3, 0))
            Assert.IsTrue(Strings(summary).Contains(diagnostic)) : Assert.IsTrue(Strings(tests).Contains(diagnostic))
            If Not positional Then
                StringAssert.Contains(diagnostic, "; raw parameters=") : StringAssert.Contains(diagnostic, "; current raw moments=")
                Dim repair = fit.Diagnostics.Single(Function(message) message.StartsWith("Weighted global identity shrink:", StringComparison.Ordinal))
                Assert.IsTrue(Strings(summary).Contains(repair)) : Assert.IsTrue(Strings(tests).Contains(repair))
                StringAssert.Contains(repair, "analytic tau=") : StringAssert.Contains(repair, "; applied tau=") : StringAssert.Contains(repair, "condition upper certificate=")
            Else
                StringAssert.Contains(diagnostic, "Raw rho=") : StringAssert.Contains(diagnostic, "; current adjacent moment=")
            End If
            Assert.AreEqual(1, Strings(summary).Count(Function(value) value.StartsWith("Original admitted observations:", StringComparison.Ordinal)))
            For parameter = 0 To 1 : Assert.AreEqual(fit.results.Coeffs_est(parameter), CDbl(summary(parameter + 1, 2))) : Next
            Dim prediction = Table(GEEUDFs.GEE_PRED(handle, x, offsets, False)), residual = Table(GEEUDFs.GEE_RESID(handle, "all", False))
            Assert.AreEqual(48, prediction.GetLength(0)) : Assert.AreEqual(48, residual.GetLength(0))
            Dim observed = fit.ObservedResponses, fitted = fit.PredictedResponsesInInputOrder
            For row = 0 To 47
                Dim eta = fit.results.Coeffs_est(0) + fit.results.Coeffs_est(1) * CDbl(x(row, 0)) + CDbl(offsets(row, 0))
                Assert.AreEqual(eta, CDbl(prediction(row, 0)), ProjectionBudget) : Assert.AreEqual(eta, CDbl(prediction(row, 1)), ProjectionBudget)
                Assert.AreEqual(observed(row) - fitted(row), CDbl(residual(row, 0)), ProjectionBudget)
            Next
            For Each kind In {"naive", "robust", "bias reduced"}
                Dim covariance = Table(GEEUDFs.GEE_VCOV(handle, kind, False)), expected = fit.GetParameterCovarianceMatrix(kind)
                Assert.AreEqual(2, covariance.GetLength(0)) : Assert.AreEqual(2, covariance.GetLength(1))
                For row = 0 To 1
                    For column = 0 To 1 : Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected(row, column)), BitConverter.DoubleToInt64Bits(CDbl(covariance(row, column)))) : Next
                Next
            Next
            Dim firstX = CDbl(x(0, 0))
            Dim contrast = Table(GEEUDFs.GEE_LSMESTIMATE(handle, New Object(,) {{"label", "weight", "dávka β"}, {"prvý profil 雪", 1, firstX}}, "robust"))
            Assert.AreEqual(fit.results.Coeffs_est(0) + fit.results.Coeffs_est(1) * firstX, CDbl(contrast(1, 1)), ProjectionBudget)
            TestContext.WriteLine("GEE_HOST_WORKING_AXIS|" & culture & "|" & correlation & "|" & mode & "|" & String.Join(",", expectedLabels) & "|" & diagnostic)
            Assert.AreEqual(True, GEEUDFs.GEE_DROP(handle))
            Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_WCORR(handle)) : Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_SUMMARY(handle)) : Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_TESTS(handle))
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod><DataRow("", "Autoregressive")><DataRow("sk-SK", "Autoregressive")>
    <DataRow("", "Toeplitz")><DataRow("sk-SK", "Toeplitz")><DataRow("", "Unstructured")><DataRow("sk-SK", "Unstructured")>
    Public Sub ActualLegacyPreparedWriterCarriesWorkingAxisAndDiagnostics(culture As String, correlation As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim key = "Gaussian|Identity|" & correlation & "|Robust|irregular", raw = GeeWorkflowFixture.Raw(key), request = GeeWorkflowPolicyTests.Request(key, raw), primary = request.MeanRequest.Primary
            Dim intent = WindowsGeeWorkflowAdapter.Capture("y", raw, primary.Data, primary.Names, primary.Effects, request.MeanRequest.Options, request.Options)
            Dim fit = intent.CreateCoreModel() : fit.Fit(False)
            Dim report = GeeReportPolicy.ComposeFromCore(intent, fit), writer As New MemoryWriter
            Dim processor As New ProcessListofResultTables(report.LegacyTables()) : processor.writeToSheet(writer, True)
            Dim values = writer.Blocks.SelectMany(Function(block) block.Model.Values.Cast(Of Object)()).OfType(Of String)().ToArray(), diagnostic = AxisDiagnostic(fit, correlation)
            Assert.IsTrue(values.Contains(diagnostic)) : Assert.IsTrue(values.Contains("GEE fit and availability diagnostics"))
            Assert.IsTrue(report.Document.Warnings.Any(Function(warning) warning.Message = diagnostic))
            If correlation <> "Autoregressive" Then
                Dim repair = fit.Diagnostics.Single(Function(message) message.StartsWith("Weighted global identity shrink:", StringComparison.Ordinal))
                Assert.IsTrue(values.Contains(repair)) : Assert.IsTrue(report.Document.Warnings.Any(Function(warning) warning.Message = repair))
            End If
            CollectionAssert.AreEqual(raw.RowIds, report.Rows.RowIds) : Assert.AreEqual(48, report.Rows.Fitted.GetLength(0)) : Assert.AreEqual(49, report.Rows.Residuals.GetLength(0))
            If correlation = "Autoregressive" Then
                For position = 1 To 4 : Assert.IsTrue(values.Contains("position=" & position.ToString(CultureInfo.InvariantCulture))) : Next
                Assert.IsTrue(fit.WorkingCorrelationUsesObservationPositions)
            Else
                Assert.IsFalse(fit.WorkingCorrelationUsesObservationPositions)
            End If
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod><DataRow("", "Toeplitz", "duplicate")><DataRow("sk-SK", "Toeplitz", "duplicate")>
    <DataRow("", "Unstructured", "duplicate")><DataRow("sk-SK", "Unstructured", "duplicate")>
    <DataRow("", "Toeplitz", "zero-df")><DataRow("sk-SK", "Toeplitz", "zero-df")>
    <DataRow("", "Unstructured", "zero-df")><DataRow("sk-SK", "Unstructured", "zero-df")>
    Public Sub ActualUndefinedWorkingRequestsRefuseBeforeHandleRegistration(culture As String, correlation As String, kind As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim y As Object(,) = {{3}, {7}, {8}, {11}}, x As Object(,) = {{1}, {2}, {3}, {4}}, clusters As Object(,) = {{1}, {1}, {2}, {2}}, weights As Object(,) = {{1}, {0.5}, {2}, {1.5}}
            Dim times As Object(,) = If(kind = "duplicate", New Object(,) {{0}, {0}, {0}, {0}}, New Object(,) {{0}, {1}, {0}, {1}})
            Dim expected As String
            If kind = "duplicate" Then
                expected = "Weighted " & correlation & " requires distinct within-cluster time labels: duplicate mapped visits would make the actual working block singular. No row was silently removed."
            ElseIf correlation = "Unstructured" Then
                expected = "Weighted Unstructured association requires every global visit pair with a positive corrected normalizer; a missing pair or count equal to p with UseP is undefined. No zero completion was performed."
            Else
                expected = "Weighted Toeplitz association requires at least one usable global pair cell for every slot lag; a wholly unidentified lag is unavailable. No zero lag was invented."
            End If
            Dim count = Cache().Count
            Dim result = GEEUDFs.GEE_FIT(y, x, clusters, times, family:="gaussian", link:="identity", covariance:=correlation, weights:=weights, useP:=kind = "zero-df")
            Assert.IsFalse(TypeOf result Is String AndAlso CStr(result).StartsWith("GEE:", StringComparison.Ordinal))
            StringAssert.Contains(Convert.ToString(result, CultureInfo.InvariantCulture), expected)
            Assert.AreEqual(count, Cache().Count)
            TestContext.WriteLine("GEE_HOST_PREFIT_REFUSAL|" & culture & "|" & correlation & "|" & kind & "|" & expected)
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub ActualOmittedWeightArQueryRetainsItsLegacyTimeLabels(culture As String)
        Dim saved = CultureInfo.CurrentCulture, handle As String = Nothing
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim raw = GeeWorkflowFixture.Raw("Gaussian|Identity|Autoregressive|Robust|irregular")
            Dim y As Object(,) = Nothing, x As Object(,) = Nothing, clusters As Object(,) = Nothing, times As Object(,) = Nothing, offsets As Object(,) = Nothing, weights As Object(,) = Nothing
            Inputs(raw, "irregular", y, x, clusters, times, offsets, weights)
            handle = TryCast(GEEUDFs.GEE_FIT(y, x, clusters, times, family:="gaussian", link:="identity", covariance:="Autoregressive", offset:=offsets, maxIter:=200, tol:=0.0000000001), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Assert.IsFalse(Model(handle).WorkingCorrelationUsesObservationPositions)
            Dim working = Table(GEEUDFs.GEE_WCORR(handle)), expected As String() = {"t=0", "t=2", "t=7", "t=11"}
            For slot = 0 To 3 : Assert.AreEqual(expected(slot), working(0, slot + 1)) : Assert.AreEqual(expected(slot), working(slot + 1, 0)) : Next
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub ActualLargeArUnavailableDenseQueryPreservesFitAndPreparedLegacyOutput(culture As String)
        ' Exact Fraction derivation and independent CSV peercheck were frozen before
        ' candidate execution. No dense reference matrix or native launcher is used.
        Const clusterSize As Integer = 1025, count As Integer = 2 * clusterSize
        Const expectedScale As Double = 350209.0R / 524800.0R
        Const expectedRho As Double = -347475.0R / 700418.0R
        Const expectedRobust As Double = 1.0R / 1152.0R
        Dim expectedB0 = (clusterSize - (clusterSize - 2) * expectedRho) / (1.0 + expectedRho)
        Dim expectedModel = expectedScale * 5.0 / (9.0 * expectedB0)
        Dim saved = CultureInfo.CurrentCulture, handle As String = Nothing
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim y(count - 1, 0) As Object, x(count - 1, 0) As Object, clusters(count - 1, 0) As Object, weights(count - 1, 0) As Object, rawValues(count - 1, 3) As Object
            For group = 0 To 1
                Dim bias = If(group = 0, 1.0 / 16.0, -1.0 / 32.0)
                For position = 0 To clusterSize - 1
                    Dim signal As Double = 0.0
                    If position > 0 AndAlso position < clusterSize - 1 Then
                        Select Case (position - 1) Mod 3
                            Case 0 : signal = 1.0
                            Case 1 : signal = -1.0
                        End Select
                    End If
                    Dim row = group * clusterSize + position
                    y(row, 0) = 2.0 + signal + bias : x(row, 0) = 1.0 : clusters(row, 0) = group + 1 : weights(row, 0) = CDbl(group + 1)
                    rawValues(row, 0) = y(row, 0) : rawValues(row, 1) = x(row, 0) : rawValues(row, 2) = clusters(row, 0) : rawValues(row, 3) = weights(row, 0)
                Next
            Next
            handle = TryCast(GEEUDFs.GEE_FIT(y, x, clusters, varNames:="stála β", family:="gaussian", link:="identity", covariance:="Autoregressive",
                weights:=weights, formula:="A - 1", maxIter:=200, tol:=0.0000000001), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Dim fit = Model(handle)
            Assert.IsTrue(fit.WorkingCorrelationUsesObservationPositions) : Assert.IsTrue(fit.FullRankRobustJointInferenceAvailable)
            Assert.AreEqual(count, fit.Nobs) : Assert.AreEqual(2, fit.NoGroup) : Assert.AreEqual(1, fit.Nparams)
            Assert.IsNull(fit.WorkingCorrelationMatrix)
            Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_WCORR(handle))
            Dim summary = Table(GEEUDFs.GEE_SUMMARY(handle)), tests = Table(GEEUDFs.GEE_TESTS(handle))
            Assert.AreEqual("stála β", summary(1, 0)) : Assert.AreEqual("Slope", summary(1, 1))
            GeeWeightedHostReference.Check(TestContext, "large-AR|" & culture, "beta", 2.0, CDbl(summary(1, 2)))
            GeeWeightedHostReference.Check(TestContext, "large-AR|" & culture, "scale", expectedScale, CDbl(fit.results.ModelTableVals(Array.IndexOf(fit.results.ModelTableLabels, "Scale"), 0)))
            GeeWeightedHostReference.Check(TestContext, "large-AR|" & culture, "QL", -1050627.0 / 1024.0, CDbl(fit.results.ModelTableVals(Array.IndexOf(fit.results.ModelTableLabels, "Quasi Likelihood"), 0)))
            Dim diagnostic = AxisDiagnostic(fit, "Autoregressive"), marker = diagnostic.IndexOf("Raw rho=", StringComparison.Ordinal) + "Raw rho=".Length
            Dim endMarker = diagnostic.IndexOf("; current adjacent moment=", marker, StringComparison.Ordinal)
            Assert.IsTrue(marker >= "Raw rho=".Length AndAlso endMarker > marker)
            Dim actualRho = Double.Parse(diagnostic.Substring(marker, endMarker - marker), CultureInfo.InvariantCulture)
            GeeWeightedHostReference.Check(TestContext, "large-AR|" & culture, "rho-diagnostic", expectedRho, actualRho)
            Assert.IsTrue(Strings(summary).Contains(diagnostic)) : Assert.IsTrue(Strings(tests).Contains(diagnostic))
            Assert.IsTrue(Strings(summary).Any(Function(value) value.Contains("dense positional working-correlation matrix is unavailable above 1024 positions")))
            Assert.IsTrue(Strings(tests).Any(Function(value) value.Contains("dense positional working-correlation matrix is unavailable above 1024 positions")))
            Dim rawModel = Table(GEEUDFs.GEE_VCOV(handle, "naive", False)), rawRobust = Table(GEEUDFs.GEE_VCOV(handle, "robust", False))
            GeeWeightedHostReference.Check(TestContext, "large-AR|" & culture, "covModel", expectedModel, CDbl(rawModel(0, 0)))
            GeeWeightedHostReference.Check(TestContext, "large-AR|" & culture, "covRobust", expectedRobust, CDbl(rawRobust(0, 0)))
            Dim modelBits = BitConverter.DoubleToInt64Bits(CDbl(rawModel(0, 0))), robustBits = BitConverter.DoubleToInt64Bits(CDbl(rawRobust(0, 0)))
            Const unavailableMd As String = "Weighted GEE bias-reduced covariance is unavailable for clusters exceeding 1024 observations: the bounded dense leverage correction was not executed. Raw robust/model covariance remains available."
            Dim md = GEEUDFs.GEE_VCOV(handle, "bias reduced", False)
            Assert.IsFalse(TypeOf md Is Object(,)) : StringAssert.Contains(Convert.ToString(md, CultureInfo.InvariantCulture), unavailableMd)
            Assert.AreEqual(modelBits, BitConverter.DoubleToInt64Bits(CDbl(Table(GEEUDFs.GEE_VCOV(handle, "naive", False))(0, 0))))
            Assert.AreEqual(robustBits, BitConverter.DoubleToInt64Bits(CDbl(Table(GEEUDFs.GEE_VCOV(handle, "robust", False))(0, 0))))
            Dim prediction = Table(GEEUDFs.GEE_PRED(handle, New Object(,) {{1.0}}, includeHeader:=False)), residual = Table(GEEUDFs.GEE_RESID(handle, "raw", False))
            GeeWeightedHostReference.Check(TestContext, "large-AR|" & culture, "mu-query", 2.0, CDbl(prediction(0, 0)))
            Assert.AreEqual(count, residual.GetLength(0))
            GeeWeightedHostReference.Check(TestContext, "large-AR|" & culture, "resRaw-first", 1.0 / 16.0, CDbl(residual(0, 0)))

            ' The actual host acquisition/capture and ordinary prepared writer reuse
            ' this same fitted model; no second numerical fit is compared by bits.
            Dim raw As New geeData With {.bWeights = True} : raw.DataImportRawMatrix(rawValues, {"Y", "stála β", "cluster", "case weight"})
            Dim effects As New RegressionEffectModel({New RegressionAuthoredEffect("stála β", Nothing)}, False)
            Dim options As New RegressionOptions With {.Family = RegressionFamily.Gaussian, .Link = RegressionLink.Identity, .Residuals = True, .MaximumIterations = 200, .Epsilon = 0.0000000001}
            Dim intent = WindowsGeeWorkflowAdapter.Capture("Y", raw, GeeWorkflowFixture.Matrix(raw), raw.varNames, effects, options, New GeeWorkflowOptions With {.Correlation = "Autoregressive", .RequestedIntercept = False})
            Dim report = GeeReportPolicy.ComposeFromCore(intent, fit), writer As New MemoryWriter
            Dim processor As New ProcessListofResultTables(report.LegacyTables()) : processor.writeToSheet(writer, True)
            Dim messages = writer.Blocks.SelectMany(Function(block) block.Model.Values.Cast(Of Object)()).OfType(Of String)().ToArray()
            Assert.IsTrue(messages.Contains("Unavailable: dense AR working-correlation output exceeds 1024 positions; analytic fitted means and available covariance remain valid."))
            Assert.IsTrue(messages.Contains(diagnostic)) : Assert.AreEqual(count, report.Rows.Fitted.GetLength(0)) : Assert.AreEqual(count + 1, report.Rows.Residuals.GetLength(0))
            Assert.AreNotEqual(AnalysisDocumentStatus.Failed, report.Document.Status)
            TestContext.WriteLine("GEE_HOST_LARGE_AR_QUERY|" & culture & "|n=2050|maximumCluster=1025|denseWCORR=UNAVAILABLE|MD=UNAVAILABLE|rawModelRobust=AVAILABLE|sameObjectBits=PASS|legacyOutput=USABLE")
            Assert.AreEqual(True, GEEUDFs.GEE_DROP(handle))
            Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_SUMMARY(handle)) : Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_TESTS(handle))
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
End Class
