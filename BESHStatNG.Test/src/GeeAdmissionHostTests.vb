Option Explicit On
Option Strict On
Imports System
Imports System.Collections
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports System.IO
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.WorksheetFunctions
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeAdmissionHostTests
    <DataTestMethod, DataRow(True, "AR1", False), DataRow(False, "AR1", False), DataRow(True, "Toeplitz", False), DataRow(False, "Toeplitz", False), DataRow(True, "Unstructured", False), DataRow(False, "Unstructured", False)>
    <DataRow(True, "AR1", True), DataRow(False, "AR1", True), DataRow(True, "Toeplitz", True), DataRow(False, "Toeplitz", True), DataRow(True, "Unstructured", True), DataRow(False, "Unstructured", True)>
    Public Sub ActualBoundaryReferenceRefusalRegistersNoHandleAndPositiveIdentityRetryWorks(intercept As Boolean, working As String, useP As Boolean)
        Dim folder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences")
        Dim input = File.ReadLines(Path.Combine(folder, "identity-initialization-inputs.tsv")).Single(Function(line) line.StartsWith(intercept.ToString() & Convert.ToChar(9), StringComparison.Ordinal)).Split(Convert.ToChar(9))(1).Split(";"c)
        Dim parse As Func(Of String, Double()) = Function(text) text.Split(","c).Select(Function(value) Double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
        Dim response = parse(input(0)), predictors = parse(input(1)), columns = If(intercept, 2, 3), n = response.Length
        Dim y(n - 1, 0) As Object, x(n - 1, columns - 1) As Object, cluster(n - 1, 0) As Object, offset(n - 1, 0) As Object, weights(n - 1, 0) As Object, times(n - 1, 0) As Object
        Dim clusterValues = input(2).Split(","c), offsetValues = parse(input(3)), weightValues = parse(input(4)), timeValues = parse(input(5))
        For i = 0 To n - 1
            y(i, 0) = response(i) : cluster(i, 0) = clusterValues(i) : offset(i, 0) = offsetValues(i) : weights(i, 0) = weightValues(i) : times(i, 0) = timeValues(i)
            For j = 0 To columns - 1 : x(i, j) = predictors(i * columns + j) : Next
        Next
        Dim saved = CultureInfo.CurrentCulture
        Try
            For Each culture In {"", "sk-SK"}
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                Dim before = Cache().Count
                Dim names As Object(,) = If(intercept, New Object(,) {{"x", "z"}}, New Object(,) {{"x", "z", "xz"}})
                Dim value = GEEUDFs.GEE_FIT(y, x, cluster, times, varNames:=names, family:="binomial", link:="identity", covariance:=working,
                    weights:=weights, offset:=offset, formula:=If(intercept, "'x' + 'z'", "0 + 'x' + 'z' + 'xz'"), formulaAddressing:="names", useP:=useP, maxIter:=1000, tol:=0.0000000000001R)
                Assert.IsFalse(TypeOf value Is String AndAlso CStr(value).StartsWith("GEE:", StringComparison.Ordinal))
                StringAssert.Contains(Convert.ToString(value, CultureInfo.InvariantCulture), "interior stationary Independence reference")
                StringAssert.Contains(Convert.ToString(value, CultureInfo.InvariantCulture), "does not establish correlated-model infeasibility")
                Assert.AreEqual(before, Cache().Count)
                Dim handle As String = Nothing
                Try
                    Dim py As Object(,) = {{0}, {1}, {1}, {0}, {0}, {1}, {1}, {0}}, px As Object(,) = {{-3}, {-2}, {-1}, {0}, {0}, {1}, {2}, {3}}
                    Dim pc As Object(,) = {{1}, {2}, {3}, {4}, {5}, {6}, {7}, {8}}, pw As Object(,) = {{1}, {2}, {2}, {1}, {1}, {2}, {2}, {1}}
                    handle = TryCast(GEEUDFs.GEE_FIT(py, px, pc, family:="binomial", link:="identity", covariance:=working, weights:=pw, useP:=useP, maxIter:=1000, tol:=0.0000000000001R), String)
                    Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
                    Assert.IsInstanceOfType(GEEUDFs.GEE_SUMMARY(handle), GetType(Object(,)))
                    Assert.IsInstanceOfType(GEEUDFs.GEE_TESTS(handle), GetType(Object(,)))
                Finally
                    If handle IsNot Nothing AndAlso handle.StartsWith("GEE:", StringComparison.Ordinal) Then GEEUDFs.GEE_DROP(handle)
                End Try
                Assert.AreEqual(before, Cache().Count)
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
    Private Shared Function Cache() As IDictionary
        Return DirectCast(GetType(GEEUDFs).GetField("_geeCache", BindingFlags.NonPublic Or BindingFlags.Static).GetValue(Nothing), IDictionary)
    End Function
    Private Shared Function Table(value As Object) As Object(,)
        Assert.IsInstanceOfType(value, GetType(Object(,)), Convert.ToString(value, CultureInfo.InvariantCulture))
        Return DirectCast(value, Object(,))
    End Function
    Private NotInheritable Class MemoryWriter
        Inherits ResultTableWriterBase
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Protected Overrides Sub WriteOutputBlock(block As ResultTableOutputBlock)
            Blocks.Add(block)
        End Sub
    End Class

    <DataTestMethod><DataRow("", False, False)><DataRow("sk-SK", False, False)><DataRow("", True, False)><DataRow("sk-SK", True, False)><DataRow("", True, True)><DataRow("sk-SK", True, True)>
    Public Sub ActualRegisteredWorksheetQueriesUseOneTypedOriginalAdmission(culture As String, unitAfterZero As Boolean, includeIntercept As Boolean)
        Dim saved = CultureInfo.CurrentCulture, handle As String = Nothing
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim y As Object(,) = {{3}, {7}, {999}, {8}, {11}, {14}, {16}, {19}, {21}}, x As Object(,) = {{1}, {2}, {9}, {3}, {4}, {5}, {6}, {7}, {8}}
            Dim cluster As Object(,) = {{"á"}, {"á"}, {"ZERO"}, {"β"}, {"β"}, {"雪"}, {"雪"}, {"Ž"}, {"Ž"}}
            Dim weights As Object(,) = If(unitAfterZero, New Object(,) {{1}, {1}, {0}, {1}, {1}, {1}, {1}, {1}, {1}}, New Object(,) {{1}, {0.5}, {0}, {2}, {1.5}, {1}, {3}, {0.75}, {2.25}})
            Dim offsets As Object(,) = {{1}, {1}, {1}, {1}, {1}, {1}, {1}, {1}, {1}}
            handle = TryCast(GEEUDFs.GEE_FIT(y, x, cluster, varNames:="dávka β", family:="gaussian", link:="identity", weights:=weights, offset:=offsets,
                formula:=If(includeIntercept, "'dávka β'", "0 + 'dávka β'"), formulaAddressing:="names", maxIter:=100, tol:=0.0000000001), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Dim privateHandle = Cache()(handle), handleType = privateHandle.GetType()
            Dim admission = DirectCast(handleType.GetProperty("AdmissionSummary").GetValue(privateHandle), GeeAdmissionSummary)
            Assert.AreEqual(9, admission.OriginalAdmittedObservationCount) : Assert.AreEqual(8, admission.EffectiveObservationCount)
            Assert.AreEqual(4, admission.EffectiveClusterCount) : Assert.AreEqual(If(unitAfterZero, 8.0, 12.0), admission.SumOfCaseWeights)
            CollectionAssert.AreEqual(New Integer() {3}, admission.ExcludedZeroWeightRowIds, "Array-only UDF source axis is input-relative; no fabricated absolute row23.")
            Dim model = DirectCast(handleType.GetProperty("Model").GetValue(privateHandle), GEE)
            Assert.AreEqual(8, model.AdmittedObservationCount) : Assert.AreEqual(0, model.ExcludedZeroWeightRowIds.Length)
            Dim tests = Table(GEEUDFs.GEE_TESTS(handle)), strings = tests.Cast(Of Object)().OfType(Of String)().ToArray()
            Assert.AreEqual(1, strings.Count(Function(message) message = admission.ToDiagnostic()))
            Assert.IsTrue(strings.Any(Function(message) message.StartsWith("Core setter input rows: 8; Core effective rows: 8; zero-weight rows excluded by Core setter: 0;", StringComparison.Ordinal)))
            Assert.IsFalse(strings.Any(Function(message) message.Contains("; admitted rows: 8;")))
            Dim summary = Table(GEEUDFs.GEE_SUMMARY(handle))
            Dim parameterRow = If(includeIntercept, 2, 1)
            Assert.AreEqual("dávka β", summary(parameterRow, 0)) : Assert.AreEqual("Slope", summary(parameterRow, 1))
            Assert.AreEqual(If(includeIntercept, 2, 1), model.Nparams)
            Assert.AreEqual(8, summary.GetLength(1))
            Assert.IsTrue(summary.GetLength(0) > model.Nparams + 1)
            Assert.AreEqual("GEE diagnostic", summary(model.Nparams + 1, 0))
            Dim summaryStrings = summary.Cast(Of Object)().OfType(Of String)().ToArray()
            Assert.AreEqual(1, summaryStrings.Count(Function(message) message = admission.ToDiagnostic()))
            Assert.IsTrue(summaryStrings.Any(Function(message) message.StartsWith("Core setter input rows: 8; Core effective rows: 8; zero-weight rows excluded by Core setter: 0;", StringComparison.Ordinal)))
            Assert.AreEqual(8, Table(GEEUDFs.GEE_RESID(handle, "raw", False)).GetLength(0))
            Dim excluded = admission.ExcludedZeroWeightRowIds : excluded(0) = -1
            CollectionAssert.AreEqual(New Integer() {3}, admission.ExcludedZeroWeightRowIds)
            Assert.AreEqual(True, GEEUDFs.GEE_DROP(handle))
            Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_TESTS(handle)) : Assert.AreEqual(ExcelError.ExcelErrorNA, GEEUDFs.GEE_SUMMARY(handle))
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub OrdinaryConvergedInterceptOnSummaryKeepsExactOriginalShape(explicitUnitWeights As Boolean)
        Dim handle As String = Nothing
        Try
            Dim y As Object(,) = {{3}, {5}, {4}, {8}, {7}, {10}, {9}, {13}}, x As Object(,) = {{1}, {2}, {3}, {4}, {5}, {6}, {7}, {8}}
            Dim cluster As Object(,) = {{1}, {1}, {2}, {2}, {3}, {3}, {4}, {4}}, unit As Object(,) = {{1}, {1}, {1}, {1}, {1}, {1}, {1}, {1}}
            handle = TryCast(GEEUDFs.GEE_FIT(y, x, cluster, varNames:="x", family:="gaussian", link:="identity", weights:=If(explicitUnitWeights, unit, Nothing), maxIter:=100, tol:=0.0000000001), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Dim summary = Table(GEEUDFs.GEE_SUMMARY(handle))
            Assert.AreEqual(3, summary.GetLength(0)) : Assert.AreEqual(8, summary.GetLength(1))
            Assert.AreEqual("Intercept", summary(1, 0)) : Assert.AreEqual("x", summary(2, 0))
            Assert.IsFalse(summary.Cast(Of Object)().OfType(Of String)().Any(Function(value) value = "GEE diagnostic"))
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
        End Try
    End Sub

    <DataTestMethod><DataRow("negative")><DataRow("all-zero")><DataRow("mismatch")>
    Public Sub InvalidAdmissionCannotRegisterMisleadingWorksheetHandle(kind As String)
        Dim y As Object(,) = {{3}, {7}, {8}, {11}, {14}, {16}, {19}, {21}}, x As Object(,) = {{1}, {2}, {3}, {4}, {5}, {6}, {7}, {8}}
        Dim cluster As Object(,) = {{1}, {1}, {2}, {2}, {3}, {3}, {4}, {4}}
        Dim weights(7, 0) As Object
        For i = 0 To 7 : weights(i, 0) = If(kind = "all-zero", 0.0, 1.0) : Next
        If kind = "negative" Then weights(2, 0) = -1.0
        If kind = "mismatch" Then weights = New Object(,) {{1}, {1}}
        Dim before = Cache().Count
        Dim result = GEEUDFs.GEE_FIT(y, x, cluster, family:="gaussian", link:="identity", weights:=weights, formula:="A - 1")
        Assert.IsFalse(TypeOf result Is String AndAlso CStr(result).StartsWith("GEE:", StringComparison.Ordinal))
        Assert.AreEqual(before, Cache().Count)
    End Sub

    <TestMethod>
    Public Sub ActualWorksheetMissingWeightIsExcludedWithoutUnitImputation()
        Dim handle As String = Nothing
        Try
            Dim y As Object(,) = {{3}, {7}, {999}, {8}, {11}, {14}, {16}, {19}, {21}}, x As Object(,) = {{1}, {2}, {9}, {3}, {4}, {5}, {6}, {7}, {8}}
            Dim cluster As Object(,) = {{1}, {1}, {9}, {2}, {2}, {3}, {3}, {4}, {4}}, weights As Object(,) = {{1}, {Nothing}, {0}, {2}, {1.5}, {1}, {3}, {0.75}, {2.25}}
            handle = TryCast(GEEUDFs.GEE_FIT(y, x, cluster, family:="gaussian", link:="identity", weights:=weights, formula:="A - 1", maxIter:=100, tol:=0.0000000001), String)
            Assert.IsNotNull(handle) : Assert.IsTrue(handle.StartsWith("GEE:", StringComparison.Ordinal), handle)
            Dim privateHandle = Cache()(handle), admission = DirectCast(privateHandle.GetType().GetProperty("AdmissionSummary").GetValue(privateHandle), GeeAdmissionSummary)
            Assert.AreEqual(8, admission.OriginalAdmittedObservationCount) : Assert.AreEqual(7, admission.EffectiveObservationCount)
            Assert.AreEqual(11.5, admission.SumOfCaseWeights)
            CollectionAssert.AreEqual(New Integer() {3}, admission.ExcludedZeroWeightRowIds)
            Assert.IsFalse(admission.EffectiveSourceRowIds.Contains(2)) : Assert.IsFalse(admission.EffectiveSourceRowIds.Contains(3))
            Assert.AreEqual(7, Table(GEEUDFs.GEE_RESID(handle, "raw", False)).GetLength(0))
            Assert.IsTrue(Table(GEEUDFs.GEE_TESTS(handle)).Cast(Of Object)().OfType(Of String)().Contains(admission.ToDiagnostic()))
            Assert.IsTrue(Table(GEEUDFs.GEE_SUMMARY(handle)).Cast(Of Object)().OfType(Of String)().Contains(admission.ToDiagnostic()))
        Finally
            If handle IsNot Nothing Then GEEUDFs.GEE_DROP(handle)
        End Try
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualWindowsPreparedWriterPreservesGapSource23AndMissingWeightPolicy(missingWeight As Boolean)
        Dim sourceIds As Integer() = {17, 19, 23, 29, 31, 37, 41, 43, 47}
        Dim yy As Double() = {3, 7, 999, 8, 11, 14, 16, 19, 21}, xx As Double() = {1, 2, 9, 3, 4, 5, 6, 7, 8}
        Dim ids As Integer() = {1, 1, 9, 2, 2, 3, 3, 4, 4}, weights As Double() = {1, 0.5, 0, 2, 1.5, 1, 3, 0.75, 2.25}
        Dim values(30, 4) As Object
        For i = 0 To sourceIds.Length - 1
            Dim row = sourceIds(i) - 17
            values(row, 0) = yy(i) : values(row, 1) = xx(i) : values(row, 2) = ids(i) : values(row, 3) = 1.0
            values(row, 4) = If(missingWeight AndAlso sourceIds(i) = 19, Nothing, CType(weights(i), Object))
        Next
        Dim raw As New geeData With {.bWeights = True, .bOffset = True}
        raw.DataImportRawMatrix(values, {"výsledok 雪", "dávka β", "účastník Ž", "posun λ", "váha ✓"}, 17)
        raw.ExcludeZeroWeightRows()
        Dim captured = GeeWorkflowPolicy.CaptureAdmission(raw)
        Dim intent = WindowsGeeWorkflowAdapter.Capture("výsledok 雪", raw, raw.DataDbl, raw.varNames,
            New RegressionEffectModel({New RegressionAuthoredEffect("dávka β", Nothing)}, False),
            New RegressionOptions With {.Family = RegressionFamily.Gaussian, .Link = RegressionLink.Identity, .Residuals = True, .MaximumIterations = 100, .Epsilon = 0.0000000001},
            New GeeWorkflowOptions With {.RequestedIntercept = False})
        Assert.IsTrue(intent.Validation.IsValid)
        Assert.AreEqual(If(missingWeight, 8, 9), intent.AdmissionSummary.OriginalAdmittedObservationCount)
        Assert.AreEqual(If(missingWeight, 7, 8), intent.AdmissionSummary.EffectiveObservationCount)
        CollectionAssert.AreEqual(New Integer() {23}, intent.AdmissionSummary.ExcludedZeroWeightRowIds)
        Assert.IsFalse(intent.AdmissionSummary.EffectiveSourceRowIds.Contains(23))
        Assert.AreEqual(Not missingWeight, intent.AdmissionSummary.EffectiveSourceRowIds.Contains(19))
        Assert.AreEqual(captured.ToDiagnostic(), intent.AdmissionSummary.ToDiagnostic())
        Dim model = intent.CreateCoreModel() : model.Fit(False)
        Dim report = GeeReportPolicy.ComposeFromCore(intent, model), writer As New MemoryWriter
        Dim processor As New ProcessListofResultTables(report.LegacyTables()) : processor.writeToSheet(writer, True)
        Dim strings = writer.Blocks.SelectMany(Function(block) block.Model.Values.Cast(Of Object)()).OfType(Of String)().ToArray()
        Assert.AreEqual(1, strings.Count(Function(message) message = intent.AdmissionSummary.ToDiagnostic()))
        Assert.IsTrue(strings.Contains("GEE fit and availability diagnostics"))
        CollectionAssert.AreEqual(raw.RowIds, report.Rows.RowIds)
        Assert.AreEqual(intent.AdmissionSummary.EffectiveObservationCount, report.Rows.Fitted.GetLength(0))
    End Sub
End Class
