Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeAdmissionDiagnosticsTests
    ' Correction admission fixtures/budgets frozen before corrected outputs.
    Private Shared Function Values() As Double(,)
        Return New Double(,) {{3, 1}, {7, 2}, {999, 9}, {8, 3}, {11, 4}, {14, 5}, {16, 6}, {19, 7}, {21, 8}}
    End Function
    Private Shared Function Rows() As Integer()
        Return {17, 19, 23, 29, 31, 37, 41, 43, 47}
    End Function
    Private Shared Function Weights(unitAfterZero As Boolean) As Double()
        Return If(unitAfterZero, New Double() {1, 1, 0, 1, 1, 1, 1, 1, 1}, New Double() {1, 0.5, 0, 2, 1.5, 1, 3, 0.75, 2.25})
    End Function
    Private Shared Function ClusterIds() As Object()
        Return {1, 1, 9, 2, 2, 3, 3, 4, 4}
    End Function
    Private Shared Function Request(unitAfterZero As Boolean) As GeeWorkflowIntent
        Dim ids = Rows()
        Dim mean As New RegressionRequest(RegressionAnalysisKind.GeneralizedLinearModel, "výsledok 雪",
            New RegressionComponent(Values(), {"výsledok 雪", "dávka β"}, ids,
                New RegressionEffectModel({New RegressionAuthoredEffect("dávka β", Nothing)}, False), {"výsledok 雪", "dávka β"}),
            New RegressionOptions With {.Family = RegressionFamily.Gaussian, .Link = RegressionLink.Identity, .Residuals = True, .MaximumIterations = 100, .Epsilon = 0.0000000001},
            New RegressionVector("posun λ", Enumerable.Repeat(1.0, 9).ToArray(), ids), New RegressionVector("váha ✓", Weights(unitAfterZero), ids))
        Return GeeWorkflowPolicy.Project(mean, New GeeClusterVector("účastník Ž", ClusterIds(), ids),
            New RegressionVector("čas δ", {0, 2, 99, 0, 3, 1, 5, 0, 9}, ids), New GeeWorkflowOptions With {.RequestedIntercept = False})
    End Function
    Private Shared Function Strings(tables As IEnumerable(Of ResultTable)) As String()
        Return tables.SelectMany(Function(table) table.ToOutputModel().Values.Cast(Of Object)()).OfType(Of String)().ToArray()
    End Function
    Private Shared Sub CheckRows(summary As GeeAdmissionSummary, unitAfterZero As Boolean)
        Assert.AreEqual(9, summary.OriginalAdmittedObservationCount)
        Assert.AreEqual(8, summary.EffectiveObservationCount) : Assert.AreEqual(4, summary.EffectiveClusterCount)
        Assert.AreEqual(If(unitAfterZero, 8.0, 12.0), summary.SumOfCaseWeights)
        Assert.IsTrue(summary.HasSuppliedWeights) : Assert.AreEqual(Not unitAfterZero, summary.HasNonUnitEffectiveWeights)
        CollectionAssert.AreEqual(New Integer() {23}, summary.ExcludedZeroWeightRowIds)
        CollectionAssert.AreEqual(New Integer() {17, 19, 29, 31, 37, 41, 43, 47}, summary.EffectiveSourceRowIds)
        Dim excluded = summary.ExcludedZeroWeightRowIds, effective = summary.EffectiveSourceRowIds
        excluded(0) = -99 : effective(0) = -99
        Assert.AreEqual(23, summary.ExcludedZeroWeightRowIds(0)) : Assert.AreEqual(17, summary.EffectiveSourceRowIds(0))
    End Sub

    <DataTestMethod><DataRow("", False)><DataRow("sk-SK", False)><DataRow("", True)><DataRow("sk-SK", True)>
    Public Sub ActualPreparedReportDistinguishesOriginalAdmissionFromCoreSetterStage(culture As String, unitAfterZero As Boolean)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim intent = Request(unitAfterZero) : Assert.IsTrue(intent.Validation.IsValid)
            CheckRows(intent.AdmissionSummary, unitAfterZero)
            Assert.AreEqual(intent.AdmittedObservationCount, intent.AdmissionSummary.OriginalAdmittedObservationCount)
            Dim model = intent.CreateCoreModel() : model.Fit(False)
            Assert.AreEqual(8, model.AdmittedObservationCount) : Assert.AreEqual(8, model.Nobs)
            CollectionAssert.AreEqual(Array.Empty(Of Integer)(), model.ExcludedZeroWeightRowIds)
            Dim report = GeeReportPolicy.ComposeFromCore(intent, model)
            Dim messages = Strings(report.LegacyTables()), admission = intent.AdmissionSummary.ToDiagnostic()
            Assert.AreEqual(1, messages.Count(Function(message) message = admission))
            Assert.IsTrue(messages.Any(Function(message) message.StartsWith("Core setter input rows: 8; Core effective rows: 8; zero-weight rows excluded by Core setter: 0;", StringComparison.Ordinal)))
            Assert.IsFalse(messages.Any(Function(message) message.Contains("; admitted rows: 8;")))
            Assert.AreEqual(1, report.Document.Warnings.Where(Function(warning) warning.Code = "gee.admission.summary" AndAlso warning.Message = admission).Count())
            Dim warningKeys = report.Document.Warnings.Select(Function(warning) warning.Code & ChrW(0) & warning.FieldPath & ChrW(0) & warning.Message).ToArray()
            Assert.AreEqual(warningKeys.Length, warningKeys.Distinct(StringComparer.Ordinal).Count())
            CollectionAssert.AreEqual(intent.AdmissionSummary.EffectiveSourceRowIds, report.Rows.RowIds)
            Assert.AreEqual(8, report.Rows.Fitted.GetLength(0)) : Assert.AreEqual(9, report.Rows.Residuals.GetLength(0))
            Assert.AreEqual(Not unitAfterZero, model.HasNonUnitWeights)
            Dim qic = CDbl(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "QIC"), 0))
            Assert.AreEqual(Not unitAfterZero, Double.IsNaN(qic), "Exact unit effective weights retain the ordinary criterion route.")
            Dim numerator As Double = 0, denominator As Double = 0, data = Values(), w = Weights(unitAfterZero)
            For i = 0 To 8 : numerator += w(i) * data(i, 1) * (data(i, 0) - 1) : denominator += w(i) * data(i, 1) ^ 2 : Next
            Assert.AreEqual(numerator / denominator, model.results.Coeffs_est(0), 0.0000000002)
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub DirectCoreRawAdmissionRetainsItsOwnSetterInputAndExclusionMeaning(unitAfterZero As Boolean)
        Dim model As New GEE(New Gaussian(), New Identity(), New Independence())
        model.SetDataWithDesign(Values(), ClusterIds(), False, Rows(), Enumerable.Repeat(1.0, 9).ToArray(), Weights(unitAfterZero))
        model.setVarNames({"výsledok 雪", "dávka β"}, "účastník Ž", "posun λ", "váha ✓")
        model.settingInputs(0.05, 100, 0.0000000001, False) : model.Fit(False)
        Assert.AreEqual(9, model.AdmittedObservationCount) : Assert.AreEqual(8, model.Nobs)
        CollectionAssert.AreEqual(New Integer() {23}, model.ExcludedZeroWeightRowIds)
        Assert.IsTrue(model.Diagnostics.Any(Function(message) message.StartsWith("Core setter input rows: 9; Core effective rows: 8; zero-weight rows excluded by Core setter: 1;", StringComparison.Ordinal)))
        Assert.IsFalse(model.Diagnostics.Any(Function(message) message.Contains("; admitted rows:")))
    End Sub
End Class
