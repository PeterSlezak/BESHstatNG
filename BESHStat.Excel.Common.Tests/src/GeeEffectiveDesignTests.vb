Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Core.WorksheetCompatibility
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeEffectiveDesignTests
    Public Property TestContext As TestContext
    ' Frozen before candidate outputs: HOST_FIXTURES_FROZEN.json; independent scalar WLS law.
    Private Const BetaBudget As Double = 0.0000000002

    <DataTestMethod>
    <DataRow("0 + A", "A", False, False)>
    <DataRow("A - 1", "A", False, False)>
    <DataRow("0 + factor(A)", "factor(A)", False, False)>
    <DataRow("0 + factor(A):B", "factor(A):B", False, False)>
    <DataRow("A", "A", True, False)>
    <DataRow("factor(A)", "factor(A)", True, False)>
    <DataRow("1", Nothing, True, True)>
    <DataRow("0 + 'dose - 1'", "'dose - 1'", False, False)>
    <DataRow("factor(A, ref=-1) - 1", "factor(A, ref=-1)", False, False)>
    Public Sub GeeFormulaElectsOnlyItsExplicitInterceptGrammar(formula As String, expected As String, expectedIntercept As Boolean, expectedOnly As Boolean)
        Dim rhs As String = Nothing, include As Boolean, only As Boolean, issue As String = Nothing
        Assert.IsTrue(GeeFormulaPolicy.TryParseIntercept(formula, rhs, include, only, issue), issue)
        Assert.AreEqual(expected, rhs) : Assert.AreEqual(expectedIntercept, include) : Assert.AreEqual(expectedOnly, only)
    End Sub

    <DataTestMethod>
    <DataRow("0")><DataRow("0 + 1 + A")><DataRow("1 + A - 1")><DataRow("A - 2")>
    <DataRow("0 + 0 + A")><DataRow("0 + A - 1")><DataRow("A +")><DataRow("'unclosed")>
    Public Sub AmbiguousAndEmptyGeeFormulaRequestsAreRefused(formula As String)
        Dim rhs As String = Nothing, include As Boolean, only As Boolean, issue As String = Nothing
        Assert.IsFalse(GeeFormulaPolicy.TryParseIntercept(formula, rhs, include, only, issue))
        StringAssert.StartsWith(issue, "gee.formula.")
    End Sub

    <TestMethod>
    Public Sub SharedFormulaParserRetainsItsOriginalInterceptTokenRejection()
        Dim catalog = RegressionFormulaDesignService.BuildVariableCatalogFromRawPredictors(New Double(,) {{1}, {2}, {3}}, {"x"})
        Dim spec As RegressionFormulaDesignSpec = Nothing, issue As String = Nothing
        Assert.IsFalse(RegressionFormulaParser.TryParseFormulaToDesignSpec("0 + A", catalog, spec, issue))
        Assert.IsFalse(RegressionFormulaParser.TryParseFormulaToDesignSpec("A - 1", catalog, spec, issue))
        Assert.IsTrue(RegressionFormulaParser.TryParseFormulaToDesignSpec("A", catalog, spec, issue), issue)
        Assert.AreEqual(1, spec.EffectItems.Count)
    End Sub

    Private Shared Function WeightedIntent(includeIntercept As Boolean, Optional zeroWeight As Boolean = False) As GeeWorkflowIntent
        Dim y As Double() = {3, 7, 8, 11, 14, 16, 19, 21}, weights As Double() = {1, 0.5, 2, 1.5, 1, 3, 0.75, 2.25}
        Dim rows As Integer() = {17, 19, 23, 29, 31, 37, 41, 43}, groups As Object() = {"a", "a", "b", "b", "c", "c", "d", "d"}
        If zeroWeight Then weights(2) = 0
        Dim data(7, 1) As Double
        For i = 0 To 7 : data(i, 0) = y(i) : data(i, 1) = i + 1 : Next
        Dim request As New RegressionRequest(RegressionAnalysisKind.GeneralizedLinearModel, "y",
            New RegressionComponent(data, {"y", "x"}, rows, New RegressionEffectModel({New RegressionAuthoredEffect("x", Nothing)}, includeIntercept), {"y", "x"}),
            New RegressionOptions With {.Family = RegressionFamily.Gaussian, .Link = RegressionLink.Identity, .Residuals = True, .MaximumIterations = 100, .Epsilon = 0.0000000001},
            New RegressionVector("offset", Enumerable.Repeat(1.0, 8).ToArray(), rows), New RegressionVector("weight", weights, rows))
        Return GeeWorkflowPolicy.Project(request, New GeeClusterVector("cluster", groups, rows),
            New RegressionVector("visit", {0, 2, 0, 3, 1, 5, 0, 9}, rows), New GeeWorkflowOptions With {.RequestedIntercept = includeIntercept})
    End Function

    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub WeightedPredictorOnlyFitAndPublishedTablesUseActualDesign(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim intent = WeightedIntent(False), fit = intent.CreateCoreModel()
            Assert.IsTrue(intent.Validation.IsValid, String.Join(";", intent.Validation.Diagnostics.Select(Function(d) d.Message)))
            Assert.IsFalse(intent.EffectiveIntercept) : Assert.AreEqual(1, intent.ExpectedParameterCount)
            Assert.IsTrue(intent.WeightsEnterEstimatingEquations) : Assert.IsFalse(fit.IncludeIntercept)
            fit.Fit(False)
            Dim values = intent.MeanRequest.Primary.Data, weights = intent.MeanRequest.Weights.Values
            Dim numerator As Double = 0, denominator As Double = 0
            For i = 0 To values.GetLength(0) - 1
                numerator += weights(i) * values(i, 1) * (values(i, 0) - 1)
                denominator += weights(i) * values(i, 1) * values(i, 1)
            Next
            Assert.AreEqual(numerator / denominator, fit.results.Coeffs_est(0), BetaBudget)
            Assert.AreEqual(1, fit.GetParameterCovarianceMatrix("Robust").GetLength(0))
            Dim design = UdfNumericPreparation.BuildGeeFittedDesign(values, False)
            Assert.AreEqual(1, design.GetLength(1)) : Assert.AreEqual(values(0, 1), design(0, 0))
            Dim names = GEEUDFsMetadata.BuildParameterNames(fit.results.varNames, 1, False)
            CollectionAssert.AreEqual(New String() {"x"}, names)
            Dim summary = UdfCoxGeeReportPreparation.BuildGeeSummaryTable(fit.results.Coeffs_est, fit.results.Coeffs_SEs, names, True, 0.05, False)
            Assert.AreEqual("x", summary(1, 0)) : Assert.AreEqual("Slope", summary(1, 1))
            Dim report = GeeReportPolicy.ComposeFromCore(intent, fit)
            Assert.IsTrue(report.Document.Warnings.Any(Function(w) w.Code = "gee.fit.diagnostic"))
            Assert.IsFalse(report.Document.Warnings.Any(Function(w) w.Message.Contains("do not weight") OrElse w.Message.Contains("always includes")))
            Dim legacy = report.LegacyTables().SelectMany(Function(t) t.ToOutputModel().Values.Cast(Of Object)()).OfType(Of String)().ToArray()
            Assert.IsTrue(legacy.Contains("GEE fit and availability diagnostics"))
            Assert.IsTrue(legacy.Any(Function(v) v.Contains("Original admitted observations: 8; effective observations: 8; effective clusters: 4")))
            For i = 0 To values.GetLength(0) - 1
                Assert.AreEqual(1 + values(i, 1) * numerator / denominator, report.Rows.Fitted(i, 0), BetaBudget)
            Next
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub CommonExcludesZeroWeightsWithAllSourceAxesAndCopies()
        Dim intent = WeightedIntent(False, True)
        Assert.IsTrue(intent.Validation.IsValid)
        Assert.AreEqual(8, intent.AdmittedObservationCount)
        CollectionAssert.AreEqual(New Integer() {23}, intent.ExcludedZeroWeightRowIds)
        CollectionAssert.AreEqual(New Integer() {17, 19, 29, 31, 37, 41, 43}, intent.MeanRequest.Primary.RowIds)
        Assert.AreEqual(7, intent.MeanRequest.Offset.Values.Length) : Assert.AreEqual(7, intent.Time.Values.Length)
        Assert.AreEqual(3.0, intent.Time.Values(2)) : Assert.AreEqual("b", intent.Cluster.Values(2))
        Dim excluded = intent.ExcludedZeroWeightRowIds : excluded(0) = -99
        Assert.AreEqual(23, intent.ExcludedZeroWeightRowIds(0))
        Dim fit = intent.CreateCoreModel() : fit.Fit(False)
        Dim report = GeeReportPolicy.ComposeFromCore(intent, fit)
        CollectionAssert.AreEqual(intent.MeanRequest.Primary.RowIds, report.Rows.RowIds)
        Assert.AreEqual(7, report.Rows.Fitted.GetLength(0))
    End Sub

    <TestMethod>
    Public Sub ZeroWeightCategoryIsExcludedBeforeFitTimeLevelsAreCaptured()
        Dim raw As New geeData With {.bWeights = True}
        raw.DataImportRawMatrix(New Object(,) {{2, 1, 1, 1}, {3, 1, 1, 2}, {100, 9, 9, 0}, {6, 2, 2, 1}, {7, 2, 3, 0.5}, {8, 2, 4, 1.5}}, {"y", "category", "cluster", "weight"}, 41)
        Dim sourceIds As New Dictionary(Of Integer, Integer) From {{41, 41}, {42, 43}, {43, 47}, {44, 53}, {45, 61}, {46, 67}}
        raw.RowIds = raw.RowIds.Select(Function(id) sourceIds(id)).ToArray()
        raw.ExcludeZeroWeightRows()
        Assert.AreEqual(6, raw.AdmittedObservationCount) : Assert.AreEqual(5, raw.nRows)
        CollectionAssert.AreEqual(New Integer() {47}, raw.ExcludedZeroWeightRowIds)
        Dim build As RegressionFormulaRegressionDataBuildResult = Nothing, issue As String = Nothing
        Assert.IsTrue(RegressionFormulaDesignService.TryBuildExpandedRegressionDataMatrixFromFormula(raw, "y", build, issue, formulaText:="factor(A)", omitCategoricalReference:=False), issue)
        Assert.AreEqual(2, build.ExpandedPredictorNames.Length)
        Assert.IsFalse(build.ExpandedPredictorNames.Any(Function(v) v.Contains("9")))
        Dim again = raw.ExcludedZeroWeightRowIds : again(0) = -1
        Assert.AreEqual(47, raw.ExcludedZeroWeightRowIds(0))
        raw.ExcludeZeroWeightRows() : Assert.AreEqual(6, raw.AdmittedObservationCount)
    End Sub

    <DataTestMethod><DataRow("Autoregressive")><DataRow("Toeplitz")><DataRow("Unstructured")>
    Public Sub UnverifiedWeightedAssociationsHaveBlockingSupportStatus(correlation As String)
        ' Historical method identity retained. D2 now supplies real per-structure fitting;
        ' exact former refusal clauses/input and source preimages are retained privately.
        Dim saved = CultureInfo.CurrentCulture
        Try
            For Each culture In {"", "sk-SK"}
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                Dim initial = WeightedIntent(False), options = initial.MeanRequest.Options
                options.MaximumIterations = 200
                Dim mean As New RegressionRequest(RegressionAnalysisKind.GeneralizedLinearModel, "y", initial.MeanRequest.Primary, options, initial.MeanRequest.Offset, initial.MeanRequest.Weights)
                Dim intent = GeeWorkflowPolicy.Project(mean, initial.Cluster,
                    New RegressionVector("visit", {0, 1, 0, 1, 0, 1, 0, 1}, mean.Primary.RowIds),
                    New GeeWorkflowOptions With {.Correlation = correlation, .RequestedIntercept = False})
                Assert.IsTrue(intent.Validation.IsValid)
                Assert.IsFalse(intent.Validation.Diagnostics.Any(Function(d) d.Code = "gee.weights.correlation.unsupported"))
                Dim fit = intent.CreateCoreModel() : fit.Fit(False)
                GeeWeightedHostReference.AssertCore(TestContext, correlation & "|identified-two-slots|" & culture, fit)
                Dim report = GeeReportPolicy.ComposeFromCore(intent, fit)
                CollectionAssert.AreEqual(mean.Primary.RowIds, report.Rows.RowIds)
                Assert.AreEqual(8, report.Rows.Fitted.GetLength(0)) : Assert.AreEqual(9, report.Rows.Residuals.GetLength(0))
                Assert.IsTrue(report.Document.Warnings.Any(Function(warning) warning.Code = "gee.admission.summary"))
                Dim labels = GEEUDFsMetadata.BuildGeeTimeLabels(fit, 2)
                CollectionAssert.AreEqual(If(correlation = "Autoregressive", New String() {"position=1", "position=2"}, New String() {"t=0", "t=1"}), labels)

                ' Preserve the original irregular eight-row input. Its AR position law is
                ' identified; its T/UN sparse global cells are scientifically undefined.
                Dim sparse = GeeWorkflowPolicy.Project(initial.MeanRequest, initial.Cluster, initial.Time,
                    New GeeWorkflowOptions With {.Correlation = correlation, .RequestedIntercept = False})
                Assert.IsTrue(sparse.Validation.IsValid)
                Dim original = sparse.CreateCoreModel()
                If correlation = "Autoregressive" Then
                    original.Fit(False)
                    GeeWeightedHostReference.AssertCore(TestContext, correlation & "|original-irregular-labels|" & culture, original)
                Else
                    Dim expected = If(correlation = "Unstructured",
                        "Weighted Unstructured association requires every global visit pair with a positive corrected normalizer; a missing pair or count equal to p with UseP is undefined. No zero completion was performed.",
                        "Weighted Toeplitz association requires at least one usable global pair cell for every slot lag; a wholly unidentified lag is unavailable. No zero lag was invented.")
                    Dim ex = Assert.ThrowsException(Of NotSupportedException)(Sub() original.Fit(False))
                    Assert.AreEqual(expected, ex.Message)
                    Assert.IsNull(original.results.Coeffs_est) : Assert.IsNull(original.PredictedResponses) : Assert.IsNull(original.LinearPredictors) : Assert.IsNull(original.AllResiduals)
                    Assert.IsNull(original.GetParameterCovarianceMatrix("Robust")) : Assert.IsFalse(original.FullRankRobustJointInferenceAvailable)
                    Dim missing = GeeReportPolicy.Compose(sparse, New List(Of ResultTable), Nothing, Nothing, Nothing, Nothing)
                    Assert.AreEqual(AnalysisDocumentStatus.Failed, missing.Document.Status) : Assert.AreEqual(0, missing.Document.Tables.Count)
                End If
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("independent", "Independence")><DataRow("id", "Independence")><DataRow("identity", "Independence")>
    <DataRow("exch", "Exchangable")><DataRow("compoundsymmetry", "Exchangable")>
    <DataRow("exchangeablecs", "Exchangable")><DataRow("compoundsymmetrycs", "Exchangable")>
    <DataRow(" Exchangeable (CS) ", "Exchangable")>
    Public Sub WeightedSupportUsesResolvedCoreCorrelationAliases(aliasName As String, expected As String)
        Dim initial = WeightedIntent(False)
        Dim intent = GeeWorkflowPolicy.Project(initial.MeanRequest, initial.Cluster, initial.Time,
            New GeeWorkflowOptions With {.Correlation = aliasName, .RequestedIntercept = False})
        Assert.IsTrue(intent.Validation.IsValid, String.Join(";", intent.Validation.Diagnostics.Select(Function(d) d.Message)))
        Assert.AreEqual(expected, intent.CreateCorrelation().ToString())
        Assert.IsTrue(intent.CreateCoreModel().HasNonUnitWeights)
    End Sub

    <TestMethod>
    Public Sub PredictorOnlyEmptyDesignIsBlockingAndOldHelperRemainsInterceptOn()
        Dim rows As Integer() = {1, 2, 3, 4}, data As Double(,) = {{1}, {2}, {3}, {4}}
        Dim request As New RegressionRequest(RegressionAnalysisKind.GeneralizedLinearModel, "y",
            New RegressionComponent(data, {"y"}, rows, New RegressionEffectModel(includeIntercept:=False), {"y"}),
            New RegressionOptions With {.Family = RegressionFamily.Gaussian, .Link = RegressionLink.Identity})
        Dim intent = GeeWorkflowPolicy.Project(request, New GeeClusterVector("cluster", {1, 1, 2, 2}, rows), options:=New GeeWorkflowOptions With {.RequestedIntercept = False})
        Assert.IsFalse(intent.Validation.IsValid)
        Assert.IsTrue(intent.Validation.Diagnostics.Any(Function(d) d.Code = "gee.design.empty" AndAlso d.Blocking))
        Assert.AreEqual(0, intent.ExpectedParameterCount)
        Assert.ThrowsException(Of ArgumentException)(Sub() UdfNumericPreparation.BuildGeeFittedDesign(data, False))
        Dim old = UdfNumericPreparation.BuildGeeFittedDesignWithIntercept(data)
        Assert.AreEqual(1, old.GetLength(1)) : Assert.AreEqual(1.0, old(0, 0))
    End Sub
End Class
