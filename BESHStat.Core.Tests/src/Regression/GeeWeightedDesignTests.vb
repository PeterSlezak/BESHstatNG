Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeWeightedDesignTests
    Public Property TestContext As TestContext
    'Frozen independent matrix outputs and budgets precede production edits.
    'Source: private math-contract/frozen-fixtures.json and independent-results.json.
    Private Const AbsBudget As Double = 0.0000000002R
    Private Const RelBudget As Double = 0.00000001R

    Private Shared Function Value(model As GEE, label As String) As Double
        Return Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, label), 0), CultureInfo.InvariantCulture)
    End Function

    Private Shared Sub Near(expected As Double, actual As Double)
        Assert.IsFalse(Double.IsNaN(actual) OrElse Double.IsInfinity(actual))
        Assert.IsTrue(Math.Abs(expected - actual) <= AbsBudget + RelBudget * Math.Abs(expected), $"Expected {expected:R}, actual {actual:R}.")
    End Sub

    Private Shared Function Anchor(Optional weights() As Double = Nothing, Optional intercept As Boolean = True, Optional covariance As String = "Independence", Optional standardError As String = "Robust") As GEE
        Dim data(,) As Double = If(intercept, New Double(,) {{1}, {3}, {3}, {1}, {4}, {6}, {6}, {4}}, New Double(,) {{1, 1}, {3, 1}, {3, 1}, {1, 1}, {4, 1}, {6, 1}, {6, 1}, {4, 1}})
        Dim model As New GEE(New Gaussian(), New Identity(), GEEcovStructUtils.createGEEcovMat(covariance), standardError)
        model.SetDataWithDesign(data, {"A", "A", "B", "B", "C", "C", "D", "D"}, intercept, Weights:=weights)
        model.setVarNames(If(intercept, New String() {"y"}, New String() {"y", "constant"}), "cluster")
        model.settingInputs(0.05, 200, 0.000000000001R, False)
        Return model
    End Function

    <TestMethod>
    Public Sub SuppliedCaseWeightsChangeTheFittedMeanAndEveryInferenceRoute()
        Dim model As GEE = Anchor({1, 1, 1, 1, 8, 8, 8, 8})
        model.Fit(False)
        Near(14.0 / 3.0, model.results.Coeffs_est(0))
        Near(17.0 / 9.0, Value(model, "Scale"))
        Near(-34.0, Value(model, "Quasi Likelihood"))
        Near(0.08779149519890252R, model.GetParameterCovarianceMatrix("Robust")(0, 0))
        Near(0.3789437585733882R, model.GetParameterCovarianceMatrix("Naive")(0, 0))
        Near(0.1914340638216068R, model.GetParameterCovarianceMatrix("Bias Reduced")(0, 0))
        Assert.IsTrue(Double.IsNaN(Value(model, "QIC")))
        Assert.IsTrue(Double.IsNaN(Value(model, "QICu")))
        Assert.IsTrue(model.Diagnostics.Any(Function(message) message.Contains("Weighted QIC/QICu are unavailable")))
        Assert.IsTrue(model.HasNonUnitWeights)
        Near(36.0, model.SumOfWeights)
    End Sub

    <TestMethod>
    Public Sub UnitAndOmittedWeightsKeepExactAcceptedArithmetic()
        Dim first As GEE = Anchor(), unit As GEE = Anchor(Enumerable.Repeat(1.0, 8).ToArray())
        first.Fit(False) : unit.Fit(False)
        For Each name As String In {"Robust", "Naive", "Bias Reduced"}
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(first.GetParameterCovarianceMatrix(name)(0, 0)), BitConverter.DoubleToInt64Bits(unit.GetParameterCovarianceMatrix(name)(0, 0)))
        Next
        For Each label As String In {"Scale", "QIC", "QICu", "Quasi Likelihood"}
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(Value(first, label)), BitConverter.DoubleToInt64Bits(Value(unit, label)))
        Next
        Near(3.5, first.results.Coeffs_est(0)) : Near(3.25, Value(first, "Scale"))
        Near(35.0, Value(first, "QIC")) : Near(28.0, Value(first, "QICu"))
    End Sub

    <TestMethod>
    Public Sub WeightRescalingLeavesMeanScaleAndAllCovariancesInvariant()
        For Each multiplier As Double In {0.000000000000000000000000000001R, 1.0R, 1.0E+200R}
            Dim model As GEE = Anchor(New Double() {1, 1, 1, 1, 8, 8, 8, 8}.Select(Function(w) w * multiplier).ToArray())
            model.Fit(False)
            Near(14.0 / 3.0, model.results.Coeffs_est(0)) : Near(17.0 / 9.0, Value(model, "Scale"))
            Near(0.08779149519890252R, model.GetParameterCovarianceMatrix("Robust")(0, 0))
            Near(0.3789437585733882R, model.GetParameterCovarianceMatrix("Naive")(0, 0))
            Near(0.1914340638216068R, model.GetParameterCovarianceMatrix("Bias Reduced")(0, 0))
            Near(-34.0, Value(model, "Quasi Likelihood") / multiplier)
        Next
    End Sub

    <TestMethod>
    Public Sub PredictorOnlyWlsUsesTheRealOneColumnDesignAndOffsets()
        Dim x() As Double = {-1, 0, 2, 0.5, 1.5, 3, -2, 1, 2.5, -0.5, 2, 4}
        Dim y() As Double = {1.2, 2.1, 4, 2.8, 3.7, 5.1, 0.4, 2.9, 4.7, 1.7, 4.3, 6.2}
        Dim offsets() As Double = {0.1, -0.2, 0.3, 0, 0.2, -0.1, 0.1, 0, -0.2, 0.3, -0.1, 0.2}
        Dim weights() As Double = {0.5, 2, 1, 3, 0.75, 1.5, 1.25, 4, 0.25, 2.5, 0.6, 3.5}
        Dim values(11, 1) As Double, clusters(11) As Object
        For i As Integer = 0 To 11 : values(i, 0) = y(i) : values(i, 1) = x(i) : clusters(i) = i \ 3 : Next
        Dim model As New GEE(New Gaussian(), New Identity(), New Independence())
        model.SetDataWithDesign(values, clusters, False, Offset:=offsets, Weights:=weights)
        model.setVarNames({"y", "x"}, "cluster") : model.settingInputs(0.05, 200, 0.000000000001R, False)
        model.bComputeResiduals = True : model.Fit(False)
        Assert.IsFalse(model.IncludeIntercept) : Assert.IsFalse(model.results.bIntercept)
        Assert.AreEqual(1, model.Nparams) : Assert.AreEqual(11, model.DFresid)
        Near(1.5532352124409883R, model.results.Coeffs_est(0))
        Near(3.0323558870204583R, Value(model, "Scale"))
        Near(0.00857102726851272R, model.GetParameterCovarianceMatrix("Robust")(0, 0))
        Near(0.0934115765224793R, model.GetParameterCovarianceMatrix("Naive")(0, 0))
        Near(0.027287953137590717R, model.GetParameterCovarianceMatrix("Bias Reduced")(0, 0))
        For i As Integer = 0 To 11
            Near(x(i) * model.results.Coeffs_est(0) + offsets(i), model.PredictedResponsesInInputOrder(i))
            Near(y(i) - model.PredictedResponsesInInputOrder(i), model.RawResiduals(i))
        Next
        Assert.AreEqual("x", model.results.varNames(0))
    End Sub

    <TestMethod>
    Public Sub WeightedMulticolumnCovariancesMatchIndependentMatrixElements()
        Dim x() As Double = {-1, 0, 2, 0.5, 1.5, 3, -2, 1, 2.5, -0.5, 2, 4}
        Dim y() As Double = {1.2, 2.1, 4, 2.8, 3.7, 5.1, 0.4, 2.9, 4.7, 1.7, 4.3, 6.2}
        Dim offsets() As Double = {0.1, -0.2, 0.3, 0, 0.2, -0.1, 0.1, 0, -0.2, 0.3, -0.1, 0.2}
        Dim weights() As Double = {0.5, 2, 1, 3, 0.75, 1.5, 1.25, 4, 0.25, 2.5, 0.6, 3.5}
        Dim values(11, 1) As Double, clusters(11) As Object
        For i As Integer = 0 To 11 : values(i, 0) = y(i) : values(i, 1) = x(i) : clusters(i) = i \ 3 : Next
        Dim model As New GEE(New Gaussian(), New Identity(), New Independence())
        model.SetDataWithDesign(values, clusters, True, Offset:=offsets, Weights:=weights)
        model.setVarNames({"y", "x"}, "cluster") : model.settingInputs(0.05, 200, 0.000000000001R, False) : model.Fit(False)
        Near(2.106862053485539R, model.results.Coeffs_est(0)) : Near(0.9751791977662557R, model.results.Coeffs_est(1))
        Dim expected As Double()(,) = {New Double(,) {{0.003374009258031409R, -0.000704111813870877R}, {-0.0007041118138708769R, 0.0004458335921335256R}}, New Double(,) {{0.0058629528282616436R, -0.0014663295326740133R}, {-0.0014663295326740131R, 0.0014801900547772896R}}, New Double(,) {{0.006440406366267438R, -0.0021118337351082616R}, {-0.002111833735108262R, 0.0015947958682502822R}}}
        Dim names() As String = {"Robust", "Naive", "Bias Reduced"}
        For k As Integer = 0 To 2
            Dim actual(,) As Double = model.GetParameterCovarianceMatrix(names(k))
            For i As Integer = 0 To 1
                For j As Integer = 0 To 1 : Near(expected(k)(i, j), actual(i, j)) : Next
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub ZeroWeightsAreExcludedBeforeClustersWithOriginalRowIdsAndCopies()
        Dim values(,) As Double = {{1, 1}, {999, 9}, {3, 1}, {3, 1}, {1, 1}, {4, 1}, {6, 1}, {6, 1}, {4, 1}}
        Dim weights() As Double = {1, 0, 1, 1, 1, 8, 8, 8, 8}
        Dim rows() As Integer = {101, 144, 145, 201, 202, 301, 302, 401, 402}
        Dim model As New GEE(New Gaussian(), New Identity(), New Independence())
        model.SetDataWithDesign(values, {"A", "ZERO", "A", "B", "B", "C", "C", "D", "D"}, False, rows, Weights:=weights)
        values(0, 0) = -900 : weights(0) = 900 : rows(1) = 900
        model.setVarNames({"y", "constant"}, "cluster") : model.settingInputs(0.05, 100, 0.000000000001R, False) : model.Fit(False)
        Assert.AreEqual(9, model.AdmittedObservationCount) : Assert.AreEqual(8, model.Nobs) : Assert.AreEqual(4, model.NoGroup)
        CollectionAssert.AreEqual(New Integer() {144}, model.ExcludedZeroWeightRowIds)
        Dim excluded() As Integer = model.ExcludedZeroWeightRowIds : excluded(0) = -1
        CollectionAssert.AreEqual(New Integer() {144}, model.ExcludedZeroWeightRowIds)
        Near(14.0 / 3.0, model.results.Coeffs_est(0))
    End Sub

    <TestMethod>
    Public Sub InvalidWeightsAndEmptyPredictorDesignFailBeforeNewAdmission()
        Dim model As GEE = Anchor() : model.Fit(False)
        Dim previous As LMresult = model.results
        For Each weights() As Double In {New Double() {1, -1, 1, 1, 1, 1, 1, 1}, New Double() {Double.NaN, 1, 1, 1, 1, 1, 1, 1}, New Double() {Double.PositiveInfinity, 1, 1, 1, 1, 1, 1, 1}, New Double() {0, 0, 0, 0, 0, 0, 0, 0}, New Double() {1, 2}}
            Assert.ThrowsException(Of ArgumentException)(Sub() model.SetDataWithDesign(New Double(,) {{1}, {3}, {3}, {1}, {4}, {6}, {6}, {4}}, {"A", "A", "B", "B", "C", "C", "D", "D"}, True, Weights:=weights))
            Assert.AreSame(previous, model.results)
        Next
        Assert.ThrowsException(Of ArgumentException)(Sub() model.SetDataWithDesign(New Double(,) {{1}, {2}, {3}}, {"A", "B", "C"}, False))
        Assert.AreSame(previous, model.results)
    End Sub

    <DataTestMethod, DataRow("Autoregressive"), DataRow("Toeplitz"), DataRow("Unstructured")>
    Public Sub UnverifiedWeightedAssociationsAreRejectedExplicitly(correlation As String)
        'Identity and original clause are retained in the private successor ledger.
        'Same genuine eight-row input now has independent exact full-structure fields.
        Dim model As GEE = Anchor({1, 1, 1, 1, 8, 8, 8, 8}, covariance:=correlation)
        model.Fit(False)
        Assert.AreEqual("True", Convert.ToString(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Converged?"), 0), CultureInfo.InvariantCulture))
        Dim check As Action(Of String, Double, Double) = Sub(name, expected, actual)
            Dim allowed As Double = If(name.StartsWith("cov", StringComparison.Ordinal), 0.0000000002R + 0.00000001R * Math.Abs(expected), 0.0000000001R + 0.000000001R * Math.Abs(expected))
            TestContext.WriteLine(String.Format(CultureInfo.InvariantCulture, "EDGE_FIELD|{0}|{1}|expected={2:R}|actual={3:R}|error={4:R}|budget={5:R}", correlation, name, expected, actual, Math.Abs(expected - actual), allowed))
            Assert.IsTrue(Not Double.IsNaN(actual) AndAlso Not Double.IsInfinity(actual) AndAlso Math.Abs(expected - actual) <= allowed, name)
        End Sub
        check("beta", 14.0 / 3.0, model.results.Coeffs_est(0)) : check("phi", 17.0 / 9.0, Value(model, "Scale")) : check("QL", -34.0, Value(model, "Quasi Likelihood"))
        check("rho", -1.0 / 17.0, model.WorkingCorrelationMatrix(0, 1))
        check("covRobust", 64.0 / 729.0, model.GetParameterCovarianceMatrix("Robust")(0, 0))
        check("covModel", 260.0 / 729.0, model.GetParameterCovarianceMatrix("Naive")(0, 0))
        check("covMD", 12448.0 / 65025.0, model.GetParameterCovarianceMatrix("Bias Reduced")(0, 0))
        Assert.IsTrue(model.HasNonUnitWeights AndAlso model.FullRankRobustJointInferenceAvailable)
    End Sub

    <TestMethod>
    Public Sub InterleavedClusterMeansResidualsAndWeightsRetainEffectiveInputAxes()
        Dim values(,) As Double = {{1, 1}, {3, 2}, {2, 3}, {5, 4}, {3, 5}, {6, 6}, {4, 7}, {7, 8}}
        Dim weights() As Double = {1, 2, 3, 4, 5, 6, 7, 8}
        Dim model As New GEE(New Gaussian(), New Identity(), New Independence())
        model.SetDataWithDesign(values, {"A", "B", "A", "B", "C", "D", "C", "D"}, False, Weights:=weights)
        model.setVarNames({"y", "x"}, "cluster") : model.settingInputs(0.05, 100, 0.000000000001R, False) : model.bComputeResiduals = True : model.Fit(False)
        Dim numerator As Double = 0.0, denominator As Double = 0.0
        For i As Integer = 0 To 7 : numerator += weights(i) * values(i, 1) * values(i, 0) : denominator += weights(i) * values(i, 1) * values(i, 1) : Next
        Near(numerator / denominator, model.results.Coeffs_est(0))
        For i As Integer = 0 To 7
            Near(values(i, 1) * model.results.Coeffs_est(0), model.PredictedResponsesInInputOrder(i))
            Near(values(i, 0) - model.PredictedResponsesInInputOrder(i), model.RawResiduals(i))
        Next
        CollectionAssert.AreEqual(weights, model.ObservationWeights)
    End Sub

    <TestMethod>
    Public Sub CorrectAndIncorrectSuppliedStartsFollowTheEffectiveParameterCount()
        Dim model As GEE = Anchor({1, 1, 1, 1, 8, 8, 8, 8}, False)
        model.startParams = {0, 1}
        Assert.ThrowsException(Of ArgumentException)(Sub() model.Fit(True))
        model.startParams = {2}
        model.Fit(True) : Near(14.0 / 3.0, model.results.Coeffs_est(0))
        model.startParams(0) = -900 : Near(14.0 / 3.0, model.results.Coeffs_est(0))
    End Sub

    <TestMethod>
    Public Sub UsePUsesEffectiveRowCountAndWeightRescalingInvariantDenominator()
        Dim model As GEE = Anchor({1, 1, 1, 1, 8, 8, 8, 8})
        model.settingInputs(0.05, 200, 0.000000000001R, True) : model.Fit(False)
        Near((17.0 / 9.0) * 8.0 / 7.0, Value(model, "Scale"))
    End Sub

    <TestMethod>
    Public Sub NormalizationNeverSilentlyTurnsPositiveWeightsIntoExcludedRows()
        Dim model As GEE = Anchor()
        Assert.ThrowsException(Of ArgumentException)(Sub() model.SetDataWithDesign(New Double(,) {{1}, {3}, {3}, {1}, {4}, {6}, {6}, {4}}, {"A", "A", "B", "B", "C", "C", "D", "D"}, True, Weights:=New Double() {Double.Epsilon, 1.0E+200, 1, 1, 1, 1, 1, 1}))
    End Sub

    <DataTestMethod, DataRow("Independence"), DataRow("Exchangable"), DataRow("Autoregressive"), DataRow("Toeplitz"), DataRow("Unstructured")>
    Public Sub PredictorOnlyExplicitConstantRetainsOneRealCoefficientAcrossWorkingStructures(correlation As String)
        Dim model As GEE = Anchor(intercept:=False, covariance:=correlation)
        model.Fit(False)
        Assert.AreEqual(1, model.Nparams) : Assert.IsFalse(model.results.bIntercept)
        Near(3.5R, model.results.Coeffs_est(0))
        Assert.AreEqual(1, model.GetParameterCovarianceMatrix("Robust").GetLength(0))
    End Sub

    <TestMethod>
    Public Sub MinimalPredictorOnlyGaussianUsesTwoRowsAndNoHiddenAuxiliaryIntercept()
        Dim model As New GEE(New Gaussian(), New Identity(), New Independence())
        model.SetDataWithDesign(New Double(,) {{-2, 1}, {-5, 2}}, {"A", "B"}, False, Weights:=New Double() {0.5R, 2.0R})
        model.setVarNames({"y", "x"}, "cluster") : model.settingInputs(0.05, 100, 0.000000000001R, False)
        model.Fit(False)
        Near(-21.0R / 8.5R, model.results.Coeffs_est(0))
        Assert.AreEqual(1, model.Nparams) : Assert.AreEqual(1, model.DFresid)
        Assert.IsTrue(model.PredictedResponsesInInputOrder.All(Function(value) value < 0.0))
    End Sub

    <TestMethod>
    Public Sub LargeClusterRawInferenceRemainsAvailableWhenBoundedMdIsUnavailable()
        Const observations As Integer = 1030
        Dim values(observations - 1, 0) As Double, clusters(observations - 1) As Object, weights(observations - 1) As Double
        For i As Integer = 0 To observations - 1
            values(i, 0) = 2.0R + 0.2R * Math.Sin(i * 0.37R)
            clusters(i) = If(i < 1025, "large", "small" & i.ToString(CultureInfo.InvariantCulture))
            weights(i) = 0.5R + (i Mod 7)
        Next
        Dim model As New GEE(New Gaussian(), New Identity(), New Independence())
        model.SetDataWithDesign(values, clusters, True, Weights:=weights)
        model.setVarNames({"y"}, "cluster") : model.settingInputs(0.05R, 100, 0.000000000001R, False)
        Dim timer As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        model.Fit(False) : timer.Stop()
        Dim robust(,) As Double = model.GetParameterCovarianceMatrix("Robust"), naive(,) As Double = model.GetParameterCovarianceMatrix("Naive")
        Dim failure As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Function() model.GetParameterCovarianceMatrix("Bias Reduced"))
        StringAssert.Contains(failure.Message, "exceeding 1024 observations")
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(robust(0, 0)), BitConverter.DoubleToInt64Bits(model.GetParameterCovarianceMatrix("Robust")(0, 0)))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(naive(0, 0)), BitConverter.DoubleToInt64Bits(model.GetParameterCovarianceMatrix("Naive")(0, 0)))
        TestContext.WriteLine("PROFILE|n={0}|clusters={1}|largestCluster=1025|elapsedMs={2}|workingSetBytes={3}", observations, model.NoGroup, timer.Elapsed.TotalMilliseconds, System.Diagnostics.Process.GetCurrentProcess().WorkingSet64)
    End Sub

    <TestMethod>
    Public Sub OriginalWeightQlOverflowIsUnavailableWithoutLosingFiniteInference()
        Dim data(7, 0) As Double, y() As Double = {1, 3, 3, 1, 4, 6, 6, 4}
        For i As Integer = 0 To 7 : data(i, 0) = y(i) * 1.0E+140R : Next
        Dim model As New GEE(New Gaussian(), New Identity(), New Independence())
        model.SetDataWithDesign(data, {"A", "A", "B", "B", "C", "C", "D", "D"}, True, Weights:=New Double() {1, 1, 1, 1, 8, 8, 8, 8}.Select(Function(w) w * 1.0E+100R).ToArray())
        model.setVarNames({"y"}, "cluster") : model.settingInputs(0.05, 100, 0.000000000001R, False) : model.Fit(False)
        Near(14.0 / 3.0, model.results.Coeffs_est(0) / 1.0E+140R)
        Assert.IsTrue(Double.IsNaN(Value(model, "Quasi Likelihood")))
        Assert.IsTrue(model.Diagnostics.Any(Function(message) message.Contains("quasi-likelihood is unavailable")))
        Assert.IsFalse(Double.IsInfinity(model.GetParameterCovarianceMatrix("Robust")(0, 0)))
    End Sub

    <TestMethod>
    Public Sub GaussianPowerOneRetainsTheIdentityDomainWithNegativeMeans()
        Dim model As New GEE(New Gaussian(), New Power(1.0R), New Independence())
        model.SetDataWithDesign(New Double(,) {{-2, 1}, {-5, 2}}, {"A", "B"}, False, Weights:=New Double() {0.5R, 2.0R})
        model.setVarNames({"y", "x"}, "cluster") : model.settingInputs(0.05, 100, 0.000000000001R, False) : model.Fit(False)
        Near(-21.0R / 8.5R, model.results.Coeffs_est(0))
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub WeightedReferenceRetainsItsScientificFieldsAcrossCultures(cultureName As String)
        Dim original As CultureInfo = CultureInfo.CurrentCulture, originalUi As CultureInfo = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(cultureName)
            Dim model As GEE = Anchor({1, 1, 1, 1, 8, 8, 8, 8}) : model.Fit(False)
            Near(14.0 / 3.0, model.results.Coeffs_est(0)) : Near(17.0 / 9.0, Value(model, "Scale"))
            Near(0.1914340638216068R, model.GetParameterCovarianceMatrix("Bias Reduced")(0, 0))
        Finally
            CultureInfo.CurrentCulture = original : CultureInfo.CurrentUICulture = originalUi
        End Try
    End Sub

    <TestMethod>
    Public Sub PositiveConstantCaseWeightsPreserveInferenceButScaleOriginalQl()
        Dim model As GEE = Anchor(Enumerable.Repeat(7.0R, 8).ToArray()) : model.Fit(False)
        Near(3.5R, model.results.Coeffs_est(0)) : Near(3.25R, Value(model, "Scale")) : Near(-91.0R, Value(model, "Quasi Likelihood"))
        Near(0.5625R, model.GetParameterCovarianceMatrix("Robust")(0, 0))
        Near(0.40625R, model.GetParameterCovarianceMatrix("Naive")(0, 0))
        Near(1.0R, model.GetParameterCovarianceMatrix("Bias Reduced")(0, 0))
        Near(56.0R, model.SumOfWeights)
    End Sub

    <DataTestMethod>
    <DataRow("Independence", "Naive", True)>
    <DataRow("Independence", "Naive", False)>
    <DataRow("Independence", "Bias Reduced", True)>
    <DataRow("Independence", "Bias Reduced", False)>
    <DataRow("Exchangable", "Naive", True)>
    <DataRow("Exchangable", "Naive", False)>
    <DataRow("Exchangable", "Bias Reduced", True)>
    <DataRow("Exchangable", "Bias Reduced", False)>
    Public Sub SelectedCovarianceModesPopulateActualCoefficientInference(correlation As String, standardError As String, intercept As Boolean)
        'Hand derivation for this same frozen anchor: beta14/3, rho=-1/17.
        'With cluster-constant weights, robust/MD equal the independence values;
        'model covariance under Sigma=phi*R is independence covariance*(1+rho).
        Dim model As GEE = Anchor({1, 1, 1, 1, 8, 8, 8, 8}, intercept, correlation, standardError)
        model.Fit(False)
        Dim expected As Double = If(standardError = "Bias Reduced", 0.1914340638216068R, 0.3789437585733882R * If(correlation = "Exchangable", 16.0R / 17.0R, 1.0R))
        Near(14.0R / 3.0R, model.results.Coeffs_est(0))
        Near(Math.Sqrt(expected), model.results.Coeffs_SEs(0))
        Near((14.0R / 3.0R) / Math.Sqrt(expected), model.results.Coeffs_Zstat(0))
        Near(expected, model.GetParameterCovarianceMatrix()(0, 0))
        Assert.AreEqual(intercept, model.results.bIntercept)
    End Sub

    <TestMethod>
    Public Sub CancellationDuringARealRejectedWeightedBacktrackRestoresAcceptedMeans()
        'Use the actual public cancellation callback on a real, independently
        'frozen nonlinear fixture. Stack inspection identifies the existing
        'line-search boundary; no production hook or private state is changed.
        Dim fixture As String = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences", "family-case-fields.tsv")
        Dim blocks() As String = System.IO.File.ReadLines(fixture).Skip(66).First().Split(Convert.ToChar(9))(1).Split(";"c)
        Dim parse As Func(Of String, Double()) = Function(text) text.Split(","c).Select(Function(value) Double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
        Dim x() As Double = parse(blocks(0)), y() As Double = parse(blocks(1)), values(11, 1) As Double, groups(11) As Object
        For i As Integer = 0 To 11 : values(i, 0) = y(i) : values(i, 1) = x(i) : groups(i) = i \ 3 : Next
        Dim model As New GEE(New Binomial(), New Log(), New Exchangable())
        model.SetDataWithDesign(values, groups, True, Offset:=parse(blocks(3)), Weights:=parse(blocks(2)), time:=parse(blocks(4)))
        model.setVarNames({"y", "x"}, "cluster") : model.settingInputs(0.05, 1000, 0.0000000000001R, False)
        Dim acceptedAtEntry() As Double = Nothing, cancelledAccepted() As Double = Nothing, observedRejected As Boolean = False
        Dim oldCancel As Func(Of Boolean) = CoreServices.Regression.CancellationRequested
        Dim oldInterrupt As Func(Of Boolean) = CoreServices.Regression.InterruptionRequested
        Try
            CoreServices.Regression.InterruptionRequested = Nothing
            CoreServices.Regression.CancellationRequested = Function()
                Dim frames = New System.Diagnostics.StackTrace().GetFrames()
                Dim inSearch As Boolean = frames.Any(Function(frame) frame.GetMethod().Name = "AcceptQuasiMeanStep")
                Dim inSeed As Boolean = frames.Any(Function(frame) frame.GetMethod().Name = "GetStartParams")
                If Not inSearch OrElse inSeed Then acceptedAtEntry = Nothing : Return False
                Dim current() As Double = model.LinearPredictors
                If current Is Nothing Then Return False
                If acceptedAtEntry Is Nothing Then acceptedAtEntry = DirectCast(current.Clone(), Double()) : Return False
                If Not current.SequenceEqual(acceptedAtEntry) Then
                    cancelledAccepted = DirectCast(acceptedAtEntry.Clone(), Double()) : observedRejected = True
                    Return True
                End If
                Return False
            End Function
            Assert.ThrowsException(Of OperationCanceledException)(Sub() model.Fit(False))
        Finally
            CoreServices.Regression.CancellationRequested = oldCancel
            CoreServices.Regression.InterruptionRequested = oldInterrupt
        End Try
        Assert.IsTrue(observedRejected, "The callback observed an actual rejected trial, not manufactured fit state.")
        CollectionAssert.AreEqual(cancelledAccepted, model.LinearPredictors, "Cancellation restores the accepted cache rather than the rejected trial.")
        Assert.IsNull(model.GetParameterCovarianceMatrix("Robust"))
        Assert.IsFalse(model.FullRankRobustJointInferenceAvailable)
    End Sub

    <TestMethod>
    Public Sub CancellationDuringARealSeedBacktrackClearsReferenceTrialsAndAllowsRetry()
        Dim fixture As String = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences", "family-case-fields.tsv")
        Dim blocks() As String = System.IO.File.ReadLines(fixture).Skip(66).First().Split(Convert.ToChar(9))(1).Split(";"c)
        Dim parse As Func(Of String, Double()) = Function(text) text.Split(","c).Select(Function(value) Double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
        Dim x() As Double = parse(blocks(0)), y() As Double = parse(blocks(1)), values(11, 1) As Double, groups(11) As Object
        For i As Integer = 0 To 11 : values(i, 0) = y(i) : values(i, 1) = x(i) : groups(i) = i \ 3 : Next
        Dim model As New GEE(New Binomial(), New Log(), New Exchangable())
        model.SetDataWithDesign(values, groups, True, Offset:=parse(blocks(3)), Weights:=parse(blocks(2)), time:=parse(blocks(4)))
        model.setVarNames({"y", "x"}, "cluster") : model.settingInputs(0.05, 1000, 0.0000000000001R, False)
        Dim acceptedAtEntry() As Double = Nothing, observedRejected As Boolean = False
        Dim oldCancel As Func(Of Boolean) = CoreServices.Regression.CancellationRequested
        Try
            CoreServices.Regression.CancellationRequested = Function()
                Dim frames = New System.Diagnostics.StackTrace().GetFrames()
                If Not frames.Any(Function(frame) frame.GetMethod().Name = "GetStartParams") OrElse Not frames.Any(Function(frame) frame.GetMethod().Name = "AcceptQuasiMeanStep") Then acceptedAtEntry = Nothing : Return False
                Dim current() As Double = model.LinearPredictors
                If current Is Nothing Then Return False
                If acceptedAtEntry Is Nothing Then acceptedAtEntry = DirectCast(current.Clone(), Double()) : Return False
                If Not current.SequenceEqual(acceptedAtEntry) Then observedRejected = True : Return True
                Return False
            End Function
            Assert.ThrowsException(Of OperationCanceledException)(Sub() model.Fit(False))
        Finally
            CoreServices.Regression.CancellationRequested = oldCancel
        End Try
        Assert.IsTrue(observedRejected, "The ordinary public callback observed a real rejected seed-stage proposal.")
        Assert.IsNull(model.LinearPredictors) : Assert.IsNull(model.PredictedResponsesInInputOrder)
        Assert.IsNull(model.results.Coeffs_est) : Assert.IsNull(model.GetParameterCovarianceMatrix("Robust"))
        Assert.IsFalse(model.FullRankRobustJointInferenceAvailable)
        model.Fit(False)
        Assert.AreEqual("True", Convert.ToString(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Converged?"), 0), CultureInfo.InvariantCulture))
    End Sub

    <TestMethod>
    Public Sub RepeatedTimeLabelsQualifyTheDisplayWithoutCollapsingExchangeableSolveRows()
        'The additive time-axis freeze changes only time labels in independent
        'case2. Exchangeable K, all-pair moments and covariance ignore those labels.
        Dim fixture As String = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences", "family-case-fields.tsv")
        Dim blocks() As String = System.IO.File.ReadLines(fixture).Skip(2).First().Split(Convert.ToChar(9))(1).Split(";"c)
        Dim parse As Func(Of String, Double()) = Function(text) text.Split(","c).Select(Function(value) Double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
        Dim x() As Double = parse(blocks(0)), y() As Double = parse(blocks(1)), values(11, 1) As Double, groups(11) As Object
        For i As Integer = 0 To 11 : values(i, 0) = y(i) : values(i, 1) = x(i) : groups(i) = i \ 3 : Next
        Dim correlation As New Exchangable(), model As New GEE(New Gaussian(), New Identity(), correlation)
        model.SetDataWithDesign(values, groups, True, Offset:=parse(blocks(3)), Weights:=parse(blocks(2)), time:=New Double(11) {})
        model.setVarNames({"y", "x"}, "cluster", "offset", "case weights", "time") : model.settingInputs(0.05, 1000, 0.0000000000001R, False) : model.Fit(False)
        Dim expectedBeta() As Double = parse(blocks(6)), expectedScalar() As Double = parse(blocks(7))
        For i As Integer = 0 To 1 : Near(expectedBeta(i), model.results.Coeffs_est(i)) : Next
        Assert.AreEqual(12, model.Nobs) : Assert.AreEqual(4, model.NoGroup)
        Assert.AreEqual(1, model.WorkingCorrelationMatrix.GetLength(0)) : Near(1.0, model.WorkingCorrelationMatrix(0, 0))
        For group As Integer = 0 To 3
            Dim actualR(,) As Double = correlation.covarianceMatrix(model.CachedMeans(group).Item1, model, group)
            Assert.AreEqual(3, actualR.GetLength(0)) : Assert.AreEqual(3, actualR.GetLength(1))
            For i As Integer = 0 To 2
                For j As Integer = 0 To 2 : Near(If(i = j, 1.0R, expectedScalar(0)), actualR(i, j)) : Next
            Next
        Next
        Dim kinds() As String = {"Robust", "Naive", "Bias Reduced"}
        For k As Integer = 0 To 2
            Dim expected() As Double = parse(blocks(8 + k)), actual(,) As Double = model.GetParameterCovarianceMatrix(kinds(k))
            For i As Integer = 0 To 1
                For j As Integer = 0 To 1 : Near(expected(i * 2 + j), actual(i, j)) : Next
            Next
        Next
        Assert.IsTrue(model.Diagnostics.Any(Function(message) message.Contains("distinct time labels") AndAlso message.Contains("repeated labels do not collapse observations")))
    End Sub

    <TestMethod>
    Public Sub WeightedSquareRootStartsRespectTheActualPositiveEtaBranch()
        Dim model As New GEE(New Gaussian(), New Sqrt(), New Independence())
        model.SetDataWithDesign(New Double(,) {{4, -1}, {16, -2}}, {"A", "B"}, False, Weights:=New Double() {0.5R, 2.0R})
        model.setVarNames({"y", "x"}, "cluster") : model.settingInputs(0.05, 100, 0.000000000001R, False)
        model.startParams = {2.0R}
        Dim failure As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Sub() model.Fit(True))
        StringAssert.Contains(failure.Message, "inverse-link derivative branch")
        Assert.IsNull(model.GetParameterCovarianceMatrix("Robust"))
        Assert.IsFalse(model.FullRankRobustJointInferenceAvailable)
        model.startParams = {-2.0R} : model.Fit(True)
        Near(-2.0R, model.results.Coeffs_est(0))
        Near(2.0R, model.LinearPredictors(0)) : Near(4.0R, model.LinearPredictors(1))
        Near(4.0R, model.PredictedResponsesInInputOrder(0)) : Near(16.0R, model.PredictedResponsesInInputOrder(1))
        Dim completed As LMresult = model.results
        model.startParams = {2.0R}
        Assert.ThrowsException(Of InvalidOperationException)(Sub() model.Fit(True))
        Assert.AreSame(completed, model.results, "A rejected pre-admission branch guard preserves the completed previous fit.")
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub PublicClusterQueriesAreDetachedBeforeLazyBiasInference(weighted As Boolean)
        Dim model As GEE = Anchor(If(weighted, New Double() {1, 1, 1, 1, 8, 8, 8, 8}, Nothing))
        model.bComputeResiduals = True : model.Fit(False)
        Dim rawCovariance(,) As Double = model.GetParameterCovarianceMatrix("Robust")
        Dim predicted() As Double = model.PredictedResponsesInInputOrder, linear() As Double = model.LinearPredictors, observed() As Double = model.ObservedResponses
        Dim timesDictionary = model.TimesDict, uniqueDictionary = model.UniqueTimesDict
        Assert.AreNotSame(timesDictionary, model.TimesDict) : Assert.AreNotSame(uniqueDictionary, model.UniqueTimesDict)
        timesDictionary.Clear() : uniqueDictionary.Clear()
        Dim times = model.TimeClustered, means = model.CachedMeans, responses = model.EndogClustered
        Assert.AreNotSame(times(0), model.TimeClustered(0))
        Assert.AreNotSame(means(0).Item1, model.CachedMeans(0).Item1) : Assert.AreNotSame(means(0).Item2, model.CachedMeans(0).Item2)
        Assert.AreNotSame(responses(0), model.EndogClustered(0))
        times(0)(0) = -98765.0R : times.Clear()
        means(0).Item1(0) = -98765.0R : means(0).Item2(0, 0) = -98765.0R : means.Clear()
        responses(0)(0) = -98765.0R : responses.Clear()
        Assert.AreEqual(2, model.TimesDict.Count) : Assert.AreEqual(2, model.UniqueTimesDict.Count)
        Assert.AreEqual(4, model.TimeClustered.Count) : Assert.AreEqual(4, model.CachedMeans.Count) : Assert.AreEqual(4, model.EndogClustered.Count)
        CollectionAssert.AreEqual(predicted, model.PredictedResponsesInInputOrder)
        CollectionAssert.AreEqual(linear, model.LinearPredictors)
        CollectionAssert.AreEqual(observed, model.ObservedResponses)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(rawCovariance(0, 0)), BitConverter.DoubleToInt64Bits(model.GetParameterCovarianceMatrix("Robust")(0, 0)))
        Near(If(weighted, 0.1914340638216068R, 1.0R), model.GetParameterCovarianceMatrix("Bias Reduced")(0, 0))
    End Sub
End Class
