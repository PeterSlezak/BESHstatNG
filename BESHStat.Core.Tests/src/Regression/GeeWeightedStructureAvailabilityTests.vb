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
Public Class GeeWeightedStructureAvailabilityTests
    Public Property TestContext As TestContext
    Private NotInheritable Class StepCount
        Implements IProgressReporter
        Friend Calls As Integer
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            Calls += 1
        End Sub
    End Class
    Private Shared Function ForFamily(name As String) As GEE
        Select Case name
            Case "Binomial" : Return New GEE(New Binomial(), New Logit(), New Independence())
            Case "Poisson" : Return New GEE(New Poisson(), New Log(), New Independence())
            Case "NegativeBinomial" : Return New GEE(New NegativeBinomial(0.8), New Log(), New Independence())
            Case "Gamma" : Return New GEE(New Gamma(), New Log(), New Independence())
            Case Else : Return New GEE(New Gaussian(), New Identity(), New Independence())
        End Select
    End Function
    Private Sub Check(field As String, expected As Double, actual As Double)
        Dim budget As Double = If(field.StartsWith("cov", StringComparison.Ordinal), 0.0000000002R + 0.00000001R * Math.Abs(expected), 0.0000000001R + 0.000000001R * Math.Abs(expected))
        TestContext.WriteLine(String.Format(CultureInfo.InvariantCulture, "AVAILABILITY_FIELD|{0}|expected={1:R}|actual={2:R}|error={3:R}|budget={4:R}", field, expected, actual, Math.Abs(expected - actual), budget))
        Assert.IsTrue(Not Double.IsNaN(actual) AndAlso Not Double.IsInfinity(actual) AndAlso Math.Abs(expected - actual) <= budget, field)
    End Sub

    <DataTestMethod, DataRow("Binomial"), DataRow("Poisson"), DataRow("NegativeBinomial"), DataRow("Gamma"), DataRow("Gaussian")>
    Public Sub NonunitEffectiveResponsesUseTheExistingFamilyPredicateBeforeAdmission(familyName As String)
        Dim model As GEE = ForFamily(familyName)
        Dim valid(,) As Double = If(familyName = "Binomial", New Double(,) {{0}, {0.5}, {1}, {0.25}}, New Double(,) {{0}, {0.5}, {1}, {2}})
        model.SetDataWithDesign(valid, {"A", "A", "B", "B"}, True, Weights:=New Double() {0.5, 1, 1.5, 2})
        Assert.AreEqual(4, model.Nobs)
        Dim invalid(,) As Double = DirectCast(valid.Clone(), Double(,))
        invalid(1, 0) = If(familyName = "Binomial", 1.1, If(familyName = "Gaussian", Double.NaN, -0.1))
        Assert.ThrowsException(Of ArgumentException)(Sub() model.SetDataWithDesign(invalid, {"A", "A", "B", "B"}, True, Weights:=New Double() {0.5, 1, 1.5, 2}))
        Assert.AreEqual(4, model.Nobs) : CollectionAssert.AreEqual(New Double() {valid(0, 0), valid(1, 0), valid(2, 0), valid(3, 0)}, model.ObservedResponses)
    End Sub

    <DataTestMethod, DataRow("Binomial"), DataRow("Poisson"), DataRow("NegativeBinomial"), DataRow("Gamma"), DataRow("Gaussian")>
    Public Sub ZeroExcludedInvalidResponseIsNotAnActiveFamilyObservation(familyName As String)
        Dim model As GEE = ForFamily(familyName), bad As Double = If(familyName = "Binomial", 2.0, If(familyName = "Gaussian", Double.NaN, -100.0))
        Dim data(,) As Double = If(familyName = "Binomial", New Double(,) {{0}, {bad}, {1}, {0.5}}, New Double(,) {{0}, {bad}, {1}, {2}})
        model.SetDataWithDesign(data, {"A", Nothing, "B", "C"}, True, {10, 23, 41, 70}, Weights:=New Double() {0.5, 0, 1.5, 2})
        Assert.AreEqual(4, model.AdmittedObservationCount) : Assert.AreEqual(3, model.Nobs)
        CollectionAssert.AreEqual(New Integer() {23}, model.ExcludedZeroWeightRowIds)
        CollectionAssert.AreEqual(New Double() {data(0, 0), data(2, 0), data(3, 0)}, model.ObservedResponses)
    End Sub

    <TestMethod>
    Public Sub RejectedWeightedResponsePreservesCurrentAdmittedGeneration()
        Dim model As New GEE(New Binomial(), New Logit(), New Independence())
        Dim data(,) As Double = {{0}, {1}, {0}, {1}, {1}, {0}, {1}, {0}}, weights() As Double = {1, 2, 3, 4, 5, 6, 7, 8}, groups() As Object = {"A", "A", "B", "B", "C", "C", "D", "D"}
        model.SetDataWithDesign(data, groups, True, Weights:=weights) : model.setVarNames({"y"}, "cluster")
        model.settingInputs(0.05, 1000, 0.0000000000001R, False) : model.Fit(False)
        Dim previous As LMresult = model.results, covariance(,) As Double = model.GetParameterCovarianceMatrix("Robust"), linear() As Double = model.LinearPredictors
        data(3, 0) = 2.0
        Assert.ThrowsException(Of ArgumentException)(Sub() model.SetDataWithDesign(data, groups, True, Weights:=weights))
        Assert.AreSame(previous, model.results) : CollectionAssert.AreEqual(covariance, model.GetParameterCovarianceMatrix("Robust")) : CollectionAssert.AreEqual(linear, model.LinearPredictors)
    End Sub

    <DataTestMethod, DataRow("Toeplitz-duplicate"), DataRow("Unstructured-duplicate"), DataRow("Unstructured-missing"), DataRow("Unstructured-zero-df"), DataRow("Toeplitz-missing-lag")>
    Public Sub UndefinedMappedAssociationIsRefusedBeforeNumericalFitting(scenario As String)
        Dim kind As String = If(scenario.StartsWith("Toeplitz", StringComparison.Ordinal), "Toeplitz", "Unstructured")
        Dim time() As Double
        If scenario.EndsWith("duplicate", StringComparison.Ordinal) Then
            time = {0, 0, 0, 1, 1, 2}
        ElseIf scenario = "Unstructured-missing" Then
            time = {0, 1, 0, 1, 1, 2, 1, 2}
        ElseIf scenario = "Unstructured-zero-df" Then
            time = {0, 1, 0, 2, 1, 2}
        Else
            time = {0, 1, 0, 1, 2, 3, 2, 3}
        End If
        Dim data(time.Length - 1, 0) As Double, weights(time.Length - 1) As Double, groups(time.Length - 1) As Object
        For row As Integer = 0 To time.Length - 1 : data(row, 0) = 1 + row : weights(row) = 0.5 + row * 0.25 : groups(row) = row \ 2 : Next
        Dim model As New GEE(New Gaussian(), New Identity(), GEEcovStructUtils.createGEEcovMat(kind)), progress As New StepCount()
        model.SetDataWithDesign(data, groups, True, Weights:=weights, time:=time) : model.setVarNames({"y"}, "cluster")
        model.settingInputs(0.05, 50, 0.0000000001R, scenario = "Unstructured-zero-df")
        Dim errorFound = Assert.ThrowsException(Of NotSupportedException)(Sub() model.Fit(False, progress:=progress))
        If scenario.EndsWith("duplicate", StringComparison.Ordinal) Then
            StringAssert.Contains(errorFound.Message, "duplicate mapped visits")
        ElseIf scenario = "Unstructured-zero-df" Then
            StringAssert.Contains(errorFound.Message, "count equal to p")
        ElseIf scenario = "Unstructured-missing" Then
            StringAssert.Contains(errorFound.Message, "missing pair")
        Else
            StringAssert.Contains(errorFound.Message, "every slot lag")
        End If
        Assert.AreEqual(0, progress.Calls) : Assert.IsNull(model.results.Coeffs_est)
        Assert.IsNull(model.LinearPredictors) : Assert.IsNull(model.PredictedResponsesInInputOrder) : Assert.IsNull(model.RawResiduals)
        Assert.IsNull(model.GetParameterCovarianceMatrix("Robust")) : Assert.IsNull(model.WorkingCorrelationMatrix)
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub CoupledDimensionAndPairWorkGuardsPrecedeJacobianAllocation(pairWork As Boolean)
        Dim model As GEE, data(,) As Double, groups() As Object, weights() As Double, time() As Double
        If pairWork Then
            Dim n As Integer = 130 * 128
            data = New Double(n - 1, 0) {} : groups = New Object(n - 1) {} : weights = New Double(n - 1) {} : time = New Double(n - 1) {}
            For row As Integer = 0 To n - 1 : data(row, 0) = 2 + 0.1 * (row Mod 3) : groups(row) = row \ 128 : weights(row) = 1 + (row Mod 2) : time(row) = row Mod 128 : Next
            model = New GEE(New Gaussian(), New Identity(), New Toeplitz())
            model.SetDataWithDesign(data, groups, True, Weights:=weights, time:=time)
        Else
            data = New Double(139, 128) {} : groups = New Object(139) {} : weights = New Double(139) {}
            For row As Integer = 0 To 139
                data(row, 0) = 1 + row * 0.001 : groups(row) = row \ 10 : weights(row) = 1 + (row Mod 2)
                If row < 128 Then data(row, row + 1) = 1.0
            Next
            model = New GEE(New Gaussian(), New Identity(), New Autoregressive())
            model.SetDataWithDesign(data, groups, False, Weights:=weights)
        End If
        model.setVarNames(New String() {"y"}.Concat(Enumerable.Range(1, data.GetLength(1) - 1).Select(Function(index) "x" & index)).ToArray(), "cluster")
        model.settingInputs(0.05, 50, 0.0000000001R, False)
        Dim progress As New StepCount(), errorFound = Assert.ThrowsException(Of NotSupportedException)(Sub() model.Fit(False, progress:=progress))
        StringAssert.Contains(errorFound.Message, If(pairWork, "1048576 physical-pair", "128-column coupled-solve"))
        Assert.AreEqual(0, progress.Calls) : Assert.IsNull(model.results.Coeffs_est) : Assert.IsNull(model.PredictedResponsesInInputOrder)
    End Sub

    <TestMethod>
    Public Sub AnalyticArFitSurvivesUnavailableDenseCorrelationAndBiasQueries()
        Const m As Integer = 1025, n As Integer = 4 * m
        Dim data(n - 1, 0) As Double, groups(n - 1) As Object, weights(n - 1) As Double, times(n - 1) As Double, rows(n - 1) As Integer
        Dim signs() As Double = {1, -1, 1, -1}, factors() As Double = {1, 1, 2, 2}, period() As Double = {1, 1, -1, -1}, baseWeights() As Double = {1, 4, 1, 4}
        For group As Integer = 0 To 3
            For visit As Integer = 0 To m - 1
                Dim row As Integer = group * m + visit
                data(row, 0) = 2 + signs(group) * period(visit Mod 4) : groups(row) = group : weights(row) = factors(group) * baseWeights(visit Mod 4) : rows(row) = 3 + 4 * row
            Next
        Next
        Dim model As New GEE(New Gaussian(), New Identity(), New Autoregressive())
        model.SetDataWithDesign(data, groups, True, rows, Weights:=weights, time:=times) : model.setVarNames({"y"}, "cluster", strWeightsName:="case weights", strTimeName:="repeated label")
        model.settingInputs(0.05, 1000, 0.0000000000001R, False) : model.Fit(False)
        Assert.AreEqual("True", Convert.ToString(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Converged?"), 0), CultureInfo.InvariantCulture))
        Check("beta", 2.0, model.results.Coeffs_est(0)) : Check("phi", 1.0, Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Scale"), 0), CultureInfo.InvariantCulture))
        Check("QL", -7683.0, Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Quasi Likelihood"), 0), CultureInfo.InvariantCulture))
        Check("covRobust", 10.0 / (15366.0 * 15366.0), model.GetParameterCovarianceMatrix("Robust")(0, 0))
        Check("covModel", 87050.0 / (15366.0 * 15366.0), model.GetParameterCovarianceMatrix("Naive")(0, 0))
        Assert.IsTrue(model.WorkingCorrelationUsesObservationPositions AndAlso model.FullRankRobustJointInferenceAvailable)
        Assert.IsNull(model.WorkingCorrelationMatrix) : Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("dense positional working-correlation matrix is unavailable")))
        Dim tables = model.wrapResults() : Assert.IsTrue(tables.Count >= 5)
        Dim covariance(,) As Double = model.GetParameterCovarianceMatrix("Robust")
        Dim errorFound = Assert.ThrowsException(Of InvalidOperationException)(Sub() model.GetParameterCovarianceMatrix("Bias Reduced"))
        StringAssert.Contains(errorFound.Message, "1024") : CollectionAssert.AreEqual(covariance, model.GetParameterCovarianceMatrix("Robust"))
        Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("nondense weighted Independence reference kernel")))
    End Sub
    Private Shared Function EightRowModel(kind As String, Optional maxiter As Integer = 1000) As GEE
        Dim model As New GEE(New Gaussian(), New Identity(), GEEcovStructUtils.createGEEcovMat(kind))
        model.SetDataWithDesign(New Double(,) {{1}, {3}, {3}, {1}, {4}, {6}, {6}, {4}}, {"A", "A", "B", "B", "C", "C", "D", "D"}, True, Weights:=New Double() {1, 1, 1, 1, 8, 8, 8, 8})
        model.setVarNames({"y"}, "cluster") : model.settingInputs(0.05, maxiter, 0.0000000000001R, False)
        Return model
    End Function
    Private NotInheritable Class StopAtAcceptedFullAssociation
        Implements IProgressReporter
        Friend Model As GEE
        Friend Armed As Boolean
        Friend Means() As Double, Linear() As Double, Correlation(,) As Double
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            If Not Armed AndAlso message IsNot Nothing AndAlso message.Contains("Weighted GEE full association") Then
                Means = Model.PredictedResponsesInInputOrder : Linear = Model.LinearPredictors : Correlation = Model.WorkingCorrelationMatrix : Armed = True
            End If
        End Sub
    End Class
    Private Shared Function IsConverged(model As GEE) As Boolean
        Return Convert.ToString(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Converged?"), 0), CultureInfo.InvariantCulture) = "True"
    End Function

    <DataTestMethod, DataRow("AR1", False), DataRow("AR1", True), DataRow("Toeplitz", False), DataRow("Toeplitz", True), DataRow("Unstructured", False), DataRow("Unstructured", True)>
    Public Sub FullAssociationAcceptedCallbacksAreDetachedFromTrialsAndPermitRetry(kind As String, cancel As Boolean)
        Dim model As GEE = EightRowModel(kind) : model.Fit(False) : Assert.IsTrue(IsConverged(model))
        Dim reporter As New StopAtAcceptedFullAssociation With {.Model = model}
        Dim savedCancel As Func(Of Boolean) = CoreServices.Regression.CancellationRequested, savedInterrupt As Func(Of Boolean) = CoreServices.Regression.InterruptionRequested
        Try
            CoreServices.Regression.CancellationRequested = If(cancel, Function() reporter.Armed, Nothing)
            CoreServices.Regression.InterruptionRequested = If(cancel, Nothing, Function() reporter.Armed)
            If cancel Then
                Assert.ThrowsException(Of OperationCanceledException)(Sub() model.Fit(False, progress:=reporter))
                Assert.IsNull(model.GetParameterCovarianceMatrix("Robust"))
            Else
                model.Fit(False, progress:=reporter)
                Assert.IsFalse(IsConverged(model)) : Assert.IsNotNull(model.GetParameterCovarianceMatrix("Robust"))
                Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("interrupted by user")))
            End If
        Finally
            CoreServices.Regression.CancellationRequested = savedCancel : CoreServices.Regression.InterruptionRequested = savedInterrupt
        End Try
        Assert.IsTrue(reporter.Armed, "An actual accepted main-solver callback, after the seed stage, must arm cancellation/interruption.")
        CollectionAssert.AreEqual(reporter.Means, model.PredictedResponsesInInputOrder) : CollectionAssert.AreEqual(reporter.Linear, model.LinearPredictors)
        CollectionAssert.AreEqual(reporter.Correlation, model.WorkingCorrelationMatrix) : Assert.IsFalse(model.FullRankRobustJointInferenceAvailable)
        model.Fit(False) : Assert.IsTrue(IsConverged(model))
        Check("beta", 14.0 / 3.0, model.results.Coeffs_est(0)) : Check("rho", -1.0 / 17.0, model.WorkingCorrelationMatrix(0, 1))
        Check("covRobust", 64.0 / 729.0, model.GetParameterCovarianceMatrix("Robust")(0, 0))
        Check("covModel", 260.0 / 729.0, model.GetParameterCovarianceMatrix("Naive")(0, 0))
        Check("covMD", 12448.0 / 65025.0, model.GetParameterCovarianceMatrix("Bias Reduced")(0, 0))
    End Sub

    <DataTestMethod, DataRow("AR1"), DataRow("Toeplitz"), DataRow("Unstructured")>
    Public Sub FullAssociationHugeRequestedLimitUsesTheDeclaredBoundedTrace(kind As String)
        Dim model As GEE = EightRowModel(kind, Integer.MaxValue) : model.bIterationDetails = True : model.Fit(False)
        Assert.IsTrue(IsConverged(model))
        Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("bounded to 256 attempts")))
        Assert.IsTrue(Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Number of Iterations"), 0), CultureInfo.InvariantCulture) <= 255)
        Check("beta", 14.0 / 3.0, model.results.Coeffs_est(0)) : Check("rho", -1.0 / 17.0, model.WorkingCorrelationMatrix(0, 1))
    End Sub

    Private Shared Function ParseList(text As String) As Double()
        Return text.Split(","c).Select(Function(value) Double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
    End Function
    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub ValidExplicitArBinomialIdentityStartDoesNotRequireAnUnavailableIndependenceRoot(useP As Boolean)
        Dim folder As String = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences")
        Dim row() As String = System.IO.File.ReadLines(System.IO.Path.Combine(folder, "supplied-start-structure-fields.tsv")).Single(Function(line) line.StartsWith(useP.ToString() & Convert.ToChar(9), StringComparison.Ordinal)).Split(Convert.ToChar(9))
        Dim input() As String = row(1).Split(";"c), expected() As String = row(2).Split(";"c), y() As Double = ParseList(input(0)), x() As Double = ParseList(input(1))
        Dim data(y.Length - 1, 3) As Double
        For i As Integer = 0 To y.Length - 1
            data(i, 0) = y(i)
            For j As Integer = 0 To 2 : data(i, j + 1) = x(i * 3 + j) : Next
        Next
        Dim working As New Autoregressive(), model As New GEE(New Binomial(), New Identity(), working)
        model.SetDataWithDesign(data, input(2).Split(","c).Cast(Of Object)().ToArray(), False, ParseList(input(6)).Select(Function(value) CInt(value)).ToArray(), ParseList(input(3)), ParseList(input(4)), ParseList(input(5)))
        model.setVarNames({"y", "x", "z", "x:z"}, "cluster", "offset", "case weights", "time")
        model.settingInputs(0.05, 1000, 0.000000000001R, useP) : model.bComputeResiduals = True
        'Actual independently frozen valid generation beta from ce8d... v2; no private association
        'injection. Association begins at zero under the same public D4 contract.
        model.startParams = ParseList(input(7)) : model.Fit(True)
        TestContext.WriteLine("SUPPLIED_AR_STATE|UseP={0}|diagnostics={1}", useP, String.Join(" || ", model.Diagnostics))
        Assert.IsTrue(IsConverged(model)) : Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("valid supplied weighted mean start is used directly")))
        Dim beta() As Double = ParseList(expected(0))
        For i As Integer = 0 To beta.Length - 1 : Check("beta[" & i & "]", beta(i), model.results.Coeffs_est(i)) : Next
        Dim scalar() As Double = ParseList(expected(1))
        Check("phi", scalar(0), Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Scale"), 0), CultureInfo.InvariantCulture))
        Check("QL", scalar(1), Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Quasi Likelihood"), 0), CultureInfo.InvariantCulture))
        Dim kinds() As String = {"Robust", "Naive", "Bias Reduced"}
        For mode As Integer = 0 To 2
            Dim covariance(,) As Double = model.GetParameterCovarianceMatrix(kinds(mode)), reference() As Double = ParseList(expected(4 + mode))
            For i As Integer = 0 To 2
                For j As Integer = 0 To 2 : Check("cov" & kinds(mode) & "[" & i & "," & j & "]", reference(i * 3 + j), covariance(i, j)) : Next
            Next
        Next
        Dim rawR() As Double = ParseList(expected(2)), effectiveR() As Double = ParseList(expected(3)), actualRaw(,) As Double = working.DepParams(model, False), actualEffective(,) As Double = model.WorkingCorrelationMatrix
        Assert.AreEqual(1, actualRaw.GetLength(0)) : Assert.AreEqual(1, actualRaw.GetLength(1))
        Check("rawRho", rawR(1), actualRaw(0, 0))
        Assert.AreEqual(effectiveR.Length, actualEffective.Length)
        For i As Integer = 0 To actualEffective.GetLength(0) - 1
            For j As Integer = 0 To actualEffective.GetLength(1) - 1
                Check("effectiveR[" & i & "," & j & "]", effectiveR(i * actualEffective.GetLength(1) + j), actualEffective(i, j))
            Next
        Next
        Dim mu() As Double = ParseList(expected(7)), eta() As Double = ParseList(expected(8))
        For i As Integer = 0 To y.Length - 1
            Check("mu[" & i & "]", mu(i), model.PredictedResponsesInInputOrder(i)) : Check("eta[" & i & "]", eta(i), model.LinearPredictors(i))
        Next
        Assert.IsTrue(model.FullRankRobustJointInferenceAvailable)
    End Sub
End Class
