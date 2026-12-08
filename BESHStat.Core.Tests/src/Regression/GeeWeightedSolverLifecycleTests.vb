Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeWeightedSolverLifecycleTests
    Public Property TestContext As TestContext
    Private Shared Function Parse(text As String) As Double()
        Return text.Split(","c).Select(Function(value) Double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
    End Function

    Private Shared Function ReferenceBlocks() As String()
        Dim path As String = IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences", "family-case-fields.tsv")
        Return File.ReadLines(path).Skip(42).First().Split(Convert.ToChar(9))(1).Split(";"c)
    End Function

    Private Shared Function Example() As GEE
        Dim blocks() As String = ReferenceBlocks(), x() As Double = Parse(blocks(0)), y() As Double = Parse(blocks(1))
        Dim data(11, 1) As Double, groups(11) As Object
        For i As Integer = 0 To 11 : data(i, 0) = y(i) : data(i, 1) = x(i) : groups(i) = i \ 3 : Next
        Dim model As New GEE(New Gaussian(), New Power(2.0), New Exchangable())
        model.SetDataWithDesign(data, groups, True, Parse(blocks(5)).Select(Function(value) CInt(value)).ToArray(), Parse(blocks(3)), Parse(blocks(2)), Parse(blocks(4)))
        model.setVarNames({"y", "x"}, "cluster", "offset", "case weights", "time")
        model.settingInputs(0.05, 1000, 0.0000000000001R, False)
        Return model
    End Function

    Private Shared Sub Near(expected As Double, actual As Double)
        Assert.IsTrue(Not Double.IsNaN(actual) AndAlso Not Double.IsInfinity(actual) AndAlso Math.Abs(expected - actual) <= 0.0000000002R + 0.00000001R * Math.Abs(expected))
    End Sub

    Private Shared Function Converged(model As GEE) As Boolean
        Return Convert.ToString(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Converged?"), 0), CultureInfo.InvariantCulture) = "True"
    End Function

    Private NotInheritable Class StopOnCoupledProgress
        Implements IProgressReporter
        Friend Model As GEE
        Friend Armed As Boolean
        Friend Linear() As Double
        Friend Means() As Double
        Friend Correlation(,) As Double
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            If Not Armed AndAlso message IsNot Nothing AndAlso message.IndexOf("coupled fallback seed", StringComparison.Ordinal) >= 0 Then
                Linear = Model.LinearPredictors : Means = Model.PredictedResponsesInInputOrder : Correlation = Model.WorkingCorrelationMatrix
                Armed = True
            End If
        End Sub
    End Class

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub CoupledPublicCallbacksPreserveAcceptedStateAndAllowRetry(cancel As Boolean)
        Dim model As GEE = Example() : model.Fit(False)
        Assert.IsTrue(Converged(model))
        Dim reporter As New StopOnCoupledProgress With {.Model = model}
        Dim oldCancel As Func(Of Boolean) = CoreServices.Regression.CancellationRequested, oldInterrupt As Func(Of Boolean) = CoreServices.Regression.InterruptionRequested
        Try
            CoreServices.Regression.CancellationRequested = If(cancel, Function() reporter.Armed, Nothing)
            CoreServices.Regression.InterruptionRequested = If(cancel, Nothing, Function() reporter.Armed)
            If cancel Then
                Assert.ThrowsException(Of OperationCanceledException)(Sub() model.Fit(False, progress:=reporter))
                Assert.IsNull(model.GetParameterCovarianceMatrix("Robust"))
            Else
                model.Fit(False, progress:=reporter)
                Assert.IsFalse(Converged(model))
                Assert.IsNotNull(model.GetParameterCovarianceMatrix("Robust"))
                Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("interrupted by user")))
            End If
        Finally
            CoreServices.Regression.CancellationRequested = oldCancel : CoreServices.Regression.InterruptionRequested = oldInterrupt
        End Try
        Assert.IsTrue(reporter.Armed, "An actual accepted coupled-route progress event armed the ordinary public callback.")
        CollectionAssert.AreEqual(reporter.Linear, model.LinearPredictors)
        CollectionAssert.AreEqual(reporter.Means, model.PredictedResponsesInInputOrder)
        Near(reporter.Correlation(0, 1), model.WorkingCorrelationMatrix(0, 1))
        Assert.IsFalse(model.FullRankRobustJointInferenceAvailable)
        model.Fit(False)
        Assert.IsTrue(Converged(model))
        Dim expected() As Double = Parse(ReferenceBlocks()(6))
        For j As Integer = 0 To expected.Length - 1 : Near(expected(j), model.results.Coeffs_est(j)) : Next
        Assert.IsTrue(model.FullRankRobustJointInferenceAvailable)
    End Sub

    <TestMethod>
    Public Sub CoupledSharedControlBudgetPublishesHonestPartialAvailability()
        Dim model As GEE = Example()
        model.settingInputs(0.05, 129, 0.0000000000001R, False) : model.Fit(False)
        Assert.IsFalse(Converged(model)) : Assert.IsFalse(model.FullRankRobustJointInferenceAvailable)
        Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("shared fit iteration budget exhausted")))
        Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("attempted steps: 130")))
        Assert.IsNotNull(model.GetParameterCovarianceMatrix("Robust"))
        model.settingInputs(0.05, 1000, 0.0000000000001R, False) : model.Fit(False)
        Assert.IsTrue(Converged(model))
    End Sub

    <TestMethod>
    Public Sub HugeRequestedLimitRetainsBoundedWeightedTraceAndAuxiliaryWork()
        Dim model As GEE = Example()
        model.settingInputs(0.05, Integer.MaxValue, 0.0000000000001R, False)
        model.bIterationDetails = True : model.Fit(False)
        Assert.IsTrue(Converged(model))
        Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("bounded to 384 attempts")))
        Dim iterations As Double = Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Number of Iterations"), 0), CultureInfo.InvariantCulture)
        Assert.IsTrue(iterations <= 383.0)
        Dim expected() As Double = Parse(ReferenceBlocks()(6))
        For j As Integer = 0 To expected.Length - 1 : Near(expected(j), model.results.Coeffs_est(j)) : Next
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub NonunitToOmittedOrUnitRefitRetainsFreshFitSemanticsOnChangedDesign(explicitUnit As Boolean)
        Dim reused As New GEE(New Gaussian(), New Identity(), New Exchangable())
        reused.SetDataWithDesign(New Double(,) {{1}, {3}, {3}, {1}, {4}, {6}, {6}, {4}}, {"A", "A", "B", "B", "C", "C", "D", "D"}, True, Weights:=New Double() {1, 1, 1, 1, 8, 8, 8, 8})
        reused.setVarNames({"y"}, "cluster") : reused.settingInputs(0.05, 1000, 0.000000000001R, False) : reused.Fit(False)
        Dim values(11, 1) As Double, groups(11) As Object, times(11) As Double
        Dim effects() As Double = {-0.3, 0.1, 0.2}
        For g As Integer = 0 To 2
            For j As Integer = 0 To 3
                Dim i As Integer = 4 * g + j, x As Double = 0.8 + j + 0.4 * g
                values(i, 0) = 1.5 * x + effects(g) + 0.025 * (j - 1.5) * (g - 1)
                values(i, 1) = x : groups(i) = "changed-" & g : times(i) = 1 + j
            Next
        Next
        Dim weights() As Double = If(explicitUnit, Enumerable.Repeat(1.0, 12).ToArray(), Nothing)
        Dim fresh As New GEE(New Gaussian(), New Identity(), New Exchangable())
        For Each model As GEE In {reused, fresh}
            model.SetDataWithDesign(values, groups, False, Weights:=weights, time:=times)
            model.setVarNames({"y", "x"}, "changed cluster", strTimeName:="time")
            model.settingInputs(0.05, 1000, 0.000000000001R, False) : model.Fit(False)
            Assert.IsFalse(model.HasNonUnitWeights) : Assert.IsFalse(model.IncludeIntercept) : Assert.IsTrue(Converged(model))
        Next
        Near(fresh.results.Coeffs_est(0), reused.results.Coeffs_est(0))
        Near(fresh.WorkingCorrelationMatrix(0, 1), reused.WorkingCorrelationMatrix(0, 1))
        For Each kind As String In {"Robust", "Naive", "Bias Reduced"} : Near(fresh.GetParameterCovarianceMatrix(kind)(0, 0), reused.GetParameterCovarianceMatrix(kind)(0, 0)) : Next
    End Sub
    <TestMethod>
    Public Sub SingletonAssociationIsUnidentifiedWhileMeanInferenceMatchesIndependentFractionLaw()
        Dim path As String = IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences", "singleton-fields.tsv")
        Dim fields() As String = File.ReadLines(path).First().Split(Convert.ToChar(9)), blocks() As String = fields(1).Split(";"c)
        Dim x() As Double = Parse(blocks(0)), y() As Double = Parse(blocks(1)), values(7, 1) As Double
        For i As Integer = 0 To 7 : values(i, 0) = y(i) : values(i, 1) = x(i) : Next
        Dim check As Action(Of String, Double, Double) = Sub(name, expected, actual)
            Dim absBudget As Double = 0.0000000001R, relBudget As Double = 0.000000001R
            If name.StartsWith("cov", StringComparison.Ordinal) OrElse name.StartsWith("SE", StringComparison.Ordinal) OrElse name.StartsWith("CI", StringComparison.Ordinal) Then absBudget = 0.0000000002R : relBudget = 0.00000001R
            If name.StartsWith("z", StringComparison.Ordinal) Then absBudget = 0.000000001R : relBudget = 0.00000001R
            If name.StartsWith("pvalue", StringComparison.Ordinal) Then relBudget = 0.00000001R
            Dim errorValue As Double = Math.Abs(expected - actual), allowed As Double = absBudget + relBudget * Math.Abs(expected)
            TestContext.WriteLine(String.Format(CultureInfo.InvariantCulture, "SINGLETON_FIELD|{0}|expected={1:R}|actual={2:R}|error={3:R}|budget={4:R}", name, expected, actual, errorValue, allowed))
            Assert.IsTrue(Not Double.IsNaN(actual) AndAlso Not Double.IsInfinity(actual) AndAlso errorValue <= allowed, name)
        End Sub
        For Each kind As String In {"Independence", "Exchangable"}
            Dim working As GEEcovStruct = GEEcovStructUtils.createGEEcovMat(kind), model As New GEE(New Gaussian(), New Identity(), working)
            model.SetDataWithDesign(values, blocks(20).Split(","c).Cast(Of Object)().ToArray(), True, Parse(blocks(4)).Select(Function(value) CInt(value)).ToArray(), Parse(blocks(2)), Parse(blocks(3)), Parse(blocks(5)))
            model.setVarNames({"y", "x"}, "singleton", "offset", "case weights", "time")
            model.settingInputs(0.05, 1000, 0.0000000000001R, True) : model.bComputeResiduals = True : model.Fit(False)
            Assert.IsTrue(Converged(model)) : Assert.IsTrue(model.FullRankRobustJointInferenceAvailable)
            Assert.AreEqual(2, model.Nparams) : Assert.AreEqual(8, model.NoGroup) : Assert.AreEqual(8, model.Nobs)
            Assert.AreEqual(12.5, model.SumOfWeights)
            TestContext.WriteLine("SINGLETON_REFERENCE_ID|" & fields(0) & "|" & kind)
            Dim compare As Action(Of String, Integer, Double()) = Sub(name, blockIndex, actual)
                Dim expected() As Double = Parse(blocks(blockIndex)) : Assert.AreEqual(expected.Length, actual.Length)
                For j As Integer = 0 To expected.Length - 1 : check(name & "[" & j & "]", expected(j), actual(j)) : Next
            End Sub
            compare("beta", 6, model.results.Coeffs_est) : compare("mu", 7, model.PredictedResponsesInInputOrder) : compare("eta", 7, model.LinearPredictors)
            compare("raw", 8, model.RawResiduals) : compare("Pearson", 8, model.PearsonResiduals) : compare("deviance", 8, model.DevianceResiduals) : compare("working", 8, model.WorkingResiduals)
            compare("scaledPearson", 9, model.ScaledPearsonResiduals) : compare("scaledDeviance", 9, model.ScaledDevianceResiduals)
            Dim scalar() As Double = Parse(blocks(14))
            check("phi", scalar(0), Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Scale"), 0), CultureInfo.InvariantCulture))
            check("QL", scalar(1), Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Quasi Likelihood"), 0), CultureInfo.InvariantCulture))
            For covarianceIndex As Integer = 0 To 2
                Dim label As String = New String() {"Robust", "Naive", "Bias Reduced"}(covarianceIndex), expected() As Double = Parse(blocks(11 + covarianceIndex)), actual(,) As Double = model.GetParameterCovarianceMatrix(label)
                For i As Integer = 0 To 1
                    For j As Integer = 0 To 1 : check("cov" & label & "[" & i & "," & j & "]", expected(i * 2 + j), actual(i, j)) : Next
                Next
                Assert.IsTrue(Math.Abs(actual(0, 1) - actual(1, 0)) <= 0.000000000001R + 0.000000000001R * Math.Abs(actual(0, 1)))
                Dim smallest As Double = 0.5 * (actual(0, 0) + actual(1, 1) - Math.Sqrt((actual(0, 0) - actual(1, 1)) ^ 2 + 4.0 * actual(0, 1) ^ 2))
                Assert.IsTrue(smallest >= -0.000000000001R)
            Next
            compare("SE", 15, model.results.Coeffs_SEs) : compare("z", 16, model.results.Coeffs_Zstat) : compare("pvalue", 17, model.results.Coeffs_PvaluesZ) : compare("CIlo", 18, model.results.Coeffs_CIlowZ) : compare("CIhi", 19, model.results.Coeffs_CIhighZ)
            model.Residuals(True, False)
            compare("weightedPearson", 10, model.PearsonResiduals) : compare("weightedDeviance", 10, model.DevianceResiduals) : compare("weightedWorking", 10, model.WorkingResiduals)
            For group As Integer = 0 To 7
                Dim actual(,) As Double = working.covarianceMatrix(model.CachedMeans(group).Item1, model, group)
                Assert.AreEqual(1, actual.GetLength(0)) : Assert.AreEqual(1.0, actual(0, 0))
            Next
            If kind = "Exchangable" Then
                Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("association is unidentified")))
                Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("identity working blocks are conventions, not an estimated association")))
                Assert.IsTrue(model.Diagnostics.Any(Function(value) value.Contains("current mean-score certificate")))
                Assert.IsFalse(model.Diagnostics.Any(Function(value) value.Contains("current joint score/moment certificate")))
            End If
        Next
    End Sub

End Class

<TestClass, DoNotParallelize>
Public Class GeeWeightedGeneralDesignTests
    Public Property TestContext As TestContext
    Private Shared Function Parse(text As String) As Double()
        Return text.Split(","c).Select(Function(value) Double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
    End Function
    Private Sub Check(field As String, expected As Double, actual As Double)
        Dim absBudget As Double = If(field.StartsWith("cov", StringComparison.Ordinal), 0.0000000002R, 0.0000000001R)
        Dim relBudget As Double = If(field.StartsWith("cov", StringComparison.Ordinal), 0.00000001R, 0.000000001R)
        If field.StartsWith("z", StringComparison.Ordinal) Then absBudget = 0.000000001R : relBudget = 0.00000001R
        If field.StartsWith("pvalue", StringComparison.Ordinal) Then relBudget = 0.00000001R
        If field.StartsWith("SE", StringComparison.Ordinal) OrElse field.StartsWith("CI", StringComparison.Ordinal) Then absBudget = 0.0000000002R : relBudget = 0.00000001R
        Dim errorValue As Double = Math.Abs(expected - actual), allowed As Double = absBudget + relBudget * Math.Abs(expected)
        TestContext.WriteLine("FIELD|{0}|expected={1:R}|actual={2:R}|error={3:R}|budget={4:R}", field, expected, actual, errorValue, allowed)
        Assert.IsTrue(Not Double.IsNaN(actual) AndAlso Not Double.IsInfinity(actual) AndAlso errorValue <= allowed, field)
    End Sub
    Private Sub Vector(field As String, expected() As Double, actual() As Double)
        Assert.AreEqual(expected.Length, actual.Length)
        For j As Integer = 0 To expected.Length - 1 : Check(field & "[" & j & "]", expected(j), actual(j)) : Next
    End Sub

    <DataTestMethod>
    <DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)><DataRow(4)><DataRow(5)><DataRow(6)><DataRow(7)>
    <DataRow(8)><DataRow(9)><DataRow(10)><DataRow(11)><DataRow(12)><DataRow(13)><DataRow(14)><DataRow(15)>
    Public Sub GeneralThreeParameterUnbalancedOffsetReference(row As Integer)
        Dim file As String = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences", "general-design-fields.tsv")
        Dim fields() As String = IO.File.ReadLines(file).Skip(row).First().Split(Convert.ToChar(9)), id() As String = fields(0).Split("|"c), blocks() As String = fields(1).Split(";"c)
        TestContext.WriteLine("REFERENCE_ID|" & fields(0))
        Dim predictorCount As Integer = Integer.Parse(blocks(0), CultureInfo.InvariantCulture), flat() As Double = Parse(blocks(1)), groups() As Object = blocks(2).Split(","c).Cast(Of Object)().ToArray()
        Dim values(groups.Length - 1, predictorCount) As Double
        For i As Integer = 0 To groups.Length - 1
            For j As Integer = 0 To predictorCount : values(i, j) = flat(i * (predictorCount + 1) + j) : Next
        Next
        Dim intercept As Boolean = Boolean.Parse(id(3).Substring(9)), useP As Boolean = Boolean.Parse(id(6).Substring(4))
        Dim workingStructure As GEEcovStruct = GEEcovStructUtils.createGEEcovMat(id(5))
        Dim link As Link = If(id(1) = "Identity", CType(New Identity(), Link), New Power(2.0))
        Dim model As New GEE(New Gaussian(), link, workingStructure)
        model.SetDataWithDesign(values, groups, intercept, Parse(blocks(3)).Select(Function(value) CInt(value)).ToArray(), Parse(blocks(4)), Parse(blocks(5)), Parse(blocks(6)))
        model.setVarNames(New String() {"y"}.Concat(blocks(22).Split(","c)).ToArray(), "cluster", "offset", "case weights", "time")
        model.settingInputs(0.05, 1000, 0.0000000000001R, useP) : model.bComputeResiduals = True : model.Fit(False)
        Assert.AreEqual("True", Convert.ToString(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Converged?"), 0), CultureInfo.InvariantCulture))
        Assert.AreEqual(3, model.Nparams) : Assert.AreEqual(44, model.Nobs) : Assert.AreEqual(12, model.NoGroup)
        Vector("beta", Parse(blocks(7)), model.results.Coeffs_est)
        Dim scalars() As Double = Parse(blocks(8))
        Check("alpha", scalars(0), model.WorkingCorrelationMatrix(0, 1))
        Check("phi", scalars(1), Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Scale"), 0), CultureInfo.InvariantCulture))
        Check("QL", scalars(2), Convert.ToDouble(model.results.ModelTableVals(Array.IndexOf(model.results.ModelTableLabels, "Quasi Likelihood"), 0), CultureInfo.InvariantCulture))
        Dim kinds() As String = {"Robust", "Naive", "Bias Reduced"}, minimumEigenvalues() As Double = Parse(blocks(23))
        For k As Integer = 0 To 2
            Dim expected() As Double = Parse(blocks(9 + k)), actual(,) As Double = model.GetParameterCovarianceMatrix(kinds(k)), maximumError As Double = 0.0
            For i As Integer = 0 To 2
                For j As Integer = 0 To 2
                    Dim expectedValue As Double = expected(3 * i + j)
                    Check("cov" & kinds(k) & "[" & i & "," & j & "]", expectedValue, actual(i, j))
                    maximumError = Math.Max(maximumError, Math.Abs(expectedValue - actual(i, j)))
                    Assert.IsTrue(Math.Abs(actual(i, j) - actual(j, i)) <= 0.000000000001R + 0.000000000001R * Math.Abs(actual(i, j)))
                Next
            Next
            'Weyl's bound: ||actual-reference||2 <=3*maxEntryError.
            Assert.IsTrue(minimumEigenvalues(k) - 3.0 * maximumError >= -0.000000000001R, "Independent spectral lower bound certifies actual covariance PSD.")
        Next
        Vector("mu", Parse(blocks(12)), model.PredictedResponsesInInputOrder) : Vector("eta", Parse(blocks(13)), model.LinearPredictors)
        Vector("resRaw", Parse(blocks(14)), model.RawResiduals) : Vector("resPearson", Parse(blocks(15)), model.PearsonResiduals) : Vector("resWorking", Parse(blocks(16)), model.WorkingResiduals)
        Vector("SE", Parse(blocks(17)), model.results.Coeffs_SEs) : Vector("z", Parse(blocks(18)), model.results.Coeffs_Zstat)
        Vector("pvalue", Parse(blocks(19)), model.results.Coeffs_PvaluesZ) : Vector("CIlo", Parse(blocks(20)), model.results.Coeffs_CIlowZ) : Vector("CIhi", Parse(blocks(21)), model.results.Coeffs_CIhighZ)
        Assert.AreEqual(3, model.ClusterScoreNumericRank) : Assert.IsTrue(model.FullRankRobustJointInferenceAvailable)
    End Sub
End Class
