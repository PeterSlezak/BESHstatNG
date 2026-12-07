Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG, BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Core.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class TargetedModelCloseoutCorrectionTests
    ' Independent intercept score: mu=sum(w*y)/sum(w), beta=mu^2-offset;
    ' information=sum(w)/(4*mu^2*V(mu)). These are model equations, not snapshots.
    <DataTestMethod>
    <DataRow("Gaussian", False, False)>
    <DataRow("Poisson", False, False)>
    <DataRow("Gamma", False, False)>
    <DataRow("NegativeBinomial", False, False)>
    <DataRow("Poisson", True, False)>
    <DataRow("NegativeBinomial", True, False)>
    <DataRow("Gaussian", False, True)>
    Public Sub Power2WeightedInterior_IndependentScoreInformation(familyName As String, supplied As Boolean, noIntercept As Boolean)
        Dim y() As Double = {1, 1, 4, 2, 3, 8}, weights() As Double = {0, 2, 4, 1, 3, 2}
        Dim mean As Double = 0.0
        For i As Integer = 0 To y.Length - 1 : mean += weights(i) * y(i) / weights.Sum() : Next
        Dim input(y.Length - 1, If(noIntercept, 1, 0)) As Double
        For i As Integer = 0 To y.Length - 1
            input(i, 0) = y(i)
            If noIntercept Then input(i, 1) = 1.0
        Next
        Dim family As Family = If(familyName = "NegativeBinomial", DirectCast(New NegativeBinomial(0.3), Family), FamilyUtils.createFamily(familyName))
        Dim model As New GLM(family, New Power(2.0)) With {.bReturnCov = True, .bHosmerLemeshow = False}
        model.data(input, Offset:=Enumerable.Repeat(0.25, y.Length).ToArray(), Weights:=weights)
        model.settingInputs(0.05, 1000, 0.0000000001)
        Dim original() As Double = {25.0}
        If supplied Then model.startParams = DirectCast(original.Clone(), Double())
        model.Fit(If(noIntercept, 0, 1), supplied)
        Assert.IsTrue(model.Converged, familyName)
        Assert.AreEqual(mean * mean - 0.25, model.results.Coeffs_est(0), 0.0000001)
        Assert.AreEqual(4.0 * mean * mean * family.Variance(mean) / weights.Sum(), model.VarCovar(0, 0), 0.000001)
        If supplied Then CollectionAssert.AreEqual(original, model.startParams)
        For Each value As Double In model.PredictedResponses : Assert.AreEqual(mean, value, 0.00000001) : Next
    End Sub

    <TestMethod>
    Public Sub Power2ZeroDesignWithNonpositiveOffset_DoesNotInventFeasibility()
        Dim model As New GLM(New Poisson(), New Power(2.0)) With {.bHosmerLemeshow = False}
        model.data(New Double(,) {{1, 0}, {2, 0}, {3, 0}}, Offset:=New Double() {0, 0, 0}, Weights:=New Double() {1, 1, 1})
        model.settingInputs(0.05, 30, 0.00000001)
        Dim failed As Boolean = False
        Try
            model.Fit(0)
        Catch ex As InvalidOperationException
            failed = True
        Catch ex As ApplicationException
            failed = True
        End Try
        Assert.IsTrue(failed OrElse Not model.Converged, "The all-zero design cannot produce positive eta without an offset.")
    End Sub

    <DataTestMethod>
    <DataRow("Independence")>
    <DataRow("Exchangeable")>
    <DataRow("Autoregressive")>
    <DataRow("Toeplitz")>
    <DataRow("Unstructured")>
    Public Sub Power2Gee_SuppliedStartPreservedAndAnalyticalIntercept(correlation As String)
        Dim input As Double(,) = {{1}, {3}, {3}, {1}, {4}, {6}, {6}, {4}}
        Dim clusters() As Object = {"A", "A", "B", "B", "C", "C", "D", "D"}
        Dim model As New GEE(New Poisson(), New Power(2.0), GEEcovStructUtils.createGEEcovMat(correlation))
        model.data(input, clusters, Offset:=Enumerable.Repeat(0.25, 8).ToArray(), time:=New Double() {1, 2, 1, 2, 1, 2, 1, 2})
        model.setVarNames({"y"}, "subject") : model.settingInputs(0.05, 500, 0.0000000001, False)
        Dim starts() As Double = {16.0} : model.startParams = DirectCast(starts.Clone(), Double())
        model.Fit(True)
        Dim convergedRow As Integer = Array.IndexOf(model.results.ModelTableLabels, "Converged?")
        Assert.IsTrue(Boolean.Parse(Convert.ToString(model.results.ModelTableVals(convergedRow, 0), Globalization.CultureInfo.InvariantCulture)))
        Assert.AreEqual(3.5 * 3.5 - 0.25, model.results.Coeffs_est(0), 0.0000001)
        CollectionAssert.AreEqual(starts, model.startParams)
    End Sub

    <TestMethod>
    Public Sub Power2Gee_RetainedVarianceFloorIsNumericalUnavailability()
        Dim model As New GEE(New Gamma(), New Power(2.0), New Independence())
        model.data(New Double(,) {{0.0000001}, {0.0000002}, {0.0000001}, {0.0000002}}, New Object() {"A", "A", "B", "B"})
        model.setVarNames({"y"}, "subject") : model.settingInputs(0.05, 100, 0.00000001, False)
        model.startParams = {0.0000000000000225}
        Dim ex As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Sub() model.Fit(True))
        StringAssert.Contains(ex.Message, "variance-floor")
    End Sub

    <TestMethod>
    Public Sub EstimatedNb2_InterruptedOuterCriterionCannotClaimConvergence()
        Dim data As Double(,) = {{0, -2}, {1, -1}, {8, 0}, {2, 1}, {15, 2}, {1, -2}, {3, -1}, {2, 0}, {18, 1}, {7, 2}}
        Dim model As New GLM_NB(New Log())
        model.data(data, Offset:=New Double(9) {}, Weights:=Enumerable.Repeat(1.0, 10).ToArray())
        model.settingInputs(0.05, 100, 0.000001)
        CoreServices.Regression.InterruptionRequested = Function() True
        Try
            Dim ex As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Sub() model.Fit(1, False))
            Assert.AreEqual("NB9 profile interrupted; terminal result unavailable.", ex.Message)
            Assert.AreEqual("INTERRUPTED_ACCEPTED_FIT", model.FitAvailabilityCandidate)
            Assert.IsFalse(model.Converged)
            Assert.IsNull(model.results)
            Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(model.NBalpha))
            Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(model.VarCovar))
            Assert.ThrowsException(Of InvalidOperationException)(Sub() GC.KeepAlive(model.PredictedResponses))
        Finally
            CoreServices.Regression.ClearCallbacks()
        End Try
        model.Fit(1, False)
        Assert.IsTrue(model.Converged, "The same valid request can retry after callback cleanup.")
        Assert.AreEqual("FINITE_POSITIVE_LOCAL_ESTIMATE_AVAILABLE", model.FitAvailabilityCandidate)
    End Sub

    <DataTestMethod>
    <DataRow(0, 3.0, -2.9999999999999996, 5.999999999999999)>
    <DataRow(3, 3.0, -1.4959226032237258, 0.0)>
    Public Sub FiniteAlphaNearPoissonDensityAndDeviance_IndependentDecimal(y As Integer, mu As Double, logDensity As Double, deviance As Double)
        ' alpha=1e-16. Values independently calculated with 85-digit Decimal finite Gamma-shift identity.
        Dim family As New NegativeBinomial(0.0000000000000001)
        Assert.AreEqual(logDensity, family.loglike_obs(y, mu, 1.0), 0.0000000002)
        Assert.AreEqual(deviance, family.residDev_(y, mu), 0.0000000002)
    End Sub

    <DataTestMethod>
    <DataRow(1.0E-100)>
    <DataRow(1.0E-20)>
    <DataRow(1.0E-8)>
    Public Sub FiniteAlphaZeroCountTinyMean_RelativePrecision(mu As Double)
        ' For alpha=1e-16 the finite-alpha correction alpha*mu^2/2 is
        ' below binary64 rounding at these means: logp0=QL=-mu to tolerance.
        Dim family As New NegativeBinomial(1.0E-16)
        Assert.AreEqual(-mu, family.loglike_obs(0.0, mu, 1.0), mu * 0.000000000001)
        Assert.AreEqual(-mu, family.geeQuasiLike(0.0, mu), mu * 0.000000000001)
    End Sub
End Class
