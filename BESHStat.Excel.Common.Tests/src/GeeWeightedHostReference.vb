Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' Independent full-joint references frozen before candidate execution:
' prospective-host-udf8-Gaussian-Identity-nointercept-two-identified-slots.
' All three q2 laws agree for this identified fixture; this is not a general equivalence claim.
' Exact independent input/script/JSON hashes are retained in the private successor receipt.
Public NotInheritable Class GeeWeightedHostReference
    Private Sub New()
    End Sub
    Public Const Beta As Double = 2.5064071224653883R
    Public Const Rho As Double = -0.5152451945379541R
    Public Const Scale As Double = 0.1390491443014157R
    Public Const QuasiLikelihood As Double = -0.8342948658084942R
    Private Shared ReadOnly Covariances As Double() = {0.0005576689723598776R, 0.00015580694346479317R, 0.000294346964246168R}
    Public Shared ReadOnly RobustSE As Double = 0.012482265157606337R
    Public Shared ReadOnly RobustZ As Double = 200.7974586998783R
    Public Shared ReadOnly RobustLower95 As Double = 2.4819423323110006R
    Public Shared ReadOnly RobustUpper95 As Double = 2.530871912619776R

    Public Shared Function ExpectedCovariance(index As Integer) As Double
        Return Covariances(index)
    End Function

    Public Shared Sub Check(context As TestContext, fixture As String, field As String, expected As Double, actual As Double)
        Dim absolute As Double = 0.0000000001R, relative As Double = 0.000000001R
        If field.StartsWith("cov", StringComparison.Ordinal) OrElse field.StartsWith("SE", StringComparison.Ordinal) OrElse field.StartsWith("CI", StringComparison.Ordinal) Then absolute = 0.0000000002R : relative = 0.00000001R
        If field.StartsWith("z", StringComparison.Ordinal) Then absolute = 0.000000001R : relative = 0.00000001R
        If field.StartsWith("pvalue", StringComparison.Ordinal) Then relative = 0.00000001R
        Dim errorValue = Math.Abs(actual - expected), budget = absolute + relative * Math.Abs(expected)
        If context IsNot Nothing Then context.WriteLine("GEE_HOST_INDEPENDENT_FIELD|{0}|{1}|expected={2:R}|actual={3:R}|error={4:R}|budget={5:R}", fixture, field, expected, actual, errorValue, budget)
        Assert.IsTrue(Not Double.IsNaN(actual) AndAlso Not Double.IsInfinity(actual) AndAlso errorValue <= budget, fixture & ": " & field & " exceeded the predeclared Gaussian field budget.")
    End Sub

    Public Shared Sub AssertCore(context As TestContext, fixture As String, fit As GEE)
        Assert.IsFalse(fit.IncludeIntercept) : Assert.IsTrue(fit.HasNonUnitWeights)
        Assert.AreEqual(8, fit.Nobs) : Assert.AreEqual(4, fit.NoGroup) : Assert.AreEqual(1, fit.Nparams)
        Assert.IsTrue(fit.FullRankRobustJointInferenceAvailable)
        Dim tables = fit.wrapResults() ' Complete the actual legacy coefficient-statistic projection.
        Assert.IsTrue(tables.Count >= 5)
        Check(context, fixture, "beta", Beta, fit.results.Coeffs_est(0))
        Check(context, fixture, "scale", Scale, CDbl(fit.results.ModelTableVals(Array.IndexOf(fit.results.ModelTableLabels, "Scale"), 0)))
        Check(context, fixture, "QL", QuasiLikelihood, CDbl(fit.results.ModelTableVals(Array.IndexOf(fit.results.ModelTableLabels, "Quasi Likelihood"), 0)))
        For Each criterion In {"QIC", "QICu"} : Assert.IsTrue(Double.IsNaN(CDbl(fit.results.ModelTableVals(Array.IndexOf(fit.results.ModelTableLabels, criterion), 0)))) : Next
        Assert.AreEqual(True, Convert.ToBoolean(fit.results.ModelTableVals(Array.IndexOf(fit.results.ModelTableLabels, "Converged?"), 0), CultureInfo.InvariantCulture))
        Dim kinds As String() = {"Naive", "Robust", "Bias Reduced"}
        For index = 0 To kinds.Length - 1
            Dim covariance = fit.GetParameterCovarianceMatrix(kinds(index))
            Assert.AreEqual(1, covariance.GetLength(0)) : Assert.AreEqual(1, covariance.GetLength(1))
            Check(context, fixture, "cov" & kinds(index), Covariances(index), covariance(0, 0))
        Next
        Check(context, fixture, "SE", RobustSE, fit.results.Coeffs_SEs(0))
        Check(context, fixture, "z", RobustZ, fit.results.Coeffs_Zstat(0))
        Check(context, fixture, "pvalue", 0.0, fit.results.Coeffs_PvaluesZ(0))
        Check(context, fixture, "CIlo", RobustLower95, fit.results.Coeffs_CIlowZ(0))
        Check(context, fixture, "CIhi", RobustUpper95, fit.results.Coeffs_CIhighZ(0))
        Dim working = fit.WorkingCorrelationMatrix
        Assert.AreEqual(2, working.GetLength(0)) : Assert.AreEqual(2, working.GetLength(1))
        Check(context, fixture, "R[0,0]", 1.0, working(0, 0)) : Check(context, fixture, "R[1,1]", 1.0, working(1, 1))
        Check(context, fixture, "R[0,1]", Rho, working(0, 1)) : Check(context, fixture, "R[1,0]", Rho, working(1, 0))
        Dim y As Double() = {3, 7, 8, 11, 14, 16, 19, 21}, fitted = fit.PredictedResponsesInInputOrder, linear = fit.LinearPredictors, residual = fit.RawResiduals
        For row = 0 To 7
            Dim expected = 1.0 + Beta * (row + 1)
            Check(context, fixture, "mu[" & row & "]", expected, fitted(row)) : Check(context, fixture, "eta[" & row & "]", expected, linear(row))
            Check(context, fixture, "resRaw[" & row & "]", y(row) - expected, residual(row))
        Next
    End Sub
End Class
