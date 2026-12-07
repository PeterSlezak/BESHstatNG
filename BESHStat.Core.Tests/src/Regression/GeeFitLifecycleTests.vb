Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeFitLifecycleTests
    ' Frozen before production edits: numerical matrix budget is absolute 2e-8 +
    ' relative 2e-7. It accommodates iterative association estimation, not missing
    ' fields, nonfinite results, convergence claims, or covariance generation errors.
    Private Const AbsoluteTolerance As Double = 0.00000002R
    Private Const RelativeTolerance As Double = 0.0000002R
    Public Property TestContext As TestContext

    Private NotInheritable Class Inputs
        Public Values(,) As Double
        Public Clusters() As Object
        Public Rows() As Integer
        Public Offsets() As Double
        Public Visits() As Double
    End Class

    Private Shared Function GaussianInputs(Optional scenario As String = "original") As Inputs
        Dim clusterCount As Integer = If(scenario = "clusters", 10, 8)
        Dim a() As Double = {-0.8R, 0.2R, 0.6R, -0.4R, 0.9R, -0.3R, -0.6R, 0.4R, -0.2R, 0.7R}
        Dim b() As Double = {0.15R, -0.2R, 0.1R, 0.3R, -0.25R, 0.2R, -0.1R, -0.15R, 0.25R, -0.3R}
        Dim count As Integer = clusterCount * 3
        Dim visitLabels() As Double = {1.0R, 3.0R, 7.0R}
        Dim input As New Inputs With {.Values = New Double(count - 1, 1) {},
            .Clusters = New Object(count - 1) {}, .Rows = New Integer(count - 1) {},
            .Visits = New Double(count - 1) {}}
        If scenario = "offset" Then input.Offsets = New Double(count - 1) {}
        For g As Integer = 0 To clusterCount - 1
            For j As Integer = 0 To 2
                Dim i As Integer = 3 * g + j, t As Double = j - 1.0R
                Dim x As Double = 0.25R * (g - 3.5R) + t
                input.Values(i, 0) = 2.0R + 0.75R * x + a(g) + b(g) * t + 0.05R * t * t
                input.Values(i, 1) = If(scenario = "predictor", x + 0.1R * t * g, x)
                If scenario = "response" Then input.Values(i, 0) += 0.2R * g - 0.1R * t
                input.Clusters(i) = "subject-" & g.ToString(CultureInfo.InvariantCulture)
                input.Rows(i) = 101 + 37 * g + j
                input.Visits(i) = visitLabels(j)
                If input.Offsets IsNot Nothing Then input.Offsets(i) = 0.05R * g + 0.1R * t
            Next
        Next
        Return input
    End Function

    Private Shared Sub Supply(fit As GEE, input As Inputs, Optional omitTime As Boolean = False)
        fit.data(input.Values, input.Clusters, input.Rows, Offset:=input.Offsets,
                 time:=If(omitTime, Nothing, input.Visits))
        fit.setVarNames({"y", "x"}, "subject", If(input.Offsets Is Nothing, Nothing, "offset"), Nothing,
                        If(omitTime, Nothing, "visit"))
    End Sub

    Private Shared Function GaussianModel(Optional standardError As String = "Robust",
                                          Optional correlation As String = "Independence",
                                          Optional input As Inputs = Nothing,
                                          Optional omitTime As Boolean = False) As GEE
        Dim fit As New GEE(New Gaussian(), New Identity(), GEEcovStructUtils.createGEEcovMat(correlation), standardError)
        Supply(fit, If(input, GaussianInputs()), omitTime)
        fit.settingInputs(0.1R, 300, 0.0000000001R, False)
        fit.bIterationDetails = True
        fit.bComputeResiduals = True
        Return fit
    End Function

    Private Shared Function PowerModel() As GEE
        Dim fit As New GEE(New Poisson(), New Power(2.0R), New Independence(), "Robust")
        fit.data(New Double(,) {{1}, {3}, {3}, {1}, {4}, {6}, {6}, {4}},
            New Object() {"A", "A", "B", "B", "C", "C", "D", "D"},
            Offset:=Enumerable.Repeat(0.25R, 8).ToArray(), time:=New Double() {1, 2, 1, 2, 1, 2, 1, 2})
        fit.setVarNames({"y"}, "subject", "offset", Nothing, "visit")
        fit.settingInputs(0.1R, 300, 0.0000000001R, False)
        fit.startParams = New Double() {16.0R}
        fit.bIterationDetails = True
        Return fit
    End Function

    Private Shared Function Value(fit As GEE, label As String) As Object
        Dim row As Integer = Array.IndexOf(fit.results.ModelTableLabels, label)
        Assert.IsTrue(row >= 0, "Required named model field: " & label)
        Return fit.results.ModelTableVals(row, 0)
    End Function

    Private Shared Function Converged(fit As GEE) As Boolean
        Return Boolean.Parse(Convert.ToString(Value(fit, "Converged?"), CultureInfo.InvariantCulture))
    End Function

    Private Shared Sub Near(expected As Double, actual As Double, message As String)
        Assert.IsFalse(Double.IsNaN(actual) OrElse Double.IsInfinity(actual), message & " must be finite")
        Assert.AreEqual(expected, actual, AbsoluteTolerance + RelativeTolerance * Math.Abs(expected), message)
    End Sub

    Private Shared Sub MatrixNear(expected(,) As Double, actual(,) As Double, message As String,
                                  Optional multiplier As Double = 1.0R)
        Assert.IsNotNull(actual, message)
        Assert.AreEqual(expected.GetLength(0), actual.GetLength(0), message & " rows")
        Assert.AreEqual(expected.GetLength(1), actual.GetLength(1), message & " columns")
        For i As Integer = 0 To expected.GetLength(0) - 1
            For j As Integer = 0 To expected.GetLength(1) - 1
                Near(multiplier * expected(i, j), actual(i, j), message & "[" & i.ToString() & "," & j.ToString() & "]")
            Next
        Next
    End Sub

    Private Shared Sub VectorNear(expected() As Double, actual() As Double, message As String)
        Assert.AreEqual(expected.Length, actual.Length, message & " length")
        For i As Integer = 0 To expected.Length - 1 : Near(expected(i), actual(i), message) : Next
    End Sub

    Private Sub AssertNoCovarianceAvailable(fit As GEE, generation As String)
        Dim returned As New List(Of String)
        For Each kind As String In New String() {"naive", "robust", "biasreduced"}
            Try
                Dim matrix(,) As Double = fit.GetParameterCovarianceMatrix(kind)
                If TestContext IsNot Nothing Then TestContext.WriteLine(generation & "/" & kind & ": matrix available=" & (matrix IsNot Nothing).ToString())
                If matrix IsNot Nothing Then returned.Add(kind)
            Catch ex As InvalidOperationException
                If TestContext IsNot Nothing Then TestContext.WriteLine(generation & "/" & kind & ": explicit unavailability: " & ex.Message)
            End Try
        Next
        Assert.AreEqual(0, returned.Count, generation & " must not expose old fitted covariance: " & String.Join(",", returned))
    End Sub

    Private Shared Sub AssertNoResidualsAvailable(fit As GEE)
        Assert.IsNull(fit.RawResiduals)
        Assert.IsNull(fit.DevianceResiduals)
        Assert.IsNull(fit.PearsonResiduals)
        Assert.IsNull(fit.ScaledDevianceResiduals)
        Assert.IsNull(fit.ScaledPearsonResiduals)
        Assert.IsNull(fit.WorkingResiduals)
    End Sub

    Private NotInheritable Class InterruptAfterGeeIteration
        Implements IProgressReporter
        Public ReadOnly Messages As New List(Of String)
        Public Armed As Boolean
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            If Not String.IsNullOrEmpty(message) Then
                Messages.Add(message)
                Armed = True
            End If
        End Sub
    End Class

    Private Shared Function InterruptFit(fit As GEE, supplied As Boolean) As InterruptAfterGeeIteration
        Dim reporter As New InterruptAfterGeeIteration()
        Dim oldCancel As Func(Of Boolean) = CoreServices.Regression.CancellationRequested
        Dim oldInterrupt As Func(Of Boolean) = CoreServices.Regression.InterruptionRequested
        Try
            CoreServices.Regression.CancellationRequested = Nothing
            CoreServices.Regression.InterruptionRequested = Function() reporter.Armed
            fit.Fit(supplied, progress:=reporter)
        Finally
            CoreServices.Regression.CancellationRequested = oldCancel
            CoreServices.Regression.InterruptionRequested = oldInterrupt
        End Try
        Assert.AreEqual(1, reporter.Messages.Count, "Interrupt must follow exactly the first real GEE progress report.")
        StringAssert.Contains(reporter.Messages(0), "Iter 1")
        Return reporter
    End Function

    Private Sub Record(name As String, fit As GEE)
        If TestContext Is Nothing Then Return
        TestContext.WriteLine(name & ": convergence=" & Converged(fit).ToString() &
            "; iterations=" & Convert.ToString(Value(fit, "Number of Iterations"), CultureInfo.InvariantCulture) &
            "; rank=" & fit.ClusterScoreNumericRank.ToString(CultureInfo.InvariantCulture) &
            "; fullRankInference=" & fit.FullRankRobustJointInferenceAvailable.ToString() &
            "; beta=" & String.Join(",", fit.results.Coeffs_est.Select(Function(v) v.ToString("R", CultureInfo.InvariantCulture))))
        TestContext.WriteLine(name & "/working correlation=" & String.Join(",", fit.WorkingCorrelationMatrix.Cast(Of Double)().Select(Function(v) v.ToString("R", CultureInfo.InvariantCulture))))
        For Each label As String In New String() {"Scale", "Quasi Likelihood", "QIC", "QICu"}
            TestContext.WriteLine(name & "/" & label & "=" & Convert.ToDouble(Value(fit, label), CultureInfo.InvariantCulture).ToString("R", CultureInfo.InvariantCulture))
        Next
        For Each kind As String In New String() {"Naive", "Robust", "Bias Reduced"}
            Dim matrix(,) As Double = fit.GetParameterCovarianceMatrix(kind)
            TestContext.WriteLine(name & "/" & kind & "=" & String.Join(",", matrix.Cast(Of Double)().Select(Function(v) v.ToString("R", CultureInfo.InvariantCulture))))
        Next
    End Sub

    Private Shared Sub ReportConvergenceIs(fit As GEE, expected As Boolean)
        Dim report(,) As Object = fit.wrapResults()(1).returnSelf()
        Dim found As Boolean = False
        For r As Integer = 0 To report.GetLength(0) - 1
            For c As Integer = 0 To report.GetLength(1) - 2
                If Convert.ToString(report(r, c), CultureInfo.InvariantCulture) = "Converged?" Then
                    Assert.AreEqual(expected, Boolean.Parse(Convert.ToString(report(r, c + 1), CultureInfo.InvariantCulture)))
                    found = True
                End If
            Next
        Next
        Assert.IsTrue(found, "Actual owning report must contain the named convergence row.")
    End Sub

    Private Shared Function PrivateFitField(name As String) As FieldInfo
        Dim field As FieldInfo = GetType(GEE).GetField(name, BindingFlags.Instance Or BindingFlags.NonPublic)
        Assert.IsNotNull(field, "The narrow publication invariant must refer to the actual owning field: " & name)
        Return field
    End Function

    Private Shared Sub SetPrivateFitField(fit As GEE, name As String, value As Object)
        PrivateFitField(name).SetValue(fit, value)
    End Sub

    Private Shared Function CovarianceBits(matrix(,) As Double) As Long()
        Return matrix.Cast(Of Double)().Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray()
    End Function

    <DataTestMethod>
    <DataRow(True)>
    <DataRow(False)>
    Public Sub ReflectionInvariantRequiresCompletedCovariancePublication(zeroPlaceholder As Boolean)
        ' Deliberately manufactured state invariant. This is not a reproducer of
        ' an ordinary-data numerical failure, cancellation, or native execution.
        Dim fit As GEE = GaussianModel()
        fit.Fit(False)
        Assert.IsTrue(Converged(fit))
        Assert.AreEqual(fit.Nparams, fit.ClusterScoreNumericRank)
        Assert.IsTrue(fit.NoGroup > fit.Nparams)
        Assert.IsTrue(CBool(PrivateFitField("pCovarianceAvailable").GetValue(fit)))
        Dim completed(,) As Double = fit.GetParameterCovarianceMatrix("robust")
        Dim placeholder(,) As Double = If(zeroPlaceholder,
            New Double(fit.Nparams - 1, fit.Nparams - 1) {}, DirectCast(completed.Clone(), Double(,)))
        SetPrivateFitField(fit, "pCovRobust", placeholder)
        SetPrivateFitField(fit, "pCovarianceAvailable", False)

        Dim advertised As Boolean = fit.FullRankRobustJointInferenceAvailable
        Dim returned(,) As Double = New Double(,) {{-777.0R}}
        Dim retrieved As Boolean = fit.TryGetFullRankRobustJointCovariance(returned)
        If TestContext IsNot Nothing Then TestContext.WriteLine(
            "MANUFACTURED PUBLICATION INVARIANT, not an ordinary Fit failure: finite zero placeholder=" &
            zeroPlaceholder.ToString() & "; converged=True; rank=p=" & fit.Nparams.ToString(CultureInfo.InvariantCulture) &
            "; clusters=" & fit.NoGroup.ToString(CultureInfo.InvariantCulture) &
            "; completion=False; advertised=" & advertised.ToString() & "; TryGet=" & retrieved.ToString() &
            "; returned matrix=" & (returned IsNot Nothing).ToString())
        Assert.IsNull(fit.GetParameterCovarianceMatrix("robust"), "The existing raw getter already gates this same incomplete stage.")
        Assert.IsFalse(advertised, "Finite storage and converged/rank predicates cannot publish an incomplete covariance stage.")
        Assert.IsFalse(retrieved)
        Assert.IsNull(returned, "TryGet must clear the caller's ByRef matrix before returning False.")

        ' Restore the real completed matrix, not the manufactured zero storage.
        SetPrivateFitField(fit, "pCovRobust", completed)
        SetPrivateFitField(fit, "pCovarianceAvailable", True)
        Assert.IsTrue(fit.FullRankRobustJointInferenceAvailable)
        Assert.IsTrue(fit.TryGetFullRankRobustJointCovariance(returned))
        CollectionAssert.AreEqual(CovarianceBits(completed), CovarianceBits(returned))
    End Sub

    <DataTestMethod>
    <DataRow("not-converged")>
    <DataRow("insufficient-clusters")>
    <DataRow("rank-deficient")>
    <DataRow("nonfinite-matrix")>
    <DataRow("missing-matrix")>
    Public Sub ReflectionInvariantRetainsExistingFullRankPredicates(boundary As String)
        ' One isolated predicate is invalidated on a genuine completed fit. The
        ' publication fix must not replace the existing independent safeguards.
        Dim fit As GEE = GaussianModel()
        fit.Fit(False)
        Assert.IsTrue(fit.FullRankRobustJointInferenceAvailable)
        Assert.IsTrue(CBool(PrivateFitField("pCovarianceAvailable").GetValue(fit)))
        Select Case boundary
            Case "not-converged" : SetPrivateFitField(fit, "pConverged", False)
            Case "insufficient-clusters" : SetPrivateFitField(fit, "pNoGroup", fit.Nparams)
            Case "rank-deficient" : SetPrivateFitField(fit, "pClusterScoreRank", fit.Nparams - 1)
            Case "nonfinite-matrix"
                Dim matrix(,) As Double = fit.GetParameterCovarianceMatrix("robust")
                matrix(0, 0) = Double.NaN
                SetPrivateFitField(fit, "pCovRobust", matrix)
            Case "missing-matrix" : SetPrivateFitField(fit, "pCovRobust", Nothing)
            Case Else : Assert.Fail("Unknown explicitly enumerated invariant boundary.")
        End Select
        Dim advertised As Boolean = fit.FullRankRobustJointInferenceAvailable
        Dim returned(,) As Double = New Double(,) {{-777.0R}}
        Dim retrieved As Boolean = fit.TryGetFullRankRobustJointCovariance(returned)
        If TestContext IsNot Nothing Then TestContext.WriteLine(
            "MANUFACTURED SINGLE-PREDICATE INVARIANT: " & boundary &
            "; completion=True; advertised=" & advertised.ToString() & "; TryGet=" & retrieved.ToString())
        Assert.IsFalse(advertised, boundary)
        Assert.IsFalse(retrieved, boundary)
        Assert.IsNull(returned, boundary)
    End Sub

    <TestMethod>
    Public Sub CompletedCovariancePublicationReturnsExactIndependentClones()
        Dim fit As GEE = GaussianModel()
        fit.Fit(False)
        Assert.IsTrue(CBool(PrivateFitField("pCovarianceAvailable").GetValue(fit)))
        Assert.IsTrue(fit.FullRankRobustJointInferenceAvailable)
        Dim ordinary(,) As Double = fit.GetParameterCovarianceMatrix("robust")
        Dim first(,) As Double = Nothing, second(,) As Double = Nothing
        Assert.IsTrue(fit.TryGetFullRankRobustJointCovariance(first))
        Assert.IsTrue(fit.TryGetFullRankRobustJointCovariance(second))
        Assert.AreNotSame(first, second)
        CollectionAssert.AreEqual(CovarianceBits(ordinary), CovarianceBits(first))
        CollectionAssert.AreEqual(CovarianceBits(ordinary), CovarianceBits(second))
        first(0, 0) = -98765.0R
        Assert.IsTrue(fit.TryGetFullRankRobustJointCovariance(second))
        CollectionAssert.AreEqual(CovarianceBits(ordinary), CovarianceBits(second), "Mutating a returned clone must not affect published covariance bits.")
        Record("actual completed covariance publication", fit)
    End Sub

    <TestMethod>
    Public Sub ReflectionInvariantFailedBiasConstructionCannotCachePlaceholder()
        ' A synthetic private-call boundary, not an ordinary Fit failure: a
        ' malformed bread dimension and temporarily empty loop force the final
        ' matrix multiply to throw. No shipping fault-injection hook is added.
        Dim fit As GEE = GaussianModel()
        fit.Fit(False)
        Dim raw(,) As Double = fit.GetParameterCovarianceMatrix("robust")
        Dim naive(,) As Double = fit.GetParameterCovarianceMatrix("naive")
        Assert.IsNull(PrivateFitField("pCovBiasCorr").GetValue(fit), "Robust construction has not queried the lazy bias estimator.")
        Dim construction As MethodInfo = GetType(GEE).GetMethod("ComputeBScovMat", BindingFlags.Instance Or BindingFlags.NonPublic)
        Assert.IsNotNull(construction)
        Dim groups As Integer = fit.NoGroup
        Dim failure As TargetInvocationException = Nothing
        Try
            SetPrivateFitField(fit, "pNoGroup", 0)
            failure = Assert.ThrowsException(Of TargetInvocationException)(
                Sub() construction.Invoke(fit, New Object() {New Double(,) {{1.0R}}}))
        Finally
            SetPrivateFitField(fit, "pNoGroup", groups)
        End Try
        Assert.IsInstanceOfType(failure.InnerException, GetType(ArgumentException))
        Dim cached As Object = PrivateFitField("pCovBiasCorr").GetValue(fit)
        If TestContext IsNot Nothing Then TestContext.WriteLine(
            "MANUFACTURED PRIVATE BIAS PUBLICATION BOUNDARY, not an ordinary Fit failure: " &
            failure.InnerException.Message & "; cached matrix after throw=" & (cached IsNot Nothing).ToString() &
            "; completed raw covariance=" & CBool(PrivateFitField("pCovarianceAvailable").GetValue(fit)).ToString())
        Assert.IsTrue(CBool(PrivateFitField("pCovarianceAvailable").GetValue(fit)), "Later bias construction must not revoke completed current raw covariance.")
        CollectionAssert.AreEqual(CovarianceBits(raw), CovarianceBits(fit.GetParameterCovarianceMatrix("robust")))
        CollectionAssert.AreEqual(CovarianceBits(naive), CovarianceBits(fit.GetParameterCovarianceMatrix("naive")))
        Assert.IsTrue(fit.FullRankRobustJointInferenceAvailable)
        Dim joint(,) As Double = Nothing
        Assert.IsTrue(fit.TryGetFullRankRobustJointCovariance(joint))
        CollectionAssert.AreEqual(CovarianceBits(raw), CovarianceBits(joint))
        Assert.IsNull(cached, "A failed bias construction cannot cache a preallocated or partial matrix as success.")

        Dim fresh As GEE = GaussianModel()
        fresh.Fit(False)
        Dim expected(,) As Double = fresh.GetParameterCovarianceMatrix("biasreduced")
        CollectionAssert.AreEqual(CovarianceBits(expected), CovarianceBits(fit.GetParameterCovarianceMatrix("biasreduced")),
                                  "A valid public lazy retry computes the complete covariance without using a failed placeholder.")
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub InterruptedRefitCannotReuseEarlierConvergence(power2 As Boolean)
        Dim reused As GEE = If(power2, PowerModel(), GaussianModel())
        reused.Fit(power2)
        Record("completed initial fit", reused)
        Assert.IsTrue(Converged(reused))
        Assert.IsTrue(reused.FullRankRobustJointInferenceAvailable)
        Dim original() As Double = DirectCast(reused.results.Coeffs_est.Clone(), Double())
        Dim fresh As GEE = If(power2, PowerModel(), GaussianModel())
        InterruptFit(fresh, power2)
        InterruptFit(reused, power2)
        Record("fresh interrupted", fresh) : Record("reused interrupted", reused)
        VectorNear(fresh.results.Coeffs_est, reused.results.Coeffs_est, "Same admitted first-iteration beta")
        MatrixNear(fresh.GetParameterCovarianceMatrix("Robust"), reused.GetParameterCovarianceMatrix("Robust"), "Same partial sandwich")
        Assert.AreEqual(fresh.ClusterScoreNumericRank, reused.ClusterScoreNumericRank)
        Assert.IsFalse(Converged(fresh))
        Assert.IsFalse(Converged(reused), "A previous successful Fit cannot certify this interrupted generation.")
        Assert.IsFalse(reused.FullRankRobustJointInferenceAvailable)
        Dim covariance(,) As Double = New Double(,) {{-123.0R}}
        Assert.IsFalse(reused.TryGetFullRankRobustJointCovariance(covariance))
        Assert.IsNull(covariance)
        ReportConvergenceIs(reused, False)
        reused.Fit(power2)
        Record("successful retry", reused)
        Assert.IsTrue(Converged(reused))
        Assert.IsTrue(reused.FullRankRobustJointInferenceAvailable)
        Assert.IsTrue(reused.TryGetFullRankRobustJointCovariance(covariance))
        VectorNear(original, reused.results.Coeffs_est, "Successful retry beta")
        ReportConvergenceIs(reused, True)
    End Sub

    <TestMethod>
    Public Sub CancellationExceptionCannotRetainEarlierInferenceAndCanRetry()
        Dim fit As GEE = GaussianModel()
        fit.Fit(False)
        Assert.IsTrue(fit.FullRankRobustJointInferenceAvailable)
        Dim beta() As Double = DirectCast(fit.results.Coeffs_est.Clone(), Double())
        Dim reporter As New InterruptAfterGeeIteration()
        Dim oldCancel As Func(Of Boolean) = CoreServices.Regression.CancellationRequested
        Dim oldInterrupt As Func(Of Boolean) = CoreServices.Regression.InterruptionRequested
        Try
            CoreServices.Regression.CancellationRequested = Function() reporter.Armed
            CoreServices.Regression.InterruptionRequested = Nothing
            Assert.ThrowsException(Of OperationCanceledException)(Sub() fit.Fit(False, progress:=reporter))
        Finally
            CoreServices.Regression.CancellationRequested = oldCancel
            CoreServices.Regression.InterruptionRequested = oldInterrupt
        End Try
        If TestContext IsNot Nothing Then TestContext.WriteLine("Cancelled fit: progress count=" & reporter.Messages.Count.ToString(CultureInfo.InvariantCulture) & "; retained full-rank inference=" & fit.FullRankRobustJointInferenceAvailable.ToString() & "; residuals present=" & (fit.RawResiduals IsNot Nothing).ToString())
        AssertNoCovarianceAvailable(fit, "cancelled fit")
        Assert.AreEqual(1, reporter.Messages.Count, "Cancellation is armed by actual GEE progress, after auxiliary initialization.")
        Assert.IsFalse(fit.FullRankRobustJointInferenceAvailable, "The prior successful generation cannot certify a cancelled fit.")
        Dim covariance(,) As Double = Nothing
        Assert.IsFalse(fit.TryGetFullRankRobustJointCovariance(covariance))
        Assert.IsNull(covariance)
        AssertNoResidualsAvailable(fit)
        fit.Fit(False)
        Assert.IsTrue(Converged(fit))
        Assert.IsTrue(fit.FullRankRobustJointInferenceAvailable)
        VectorNear(beta, fit.results.Coeffs_est, "Retry after cancellation")
    End Sub

    <TestMethod>
    Public Sub AuxiliaryFailureCannotExposeThePreviousCompletedFit()
        Dim fit As GEE = GaussianModel()
        fit.Fit(False)
        Dim beta() As Double = DirectCast(fit.results.Coeffs_est.Clone(), Double())
        Dim oldBias(,) As Double = fit.GetParameterCovarianceMatrix("biasreduced")
        fit.settingInputs(0.1R, 0, 0.0000000001R, False)
        Dim ex As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Sub() fit.Fit(False))
        If TestContext IsNot Nothing Then TestContext.WriteLine("Auxiliary failure: " & ex.Message & "; retained inference=" & fit.FullRankRobustJointInferenceAvailable.ToString() & "; residuals present=" & (fit.RawResiduals IsNot Nothing).ToString())
        StringAssert.Contains(ex.Message, "independence")
        AssertNoCovarianceAvailable(fit, "auxiliary failure")
        Assert.IsFalse(fit.FullRankRobustJointInferenceAvailable)
        Dim covariance(,) As Double = Nothing
        Assert.IsFalse(fit.TryGetFullRankRobustJointCovariance(covariance))
        Assert.IsNull(covariance)
        AssertNoResidualsAvailable(fit)
        fit.settingInputs(0.1R, 300, 0.0000000001R, False)
        fit.Fit(False)
        Assert.IsTrue(Converged(fit))
        VectorNear(beta, fit.results.Coeffs_est, "Retry after auxiliary failure")
        MatrixNear(oldBias, fit.GetParameterCovarianceMatrix("biasreduced"), "New successful generation recomputes bias covariance")
    End Sub

    <DataTestMethod>
    <DataRow("Robust")>
    <DataRow("Naive")>
    <DataRow("Bias Reduced")>
    Public Sub CovarianceQueriesBelongToTheLatestFitGeneration(standardError As String)
        Dim fit As GEE = GaussianModel(standardError)
        fit.Fit(False, scalingFactor:=1.0R)
        Dim beta() As Double = DirectCast(fit.results.Coeffs_est.Clone(), Double())
        Dim scale As Double = Convert.ToDouble(Value(fit, "Scale"), CultureInfo.InvariantCulture)
        Dim qic As Double = Convert.ToDouble(Value(fit, "QIC"), CultureInfo.InvariantCulture)
        Dim firstBias(,) As Double = fit.GetParameterCovarianceMatrix("biasreduced")
        Dim firstNaive(,) As Double = fit.GetParameterCovarianceMatrix("naive")
        Dim firstRobust(,) As Double = fit.GetParameterCovarianceMatrix("robust")
        Record("scale one " & standardError, fit)
        Dim detachedBias(,) As Double = fit.GetParameterCovarianceMatrix("biascorrected")
        Dim detachedNaive(,) As Double = fit.GetParameterCovarianceMatrix("model")
        Dim detachedRobust(,) As Double = fit.GetParameterCovarianceMatrix("empirical")
        detachedBias(0, 0) = -98765.0R : detachedNaive(0, 0) = -98765.0R : detachedRobust(0, 0) = -98765.0R
        MatrixNear(firstBias, fit.GetParameterCovarianceMatrix("manclderouen"), "Defensive bias clone")
        fit.Fit(False, scalingFactor:=2.0R)
        Dim fresh As GEE = GaussianModel(standardError)
        fresh.Fit(False, scalingFactor:=2.0R)
        Record("scale two reused " & standardError, fit) : Record("scale two fresh " & standardError, fresh)
        VectorNear(beta, fit.results.Coeffs_est, "Covariance presentation scaling leaves beta unchanged")
        Near(scale, Convert.ToDouble(Value(fit, "Scale"), CultureInfo.InvariantCulture), "Residual scale unchanged")
        Near(qic, Convert.ToDouble(Value(fit, "QIC"), CultureInfo.InvariantCulture), "QIC removes presentation-only scaling")
        MatrixNear(firstNaive, fit.GetParameterCovarianceMatrix("modelbased"), "Twice naive", 2.0R)
        MatrixNear(firstRobust, fit.GetParameterCovarianceMatrix("sandwich"), "Twice robust", 2.0R)
        For Each aliasName As String In New String() {"biasreduced", "biascorrected", "biascorr", "manclderouen", "Bias Reduced"}
            Dim actual(,) As Double = fit.GetParameterCovarianceMatrix(aliasName)
            MatrixNear(firstBias, actual, "Twice bias " & aliasName, 2.0R)
            MatrixNear(fresh.GetParameterCovarianceMatrix(aliasName), actual, "Fresh/reused bias " & aliasName)
            actual(0, 0) = -12345.0R
            MatrixNear(firstBias, fit.GetParameterCovarianceMatrix(aliasName), "Repeated defensive query " & aliasName, 2.0R)
        Next
        MatrixNear(fresh.GetParameterCovarianceMatrix(), fit.GetParameterCovarianceMatrix(), "Default constructor selection")
        firstBias(0, 0) = -1.0R : firstNaive(0, 0) = -1.0R : firstRobust(0, 0) = -1.0R
        MatrixNear(fresh.GetParameterCovarianceMatrix("biascorr"), fit.GetParameterCovarianceMatrix("biascorr"), "Old arrays cannot contaminate new fit")
    End Sub

    <DataTestMethod>
    <DataRow("Exchangeable")>
    <DataRow("Autoregressive")>
    <DataRow("Toeplitz")>
    Public Sub AssociationRefitsInvalidateLazyCovarianceAtEquivalentConvergedState(correlation As String)
        Dim fit As GEE = GaussianModel(correlation:=correlation)
        fit.Fit(False, scalingFactor:=1.0R)
        Dim firstBeta() As Double = DirectCast(fit.results.Coeffs_est.Clone(), Double())
        Dim firstAssociation(,) As Double = DirectCast(fit.WorkingCorrelationMatrix.Clone(), Double(,))
        Dim firstScale As Double = Convert.ToDouble(Value(fit, "Scale"), CultureInfo.InvariantCulture)
        Dim firstBias(,) As Double = fit.GetParameterCovarianceMatrix("biasreduced")
        Dim firstNaive(,) As Double = fit.GetParameterCovarianceMatrix("naive")
        Dim firstRobust(,) As Double = fit.GetParameterCovarianceMatrix("robust")
        Record(correlation & " first converged association", fit)
        Assert.IsTrue(Converged(fit))
        fit.Fit(False, scalingFactor:=2.0R)
        Dim fresh As GEE = GaussianModel(correlation:=correlation)
        fresh.Fit(False, scalingFactor:=2.0R)
        Record(correlation & " reused warm association", fit)
        Record(correlation & " fresh converged association", fresh)
        Assert.IsTrue(Converged(fit))
        Assert.IsTrue(Converged(fresh))
        ' Do not assume a retained association is equivalent. Establish beta, rho
        ' and residual scale equivalence before testing presentation scaling.
        MatrixNear(firstAssociation, fit.WorkingCorrelationMatrix, "Warm association converges to equivalent structure")
        MatrixNear(fresh.WorkingCorrelationMatrix, fit.WorkingCorrelationMatrix, "Fresh/refit equivalent association")
        VectorNear(firstBeta, fit.results.Coeffs_est, "Equivalent association beta")
        VectorNear(fresh.results.Coeffs_est, fit.results.Coeffs_est, "Fresh association beta")
        Near(firstScale, Convert.ToDouble(Value(fit, "Scale"), CultureInfo.InvariantCulture), "Equivalent association residual scale")
        MatrixNear(firstNaive, fit.GetParameterCovarianceMatrix("naive"), "Association naive scale", 2.0R)
        MatrixNear(firstRobust, fit.GetParameterCovarianceMatrix("robust"), "Association robust scale", 2.0R)
        MatrixNear(firstBias, fit.GetParameterCovarianceMatrix("biascorr"), "Association lazy bias scale", 2.0R)
        MatrixNear(fresh.GetParameterCovarianceMatrix("biasreduced"), fit.GetParameterCovarianceMatrix("biasreduced"), "Fresh association lazy bias covariance")
    End Sub

    Private Shared Function OneClusterInputs() As Inputs
        Dim input As Inputs = GaussianInputs()
        For i As Integer = 0 To input.Clusters.Length - 1
            input.Clusters(i) = "one"
            input.Visits(i) = i + 1.0R
        Next
        Return input
    End Function

    <TestMethod>
    Public Sub SingularJointInferencePreservesTheCurrentRawSandwich()
        Dim fit As GEE = GaussianModel(input:=OneClusterInputs())
        fit.Fit(False)
        If TestContext IsNot Nothing Then TestContext.WriteLine("One-cluster rank=" & fit.ClusterScoreNumericRank.ToString(CultureInfo.InvariantCulture) & "; converged=" & Converged(fit).ToString())
        Assert.IsTrue(Converged(fit))
        Assert.IsTrue(fit.ClusterScoreNumericRank < fit.Nparams)
        Assert.IsFalse(fit.FullRankRobustJointInferenceAvailable)
        Dim joint(,) As Double = Nothing
        Assert.IsFalse(fit.TryGetFullRankRobustJointCovariance(joint))
        Assert.IsNull(joint)
        Dim raw(,) As Double = fit.GetParameterCovarianceMatrix("robust")
        Assert.IsNotNull(raw)
        Assert.IsNotNull(fit.GetParameterCovarianceMatrix("naive"))
        For Each entry As Double In raw : Assert.IsFalse(Double.IsNaN(entry) OrElse Double.IsInfinity(entry)) : Next
        For attempt As Integer = 0 To 1
            Dim ex As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Sub() fit.GetParameterCovarianceMatrix("biasreduced"))
            If TestContext IsNot Nothing Then TestContext.WriteLine("Singular bias attempt " & attempt.ToString(CultureInfo.InvariantCulture) & ": " & ex.Message)
            StringAssert.Contains(ex.Message, "unavailable")
            MatrixNear(raw, fit.GetParameterCovarianceMatrix("robust"), "Strict bias failure preserves current raw sandwich")
        Next
        fit.Fit(False)
        MatrixNear(raw, fit.GetParameterCovarianceMatrix("robust"), "Successful robust retry remains raw, singular covariance")
    End Sub

    <TestMethod>
    Public Sub BiasReducedFailureCannotReturnAnEarlierGenerationCovariance()
        Dim fit As GEE = GaussianModel("Bias Reduced")
        fit.Fit(False)
        Dim oldBias(,) As Double = fit.GetParameterCovarianceMatrix("biasreduced")
        Record("before selected-bias strict failure rebind", fit)
        Supply(fit, OneClusterInputs())
        Dim ex As InvalidOperationException = Assert.ThrowsException(Of InvalidOperationException)(Sub() fit.Fit(False))
        If TestContext IsNot Nothing Then TestContext.WriteLine("Selected bias-reduced failure: " & ex.Message)
        StringAssert.Contains(ex.Message, "unavailable")
        Assert.IsFalse(fit.FullRankRobustJointInferenceAvailable)
        ' Selected bias correction failed after current naive/robust calculation.
        ' Their completed current stage remains available despite the later
        ' selected-bias failure; compare it with a fresh actual robust fit.
        Assert.IsTrue(CBool(PrivateFitField("pCovarianceAvailable").GetValue(fit)))
        Dim completedRaw(,) As Double = fit.GetParameterCovarianceMatrix("robust")
        Dim completedNaive(,) As Double = fit.GetParameterCovarianceMatrix("naive")
        Assert.IsNotNull(completedRaw)
        Assert.IsNotNull(completedNaive)
        Dim rawReference As GEE = GaussianModel(input:=OneClusterInputs())
        rawReference.Fit(False)
        CollectionAssert.AreEqual(CovarianceBits(rawReference.GetParameterCovarianceMatrix("robust")), CovarianceBits(completedRaw),
                                  "Later selected-bias failure preserves exact completed current raw covariance.")
        CollectionAssert.AreEqual(CovarianceBits(rawReference.GetParameterCovarianceMatrix("naive")), CovarianceBits(completedNaive),
                                  "Later selected-bias failure preserves exact completed current naive covariance.")
        Dim returnedBias(,) As Double = Nothing
        Try
            returnedBias = fit.GetParameterCovarianceMatrix("biascorr")
        Catch unavailable As InvalidOperationException
            If TestContext IsNot Nothing Then TestContext.WriteLine("Failed generation bias getter: " & unavailable.Message)
        End Try
        Assert.IsNull(returnedBias, "The covariance from the previous successful generation is not a fallback.")
        AssertNoResidualsAvailable(fit)
        Supply(fit, GaussianInputs())
        fit.Fit(False)
        Assert.IsTrue(Converged(fit))
        MatrixNear(oldBias, fit.GetParameterCovarianceMatrix("biasreduced"), "Successful retry after strict bias failure")
    End Sub

    <TestMethod>
    Public Sub InvalidPreAdmissionRequestsPreserveTheCompletedFit()
        Dim fit As GEE = GaussianModel()
        fit.Fit(False)
        Dim original As Object = fit.results, beta() As Double = DirectCast(fit.results.Coeffs_est.Clone(), Double())
        Dim bias(,) As Double = fit.GetParameterCovarianceMatrix("biasreduced")
        Record("before invalid pre-admission requests", fit)
        For Each scaling As Double In New Double() {0.0R, -1.0R, Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity}
            Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() fit.Fit(False, scalingFactor:=scaling))
            Assert.AreSame(original, fit.results)
            Assert.IsTrue(Converged(fit))
            MatrixNear(bias, fit.GetParameterCovarianceMatrix("biasreduced"), "Invalid scale preserves covariance")
        Next
        For Each starts As Double() In New Double()() {Nothing, New Double() {1.0R}, New Double() {1.0R, Double.NaN}}
            fit.startParams = starts
            Assert.ThrowsException(Of ArgumentException)(Sub() fit.Fit(True))
            Assert.AreSame(original, fit.results)
            VectorNear(beta, fit.results.Coeffs_est, "Invalid supplied starts preserve fit")
        Next
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() fit.settingInputs(0.2R, 0, Double.NaN, True))
        Assert.AreSame(original, fit.results)
        Assert.IsFalse(fit.UseP)
        fit.Fit(False)
        Assert.IsTrue(Converged(fit))
        Near(0.1R, fit.results.alpha, "Rejected controls preserve alpha")
        VectorNear(beta, fit.results.Coeffs_est, "Valid retry after invalid controls")
    End Sub

    <TestMethod>
    Public Sub DisabledResidualsDoNotExposeThePreviousFitGeneration()
        Dim fit As GEE = GaussianModel()
        fit.Fit(False)
        Dim oldResiduals() As Double = fit.RawResiduals
        Assert.IsNotNull(oldResiduals)
        fit.bComputeResiduals = False
        fit.Fit(False, scalingFactor:=2.0R)
        If TestContext IsNot Nothing Then TestContext.WriteLine("Residuals disabled: old length=" & oldResiduals.Length.ToString(CultureInfo.InvariantCulture) & "; current raw residuals present=" & (fit.RawResiduals IsNot Nothing).ToString())
        Assert.IsNull(fit.RawResiduals, "Residuals not requested by this fit must not be inherited from the last fit.")
        Assert.IsNull(fit.DevianceResiduals)
        Assert.IsNull(fit.PearsonResiduals)
        Assert.IsNull(fit.ScaledDevianceResiduals)
        Assert.IsNull(fit.ScaledPearsonResiduals)
        Assert.IsNull(fit.WorkingResiduals)
        fit.Residuals()
        VectorNear(oldResiduals, fit.RawResiduals, "Explicit residual query recomputes current generation")
        oldResiduals(0) = 1.0E20R
        Assert.AreNotEqual(oldResiduals(0), fit.RawResiduals(0))
    End Sub

    <TestMethod>
    Public Sub InvalidDataMutationCannotExposePriorInference()
        Dim fit As GEE = GaussianModel()
        fit.Fit(False)
        Dim beta() As Double = DirectCast(fit.results.Coeffs_est.Clone(), Double())
        Dim oldBias(,) As Double = fit.GetParameterCovarianceMatrix("biasreduced")
        Dim ex As ArgumentException = Assert.ThrowsException(Of ArgumentException)(
            Sub() fit.data(New Double(,) {{1.0R, 2.0R}}, New Object() {"invalid"}))
        If TestContext IsNot Nothing Then TestContext.WriteLine("Invalid data after first mutation: " & ex.Message &
            "; n=" & fit.Nobs.ToString(CultureInfo.InvariantCulture) & "; p=" & fit.Nparams.ToString(CultureInfo.InvariantCulture) &
            "; old inference advertised=" & fit.FullRankRobustJointInferenceAvailable.ToString() &
            "; old residuals present=" & (fit.RawResiduals IsNot Nothing).ToString())
        AssertNoCovarianceAvailable(fit, "invalid data mutation")
        Assert.IsFalse(fit.FullRankRobustJointInferenceAvailable)
        Dim joint(,) As Double = Nothing
        Assert.IsFalse(fit.TryGetFullRankRobustJointCovariance(joint))
        Assert.IsNull(joint)
        AssertNoResidualsAvailable(fit)
        ' data() has no atomic unchanged-state promise. Replace invalid raw input
        ' through the supported route before retrying instead of assuming rollback.
        Supply(fit, GaussianInputs())
        fit.Fit(False)
        Assert.IsTrue(Converged(fit))
        VectorNear(beta, fit.results.Coeffs_est, "Valid data replacement retry")
        MatrixNear(oldBias, fit.GetParameterCovarianceMatrix("biasreduced"), "New covariance after invalid data replacement")
    End Sub

    <DataTestMethod>
    <DataRow("response", False)>
    <DataRow("predictor", False)>
    <DataRow("offset", False)>
    <DataRow("clusters", False)>
    <DataRow("original", True)>
    Public Sub RepeatedDataReplacesClusterAndRowState(scenario As String, initiallyMissingTime As Boolean)
        Dim fit As GEE = GaussianModel(omitTime:=initiallyMissingTime)
        fit.Fit(False)
        Dim oldBias(,) As Double = fit.GetParameterCovarianceMatrix("biasreduced")
        Dim replacement As Inputs = GaussianInputs(scenario)
        If TestContext IsNot Nothing Then TestContext.WriteLine("Repeated data: scenario=" & scenario & "; initially missing time=" & initiallyMissingTime.ToString() & "; old clusters=" & fit.NoGroup.ToString(CultureInfo.InvariantCulture) & "; new rows=" & replacement.Values.GetLength(0).ToString(CultureInfo.InvariantCulture))
        Supply(fit, replacement)
        fit.Fit(False)
        Dim fresh As GEE = GaussianModel(input:=GaussianInputs(scenario))
        fresh.Fit(False)
        Assert.IsTrue(fit.hasTime)
        Assert.AreEqual(replacement.Values.GetLength(0), fit.Nobs)
        Assert.AreEqual(fresh.NoGroup, fit.NoGroup)
        VectorNear(fresh.results.Coeffs_est, fit.results.Coeffs_est, "Replaced data beta")
        VectorNear(fresh.PredictedResponses, fit.PredictedResponses, "Replaced row predictions")
        VectorNear(fresh.LinearPredictors, fit.LinearPredictors, "Replaced row predictors")
        VectorNear(fresh.RawResiduals, fit.RawResiduals, "Replaced row residuals")
        For Each kind As String In New String() {"naive", "robust", "biasreduced"}
            MatrixNear(fresh.GetParameterCovarianceMatrix(kind), fit.GetParameterCovarianceMatrix(kind), "Replaced data " & kind)
        Next
        oldBias(0, 0) = -1.0R
        MatrixNear(fresh.GetParameterCovarianceMatrix("biascorr"), fit.GetParameterCovarianceMatrix("biascorr"), "Detached old data covariance")
    End Sub

    ' Independently authored Gaussian block algebra. For exchangeable correlation
    ' this verifies fields conditional on captured rho; it is not an independent
    ' association estimator. The independence beta is an independent OLS refit.
    Private NotInheritable Class GaussianReference
        Public Beta() As Double
        Public Naive(,) As Double
        Public Robust(,) As Double
        Public Bias(,) As Double
        Public Scale As Double
        Public Asymmetry As Double
    End Class

    Private Shared Function Product(a(,) As Double, b(,) As Double) As Double(,)
        Dim result(a.GetLength(0) - 1, b.GetLength(1) - 1) As Double
        For i As Integer = 0 To a.GetLength(0) - 1
            For j As Integer = 0 To b.GetLength(1) - 1
                For k As Integer = 0 To a.GetLength(1) - 1 : result(i, j) += a(i, k) * b(k, j) : Next
            Next
        Next
        Return result
    End Function

    Private Shared Function Transpose(a(,) As Double) As Double(,)
        Dim result(a.GetLength(1) - 1, a.GetLength(0) - 1) As Double
        For i As Integer = 0 To a.GetLength(0) - 1
            For j As Integer = 0 To a.GetLength(1) - 1 : result(j, i) = a(i, j) : Next
        Next
        Return result
    End Function

    Private Shared Function SolveFullRank(a(,) As Double, b(,) As Double) As Double(,)
        Dim n As Integer = a.GetLength(0), width As Integer = b.GetLength(1)
        Dim aug(n - 1, n + width - 1) As Double
        For i As Integer = 0 To n - 1
            For j As Integer = 0 To n - 1 : aug(i, j) = a(i, j) : Next
            For j As Integer = 0 To width - 1 : aug(i, n + j) = b(i, j) : Next
        Next
        For k As Integer = 0 To n - 1
            Dim pivot As Integer = k
            For i As Integer = k + 1 To n - 1
                If Math.Abs(aug(i, k)) > Math.Abs(aug(pivot, k)) Then pivot = i
            Next
            Assert.IsTrue(Math.Abs(aug(pivot, k)) > 0.000000000001R, "Independent reference requires full rank; no pseudoinverse.")
            For j As Integer = k To n + width - 1
                Dim saved As Double = aug(k, j) : aug(k, j) = aug(pivot, j) : aug(pivot, j) = saved
            Next
            Dim diagonal As Double = aug(k, k)
            For j As Integer = k To n + width - 1 : aug(k, j) /= diagonal : Next
            For i As Integer = 0 To n - 1
                If i = k Then Continue For
                Dim factor As Double = aug(i, k)
                For j As Integer = k To n + width - 1 : aug(i, j) -= factor * aug(k, j) : Next
            Next
        Next
        Dim result(n - 1, width - 1) As Double
        For i As Integer = 0 To n - 1
            For j As Integer = 0 To width - 1 : result(i, j) = aug(i, n + j) : Next
        Next
        Return result
    End Function

    Private Shared Sub Accumulate(target(,) As Double, add(,) As Double)
        For i As Integer = 0 To target.GetLength(0) - 1
            For j As Integer = 0 To target.GetLength(1) - 1 : target(i, j) += add(i, j) : Next
        Next
    End Sub

    Private Shared Function IndependentGaussian(input As Inputs, rho As Double) As GaussianReference
        Dim rInverse(2, 2) As Double
        For i As Integer = 0 To 2
            For j As Integer = 0 To 2
                rInverse(i, j) = (If(i = j, 1.0R, 0.0R) - rho / (1.0R + 2.0R * rho)) / (1.0R - rho)
            Next
        Next
        Dim bread(1, 1) As Double, rhs(1, 0) As Double
        Dim designs As New List(Of Double(,)), outcomes As New List(Of Double(,))
        For g As Integer = 0 To input.Values.GetLength(0) \ 3 - 1
            Dim x(2, 1) As Double, y(2, 0) As Double
            For j As Integer = 0 To 2
                x(j, 0) = 1.0R : x(j, 1) = input.Values(g * 3 + j, 1)
                y(j, 0) = input.Values(g * 3 + j, 0)
            Next
            designs.Add(x) : outcomes.Add(y)
            Accumulate(bread, Product(Product(Transpose(x), rInverse), x))
            Accumulate(rhs, Product(Product(Transpose(x), rInverse), y))
        Next
        Dim breadInverse(,) As Double = SolveFullRank(bread, New Double(,) {{1, 0}, {0, 1}})
        Dim beta(,) As Double = Product(breadInverse, rhs), meat(1, 1) As Double, adjustedMeat(1, 1) As Double
        Dim reference As New GaussianReference With {.Beta = New Double() {beta(0, 0), beta(1, 0)}}
        For g As Integer = 0 To designs.Count - 1
            Dim x(,) As Double = designs(g), fitted(,) As Double = Product(x, beta), residual(2, 0) As Double
            For j As Integer = 0 To 2
                residual(j, 0) = outcomes(g)(j, 0) - fitted(j, 0)
                reference.Scale += residual(j, 0) ^ 2
            Next
            Dim score(,) As Double = Product(Product(Transpose(x), rInverse), residual)
            Accumulate(meat, Product(score, Transpose(score)))
            Dim hat(,) As Double = Product(Product(Product(x, breadInverse), Transpose(x)), rInverse)
            Dim system(2, 2) As Double
            For i As Integer = 0 To 2
                For j As Integer = 0 To 2
                    system(i, j) = If(i = j, 1.0R, 0.0R) - hat(i, j)
                    reference.Asymmetry = Math.Max(reference.Asymmetry, Math.Abs(hat(i, j) - hat(j, i)))
                Next
            Next
            Dim adjusted(,) As Double = SolveFullRank(system, residual)
            Dim adjustedScore(,) As Double = Product(Product(Transpose(x), rInverse), adjusted)
            Accumulate(adjustedMeat, Product(adjustedScore, Transpose(adjustedScore)))
        Next
        reference.Scale /= input.Values.GetLength(0)
        reference.Naive = DirectCast(breadInverse.Clone(), Double(,))
        For i As Integer = 0 To 1
            For j As Integer = 0 To 1 : reference.Naive(i, j) *= reference.Scale : Next
        Next
        reference.Robust = Product(Product(breadInverse, meat), breadInverse)
        reference.Bias = Product(Product(breadInverse, adjustedMeat), breadInverse)
        Return reference
    End Function

    <DataTestMethod>
    <DataRow("Independence")>
    <DataRow("Exchangeable")>
    Public Sub GaussianCovariancesMatchIndependentBlockAlgebra(correlation As String)
        Dim fit As GEE = GaussianModel(correlation:=correlation)
        fit.Fit(False)
        Dim rho As Double = fit.WorkingCorrelationMatrix(0, 1)
        Dim reference As GaussianReference = IndependentGaussian(GaussianInputs(), rho)
        Record("independent block reference " & correlation, fit)
        Assert.IsTrue(Converged(fit))
        Assert.AreEqual(2, fit.ClusterScoreNumericRank)
        Assert.IsTrue(fit.FullRankRobustJointInferenceAvailable)
        If correlation = "Exchangeable" Then Assert.IsTrue(reference.Asymmetry > 0.00001R, "Fixture must exercise a nonsymmetric I-H solve.")
        VectorNear(reference.Beta, fit.results.Coeffs_est, "Independent conditional GLS/OLS beta")
        Near(reference.Scale, Convert.ToDouble(Value(fit, "Scale"), CultureInfo.InvariantCulture), "Independent RSS/n scale")
        MatrixNear(reference.Naive, fit.GetParameterCovarianceMatrix("naive"), "Independent naive covariance")
        MatrixNear(reference.Robust, fit.GetParameterCovarianceMatrix("robust"), "Independent cluster score sandwich")
        MatrixNear(reference.Bias, fit.GetParameterCovarianceMatrix("biasreduced"), "Independent nonsymmetric Mancl-DeRouen covariance")
        For j As Integer = 0 To 1 : Near(Math.Sqrt(reference.Robust(j, j)), fit.results.Coeffs_SEs(j), "Selected robust SE") : Next
    End Sub
End Class
