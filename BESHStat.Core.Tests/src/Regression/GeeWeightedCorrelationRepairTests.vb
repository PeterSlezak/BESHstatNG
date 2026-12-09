Option Explicit On
Option Strict On

Imports System
Imports System.Diagnostics
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GeeWeightedCorrelationRepairTests
    Public Property TestContext As TestContext
    Private Const Eps As Double = 0.00000000000000022204460492503131R
    Private Shared Function Parse(text As String) As Double()
        Return text.Split(","c).Select(Function(value) Double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
    End Function
    Private Shared Function Matrix(values() As Double, q As Integer) As Double(,)
        Dim result(q - 1, q - 1) As Double
        For i As Integer = 0 To q - 1
            For j As Integer = 0 To q - 1 : result(i, j) = values(i * q + j) : Next
        Next
        Return result
    End Function
    Private Sub Near(field As String, expected As Double, actual As Double, Optional extrema As Boolean = False)
        Dim budget As Double = If(extrema, 0.000000000001R, 0.0000000001R + 0.000000001R * Math.Abs(expected))
        TestContext.WriteLine("REPAIR_FIELD|{0}|expected={1:R}|actual={2:R}|error={3:R}|budget={4:R}", field, expected, actual, Math.Abs(expected - actual), budget)
        Assert.IsTrue(Not Double.IsNaN(actual) AndAlso Not Double.IsInfinity(actual) AndAlso Math.Abs(expected - actual) <= budget, field)
    End Sub

    <DataTestMethod, DataRow(0), DataRow(1), DataRow(2), DataRow(3), DataRow(4), DataRow(5)>
    Public Sub IndependentRawAndEffectiveIdentityShrinkMaps(row As Integer)
        Dim path As String = IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "GeeWeightedReferences", "correlation-repair-fields.tsv")
        Dim fields() As String = File.ReadLines(path).Skip(row).First().Split(Convert.ToChar(9))
        Dim q As Integer = Integer.Parse(fields(1), CultureInfo.InvariantCulture), raw(,) As Double = Matrix(Parse(fields(2)), q), expected(,) As Double = Matrix(Parse(fields(3)), q)
        Dim extrema() As Double = Parse(fields(4)), tau() As Double = Parse(fields(5))
        TestContext.WriteLine("REFERENCE_ID|" & fields(0))
        Dim result As WeightedWorkingCorrelationRepair = GEEcovStructUtils.RepairWeightedWorkingCorrelation(raw)
        TestContext.WriteLine(String.Format(CultureInfo.InvariantCulture, "REPAIR_STATE|id={0}|rawMinimumEigenvalue={1:R}|rawMaximumEigenvalue={2:R}|effectiveMinimumEigenvalue={3:R}|effectiveMaximumEigenvalue={4:R}|analyticTau={5:R}|appliedTau={6:R}|conditionNumber={7:R}|conditionLimit={8:R}|roundingAdjusted={9}|conditionUpperBound={10:R}|svdResidualBound={11:R}|uOrthogonalityBound={12:R}|vOrthogonalityBound={13:R}|singularLowerBound={14:R}|singularUpperBound={15:R}|normalizedGuardUpper={16:R}|conditionNumberMeaning=svdPointEstimate", fields(0), result.RawMinimumEigenvalue, result.RawMaximumEigenvalue, result.EffectiveMinimumEigenvalue, result.EffectiveMaximumEigenvalue, result.AnalyticTau, result.AppliedTau, result.ConditionNumber, result.ConditionLimit, result.RoundingAdjusted, result.ConditionUpperBound, result.SvdResidualBound, result.UOrthogonalityBound, result.VOrthogonalityBound, result.SingularLowerBound, result.SingularUpperBound, result.NormalizedGuardUpper))
        Near("analytic_tau", tau(0), result.AnalyticTau) : Near("applied_tau", tau(1), result.AppliedTau)
        Near("raw_min_eigenvalue", extrema(0), result.RawMinimumEigenvalue, True)
        Near("raw_max_eigenvalue", extrema(1), result.RawMaximumEigenvalue, True)
        Assert.IsTrue(result.AppliedTau >= result.AnalyticTau AndAlso result.AppliedTau <= 1.0)
        Assert.IsTrue(result.EffectiveMinimumEigenvalue > 0.0 AndAlso result.ConditionNumber <= result.ConditionLimit)
        Assert.IsTrue(result.ConditionUpperBound >= result.ConditionNumber AndAlso result.ConditionUpperBound <= result.ConditionLimit)
        Assert.IsTrue(result.NormalizedGuardUpper <= Math.Sqrt(Eps))
        Assert.IsTrue(result.SvdResidualBound >= 0.0 AndAlso result.UOrthogonalityBound >= 0.0 AndAlso result.UOrthogonalityBound < 1.0 AndAlso result.VOrthogonalityBound >= 0.0 AndAlso result.VOrthogonalityBound < 1.0)
        Assert.IsTrue(result.SingularLowerBound > 0.0 AndAlso result.SingularUpperBound >= result.SingularLowerBound)
        Assert.AreEqual(Math.Sqrt(Eps) / (q * Eps), result.ConditionLimit)
        Dim effective(,) As Double = result.EffectiveMatrix, detachedRaw(,) As Double = result.RawMatrix
        For i As Integer = 0 To q - 1
            For j As Integer = 0 To q - 1
                Near("effective[" & i & "," & j & "]", expected(i, j), effective(i, j))
                Assert.AreEqual(raw(i, j), detachedRaw(i, j))
                Assert.AreEqual(effective(i, j), effective(j, i))
                Assert.AreEqual(If(i = j, 1.0, (1.0 - result.AppliedTau) * raw(i, j)), effective(i, j))
            Next
        Next
        If tau(0) = 0.0 AndAlso tau(1) = 0.0 Then CollectionAssert.AreEqual(raw, effective)
        Dim blocks As Integer = 0
        For mask As Integer = 1 To (1 << q) - 1
            Dim maskValue As Integer = mask
            Dim indices() As Integer = Enumerable.Range(0, q).Where(Function(index) (maskValue And (1 << index)) <> 0).ToArray()
            Dim block(indices.Length - 1, indices.Length - 1) As Double
            For i As Integer = 0 To indices.Length - 1
                For j As Integer = 0 To indices.Length - 1 : block(i, j) = result.EffectiveEntry(indices(i), indices(j)) : Next
            Next
            Dim fault As Integer = 0
            Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(block, fault, False) : Assert.AreEqual(0, fault)
            Dim singular() As Double = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.DecomposeSvd(block).SingularValues.Select(Function(value) Math.Abs(value)).ToArray()
            Assert.IsTrue(indices.Length * Eps * singular.Max() / singular.Min() <= Math.Sqrt(Eps))
            blocks += 1
        Next
        Assert.AreEqual(15, blocks)
        TestContext.WriteLine("ACTUAL_PRINCIPAL_BLOCKS|" & blocks.ToString(CultureInfo.InvariantCulture))
        raw(0, 0) = 99.0 : effective(0, 0) = 88.0 : detachedRaw(0, 0) = 77.0
        Assert.AreEqual(1.0, result.RawMatrix(0, 0)) : Assert.AreEqual(1.0, result.EffectiveEntry(0, 0))
    End Sub

    <DataTestMethod, DataRow("null"), DataRow("empty"), DataRow("nonsquare"), DataRow("diagonal"), DataRow("asymmetric"), DataRow("nonfinite"), DataRow("overflow")>
    Public Sub InvalidRawMatricesAreRejectedWithoutNormalization(kind As String)
        Dim raw(,) As Double = New Double(,) {{1.0, 0.2}, {0.2, 1.0}}
        Select Case kind
            Case "null" : Assert.ThrowsException(Of ArgumentNullException)(Sub() GEEcovStructUtils.RepairWeightedWorkingCorrelation(Nothing)) : Return
            Case "empty" : raw = DirectCast(Array.CreateInstance(GetType(Double), 0, 0), Double(,))
            Case "nonsquare" : raw = New Double(1, 2) {}
            Case "diagonal" : raw(0, 0) = 0.9999999999999999R
            Case "asymmetric" : raw(0, 1) += 0.000000000000001R
            Case "nonfinite" : raw(0, 1) = Double.NaN : raw(1, 0) = Double.NaN
            Case "overflow"
                raw(0, 1) = Double.MaxValue : raw(1, 0) = Double.MaxValue
                Assert.ThrowsException(Of InvalidOperationException)(Sub() GEEcovStructUtils.RepairWeightedWorkingCorrelation(raw)) : Return
        End Select
        Assert.ThrowsException(Of ArgumentException)(Sub() GEEcovStructUtils.RepairWeightedWorkingCorrelation(raw))
    End Sub

    <TestMethod>
    Public Sub WorkingBudgetRejectsBeforeFactorizationAndDoesNotMeanInfeasible()
        Dim raw(128, 128) As Double
        Dim ex = Assert.ThrowsException(Of InvalidOperationException)(Sub() GEEcovStructUtils.RepairWeightedWorkingCorrelation(raw))
        StringAssert.Contains(ex.Message, "128 global visit positions") : StringAssert.Contains(ex.Message, "mathematical infeasibility is not asserted")
    End Sub

    <TestMethod>
    Public Sub CancellationAndRetryUseOnlyLocalRepairState()
        Dim raw As Double(,) = {{1, 0.2}, {0.2, 1}}, calls As Integer = 0
        Dim oldCancel As Func(Of Boolean) = CoreServices.Regression.CancellationRequested
        Try
            CoreServices.Regression.CancellationRequested = Function()
                calls += 1
                Return calls >= 2
            End Function
            Assert.ThrowsException(Of OperationCanceledException)(Sub() GEEcovStructUtils.RepairWeightedWorkingCorrelation(raw))
        Finally
            CoreServices.Regression.CancellationRequested = oldCancel
        End Try
        Assert.IsTrue(calls >= 2)
        Dim result As WeightedWorkingCorrelationRepair = GEEcovStructUtils.RepairWeightedWorkingCorrelation(raw)
        Assert.AreEqual(0.0, result.AppliedTau) : Assert.AreEqual(0.2, result.EffectiveEntry(0, 1))
    End Sub

    <TestMethod>
    Public Sub DeclaredLargestWorkingMatrixHasMeasuredBoundedExecution()
        Dim raw(127, 127) As Double
        For i As Integer = 0 To 127 : raw(i, i) = 1.0 : Next
        Dim before As Long = GC.GetTotalMemory(False), watch As Stopwatch = Stopwatch.StartNew()
        Dim result As WeightedWorkingCorrelationRepair = GEEcovStructUtils.RepairWeightedWorkingCorrelation(raw)
        watch.Stop()
        Assert.AreEqual(0.0, result.AppliedTau) : Assert.AreEqual(1.0, result.ConditionNumber)
        Using currentProcess As Process = Process.GetCurrentProcess()
            currentProcess.Refresh()
            TestContext.WriteLine(String.Format(CultureInfo.InvariantCulture, "MANAGED_PROFILE|q=128|milliseconds={0:R}|managedBytesDelta={1}|processWorkingSet64={2}|processPeakWorkingSet64={3}|workingSetScope=processSampleNotPerFitAllocation|timing_assertion=False|native_observation=False", watch.Elapsed.TotalMilliseconds, GC.GetTotalMemory(False) - before, currentProcess.WorkingSet64, currentProcess.PeakWorkingSet64))
        End Using
    End Sub
End Class
