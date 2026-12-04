Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports System.Threading
Imports System.Threading.Tasks
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class McpCalibrationTests
    Private Const Disable As String = "BESHStatNG.DisableMcpOptimizations"
    Private Const DisableCache As String = "BESHStatNG.DisableMcpCalibrationCache"
    Private previousDisable As Boolean, previousDisableCache As Boolean
    <TestInitialize>
    Public Sub Initialize()
        AppContext.TryGetSwitch(Disable, previousDisable)
        AppContext.TryGetSwitch(DisableCache, previousDisableCache)
        AppContext.SetSwitch(Disable, False) : AppContext.SetSwitch(DisableCache, False)
        McpCalibrationCache.Clear()
    End Sub
    <TestCleanup>
    Public Sub Cleanup()
        AppContext.SetSwitch(Disable, previousDisable) : AppContext.SetSwitch(DisableCache, previousDisableCache)
        McpCalibrationCache.Clear()
    End Sub
    Private Shared Function Groups(Optional offset As Double = 0, Optional scale As Double = 1) As DunnettGroup()
        Return {New DunnettGroup("a", "same", 3, offset, 2 * scale * scale),
                New DunnettGroup("b", "same", 4, offset + scale, 3 * scale * scale),
                New DunnettGroup("c", "", 3, offset + 2 * scale, 2 * scale * scale)}
    End Function
    Private Shared Sub Bits(expected As Double, actual As Double)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected), BitConverter.DoubleToInt64Bits(actual))
    End Sub
    <TestMethod>
    Public Sub NormalWorkspacePreservesEveryRegionAndSpecialValue()
        Dim evaluator As New McpNormalProbability(), random As New Random(761976), bytes(7) As Byte
        Dim values As New Collections.Generic.List(Of Double) From {Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity,
            0.0, BitConverter.Int64BitsToDouble(Long.MinValue), Double.Epsilon, -Double.Epsilon,
            Double.MaxValue, -Double.MaxValue, BitConverter.Int64BitsToDouble(&HFFFFFFFFFFFFFL)}
        For Each boundary In {Math.Sqrt(2.0), 8 * Math.Sqrt(2.0), Math.Sqrt(745.0) * Math.Sqrt(2.0)}
            For adjacent = -4L To 4L
                Dim q = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(boundary) + adjacent)
                values.Add(q) : values.Add(-q)
            Next
        Next
        For i = 0 To 2047
            random.NextBytes(bytes) : values.Add(BitConverter.ToDouble(bytes, 0))
        Next
        For Each q In values
            Bits(Global.BESHStatNG.Core.distributions.PNorm(q), evaluator.Evaluate(q))
        Next
    End Sub
    <TestMethod>
    Public Sub KeysPreserveExactBitsOrderMultiplicityTailAndPolicy()
        Dim key = McpCalibrationCache.Key("D:two:v1", {3, 4}, 2, 6, 0.05)
        Dim others = {McpCalibrationCache.Key("H:one:v1", {3, 4}, 2, 6, 0.05),
            McpCalibrationCache.Key("D:two:v2", {3, 4}, 2, 6, 0.05),
            McpCalibrationCache.Key("D:two:v1", {4, 3}, 2, 6, 0.05),
            McpCalibrationCache.Key("D:two:v1", {3, 3, 4}, 2, 6, 0.05),
            McpCalibrationCache.Key("D:two:v1", {3, 4}, 3, 6, 0.05),
            McpCalibrationCache.Key("D:two:v1", {3, 4}, 2, BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(6.0) + 1), 0.05),
            McpCalibrationCache.Key("D:two:v1", {3, 4}, 2, 6, BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(0.05) + 1))}
        Assert.IsTrue(others.All(Function(other) other <> key))
        CollectionAssert.AllItemsAreUnique(others)
    End Sub
    <TestMethod>
    Public Sub DunnettColdWarmAndReferenceKeepScientificBitsWithChangedData()
        AppContext.SetSwitch(Disable, True)
        Dim reference = Dunnett.Analyze(Groups(10, 2), "b")
        AppContext.SetSwitch(Disable, False)
        Dim cold = Dunnett.Analyze(Groups(), "b"), warm = Dunnett.Analyze(Groups(10, 2), "b")
        Assert.IsTrue(reference.Available AndAlso cold.Available AndAlso warm.Available, warm.Diagnostic)
        Bits(reference.Critical, warm.Critical) : Bits(reference.CriticalLower, warm.CriticalLower) : Bits(reference.CriticalUpper, warm.CriticalUpper)
        Bits(cold.Critical, warm.Critical)
        For i = 0 To warm.Comparisons.Length - 1
            Dim a = reference.Comparisons(i), b = warm.Comparisons(i)
            Bits(a.Difference, b.Difference) : Bits(a.StandardError, b.StandardError) : Bits(a.Statistic, b.Statistic)
            Bits(a.AdjustedProbability.Value, b.AdjustedProbability.Value) : Bits(a.AdjustedProbability.ErrorBound, b.AdjustedProbability.ErrorBound)
            Bits(a.Lower, b.Lower) : Bits(a.Upper, b.Upper)
            Assert.AreEqual(a.Reject, b.Reject) : Assert.AreEqual(a.BoundaryUnresolved, b.BoundaryUnresolved)
            Assert.IsTrue(b.AdjustedProbability.Evaluations < a.AdjustedProbability.Evaluations)
        Next
        Assert.IsTrue(McpCalibrationCache.Statistics()(1) > 0)
    End Sub
    <TestMethod>
    Public Sub HsuDirectionMeanScaleAndPermutationReuseKeepsPartitionIdentities()
        Dim cold = HsuMcb.Analyze(Groups(), BestDirection.HighestMean)
        Dim moved = Groups(10, 2).Reverse().Select(Function(g) New DunnettGroup("new:" & g.Id, "new", g.Count, g.Mean, g.WithinSse)).ToArray()
        Dim warm = HsuMcb.Analyze(moved, BestDirection.LowestMean)
        AppContext.SetSwitch(Disable, True)
        Dim reference = HsuMcb.Analyze(moved, BestDirection.LowestMean)
        Assert.IsTrue(cold.Available AndAlso warm.Available AndAlso reference.Available, warm.Diagnostic)
        Assert.IsTrue(warm.Calibrations.All(Function(c) c.Reused AndAlso c.Work = 0))
        Assert.AreEqual(moved.Length * (moved.Length - 1), warm.Work)
        For i = 0 To moved.Length - 1
            Dim a = reference.Calibrations(i), b = warm.Calibrations(i), x = reference.Comparisons(i), y = warm.Comparisons(i)
            Assert.AreEqual(moved(i).Id, b.GroupId) : Bits(a.Lower, b.Lower) : Bits(a.Upper, b.Upper)
            Bits(a.Probability.Value, b.Probability.Value) : Bits(a.Probability.ErrorBound, b.Probability.ErrorBound)
            Bits(x.Estimate, y.Estimate) : Bits(x.Lower, y.Lower) : Bits(x.Upper, y.Upper) : Bits(x.CandidateMargin, y.CandidateMargin)
            Assert.AreEqual(x.Retained, y.Retained) : Assert.AreEqual(x.Boundary, y.Boundary)
            CollectionAssert.AreEqual(x.BestOtherIds.ToArray(), y.BestOtherIds.ToArray())
            CollectionAssert.AreEqual(x.LowerCandidateIds.ToArray(), y.LowerCandidateIds.ToArray())
            CollectionAssert.AreEqual(x.UpperCandidateIds.ToArray(), y.UpperCandidateIds.ToArray())
            CollectionAssert.AreEqual(x.MarginCompetitorIds.ToArray(), y.MarginCompetitorIds.ToArray())
        Next
    End Sub
    <TestMethod>
    Public Sub WarmDesignsDoNotBypassRestrictiveWorkOrTimeBudgets()
        Assert.IsTrue(Dunnett.Analyze(Groups(), "a").Available)
        Assert.IsTrue(HsuMcb.Analyze(Groups(), BestDirection.HighestMean).Available)
        Dim before = McpCalibrationCache.Statistics()
        Assert.IsFalse(Dunnett.Analyze(Groups(), "a", maximumEvaluations:=1).Available)
        For Each result In {HsuMcb.Analyze(Groups(), BestDirection.HighestMean, maximumWork:=1),
                            HsuMcb.Analyze(Groups(), BestDirection.HighestMean, perSolveWork:=1),
                            HsuMcb.Analyze(Groups(), BestDirection.HighestMean, maximumMilliseconds:=0.000001)}
            Assert.IsFalse(result.Available) : Assert.AreEqual(0, result.Comparisons.Count)
            StringAssert.Contains(result.Diagnostic, "WORK_LIMIT")
        Next
        CollectionAssert.AreEqual(before, McpCalibrationCache.Statistics())
    End Sub
    <TestMethod>
    Public Sub FailedInvalidAndCancelledFamiliesPublishNothing()
        Dim bad = Groups() : bad(1) = New DunnettGroup("b", "", 4, Double.PositiveInfinity, 3)
        Assert.IsFalse(Dunnett.Analyze(bad, "a").Available)
        Assert.IsFalse(HsuMcb.Analyze(bad, BestDirection.HighestMean).Available)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() Dunnett.Analyze(Groups(), "a", cancellation:=New CancellationToken(True)))
        Assert.ThrowsException(Of OperationCanceledException)(Sub() HsuMcb.Analyze(Groups(), BestDirection.HighestMean, cancellation:=New CancellationToken(True)))
        'Failure after successful calibration must still not publish that partial family.
        Dim overflow = Groups() : overflow(0) = New DunnettGroup("a", "", 3, -Double.MaxValue, 2)
        overflow(1) = New DunnettGroup("b", "", 4, Double.MaxValue, 3)
        Assert.IsFalse(Dunnett.Analyze(overflow, "a").Available)
        Assert.IsFalse(HsuMcb.Analyze(overflow, BestDirection.HighestMean).Available)
        Assert.AreEqual(0L, McpCalibrationCache.Statistics()(0))
    End Sub
    <TestMethod>
    Public Sub WarmCallsCheckCancellationBeforeLookup()
        Assert.IsTrue(Dunnett.Analyze(Groups(), "a").Available)
        Assert.IsTrue(HsuMcb.Analyze(Groups(), BestDirection.HighestMean).Available)
        Dim before = McpCalibrationCache.Statistics(), cancelled As New CancellationToken(True)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() Dunnett.Analyze(Groups(), "a", cancellation:=cancelled))
        Assert.ThrowsException(Of OperationCanceledException)(Sub() HsuMcb.Analyze(Groups(), BestDirection.HighestMean, cancellation:=cancelled))
        CollectionAssert.AreEqual(before, McpCalibrationCache.Statistics())
    End Sub
    <TestMethod>
    Public Sub ChangedControlOrderAlphaAndDfUseTheirOwnCertificates()
        Assert.IsTrue(Dunnett.Analyze(Groups(), "b").Available)
        For Each which In {0, 1, 2, 3}
            Dim design = Groups(), control = "a", alpha = 0.05
            If which = 1 Then design = design.Reverse().ToArray()
            If which = 2 Then alpha = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(alpha) + 1)
            If which = 3 Then design(1) = New DunnettGroup("b", "", 5, 1, 4)
            Dim before = McpCalibrationCache.Statistics()(2), candidate = Dunnett.Analyze(design, control, alpha)
            Assert.IsTrue(McpCalibrationCache.Statistics()(2) > before)
            AppContext.SetSwitch(Disable, True)
            Dim reference = Dunnett.Analyze(design, control, alpha)
            AppContext.SetSwitch(Disable, False)
            Assert.IsTrue(candidate.Available AndAlso reference.Available, candidate.Diagnostic)
            Bits(reference.Critical, candidate.Critical) : Bits(reference.CriticalLower, candidate.CriticalLower) : Bits(reference.CriticalUpper, candidate.CriticalUpper)
            For i = 0 To candidate.Comparisons.Length - 1
                Dim a = reference.Comparisons(i), b = candidate.Comparisons(i)
                Assert.AreEqual(a.Group.Id, b.Group.Id) : Bits(a.AdjustedProbability.Value, b.AdjustedProbability.Value)
                Bits(a.Lower, b.Lower) : Bits(a.Upper, b.Upper) : Assert.AreEqual(a.Reject, b.Reject)
            Next
        Next
    End Sub
    <TestMethod>
    Public Sub CacheDisabledAndClearForceOriginalSequentialCalibration()
        Assert.IsTrue(HsuMcb.Analyze(Groups(), BestDirection.HighestMean).Available)
        AppContext.SetSwitch(DisableCache, True)
        Dim disabled = HsuMcb.Analyze(Groups(), BestDirection.HighestMean)
        Assert.IsTrue(disabled.Calibrations.Any(Function(c) Not c.Reused AndAlso c.Work > 0))
        AppContext.SetSwitch(DisableCache, False) : McpCalibrationCache.Clear()
        Dim cold = HsuMcb.Analyze(Groups(), BestDirection.HighestMean)
        Assert.IsTrue(cold.Calibrations.Any(Function(c) Not c.Reused AndAlso c.Work > 0))
        Bits(disabled.Calibrations(0).Upper, cold.Calibrations(0).Upper)
    End Sub
    <TestMethod>
    Public Sub CacheStorageIsBoundedFifoImmutableAndConcurrent()
        Dim value As New McpCalibrationCertificate(1, 2, 1.5)
        McpCalibrationCache.Publish(New String("x"c, 513), value)
        Assert.AreEqual(0L, McpCalibrationCache.Statistics()(0))
        McpCalibrationCache.Publish("first", value)
        For i = 0 To McpCalibrationCache.Capacity - 1
            McpCalibrationCache.Publish("key" & i.ToString(Globalization.CultureInfo.InvariantCulture), value)
        Next
        Dim found As McpCalibrationCertificate = Nothing
        Assert.IsFalse(McpCalibrationCache.TryGet("first", found))
        Assert.AreEqual(CLng(McpCalibrationCache.Capacity), McpCalibrationCache.Statistics()(0))
        Assert.AreEqual(1L, McpCalibrationCache.Statistics()(3))
        Parallel.For(0, 256, New ParallelOptions With {.MaxDegreeOfParallelism = 4},
            Sub(i)
                McpCalibrationCache.Publish("parallel:" & (i Mod 80).ToString(Globalization.CultureInfo.InvariantCulture), value)
                Dim copy As McpCalibrationCertificate = Nothing
                If McpCalibrationCache.TryGet("key63", copy) Then Bits(1.5, copy.Critical)
            End Sub)
        Dim snapshot = McpCalibrationCache.Statistics() : snapshot(0) = -1
        Assert.IsTrue(McpCalibrationCache.Statistics()(0) <= McpCalibrationCache.Capacity)
        McpCalibrationCache.Clear() : CollectionAssert.AreEqual(New Long() {0, 0, 0, 0}, McpCalibrationCache.Statistics())
    End Sub
    <TestMethod>
    Public Sub ConcurrentWarmAnalysesHaveNoCallerIdentityOrArrayLeakage()
        Assert.IsTrue(HsuMcb.Analyze(Groups(), BestDirection.HighestMean).Available)
        Parallel.For(0, 4, New ParallelOptions With {.MaxDegreeOfParallelism = 2},
            Sub(i)
                Dim groups = McpCalibrationTests.Groups(i).Select(Function(g) New DunnettGroup(i.ToString() & g.Id, "caller", g.Count, g.Mean, g.WithinSse)).ToArray()
                Dim result = HsuMcb.Analyze(groups, If(i Mod 2 = 0, BestDirection.HighestMean, BestDirection.LowestMean))
                groups(0) = Nothing
                Assert.IsTrue(result.Available, result.Diagnostic)
                Assert.IsTrue(result.Calibrations.All(Function(c) c.GroupId.StartsWith(i.ToString(), StringComparison.Ordinal) AndAlso c.Reused))
                Assert.IsNotNull(result.Groups(0))
            End Sub)
    End Sub
End Class
