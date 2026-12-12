Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Core.AppInfrastructure

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Then
<TestClass>
Public Class GamesHowellScalabilityTests
#Else
<TestClass, DoNotParallelize>
Public Class GamesHowellScalabilityTests
#End If
    Private Const DisableIntegration As String = "BESHStatNG.DisableGamesHowellOptimizations"
    Private Const DisableDensityCache As String = "BESHStatNG.DisableGamesHowellDensityCache"
    Private Shared ReadOnly Invariant As CultureInfo = CultureInfo.InvariantCulture

    Private Shared Function ScopedCompute(data As Double()(), alpha As Double, switchName As String, value As Boolean) As GamesHowellBounded.Packet
        Dim previous As Boolean
        AppContext.TryGetSwitch(switchName, previous)
        Try
            AppContext.SetSwitch(switchName, value)
            Return GamesHowellBounded.Compute(data, alpha)
        Finally
            AppContext.SetSwitch(switchName, previous)
        End Try
    End Function

    Private Shared Function ScientificBits(packet As GamesHowellBounded.Packet) As Long()
        Dim result As New List(Of Long)()
        For Each pair In packet.Pairs
            result.Add(pair.I) : result.Add(pair.J)
            For Each value In New Double() {pair.Difference, pair.StandardError, pair.Q, pair.DegreesOfFreedom, pair.P, pair.Lower, pair.Upper}
                result.Add(BitConverter.DoubleToInt64Bits(value))
            Next
        Next
        Return result.ToArray()
    End Function

    Private Shared Sub Within(expected As Double, actual As Double, budget As Double, name As String)
        Assert.IsFalse(Double.IsNaN(actual) OrElse Double.IsInfinity(actual), name)
        Assert.IsTrue(Math.Abs(expected - actual) <= budget, name & " exceeds its original field budget.")
    End Sub

    <DataTestMethod,
     DataRow("distinct", 10, 0.05), DataRow("distinct", 10, 0.03),
     DataRow("distinct", 15, 0.05), DataRow("distinct", 15, 0.03),
     DataRow("hetero", 15, 0.05), DataRow("hetero", 15, 0.03),
     DataRow("distinct", 20, 0.05), DataRow("distinct", 20, 0.03),
     DataRow("hetero", 20, 0.05), DataRow("hetero", 20, 0.03),
     DataRow("distinct", 32, 0.05), DataRow("distinct", 32, 0.03),
     DataRow("hetero", 32, 0.05), DataRow("hetero", 32, 0.03)>
    Public Sub UnequalFamiliesMatchIndependentPositiveLawForEveryPair(design As String, count As Integer, alpha As Double)
        Dim data = GamesHowellCaseData.Create(design, count), packet = GamesHowellBounded.Compute(data, alpha)
        Assert.AreEqual(count * (count - 1) \ 2, packet.Pairs.Count)
        Assert.AreEqual(32000000, packet.Evaluations + packet.RemainingWork)
        Assert.IsTrue(packet.Evaluations > 0 AndAlso packet.RemainingWork >= 0)
        Dim path = System.IO.Path.Combine(AppContext.BaseDirectory, "TestData", "GamesHowellReferences", "scalability-pairs.csv")
        Dim selected = design & count.ToString(Invariant), matched As Integer = 0
        For Each line In File.ReadAllLines(path).Skip(1)
            Dim c = line.Split(","c)
            If c(0) <> selected OrElse Double.Parse(c(1), Invariant) <> alpha Then Continue For
            Dim pair = packet.Pairs(matched), i = Integer.Parse(c(2), Invariant), j = Integer.Parse(c(3), Invariant)
            Assert.AreEqual(i, pair.I) : Assert.AreEqual(j, pair.J)
            Dim difference = Double.Parse(c(4), Invariant), se = Double.Parse(c(5), Invariant)
            Dim q = Double.Parse(c(6), Invariant), df = Double.Parse(c(7), Invariant), p = Double.Parse(c(8), Invariant)
            Dim critical = Double.Parse(c(9), Invariant), lower = Double.Parse(c(10), Invariant), upper = Double.Parse(c(11), Invariant)
            Dim pError = Double.Parse(c(12), Invariant), criticalError = Double.Parse(c(13), Invariant) * Math.Abs(critical)
            Assert.IsTrue(p > 0 AndAlso pError < p * 0.000000025R, "Independent reference uncertainty must remain below a quarter budget.")
            Within(difference, pair.Difference, 0.000000000004R * (1 + Math.Abs(difference)), "difference")
            Within(se, pair.StandardError, 0.000000000004R * (1 + Math.Abs(se)), "SE")
            Within(q, pair.Q, 0.000000000004R * (1 + Math.Abs(q)), "q")
            Within(df, pair.DegreesOfFreedom, 0.000000000004R * (1 + Math.Abs(df)), "fractional df")
            Within(p, pair.P, p * 0.0000001R - pError, "direct positive SF including reference uncertainty")
            Dim recovered = (pair.Upper - pair.Lower) / (Math.Sqrt(2.0R) * pair.StandardError)
            Within(critical, recovered, Math.Abs(critical) * 0.000002R - criticalError, "critical")
            Dim endpointBudget = Math.Abs(se / Math.Sqrt(2.0R)) * 0.000002R * Math.Abs(critical) +
                0.000000000004R * (1 + Math.Abs(difference) + Math.Abs(se * critical))
            Dim endpointReferenceError = Math.Abs(se / Math.Sqrt(2.0R)) * criticalError
            Within(lower, pair.Lower, endpointBudget - endpointReferenceError, "lower")
            Within(upper, pair.Upper, endpointBudget - endpointReferenceError, "upper")
            Dim reject = c(14) = "1"
            Assert.AreEqual(reject, pair.P < alpha)
            Assert.AreEqual(reject, pair.Lower > 0 OrElse pair.Upper < 0)
            matched += 1
        Next
        Assert.AreEqual(packet.Pairs.Count, matched)
        Assert.AreEqual(packet.Pairs.Count, packet.Pairs.Select(Function(pair) BitConverter.DoubleToInt64Bits(pair.DegreesOfFreedom)).Distinct().Count(),
                        "These unequal cases must exercise distinct exact-df calibrations, not collapse into one cached critical.")
    End Sub

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Then
    <DoNotParallelize>
    <DataTestMethod, DataRow(0.05), DataRow(0.03)>
    Public Sub OriginalReferenceWorkIsRetainedWhileDefaultEliminatesNumericalWork(alpha As Double)
#Else
    <DataTestMethod, DataRow(0.05), DataRow(0.03)>
    Public Sub OriginalReferenceWorkIsRetainedWhileDefaultEliminatesNumericalWork(alpha As Double)
#End If
        Dim data = GamesHowellCaseData.Visible(), original = ScopedCompute(data, alpha, DisableIntegration, True)
        Dim optimized = GamesHowellBounded.Compute(data, alpha)
        Assert.IsTrue(original.Evaluations > 8000000, "The genuine original-law reference still needs more than the former allowance.")
        Assert.IsTrue(optimized.Evaluations < original.Evaluations, "The default must eliminate checked numerical work, not increase its allowance.")
        Assert.AreEqual(15000000, original.Evaluations + original.RemainingWork)
        Assert.AreEqual(15000000, optimized.Evaluations + optimized.RemainingWork)
        For i = 0 To original.Pairs.Count - 1
            Dim a = original.Pairs(i), b = optimized.Pairs(i)
            For Each field In New String() {"Difference", "StandardError", "Q", "DegreesOfFreedom"}
                Dim info = GetType(GamesHowellBounded.Pair).GetField(field)
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(info.GetValue(a))), BitConverter.DoubleToInt64Bits(CDbl(info.GetValue(b))), field)
            Next
        Next
    End Sub

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Then
    <DoNotParallelize>
    <TestMethod>
    Public Sub DensityCacheOffKeepsScientificBitsAndCannotBypassExplicitBudget()
#Else
    <TestMethod>
    Public Sub DensityCacheOffKeepsScientificBitsAndCannotBypassExplicitBudget()
#End If
        Dim data = GamesHowellCaseData.Create("distinct", 4), normal = GamesHowellBounded.Compute(data, 0.05R)
        Dim uncached = ScopedCompute(data, 0.05R, DisableDensityCache, True)
        CollectionAssert.AreEqual(ScientificBits(normal), ScientificBits(uncached))
        Assert.IsTrue(uncached.Evaluations > normal.Evaluations)
        Dim failure = Assert.ThrowsException(Of GamesHowellUnavailableException)(Sub() GamesHowellBounded.Compute(data, 0.05R, 32))
        Assert.AreEqual(GamesHowellUnavailableReason.FamilyWorkLimit, failure.Reason)
        Assert.IsTrue(failure.WorkUsed <= 32)
    End Sub

    <TestMethod>
    Public Sub RepeatedChangedMeansAndChangedDesignDoNotReuseInference()
        Dim data = GamesHowellCaseData.Create("distinct", 15), first = GamesHowellBounded.Compute(data, 0.05R)
        Dim changed = data.Select(Function(group, g) group.Select(Function(value) value + g / 8.0R).ToArray()).ToArray()
        Dim second = GamesHowellBounded.Compute(changed, 0.05R)
        Dim changedProbability As Boolean = False
        For i = 0 To first.Pairs.Count - 1
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(first.Pairs(i).DegreesOfFreedom), BitConverter.DoubleToInt64Bits(second.Pairs(i).DegreesOfFreedom))
            Within(1.5R * first.Pairs(i).Difference, second.Pairs(i).Difference, 0.000000000001R, "changed means")
            changedProbability = changedProbability OrElse first.Pairs(i).P <> second.Pairs(i).P
        Next
        Assert.IsTrue(changedProbability)
        Dim other = GamesHowellBounded.Compute(GamesHowellCaseData.Create("hetero", 20), 0.03R)
        Assert.AreEqual(190, other.Pairs.Count)
        CollectionAssert.AreEqual(ScientificBits(first), ScientificBits(GamesHowellBounded.Compute(data, 0.05R)))
        changed(0)(0) += 0.125R
        Dim varianceChanged = GamesHowellBounded.Compute(changed, 0.05R)
        Assert.AreNotEqual(BitConverter.DoubleToInt64Bits(second.Pairs(0).DegreesOfFreedom), BitConverter.DoubleToInt64Bits(varianceChanged.Pairs(0).DegreesOfFreedom))
    End Sub

    <TestMethod>
    Public Sub AffineReflectionAndPermutationPreservePairIdentitiesAndInference()
        Dim data = GamesHowellCaseData.Create("hetero", 6), original = GamesHowellBounded.Compute(data, 0.03R)
        Dim transformed = data.Reverse().Select(Function(group) group.Select(Function(value) 64.0R - 8.0R * value).ToArray()).ToArray()
        Dim actual = GamesHowellBounded.Compute(transformed, 0.03R)
        For Each pair In actual.Pairs
            Dim source = original.Pairs.Single(Function(item) item.I = 5 - pair.J AndAlso item.J = 5 - pair.I)
            Within(source.P, pair.P, Math.Abs(source.P) * 0.0000001R, "reflected/permuted P")
            Within(source.DegreesOfFreedom, pair.DegreesOfFreedom, 0.00000000001R, "reflected/permuted df")
            Within(8.0R * source.Difference, pair.Difference, 0.00000000001R, "reflected/permuted difference")
            Within(8.0R * source.Lower, pair.Lower, 0.000001R, "reflected/permuted lower")
            Within(8.0R * source.Upper, pair.Upper, 0.000001R, "reflected/permuted upper")
        Next
    End Sub

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Then
    <DoNotParallelize>
    <TestMethod>
    Public Sub BoundaryDecisionUsesOriginalCalibrationWithoutPublishingPartialPairs()
#Else
    <TestMethod>
    Public Sub BoundaryDecisionUsesOriginalCalibrationWithoutPublishingPartialPairs()
#End If
        Dim data = GamesHowellCaseData.Create("balanced", 6), remaining = 8000000
        Dim critical = GamesHowellBounded.Critical(0.05R, 6, 14.0R, remaining)
        Assert.IsTrue(critical.Available)
        Dim variance = data(0).Select(Function(value) value * value).Sum() / 7.0R
        Dim desired = critical.Value * Math.Sqrt(variance / 8.0R)
        For i = 0 To data(1).Length - 1
            data(1)(i) += desired - 0.25R
        Next
        Dim original = ScopedCompute(data, 0.05R, DisableIntegration, True), actual = GamesHowellBounded.Compute(data, 0.05R)
        Dim a = original.Pairs(0), b = actual.Pairs(0)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(a.P), BitConverter.DoubleToInt64Bits(b.P), "Near-alpha SF must use the original evaluator.")
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(a.Lower), BitConverter.DoubleToInt64Bits(b.Lower))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(a.Upper), BitConverter.DoubleToInt64Bits(b.Upper))
        Assert.AreEqual(15, actual.Pairs.Count)
        Assert.AreEqual(15000000, actual.Evaluations + actual.RemainingWork)
    End Sub

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Then
    <DoNotParallelize>
    <TestMethod>
    Public Sub RequestDensityCacheIsBoundedClearableAndCancellableOnHits()
#Else
    <TestMethod>
    Public Sub RequestDensityCacheIsBoundedClearableAndCancellableOnHits()
#End If
        Dim assembly = GetType(GamesHowellBounded).Assembly
        Dim owner = assembly.GetType("BESHStatNG.Core.distributions.StudentizedRangeIntegration", True)
        Dim workspaceType = owner.GetNestedType("GamesHowellWorkspace", BindingFlags.NonPublic)
        Dim flags = BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Instance Or BindingFlags.Static
        Dim workspace = Activator.CreateInstance(workspaceType, flags, Nothing, New Object() {True}, Invariant)
        Dim scratch = workspaceType.GetField("Scratch", flags).GetValue(workspace), scratchType = scratch.GetType()
        scratchType.GetField("PrecisionFactor", flags).SetValue(scratch, 10000.0R)
        scratchType.GetField("MaximumEvaluations", flags).SetValue(scratch, 32000000)
        scratchType.GetField("StrictWorkLimit", flags).SetValue(scratch, True)
        Dim method = owner.GetMethod("NormalRangeDensity", flags)
        For i = 1 To 16500
            method.Invoke(Nothing, New Object() {0.25R + i / 1024.0R, 4.0R, scratch})
        Next
        Dim cache = DirectCast(scratchType.GetField("NormalRangeDensities", flags).GetValue(scratch), System.Collections.IDictionary)
        Assert.AreEqual(16384, cache.Count, "Admission stops at the documented finite request-local entry bound.")
        Dim work = CInt(scratchType.GetField("Evaluations", flags).GetValue(scratch))
        method.Invoke(Nothing, New Object() {0.25R + 1.0R / 1024.0R, 4.0R, scratch})
        Assert.AreEqual(work, CInt(scratchType.GetField("Evaluations", flags).GetValue(scratch)), "An exact density hit executes no extra quadrature.")
        Try
            CoreServices.Regression.SetCallbacks(Function() True, Nothing)
            Dim cancelled = Assert.ThrowsException(Of TargetInvocationException)(
                Sub() method.Invoke(Nothing, New Object() {0.25R + 1.0R / 1024.0R, 4.0R, scratch}))
            Assert.IsInstanceOfType(cancelled.InnerException, GetType(OperationCanceledException))
        Finally
            CoreServices.Regression.ClearCallbacks()
        End Try
        Assert.AreEqual(16384, cache.Count)
        cache.Clear()
        Assert.AreEqual(0, cache.Count)
        method.Invoke(Nothing, New Object() {0.25R + 1.0R / 1024.0R, 4.0R, scratch})
        Assert.AreEqual(1, cache.Count)
        Dim fresh = Activator.CreateInstance(workspaceType, flags, Nothing, New Object() {True}, Invariant)
        Dim freshScratch = workspaceType.GetField("Scratch", flags).GetValue(fresh)
        Assert.AreEqual(0, DirectCast(scratchType.GetField("NormalRangeDensities", flags).GetValue(freshScratch), System.Collections.IDictionary).Count)
    End Sub

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Then
    <DoNotParallelize>
    <TestMethod>
    Public Sub IndependentConcurrentRequestsHaveNoSharedDensityOrInferenceState()
#Else
    <TestMethod>
    Public Sub IndependentConcurrentRequestsHaveNoSharedDensityOrInferenceState()
#End If
        Dim firstData = GamesHowellCaseData.Create("distinct", 10), secondData = GamesHowellCaseData.Create("hetero", 15)
        Dim first = GamesHowellBounded.Compute(firstData, 0.05R), second = GamesHowellBounded.Compute(secondData, 0.03R)
        Dim a = System.Threading.Tasks.Task.Run(Function() GamesHowellBounded.Compute(firstData, 0.05R))
        Dim b = System.Threading.Tasks.Task.Run(Function() GamesHowellBounded.Compute(secondData, 0.03R))
        System.Threading.Tasks.Task.WaitAll(a, b)
        CollectionAssert.AreEqual(ScientificBits(first), ScientificBits(a.Result))
        CollectionAssert.AreEqual(ScientificBits(second), ScientificBits(b.Result))
    End Sub

    <TestMethod>
    Public Sub SmallRangeAndHighAlphaUseTheOriginalCertifiedRoute()
        Dim owner = GetType(GamesHowellBounded).Assembly.GetType("BESHStatNG.Core.distributions.StudentizedRangeIntegration", True)
        Dim flags = BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Instance Or BindingFlags.Static
        Dim workspaceType = owner.GetNestedType("GamesHowellWorkspace", BindingFlags.NonPublic)
        Dim workspace = Activator.CreateInstance(workspaceType, flags, Nothing, New Object() {True}, Invariant)
        Dim tail = GetType(GamesHowellBounded).GetMethod("Tail", flags)
        For Each upper In New Boolean() {False, True}
            Dim baselineArgs As Object() = {0.00000001R, 6, 5.0R, upper, 8000000, Nothing}
            Dim actualArgs As Object() = {0.00000001R, 6, 5.0R, upper, 8000000, workspace}
            Dim baseline = DirectCast(tail.Invoke(Nothing, baselineArgs), GamesHowellBounded.Probability)
            Dim actual = DirectCast(tail.Invoke(Nothing, actualArgs), GamesHowellBounded.Probability)
            Assert.IsTrue(baseline.Available AndAlso actual.Available)
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(baseline.Value), BitConverter.DoubleToInt64Bits(actual.Value))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(baseline.LogValue), BitConverter.DoubleToInt64Bits(actual.LogValue))
            Assert.AreEqual(baseline.Evaluations, actual.Evaluations)
        Next
        Dim remaining = 8000000, original = GamesHowellBounded.Critical(0.999999R, 6, 8.5R, remaining)
        Dim arguments As Object() = {0.999999R, 6, 8.5R, 8000000, workspace}
        Dim critical = DirectCast(GetType(GamesHowellBounded).GetMethod("CriticalCore", flags).Invoke(Nothing, arguments), GamesHowellBounded.Probability)
        Assert.IsTrue(original.Available AndAlso critical.Available)
        Within(original.Value, critical.Value, 0.000002R * original.Value, "high-alpha original fallback")
    End Sub

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Then
    <DoNotParallelize>
    <TestMethod>
    Public Sub ActiveCancellationDiscardsTheRequestAndAllowsAFreshCompleteFamily()
#Else
    <TestMethod>
    Public Sub ActiveCancellationDiscardsTheRequestAndAllowsAFreshCompleteFamily()
#End If
        Dim data = GamesHowellCaseData.Create("distinct", 32), polls = 0
        Try
            '32 summary checks precede integration;100 checks therefore require
            'active numerical work. No elapsed-time threshold is used by this test.
            CoreServices.Regression.SetCallbacks(Function()
                                                    polls += 1
                                                    Return polls >= 100
                                                End Function, Nothing)
            Assert.ThrowsException(Of OperationCanceledException)(Sub() GamesHowellBounded.Compute(data, 0.05R))
        Finally
            CoreServices.Regression.ClearCallbacks()
        End Try
        Assert.IsTrue(polls >= 100)
        Dim result = GamesHowellBounded.Compute(data, 0.05R)
        Assert.AreEqual(496, result.Pairs.Count)
        Assert.AreEqual(32000000, result.Evaluations + result.RemainingWork)
    End Sub
End Class
