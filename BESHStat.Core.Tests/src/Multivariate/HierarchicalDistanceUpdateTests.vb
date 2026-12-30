Option Explicit On
Option Strict On
Option Infer On

Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Linq
Imports System.Threading
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core.Multivariate

<TestClass>
Public Class HierarchicalDistanceUpdateTests
    <DataTestMethod>
    <DataRow(400)>
    <DataRow(780)>
    Public Sub BrowserCompleteEuclideanFixtureMatchesFullLeafPairReference(rows As Integer)
        Dim data = CapacityFixture(rows)
        Dim model = MakeModel(data, HierarchicalLinkageMethod.Complete)
        Dim startAllocated = GC.GetAllocatedBytesForCurrentThread()
        Dim watch = Stopwatch.StartNew()
        model.Fit()
        watch.Stop()
        Console.WriteLine($"Rows={rows}; fit-ms={watch.Elapsed.TotalMilliseconds:R}; fit-allocations={GC.GetAllocatedBytesForCurrentThread() - startAllocated}")
        AssertReference(data, model.Result, HierarchicalLinkageMethod.Complete)
    End Sub

    <DataTestMethod>
    <DataRow(HierarchicalLinkageMethod.SingleLinkage)>
    <DataRow(HierarchicalLinkageMethod.Complete)>
    <DataRow(HierarchicalLinkageMethod.Average)>
    <DataRow(HierarchicalLinkageMethod.WeightedAverage)>
    Public Sub DistanceUpdatesRespectExactTiesDuplicatesAndNearTies(linkage As HierarchicalLinkageMethod)
        Dim data As Double(,) = {{0, 0}, {2, 0}, {0, 0}, {1, 0}, {1, 1}, {2, 1.00000000000001}, {3, 0}, {2, 2}}
        Dim model = MakeModel(data, linkage)
        model.Fit()
        Assert.AreEqual(1, model.Result.MergeLeftClusterIds(0))
        Assert.AreEqual(3, model.Result.MergeRightClusterIds(0))
        Assert.AreEqual(0.0R, model.Result.MergeHeights(0))
        AssertReference(data, model.Result, linkage)
    End Sub

    <DataTestMethod>
    <DataRow(1.0E-200)>
    <DataRow(1.0E+200)>
    Public Sub CompleteEuclideanPreservesScaleWithoutSquaringOverflowOrUnderflow(scale As Double)
        Dim data As Double(,) = {{0, 0}, {3, 4}, {12, 0}, {14, 4}}
        Dim scaled(3, 1) As Double
        For row = 0 To 3
            For column = 0 To 1
                scaled(row, column) = data(row, column) * scale
            Next
        Next
        Dim model = MakeModel(scaled, HierarchicalLinkageMethod.Complete)
        model.Fit()
        AssertReference(data, model.Result, HierarchicalLinkageMethod.Complete, scale)
    End Sub

    <DataTestMethod>
    <DataRow(HierarchicalDistanceMetric.Cosine, 2)>
    <DataRow(HierarchicalDistanceMetric.Correlation, 2)>
    Public Sub UndefinedDistanceProfileRetainsOriginalRowAndNoFit(metric As HierarchicalDistanceMetric, row As Integer)
        Dim model = MakeModel(New Double(,) {{3, 1}, {0, 0}, {2, 5}}, HierarchicalLinkageMethod.Complete)
        model.settingsInputs(linkage:=HierarchicalLinkageMethod.Complete, distanceMetric:=metric)
        Dim fault = Assert.ThrowsException(Of UndefinedClusteringProfileException)(Sub() model.Fit())
        Assert.AreEqual(metric, fault.Metric)
        Assert.AreEqual(1, fault.TotalAffected)
        CollectionAssert.AreEqual(New Integer() {row}, fault.InputOrdinals.ToArray())
        Assert.IsNull(model.Result)
    End Sub

    <DataTestMethod>
    <DataRow(32)>
    <DataRow(95)>
    Public Sub CancellationDuringPairInitializationOrMergingClearsResultAndRecovers(cancelAfterUnits As Integer)
        Dim data = CapacityFixture(64)
        Dim model = MakeModel(data, HierarchicalLinkageMethod.Complete)
        model.Fit()
        Dim beforeCancel = model.Result
        Using canceled As New CancellationTokenSource()
            Dim observed As New List(Of Integer)
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() model.Fit(canceled.Token, Sub(completedUnits As Integer)
                                                    observed.Add(completedUnits)
                                                    If completedUnits = cancelAfterUnits Then canceled.Cancel()
                                                End Sub))
            Dim expected As Integer() = If(cancelAfterUnits = 32, {32}, {32, 63, 95})
            CollectionAssert.AreEqual(expected, observed.ToArray())
            Assert.IsNull(model.Result)
        End Using
        Dim recovered As New List(Of Integer)
        model.Fit(CancellationToken.None, AddressOf recovered.Add)
        CollectionAssert.AreEqual(New Integer() {32, 63, 95, 126}, recovered.ToArray())
        CollectionAssert.AreEqual(beforeCancel.MergeHeights, model.Result.MergeHeights)
        AssertReference(data, model.Result, HierarchicalLinkageMethod.Complete)
    End Sub

    Private Shared Function CapacityFixture(rows As Integer) As Double(,)
        Dim data(rows - 1, 1) As Double
        For row = 0 To rows - 1
            For column = 0 To 1
                ' Exact zero-based generator from the authenticated predecessor cases.mjs.
                data(row, column) = (row + 11 * column) * (1.0R + (column Mod 3) / 11.0R) +
                    ((row * (17 + 2 * column)) Mod 97) / 13.0R
            Next
        Next
        Return data
    End Function

    Private Shared Function MakeModel(data As Double(,), linkage As HierarchicalLinkageMethod) As HierarchicalClustering
        Dim model As New HierarchicalClustering()
        model.dataInputs(data)
        model.settingsInputs(linkage:=linkage, distanceMetric:=HierarchicalDistanceMetric.Euclidean)
        Return model
    End Function

    ' Form every inter-cluster distance from the original point-pair distances. The reference
    ' keeps explicit leaf memberships and UPGMA/WPGMA weights and never updates a distance cache.
    Private Shared Sub AssertReference(data As Double(,), actual As HierarchicalClusterResult,
                                       linkage As HierarchicalLinkageMethod, Optional scale As Double = 1.0R)
        Dim count = data.GetLength(0)
        Dim pairDistances(count - 1, count - 1) As Double
        Dim clusters As New List(Of ReferenceCluster)
        For left As Integer = 0 To count - 1
            clusters.Add(New ReferenceCluster(left + 1, {left}, {1.0R}))
            For right As Integer = left + 1 To count - 1
                Dim dx = data(left, 0) - data(right, 0)
                Dim dy = data(left, 1) - data(right, 1)
                Dim distance = Math.Sqrt(dx * dx + dy * dy)
                pairDistances(left, right) = distance
                pairDistances(right, left) = distance
            Next
        Next
        Dim twoClusterCut As Integer() = Nothing
        Dim heightCut As Integer() = Nothing
        Dim minimumHeight = 0.0R
        Dim exactHeight = 0.0R
        For stepIndex = 0 To count - 2
            If clusters.Count = 2 Then twoClusterCut = Assignments(count, clusters)
            Dim leftIndex = 0
            Dim rightIndex = 1
            Dim best = Double.PositiveInfinity
            For left As Integer = 0 To clusters.Count - 2
                For right As Integer = left + 1 To clusters.Count - 1
                    Dim distance = InterClusterDistance(clusters(left), clusters(right), pairDistances, linkage)
                    ' Clusters remain ordered by their smallest leaf. Strict comparison preserves this tie order.
                    If distance < best Then
                        best = distance
                        leftIndex = left
                        rightIndex = right
                    End If
                Next
            Next
            If stepIndex = 0 Then
                minimumHeight = best
                exactHeight = actual.MergeHeights(0)
            ElseIf best > minimumHeight AndAlso heightCut Is Nothing Then
                heightCut = Assignments(count, clusters)
            End If
            Dim leftCluster = clusters(leftIndex)
            Dim rightCluster = clusters(rightIndex)
            Dim leaves = leftCluster.Leaves.Concat(rightCluster.Leaves).ToArray()
            Assert.AreEqual(leftCluster.Id, actual.MergeLeftClusterIds(stepIndex), $"Left ID at merge {stepIndex + 1}")
            Assert.AreEqual(rightCluster.Id, actual.MergeRightClusterIds(stepIndex), $"Right ID at merge {stepIndex + 1}")
            Assert.AreEqual(leaves.Length, actual.MergeClusterSizes(stepIndex), $"Size at merge {stepIndex + 1}")
            If scale = 1.0R AndAlso (linkage = HierarchicalLinkageMethod.Complete OrElse linkage = HierarchicalLinkageMethod.SingleLinkage) Then
                Assert.AreEqual(best, actual.MergeHeights(stepIndex), $"Exact merge height at {stepIndex + 1}")
            Else
                Assert.AreEqual(best, actual.MergeHeights(stepIndex) / scale, best * 4.0E-15, $"Merge height at {stepIndex + 1}")
            End If
            Dim weightLeft = If(linkage = HierarchicalLinkageMethod.WeightedAverage, 0.5R, CDbl(leftCluster.Leaves.Length) / leaves.Length)
            Dim weights = leftCluster.Weights.Select(Function(w) w * weightLeft).
                Concat(rightCluster.Weights.Select(Function(w) w * (1.0R - weightLeft))).ToArray()
            clusters(leftIndex) = New ReferenceCluster(count + stepIndex + 1, leaves, weights)
            clusters.RemoveAt(rightIndex)
        Next
        If heightCut Is Nothing Then heightCut = Assignments(count, clusters)
        CollectionAssert.AreEqual(Enumerable.Range(1, count).ToArray(), actual.ActiveRowIndices)
        CollectionAssert.AreEqual(clusters(0).Leaves.Select(Function(leaf) leaf + 1).ToArray(), actual.LeafOrder)
        CollectionAssert.AreEqual(twoClusterCut, actual.GetMembershipByClusterCount(2))
        CollectionAssert.AreEqual(heightCut, actual.GetMembershipByHeight(exactHeight))
    End Sub

    Private Shared Function InterClusterDistance(left As ReferenceCluster, right As ReferenceCluster, distances As Double(,),
                                                 linkage As HierarchicalLinkageMethod) As Double
        Dim best = If(linkage = HierarchicalLinkageMethod.SingleLinkage, Double.PositiveInfinity, 0.0R)
        For i = 0 To left.Leaves.Length - 1
            For j = 0 To right.Leaves.Length - 1
                Dim distance = distances(left.Leaves(i), right.Leaves(j))
                Select Case linkage
                    Case HierarchicalLinkageMethod.SingleLinkage
                        best = Math.Min(best, distance)
                    Case HierarchicalLinkageMethod.Complete
                        best = Math.Max(best, distance)
                    Case Else
                        best += left.Weights(i) * right.Weights(j) * distance
                End Select
            Next
        Next
        Return best
    End Function

    Private Shared Function Assignments(count As Integer, clusters As IEnumerable(Of ReferenceCluster)) As Integer()
        Dim cut(count - 1) As Integer
        Dim label = 0
        For Each cluster In clusters.OrderBy(Function(active) active.Id)
            label += 1
            For Each leaf In cluster.Leaves
                cut(leaf) = label
            Next
        Next
        Return cut
    End Function

    Private NotInheritable Class ReferenceCluster
        Public ReadOnly Id As Integer
        Public ReadOnly Leaves As Integer()
        Public ReadOnly Weights As Double()

        Public Sub New(id As Integer, leaves As Integer(), weights As Double())
            Me.Id = id
            Me.Leaves = leaves
            Me.Weights = weights
        End Sub
    End Class
End Class
