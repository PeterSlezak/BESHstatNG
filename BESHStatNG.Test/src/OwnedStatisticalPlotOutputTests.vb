Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class OwnedStatisticalPlotOutputTests
    Private Class Owned
        Friend Index As Integer
        Friend Deleted As Boolean
        Friend DeleteAttempts As Integer
    End Class

    Private Shared Function Plans(Optional unavailableMiddle As Boolean = False) As IReadOnlyList(Of StatisticalPlotSpec)
        Return {StatisticalPlotAdapterTests.Prepared(),
                If(unavailableMiddle, StatisticalPlotSpec.Unavailable("missing", "Unavailable", "synthetic interval unavailable"), StatisticalPlotAdapterTests.Prepared()),
                StatisticalPlotAdapterTests.Prepared()}
    End Function

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ApprovedBatchCreatesBeforeWriteBoxAndMovesSameObjectsWithActualExtent(withBox As Boolean)
        Dim events As New List(Of String), items As New List(Of Owned), postAutoFitLeft = 12.0R, checks = 0
        OwnedStatisticalPlotOutput.Execute(Plans(), Function() True,
            Function(spec, index)
                Assert.IsFalse(events.Contains("write"))
                Assert.AreEqual(index, items.Count)
                Dim item As New Owned With {.Index = index} : items.Add(item)
                events.Add("create " & index) : Return item
            End Function,
            Sub()
                Assert.AreEqual(3, items.Count)
                events.Add("write") : postAutoFitLeft = 777.0R
            End Sub,
            If(withBox, DirectCast(Function()
                events.Add("box") : Return 1600.0R
            End Function, Func(Of Double)), Nothing),
            Function() 1000.0R,
            Function(item, top)
                Assert.AreSame(items(item.Index), item)
                Assert.AreEqual(777.0R, postAutoFitLeft, "Caller reads actual output-column Left after AutoFit.")
                Assert.AreEqual(If(withBox, 1624.0R, 1024.0R) + item.Index * 364.0R, top)
                events.Add("move " & item.Index) : Return top + 340.0R
            End Function,
            Sub(item)
                item.Deleted = True : Assert.Fail("Completed charts are not deleted.")
            End Sub,
            Sub() checks += 1,
            Sub(ex) Assert.Fail(ex.ToString()))
        CollectionAssert.AreEqual(If(withBox,
            {"create 0", "create 1", "create 2", "write", "box", "move 0", "move 1", "move 2"},
            {"create 0", "create 1", "create 2", "write", "move 0", "move 1", "move 2"}), events.ToArray())
        Assert.IsTrue(items.All(Function(item) Not item.Deleted))
        Assert.IsTrue(checks >= 15, "Current-destination checkpoints surround creation, writing and movement.")
    End Sub

    <DataTestMethod> <DataRow("unavailable")> <DataRow("create")> <DataRow("move")>
    Public Sub ChartOnlyPartialFailuresKeepTablesBoxAndOtherCompletedCharts(mode As String)
        Dim items As New List(Of Owned), events As New List(Of String), notices = 0, wrote = False, boxComplete = False
        Dim existing As New Owned With {.Index = -1}
        OwnedStatisticalPlotOutput.Execute(Plans(mode = "unavailable"), Function() True,
            Function(spec, index)
                If mode = "unavailable" Then Assert.AreNotEqual(1, index)
                If mode = "create" AndAlso index = 1 Then Throw New InvalidOperationException("synthetic create failure")
                Dim item As New Owned With {.Index = index} : items.Add(item)
                events.Add("create " & index) : Return item
            End Function,
            Sub() wrote = True,
            Function()
                boxComplete = True : Return 600.0R
            End Function,
            Function() 500.0R,
            Function(item, top)
                events.Add("move " & item.Index)
                If mode = "move" AndAlso item.Index = 1 Then Throw New InvalidOperationException("synthetic move failure")
                Return top + 340.0R
            End Function,
            Sub(item)
                Assert.AreNotSame(existing, item) : item.DeleteAttempts += 1 : item.Deleted = True
            End Sub,
            Sub() Assert.IsFalse(existing.Deleted),
            Sub(ex)
                Assert.IsTrue(wrote AndAlso boxComplete)
                Assert.IsInstanceOfType(ex, GetType(AggregateException))
                notices += 1
            End Sub)
        Assert.AreEqual(1, notices)
        Assert.IsFalse(existing.Deleted)
        Assert.AreEqual(2, items.Where(Function(item) Not item.Deleted).Count())
        Assert.IsTrue(events.Contains("move 0") AndAlso events.Contains("move 2"))
        Assert.IsTrue(items.All(Function(item) item.DeleteAttempts <= 1))
    End Sub

    <DataTestMethod>
    <DataRow("write")> <DataRow("box")> <DataRow("retire-create")> <DataRow("retire-write")>
    <DataRow("retire-box")> <DataRow("retire-move")> <DataRow("cancel-create")> <DataRow("cancel-move")>
    Public Sub FaultsRetireOnlyThisProvisionalBatchAndNeverGiveFalseTableSuccess(mode As String)
        Dim items As New List(Of Owned), userChart As New Owned, notices = 0, current = True, wrote = False
        Dim original As Exception = New InvalidOperationException("synthetic " & mode), caught As Exception = Nothing
        Try
            OwnedStatisticalPlotOutput.Execute(Plans(), Function() True,
                Function(spec, index)
                    If mode = "cancel-create" Then Throw New OperationCanceledException()
                    Dim item As New Owned With {.Index = index} : items.Add(item)
                    If mode = "retire-create" Then current = False
                    Return item
                End Function,
                Sub()
                    If mode = "write" Then Throw original
                    wrote = True
                    If mode = "retire-write" Then current = False
                End Sub,
                Function()
                    If mode = "box" Then Throw original
                    If mode = "retire-box" Then current = False
                    Return 600.0R
                End Function,
                Function() 500.0R,
                Function(item, top)
                    If mode = "cancel-move" Then Throw New OperationCanceledException()
                    If mode = "retire-move" Then current = False
                    Return top + 340.0R
                End Function,
                Sub(item)
                    Assert.AreNotSame(userChart, item)
                    item.DeleteAttempts += 1 : item.Deleted = True
                End Sub,
                Sub()
                    If Not current Then Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
                End Sub,
                Sub(ex) notices += 1)
        Catch ex As Exception
            caught = ex
        End Try
        Assert.IsNotNull(caught)
        If mode = "write" OrElse mode = "box" Then Assert.AreSame(original, caught)
        If mode.StartsWith("retire", StringComparison.Ordinal) Then Assert.IsInstanceOfType(caught, GetType(DocumentLifecycleException))
        If mode.StartsWith("cancel", StringComparison.Ordinal) Then Assert.IsInstanceOfType(caught, GetType(OperationCanceledException))
        Assert.IsTrue(items.All(Function(item) item.Deleted AndAlso item.DeleteAttempts = 1))
        Assert.IsFalse(userChart.Deleted)
        Assert.AreEqual(0, notices)
        If mode = "write" Then Assert.IsFalse(wrote)
        If mode = "box" OrElse mode = "retire-move" Then Assert.IsTrue(wrote)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub DeclineAndAllUnavailablePreserveOriginalNoChartOutputBehavior(approve As Boolean)
        Dim creates = 0, writes = 0, boxes = 0, anchors = 0, notices = 0
        OwnedStatisticalPlotOutput.Execute(Of Owned)({StatisticalPlotSpec.Unavailable("invalid", "Unavailable", "synthetic nonfinite interval")}, Function() approve,
            Function(spec, index)
                creates += 1 : Return New Owned
            End Function,
            Sub() writes += 1,
            Function()
                boxes += 1 : Return 100.0R
            End Function,
            Function()
                anchors += 1 : Return 200.0R
            End Function,
            Function(item, top)
                Assert.Fail("No unavailable chart to move") : Return 0.0R
            End Function,
            Sub(item) Assert.Fail("No allocated chart to discard"),
            Sub() Return,
            Sub(ex)
                Assert.AreEqual(1, writes) : Assert.AreEqual(1, boxes) : notices += 1
            End Sub)
        Assert.AreEqual(0, creates) : Assert.AreEqual(0, anchors)
        Assert.AreEqual(If(approve, 1, 0), writes) : Assert.AreEqual(If(approve, 1, 0), boxes)
        Assert.AreEqual(If(approve, 1, 0), notices)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub FinalAnchorFaultIsChartOnlyAfterReportAndBoxSuccess(nonfinite As Boolean)
        Dim items As New List(Of Owned), wrote = False, boxed = False, notices = 0
        OwnedStatisticalPlotOutput.Execute(Plans(), Function() True,
            Function(spec, index)
                Dim item As New Owned With {.Index = index} : items.Add(item) : Return item
            End Function,
            Sub() wrote = True,
            Function()
                boxed = True : Return 200.0R
            End Function,
            Function()
                If nonfinite Then Return Double.NaN
                Throw New InvalidOperationException("final anchor readback failed")
            End Function,
            Function(item, top)
                Assert.Fail("Invalid final anchor cannot reach placement") : Return 0.0R
            End Function,
            Sub(item) item.Deleted = True,
            Sub() Return,
            Sub(ex)
                Assert.IsTrue(wrote AndAlso boxed) : notices += 1
                Assert.IsTrue(items.All(Function(item) item.Deleted))
            End Sub)
        Assert.AreEqual(1, notices)
    End Sub

    <TestMethod>
    Public Sub CleanupFailureDuringWriteFaultDoesNotMaskOriginalAndOtherCleanupContinues()
        Dim items As New List(Of Owned), original As New InvalidOperationException("report failed"), caught As Exception = Nothing
        Dim cleanupNotices = 0, successNotices = 0
        Try
            OwnedStatisticalPlotOutput.Execute(Plans(), Function() True,
                Function(spec, index)
                    Dim item As New Owned With {.Index = index} : items.Add(item) : Return item
                End Function,
                Sub() Throw original, Nothing, Function() 200.0R,
                Function(item, top) top + 340.0R,
                Sub(item)
                    item.DeleteAttempts += 1
                    If item.Index = 0 Then Throw New InvalidOperationException("delete fault")
                    item.Deleted = True
                End Sub,
                Sub() Return,
                Sub(ex) successNotices += 1,
                Sub(ex) cleanupNotices += 1)
        Catch ex As Exception
            caught = ex
        End Try
        Assert.AreSame(original, caught) : Assert.IsTrue(caught.Data.Contains("OwnedStatisticalPlotDiagnostics"))
        Assert.AreEqual(1, cleanupNotices) : Assert.AreEqual(0, successNotices)
        Assert.IsFalse(items(0).Deleted) : Assert.IsTrue(items.Skip(1).All(Function(item) item.Deleted))
        Assert.IsTrue(items.All(Function(item) item.DeleteAttempts = 1))
    End Sub

    <TestMethod>
    Public Sub CleanupFailureAfterMovementFaultIsIncludedInSingleHonestNotice()
        Dim cleanupNotices = 0, successNotices = 0, wrote = False
        OwnedStatisticalPlotOutput.Execute(Of Owned)({StatisticalPlotAdapterTests.Prepared()}, Function() True,
            Function(spec, index) New Owned,
            Sub() wrote = True, Nothing, Function() 200.0R,
            Function(item, top)
                Throw New InvalidOperationException("move fault")
            End Function,
            Sub(item) Throw New InvalidOperationException("delete fault"),
            Sub() Return,
            Sub(ex)
                Assert.IsTrue(wrote)
                Assert.IsTrue(DirectCast(ex, AggregateException).InnerExceptions.Any(Function(item) item.Message.Contains("cleanup is incomplete")))
                successNotices += 1
            End Sub,
            Sub(ex) cleanupNotices += 1)
        Assert.AreEqual(1, successNotices) : Assert.AreEqual(1, cleanupNotices)
    End Sub
End Class
