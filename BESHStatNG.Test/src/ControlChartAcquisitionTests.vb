Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.InteropServices
Imports BESHStatNG.Core.StatisticalProcessControl
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' Exercises the actual operation used by both shipping SPC forms. Native event,
' Find, COM workbook identity and rendering remain owner checks, not these tests.
<TestClass>
Public Class ControlChartAcquisitionTests
    Private Shared Function Matrix(first As Integer, last As Integer, column As Integer) As Object(,)
        Dim result(last - first, 0) As Object
        For row = first To last
            result(row - first, 0) = row * 100 + column
        Next
        Return result
    End Function

    <TestMethod>
    Public Sub RequiredSpcColumnsSetCommonPhysicalExtentAndOptionalLabelsDoNotExtendIt()
        Dim metadata As New List(Of Integer), reads As New List(Of String)
        Dim first = SpcInputPointPolicy.FirstDataRow({False, True})
        Dim operation = ControlChartInputOperation.Plan(first, {1, 3}, {1, 3, 9},
            Function(column)
                metadata.Add(column)
                Assert.AreEqual(0, reads.Count)
                Return If(column = 1, 4, 6)
            End Function,
            Function(column, firstRow, lastRow)
                reads.Add(column & ":" & firstRow & ":" & lastRow)
                Return Matrix(firstRow, lastRow, column)
            End Function, Nothing)
        Assert.AreEqual(2, operation.FirstRow) : Assert.AreEqual(6, operation.LastRow)
        CollectionAssert.AreEqual(New Integer() {1, 3}, metadata)
        CollectionAssert.AreEqual(New Object() {201, 301, 401, 501, 601}, operation.Read(1))
        CollectionAssert.AreEqual(New Object() {203, 303, 403, 503, 603}, operation.Read(3))
        CollectionAssert.AreEqual(New Object() {209, 309, 409, 509, 609}, operation.Read(9))
        CollectionAssert.AreEqual(New String() {"1:2:6", "3:2:6", "9:2:6"}, reads)
        Dim map = SpcInputPointPolicy.FromWorksheetRows(SpcDataLayout.WideSubgroups, operation.FirstRow, operation.LastRow)
        CollectionAssert.AreEqual(New Integer() {2, 3, 4, 5, 6}, map.SourceRowIndices.ToArray())
        Assert.AreEqual(5, map.PointCount)
    End Sub

    <TestMethod>
    Public Sub StackedSubgroupMapAndComputeReuseOnePhysicalReadWithoutCompaction()
        Dim reads As New List(Of Integer)
        Dim operation = ControlChartInputOperation.Plan(2, {1, 2}, {1, 2, 2}, Function(column) 6,
            Function(column, first, last)
                reads.Add(column)
                If column = 2 Then Return New Object(,) {{"B"}, {"B"}, {"A"}, {"A"}, {"B"}}
                Return New Object(,) {{10.0}, {Nothing}, {30.0}, {40.0}, {50.0}}
            End Function, Nothing)
        Dim ids = operation.Read(2).Select(Function(value) CStr(value)).ToArray()
        Dim map = SpcInputPointPolicy.FromWorksheetRows(SpcDataLayout.StackedObservations, 2, 6, ids)
        CollectionAssert.AreEqual(New Integer() {2, 3, 4, 5, 6}, map.SourceRowIndices.ToArray())
        CollectionAssert.AreEqual(New Integer() {0, 0, 1, 1, 0}, map.PointIndexByRow.ToArray())
        Assert.AreEqual(2, map.PointCount)
        Dim measured = operation.Read(1)
        CollectionAssert.AreEqual(New Object() {10.0, Nothing, 30.0, 40.0, 50.0}, measured)
        CollectionAssert.AreEqual(ids, operation.Read(2).Select(Function(value) CStr(value)).ToArray())
        CollectionAssert.AreEqual(New Integer() {2, 1}, reads)
        Dim multivariate = SpcMultivariatePointMapPolicy.FromWorksheetRows(2, 6, True, ids)
        CollectionAssert.AreEqual(New Integer() {2, 3, 4, 5, 6}, multivariate.SourceRowIndices.ToArray())
        CollectionAssert.AreEqual(New Integer() {0, 0, 1, 1, 0}, multivariate.PointIndexByRow.ToArray())
    End Sub

    <TestMethod>
    Public Sub SpcPayloadSnapshotsAreDetachedAndCannotReadUnplannedOptionalRoles()
        Dim raw As Object(,) = {{1.0}, {2.0}}, calls = 0
        Dim operation = ControlChartInputOperation.Plan(2, {1}, {1}, Function(column) 3,
            Function(column, first, last)
                calls += 1
                Return raw
            End Function, Nothing)
        Dim captured = operation.Read(1)
        captured(0) = 99.0 : raw(1, 0) = 88.0
        CollectionAssert.AreEqual(New Object() {1.0, 2.0}, operation.Read(1))
        Assert.ThrowsException(Of ArgumentException)(Sub() operation.Read(7))
        Assert.AreEqual(1, calls)
    End Sub

    <TestMethod>
    Public Sub AllActiveSpcRolesPreflightTogetherBeforeFirstPayload()
        Dim metadata = 0, reads = 0
        Dim operation = ControlChartInputOperation.Plan(2, {1, 2}, {1, 2}, Function(column)
            metadata += 1
            Return 5001
        End Function, Function(column, first, last)
            Assert.AreEqual(2, metadata)
            Assert.AreEqual(5000, last - first + 1)
            reads += 1
            Return Matrix(first, last, column)
        End Function, Nothing)
        Assert.AreEqual(5000, operation.Read(1).Length)
        Assert.AreEqual(5000, operation.Read(2).Length)
        Assert.AreEqual(2, reads)
    End Sub

    <DataTestMethod> <DataRow(5002)> <DataRow(1048576)>
    Public Sub NativeSpcExtentsBeyondThePortableQuotaPlanBeforePayload(last As Integer)
        Dim reads = 0
        Dim planned = ControlChartInputOperation.Plan(2, {1, 2}, {1, 2}, Function(column) last,
            Function(column, first, final)
                reads += 1
                Return Nothing
            End Function, Nothing)
        Assert.AreEqual(2, planned.FirstRow)
        Assert.AreEqual(last, planned.LastRow)
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub MetadataOnlyPreviewRetainsThePhysicalExtentWithoutReadingPayload()
        Dim wide = ControlChartInputOperation.Plan(2, {1}, Array.Empty(Of Integer)(), Function(column) 1048576,
            Function(column, first, last)
                Throw New AssertFailedException("Metadata-only preview must not read worksheet values.")
            End Function, Nothing)
        Assert.AreEqual(2, wide.FirstRow)
        Assert.AreEqual(1048576, wide.LastRow)
        Dim preview = ControlChartInputOperation.Plan(2, {1}, Array.Empty(Of Integer)(), Function(column) 5,
            Function(column, first, last) Nothing, Nothing)
        Assert.AreEqual(5, preview.LastRow)
        Assert.AreEqual(4, SpcInputPointPolicy.FromWorksheetRows(SpcDataLayout.IndividualSequence, preview.FirstRow, preview.LastRow).PointCount)
    End Sub

    <TestMethod>
    Public Sub WideSpcMetadataVisitsEverySelectedColumnBeforePayload()
        Dim metadata As New List(Of Integer)
        Dim reads = 0
        Dim selected = Enumerable.Range(1, 65).ToArray()
        Dim planned = ControlChartInputOperation.Plan(1, selected, {1}, Function(column)
            metadata.Add(column)
            Return 1
        End Function, Function(column, first, last)
            reads += 1
            Return 1.0
        End Function, Nothing)
        CollectionAssert.AreEqual(selected, metadata.ToArray())
        Assert.AreEqual(0, reads)
        CollectionAssert.AreEqual(New Object() {1.0}, planned.Read(1))
        Assert.AreEqual(1, reads)
    End Sub

    <DataTestMethod> <DataRow(-1)> <DataRow(0)> <DataRow(1048577)>
    Public Sub InvalidSpcMetadataFailsBeforePayload(last As Integer)
        Dim reads = 0
        Assert.ThrowsException(Of ArgumentException)(Sub() ControlChartInputOperation.Plan(1, {1}, {1}, Function(column) last,
            Function(column, first, final)
                reads += 1
                Return Nothing
            End Function, Nothing))
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub HeaderOnlySpcDataFailsBeforeSubgroupRead()
        Dim reads = 0
        Assert.ThrowsException(Of ArgumentException)(Sub() ControlChartInputOperation.Plan(2, {1, 2}, {2}, Function(column) 1,
            Function(column, first, last)
                reads += 1
                Return Nothing
            End Function, Nothing))
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub CancellationAndChangedIdentityStopMetadataOrLaterSpcPayloads()
        Dim reads = 0, current = True
        Dim checkpoint As System.Action = Sub()
            If Not current Then Throw New ArgumentException("synthetic selected owner changed")
        End Sub
        Assert.ThrowsException(Of OperationCanceledException)(Sub() ControlChartInputOperation.Plan(1, {1}, {1}, Function(column) 2,
            Function(column, first, last) Nothing, Sub() Throw New OperationCanceledException()))
        Dim operation = ControlChartInputOperation.Plan(1, {1, 2}, {1, 2}, Function(column) 2,
            Function(column, first, last)
                reads += 1
                current = False
                Return Matrix(first, last, column)
            End Function, checkpoint)
        Assert.ThrowsException(Of ArgumentException)(Sub() operation.Read(1))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Read(2))
        Assert.AreEqual(1, reads)
    End Sub

    <TestMethod>
    Public Sub MalformedSpcPayloadClosesOperationAndRequiresFreshPlan()
        Dim reads = 0
        Dim operation = ControlChartInputOperation.Plan(1, {1, 2}, {1, 2}, Function(column) 3,
            Function(column, first, last)
                reads += 1
                Return New Object(,) {{1.0}}
            End Function, Nothing)
        Assert.ThrowsException(Of ArgumentException)(Sub() operation.Read(1))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Read(2))
        Assert.AreEqual(1, reads)
        Dim retry = ControlChartInputOperation.Plan(1, {1}, {1}, Function(column) 1, Function(column, first, last) 7.0, Nothing)
        CollectionAssert.AreEqual(New Object() {7.0}, retry.Read(1))
    End Sub

    <TestMethod>
    Public Sub ReentrantSpcReaderFailsClosedWithoutAnotherNativeRead()
        Dim operation As ControlChartInputOperation = Nothing, reads = 0
        operation = ControlChartInputOperation.Plan(1, {1}, {1}, Function(column) 1, Function(column, first, last)
            reads += 1
            operation.Read(1)
            Return 1.0
        End Function, Nothing)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Read(1))
        Assert.AreEqual(1, reads)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub HistoricalMeanAndCovarianceWholeColumnsMatchActualBoundedNumericMatrix(whole As Boolean)
        Dim metadata = 0, reads As New List(Of String)
        Dim reference = SpreadsheetRangeReference.FromAddress(If(whole, "C1:D1048576", "C1:D2"), "Joe's, ! sheet", "Book.xlsx")
        reference.WorksheetId = "SheetCode"
        Dim actual = Ui22MultivariateControlCharts.AcquireHistoricalValues(reference, Function()
            metadata += 1
            Return 2
        End Function, Function(bounded)
            Assert.AreEqual("Book.xlsx", bounded.WorkbookName)
            Assert.AreEqual("Joe's, ! sheet", bounded.WorksheetName)
            Assert.AreEqual("SheetCode", bounded.WorksheetId)
            reads.Add(bounded.Address)
            Return New Object(,) {{11.0, 12.0}, {21.0, 22.0}}
        End Function, Nothing)
        CollectionAssert.AreEqual(New Double() {11, 12, 21, 22}, actual.Cast(Of Double)().ToArray())
        CollectionAssert.AreEqual(New String() {"C1:D2"}, reads)
        Assert.AreEqual(If(whole, 1, 0), metadata)
        Assert.AreEqual(If(whole, "C1:D1048576", "C1:D2"), reference.Address, "Original selection is never overwritten by the acquired rectangle.")
    End Sub

    <TestMethod>
    Public Sub HistoricalExplicitOffsetAndBlankTailRemainExplicitRatherThanCompacted()
        Dim reads = 0
        Dim reference = SpreadsheetRangeReference.FromAddress("C7:C9", "Selected", "Book.xlsx")
        Dim errorValue = Assert.ThrowsException(Of ArgumentException)(Sub() Ui22MultivariateControlCharts.AcquireHistoricalValues(reference,
            Function() As Integer
                Assert.Fail("Explicit bounded range must not query occupancy.")
                Return 0
            End Function, Function(bounded)
                Assert.AreEqual("C7:C9", bounded.Address)
                reads += 1
                Return New Object(,) {{7.0}, {8.0}, {Nothing}}
            End Function, Nothing))
        StringAssert.Contains(errorValue.Message, "blank")
        Assert.AreEqual(1, reads)
    End Sub

    <DataTestMethod> <DataRow(5001)> <DataRow(1048576)>
    Public Sub HistoricalNativeSelectionUsesItsOccupiedBoundsPastThePortableQuota(last As Integer)
        Dim reads = 0
        Dim stopped As New OperationCanceledException("Synthetic stop before allocation.")
        Dim observed = Assert.ThrowsException(Of OperationCanceledException)(Sub() Ui22MultivariateControlCharts.AcquireHistoricalValues(
            SpreadsheetRangeReference.FromAddress("A1:B1048576", "Selected", "Book.xlsx"), Function() last,
            Function(reference)
                reads += 1
                Assert.AreEqual(1, reference.StartRow)
                Assert.AreEqual(Math.Min(last, InputSizeLimits.NativeWorksheet.MaxChunkCells \ 2), reference.RowCount)
                Assert.AreEqual(2, reference.ColumnCount)
                Assert.AreEqual("Selected", reference.WorksheetName)
                Throw stopped
            End Function, Nothing))
        Assert.AreSame(stopped, observed)
        Assert.AreEqual(1, reads)
    End Sub

    <TestMethod>
    Public Sub HistoricalReaderCannotRewriteItsOwnExpectedGeometry()
        Assert.ThrowsException(Of ArgumentException)(Sub() Ui22MultivariateControlCharts.AcquireHistoricalValues(
            SpreadsheetRangeReference.FromAddress("A1:A2", "Selected", "Book.xlsx"), Function() 2,
            Function(reference)
                reference.Address = "B1:B2"
                reference.StartColumn = 2
                Return New Object(,) {{1.0}, {2.0}}
            End Function, Nothing))
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub MetadataAndInitialCheckpointComFailuresMapToNormalInputWithoutPayload(duringMetadata As Boolean)
        Dim fault As New COMException("synthetic disconnected SPC source", -2147221080), reads = 0
        Dim actual = Assert.ThrowsException(Of ArgumentException)(Sub() ControlChartInputOperation.Plan(1, {1}, {1},
            Function(column)
                If duringMetadata Then Throw fault
                Return 2
            End Function,
            Function(column, first, last)
                reads += 1
                Return Matrix(first, last, column)
            End Function,
            Sub()
                If Not duringMetadata Then Throw fault
            End Sub))
        Assert.AreSame(fault, actual.InnerException)
        StringAssert.Contains(actual.Message, "reload the source columns")
        'The shipping SPC handlers catch ArgumentException and show this normal input message.
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub ValueComFailurePreservesInnerExceptionAndClosesAllSpcRoles()
        Dim fault As New COMException("synthetic SPC Value2 failure", -2147221080), reads = 0
        Dim operation = ControlChartInputOperation.Plan(1, {1, 2}, {1, 2}, Function(column) 2,
            Function(column, first, last) As Object
                reads += 1
                Throw fault
            End Function, Nothing)
        Dim actual = Assert.ThrowsException(Of ArgumentException)(Sub() operation.Read(1))
        Assert.AreSame(fault, actual.InnerException)
        StringAssert.Contains(actual.Message, "reload the source columns")
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Read(2))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Verify())
        Assert.AreEqual(1, reads)
    End Sub

    <TestMethod>
    Public Sub LaterIdentityComFailureClosesOperationBeforeAnyRemainingPayload()
        Dim fault As New COMException("synthetic workbook closed after plan", -2147221080), disconnected = False, reads = 0
        Dim operation = ControlChartInputOperation.Plan(1, {1, 2}, {1, 2}, Function(column) 2,
            Function(column, first, last)
                reads += 1
                Return Matrix(first, last, column)
            End Function, Sub()
                If disconnected Then Throw fault
            End Sub)
        disconnected = True
        Dim actual = Assert.ThrowsException(Of ArgumentException)(Sub() operation.Verify())
        Assert.AreSame(fault, actual.InnerException)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Read(1))
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub CallerColumnCollectionsAreFrozenBeforeFirstPlanningCallback()
        Dim extents As New List(Of Integer) From {1, 2}, payload As New List(Of Integer) From {1, 2}
        Dim metadata As New List(Of Integer), reads As New List(Of Integer), firstCheckpoint = True
        Dim operation = ControlChartInputOperation.Plan(1, extents, payload,
            Function(column)
                metadata.Add(column)
                Assert.IsTrue(column = 1 OrElse column = 2)
                Return 2
            End Function,
            Function(column, first, last)
                reads.Add(column)
                Return Matrix(first, last, column)
            End Function, Sub()
                If firstCheckpoint Then
                    firstCheckpoint = False
                    extents.Clear() : extents.Add(9)
                    payload.Clear() : payload.Add(9)
                End If
            End Sub)
        CollectionAssert.AreEqual(New Integer() {1, 2}, metadata)
        CollectionAssert.AreEqual(New Object() {101, 201}, operation.Read(1))
        CollectionAssert.AreEqual(New Object() {102, 202}, operation.Read(2))
        CollectionAssert.AreEqual(New Integer() {1, 2}, reads)
        Assert.ThrowsException(Of ArgumentException)(Sub() operation.Read(9))
    End Sub

    <DataTestMethod> <DataRow("metadata")> <DataRow("value")> <DataRow("checkpoint")>
    Public Sub HistoricalComFailuresAreNormalInputAndNeverExposePartialNumericMatrix(stage As String)
        Dim fault As New COMException("synthetic historical SPC disconnect", -2147221080), reads = 0
        Dim actual = Assert.ThrowsException(Of ArgumentException)(Sub() Ui22MultivariateControlCharts.AcquireHistoricalValues(
            SpreadsheetRangeReference.FromAddress("A1:A1048576", "Selected", "Book.xlsx"),
            Function()
                If stage = "metadata" Then Throw fault
                Return 2
            End Function,
            Function(reference) As Object
                reads += 1
                If stage = "value" Then Throw fault
                Return New Object(,) {{1.0}, {2.0}}
            End Function, Sub()
                If stage = "checkpoint" Then Throw fault
            End Sub))
        Assert.AreSame(fault, actual.InnerException)
        StringAssert.Contains(actual.Message, "historical SPC input is unavailable")
        'Historical Import handlers show this normal input message before changing their grids.
        Assert.AreEqual(If(stage = "value", 1, 0), reads)
    End Sub

    <TestMethod>
    Public Sub UnrelatedManagedReadExceptionRetainsItsOriginalTypeAndIdentity()
        Dim fault As New ArithmeticException("synthetic unrelated arithmetic fault")
        Dim operation = ControlChartInputOperation.Plan(1, {1}, {1}, Function(column) 1,
            Function(column, first, last) As Object
                Throw fault
            End Function, Nothing)
        Assert.AreSame(fault, Assert.ThrowsException(Of ArithmeticException)(Sub() operation.Read(1)))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Read(1))
    End Sub
End Class
