Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG
Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class WholeColumnPlotInputTests
    Private Shared Function Reference(column As Integer, rows As Integer, Optional start As Integer = 1,
                                      Optional width As Integer = 1, Optional book As String = "Selected.xlsx",
                                      Optional sheet As String = "O'Brien, data!") As SpreadsheetRangeReference
        Dim address = SpreadsheetRangeAddress.ColumnLetters(column) & start & ":" &
                      SpreadsheetRangeAddress.ColumnLetters(column + width - 1) & (start + rows - 1)
        Return SpreadsheetRangeReference.FromAddress(address, sheet, book)
    End Function

    Private NotInheritable Class Grid
        Friend ReadOnly Cells As New Dictionary(Of Tuple(Of Integer, Integer), Object)
        Friend ReadOnly Reads As New List(Of String)
        Friend MetadataReads As Integer
        Friend ExpectedMetadataReads As Integer

        Friend Sub Put(row As Integer, column As Integer, value As Object)
            Cells(Tuple.Create(row, column)) = value
        End Sub

        Friend Function Plan(selected As SpreadsheetRangeReference(), groups As Integer()) As WindowsPlotInputPlan
            ExpectedMetadataReads = selected.Count(Function(r) WindowsPlotInputPlan.IsWholeColumn(r))
            Return WindowsPlotInputPlan.Prepare(selected, groups,
                Function(index)
                    MetadataReads += 1
                    Dim reference = selected(index)
                    Dim occupied = Cells.Keys.Where(Function(k) k.Item2 >= reference.StartColumn AndAlso k.Item2 < reference.StartColumn + reference.ColumnCount).Select(Function(k) k.Item1).ToArray()
                    Return If(occupied.Length = 0, 1, occupied.Max())
                End Function,
                Function(index, reference)
                    Assert.AreEqual(ExpectedMetadataReads, MetadataReads, "Every role must be bounded before the first payload.")
                    Assert.IsTrue(CLng(reference.RowCount) * reference.ColumnCount <= 10000)
                    Reads.Add(reference.Address)
                    Dim values(reference.RowCount - 1, reference.ColumnCount - 1) As Object
                    For row = 0 To reference.RowCount - 1
                        For column = 0 To reference.ColumnCount - 1
                            Dim value As Object = Nothing
                            Cells.TryGetValue(Tuple.Create(reference.StartRow + row, reference.StartColumn + column), value)
                            values(row, column) = value
                        Next
                    Next
                    Return values
                End Function)
        End Function
    End Class

    <TestMethod>
    Public Sub DumbbellWholeColumnsKeepIndependentAuxiliaryLengthsAndDateValues()
        Dim captures As New List(Of Double())
        For Each whole In {False, True}
            Dim grid As New Grid
            For row = 1 To 3
                grid.Put(row, 1, "Item" & row)
                grid.Put(row, 2, New DateTime(2026, 1, row))
                grid.Put(row, 3, New DateTime(2026, 2, row))
            Next
            grid.Put(1, 4, "Item2") : grid.Put(2, 4, "Item3")
            grid.Put(1, 5, New DateTime(2026, 1, 20)) : grid.Put(2, 5, New DateTime(2026, 1, 21))
            Dim rows = If(whole, SpreadsheetRangeAddress.ExcelMaxRows, 3)
            Dim auxRows = If(whole, SpreadsheetRangeAddress.ExcelMaxRows, 2)
            Dim plan = grid.Plan({Reference(1, rows), Reference(2, rows), Reference(3, rows), Reference(4, auxRows), Reference(5, auxRows)}, {0, 0, 0, 1, 1})
            Dim categories = plan.ReadVector(0), first = plan.ReadVector(1), second = plan.ReadVector(2)
            Assert.IsInstanceOfType(first(0), GetType(DateTime))
            Dim result = DumbbellPlotCore.ComputeWithAuxiliary(categories, first, second, plan.ReadVector(3), plan.ReadVector(4))
            Assert.AreEqual(3, result.CategoryCount)
            Assert.AreEqual(2, result.UsableAuxiliaryObservationCount)
            Assert.AreEqual(DumbbellAxisValueKind.DateValue, result.AxisValueKind)
            Assert.AreEqual(New DateTime(2026, 1, 1).ToOADate(), result.Categories(0).FirstValue)
            Assert.AreEqual(New DateTime(2026, 2, 3).ToOADate(), result.Categories(2).SecondValue)
            CollectionAssert.AreEqual(New String() {"A1:A3", "B1:B3", "C1:C3", "D1:D2", "E1:E2"}, grid.Reads.ToArray())
            captures.Add(result.Categories.Select(Function(c) c.Difference).ToArray())
        Next
        CollectionAssert.AreEqual(captures(0), captures(1))
    End Sub

    <TestMethod>
    Public Sub LadderWholeColumnsRetainMissingMiddlePhysicalPairAndLabels()
        Dim captures As New List(Of String())
        For Each whole In {False, True}
            Dim grid As New Grid
            For row = 1 To 4
                grid.Put(row, 1, CDbl(row * 10)) : grid.Put(row, 2, CDbl(row * 10 + 3))
                grid.Put(row, 3, "physical row " & row) : grid.Put(row, 4, If(row Mod 2 = 0, "B", "A"))
            Next
            grid.Put(2, 1, Nothing) : grid.Put(3, 2, Nothing)
            Dim count = If(whole, SpreadsheetRangeAddress.ExcelMaxRows, 4)
            Dim plan = grid.Plan(Enumerable.Range(1, 4).Select(Function(c) Reference(c, count)).ToArray(), {0, 0, 0, 0})
            Dim result = LadderPlotCore.Compute(plan.ReadVector(0), plan.ReadVector(1), plan.ReadVector(2), plan.ReadVector(3), New LadderPlotOptions With {.OmitIncompleteRows = True})
            CollectionAssert.AreEqual(New Integer() {0, 3}, result.Observations.Select(Function(o) o.SourceIndex).ToArray())
            CollectionAssert.AreEqual(New Double() {10, 40}, result.Observations.Select(Function(o) o.FirstValue).ToArray())
            CollectionAssert.AreEqual(New Double() {13, 43}, result.Observations.Select(Function(o) o.SecondValue).ToArray())
            captures.Add(result.Observations.Select(Function(o) o.RecordLabel).ToArray())
            CollectionAssert.AreEqual(New String() {"physical row 1", "physical row 4"}, captures.Last())
        Next
        CollectionAssert.AreEqual(captures(0), captures(1))
    End Sub

    <TestMethod>
    Public Sub BulletWholeColumnMatrixUsesLastSelectedBoundaryColumnAndOptionalRoles()
        Dim scales As New List(Of Double())
        For Each whole In {False, True}
            Dim grid As New Grid
            For row = 1 To 2
                grid.Put(row, 1, "Metric" & row) : grid.Put(row, 2, CDbl(row * 10)) : grid.Put(row, 3, 30.0R)
                grid.Put(row, 4, 20.0R) : grid.Put(row, 5, 40.0R) : grid.Put(row, 6, 50.0R)
                grid.Put(row, 7, "Units") : grid.Put(row, 8, False) : grid.Put(row, 9, 60.0R) : grid.Put(row, 10, 10.0R)
            Next
            Dim count = If(whole, SpreadsheetRangeAddress.ExcelMaxRows, 2)
            Dim selected = New SpreadsheetRangeReference() {Reference(1, count), Reference(2, count), Reference(3, count), Reference(4, count, width:=3), Reference(7, count), Reference(8, count), Reference(9, count), Reference(10, count)}
            Dim plan = grid.Plan(selected, Enumerable.Repeat(0, selected.Length).ToArray())
            Dim labels = plan.ReadVector(0), actual = plan.ReadVector(1), target = plan.ReadVector(2), bands = plan.ReadMatrix(3)
            Dim subtitles = plan.ReadVector(4), directions = plan.ReadVector(5), maximums = plan.ReadVector(6), intervals = plan.ReadVector(7)
            Dim result = BulletChartCore.Compute(labels, actual, target, bands, subtitles, maximums, intervals, directions)
            Assert.AreEqual(2, result.ItemCount)
            Assert.AreEqual(10.0R / 60.0R, result.Items(0).ActualNormalized)
            'The existing Bullet consumer extends the final qualitative band to the
            'explicit scale maximum; the final input boundary is not its rendered end.
            Assert.AreEqual(20.0R, result.Items(1).Bands(0).UpperBound)
            Assert.AreEqual(40.0R, result.Items(1).Bands(1).UpperBound)
            Assert.AreEqual(60.0R, result.Items(1).Bands(2).UpperBound)
            Assert.AreEqual(BulletChartDirection.LowerIsBetter, result.Items(1).Direction)
            Assert.AreEqual("Units", result.Items(0).Subtitle)
            scales.Add(result.Items.Select(Function(i) i.ScaleMaximum).ToArray())
            CollectionAssert.AreEqual(New Double() {60, 60}, scales.Last())
        Next
        CollectionAssert.AreEqual(scales(0), scales(1))
    End Sub

    <TestMethod>
    Public Sub SankeyWholeColumnStagedMatrixAndWeightsKeepCommonPhysicalRows()
        Dim captures As New List(Of Double())
        For Each whole In {False, True}
            Dim grid As New Grid
            grid.Put(1, 1, "A") : grid.Put(1, 2, "B") : grid.Put(1, 3, "C") : grid.Put(1, 4, 2.0R)
            grid.Put(2, 1, "A") : grid.Put(2, 2, Nothing) : grid.Put(2, 3, "C") : grid.Put(2, 4, 3.0R)
            Dim count = If(whole, SpreadsheetRangeAddress.ExcelMaxRows, 2)
            Dim plan = grid.Plan({Reference(1, count, width:=3), Reference(4, count)}, {0, 0})
            Dim matrix = plan.ReadMatrix(0), weights = plan.ReadVector(1).Select(Function(v) CDbl(v)).ToArray()
            Dim result = SankeyPlotCore.ComputeStaged(matrix, weights, {"Before", "Middle", "After"}, New SankeyPlotOptions With {.ConnectAcrossMissingStages = True})
            Assert.AreEqual(2, result.UsableObservationCount)
            Assert.AreEqual(3, result.LinkCount)
            captures.Add(result.Links.Select(Function(l) l.Value).OrderBy(Function(v) v).ToArray())
            CollectionAssert.AreEqual(New Double() {2, 2, 3}, captures.Last())
        Next
        CollectionAssert.AreEqual(captures(0), captures(1))
    End Sub

    <TestMethod>
    Public Sub MixedWholeAndOffsetBoundedRolesUseCommonPhysicalIntersection()
        Dim grid As New Grid
        grid.Put(10, 1, 1010.0R) : grid.Put(8, 2, 208.0R)
        Dim plan = grid.Plan({Reference(1, SpreadsheetRangeAddress.ExcelMaxRows), Reference(2, 4, start:=5)}, {0, 0})
        Assert.AreEqual("A5:A8", plan.ReferenceAt(0).Address)
        Assert.AreEqual("B5:B8", plan.ReferenceAt(1).Address)
        Assert.IsNull(plan.ReadVector(0)(3))
        Assert.AreEqual(208.0R, CDbl(plan.ReadVector(1)(3)))
    End Sub

    <TestMethod>
    Public Sub ExplicitBoundedTrailingBlanksStaySelectedAndDoNotRequestOccupancy()
        Dim grid As New Grid
        grid.Put(4, 2, 12.0R)
        Dim plan = grid.Plan({Reference(2, 7, start:=4)}, {0})
        CollectionAssert.AreEqual(New Object() {12.0R, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing}, plan.ReadVector(0))
        Assert.AreEqual(0, grid.MetadataReads)
        Assert.AreEqual("B4:B10", plan.ReferenceAt(0).Address)
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)>
    Public Sub EveryPlotFamilyRejectsCombinedOverflowBeforeAnyPayload(family As Integer)
        Dim reads = 0, metadata = 0
        Dim count = If(family = 2, 8, If(family = 0, 5, If(family = 1, 4, 2)))
        Dim selected = Enumerable.Range(1, count).Select(Function(c) Reference(c, SpreadsheetRangeAddress.ExcelMaxRows)).ToArray()
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub()
            WindowsPlotInputPlan.Prepare(selected, Enumerable.Repeat(0, count).ToArray(), Function(i)
                metadata += 1
                Return 6000
            End Function, Function(i, r)
                reads += 1
                Throw New AssertFailedException("Preflight failure must prevent payload acquisition.")
                Return Nothing
            End Function)
        End Sub)
        Assert.AreEqual(count, metadata)
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub ExactCombinedLimitPassesAndOneExtraCellFailsBeforeAnyRead()
        Dim reads = 0
        Dim reader As Func(Of Integer, SpreadsheetRangeReference, Object) = Function(i, r)
            reads += 1
            Return Array.CreateInstance(GetType(Object), r.RowCount, r.ColumnCount)
        End Function
        Dim plan = WindowsPlotInputPlan.Prepare({Reference(1, 5000), Reference(2, 5000)}, {0, 0}, Function(i) 1, reader)
        Assert.AreEqual(5000, plan.ReadVector(0).Length)
        Assert.AreEqual(5000, plan.ReadVector(1).Length)
        Assert.AreEqual(2, reads)
        reads = 0
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() WindowsPlotInputPlan.Prepare({Reference(1, 5000), Reference(2, 5001)}, {0, 1}, Function(i) 1, reader))
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub LastExcelRowAndExplicitOffsetToBottomRejectBeforePayload()
        Dim grid As New Grid
        grid.Put(SpreadsheetRangeAddress.ExcelMaxRows, 1, "occupied bottom formula sentinel")
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() grid.Plan({Reference(1, SpreadsheetRangeAddress.ExcelMaxRows)}, {0}))
        Assert.AreEqual(1, grid.MetadataReads) : Assert.AreEqual(0, grid.Reads.Count)
        Dim offsetGrid As New Grid
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() offsetGrid.Plan({Reference(1, SpreadsheetRangeAddress.ExcelMaxRows - 1, start:=2)}, {0}))
        Assert.AreEqual(0, offsetGrid.MetadataReads) : Assert.AreEqual(0, offsetGrid.Reads.Count)
    End Sub

    <TestMethod>
    Public Sub SelectedRectangleOccupancyIncludesLastColumnAndIgnoresUnrelatedColumns()
        Dim grid As New Grid
        grid.Put(2, 1, "A") : grid.Put(7, 3, "last selected column")
        grid.Put(900000, 10, "unrelated far down")
        Dim plan = grid.Plan({Reference(1, SpreadsheetRangeAddress.ExcelMaxRows, width:=3)}, {0})
        Assert.AreEqual("A1:C7", plan.ReferenceAt(0).Address)
        Dim values = plan.ReadMatrix(0)
        Assert.AreEqual("last selected column", values(6, 2))
        Assert.AreEqual(1, grid.MetadataReads)
    End Sub

    <TestMethod>
    Public Sub MismatchedSelectedOwnersFailBeforeValuesAndNeverUseActiveContext()
        Dim reads = 0
        Assert.ThrowsException(Of ArgumentException)(Sub() WindowsPlotInputPlan.Prepare({Reference(1, 2), Reference(2, 2, book:="Wrong.xlsx")}, {0, 0}, Function(i) 2, Function(i, r)
            reads += 1 : Return Nothing
        End Function))
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub CancellationAndReaderFaultCloseTheOperationBeforeLaterRoles()
        Dim calls = 0, cancelled = False
        Dim plan = WindowsPlotInputPlan.Prepare({Reference(1, 2), Reference(2, 2)}, {0, 0}, Function(i) 2, Function(i, r)
            calls += 1 : Return New Object(,) {{1.0R}, {2.0R}}
        End Function, Sub()
            If cancelled Then Throw New OperationCanceledException()
        End Sub)
        plan.ReadVector(0) : cancelled = True
        Assert.ThrowsException(Of OperationCanceledException)(Sub() plan.ReadVector(1))
        cancelled = False
        Assert.ThrowsException(Of InvalidOperationException)(Sub() plan.ReadVector(1))
        Assert.AreEqual(1, calls)
        Dim failed = WindowsPlotInputPlan.Prepare({Reference(1, 2), Reference(2, 2)}, {0, 0}, Function(i) 2, Function(i, r)
            calls += 1 : Throw New ArgumentException("synthetic read fault") : Return Nothing
        End Function)
        Assert.ThrowsException(Of ArgumentException)(Sub() failed.ReadVector(0))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() failed.ReadVector(1))
        Assert.AreEqual(2, calls)
    End Sub

    <TestMethod>
    Public Sub RepeatedRoleReadCannotEvadeTheOperationBudget()
        Dim calls = 0
        Dim plan = WindowsPlotInputPlan.Prepare({Reference(1, 1), Reference(2, 1)}, {0, 0}, Function(i) 1, Function(i, r)
            calls += 1 : Return 12.0R
        End Function)
        Assert.AreEqual(12.0R, CDbl(plan.ReadVector(0)(0)))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() plan.ReadMatrix(0))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() plan.ReadVector(1))
        Assert.AreEqual(1, calls)
    End Sub

    <TestMethod>
    Public Sub MetadataCallbacksCannotMutateOriginalGroupAssignments()
        Dim groups As Integer() = {0, 0}, selected = {Reference(1, SpreadsheetRangeAddress.ExcelMaxRows), Reference(2, 2, start:=5)}
        Dim plan = WindowsPlotInputPlan.Prepare(selected, groups, Function(i)
            groups(1) = 1
            Return 10
        End Function, Function(i, r) Array.CreateInstance(GetType(Object), r.RowCount, r.ColumnCount))
        Assert.AreEqual("A5:A6", plan.ReferenceAt(0).Address)
        Assert.AreEqual("B5:B6", plan.ReferenceAt(1).Address)
    End Sub

    <TestMethod>
    Public Sub PayloadShapeChangeFailsAndPreventsSubsequentReads()
        Dim reads = 0
        Dim plan = WindowsPlotInputPlan.Prepare({Reference(1, 2), Reference(2, 2)}, {0, 0}, Function(i) 2, Function(i, r)
            reads += 1 : Return New Object(,) {{1.0R}}
        End Function)
        Assert.ThrowsException(Of ArgumentException)(Sub() plan.ReadMatrix(0))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() plan.ReadMatrix(1))
        Assert.AreEqual(1, reads)
    End Sub

    <TestMethod>
    Public Sub RawValueTypesAndExistingFormHeaderRemovalRemainUnchanged()
        Dim dateValue As New DateTime(2026, 3, 5)
        Dim errorValue As New Runtime.InteropServices.ErrorWrapper(2042)
        Dim values As Object(,) = {{"Before", "After"}, {dateValue, 12.5D}, {Nothing, "1,25"}, {True, errorValue}}
        Dim plan = WindowsPlotInputPlan.Prepare({Reference(1, 4, width:=2)}, {0}, Function(i) 4, Function(i, r) values)
        Dim actual = plan.ReadMatrix(0)
        Assert.AreEqual(dateValue, DirectCast(actual(1, 0), DateTime))
        Assert.IsInstanceOfType(actual(1, 1), GetType(Decimal))
        Assert.IsNull(actual(2, 0))
        Assert.AreEqual("1,25", CStr(actual(2, 1)))
        Assert.AreEqual(True, CBool(actual(3, 0)))
        Assert.AreSame(errorValue, actual(3, 1))
        Dim args As Object() = {New Object() {"Category", "A", "B"}, New Object() {"Before", 10.0R, 20.0R}, New Object() {"After", 13.0R, 24.0R}}
        Dim method = GetType(Ui01DumbbellPlot).GetMethod("RemoveEndpointHeaderIfPresent", Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Static)
        Assert.IsNotNull(method)
        method.Invoke(Nothing, args)
        CollectionAssert.AreEqual(New Object() {"A", "B"}, DirectCast(args(0), Object()))
        CollectionAssert.AreEqual(New Object() {10.0R, 20.0R}, DirectCast(args(1), Object()))
        CollectionAssert.AreEqual(New Object() {13.0R, 24.0R}, DirectCast(args(2), Object()))
    End Sub

    <TestMethod>
    Public Sub EmptyAndHeaderOnlyRectanglesStaySmallAndReachExistingNoDataValidation()
        Dim grid As New Grid
        Dim plan = grid.Plan({Reference(1, SpreadsheetRangeAddress.ExcelMaxRows), Reference(2, SpreadsheetRangeAddress.ExcelMaxRows)}, {0, 0})
        Dim first = plan.ReadVector(0), second = plan.ReadVector(1)
        Assert.AreEqual(1, first.Length) : Assert.IsNull(first(0))
        Assert.AreEqual(1, second.Length) : Assert.IsNull(second(0))
        Assert.ThrowsException(Of ArgumentException)(Sub() LadderPlotCore.Compute(first, second))
        CollectionAssert.AreEqual(New String() {"A1:A1", "B1:B1"}, grid.Reads.ToArray())
    End Sub

    <TestMethod>
    Public Sub VeryWideSelectionFailsBeforeOccupancyQueriesAndValueReads()
        Dim metadata = 0, payload = 0
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() WindowsPlotInputPlan.Prepare({Reference(1, SpreadsheetRangeAddress.ExcelMaxRows, width:=10001)}, {0}, Function(i)
            metadata += 1 : Return 1
        End Function, Function(i, r)
            payload += 1 : Return Nothing
        End Function))
        Assert.AreEqual(0, metadata) : Assert.AreEqual(0, payload)
    End Sub

    <TestMethod>
    Public Sub CancellationDuringMetadataPreventsAnyPayload()
        Dim cancelled = False, payload = 0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() WindowsPlotInputPlan.Prepare({Reference(1, SpreadsheetRangeAddress.ExcelMaxRows)}, {0}, Function(i)
            cancelled = True : Return 3
        End Function, Function(i, r)
            payload += 1 : Return Nothing
        End Function, Sub()
            If cancelled Then Throw New OperationCanceledException()
        End Sub))
        Assert.AreEqual(0, payload)
    End Sub

    <TestMethod>
    Public Sub MixedLadderHeaderCellsUseEffectiveBoundsAndArePreflightedWithAllValues()
        Dim reads As New List(Of String)
        Dim plan = WindowsPlotInputPlan.Prepare({Reference(1, SpreadsheetRangeAddress.ExcelMaxRows), Reference(2, 3, start:=5)}, {0, 0}, Function(i) 10,
            Function(i, r)
                reads.Add(r.Address)
                Return Array.CreateInstance(GetType(Object), r.RowCount, r.ColumnCount)
            End Function, adjacentHeaders:={0, 1})
        Assert.AreEqual("A5:A7", plan.ReferenceAt(0).Address)
        Assert.AreEqual("A4:A4", plan.ReferenceAt(plan.HeaderIndexFor(0)).Address)
        Assert.AreEqual("B4:B4", plan.ReferenceAt(plan.HeaderIndexFor(1)).Address)
        plan.ReadVector(0) : plan.ReadVector(1)
        plan.ReadVector(plan.HeaderIndexFor(0)) : plan.ReadVector(plan.HeaderIndexFor(1))
        CollectionAssert.AreEqual(New String() {"A5:A7", "B5:B7", "A4:A4", "B4:B4"}, reads.ToArray())
        reads.Clear()
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() WindowsPlotInputPlan.Prepare({Reference(1, 4999, start:=2), Reference(2, 5000, start:=2)}, {0, 1}, Function(i) 1,
            Function(i, r)
                reads.Add(r.Address) : Return Nothing
            End Function, adjacentHeaders:={0, 1}))
        Assert.AreEqual(0, reads.Count)
    End Sub

    <TestMethod>
    Public Sub SankeyStagedWeightsRetainTheirSeparatelySelectedOwner()
        Dim owners As New List(Of String)
        Dim plan = WindowsPlotInputPlan.Prepare({Reference(1, SpreadsheetRangeAddress.ExcelMaxRows, width:=2), Reference(1, 2, book:="Weights.xlsx", sheet:="Selected weights")}, {0, 0}, Function(i) 2,
            Function(i, r)
                owners.Add(r.WorkbookName & "/" & r.WorksheetName)
                Return If(i = 0, DirectCast(New Object(,) {{"A", "B"}, {"A", "B"}}, Object), New Object(,) {{2.0R}, {3.0R}})
            End Function, allowCrossOwnerGroups:={0})
        Dim stages = plan.ReadMatrix(0), weights = plan.ReadVector(1).Select(Function(v) CDbl(v)).ToArray()
        Dim result = SankeyPlotCore.ComputeStaged(stages, weights)
        Assert.AreEqual(5.0R, result.Links(0).Value)
        CollectionAssert.AreEqual(New String() {"Selected.xlsx/O'Brien, data!", "Weights.xlsx/Selected weights"}, owners.ToArray())
    End Sub

    <TestMethod>
    Public Sub FirstCheckpointCannotRedefineAnySelectedReferenceBeforePlanning()
        Dim selected = New SpreadsheetRangeReference() {Reference(1, SpreadsheetRangeAddress.ExcelMaxRows), Reference(2, SpreadsheetRangeAddress.ExcelMaxRows)}
        Dim changed = False, reads = 0
        Dim plan = WindowsPlotInputPlan.Prepare(selected, {0, 0}, Function(i) 3,
            Function(i, reference)
                reads += 1
                Assert.AreEqual(i + 1, reference.StartColumn)
                Assert.AreEqual("Selected.xlsx", reference.WorkbookName)
                Assert.AreEqual(3, reference.RowCount)
                Return New Object(,) {{10.0R}, {20.0R}, {30.0R}}
            End Function,
            Sub()
                If Not changed Then
                    changed = True
                    selected(0).Address = "J1:J1" : selected(0).StartColumn = 10 : selected(0).RowCount = 1
                    selected(1).Address = "K1:K1" : selected(1).StartColumn = 11 : selected(1).RowCount = 1
                    selected(1).WorkbookName = "Wrong.xlsx"
                End If
            End Sub)
        Assert.AreEqual("A1:A3", plan.ReferenceAt(0).Address)
        Assert.AreEqual("B1:B3", plan.ReferenceAt(1).Address)
        CollectionAssert.AreEqual(New Object() {10.0R, 20.0R, 30.0R}, plan.ReadVector(0))
        CollectionAssert.AreEqual(New Object() {10.0R, 20.0R, 30.0R}, plan.ReadVector(1))
        Assert.AreEqual(2, reads)
    End Sub

    <TestMethod>
    Public Sub EffectiveMergeValidationUsesBoundedRolesAndHeadersBeforeAnyPayload()
        Dim validated As New List(Of String), reads = 0
        Dim plan = WindowsPlotInputPlan.Prepare({Reference(1, SpreadsheetRangeAddress.ExcelMaxRows), Reference(2, 3, start:=5)}, {0, 0}, Function(i) 10,
            Function(i, r)
                Assert.AreEqual(4, validated.Count)
                reads += 1
                Return Array.CreateInstance(GetType(Object), r.RowCount, r.ColumnCount)
            End Function, adjacentHeaders:={0, 1},
            validateEffective:=Sub(i, r)
                                   Assert.IsTrue(r.RowCount <= 3, "Formatting-only far-down cells outside acquired bounds must not affect merge validation.")
                                   validated.Add(r.Address)
                                   ExcelDnaDataImporter.ValidatePhysicalMergeState(False)
                               End Sub)
        CollectionAssert.AreEqual(New String() {"A5:A7", "B5:B7", "A4:A4", "B4:B4"}, validated.ToArray())
        plan.ReadVector(0)
        Assert.AreEqual(1, reads)
        reads = 0
        Assert.ThrowsException(Of ArgumentException)(Sub() WindowsPlotInputPlan.Prepare({Reference(1, SpreadsheetRangeAddress.ExcelMaxRows), Reference(2, SpreadsheetRangeAddress.ExcelMaxRows)}, {0, 0}, Function(i) 3,
            Function(i, r)
                reads += 1 : Return Nothing
            End Function,
            validateEffective:=Sub(i, r) ExcelDnaDataImporter.ValidatePhysicalMergeState(i = 1)))
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub ActualWorksheetHeightRecognizesLegacyWholeColumnsWithoutChangingOriginalCoordinates()
        Dim actual = New SpreadsheetRangeReference() {Reference(1, 65536), Reference(2, 65536)}
        Dim planning = actual.Select(Function(r) WindowsInputRanges.PlanningReference(r, 65536)).ToArray()
        Dim metadata = 0, reads = 0
        Dim plan = WindowsPlotInputPlan.Prepare(planning, {0, 0}, Function(i)
            metadata += 1 : Return If(i = 0, 4, 7)
        End Function, Function(i, r)
            reads += 1
            Assert.AreEqual(7, r.RowCount)
            Return Array.CreateInstance(GetType(Object), r.RowCount, r.ColumnCount)
        End Function)
        Assert.AreEqual("A1:A7", plan.ReferenceAt(0).Address)
        Assert.AreEqual("B1:B7", plan.ReferenceAt(1).Address)
        plan.ReadVector(0) : plan.ReadVector(1)
        Assert.AreEqual(2, metadata) : Assert.AreEqual(2, reads)
        Assert.AreEqual("A1:A65536", actual(0).Address)
        Assert.AreEqual(65536, actual(0).RowCount)
        metadata = 0 : reads = 0
        Dim modernExplicit = WindowsInputRanges.PlanningReference(actual(0), SpreadsheetRangeAddress.ExcelMaxRows)
        Dim offsetRole = Reference(2, 3, start:=5)
        Assert.IsTrue(WindowsPlotInputPlan.CanShareRows(planning(0), offsetRole))
        Assert.IsFalse(WindowsPlotInputPlan.CanShareRows(modernExplicit, offsetRole))
        Dim mixed = WindowsPlotInputPlan.Prepare({planning(0), offsetRole}, {0, 0}, Function(i) 7,
            Function(i, r) Array.CreateInstance(GetType(Object), r.RowCount, r.ColumnCount))
        Assert.AreEqual("A5:A7", mixed.ReferenceAt(0).Address)
        Assert.AreEqual("B5:B7", mixed.ReferenceAt(1).Address)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() WindowsPlotInputPlan.Prepare({modernExplicit}, {0}, Function(i)
            metadata += 1 : Return 7
        End Function, Function(i, r)
            reads += 1 : Return Nothing
        End Function))
        Assert.AreEqual(0, metadata) : Assert.AreEqual(0, reads)
        Dim offset = WindowsInputRanges.PlanningReference(Reference(1, 65535, start:=2), 65536)
        Assert.AreEqual("A2:A65536", offset.Address)
        Assert.AreEqual(65535, offset.RowCount)
    End Sub

    Private Shared Function SelectedPlotAddress(local As String) As String
        Return "'[Selected.xlsx]O''Brien, Trial!One'!" & local
    End Function

    Private Shared Function ActualPlotNumbers(formType As Type, data As DataObj, column As Integer) As Double()
        Dim convert = formType.GetMethod("ToDoubleOrNaN", Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Static)
        Assert.IsNotNull(convert)
        Return Enumerable.Range(0, data.nRows).Select(Function(row) CDbl(convert.Invoke(Nothing, New Object() {data.FinalData(row, column)}))).ToArray()
    End Function

    Private Shared Function PolarGrid() As WholeColumnTableFormTests.Grid
        Dim grid As New WholeColumnTableFormTests.Grid
        grid.Matrix(New Object(,) {{"Radius", "Angle", "Group"}, {2.0R, 0.0R, "B"}, {Nothing, 90.0R, "B"},
            {5.0R, 180.0R, "A"}, {Nothing, 45.0R, "A"}, {Nothing, 270.0R, "A"}})
        Return grid
    End Function

    Private Shared Function HullGrid() As WholeColumnTableFormTests.Grid
        Dim grid As New WholeColumnTableFormTests.Grid
        grid.Matrix(New Object(,) {{"X", "Y", "Group"}, {0.0R, 0.0R, "B"}, {Nothing, 9.0R, "B"},
            {2.0R, 0.0R, "A"}, {2.0R, 2.0R, "B"}, {0.0R, 2.0R, "A"}, {9.0R, Nothing, "A"}})
        Return grid
    End Function

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualPolarFormWholeAndBoundedRolesReachSameMissingPointGeometry(grouped As Boolean)
        Dim captures As New List(Of Double())
        For Each whole In {False, True}
            Dim grid = PolarGrid()
            Using form As New Ui01PolarPlot(HelpTopic.Polarplot)
                form.RefEdit_Radius.txtAddress.Text = SelectedPlotAddress(If(whole, "$A:$A", "A1:A6"))
                form.RefEdit_Angle.txtAddress.Text = SelectedPlotAddress(If(whole, "$B:$B", "B1:B6"))
                form.RefEdit_GroupID.txtAddress.Text = If(grouped, SelectedPlotAddress(If(whole, "C:C", "C1:C6")), "")
                form.InputOperationFactory = Function(address, checkpoint) grid.Create({address}, {True}, checkpoint)
                Dim message = "", book As Microsoft.Office.Interop.Excel.Workbook = Nothing, operation As WindowsImportOperation = Nothing
                Dim data = form.GetData(message, book, operation)
                Assert.AreEqual("", message)
                CollectionAssert.AreEqual(If(grouped, New Integer() {1, 2, 3, 4, 5, 6}, New Integer() {2, 3, 4, 5, 6}), data.RowIds)
                'Existing grouped bounded inputs retain the text group-header row as a missing plot point.
                Dim first = ActualPlotNumbers(GetType(Ui01PolarPlot), data, If(grouped, 1, 0))
                Dim second = ActualPlotNumbers(GetType(Ui01PolarPlot), data, If(grouped, 2, 1))
                CollectionAssert.AreEqual(If(grouped, New Double() {Double.NaN, 2, Double.NaN, 5, Double.NaN, Double.NaN}, New Double() {2, Double.NaN, 5, Double.NaN, Double.NaN}), first)
                CollectionAssert.AreEqual(If(grouped, New Double() {Double.NaN, 0, 90, 180, 45, 270}, New Double() {0, 90, 180, 45, 270}), second)
                Dim options As New PolarPlotOptions With {.RadialMinimum = 0, .RadialMaximum = 10,
                    .ZeroAngle = PolarZeroAngle.East, .Rotation = PolarRotation.Counterclockwise}
                Dim result = If(grouped, PolarPlotCore.CreateGrouped(first, second, ArrayUtilities.GetColumn(data.FinalData, 0), options).Compute(),
                                        New PolarPlotCore(first, second, options).Compute())
                Assert.AreEqual(2, result.ValidPointCount) : Assert.AreEqual(If(grouped, 4, 3), result.MissingPointCount)
                Assert.AreEqual(2.0R, result.Points(If(grouped, 1, 0)).X)
                Assert.AreEqual(0.0R, result.Points(If(grouped, 1, 0)).Y)
                Assert.AreEqual(-5.0R, result.Points(If(grouped, 3, 2)).X, 0.0000000001R)
                Assert.AreEqual(0.0R, result.Points(If(grouped, 3, 2)).Y, 0.0000000001R)
                If grouped Then
                    CollectionAssert.AreEqual(New String() {"B", "A"}, result.GroupSeries.Select(Function(group) group.Name).ToArray())
                    CollectionAssert.AreEqual(New Integer() {1}, result.GroupSeries(0).SourceIndices)
                    CollectionAssert.AreEqual(New Integer() {3}, result.GroupSeries(1).SourceIndices)
                End If
                captures.Add(result.Points.Where(Function(point) point.IsPlottable).SelectMany(Function(point) New Double() {point.X, point.Y}).ToArray())
                operation.Verify()
            End Using
        Next
        CollectionAssert.AreEqual(captures(0), captures(1))
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualConvexHullFormWholeAndBoundedRolesKeepOriginalPointsAndHull(grouped As Boolean)
        Dim captures As New List(Of Double())
        For Each whole In {False, True}
            Dim grid = HullGrid()
            Using form As New Ui01ConvexHullPlot(HelpTopic.ConvexHull)
                form.RefEdit_X.txtAddress.Text = SelectedPlotAddress(If(whole, "A:A", "A1:A7"))
                form.RefEdit_Y.txtAddress.Text = SelectedPlotAddress(If(whole, "B:B", "B1:B7"))
                form.RefEdit_GroupID.txtAddress.Text = If(grouped, SelectedPlotAddress(If(whole, "C:C", "C1:C7")), "")
                form.InputOperationFactory = Function(address, checkpoint) grid.Create({address}, {True}, checkpoint)
                Dim message = "", book As Microsoft.Office.Interop.Excel.Workbook = Nothing, operation As WindowsImportOperation = Nothing
                Dim data = form.GetData(message, book, operation)
                Assert.AreEqual("", message)
                CollectionAssert.AreEqual(If(grouped, New Integer() {1, 2, 3, 4, 5, 6, 7}, New Integer() {2, 3, 4, 5, 6, 7}), data.RowIds)
                Dim first = ActualPlotNumbers(GetType(Ui01ConvexHullPlot), data, If(grouped, 1, 0))
                Dim second = ActualPlotNumbers(GetType(Ui01ConvexHullPlot), data, If(grouped, 2, 1))
                CollectionAssert.AreEqual(If(grouped, New Double() {Double.NaN, 0, Double.NaN, 2, 2, 0, 9}, New Double() {0, Double.NaN, 2, 2, 0, 9}), first)
                CollectionAssert.AreEqual(If(grouped, New Double() {Double.NaN, 0, 9, 0, 2, 2, Double.NaN}, New Double() {0, 9, 0, 2, 2, Double.NaN}), second)
                Dim options As New ConvexHullPlotOptions With {.PaddingPercentX = 5}
                Dim result = If(grouped, ConvexHullPlotCore.ComputeGrouped(first, second, ArrayUtilities.GetColumn(data.FinalData, 0), options),
                                        ConvexHullPlotCore.Compute(first, second, options))
                Assert.AreEqual(4, result.ValidObservationCount) : Assert.AreEqual(If(grouped, 3, 2), result.OmittedObservationCount)
                If grouped Then
                    CollectionAssert.AreEqual(New String() {"B", "A"}, result.Groups.Select(Function(group) group.Name).ToArray())
                    CollectionAssert.AreEqual(New Integer() {1, 4}, result.Groups(0).Points.Select(Function(point) point.SourceIndex).ToArray())
                    CollectionAssert.AreEqual(New Integer() {3, 5}, result.Groups(1).Points.Select(Function(point) point.SourceIndex).ToArray())
                Else
                    Assert.AreEqual(4.3999999999999986R, result.Groups(0).Area)
                    CollectionAssert.AreEqual(New Double() {-0.1R, 0, 0.1R, 1.9R, 2, 2.1R, 2.1R, 2, 1.9R, 0.1R, 0, -0.1R, -0.1R}, result.Groups(0).ClosedHullX)
                End If
                captures.Add(result.Groups.SelectMany(Function(group) group.ClosedHullX).ToArray())
                operation.Verify()
            End Using
        Next
        CollectionAssert.AreEqual(captures(0), captures(1))
    End Sub

    <DataTestMethod><DataRow("polar")><DataRow("hull")>
    Public Sub ActualSeparateAxisFormsKeepMixedOffsetRowsAndDetectLateRoleChanges(kind As String)
        Dim grid = If(kind = "polar", PolarGrid(), HullGrid())
        Dim operation As WindowsImportOperation = Nothing, book As Microsoft.Office.Interop.Excel.Workbook = Nothing, message = ""
        If kind = "polar" Then
            Using form As New Ui01PolarPlot(HelpTopic.Polarplot)
                form.RefEdit_Radius.txtAddress.Text = SelectedPlotAddress("A:A")
                form.RefEdit_Angle.txtAddress.Text = SelectedPlotAddress("B3:B6")
                form.InputOperationFactory = Function(address, checkpoint) grid.Create({address}, {True}, checkpoint)
                Dim data = form.GetData(message, book, operation)
                Assert.AreEqual("", message)
                'Whole A bounds to row4; preserve the existing physical intersection with explicit B3:B6.
                CollectionAssert.AreEqual(New Integer() {3, 4}, data.RowIds)
                CollectionAssert.AreEqual(New Double() {Double.NaN, 5}, ActualPlotNumbers(GetType(Ui01PolarPlot), data, 0))
                Dim writes = 0
                form.RefEdit_GroupID.txtAddress.Text = SelectedPlotAddress("C3:C6")
                Assert.ThrowsException(Of ArgumentException)(Sub()
                    operation.Verify() : writes += 1
                End Sub)
                Assert.AreEqual(0, writes)
            End Using
        Else
            Using form As New Ui01ConvexHullPlot(HelpTopic.ConvexHull)
                form.RefEdit_X.txtAddress.Text = SelectedPlotAddress("A:A")
                form.RefEdit_Y.txtAddress.Text = SelectedPlotAddress("B3:B7")
                form.InputOperationFactory = Function(address, checkpoint) grid.Create({address}, {True}, checkpoint)
                Dim data = form.GetData(message, book, operation)
                Assert.AreEqual("", message)
                CollectionAssert.AreEqual(New Integer() {3, 4, 5, 6, 7}, data.RowIds)
                CollectionAssert.AreEqual(New Double() {Double.NaN, 2, 2, 0, 9}, ActualPlotNumbers(GetType(Ui01ConvexHullPlot), data, 0))
                Dim writes = 0
                form.RefEdit_X.txtAddress.Text = SelectedPlotAddress("D3:D7")
                Assert.ThrowsException(Of ArgumentException)(Sub()
                    operation.Verify() : writes += 1
                End Sub)
                Assert.AreEqual(0, writes)
            End Using
        End If
    End Sub
End Class
