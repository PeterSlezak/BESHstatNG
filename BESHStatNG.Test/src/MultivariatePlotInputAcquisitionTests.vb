Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG
Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MultivariatePlotInputAcquisitionTests
    <TestMethod>
    Public Sub AuxiliaryNativeReadFaultKeepsOriginalComErrorAndStopsBeforeLaterRows()
        Dim nativeFault As New System.Runtime.InteropServices.COMException("managed native-read sentinel", -2146827284)
        Dim readRows As New List(Of Integer), checkpoints As Integer
        Dim failure = Assert.ThrowsException(Of ArgumentException)(
            Function() Ui11PCA.ReadAuxiliaryLabels({2, 5}, 3, True, True, Sub() checkpoints += 1,
                Function(row, column)
                    Assert.AreEqual(3, column)
                    readRows.Add(row)
                    Throw nativeFault
                End Function))
        Assert.AreSame(nativeFault, failure.InnerException)
        Assert.AreEqual(-2146827284, failure.InnerException.HResult)
        StringAssert.Contains(failure.Message, "refresh")
        CollectionAssert.AreEqual({2}, readRows)
        Assert.AreEqual(2, checkpoints)
    End Sub

    Private Shared Function PhysicalFixture(original As String, addresses As String(), matrix As Object(,)) As CoreDataTable
        Return ExcelDnaDataImporter.ImportPhysicalSelection(original, addresses,
            Function(requested)
                Dim ranges As New SpreadsheetRangeSelection With {.SelectionId = "multivariate-physical-fixture"}
                For Each address In requested
                    ranges.Ranges.Add(SpreadsheetRangeReference.FromAddress(address, "Data", "Selected.xlsx"))
                Next
                Return ExcelDnaSharedApplicationAdapter.SnapshotSelection(ranges,
                    Function(area)
                        Dim values(area.RowCount - 1, 0) As Object
                        For row = 0 To area.RowCount - 1
                            values(row, 0) = matrix(area.StartRow + row - 1, area.StartColumn - 1)
                        Next
                        Return ExcelDnaSharedApplicationAdapter.SnapshotValues(area, values, Function(row, column) "General", Nothing, SpreadsheetDateSystem.Excel1900)
                    End Function)
            End Function)
    End Function

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualStartingCenterConsumerKeepsWholeAndBoundedNumericRows(whole As Boolean)
        Dim selected = If(whole, {"A:A", "B:B"}, {"A1:A3", "B1:B3"})
        Dim planned = ExcelDnaDataImporter.PlanImportSelections({selected}, {True}, Function(role, address) 3)
        Dim matrix As Object(,) = {{"x", "y"}, {1.0, 2.0}, {8.0, 9.0}}
        Dim reads As Integer
        Dim operation As New WindowsImportOperation(1,
            Function(index)
                reads += 1
                Return PhysicalFixture("center selection", planned(index), matrix)
            End Function, Nothing, planned)
        Dim actual = Ui11PCA.ImportKMeansStartingCenters(2, 2, operation)
        CollectionAssert.AreEqual({1.0, 2.0, 8.0, 9.0}, actual.Cast(Of Double)().ToArray())
        Assert.AreEqual(1, reads)
        CollectionAssert.AreEqual({"A1:A3", "B1:B3"}, operation.PlannedSelection(0))
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub PcaAuxiliaryLabelsUseSelectedDataRowsWithoutExtendingTheDataset(whole As Boolean)
        Dim selected = If(whole, {"A:A", "B:B"}, {"A1:A6", "B1:B6"})
        Dim metadata As New List(Of String), reads As New List(Of Integer)
        Dim planned = ExcelDnaDataImporter.PlanImportSelections({selected}, {False},
            Function(role, address)
                metadata.Add(address)
                Assert.IsFalse(address.StartsWith("C", StringComparison.Ordinal), "The far-down label is not a data bound.")
                Return If(address.StartsWith("B", StringComparison.Ordinal), 6, 4)
            End Function)
        CollectionAssert.AreEqual({"A1:A6", "B1:B6"}, planned(0))
        Dim operation As New WindowsImportOperation(1,
            Function(index) ExcelDnaDataImporter.ImportLegacySelection("selected data", planned(index), "Data",
                Function(column, row) If(row = 1, DirectCast(If(column = 0, "x", "y"), Object),
                    If(row = 3 OrElse row = 5, Nothing, DirectCast(row * 10 + column, Object)))), Nothing, planned)
        operation.AddAuxiliaryRange(6, 1)
        Dim data As New DataObj()
        operation.ImportInto(0, data)
        CollectionAssert.AreEqual({2, 4, 6}, data.RowIds)
        Dim values As New Dictionary(Of Integer, Object) From {{2, "  first  "}, {4, Nothing}, {6, "sixth"}, {999999, "unrelated far label"}}
        Dim labels = Ui11PCA.ReadAuxiliaryLabels(data.RowIds, 3, True, True, AddressOf operation.Verify,
            Function(row, column)
                Assert.AreEqual(3, column)
                reads.Add(row)
                Return values(row)
            End Function)
        CollectionAssert.AreEqual({2, 4, 6}, reads)
        CollectionAssert.AreEqual({"first", "4", "sixth"}, labels)
        CollectionAssert.AreEqual({2, 4, 6}, data.RowIds)
        Assert.AreEqual(If(whole, 2, 0), metadata.Count)
    End Sub

    <DataTestMethod><DataRow(True, True, "1/2/2026", "True", "6")>
    <DataRow(True, False, "1/2/2026", "True", "(missing)")>
    <DataRow(False, True, "1/2/2026", "True", "Row 6")>
    Public Sub NativeValueLabelFormattingRetainsDateBooleanAndBlankPolicies(pca As Boolean, rowLabel As Boolean,
                                                                            dateText As String, booleanText As String, blankText As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US")
            Dim labels = Ui11PCA.ReadAuxiliaryLabels({2, 4, 6}, 8, pca, rowLabel, Nothing,
                Function(row, column) If(row = 2, DirectCast(New DateTime(2026, 1, 2), Object), If(row = 4, DirectCast(True, Object), Nothing)))
            CollectionAssert.AreEqual({dateText, booleanText, blankText}, labels)
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub AuxiliaryQuotaFailurePreventsDataAndPointPayloadReads()
        Dim reads As Integer
        Dim planned As String()() = {New String() {"A1:A5000"}}
        Dim operation As New WindowsImportOperation(1,
            Function(index)
                reads += 1
                Return CoreDataTable.FromObjectMatrix(New Object(,) {{1.0}}, {"x"})
            End Function, Nothing, planned)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() operation.AddAuxiliaryRange(5001, 1))
        Assert.ThrowsException(Of InvalidOperationException)(Function() operation.Acquire(0))
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub PointSourceBecomingStaleStopsBeforeNextLabel()
        Dim reads As Integer, stale As Boolean
        Assert.ThrowsException(Of ArgumentException)(
            Function() Ui11PCA.ReadAuxiliaryLabels({2, 5, 9}, 7, False, True,
                Sub()
                    If stale Then Throw New ArgumentException("Selected worksheet changed.")
                End Sub,
                Function(row, column)
                    reads += 1
                    stale = True
                    Return "first"
                End Function))
        Assert.AreEqual(1, reads)
    End Sub

    <DataTestMethod><DataRow("A:A", "B:B", "C:C")><DataRow("$A:$A", "$B:$B", "$C:$C")>
    <DataRow("A1:A1048576", "B1:B1048576", "C1:C1048576")><DataRow("A3:A7", "B4:B8", "C4:C7")>
    Public Sub XyzMainRolesKeepQuotedOwnerPhysicalRowsAndLabelOrder(x As String, y As String, z As String)
        Const qualifier As String = "'[Selected.xlsx]O''Brien, Plot!Data'!"
        Dim characters As Integer
        Dim reference = Ui3XYZplot.BuildPlotInputReference(qualifier & x, qualifier & y, qualifier & z,
            qualifier & "D:D", qualifier & "E:E", "Selected.xlsx", characters)
        Dim columns = WindowsInputRanges.Columns(reference)
        Assert.AreEqual(2, characters)
        CollectionAssert.AreEqual({4, 5, 1, 2, 3}, columns.Select(Function(c) c.StartColumn).ToArray())
        Assert.IsTrue(columns.All(Function(c) c.WorkbookName = "Selected.xlsx" AndAlso c.WorksheetName = "O'Brien, Plot!Data"))
        Assert.AreEqual(If(x = "A3:A7", 3, 1), columns(2).StartRow)
        Assert.AreEqual(If(y = "B4:B8", 4, 1), columns(3).StartRow)
        Assert.AreEqual(If(z = "C4:C7", 7, SpreadsheetRangeAddress.ExcelMaxRows), columns(4).EndRow)
    End Sub

    <DataTestMethod><DataRow("'[Other.xlsx]Data'!A:A", "'Data'!B:B", "'Data'!C:C")>
    <DataRow("'Data'!A:A", "'Wrong'!B:B", "'Data'!C:C")>
    <DataRow("'Data'!A:B", "'Data'!C:C", "'Data'!D:D")>
    Public Sub XyzMainShapeAndIdentityFailuresAreSpecificBeforeRead(x As String, y As String, z As String)
        Dim characters As Integer
        Assert.ThrowsException(Of ArgumentException)(Function() Ui3XYZplot.BuildPlotInputReference(x, y, z, "", "", "Selected.xlsx", characters))
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub XyzPhysicalAcquisitionFeedsExactRetainedPointsAndChartGeometry(whole As Boolean)
        Dim selection = If(whole, {"A:A", "B:B", "C:C", "D:D", "E:E"},
            {"A1:A7", "B1:B7", "C1:C7", "D1:D7", "E1:E7"})
        Dim characters As Integer
        Dim reference = Ui3XYZplot.BuildPlotInputReference("'Data'!" & selection(0), "'Data'!" & selection(1),
            "'Data'!" & selection(2), "'Data'!" & selection(3), "'Data'!" & selection(4), "Selected.xlsx", characters)
        Dim addresses = WindowsInputRanges.Columns(reference).Select(Function(area)
            Dim letter = SpreadsheetRangeAddress.ColumnLetters(area.StartColumn)
            Return letter & area.StartRow & ":" & letter & area.EndRow
        End Function).ToArray()
        Dim planned = ExcelDnaDataImporter.PlanImportSelections({addresses}, {True},
            Function(role, address) If(address.StartsWith("C", StringComparison.Ordinal), 7, 6))
        Dim matrix As Object(,) = {{"x", "y", "z", "group", "label"},
            {10.0, 100.0, 1000.0, "A", "r2"}, {20.0, Nothing, 2000.0, "A", "r3"},
            {30.0, 300.0, 3000.0, "B", "r4"}, {40.0, 400.0, 4000.0, "B", Nothing},
            {50.0, 500.0, 5000.0, "A", "r6"}, {Nothing, Nothing, 6000.0, Nothing, Nothing}}
        Dim operation As New WindowsImportOperation(1,
            Function(index) ExcelDnaDataImporter.ImportPhysicalSelection(reference, planned(index),
                Function(requested)
                    Dim ranges As New SpreadsheetRangeSelection With {.SelectionId = "xyz-whole-bounded"}
                    For Each address In requested
                        ranges.Ranges.Add(SpreadsheetRangeReference.FromAddress(address, "Data", "Selected.xlsx"))
                    Next
                    Return ExcelDnaSharedApplicationAdapter.SnapshotSelection(ranges,
                        Function(area)
                            Dim values(area.RowCount - 1, 0) As Object
                            For row = 0 To area.RowCount - 1
                                values(row, 0) = matrix(area.StartRow + row - 1, area.StartColumn - 1)
                            Next
                            Return ExcelDnaSharedApplicationAdapter.SnapshotValues(area, values, Function(row, column) "General", Nothing, SpreadsheetDateSystem.Excel1900)
                        End Function)
                End Function), Nothing, planned)
        Dim acquired As New DataObj()
        operation.ImportInto(0, acquired, characters)
        CollectionAssert.AreEqual({2, 4, 6}, acquired.RowIds)
        Dim x = Enumerable.Range(0, acquired.nRows).Select(Function(row) CDbl(acquired.FinalData(row, 2))).ToArray()
        Dim y = Enumerable.Range(0, acquired.nRows).Select(Function(row) CDbl(acquired.FinalData(row, 3))).ToArray()
        Dim z = Enumerable.Range(0, acquired.nRows).Select(Function(row) CDbl(acquired.FinalData(row, 4))).ToArray()
        Dim labels = Enumerable.Range(0, acquired.nRows).Select(Function(row) CStr(acquired.FinalData(row, 1))).ToArray()
        Dim groups = Enumerable.Range(0, acquired.nRows).Select(Function(row) CStr(acquired.FinalData(row, 0))).ToArray()
        CollectionAssert.AreEqual({10.0, 30.0, 50.0}, x)
        CollectionAssert.AreEqual({100.0, 300.0, 500.0}, y)
        CollectionAssert.AreEqual({1000.0, 3000.0, 5000.0}, z)
        CollectionAssert.AreEqual({"r2", "r4", "r6"}, labels)
        CollectionAssert.AreEqual({"A", "B", "A"}, groups)
        Dim actual As New graphics.XYZscatter(), expected As New graphics.XYZscatter()
        actual.dataInputs(x, y, z) : actual.SetDataLabels(labels) : actual.SetGroups(groups)
        expected.dataInputs({10.0, 30.0, 50.0}, {100.0, 300.0, 500.0}, {1000.0, 3000.0, 5000.0})
        expected.SetDataLabels({"r2", "r4", "r6"}) : expected.SetGroups({"A", "B", "A"})
        For Each chart In {actual, expected}
            chart.rotationAndZoomInputs(0, 50, 50, 120, 60)
            XyzAndScatterGeometryCompatibilityTests.Invoke(chart, "get_rotations")
            chart.normalizedData()
        Next
        For Each field In {"xs_norm_data", "ys_norm_data", "error_bars"}
            CollectionAssert.AreEqual(XyzAndScatterGeometryCompatibilityTests.Field(Of Double())(expected, field),
                XyzAndScatterGeometryCompatibilityTests.Field(Of Double())(actual, field))
        Next
        Dim evidence = ExcelDnaDataImporter.GetPhysicalImportEvidence(acquired.CoreTable)
        Assert.AreEqual(4, evidence.Data.SourceAt(0, 0).WorksheetColumn)
        Assert.AreEqual(3, evidence.Data.SourceAt(0, 4).WorksheetColumn)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub XyzObjectAndFrameInputsKeepIndependentExtentsWithCombinedPreflight(whole As Boolean)
        Dim mainSelections As String()() = {If(whole, {"A:A", "B:B", "C:C"}, {"A1:A5", "B1:B5", "C1:C5"})}
        Dim objectSelections As String()() = {If(whole, {"F:F", "G:G", "H:H", "I:I", "J:J"}, {"F1:F2", "G1:G2", "H1:H2", "I1:I2", "J1:J2"})}
        Dim frameSelections As String()() = {If(whole, {"L:L", "M:M", "N:N", "O:O", "P:P", "Q:Q"}, {"L1:L3", "M1:M3", "N1:N3", "O1:O3", "P1:P3", "Q1:Q3"})}
        Dim mainPlan = ExcelDnaDataImporter.PlanImportSelections(mainSelections, {True}, Function(role, address) 5)
        Dim objectPlan = ExcelDnaDataImporter.PlanImportSelections(objectSelections, {True}, Function(role, address) 2)
        Dim framePlan = ExcelDnaDataImporter.PlanImportSelections(frameSelections, {True}, Function(role, address) 3)
        Dim reads As New List(Of String)
        Dim makeOperation As Func(Of String, String()(), WindowsImportOperation) =
            Function(name, plan) New WindowsImportOperation(1,
                Function(index)
                    reads.Add(name)
                    Return CoreDataTable.FromObjectMatrix(New Object(,) {{1.0}}, {"x"})
                End Function, Nothing, plan)
        Dim main = makeOperation("main", mainPlan), objects = makeOperation("objects", objectPlan), frames = makeOperation("frames", framePlan)
        Ui3XYZplot.AddPlotAuxiliaryBudget(main, objects)
        Ui3XYZplot.AddPlotAuxiliaryBudget(main, frames)
        Assert.AreEqual(0, reads.Count)
        CollectionAssert.AreEqual({"A1:A5", "B1:B5", "C1:C5"}, main.PlannedSelection(0))
        Assert.AreEqual("F1:F2", objects.PlannedSelection(0)(0))
        Assert.AreEqual("L1:L3", frames.PlannedSelection(0)(0))
        'Animation reads frame settings first; no bound may depend on that payload.
        frames.Acquire(0) : main.Acquire(0) : objects.Acquire(0)
        CollectionAssert.AreEqual({"frames", "main", "objects"}, reads)
    End Sub

    <TestMethod>
    Public Sub OversizeLastAnimationRoleCannotExposeMainOrObjectPayload()
        Dim reads As Integer
        Dim create As Func(Of String()(), WindowsImportOperation) =
            Function(plan) New WindowsImportOperation(1,
                Function(index)
                    reads += 1
                    Return CoreDataTable.FromObjectMatrix(New Object(,) {{1.0}}, {"x"})
                End Function, Nothing, plan)
        Dim main = create({New String() {"A1:A2000", "B1:B2000", "C1:C2000"}})
        Dim objects = create({New String() {"F1:F2", "G1:G2", "H1:H2", "I1:I2", "J1:J2"}})
        Dim frames = create({New String() {"L1:L700", "M1:M700", "N1:N700", "O1:O700", "P1:P700", "Q1:Q700"}})
        Ui3XYZplot.AddPlotAuxiliaryBudget(main, objects)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() Ui3XYZplot.AddPlotAuxiliaryBudget(main, frames))
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub AuxiliaryLabelCoordinatesAreFrozenBeforeAnyCheckpointCallback()
        Dim selected = New Integer() {21, 24}, observed As New List(Of Integer)
        Dim labels = Ui11PCA.ReadAuxiliaryLabels(selected, 2, True, False,
            Sub()
                selected(0) = 1000
                selected(1) = 2000
            End Sub,
            Function(row, column)
                observed.Add(row)
                Assert.AreEqual(2, column)
                Return "row-" & row.ToString(Globalization.CultureInfo.InvariantCulture)
            End Function)
        CollectionAssert.AreEqual(New Integer() {21, 24}, observed)
        CollectionAssert.AreEqual(New String() {"row-21", "row-24"}, labels)
        Dim reads As Integer
        Assert.ThrowsException(Of ArgumentException)(Sub() Ui11PCA.ReadAuxiliaryLabels({0}, 2, False, False, Nothing,
            Function(row, column)
                reads += 1
                Return Nothing
            End Function))
        Assert.AreEqual(0, reads)
    End Sub
End Class
