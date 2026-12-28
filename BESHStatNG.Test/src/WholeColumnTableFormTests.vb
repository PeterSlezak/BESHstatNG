Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG
Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.WorksheetFunctions
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class WholeColumnTableFormTests
    Private Const SheetName As String = "O'Brien, Trial!One"
    Private Const BookName As String = "Selected.xlsx"

    Private Shared Function Selected(local As String) As String
        Return "'[" & BookName & "]" & SheetName.Replace("'", "''") & "'!" & local
    End Function

    Friend NotInheritable Class Grid
        Friend ReadOnly Cells As New Dictionary(Of Tuple(Of Integer, Integer), Object)
        Friend ReadOnly Metadata As New List(Of String)
        Friend ReadOnly Reads As New List(Of String)
        Friend LastTable As CoreDataTable

        Friend Sub Put(row As Integer, column As Integer, value As Object)
            Cells(Tuple.Create(row, column)) = value
        End Sub

        Friend Sub Matrix(values As Object(,))
            For row = 0 To values.GetLength(0) - 1
                For column = 0 To values.GetLength(1) - 1
                    Put(row + 1, column + 1, values(row, column))
                Next
            Next
        End Sub

        Friend Function Create(references As String(), physical As Boolean(), checkpoint As Action) As WindowsImportOperation
            Dim selections = references.Select(Function(address) WindowsInputRanges.Columns(address).Select(Function(area) WindowsInputRanges.Qualified(area)).ToArray()).ToArray()
            Dim expectedMetadata = selections.Sum(Function(columns) columns.Count(Function(address)
                Dim area = WindowsInputRanges.Areas(address)(0)
                Return area.StartRow = 1 AndAlso area.EndRow = SpreadsheetRangeAddress.ExcelMaxRows
            End Function))
            Dim planned = ExcelDnaDataImporter.PlanImportSelections(selections, physical,
                Function(role, address)
                    checkpoint?.Invoke()
                    Metadata.Add(address)
                    Dim area = WindowsInputRanges.Areas(address)(0)
                    Return Cells.Where(Function(cell) cell.Key.Item2 = area.StartColumn AndAlso cell.Value IsNot Nothing).
                        Select(Function(cell) cell.Key.Item1).DefaultIfEmpty(1).Max()
                End Function)
            Return New WindowsImportOperation(references.Length,
                Function(index)
                    Assert.AreEqual(expectedMetadata, Metadata.Count, "All selected-column bounds precede payload.")
                    LastTable = ExcelDnaDataImporter.ImportPhysicalSelection(references(index), planned(index),
                        Function(addresses)
                            Dim selection As New SpreadsheetRangeSelection
                            For Each address In addresses
                                selection.Ranges.Add(SpreadsheetRangeReference.FromAddress(address, SheetName, BookName))
                            Next
                            Return ExcelDnaSharedApplicationAdapter.SnapshotSelection(selection,
                                Function(reference)
                                    Reads.Add(reference.Address)
                                    Dim values(reference.RowCount - 1, reference.ColumnCount - 1) As Object
                                    For row = 0 To reference.RowCount - 1
                                        For column = 0 To reference.ColumnCount - 1
                                            Dim value As Object = Nothing
                                            Cells.TryGetValue(Tuple.Create(reference.StartRow + row, reference.StartColumn + column), value)
                                            values(row, column) = value
                                        Next
                                    Next
                                    Return ExcelDnaSharedApplicationAdapter.SnapshotValues(reference, values, Nothing, Nothing, SpreadsheetDateSystem.Excel1900)
                                End Function)
                        End Function)
                    Return LastTable
                End Function, checkpoint, planned)
        End Function
    End Class

    Private Shared Sub Configure(form As Ui0OneRefeditMulticol, grid As Grid, address As String)
        form.InputOperationFactory = AddressOf grid.Create
        form.RefEdit1.InputWorksheetName = Function() SheetName
        form.RefEdit1.txtAddress.Text = Selected(address)
    End Sub

    Private Shared Sub Configure(form As Ui9ANOVA2nested, grid As Grid, group As String, nested As String, values As String)
        form.InputOperationFactory = AddressOf grid.Create
        form.RefEdit1_Group.InputWorksheetName = Function() SheetName
        form.RefEdit2_nested.InputWorksheetName = Function() SheetName
        form.RefEdit3_Data.InputWorksheetName = Function() SheetName
        form.RefEdit1_Group.txtAddress.Text = If(group = "", "", Selected(group))
        form.RefEdit2_nested.txtAddress.Text = Selected(nested)
        form.RefEdit3_Data.txtAddress.Text = Selected(values)
    End Sub

    Private Shared Function Blocks() As Grid
        Dim grid As New Grid
        grid.Matrix(New Object(,) {{"First", "Second", "Third"}, {10.0R, 15.0R, 9.0R},
            {Nothing, 26.0R, 22.0R}, {30.0R, 34.0R, "32"}, {40.0R, ExcelError.ExcelErrorNA, 41.0R},
            {50.0R, 51.0R, 52.0R}, {Nothing, 65.0R, 63.0R}})
        grid.Put(900000, 10, "unrelated column")
        Return grid
    End Function

    <DataTestMethod><DataRow("FriedmanTest")><DataRow("OneWayRepeatedMeasuresANOVA")>
    Public Sub ActualBlockedFormsKeepWholeAndBoundedRowsAndConsumerResults(method As String)
        Dim topic = DirectCast([Enum].Parse(GetType(HelpTopic), method), HelpTopic)
        Dim statistics As New List(Of Double)
        For Each whole In {False, True}
            Dim grid = Blocks(), message As String = ""
            Using form As New Ui0OneRefeditMulticol(method, topic)
                Configure(form, grid, If(whole, "$A:$C", "A1:C7"))
                Dim data = form.getDataMultipleGroups(message)
                Assert.AreEqual("", message)
                Assert.IsNotNull(data)
                CollectionAssert.AreEqual(New Double() {10, 15, 9, 30, 34, 32, 50, 51, 52}, data.X.Cast(Of Double)().ToArray())
                Dim evidence = WindowsPairedInputAdapter.GetBlockEvidence(data)
                CollectionAssert.AreEqual(New Integer() {2, 4, 6}, evidence.Blocks.Select(Function(row) row(0).WorksheetRow).ToArray())
                Dim statistic As Double
                If topic = HelpTopic.FriedmanTest Then
                    statistic = New Friedman(data.X, data.varNames).compute().TestStatistics1
                Else
                    Dim table = New OneWayRmANOVA(data.X, data.varNames).compute()
                    statistic = CDbl(table(0, 3))
                End If
                Assert.IsFalse(Double.IsNaN(statistic))
                statistics.Add(statistic)
                CollectionAssert.AreEqual(New String() {"A1:A7", "B1:B7", "C1:C7"}, grid.Reads.ToArray())
                StringAssert.Contains(grid.LastTable.SourceInfo.Address, If(whole, "$A:$C", "A1:C7"))
            End Using
        Next
        Assert.AreEqual(statistics(0), statistics(1))
    End Sub

    <DataTestMethod><DataRow("CochranSQTest")><DataRow("MantelHaenszelTest")><DataRow("IntraclassCorrelationCoefficients")>
    Public Sub ActualNumericTableTagsReachBoundedAcquisitionAndExistingConsumers(method As String)
        Dim topic = DirectCast([Enum].Parse(GetType(HelpTopic), method), HelpTopic)
        Dim results As New List(Of Double)
        For Each whole In {False, True}
            Dim grid As New Grid
            Dim isMantel = topic = HelpTopic.MantelHaenszelTest
            grid.Matrix(If(isMantel, New Object(,) {{12.0R, 5.0R}, {8.0R, 15.0R}, {10.0R, 4.0R}, {7.0R, 13.0R}},
                New Object(,) {{"A", "B", "C"}, {1.0R, 1.0R, 0.0R}, {1.0R, 0.0R, 0.0R}, {0.0R, 1.0R, 1.0R}, {1.0R, 1.0R, 1.0R}, {0.0R, 0.0R, 1.0R}}))
            Using form As New Ui0OneRefeditMulticol(method, topic)
                Configure(form, grid, If(isMantel, If(whole, "A:B", "A1:B4"), If(whole, "A:C", "A1:C6")))
                Dim message = "", data = form.getDataMultipleGroups(message)
                Assert.AreEqual("", message)
                Assert.AreEqual(If(isMantel, 4, 5), data.X.GetLength(0))
                If isMantel Then
                    CollectionAssert.AreEqual(New Double() {12, 5, 8, 15, 10, 4, 7, 13}, data.X.Cast(Of Double)().ToArray())
                    results.Add(Global.BESHStatNG.Core.contingencytable.MantelHaenszel(data.X).Item1.TestStatistics1)
                ElseIf topic = HelpTopic.CochranSQTest Then
                    results.Add(New Friedman(data.X, data.varNames).compute().TestStatistics1)
                Else
                    Dim analysis As New Global.BESHStatNG.Core.Agreement.IntraclassCorrelation
                    results.Add(analysis.ICC21(data.X).Estimate)
                End If
            End Using
        Next
        Assert.AreEqual(results(0), results(1))
    End Sub

    <TestMethod>
    Public Sub MantelApplicationPreservesOffsetStrataAndRejectsAGapBeforePairing()
        Dim grid As New Grid
        Dim stacked As Object(,) = {{0R, 0R}, {0R, 0R}, {12R, 8R}, {5R, 15R}, {0R, 5R}, {4R, 3R}}
        For row = 0 To stacked.GetLength(0) - 1
            grid.Put(9 + row, 6, stacked(row, 0))
            grid.Put(9 + row, 7, stacked(row, 1))
        Next
        Using form As New Ui0OneRefeditMulticol("Mantel-Haenszel", HelpTopic.MantelHaenszelTest)
            Configure(form, grid, "F9:G14")
            Dim input = form.AcquireMantelHaenszelInput()
            Assert.IsTrue(input.Success)
            Dim tables = MantelHaenszelApplicationService.NativeTables(input.Data, 0.1R)
            Assert.AreEqual(3, tables.Count)
            Dim eligibility = tables(2).ToOutputModel()
            Assert.AreEqual(9, eligibility.Values(1, 1))
            Assert.AreEqual(14, eligibility.Values(6, 1))
            Assert.AreEqual("Excluded: original empty margin", eligibility.Values(1, 4))
            Assert.AreEqual("Observed counts", eligibility.Values(3, 4))
            Assert.AreEqual("Historical +0.5 correction", eligibility.Values(5, 4))

            grid.Put(10, 6, Nothing)
            grid.Put(10, 7, Nothing)
            grid.Put(12, 6, Nothing)
            grid.Put(12, 7, Nothing)
            input = form.AcquireMantelHaenszelInput()
            Assert.IsFalse(input.Success, "Four remaining physical rows cannot be paired across removed middle cells.")
            Assert.IsTrue(input.Validation.Issues.Any(Function(issue) issue.WorksheetRow = 10))
        End Using
    End Sub

    <TestMethod>
    Public Sub CorrectedCategoricalWorksheetOwnersKeepSpillShapeAndUnavailableReasons()
        Dim fisher = DirectCast(ContingencyTableUDFs.CT_FISHER_2X2(New Object(,) {{0R, 5R}, {2R, 9R}}), Object(,))
        Assert.AreEqual(5, fisher.GetLength(0))
        Assert.AreEqual(2, fisher.GetLength(1))
        StringAssert.Contains(CStr(fisher(1, 0)), "smaller probability-filtered tail")
        Dim ffh = DirectCast(ContingencyTableUDFs.CT_FFH_EXACT(New Object(,) {{0R, 0R, 1R}, {2R, 2R, 0R}}), Object(,))
        Assert.AreEqual(3, ffh.GetLength(0))
        Assert.AreEqual(0.2R, Convert.ToDouble(ffh(1, 1)), 1.0E-12)
        Assert.AreEqual(0.2R, Convert.ToDouble(ffh(2, 1)), 1.0E-12)
        Dim ordinal = DirectCast(ContingencyTableUDFs.CT_ORDINAL_ASSOC(New Object(,) {{0R, 0R, 1R}, {2R, 2R, 0R}}), Object(,))
        Assert.AreEqual(17, ordinal.GetLength(0))
        Assert.AreEqual(-1.0R, CDbl(ordinal(13, 1)))
        Assert.AreEqual(0.0R, CDbl(ordinal(14, 1)))
        StringAssert.Contains(CStr(ordinal(16, 1)), "standard error")
        Dim mh = DirectCast(ContingencyTableUDFs.CT_MANTEL_HAENSZEL(New Object(,) {{0R, 0R}, {0R, 0R}}), Object(,))
        Assert.AreEqual(6, mh.GetLength(0))
        StringAssert.Contains(CStr(mh(3, 1)), "no informative strata")
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualIccIndependentAndSkillingsPathsKeepMissingRowsWithoutCompaction(whole As Boolean)
        Dim grid = Blocks(), message = ""
        Using form As New Ui0OneRefeditMulticol("ICC", HelpTopic.IntraclassCorrelationCoefficients)
            Configure(form, grid, If(whole, "A:C", "A1:C7"))
            Dim data = form.getDataICC11(message)
            Assert.AreEqual("", message)
            Assert.AreEqual(6, data.X.Length, "The existing ICC1 row-oriented input interpretation is preserved.")
            CollectionAssert.AreEqual(New Double() {10, 15, 9}, data.X(0))
            CollectionAssert.AreEqual(New Double() {26, 22}, data.X(1))
            CollectionAssert.AreEqual(New Double() {40, 41}, data.X(3))
            CollectionAssert.AreEqual(New Double() {65, 63}, data.X(5))
        End Using
        Dim incomplete = Blocks()
        Using form As New Ui0OneRefeditMulticol("Skillings-Mack Test", HelpTopic.SkillingsMackTest)
            Configure(form, incomplete, If(whole, "A:C", "A1:C7"))
            Dim data = form.GetSkillingsMackInput()
            CollectionAssert.AreEqual(New Integer() {2, 3, 4, 5, 6, 7}, data.RowIds)
            Assert.IsTrue(Double.IsNaN(data.DataDbl()(1, 0)))
            Assert.IsTrue(Double.IsNaN(data.DataDbl()(3, 1)))
            Dim result = Global.BESHStatNG.Core.nonparametric.SkillingsMack(data.DataDbl())
            Assert.IsFalse(Double.IsNaN(result.TestStatistics1))
        End Using
    End Sub

    <DataTestMethod><DataRow(0, False)><DataRow(1, False)><DataRow(2, False)>
    <DataRow(0, True)><DataRow(1, True)><DataRow(2, True)>
    Public Sub ActualSkillingsImporterKeepsEverySelectedMargin(missingColumn As Integer, header As Boolean)
        Dim grid As New Grid
        Dim headerRow = If(header, 1, 0)
        Dim firstColumn = 7
        For i = 0 To 2
            If header Then grid.Put(21, firstColumn + i, "Repeated")
            If i <> missingColumn Then
                grid.Put(21 + headerRow, firstColumn + i, CDbl(i))
                grid.Put(23 + headerRow, firstColumn + i, 3.0R - i)
            End If
        Next
        Using form As New Ui0OneRefeditMulticol("Skillings-Mack Test", HelpTopic.SkillingsMackTest)
            Configure(form, grid, If(header, "G21:I24", "G21:I23"))
            Dim data = form.GetSkillingsMackInput()
            Assert.AreEqual(3, data.nCols)
            Assert.AreEqual(firstColumn, data.SourceInfo.FirstSourceColumn)
            If header Then CollectionAssert.AreEqual(New String() {"Repeated", "Repeated", "Repeated"}, data.varNames)
            CollectionAssert.AreEqual(Enumerable.Range(21 + headerRow, 3).ToArray(), data.RowIds)
            Assert.IsTrue(Double.IsNaN(data.DataDbl()(0, missingColumn)))
            Assert.IsTrue(Double.IsNaN(data.DataDbl()(1, 0)))
            Dim result = SkillingsMackAnalysis.Compute(data.DataDbl())
            Assert.AreEqual("disconnected", result.Status)
            Assert.AreEqual(1, result.Rank)
            StringAssert.Contains(result.Explain(data.varNames, {7, 8, 9}), $"column {firstColumn + missingColumn}")
        End Using
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualLabelledCaAndRxCInputsPreserveCountsHeadersAndReports(whole As Boolean)
        Dim labelled As New Grid
        labelled.Matrix(New Object(,) {{"Rows", "C1", "C2", "C3"}, {"R1", 12.0R, 5.0R, 8.0R}, {"R2", 7.0R, 14.0R, 9.0R}, {"R3", 6.0R, 8.0R, 16.0R}})
        Using form As New Ui0OneRefeditMulticol("Correspondence Analysis", HelpTopic.CorrespondenceAnalysis)
            form.ckLabels.Checked = True
            Configure(form, labelled, If(whole, "A:D", "A1:D4"))
            Dim message = "", data = form.getCAdata(message)
            Assert.AreEqual("", message)
            Dim labels = New String() {"R1", "R2", "R3"}
            Dim input = WindowsMultivariateWorkflowAdapter.CaptureLabelledCa(data, labels)
            Dim counts = WindowsMultivariateWorkflowAdapter.ConvertLabelledCaCounts(data, input)
            CollectionAssert.AreEqual(New Integer() {12, 5, 8, 7, 14, 9, 6, 8, 16}, counts.Cast(Of Integer)().ToArray())
            Dim analysis As New Global.BESHStatNG.Core.Multivariate.CA
            analysis.data(counts, labels, data.varNames.Skip(1).ToArray())
            analysis.Calculate()
            CollectionAssert.AreEqual(labels, analysis.rowNames)
        End Using
        Dim raw As New Grid
        raw.Matrix(New Object(,) {{12.0R, 5.0R, 8.0R}, {7.0R, 14.0R, 9.0R}, {6.0R, 8.0R, 16.0R}})
        Using form As New Ui0OneRefeditMulticol("RxC Table", HelpTopic.RxCTable)
            form.ckNominalAssociation.Checked = True
            form.ckFFH.Checked = False
            form.ckOrdinal.Checked = False
            Configure(form, raw, If(whole, "A:C", "A1:C3"))
            Dim report = form.AcquireRxCReport()
            Assert.IsTrue(report.Success)
            Assert.IsTrue(report.ToLegacyTables().Count > 0)
            CollectionAssert.AreEqual(New Integer() {1, 2, 3}, raw.LastTable.RowIds)
        End Using
        Dim unlabelled As New Grid
        unlabelled.Matrix(New Object(,) {{12.0R, 5.0R, 8.0R}, {7.0R, 14.0R, 9.0R}, {6.0R, 8.0R, 16.0R}})
        Using form As New Ui0OneRefeditMulticol("Correspondence Analysis", HelpTopic.CorrespondenceAnalysis)
            form.ckLabels.Checked = False
            Configure(form, unlabelled, If(whole, "A:C", "A1:C3"))
            Dim message = "", data = form.getCAdata(message)
            Assert.AreEqual("", message)
            CollectionAssert.AreEqual(New Double() {12, 5, 8, 7, 14, 9, 6, 8, 16}, data.DataDbl().Cast(Of Double)().ToArray())
            Dim input As MultivariateContingencyInput = Nothing, counts(,) As Integer = Nothing
            Dim analysis = WindowsMultivariateWorkflowAdapter.PrepareCa(data, False, input, counts)
            CollectionAssert.AreEqual(New Integer() {12, 5, 8, 7, 14, 9, 6, 8, 16}, counts.Cast(Of Integer)().ToArray())
            CollectionAssert.AreEqual(New String() {"Row 1", "Row 2", "Row 3"}, analysis.rowNames)
        End Using
        Dim ordinal As New Grid
        ordinal.Matrix(New Object(,) {{12.0R, 5.0R, 8.0R}, {7.0R, 14.0R, 9.0R}, {6.0R, 8.0R, 16.0R}})
        Using form As New Ui0OneRefeditMulticol("RxC Table", HelpTopic.RxCTable)
            form.ckOrdinal.Checked = True
            form.ckFFH.Checked = False
            Configure(form, ordinal, If(whole, "A:C", "A1:C3"))
            Dim operation = form.PrepareTableInput(), data As New DataObj
            operation.ImportInto(0, data)
            Dim report = Ui0OneRefeditMulticol.PrepareOrdinalReport(data, New RxCReportOptions With {.Ordinal = True})
            Assert.IsTrue(report.Success)
            Assert.IsTrue(report.Intervals.Count > 0)
        End Using
    End Sub

    <DataTestMethod><DataRow(False, False)><DataRow(False, True)><DataRow(True, False)><DataRow(True, True)>
    Public Sub ActualKiteInputKeepsLabelAndMissingGeometry(whole As Boolean, labels As Boolean)
        Dim grid As New Grid
        grid.Matrix(If(labels, New Object(,) {{"Position", "S1", "S2"}, {"P1", 1.0R, 4.0R}, {"P2", Nothing, 3.0R}, {"P3", 3.0R, 2.0R}},
            New Object(,) {{1.0R, 4.0R}, {Nothing, 3.0R}, {3.0R, 2.0R}}))
        Using form As New Ui0OneRefeditMulticol("Kite Chart", HelpTopic.KiteChart)
            form.ckLabels.Checked = labels
            Configure(form, grid, If(labels, If(whole, "$A$1:$C$1048576", "A1:C4"), If(whole, "A:B", "A1:B3")))
            Dim message = "", data = form.GetKiteChartInput(message)
            Assert.AreEqual("", message)
            Assert.IsNotNull(data)
            Assert.AreEqual(3, data.Values.GetLength(0)) : Assert.AreEqual(2, data.Values.GetLength(1))
            CollectionAssert.AreEqual(New Double() {1, 4, Double.NaN, 3, 3, 2}, data.Values.Cast(Of Double)().ToArray())
            If labels Then
                CollectionAssert.AreEqual(New String() {"S1", "S2"}, data.SeriesNames)
                CollectionAssert.AreEqual(New Object() {"P1", "P2", "P3"}, data.CategoryLabels)
                Assert.AreEqual("Position", data.CategoryAxisTitle)
            End If
            Dim result = KiteChartCore.Compute(data.Values, data.SeriesNames, data.CategoryLabels,
                New KiteChartOptions With {.MissingValueMode = KiteMissingValueMode.Gap})
            Assert.AreEqual(3, result.SourceCategoryCount)
            Assert.AreEqual(1, result.MissingObservationCount)
        End Using
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualNestedFormJoinsRolesBeforeMissingRowAdmission(whole As Boolean)
        Dim grid As New Grid
        grid.Matrix(New Object(,) {{"Group", "Nested", "Y1", "Y2"}, {"A", "A1", 10.0R, 11.0R}, {"A", "A1", Nothing, 13.0R},
            {"A", "A2", 14.0R, 16.0R}, {"B", "B1", 18.0R, 19.0R}, {"B", "B1", 20.0R, Nothing}, {"B", "B2", 24.0R, 26.0R}})
        Using form As New Ui9ANOVA2nested("Two-Way Nested ANOVA", HelpTopic.TwoWayNestedANOVA)
            Configure(form, grid, If(whole, "A:A", "A1:A7"), If(whole, "B:B", "B1:B7"), If(whole, "C:D", "C1:D7"))
            Dim message = "", data = form.getData(message)
            Assert.AreEqual("", message)
            CollectionAssert.AreEqual(New Object() {"A", "A1", 10.0R, 11.0R, "A", "A2", 14.0R, 16.0R, "B", "B1", 18.0R, 19.0R, "B", "B2", 24.0R, 26.0R}, data.X.Cast(Of Object)().ToArray())
            Dim evidence = WindowsPairedInputAdapter.GetNestedCoreInput(data)
            CollectionAssert.AreEqual(New Integer() {2, 4, 5, 7}, evidence.Responses.Blocks.Select(Function(row) row(0).WorksheetRow).ToArray())
        End Using
    End Sub

    <DataTestMethod><DataRow("PassingBablokRegression", False)><DataRow("PassingBablokRegression", True)>
    <DataRow("BlandAltman", False)><DataRow("BlandAltman", True)>
    Public Sub ActualAgreementSubjectModesRetainWholeAndBoundedPairs(method As String, subject As Boolean)
        Dim topic = DirectCast([Enum].Parse(GetType(HelpTopic), method), HelpTopic)
        Dim captures As New List(Of Object())
        For Each whole In {False, True}
            Dim grid As New Grid
            grid.Matrix(New Object(,) {{"Subject", "X", "Y"}, {"S1", 10.0R, 12.0R}, {"S1", Nothing, 23.0R},
                {"S2", 30.0R, 28.0R}, {"S2", 40.0R, Nothing}, {"S3", 50.0R, 55.0R}})
            Using form As New Ui9ANOVA2nested(method, topic)
                Configure(form, grid, If(subject, If(whole, "A:A", "A1:A6"), ""), If(whole, "B:B", "B1:B6"), If(whole, "C:C", "C1:C6"))
                Dim message = "", data = form.getDataPB(message)
                Assert.AreEqual("", message)
                Assert.AreEqual(3, data.X.GetLength(0))
                Dim column = If(subject, 1, 0)
                CollectionAssert.AreEqual(New Double() {10, 30, 50}, Enumerable.Range(0, 3).Select(Function(row) Convert.ToDouble(data.X(row, column))).ToArray())
                CollectionAssert.AreEqual(New Double() {12, 28, 55}, Enumerable.Range(0, 3).Select(Function(row) Convert.ToDouble(data.X(row, column + 1))).ToArray())
                If subject Then CollectionAssert.AreEqual(New Object() {"S1", "S2", "S3"}, Enumerable.Range(0, 3).Select(Function(row) data.X(row, 0)).ToArray())
                captures.Add(data.X.Cast(Of Object)().ToArray())
            End Using
        Next
        CollectionAssert.AreEqual(captures(0), captures(1))
    End Sub

    <TestMethod>
    Public Sub ActualTableFormsRejectOversizeInvalidShapeAndOwnerBeforePayload()
        Dim grid = Blocks()
        grid.Put(10001, 3, 99.0R)
        Using form As New Ui0OneRefeditMulticol("Friedman", HelpTopic.FriedmanTest)
            Configure(form, grid, "A:C")
            Dim message = ""
            Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() form.getDataMultipleGroups(message))
            Assert.AreEqual(0, grid.Reads.Count)
        End Using
        Dim kite = Blocks()
        Using form As New Ui0OneRefeditMulticol("Kite", HelpTopic.KiteChart)
            Configure(form, kite, "A:A,C:C")
            Assert.ThrowsException(Of ArgumentException)(Sub() form.PrepareTableInput())
            Assert.AreEqual(0, kite.Reads.Count) : Assert.AreEqual(0, kite.Metadata.Count)
        End Using
        Dim other = Blocks()
        Using form As New Ui9ANOVA2nested("Nested", HelpTopic.TwoWayNestedANOVA)
            Configure(form, other, "A:A", "B:B", "C:C")
            form.RefEdit3_Data.txtAddress.Text = "'[Wrong.xlsx]O''Brien, Trial!One'!C:C"
            Dim message = ""
            Assert.ThrowsException(Of ArgumentException)(Sub() form.getData(message))
            Assert.AreEqual(0, other.Reads.Count) : Assert.AreEqual(0, other.Metadata.Count)
        End Using
    End Sub

    <TestMethod>
    Public Sub EmptyAndHeaderOnlyTableInputsGiveNormalNoDataValidation()
        Dim grid As New Grid
        grid.Matrix(New Object(,) {{"First", "Second", "Third"}})
        Using form As New Ui0OneRefeditMulticol("Friedman", HelpTopic.FriedmanTest)
            Configure(form, grid, "A:C")
            Dim message = "", data = form.getDataMultipleGroups(message)
            Assert.IsNull(data) : StringAssert.Contains(message, "no valid")
        End Using
        Dim kite As New Grid
        kite.Matrix(New Object(,) {{"Position", "S1"}})
        Using form As New Ui0OneRefeditMulticol("Kite", HelpTopic.KiteChart)
            Configure(form, kite, "A:B")
            Assert.ThrowsException(Of ArgumentException)(Sub() form.PrepareTableInput())
            Assert.AreEqual(0, kite.Reads.Count)
        End Using
    End Sub

    <DataTestMethod><DataRow(False, False, 0)><DataRow(False, True, 0)><DataRow(True, False, 0)><DataRow(True, True, 0)>
    <DataRow(False, False, 1)><DataRow(False, True, 1)><DataRow(True, False, 1)><DataRow(True, True, 1)>
    <DataRow(False, False, 2)><DataRow(False, True, 2)><DataRow(True, False, 2)><DataRow(True, True, 2)>
    Public Sub ActualCaAcquisitionAndShippingPreparationKeepOffsetBoundsAndLabels(whole As Boolean, labelled As Boolean, shape As Integer)
        Dim expected = CorrespondenceInputRouteTests.Counts(shape), grid As New Grid
        Dim lastColumn = ChrW(AscW("B"c) + expected.GetLength(1) - 1).ToString()
        For i = 0 To expected.GetLength(0) - 1
            If labelled Then grid.Put(i + 2, 1, "Named row " & (i + 1))
            For j = 0 To expected.GetLength(1) - 1
                grid.Put(i + 2, j + 2, CDbl(expected(i, j)))
            Next
        Next
        If labelled Then
            grid.Put(1, 1, "Rows")
            For j = 0 To expected.GetLength(1) - 1
                grid.Put(1, j + 2, "Named column " & (j + 1))
            Next
        End If
        Dim address = If(whole, If(labelled, "A:", "B:") & lastColumn,
                         If(labelled, "A1:", "B2:") & lastColumn & (expected.GetLength(0) + 1))
        Using form As New Ui0OneRefeditMulticol("Correspondence Analysis", HelpTopic.CorrespondenceAnalysis)
            form.ckLabels.Checked = labelled : Configure(form, grid, address)
            Dim message = "", data = form.getCAdata(message)
            Assert.AreEqual("", message) : Assert.IsNotNull(data)
            Dim input As MultivariateContingencyInput = Nothing, counts(,) As Integer = Nothing
            Dim model = WindowsMultivariateWorkflowAdapter.PrepareCa(data, labelled, input, counts)
            CollectionAssert.AreEqual(expected, counts)
            CollectionAssert.AreEqual(Enumerable.Range(2, expected.GetLength(0)).ToArray(), data.RowIds)
            CollectionAssert.AreEqual(data.RowIds, input.SourceRowIds)
            CollectionAssert.AreEqual(Enumerable.Range(1, expected.GetLength(0)).Select(Function(i) If(labelled, "Named row ", "Row ") & i).ToArray(), model.rowNames)
            CollectionAssert.AreEqual(Enumerable.Range(1, expected.GetLength(1)).Select(Function(i) If(labelled, "Named column ", "Col ") & i).ToArray(), model.ColumNames)
            Assert.AreEqual(expected.GetLength(1) + If(labelled, 1, 0), grid.Reads.Count)
        End Using
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualCaOffsetAcquisitionRetainsEveryOwnerCountAndSourceRow(labelled As Boolean)
        Const firstRow As Integer = 24
        Const firstCountColumn As Integer = 7
        Dim owner = CorrespondenceInputRouteTests.Counts(0)
        Dim grid As New Grid
        For row = 0 To owner.GetUpperBound(0)
            If labelled Then grid.Put(row + firstRow, firstCountColumn - 1, "same")
            For column = 0 To owner.GetUpperBound(1)
                grid.Put(row + firstRow, column + firstCountColumn, CDbl(owner(row, column)))
            Next
        Next
        If labelled Then
            grid.Put(firstRow - 1, firstCountColumn - 1, "Rows")
            For column = 0 To owner.GetUpperBound(1)
                grid.Put(firstRow - 1, column + firstCountColumn, "duplicate")
            Next
        End If
        Dim address = If(labelled, "F23:J28", "G24:J28")
        Using form As New Ui0OneRefeditMulticol("Correspondence Analysis", HelpTopic.CorrespondenceAnalysis)
            form.ckLabels.Checked = labelled
            Configure(form, grid, address)
            Dim message = "", data = form.getCAdata(message)
            Assert.AreEqual("", message)
            Dim intent As MultivariateContingencyInput = Nothing, counts(,) As Integer = Nothing
            Dim model = WindowsMultivariateWorkflowAdapter.PrepareCa(data, labelled, intent, counts)
            CollectionAssert.AreEqual(owner, counts)
            CollectionAssert.AreEqual(Enumerable.Range(firstRow, owner.GetLength(0)).ToArray(), intent.SourceRowIds)
            Assert.AreEqual(0.07475910588575571R, model.Eigenvalues(0), 0.000000000001R)
            Assert.AreEqual(If(labelled, "duplicate", "Col 1"), model.ColumNames(0))
            Assert.AreEqual(If(labelled, 5, 4), grid.Reads.Count)
            Assert.IsTrue(grid.Reads.Contains(If(labelled, "G23:G28", "G24:G28")))
        End Using
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualCaNoNumericInputKeepsExistingValidation(whole As Boolean)
        Dim grid As New Grid
        grid.Matrix(New Object(,) {{"bad", "counts"}, {"no", "numbers"}})
        Using form As New Ui0OneRefeditMulticol("Correspondence Analysis", HelpTopic.CorrespondenceAnalysis)
            form.ckLabels.Checked = False : Configure(form, grid, If(whole, "A:B", "A1:B2"))
            Dim message = "", data = form.getCAdata(message)
            Assert.IsNull(data) : StringAssert.Contains(message, "no valid observations")
        End Using
    End Sub

    <TestMethod>
    Public Sub ActualTableOperationDetectsChangedControlBeforeRead()
        Dim grid = Blocks()
        Using form As New Ui0OneRefeditMulticol("Friedman", HelpTopic.FriedmanTest)
            Configure(form, grid, "A:C")
            Dim operation = form.PrepareTableInput()
            form.RefEdit1.txtAddress.Text = Selected("B:D")
            Assert.ThrowsException(Of ArgumentException)(Sub() operation.Acquire(0))
            Assert.AreEqual(0, grid.Reads.Count)
        End Using
    End Sub
End Class
