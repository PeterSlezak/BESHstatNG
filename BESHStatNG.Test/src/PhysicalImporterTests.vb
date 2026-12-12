Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.DataManagement
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PhysicalImporterTests
    ' Fake host values at the shipping operation-local acquisition boundary.
    ' SnapshotSelection/SnapshotValues are the actual existing Windows adapters.
    Private Shared Function ImportFixture(addresses As String(), values As IReadOnlyList(Of Object(,)),
        Optional reads As List(Of String) = Nothing, Optional merge As Object = Nothing,
        Optional mutate As Action(Of SpreadsheetRangeData, Integer) = Nothing, Optional workbookName As String = "Book.xlsx") As CoreDataTable
        Return ExcelDnaDataImporter.ImportPhysicalSelection("'Data'!" & String.Join(",", addresses), addresses,
            Function(requested)
                Dim selection As New SpreadsheetRangeSelection With {.SelectionId = "synthetic-physical-import"}
                For Each address In requested
                    ExcelDnaDataImporter.ValidatePhysicalMergeState(If(merge, False))
                    selection.Ranges.Add(SpreadsheetRangeReference.FromAddress(address, "Data", workbookName))
                Next
                Dim index As Integer
                Return ExcelDnaSharedApplicationAdapter.SnapshotSelection(selection,
                    Function(reference)
                        If reads IsNot Nothing Then reads.Add(reference.Address)
                        Dim snapshot = ExcelDnaSharedApplicationAdapter.SnapshotValues(reference, values(index),
                            Function(r, c) "yyyy-mm-dd", Nothing, SpreadsheetDateSystem.Excel1900)
                        If mutate IsNot Nothing Then mutate(snapshot, index)
                        index += 1
                        Return snapshot
                    End Function)
            End Function)
    End Function

    <TestMethod>
    Public Sub NativeAgreementBindsLegacyConversionToItsPhysicalCapture()
        Dim table = ImportFixture({"B5:B9", "I5:I9"},
            {New Object(,) {{"X"}, {1.0}, {2.0}, {2.0}, {3.0}}, New Object(,) {{"Y"}, {2.0}, {ExcelError.ExcelErrorValue}, {5.0}, {6.0}}})
        Dim importer As New DataObj
        importer.LoadCoreDataTable(table, cloneTable:=False)
        Dim values = importer.DataDbl
        Dim matrix = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2objArray(values)
        Dim capture = WindowsPairedInputAdapter.CaptureAgreement(importer, matrix)
        Dim prepared = capture.Bind(matrix, importer.varNames, New AgreementPairRoles(0, 1), True, {CObj(1.0), CObj(2.0), CObj(3.0)}, {CObj(2.0), CObj(5.0), CObj(6.0)})
        CollectionAssert.AreEqual({6, 8, 9}, prepared.Pairs.Select(Function(pair) pair.Test.Origin.WorksheetRow).ToArray())
        Assert.AreEqual(2, prepared.Pairs(1).Reference.Origin.WorksheetColumn)
        Assert.AreEqual(9, prepared.Pairs(1).Test.Origin.WorksheetColumn)
        Assert.AreEqual(SpreadsheetCellKind.CellError, prepared.Records.Single(Function(pair) pair.LegacyWorksheetRow = 7).Test.Raw.Kind)
        matrix(1, 0) = 400.0
        Assert.ThrowsException(Of ArgumentException)(Function() capture.Bind(matrix, importer.varNames, New AgreementPairRoles(0, 1), True,
            {CObj(1.0), CObj(2.0), CObj(3.0)}, {CObj(2.0), CObj(5.0), CObj(6.0)}))
        Dim oldRow = table.RowIds(2)
        table.RowIds(2) = table.RowIds(3)
        table.RowIds(3) = oldRow
        Assert.ThrowsException(Of ArgumentException)(Function() WindowsPairedInputAdapter.CaptureAgreement(importer, matrix))
    End Sub

    <TestMethod>
    Public Sub NativeAgreementRefusesChangedRoleValuesAndEqualValuedRoleExchange()
        Dim table = ImportFixture({"B5:B9", "I5:I9"},
            {New Object(,) {{"X"}, {1.0}, {2.0}, {2.0}, {3.0}}, New Object(,) {{"Y"}, {2.0}, {ExcelError.ExcelErrorValue}, {5.0}, {6.0}}})
        Dim importer As New DataObj
        importer.LoadCoreDataTable(table, cloneTable:=False)
        Dim matrix = ArrayUtilities.Array2objArray(importer.DataDbl)
        Dim capture = WindowsPairedInputAdapter.CaptureAgreement(importer, matrix)
        Dim roles As New AgreementPairRoles(0, 1)
        Dim first As Object() = {1.0, 2.0, 3.0}, second As Object() = {2.0, 5.0, 6.0}
        Assert.ThrowsException(Of ArgumentException)(Function() capture.Bind(matrix, importer.varNames, roles, True, {CObj(3.0), CObj(2.0), CObj(1.0)}, second))
        Assert.ThrowsException(Of ArgumentException)(Function() capture.Bind(matrix, importer.varNames, roles, True, first, {CObj(6.0), CObj(5.0), CObj(2.0)}))
        Assert.ThrowsException(Of ArgumentException)(Function() capture.Bind(matrix, importer.varNames, roles, True, first, second, {"a", "b", "c"}))
        matrix(0, 0) = 3.0
        Assert.ThrowsException(Of ArgumentException)(Function() WindowsPairedInputAdapter.CaptureAgreement(importer, matrix))
        importer.FinalData(0, 0) = 3.0
        Assert.ThrowsException(Of ArgumentException)(Function() WindowsPairedInputAdapter.CaptureAgreement(importer, matrix))

        Dim negativeZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        table = ImportFixture({"B5:B8", "I5:I8"},
            {New Object(,) {{"same"}, {negativeZero}, {1.0}, {2.0}}, New Object(,) {{"same"}, {negativeZero}, {1.0}, {2.0}}})
        importer.LoadCoreDataTable(table, cloneTable:=False)
        matrix = ArrayUtilities.Array2objArray(importer.DataDbl)
        capture = WindowsPairedInputAdapter.CaptureAgreement(importer, matrix)
        first = {negativeZero, 1.0, 2.0}
        Dim admitted = capture.Bind(matrix, importer.varNames, roles, True, first, first)
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(DirectCast(admitted.Pairs(0).Reference.Value, Double)))
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(admitted.Pairs(0).Reference.Raw.NumberValue))
        Assert.AreEqual(2, admitted.Pairs(0).Reference.Origin.WorksheetColumn)
        Assert.AreEqual(9, admitted.Pairs(0).Test.Origin.WorksheetColumn)
        Assert.ThrowsException(Of ArgumentException)(Function() capture.Bind(matrix, importer.varNames, New AgreementPairRoles(1, 0), True, first, first))
        Assert.ThrowsException(Of ArgumentException)(Function() capture.Bind(matrix, importer.varNames, roles, True, {CObj(0.0), CObj(1.0), CObj(2.0)}, first))
    End Sub

    <TestMethod>
    Public Sub NativeAgreementBindsGroupedKeysThroughTheOriginalCultureProjection()
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("sk-SK")
            Dim table = ImportFixture({"A5:A8", "B5:B8", "I5:I8"},
                {New Object(,) {{"ID"}, {"a"}, {"b"}, {"a"}}, New Object(,) {{"X"}, {"1,25"}, {2.0}, {3.0}},
                 New Object(,) {{"Y"}, {4.0}, {5.0}, {6.0}}})
            Dim operation As New WindowsImportOperation(1, Function(index) table, Nothing, {New String() {"A5:A8", "B5:B8", "I5:I8"}})
            Dim importer As New DataObj
            operation.ImportInto(0, importer, 1)
            Dim capture = WindowsPairedInputAdapter.CaptureMixedAgreement(importer, importer.FinalData, True, False, False, operation)
            Dim roles As New AgreementPairRoles(1, 2, 0)
            Dim first As Object() = {1.25, 2.0, 3.0}, second As Object() = {4.0, 5.0, 6.0}
            Dim admitted = capture.Bind(importer.FinalData, importer.varNames, roles, True, first, second, {"a", "b", "a"})
            Assert.IsFalse(admitted.HasHeader)
            Assert.AreEqual(5, admitted.Records(0).Reference.Origin.WorksheetRow)
            Assert.AreEqual("native-exclusion", admitted.Records(0).Exclusion)
            Assert.AreEqual(SpreadsheetCellKind.Text, admitted.Pairs(0).Reference.Raw.Kind)
            Assert.AreEqual("1,25", admitted.Pairs(0).Reference.Raw.TextValue)
            Assert.AreEqual(1.25, DirectCast(admitted.Pairs(0).Reference.Value, Double))
            Assert.AreEqual("a", admitted.Pairs(0).Key.Value)
            Assert.AreEqual(1, admitted.Pairs(0).Key.Origin.WorksheetColumn)
            Assert.ThrowsException(Of ArgumentException)(Function() capture.Bind(importer.FinalData, importer.varNames, roles, True, first, second, {"b", "a", "a"}))
            Assert.ThrowsException(Of ArgumentException)(Function() capture.Bind(importer.FinalData, importer.varNames, roles, True, first, second))
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod>
    <DataRow(True)>
    <DataRow(False)>
    Public Sub NativeCategoricalAgreementDistinguishesHeaderSkipFromAnObservation(header As Boolean)
        Dim table = ImportFixture({"B5:B8", "I5:I8"},
            {New Object(,) {{101.0}, {"a"}, {"b"}, {"b"}}, New Object(,) {{202.0}, {"b"}, {Nothing}, {"c"}}})
        Dim operation As New WindowsImportOperation(1, Function(index) table, Nothing, {New String() {"B5:B8", "I5:I8"}})
        Dim importer As New DataObj
        operation.ImportInto(0, importer, 1, If(header, 1, 0))
        If Not header Then importer.varNames = {"Group 1", "Group 2"}
        Dim capture = WindowsPairedInputAdapter.CaptureMixedAgreement(importer, importer.FinalData, False, True, header, operation)
        Dim prepared = capture.Bind(importer.FinalData, importer.varNames, New AgreementPairRoles(0, 1), False,
            ArrayUtilities.GetColumn(importer.FinalData, 0), ArrayUtilities.GetColumn(importer.FinalData, 1))
        Assert.AreEqual(header, prepared.HasHeader)
        Assert.AreEqual(If(header, 6, 5), prepared.Records(0).Reference.Origin.WorksheetRow)
        Assert.AreEqual(If(header, "101", "Group 1"), prepared.ReferenceName)
        Assert.AreEqual(If(header, 2, 3), prepared.Pairs.Count)
        If Not header Then
            Assert.AreEqual(SpreadsheetCellKind.Number, prepared.Pairs(0).Reference.Raw.Kind)
            Assert.AreEqual("101", prepared.Pairs(0).Reference.Value)
        End If
        Assert.AreEqual("native-exclusion", prepared.Records.Single(Function(pair) pair.LegacyWorksheetRow = 7).Exclusion)
        Assert.AreEqual(SpreadsheetCellKind.Blank, prepared.Records.Single(Function(pair) pair.LegacyWorksheetRow = 7).Test.Raw.Kind)
    End Sub

    <TestMethod>
    Public Sub NativeIccAuthenticatesEvaluatedSlotsAndRetainsRaggedRows()
        Dim table = ImportFixture({"B5:B9", "I5:I9", "N5:N9"},
            {New Object(,) {{"R1"}, {1.0}, {4.0}, {Nothing}, {7.0}}, New Object(,) {{"R2"}, {Nothing}, {5.0}, {Nothing}, {8.0}},
             New Object(,) {{"R3"}, {3.0}, {6.0}, {Nothing}, {9.0}}})
        Dim imported As New DataObj With {.bAllowMissing = True}
        imported.LoadCoreDataTable(table, cloneTable:=False)
        Dim values = imported.DataDbl
        Dim prepared = WindowsPairedInputAdapter.CaptureIcc(imported, values, True)
        CollectionAssert.AreEqual({6, 7, 9}, prepared.AdmittedSubjects.Select(Function(subject) subject.LegacyWorksheetRow).ToArray())
        Assert.IsNull(prepared.AdmittedSubjects(0).Measurements(1).Value)
        Assert.AreEqual(9, prepared.AdmittedSubjects(0).Measurements(1).Origin.WorksheetColumn)
        Assert.AreEqual(14, prepared.AdmittedSubjects(0).Measurements(2).Origin.WorksheetColumn)
        Assert.IsFalse(prepared.Subjects.Single(Function(subject) subject.LegacyWorksheetRow = 8).Included)
        prepared.VerifyNative({New Double() {1, 3}, New Double() {4, 5, 6}, New Double() {7, 8, 9}})
        values(0, 1) = 3.0
        values(0, 2) = Double.NaN
        Assert.ThrowsException(Of ArgumentException)(Function() WindowsPairedInputAdapter.CaptureIcc(imported, values, True))
        imported.FinalData(0, 0) = 7.0
        Assert.ThrowsException(Of ArgumentException)(Function() WindowsPairedInputAdapter.CaptureIcc(imported, imported.DataDbl, True))
        Dim complete As New DataObj
        complete.LoadCoreDataTable(table, cloneTable:=False)
        Dim rectangular = complete.DataDbl
        Dim packed = WindowsPairedInputAdapter.CaptureIcc(complete, rectangular, False)
        CollectionAssert.AreEqual({7, 9}, packed.AdmittedSubjects.Select(Function(subject) subject.LegacyWorksheetRow).ToArray())
        rectangular(0, 0) = 42.0
        Assert.ThrowsException(Of ArgumentException)(Function() WindowsPairedInputAdapter.CaptureIcc(complete, rectangular, False))
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub NativePointwiseDemingBindsBothOperationRolesToTheAdmittedRows(equalValues As Boolean)
        Dim operation = PointwiseOperation(If(equalValues, 0.6, 1.6))
        Dim pairs = AcquirePointwisePairs(operation)
        Dim referenceSd = WindowsPairedInputAdapter.CaptureAgreementAuxiliary(operation, True, pairs)
        Dim testSd = WindowsPairedInputAdapter.CaptureAgreementAuxiliary(operation, False, pairs)
        Assert.ThrowsException(Of ArgumentException)(Function() pairs.WithNativeStandardDeviations(testSd, referenceSd))
        Assert.ThrowsException(Of ArgumentException)(Function() pairs.WithNativeStandardDeviations(referenceSd, Nothing))
        Assert.ThrowsException(Of ArgumentException)(Function() WindowsPairedInputAdapter.CaptureAgreementAuxiliary(PointwiseOperation(1.6), True, pairs))

        Dim prepared = pairs.WithNativeStandardDeviations(referenceSd, testSd)
        CollectionAssert.AreEqual({6, 8, 9}, prepared.Pairs.Select(Function(pair) pair.ReferenceSd.Origin.WorksheetRow).ToArray())
        CollectionAssert.AreEqual({6, 8, 9}, prepared.Pairs.Select(Function(pair) pair.TestSd.Origin.WorksheetRow).ToArray())
        Assert.IsTrue(prepared.Pairs.All(Function(pair) pair.ReferenceSd.Origin.WorksheetColumn = 13))
        Assert.IsTrue(prepared.Pairs.All(Function(pair) pair.TestSd.Origin.WorksheetColumn = 17))
        Dim excluded = prepared.Records.Single(Function(pair) pair.LegacyWorksheetRow = 7)
        Assert.IsNull(excluded.ReferenceSd)
        Assert.IsNull(excluded.TestSd)
        CollectionAssert.AreEqual({0.5, 0.6, 0.8}, referenceSd.Values())
        CollectionAssert.AreEqual({0.5, If(equalValues, 0.6, 1.6), 0.8}, testSd.Values())

        Dim projected = referenceSd.Values()
        Array.Reverse(projected)
        Dim forged As New DemingOptions With {.VarianceModel = DemingVarianceModel.KnownPointwiseSD, .SDx = projected, .SDy = testSd.Values()}
        Dim selection As New DemingRequestSelection(forged, False, False, False, False)
        Dim model As New WeightedDemingRegression({1.0, 2.0, 3.0}, {2.0, 5.0, 6.0}, "X", "Y")
        Assert.ThrowsException(Of InvalidOperationException)(Function() AgreementExecution.FitNativeDeming(prepared, model, selection, Nothing))
        Assert.IsNull(model.Result)
        forged.SDx = referenceSd.Values()
        selection = New DemingRequestSelection(forged, False, False, False, False)
        Dim report = AgreementExecution.FitNativeDeming(prepared, model, selection, Nothing)
        Assert.AreSame(prepared, report.PairInput)
        CollectionAssert.AreEqual(referenceSd.Values(), report.Settings.DemingOptionsCopy().SDx)
        CollectionAssert.AreEqual(testSd.Values(), report.Settings.DemingOptionsCopy().SDy)
        Assert.IsNotNull(model.Result)
    End Sub

    <TestMethod>
    Public Sub NativePointwiseDemingRefusesMissingInvalidAndWrongSelectedSdCells()
        For Each value As Object In New Object() {Nothing, 0.0, -0.5, "invalid", ExcelError.ExcelErrorValue}
            Dim operation = PointwiseOperation(value)
            Dim pairs = AcquirePointwisePairs(operation)
            Assert.ThrowsException(Of ArgumentException)(Function() WindowsPairedInputAdapter.CaptureAgreementAuxiliary(operation, False, pairs))
        Next
        Dim nonfinite = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() PointwiseOperation(Double.PositiveInfinity))
        Dim issue = nonfinite.Report.Issues.Single()
        Assert.AreEqual("transport.cell", issue.Code)
        Assert.AreEqual(8, issue.WorksheetRow)
        Assert.AreEqual(17, issue.WorksheetColumn)
        Dim wrongColumn = PointwiseOperation(1.6, testAddress:="R5:R9")
        Dim columnPairs = AcquirePointwisePairs(wrongColumn)
        Assert.ThrowsException(Of ArgumentException)(Function() WindowsPairedInputAdapter.CaptureAgreementAuxiliary(wrongColumn, False, columnPairs))
        Dim wrongBook = PointwiseOperation(1.6, changeBook:=True)
        Dim bookPairs = AcquirePointwisePairs(wrongBook)
        Dim reference = WindowsPairedInputAdapter.CaptureAgreementAuxiliary(wrongBook, True, bookPairs)
        Dim test = WindowsPairedInputAdapter.CaptureAgreementAuxiliary(wrongBook, False, bookPairs)
        Assert.ThrowsException(Of ArgumentException)(Function() bookPairs.WithNativeStandardDeviations(reference, test))
    End Sub

    Private Shared Function PointwiseOperation(testRowEight As Object, Optional testAddress As String = "Q5:Q9",
                                               Optional changeBook As Boolean = False) As WindowsImportOperation
        Dim xy = ImportFixture({"B5:B9", "I5:I9"},
            {New Object(,) {{"X"}, {1.0}, {2.0}, {2.0}, {3.0}}, New Object(,) {{"Y"}, {2.0}, {ExcelError.ExcelErrorValue}, {5.0}, {6.0}}})
        Dim reference = ImportFixture({"M5:M9"}, {New Object(,) {{"SDx"}, {0.5}, {Nothing}, {0.6}, {0.8}}})
        Dim test = ImportFixture({testAddress}, {New Object(,) {{"SDy"}, {0.5}, {Nothing}, {testRowEight}, {0.8}}},
            workbookName:=If(changeBook, "Other.xlsx", "Book.xlsx"))
        Dim tables = {xy, reference, test}
        Return New WindowsImportOperation(tables.Length, Function(index) tables(index), Nothing,
            {New String() {"B5:B9", "I5:I9"}, New String() {"M5:M9"}, New String() {"Q5:Q9"}})
    End Function

    Private Shared Function AcquirePointwisePairs(operation As WindowsImportOperation) As PreparedAgreementPairs
        Dim importer As New DataObj
        operation.ImportInto(0, importer)
        Dim matrix = ArrayUtilities.Array2objArray(importer.DataDbl)
        Dim capture = WindowsPairedInputAdapter.CaptureAgreement(importer, matrix, operation)
        Return capture.Bind(matrix, importer.varNames, New AgreementPairRoles(0, 1), True,
            ArrayUtilities.GetColumn(matrix, 0), ArrayUtilities.GetColumn(matrix, 1))
    End Function

    <TestMethod>
    Public Sub ShippingAssemblerRejectsDisjointOwnAreasBeforeStatisticsOrWriter()
        Dim reads As New List(Of String), statistics As Integer, writes As Integer
        Dim errorValue = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Sub()
                Dim table = ImportFixture({"B3:B5", "E8:E10"}, {New Object(,) {{1}, {2}, {3}}, New Object(,) {{8}, {9}, {10}}}, reads)
                statistics += table.RowCount
                writes += 1
            End Sub)
        CollectionAssert.AreEqual(New String() {"B3:B5", "E8:E10"}, reads)
        Assert.AreEqual("transport.no-common-rows", errorValue.Report.Issues(0).Code)
        Assert.AreEqual(0, statistics) : Assert.AreEqual(0, writes)
        Assert.IsNull(ExcelDnaDataImporter.GetPhysicalImportEvidence(Nothing))
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub RealAssemblerToDataObjToPairedPolicyKeepsRowsFourAndSix(reverse As Boolean)
        Dim addresses = If(reverse, New String() {"E4:E7", "B3:B6"}, New String() {"B3:B6", "E4:E7"})
        Dim b As Object(,) = {{1}, {2}, {Nothing}, {4}}, e As Object(,) = {{10}, {20}, {40}, {80}}
        Dim values As IReadOnlyList(Of Object(,)) = If(reverse, New List(Of Object(,)) From {e, b}, New List(Of Object(,)) From {b, e})
        Dim table = ImportFixture(addresses, values)
        CollectionAssert.AreEqual(New Integer() {4, 5, 6}, table.RowIds)
        Dim evidence = ExcelDnaDataImporter.GetPhysicalImportEvidence(table)
        Assert.IsTrue(evidence.Success) : Assert.IsTrue(evidence.Validation.HasWarnings)
        Assert.AreEqual(2, evidence.Validation.Issues.Where(Function(i) i.Code = "transport.rows-excluded").Count())
        Assert.AreEqual(If(reverse, 5, 2), evidence.Data.SourceAt(0, 0).WorksheetColumn)
        Assert.AreEqual(If(reverse, "E4:E7", "B3:B6"), evidence.Data.SourceAt(0, 0).Address)
        Assert.AreEqual("Book.xlsx", evidence.Data.SourceAt(0, 1).WorkbookName)
        Assert.AreEqual(SpreadsheetDateSystem.Excel1900, evidence.Data.Areas(0).DateSystem)
        Dim imported As New DataObj
        imported.LoadCoreDataTable(table, cloneTable:=False) ' Same transfer used by ImportInto.
        Assert.AreSame(table, imported.CoreTable)
        Assert.AreSame(evidence, ExcelDnaDataImporter.GetPhysicalImportEvidence(imported.CoreTable))
        CollectionAssert.AreEqual(New Integer() {4, 6}, imported.RowIds)
        Dim message As String = ""
        Dim pairs = WindowsPairedInputAdapter.SelectPairs(imported, message)
        Assert.AreEqual("", message)
        CollectionAssert.AreEqual(If(reverse, New Double() {10, 2, 40, 4}, New Double() {2, 10, 4, 40}), pairs.X.Cast(Of Double)().ToArray())
        Assert.AreEqual(4, evidence.Data.SourceAt(0, 0).WorksheetRow)
        Assert.AreEqual(6, evidence.Data.SourceAt(2, 1).WorksheetRow)
        Assert.IsNull(ExcelDnaDataImporter.GetPhysicalImportEvidence(table.Clone())) ' No invented sidecar on an arbitrary Core clone.
    End Sub

    <DataTestMethod>
    <DataRow(3, 3, 3, 2, 3, 4)>
    <DataRow(3, 3, 4, 3, 4, 5)>
    <DataRow(3, 1, 3, 3, 3, 3)>
    <DataRow(8, 2, 7, 4, 8, 9)>
    Public Sub DifferingExtentsUseOnlyPhysicalIntersection(a As Integer, n As Integer, b As Integer, m As Integer, first As Integer, last As Integer)
        Dim av(n - 1, 0), bv(m - 1, 0) As Object
        For i = 0 To n - 1 : av(i, 0) = a + i : Next
        For i = 0 To m - 1 : bv(i, 0) = 100 + b + i : Next
        Dim table = ImportFixture({"B" & a & ":B" & (a + n - 1), "E" & b & ":E" & (b + m - 1)}, {av, bv})
        CollectionAssert.AreEqual(Enumerable.Range(first, last - first + 1).ToArray(), table.RowIds)
        Assert.AreEqual(CDbl(first), table.NumericMatrix(0, 0))
        Assert.AreEqual(100.0R + first, table.NumericMatrix(0, 1))
    End Sub

    <TestMethod>
    Public Sub RectangleSingletonAndBlockedConsumerPreserveSelectedColumnOrder()
        Dim table = ImportFixture({"B3:C4", "G4"}, {New Object(,) {{1, 2}, {3, 4}}, New Object(,) {{9}}})
        CollectionAssert.AreEqual(New Integer() {4}, table.RowIds)
        CollectionAssert.AreEqual(New Double() {3, 4, 9}, table.NumericMatrix.Cast(Of Double)().ToArray())
        Dim source = ExcelDnaDataImporter.GetPhysicalImportEvidence(table).Data
        CollectionAssert.AreEqual(New Integer() {2, 3, 7}, Enumerable.Range(0, 3).Select(Function(c) source.SourceAt(0, c).WorksheetColumn).ToArray())
        Dim data As New DataObj
        data.LoadCoreDataTable(table, cloneTable:=False)
        Dim message As String = ""
        Dim blocks = WindowsPairedInputAdapter.SelectBlocks(data, message)
        Assert.AreEqual("", message)
        CollectionAssert.AreEqual(New Double() {3, 4, 9}, blocks.X.Cast(Of Double)().ToArray())
    End Sub

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub HeaderCultureErrorMissingAndDateSerialPoliciesMatchReviewedProjection(culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim text = If(culture = "sk-SK", "1,25", "1.25")
            Dim table = ImportFixture({"B3:B5", "E4:E6"}, {
                New Object(,) {{"discarded header"}, {text}, {61.0R}}, New Object(,) {{2.5R}, {ExcelError.ExcelErrorNA}, {8.0R}}})
            Assert.AreEqual(text, table.ColumnNames(0)) ' First common row4, not original row3.
            Assert.AreEqual("2" & CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator & "5", table.ColumnNames(1))
            Assert.AreEqual(1.25R, table.NumericMatrix(0, 0))
            Assert.AreEqual(61.0R, table.NumericMatrix(1, 0)) ' Number format is only a hint.
            Assert.IsTrue(table.MissingMask(1, 1))
            Dim sidecar = ExcelDnaDataImporter.GetPhysicalImportEvidence(table)
            Assert.AreEqual(SpreadsheetCellKind.CellError, sidecar.Data.Data.Rows(1)(1).Kind)
            Assert.AreEqual("yyyy-mm-dd", sidecar.Data.Data.Rows(1)(0).NumberFormat)
            Dim data As New DataObj
            data.LoadCoreDataTable(table, cloneTable:=False)
            CollectionAssert.AreEqual(New Integer() {4}, data.RowIds)
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub CharacterColumnsSkipRowAndByIdConsumerRetainOriginalPhysicalRowsAndOrder()
        Dim table = ImportFixture({"B3:B6", "E4:E7"}, {
            New Object(,) {{"original header"}, {"B"}, {"A"}, {"B"}}, New Object(,) {{1}, {2}, {3}, {4}}})
        Dim data As New DataObj
        data.LoadCoreDataTable(table, CharCols:=0, SkipRow:=0, cloneTable:=False)
        CollectionAssert.AreEqual(New Integer() {4, 5, 6}, data.RowIds)
        Dim message As String = ""
        Dim grouped = WindowsUnivariateInputAdapter.SelectById(data, message)
        Assert.AreEqual("", message)
        CollectionAssert.AreEqual(New String() {"B", "A"}, grouped.varNames)
        CollectionAssert.AreEqual(New Double() {1, 3}, grouped.X(0))
        Dim skipped As New DataObj
        skipped.LoadCoreDataTable(table, CharCols:=0, SkipRow:=1, cloneTable:=False)
        CollectionAssert.AreEqual(New Integer() {5, 6}, skipped.RowIds)
        Assert.AreSame(table, skipped.CoreTable)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub RepeatedAndOverlappingCellsRejectBeforeTable(rectangles As Boolean)
        Dim addresses = If(rectangles, New String() {"B3:C4", "C3:D4"}, New String() {"B3:B4", "B3:B4"})
        Dim values As IReadOnlyList(Of Object(,)) = If(rectangles,
            New List(Of Object(,)) From {New Object(,) {{1, 2}, {3, 4}}, New Object(,) {{5, 6}, {7, 8}}},
            New List(Of Object(,)) From {New Object(,) {{1}, {2}}, New Object(,) {{3}, {4}}})
        Dim errorValue = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() ImportFixture(addresses,
            values))
        Assert.AreEqual("transport.duplicate-cell", errorValue.Report.Issues(0).Code)
    End Sub

    <DataTestMethod> <DataRow("book")> <DataRow("sheet")> <DataRow("code")> <DataRow("revision")>
    Public Sub DirectCapturedContextMismatchFailsClosed(kind As String)
        Dim errorValue = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() ExcelDnaDataImporter.ImportPhysicalSelection("original", {"B3", "E3"},
            Function(addresses)
                Dim a = ExcelDnaSharedApplicationAdapter.SnapshotValues(SpreadsheetRangeReference.FromAddress("B3", "Data", "Book.xlsx"), 1, Nothing, Nothing, SpreadsheetDateSystem.Unknown)
                Dim b = ExcelDnaSharedApplicationAdapter.SnapshotValues(SpreadsheetRangeReference.FromAddress("E3", "Data", "Book.xlsx"), 2, Nothing, Nothing, SpreadsheetDateSystem.Unknown)
                Select Case kind
                    Case "book" : b.WorkbookName = "Other.xlsx"
                    Case "sheet" : b.WorksheetName = "Other"
                    Case "code" : b.WorksheetId = "OtherCode"
                    Case "revision" : b.SelectionRevision = "unverified"
                End Select
                Return New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {a, b}}
            End Function))
        Assert.AreEqual("transport.identity", errorValue.Report.Issues(0).Code)
    End Sub

    <DataTestMethod> <DataRow("nan")> <DataRow("infinity")> <DataRow("object")>
    Public Sub NonfiniteOrUnsupportedValuesNeverProduceAnAcceptedTable(kind As String)
        Dim value As Object = If(kind = "nan", CType(Double.NaN, Object), If(kind = "infinity", CType(Double.PositiveInfinity, Object), New Object()))
        If kind = "object" Then
            Assert.ThrowsException(Of ArgumentException)(Function() ImportFixture({"B3"}, {New Object(,) {{value}}}))
        Else
            Dim rejected = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() ImportFixture({"B3"}, {New Object(,) {{value}}}))
            Assert.AreEqual("transport.cell", rejected.Report.Issues(0).Code)
            Assert.AreEqual(3, rejected.Report.Issues(0).WorksheetRow)
        End If
    End Sub

    <TestMethod>
    Public Sub MergePredicateAndMetadataBudgetRejectBeforeValueCallbacks()
        ExcelDnaDataImporter.ValidatePhysicalMergeState(False)
        For Each value As Object In New Object() {True, Nothing, DBNull.Value, "False", 0}
            Dim captured = value
            Assert.ThrowsException(Of ArgumentException)(Sub() ExcelDnaDataImporter.ValidatePhysicalMergeState(captured))
        Next
        Dim reads As New List(Of String)
        Dim size = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() ImportFixture({"B1:B1048576"}, {New Object(,) {{1}}}, reads))
        Assert.AreEqual("input.range-cells", size.Report.Issues(0).Code)
        Assert.AreEqual(0, reads.Count)
        Assert.ThrowsException(Of ArgumentException)(Function() ImportFixture({"B3"}, {New Object(,) {{1}}}, merge:=True))
        Assert.AreEqual(0, reads.Count)
    End Sub

    <TestMethod>
    Public Sub EmptyInputDisconnectedReaderAndStaleSelectionFailAtomically()
        Dim calls As Integer
        Assert.ThrowsException(Of ArgumentException)(Function() ExcelDnaDataImporter.ImportPhysicalSelection("original", New String() {},
            Function(addresses)
                calls += 1
                Return Nothing
            End Function))
        Assert.AreEqual(0, calls)
        Assert.ThrowsException(Of InvalidOperationException)(Function() ExcelDnaDataImporter.ImportPhysicalSelection("original", {"B3"},
            Function(addresses) As SpreadsheetRangeSetData
                Throw New InvalidOperationException("synthetic disconnected acquisition")
            End Function))
        Assert.ThrowsException(Of ArgumentException)(Function() ImportFixture({"B3", "E3"}, {New Object(,) {{1}}, New Object(,) {{2}}},
            mutate:=Sub(snapshot, index) snapshot.StartRow = 99))
        Dim missing = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() ExcelDnaDataImporter.ImportPhysicalSelection("original", {"B3"}, Function(a) Nothing))
        Assert.AreEqual("transport.ranges", missing.Report.Issues(0).Code)
    End Sub

    <TestMethod>
    Public Sub OriginalAddressesDetachedBeforeResolverAndSidecarIsPerTable()
        Dim input = New String() {"B3"}
        Dim table = ExcelDnaDataImporter.ImportPhysicalSelection("original", input,
            Function(addresses)
                input(0) = "Z99"
                Assert.AreEqual("B3", addresses(0))
                Dim snapshot = ExcelDnaSharedApplicationAdapter.SnapshotValues(SpreadsheetRangeReference.FromAddress(addresses(0), "Data", "Book.xlsx"), 3, Nothing, Nothing, SpreadsheetDateSystem.Unknown)
                Return New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {snapshot}}
            End Function)
        Dim other = ImportFixture({"G8"}, {New Object(,) {{8}}})
        Assert.AreEqual(3, ExcelDnaDataImporter.GetPhysicalImportEvidence(table).Data.SourceAt(0, 0).WorksheetRow)
        Assert.AreEqual(8, ExcelDnaDataImporter.GetPhysicalImportEvidence(other).Data.SourceAt(0, 0).WorksheetRow)
        ExcelDnaDataImporter.GetPhysicalImportEvidence(table).Data.Data.Rows(0)(0).NumberValue = 999
        Assert.AreEqual(3.0R, table.NumericMatrix(0, 0))
        Assert.AreEqual(3.0R, ExcelDnaDataImporter.GetPhysicalImportEvidence(table).Data.Data.Rows(0)(0).NumberValue)
    End Sub

    <TestMethod>
    Public Sub AllBlankCellsRemainMissingAndExistingPairedSelectorPreventsStatistics()
        Dim table = ImportFixture({"B3:B4", "E3:E4"}, {New Object(,) {{Nothing}, {DBNull.Value}}, New Object(,) {{ExcelEmpty.Value}, {ExcelMissing.Value}}})
        CollectionAssert.AreEqual(New String() {"VarB", "VarE"}, table.ColumnNames)
        Assert.IsTrue(table.MissingMask.Cast(Of Boolean)().All(Function(m) m))
        Dim data As New DataObj
        data.LoadCoreDataTable(table, cloneTable:=False)
        Assert.IsTrue(data.bZeroValid)
        Dim errorText As String = ""
        Assert.IsNull(WindowsPairedInputAdapter.SelectPairs(data, errorText))
        Assert.IsFalse(String.IsNullOrEmpty(errorText))
        Assert.AreEqual(SpreadsheetCellKind.Blank, ExcelDnaDataImporter.GetPhysicalImportEvidence(table).Data.Data.Rows(0)(1).Kind)
    End Sub

    <TestMethod>
    Public Sub GuiAndUdfCellsAndCoreShapeAgreeWithoutFabricatingArrayCoordinates()
        Dim values As Object(,) = {{1.5R, 2.5R}, {3.5R, 4.5R}}
        Dim table = ImportFixture({"B3:C4"}, {values})
        Dim udf = WindowsSpreadsheetTransport.NumericFrame(values)
        CollectionAssert.AreEqual(New Integer() {0, 0}, udf.RowIds.ToArray())
        CollectionAssert.AreEqual(New Integer() {3, 4}, table.RowIds)
        CollectionAssert.AreEqual(table.NumericMatrix.Cast(Of Double)().ToArray(), WindowsSpreadsheetTransport.NumericMatrix(values).Cast(Of Double)().ToArray())
        Dim gui = ExcelDnaDataImporter.GetPhysicalImportEvidence(table).Data
        Assert.AreEqual(gui.Data.Rows(0)(0).Kind, udf.Data.Rows(0)(0).Kind)
        Assert.AreEqual(3, gui.SourceAt(0, 0).WorksheetRow)
        Assert.AreEqual(0, udf.SourceAt(0, 0).WorksheetRow)
    End Sub
End Class
