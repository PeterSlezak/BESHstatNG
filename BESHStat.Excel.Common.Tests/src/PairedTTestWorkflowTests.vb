Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
<DoNotParallelize>
Public Class PairedTTestWorkflowTests

    <DataTestMethod>
    <DataRow(False, False)>
    <DataRow(False, True)>
    <DataRow(True, False)>
    <DataRow(True, True)>
    Public Sub MissingPairsDriveOneOrderedTestAndIndependentOptionalOutputs(descriptive As Boolean, plot As Boolean)
        Dim selected = New SpreadsheetPairedRangeInput(
            Column(20, 1, "Before", 10, 20, Nothing, 40, 50, 60),
            Column(20, 11, "After", 7, Nothing, 32, 42, 45, 58))
        Dim options As New PairedTTestAnalysisOptions(descriptive, plot)
        Dim result = PairedTTestApplicationService.Run(selected, options)
        CollectionAssert.AreEqual(New Double() {10, 40, 50, 60}, result.Input.FirstValues)
        CollectionAssert.AreEqual(New Double() {7, 42, 45, 58}, result.Input.SecondValues)
        CollectionAssert.AreEqual(New Double() {3, -2, 5, 2}, result.Differences)
        CollectionAssert.AreEqual(New Integer() {21, 24, 25, 26}, result.Input.Pairs.Select(Function(pair) pair.First.WorksheetRow).ToArray())
        CollectionAssert.AreEqual(New Integer() {1, 4, 5, 6}, result.Input.Provenance.PairOrdinals.ToArray())
        Assert.AreEqual(2, result.Input.Provenance.ExcludedPairCount)
        AreSummary(result, 2.0, 2.943920288775949, 1.4719601443879744, 1.3587324409735149, 0.2673671682073266)
        Assert.AreEqual(If(descriptive, 2, 1), result.Tables.Count)
        Assert.AreEqual(If(plot, 1, 0), result.PlotArtifacts.Count)
        If descriptive Then
            Dim table = result.Tables(1).Model
            Dim meanRow = Enumerable.Range(0, table.RowCount).Single(Function(index) Object.Equals(table.Values(index, 0), "Mean"))
            Assert.AreEqual(40.0R, CDbl(table.Values(meanRow, 1)))
            Assert.AreEqual(38.0R, CDbl(table.Values(meanRow, 2)))
            Assert.AreEqual(2.0R, CDbl(table.Values(meanRow, 3)))
            Dim wRow = Enumerable.Range(0, table.RowCount).Single(Function(index) Object.Equals(table.Values(index, 0), "Shapiro-Wilk W"))
            Assert.AreEqual(0.9527840218657545, CDbl(table.Values(wRow, 3)), 0.000002R)
            Assert.AreEqual(0.7335414708010688, CDbl(table.Values(wRow + 1, 3)), 0.000002R)
        End If
        If plot Then
            Dim summary = result.Plot.Series.Groups(0).Aggregate
            CollectionAssert.AreEqual(result.Differences, result.Plot.Differences)
            CollectionAssert.AreEqual(New Integer() {21, 24, 25, 26}, result.Plot.SourceRows)
            Assert.AreEqual(0.0R, summary.LQuartile)
            Assert.AreEqual(2.5R, summary.Median)
            Assert.AreEqual(4.0R, summary.UQuartile)
            Assert.IsTrue(result.Plot.Axis.Min <= 0 AndAlso result.Plot.Axis.Max >= 0)
        End If
        Dim snapshot = result.Differences
        snapshot(0) = 999.0R
        Assert.AreEqual(3.0R, result.Differences(0))
        Dim legacy = UdfInferencePreparation.BuildPairedTTables(Matrix(result.Input), {"Before", "After"})(0).ToOutputModel()
        Assert.AreEqual(legacy.PvalueCells(0), result.Tables(0).Model.PvalueCells(0))
        CollectionAssert.AreEqual(legacy.Values.Cast(Of Object)().ToArray(), result.Tables(0).Model.Values.Cast(Of Object)().ToArray())
    End Sub

    <TestMethod>
    Public Sub OffsetIntersectionPreservesBothRelativeIndexesAndSwapDirection()
        Dim first = Column(20, 1, 999, 888, 9, 13, 15, 20)
        Dim second = Column(22, 11, 8, 14, 12, 17, 777, 666)
        Dim options As New PairedTTestAnalysisOptions(False, True, SpreadsheetHeaderMode.None)
        Dim result = PairedTTestApplicationService.Run(New SpreadsheetPairedRangeInput(first, second), options)
        Dim reversed = PairedTTestApplicationService.Run(New SpreadsheetPairedRangeInput(second, first), options)
        CollectionAssert.AreEqual(New Double() {1, -1, 3, 3}, result.Differences)
        CollectionAssert.AreEqual(New Double() {-1, 1, -3, -3}, reversed.Differences)
        CollectionAssert.AreEqual(New Integer() {3, 4, 5, 6}, result.Input.Pairs.Select(Function(pair) pair.First.SelectedRow).ToArray())
        CollectionAssert.AreEqual(New Integer() {1, 2, 3, 4}, result.Input.Pairs.Select(Function(pair) pair.Second.SelectedRow).ToArray())
        CollectionAssert.AreEqual(New Integer() {22, 23, 24, 25}, result.Plot.SourceRows)
        CollectionAssert.AreEqual(result.Plot.SourceRows, reversed.Plot.SourceRows)
        Assert.AreEqual(11, reversed.Input.Pairs(0).First.WorksheetColumn)
        Assert.AreEqual(1, reversed.Input.Pairs(0).Second.WorksheetColumn)
        AreSummary(result, 1.5, 1.9148542155126762, 0.9574271077563381, 1.5666989036012806, 0.21516994256955002)
        AreSummary(reversed, -1.5, 1.9148542155126762, 0.9574271077563381, -1.5666989036012806, 0.21516994256955002)
    End Sub

    <DataTestMethod>
    <DataRow(SpreadsheetHeaderMode.Required)>
    <DataRow(SpreadsheetHeaderMode.Auto)>
    Public Sub OffsetHeadersAreReadAtTheirOwnOriginsAndNeverShiftRows(header As SpreadsheetHeaderMode)
        Dim first = Column(20, 1, "Same", 1000, 9, 13, 15, 20)
        Dim second = Column(22, 11, "Same", 14, 12, 17)
        Dim result = PairedTTestApplicationService.Run(New SpreadsheetPairedRangeInput(first, second),
            New PairedTTestAnalysisOptions(False, True, header))
        CollectionAssert.AreEqual(New Double() {-1, 3, 3}, result.Differences)
        CollectionAssert.AreEqual(New Integer() {23, 24, 25}, result.Plot.SourceRows)
        Assert.IsTrue(result.Input.Provenance.First.HasHeader)
        Assert.IsTrue(result.Input.Provenance.Second.HasHeader)
        Assert.AreEqual("Difference: Same [first] - Same [second]", result.Plot.Label)
    End Sub

    <TestMethod>
    Public Sub UnexpectedObservationsUseEachPhysicalRoleAndNeverShiftCompletePairs()
        Dim number = SpreadsheetCellValue.NumberCell(45100)
        number.NumberFormat = "yyyy-mm-dd"
        Dim first = Column(21, 1, 10, "20", Nothing, number, 25, True, BitConverter.Int64BitsToDouble(Long.MinValue), 90)
        Dim second = Column(21, 11, 7, 9, 32, 45098, "2023-01-02", SpreadsheetCellValue.ErrorCell("#N/A"), 0, 85)
        Dim input As New SpreadsheetPairedRangeInput(first, second)
        Dim ignored As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing, warned As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim ignore = PairedTTestApplicationService.AdmitWithDiagnostics(input, SpreadsheetHeaderMode.None, UnexpectedNumericCellPolicy.Ignore, ignored)
        Dim warn = PairedTTestApplicationService.AdmitWithDiagnostics(input, SpreadsheetHeaderMode.None, UnexpectedNumericCellPolicy.Warn, warned)
        Assert.IsTrue(ignore.Success AndAlso warn.Success)
        CollectionAssert.AreEqual(ignore.Data.FirstValues, warn.Data.FirstValues)
        CollectionAssert.AreEqual(ignore.Data.SecondValues, warn.Data.SecondValues)
        CollectionAssert.AreEqual(New Integer() {21, 24, 27, 28}, warn.Data.Pairs.Select(Function(pair) pair.First.WorksheetRow).ToArray())
        CollectionAssert.AreEquivalent(New String() {"22:1:2", "25:11:5", "26:1:6", "26:11:6"},
            warned.Select(Function(issue) $"{issue.WorksheetRow}:{issue.WorksheetColumn}:{issue.SelectedRow}").ToArray())
        Assert.IsTrue(warned.All(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning))
        Assert.IsTrue(ignored.All(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Information))
        Dim refused = PairedTTestApplicationService.AdmitWithDiagnostics(input, SpreadsheetHeaderMode.None, UnexpectedNumericCellPolicy.Error, warned)
        Assert.IsFalse(refused.Success)
        Assert.IsTrue(refused.Validation.Issues.Any(Function(issue) issue.WorksheetRow = 26 AndAlso issue.WorksheetColumn = 11))
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(warn.Data.Pairs(2).First.Value))
        Assert.AreEqual(45100.0R, warn.Data.Pairs(1).First.Value)
    End Sub

    <DataTestMethod>
    <DataRow("workbook")>
    <DataRow("worksheet")>
    <DataRow("revision")>
    <DataRow("address")>
    <DataRow("empty-address")>
    <DataRow("disjoint-address")>
    <DataRow("undefined-dialect")>
    <DataRow("unknown-dialect")>
    <DataRow("different-dialect")>
    <DataRow("nonoverlap")>
    <DataRow("ambiguous-header")>
    Public Sub RefusesContradictoryOrUnalignableSelections(defect As String)
        Dim first = Column(20, 1, "First", 10, 40)
        Dim second = Column(20, 11, "Second", 7, 42)
        Select Case defect
            Case "workbook" : second.WorkbookId = "other"
            Case "worksheet" : second.WorksheetId = "other"
            Case "revision" : second.SelectionRevision = "other"
            Case "address" : second.Address = "K21:K23"
            Case "empty-address" : second.Address = ""
            Case "disjoint-address" : second.Address = "K20:K21,K23"
            Case "undefined-dialect" : second.AddressDialect = CType(99, SpreadsheetAddressDialect)
            Case "unknown-dialect" : second.AddressDialect = SpreadsheetAddressDialect.Unknown
            Case "different-dialect" : second.AddressDialect = SpreadsheetAddressDialect.HostNative
            Case "nonoverlap" : second = Column(30, 11, "Second", 7, 42)
            Case "ambiguous-header" : second.Rows(0)(0) = SpreadsheetCellValue.NumberCell(30)
        End Select
        Dim excluded As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim result = PairedTTestApplicationService.AdmitWithDiagnostics(New SpreadsheetPairedRangeInput(first, second),
            SpreadsheetHeaderMode.Auto, UnexpectedNumericCellPolicy.Error, excluded)
        Assert.IsFalse(result.Success)
        Assert.IsNull(result.Data)
    End Sub

    <DataTestMethod>
    <DataRow(0.0R, 1, 0.0R)>
    <DataRow(0.0R, 3, 0.0R)>
    <DataRow(4.0R, 3, 4.0R)>
    <DataRow(Double.MaxValue, 3, -Double.MaxValue)>
    Public Sub UndefinedInferenceStaysBlankWithoutLosingCountOrProperlyIndependentPlot(first As Double, count As Integer, second As Double)
        Dim a = Enumerable.Repeat(Of Object)(first, count).ToArray()
        Dim b = Enumerable.Repeat(Of Object)(second, count).ToArray()
        Dim result = PairedTTestApplicationService.Run(New SpreadsheetPairedRangeInput(Column(2, 1, a), Column(2, 2, b)),
            New PairedTTestAnalysisOptions(False, True, SpreadsheetHeaderMode.None))
        Dim primary = result.Tables(0).Model
        Assert.AreEqual(count, CInt(primary.Values(1, 1)))
        Assert.AreEqual(count - 1, CInt(primary.Values(5, 1)))
        Assert.IsNull(primary.Values(6, 1))
        Assert.IsNull(primary.Values(7, 1))
        Assert.AreEqual(1, result.PlotArtifacts.Count)
        Assert.IsTrue(result.Warnings.Any(Function(warning) warning.Code = "PAIRED_INFERENCE_UNAVAILABLE"))
        If first = Double.MaxValue Then
            Assert.IsTrue(Double.IsPositiveInfinity(result.Differences(0)))
            Assert.IsFalse(result.Plot.Available)
            Assert.IsTrue(result.Warnings.Any(Function(warning) warning.Code = "PAIRED_PLOT_UNAVAILABLE"))
        End If
    End Sub

    <TestMethod>
    Public Sub DetachedInputsKeepUnknownSourcesAndInvalidOrCancelledRequestsCannotPublish()
        Dim metadataFree As New SpreadsheetRangeData With {.RowCount = 2, .ColumnCount = 2}
        metadataFree.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(10), SpreadsheetCellValue.NumberCell(8)})
        metadataFree.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(30), SpreadsheetCellValue.NumberCell(21)})
        Dim pairs = TypedNumericRangeParsers.ParsePaired(metadataFree).Data
        Dim result = PairedTTestApplicationService.Run(pairs, New PairedTTestAnalysisOptions(False, True))
        Assert.IsNull(result.Input.Provenance)
        Assert.IsNull(result.Plot.SourceRows)
        AreSummary(result, 5.5R, 4.949747468305833, 3.5R, 1.5714285714285716, 0.36079102545387204)
        Assert.ThrowsException(Of ArgumentException)(Function() PairedTTestApplicationService.Run(
            New SpreadsheetPairedNumericInput("A", "B", Array.Empty(Of SpreadsheetNumericPair)()), New PairedTTestAnalysisOptions()))
        Using cancellation As New CancellationTokenSource()
            cancellation.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Function() PairedTTestApplicationService.Run(pairs,
                New PairedTTestAnalysisOptions(), cancellation.Token))
        End Using
    End Sub

    <TestMethod>
    Public Sub DifferenceOutlierRetainsOriginalWorksheetRow()
        Dim result = PairedTTestApplicationService.Run(New SpreadsheetPairedRangeInput(
            Column(40, 1, 11, 12, 13, 14, 60), Column(40, 8, 10, 10, 10, 10, 10)),
            New PairedTTestAnalysisOptions(False, True, SpreadsheetHeaderMode.None))
        AreSummary(result, 12.0R, 21.27204738618265, 9.513148795220225, 1.2614119949463278, 0.27571046905793534)
        Dim summary = result.Plot.Series.Groups(0).Aggregate
        Assert.AreEqual(2.0R, summary.LQuartile)
        Assert.AreEqual(3.0R, summary.Median)
        Assert.AreEqual(4.0R, summary.UQuartile)
        CollectionAssert.AreEqual(New Double() {50}, summary.LargeOutliers)
        Assert.AreEqual(44, result.Plot.SourceRows(Array.IndexOf(result.Differences, summary.LargeOutliers(0))))
    End Sub

    <TestMethod>
    Public Sub SparseWorksheetRangeRetainsExclusionsWithoutExhaustingDocumentArtifacts()
        Dim first(1499) As Object, second(1499) As Object
        first(0) = 10 : first(1499) = 30
        second(0) = 8 : second(1499) = 21
        Dim input As New SpreadsheetPairedRangeInput(Column(2, 1, first), Column(2, 11, second))
        Dim options As New PairedTTestAnalysisOptions(False, False, SpreadsheetHeaderMode.None)
        Dim suppressed As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim admitted = PairedTTestApplicationService.AdmitWithDiagnostics(input, options.Header, options.UnexpectedCells, suppressed)
        Assert.IsTrue(admitted.Success)
        Assert.AreEqual(1498, admitted.Validation.Issues.Count)
        Assert.AreEqual(1498, admitted.Data.Provenance.ExcludedPairCount)
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.PairedTTest, admitted.Data, options)
        Assert.AreEqual(1, result.Document.Warnings.Count)
        StringAssert.Contains(result.Document.Warnings.Single().Message, "1498")
        Dim document = OutputDocument.FromPreparedAnalysis(result.Document)
        Dim wire = PortableOutputCodec.WriteDocument(document)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)))
    End Sub

    Private Shared Sub AreSummary(result As PairedTTestAnalysisResult, mean As Double, sd As Double, se As Double, t As Double, p As Double)
        Dim table = result.Tables(0).Model
        Assert.AreEqual(1, table.HeaderTopRows)
        Assert.AreEqual(8, table.RowCount)
        Assert.AreEqual(2, table.ColumnCount)
        Assert.AreEqual(result.Input.Count, CInt(table.Values(1, 1)))
        Assert.AreEqual(mean, CDbl(table.Values(2, 1)), 0.000000000001R)
        Assert.AreEqual(sd, CDbl(table.Values(3, 1)), 0.000000000001R)
        Assert.AreEqual(se, CDbl(table.Values(4, 1)), 0.000000000001R)
        Assert.AreEqual(result.Input.Count - 1, CInt(table.Values(5, 1)))
        Assert.AreEqual(t, CDbl(table.Values(6, 1)), 0.000000000001R)
        Assert.AreEqual(p, CDbl(table.Values(7, 1)), 0.000000000001R)
        Assert.AreEqual(7, table.PvalueCells.Single().BodyRow)
        Assert.AreEqual(2, table.PvalueCells.Single().BodyColumn)
        Dim cells = Enumerable.Range(1, 7).Select(Function(row) table.Values(row, 1).GetType().Name & ":" &
            Convert.ToString(table.Values(row, 1), CultureInfo.InvariantCulture))
        Console.WriteLine("PAIRED_REPORT|cells=" & String.Join(";", cells) & "|p-role=7,2|differences=" &
            String.Join(";", result.Differences.Select(Function(value) value.ToString("R", CultureInfo.InvariantCulture))) &
            "|source-rows=" & String.Join(";", result.Input.Pairs.Select(Function(pair) pair.First.WorksheetRow)))
    End Sub

    Private Shared Function Matrix(data As SpreadsheetPairedNumericInput) As Double(,)
        Dim result(data.Count - 1, 1) As Double
        For index = 0 To data.Count - 1
            result(index, 0) = data.Pairs(index).First.Value
            result(index, 1) = data.Pairs(index).Second.Value
        Next
        Return result
    End Function

    Private Shared Function Column(start As Integer, index As Integer, ParamArray values As Object()) As SpreadsheetRangeData
        Dim letter = SpreadsheetRangeAddress.ColumnLetters(index)
        Dim source As New SpreadsheetRangeData With {.WorkbookId = "book-1", .WorkbookName = "Book One", .WorksheetId = "sheet-1",
            .WorksheetName = "Sheet One", .SelectionRevision = "capture-1", .StartColumn = index, .StartRow = start,
            .ColumnCount = 1, .RowCount = values.Length,
            .Address = letter & start.ToString(CultureInfo.InvariantCulture) & ":" & letter & (start + values.Length - 1).ToString(CultureInfo.InvariantCulture)}
        For Each raw In values
            Dim cell As SpreadsheetCellValue
            If raw Is Nothing Then
                cell = SpreadsheetCellValue.BlankCell()
            ElseIf TypeOf raw Is SpreadsheetCellValue Then
                cell = DirectCast(raw, SpreadsheetCellValue)
            ElseIf TypeOf raw Is String Then
                cell = SpreadsheetCellValue.TextCell(CStr(raw))
            ElseIf TypeOf raw Is Boolean Then
                cell = SpreadsheetCellValue.BooleanCell(CBool(raw))
            Else
                cell = SpreadsheetCellValue.NumberCell(Convert.ToDouble(raw, CultureInfo.InvariantCulture))
            End If
            source.Rows.Add(New List(Of SpreadsheetCellValue) From {cell})
        Next
        Return source
    End Function
End Class
