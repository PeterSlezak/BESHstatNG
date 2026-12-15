Option Explicit On
Option Strict On
Imports BESHStatNG.Core.nonparametric

Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Text.Json
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.TestSupport
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FriedmanSumRankReportTests
    <DataTestMethod>
    <DataRow("worked")> <DataRow("untied")> <DataRow("missing")> <DataRow("identical")>
    <DataRow("one")> <DataRow("empty")> <DataRow("nan")>
    Public Sub LegacyStatisticsMcpAndEveryOldReportCellRemainBitIdentical(key As String)
        Dim expected = Baseline(), x = MatrixFor(key)
        Dim model As New Global.BESHStatNG.Core.nonparametric.Friedman(x, {"A", "B", "C"})
        Dim result = model.compute()
        Dim statistics = expected(key & ".statistics")
        ' The frozen predecessor fixture is unchanged. The F-only successor
        ' withholds the spurious limit and p for nonfinite input.
        If key = "nan" Then
            statistics(1) = "D:FFF8000000000000"
            statistics(3) = "D:FFF8000000000000"
        End If
        CollectionAssert.AreEqual(statistics, New String() {Token(result.TestStatistics1), Token(result.TestStatistics2), Token(result.Pvalue), Token(result.Pvalue2)})
        CollectionAssert.AreEqual(expected(key & ".mcp"), Tokens(model.MCP()))
        Dim tables = FriedmanReportPolicy.Create(x, {"A", "B", "C"}, 0.05)
        Assert.AreEqual(4, tables.Count)
        For index = 0 To 3
            Dim prefix = key & ".t" & index.ToString(CultureInfo.InvariantCulture)
            Dim rows = Integer.Parse(expected(prefix & ".shape")(0), CultureInfo.InvariantCulture)
            Dim cols = Integer.Parse(expected(prefix & ".shape")(1), CultureInfo.InvariantCulture)
            Assert.AreEqual(rows, tables(index).TotalRows)
            Assert.AreEqual(cols + If(index = 1, 1, 0), tables(index).TotalCols)
            Dim cells = tables(index).returnSelf(), legacy As New Collections.Generic.List(Of String)
            For r = 0 To rows - 1
                For c = 0 To cols - 1
                    legacy.Add(Token(cells(r, c)))
                Next
            Next
            Dim expectedCells = expected(prefix & ".cells")
            Dim expectedPCellRoles As String = expected(prefix & ".pcells")(0)
            Dim expectedPColumns As String = expected(prefix & ".pcols")(0)
            Dim ineligible = key = "one" OrElse key = "empty" OrElse key = "nan"
            If index = 0 Then
                expectedCells(12) = "S:Upper-tail p-value (F)"
                If key = "identical" OrElse ineligible Then
                    ' Unavailable F values get explicit text and lose the numeric p role.
                    expectedCells(11) = "S:Unavailable"
                    expectedCells(13) = "S:Unavailable"
                    expectedPCellRoles = ""
                End If
                If ineligible OrElse key = "identical" Then
                    ' Current Friedman inference requires two finite complete blocks and within-block rank information.
                    expectedCells(7) = "S:Unavailable"
                    expectedCells(9) = "S:Unavailable"
                End If
            ElseIf index >= 2 Then
                If ineligible Then
                    For row = 1 To rows - 1
                        expectedCells(row * cols + 2) = "S:Unavailable"
                        expectedCells(row * cols + 3) = "S:Unavailable"
                    Next
                End If
                If ineligible OrElse (key = "identical" AndAlso index = 2) Then
                    expectedPColumns = ""
                End If
            End If
            CollectionAssert.AreEqual(expectedCells, legacy.ToArray(), prefix)
            Assert.AreEqual(expectedPColumns, String.Join(",", tables(index).PvalColumns))
            Assert.AreEqual(expectedPCellRoles, String.Join(";", tables(index).PvalCells.Select(Function(p) p.BodyRow.ToString(CultureInfo.InvariantCulture) & "," & p.BodyColumn.ToString(CultureInfo.InvariantCulture))))
        Next
    End Sub

    <TestMethod>
    Public Sub FApproximationUsesTypedStatusAndOnlyAvailableProbabilityGetsAPRole()
        Dim finite = FriedmanReportPolicy.Prepare(New Double(,) {{2, 2, 2}, {1, 1, 2}, {1, 2, 2}}, {"A", "B", "C"}, 0.1)
        Dim limit = FriedmanReportPolicy.Prepare(New Double(,) {{1, 2, 3}, {4, 5, 6}}, {"A", "B", "C"}, 0.1)
        Dim unavailable = FriedmanReportPolicy.Prepare(MatrixFor("identical"), {"A", "B", "C"}, 0.1)
        Assert.AreEqual(Friedman.FApproximationStatus.Finite, finite.FApproximation.Status)
        Assert.AreEqual(2.0, finite.FApproximation.Statistic.Value)
        Assert.AreEqual(0.25, finite.FApproximation.UpperTailProbability.Value, 1.0E-15)
        Assert.AreEqual(2.0, CDbl(finite.Tables(0).returnSelf()(5, 1)))
        Assert.AreEqual(0.25, CDbl(finite.Tables(0).returnSelf()(6, 1)), 1.0E-15)
        Assert.AreEqual(Friedman.FApproximationStatus.Limit, limit.FApproximation.Status)
        Assert.AreEqual("Limit: +Infinity", CStr(limit.Tables(0).returnSelf()(5, 1)))
        Assert.AreEqual(0.0, CDbl(limit.Tables(0).returnSelf()(6, 1)))
        Assert.AreEqual(Friedman.FApproximationStatus.Unavailable, unavailable.FApproximation.Status)
        Assert.AreEqual("Unavailable", CStr(unavailable.Tables(0).returnSelf()(5, 1)))
        Assert.AreEqual("Unavailable", CStr(unavailable.Tables(0).returnSelf()(6, 1)))
        Assert.IsTrue(finite.Tables(0).PvalCells.Any(Function(c) c.BodyRow = 6 AndAlso c.BodyColumn = 2))
        Assert.IsTrue(limit.Tables(0).PvalCells.Any(Function(c) c.BodyRow = 6 AndAlso c.BodyColumn = 2))
        Assert.IsFalse(unavailable.Tables(0).PvalCells.Any(Function(c) c.BodyRow = 6 AndAlso c.BodyColumn = 2))
    End Sub

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub NumericFractionalReportAndWriteRequestSerializationAreCultureIndependent(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim tables = FriedmanReportPolicy.Create(MatrixFor("worked"), {"A", "B", "C"}, 0.05)
            Dim values = tables(1).returnSelf()
            CollectionAssert.AreEqual(New Object() {"Group", "Mean Rank", "Sum Rank"}, Enumerable.Range(0, 3).Select(Function(c) values(0, c)).ToArray())
            For row = 1 To 3
                Assert.IsInstanceOfType(values(row, 2), GetType(Double))
                Assert.AreEqual(New Double() {8.5, 8, 7.5}(row - 1), CDbl(values(row, 2)))
            Next
            Assert.AreEqual(4, CInt(tables(0).returnSelf()(1, 1)))
            Dim request = ResultTableWriteRequestFactory.Create(tables(1).ToOutputModel(), New PValuePresentationSettings(), 0.05, New SpreadsheetOutputTarget())
            Assert.AreEqual(1, request.HeaderTopRows)
            Assert.AreEqual(0, request.PvalueColumns.Count)
            Assert.AreEqual(0, request.PvalueCells.Count)
            Using json = JsonDocument.Parse(JsonSerializer.Serialize(request))
                Dim number = json.RootElement.GetProperty("Values")(1)(2)
                Assert.AreEqual(JsonValueKind.Number, number.ValueKind)
                Assert.AreEqual(8.5, number.GetDouble())
            End Using
            CollectionAssert.AreEqual(Tokens(tables(2).returnSelf()), Tokens(UdfInferencePreparation.BuildFriedmanMcpTables(MatrixFor("worked"), {"A", "B", "C"}, 0.01)(2).returnSelf()))
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub InvalidAlphaDoesNotReturnAPartialReport()
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() FriedmanReportPolicy.Create(MatrixFor("worked"), {"A", "B", "C"}, Double.NaN))
        Assert.AreEqual(8.5, CDbl(FriedmanReportPolicy.Create(MatrixFor("worked"), {"A", "B", "C"}, 0.05)(1).returnSelf()(1, 2)))
    End Sub

    Private Shared Function Frame() As SpreadsheetRangeData
        Dim x = MatrixFor("worked")
        Dim input As New SpreadsheetRangeData With {.RowCount = 4, .ColumnCount = 3, .StartRow = 20, .StartColumn = 1}
        For r = 0 To 3
            Dim ii As Integer = r
            input.Rows.Add(Enumerable.Range(0, 3).Select(Function(c) SpreadsheetCellValue.NumberCell(x(ii, c))).ToList())
        Next
        Return input
    End Function

    <TestMethod>
    Public Sub SharedReportRetainsReorderedTreatmentLabelsAndPostHocSections()
        Dim x = MatrixFor("worked"), reordered(3, 2) As Double
        For r = 0 To 3
            reordered(r, 0) = x(r, 2)
            reordered(r, 1) = x(r, 0)
            reordered(r, 2) = x(r, 1)
        Next
        Dim report = FriedmanReportPolicy.Create(reordered, {"C", "A", "B"}, 0.05)
        CollectionAssert.AreEqual(New String() {"C", "A", "B"}, Enumerable.Range(1, 3).Select(Function(r) CStr(report(1).returnSelf()(r, 0))).ToArray())
        CollectionAssert.AreEqual(New Double() {7.5, 8.5, 8}, Enumerable.Range(1, 3).Select(Function(r) CDbl(report(1).returnSelf()(r, 2))).ToArray())
        For Each index In New Integer() {2, 3}
            CollectionAssert.AreEqual(New String() {"C vs A", "C vs B", "A vs B"}, Enumerable.Range(1, 3).Select(Function(r) CStr(report(index).returnSelf()(r, 0))).ToArray())
            Assert.AreEqual(4, report(index).TotalCols)
        Next
    End Sub

    <TestMethod>
    Public Sub MissingBlockUsesAdmittedCountAndOriginalTreatmentIdentities()
        Dim input = Frame()
        input.Rows(1)(1) = SpreadsheetCellValue.BlankCell()
        Dim parsed = PairedBlockInputPolicy.ParseBlocks(input, New SpreadsheetBlockParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip}, {20, 24, 28, 31}, {"A", "B", "C"})
        Assert.IsTrue(parsed.Success)
        CollectionAssert.AreEqual(New Integer() {20, 28, 31}, parsed.Data.Blocks.Select(Function(b) b(0).WorksheetRow).ToArray())
        Dim tables = FriedmanReportPolicy.Create(parsed.Data.Matrix, parsed.Data.Names.ToArray(), 0.05)
        Assert.AreEqual(3, CInt(tables(0).returnSelf()(1, 1)))
        Dim values = tables(1).returnSelf()
        CollectionAssert.AreEqual(New Double() {6, 5.5, 6.5}, Enumerable.Range(1, 3).Select(Function(i) CDbl(values(i, 2))).ToArray())
        For row = 1 To 3
            Assert.AreEqual(CDbl(values(row, 2)), CDbl(values(row, 1)) * 3)
        Next
        Assert.AreEqual(18.0, Enumerable.Range(1, 3).Sum(Function(i) CDbl(values(i, 2))))
    End Sub

    <DataTestMethod>
    <DataRow("error")> <DataRow("nan")> <DataRow("infinity")> <DataRow("boolean")>
    Public Sub InvalidCellsRetainValidationFailureAndNoReportInput(kind As String)
        Dim input = Frame()
        Select Case kind
            Case "error" : input.Rows(1)(1) = SpreadsheetCellValue.ErrorCell("#VALUE!", "15")
            Case "nan" : input.Rows(1)(1) = SpreadsheetCellValue.NumberCell(Double.NaN)
            Case "infinity" : input.Rows(1)(1) = SpreadsheetCellValue.NumberCell(Double.PositiveInfinity)
            Case "boolean" : input.Rows(1)(1) = SpreadsheetCellValue.BooleanCell(True)
        End Select
        Dim parsed = PairedBlockInputPolicy.ParseBlocks(input, New SpreadsheetBlockParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip})
        Assert.IsFalse(parsed.Success)
        Assert.IsNull(parsed.Data)
        Assert.IsTrue(parsed.Validation.Issues.Any(Function(i) i.Code = "blocks.numeric" AndAlso i.WorksheetRow = 21))
    End Sub

    <TestMethod>
    Public Sub NoCompleteBlocksRetainsExistingAdmissionError()
        Dim input = Frame()
        For r = 0 To 3
            input.Rows(r)(0) = SpreadsheetCellValue.BlankCell()
        Next
        Dim parsed = PairedBlockInputPolicy.ParseBlocks(input, New SpreadsheetBlockParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip})
        Assert.IsFalse(parsed.Success)
        Assert.IsNull(parsed.Data)
        Assert.IsTrue(parsed.Validation.Issues.Any(Function(i) i.Code = "blocks.too-few" AndAlso i.Message = "Too few complete blocks."))
    End Sub
End Class
