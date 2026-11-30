Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Text.Json
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.TestSupport
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FriedmanNemenyiReportTests
    <DataTestMethod>
    <DataRow("worked")> <DataRow("untied")> <DataRow("missing")> <DataRow("identical")>
    <DataRow("one")> <DataRow("empty")> <DataRow("nan")>
    Public Sub ExplicitRoutePreservesEveryLegacyCellAndDefaultCallerShape(key As String)
        Dim x = MatrixFor(key), names = CreateTreatmentNames(3)
        Dim legacy = FriedmanReportPolicy.Create(x, names, 0.05)
        Dim enhanced = FriedmanReportPolicy.CreateWithNemenyi(x, names, 0.05)
        Assert.AreEqual(4, legacy.Count)
        Assert.AreEqual(If(key = "one" OrElse key = "empty" OrElse key = "nan", 5, 6), enhanced.Count)
        For index = 0 To 3
            CollectionAssert.AreEqual(Tokens(legacy(index).returnSelf()), Tokens(enhanced(index).returnSelf()))
            CollectionAssert.AreEqual(legacy(index).PvalColumns, enhanced(index).PvalColumns)
            CollectionAssert.AreEqual(legacy(index).PvalCells, enhanced(index).PvalCells)
        Next
        Dim udf = UdfInferencePreparation.BuildFriedmanMcpTables(x, names, 0.05)
        Assert.AreEqual(4, udf.Count)
        CollectionAssert.AreEqual(Tokens(legacy(3).returnSelf()), Tokens(udf(3).returnSelf()))
        If enhanced.Count = 5 Then
            Assert.IsNull(enhanced(4).returnSelf()(10, 1))
            Assert.IsNull(enhanced(4).returnSelf()(11, 1))
            Assert.AreNotEqual("Available", CStr(enhanced(4).returnSelf()(3, 1)))
        End If
    End Sub

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub TypedReportKeepsNumericUnitsOrdinalsAndPvalueMetadata(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim model As New Friedman(FriedmanInputMatrix("four"), {"same", "same", "C", "D"})
            model.compute()
            Dim result = model.Nemenyi(0.05), report = FriedmanNemenyiReport.Create(result)
            Assert.AreEqual(2, report.Count)
            Assert.AreEqual(17, report(0).TotalRows)
            Assert.AreEqual("Available", report(0).returnSelf()(3, 1))
            Assert.AreEqual(12, report(0).returnSelf()(4, 1))
            Assert.AreEqual(4, report(0).returnSelf()(5, 1))
            Assert.IsInstanceOfType(report(0).returnSelf()(11, 1), GetType(Double))
            Assert.AreEqual(result.CriticalDifference.Value, CDbl(report(0).returnSelf()(11, 1)))
            Assert.AreEqual(7, report(1).TotalCols)
            Dim values = report(1).returnSelf()
            Assert.AreEqual("same [1]", values(1, 0))
            Assert.AreEqual("same [2]", values(1, 1))
            Assert.AreEqual("Mean rank i - j", values(0, 2))
            Assert.AreEqual(-1.0, CDbl(values(1, 2)))
            Assert.AreEqual(1.0, CDbl(values(1, 3)))
            Assert.AreEqual("Do not reject", values(1, 6))
            Assert.AreEqual("Reject", values(3, 6))
            CollectionAssert.AreEqual(New Integer() {6}, report(1).PvalColumns)
            Dim request = ResultTableWriteRequestFactory.Create(report(1).ToOutputModel(), New PValuePresentationSettings(), 0.05, New SpreadsheetOutputTarget())
            Using json = JsonDocument.Parse(JsonSerializer.Serialize(request))
                Assert.AreEqual(JsonValueKind.Number, json.RootElement.GetProperty("Values")(1)(5).ValueKind)
                Assert.AreEqual(result.Comparisons(0).AdjustedPValue, json.RootElement.GetProperty("Values")(1)(5).GetDouble())
            End Using
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub MissingBlockAdmissionUsesSameRanksCountsAndDiagnostics()
        Dim x = MatrixFor("worked")
        Dim input As New SpreadsheetRangeData With {.RowCount = 4, .ColumnCount = 3, .StartRow = 20}
        For r = 0 To 3
            Dim rowIndex = r
            input.Rows.Add(Enumerable.Range(0, 3).Select(Function(c) SpreadsheetCellValue.NumberCell(x(rowIndex, c))).ToList())
        Next
        input.Rows(1)(1) = SpreadsheetCellValue.BlankCell()
        Dim parsed = PairedBlockInputPolicy.ParseBlocks(input, New SpreadsheetBlockParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip}, {20, 24, 28, 31}, {"A", "B", "C"})
        Assert.IsTrue(parsed.Success)
        Dim model As New Friedman(parsed.Data.Matrix, parsed.Data.Names.ToArray())
        model.compute()
        Dim result = model.Nemenyi()
        Assert.AreEqual(3, result.BlockCount)
        CollectionAssert.AreEqual(New Double() {6, 5.5, 6.5}, result.Treatments.Select(Function(t) t.SumRank).ToArray())
        Assert.AreEqual(3, FriedmanNemenyiReport.Create(result)(1).TotalRows - 1)
        Assert.IsTrue(result.HasTies.Value)
    End Sub

    <TestMethod>
    Public Sub NoInformationRetainsDefinedCDAndPoneWithoutClaimingValidOmnibus()
        Dim report = FriedmanReportPolicy.CreateWithNemenyi(FriedmanInputMatrix("identical"), CreateTreatmentNames(3), 0.05)
        Assert.AreEqual(6, report.Count)
        Assert.AreEqual(False, report(4).returnSelf()(14, 1))
        Assert.AreEqual(True, report(4).returnSelf()(13, 1))
        For row = 1 To 3
            Assert.AreEqual(1.0, CDbl(report(5).returnSelf()(row, 5)))
            Assert.AreEqual("Do not reject", report(5).returnSelf()(row, 6))
        Next
    End Sub
End Class
