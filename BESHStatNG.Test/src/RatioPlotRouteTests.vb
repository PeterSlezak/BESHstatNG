Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class RatioPlotRouteTests
    Private Shared Function Imported(raw As Object(,)) As DataObj
        Dim result As New DataObj
        result.DataImportRawMatrix(raw, {"First column", "Second column"}, firstSourceRow:=20)
        Return result
    End Function

    Private Shared Sub SameReport(expected As ContingencyReportResult, actual As ContingencyReportResult)
        Assert.AreEqual(expected.Success, actual.Success)
        Assert.AreEqual(expected.Tables.Count, actual.Tables.Count)
        For index = 0 To expected.Tables.Count - 1
            CollectionAssert.AreEqual(expected.Tables(index).Header, actual.Tables(index).Header)
            Dim left = expected.Tables(index).Body.Cast(Of Object)().ToArray()
            Dim right = actual.Tables(index).Body.Cast(Of Object)().ToArray()
            CollectionAssert.AreEqual(left, right)
            For cell = 0 To left.Length - 1
                If TypeOf left(cell) Is Double Then
                    Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(left(cell))), BitConverter.DoubleToInt64Bits(CDbl(right(cell))))
                End If
                If left(cell) IsNot Nothing Then Assert.AreEqual(left(cell).GetType(), right(cell).GetType())
            Next
        Next
        Assert.AreEqual(expected.Metrics.Count, actual.Metrics.Count)
    End Sub

    <DataTestMethod>
    <DataRow(False, False, 0.05)> <DataRow(True, False, 0.05)> <DataRow(False, True, 0.05)>
    <DataRow(True, True, 0.05)> <DataRow(True, True, 0.01)>
    Public Sub ActualWorksheetAndDialogPreparationPreserveReportAndSelectedPlotOrder(odds As Boolean, risk As Boolean, alpha As Double)
        Dim options As New TwoByTwoReportOptions With {.Alpha = alpha, .Fisher = True, .ChiSquare = True, .Association = True,
            .Liddell = True, .OddsRatio = odds, .RiskRatio = risk}
        Dim imported = RatioPlotRouteTests.Imported(New Object(,) {{12, 8}, {6, 14}})
        Dim sheet = Ui82x2.PrepareRatioReport(imported, 999, 999, 999, 999, options, True)
        Dim dialog = Ui82x2.PrepareRatioReport(Nothing, 12, 8, 6, 14, options, False)
        Dim direct = WindowsContingencyInputAdapter.AnalyzeDialog(12, 8, 6, 14, options)
        Assert.IsTrue(sheet.Success)
        SameReport(direct, sheet) : SameReport(direct, dialog)
        CollectionAssert.AreEqual({12, 8, 6, 14}, sheet.Input.CoreCounts.Cast(Of Integer)().ToArray())
        CollectionAssert.AreEqual({20, 20, 21, 21}, sheet.Input.Sources.Select(Function(item) item.WorksheetRow).ToArray())
        Assert.IsTrue(sheet.Input.Sources.All(Function(item) item.WorksheetColumn = 0), "The importer supplies no physical column sidecar; do not invent one.")
        Dim plots = Ui82x2.PrepareRatioPlots(sheet, options)
        Dim keys = If(odds AndAlso risk, {"odds-ratio", "risk-ratio"}, If(odds, {"odds-ratio"}, If(risk, {"risk-ratio"}, Array.Empty(Of String)())))
        CollectionAssert.AreEqual(keys, plots.Select(Function(item) item.Key).ToArray())
        SameReport(direct, sheet)
        For Each plot In plots
            Assert.IsTrue(plot.Available, plot.Diagnostic)
            Assert.IsTrue(plot.Logarithmic)
            Assert.IsTrue(plot.XMinimum <= 1 AndAlso plot.XMaximum >= 1)
            Assert.IsTrue(plot.Series.Any(Function(item) item.Name = "Null ratio = 1"))
            For Each interval In sheet.Intervals.Where(Function(item) If(plot.Key = "odds-ratio", item.Id.StartsWith("or.", StringComparison.Ordinal), item.Id = "rr"))
                Assert.AreEqual(alpha, interval.Alpha)
                Assert.AreEqual(If(interval.Id = "rr", 11.0R / 6.0R, 3.5R), interval.Estimate)
                Dim marker = plot.Series.Single(Function(item) item.Markers AndAlso item.Labels.Any(Function(label) label.Contains(interval.Label)))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.Estimate), BitConverter.DoubleToInt64Bits(marker.XValues(0)))
                Dim line = plot.Series.Single(Function(item) item.Connect AndAlso item.Name.StartsWith(marker.Name.Substring(0, marker.Name.Length - " estimate".Length), StringComparison.Ordinal))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.LowerLimit), BitConverter.DoubleToInt64Bits(line.XValues(0)))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.UpperLimit), BitConverter.DoubleToInt64Bits(line.XValues(3)))
            Next
        Next
        imported.CoreTable.ObjectMatrix(0, 0) = 999
        Assert.AreEqual(12, sheet.Input.CoreCounts(0, 0), "Prepared report and plot share the immutable admitted count snapshot.")
    End Sub

    <DataTestMethod> <DataRow("fraction")> <DataRow("missing")> <DataRow("shape")>
    Public Sub InvalidWorksheetDoesNotFallBackToDialogCountsOrProducePlots(kind As String)
        Dim raw As Object(,) = {{12, 8}, {6, 14}}
        If kind = "fraction" Then raw(0, 0) = 1.5
        If kind = "missing" Then raw(0, 0) = Nothing
        If kind = "shape" Then raw = New Object(,) {{12, 8}, {6, 14}, {1, 2}}
        Dim options As New TwoByTwoReportOptions With {.OddsRatio = True, .RiskRatio = True}
        Dim report = Ui82x2.PrepareRatioReport(Imported(raw), 12, 8, 6, 14, options, True)
        Assert.IsFalse(report.Success)
        Assert.AreEqual(0, report.Tables.Count)
        Assert.AreEqual(0, Ui82x2.PrepareRatioPlots(report, options).Count)
    End Sub

    <TestMethod>
    Public Sub ZeroCellUnavailablePlotPreservesExactReportWithoutAContinuityCorrection()
        Dim options As New TwoByTwoReportOptions With {.OddsRatio = True, .RiskRatio = True}
        Dim report = Ui82x2.PrepareRatioReport(Nothing, 0, 8, 6, 14, options, False)
        Dim expected = WindowsContingencyInputAdapter.AnalyzeDialog(0, 8, 6, 14, options)
        Assert.IsTrue(report.Success)
        Dim plots = Ui82x2.PrepareRatioPlots(report, options)
        SameReport(expected, report)
        Assert.AreEqual(0, report.Input.CoreCounts(0, 0))
        Assert.AreEqual(2, plots.Count)
        Assert.IsTrue(plots.All(Function(item) Not item.Available))
        Assert.IsTrue(plots.All(Function(item) item.Diagnostic.Length > 0 AndAlso item.Series.Count = 0))
    End Sub

    <TestMethod>
    Public Sub ShippingSelectedRouteCallsActualProducerProjectionAndOwnedOutput()
        Dim route = GetType(Ui82x2).GetMethod("RunRatioPlots", BindingFlags.NonPublic Or BindingFlags.Instance)
        Assert.IsNotNull(route)
        Dim entry = GetType(Ui82x2).GetMethod("btCompute_Click", BindingFlags.NonPublic Or BindingFlags.Instance)
        AssertCalls(entry, GetType(Ui82x2).Assembly.GetType("BESHStatNG.WindowsWorksheetIo", throwOnError:=True), "BeginCommand")
        AssertCalls(entry, GetType(Ui82x2), "ExecuteWorksheetAnalysis")
        AssertCalls(GetType(Ui82x2).GetMethod("ExecuteWorksheetAnalysis", BindingFlags.NonPublic Or BindingFlags.Instance),
                    GetType(Ui82x2), "RunRatioPlots")
        AssertCalls(route, GetType(Ui82x2), "PrepareRatioReport")
        AssertCalls(route, GetType(Ui82x2), "PrepareRatioPlots")
        AssertCalls(route, GetType(WindowsContingencyPlotOutput), "Execute")
        AssertCalls(GetType(Ui82x2).GetMethod("PrepareRatioReport", BindingFlags.NonPublic Or BindingFlags.Static), GetType(WindowsContingencyInputAdapter), "AnalyzeDialog")
        ' Prospective shared-preparation route; original direct-call assertion is retained in the source-lineage record.
        AssertCalls(GetType(Ui82x2).GetMethod("PrepareRatioReport", BindingFlags.NonPublic Or BindingFlags.Static), GetType(WindowsContingencyInputAdapter), "PrepareWorksheet")
        AssertCalls(GetType(Ui82x2).GetMethod("PrepareRatioReport", BindingFlags.NonPublic Or BindingFlags.Static), GetType(WindowsContingencyInputAdapter), "AnalyzePrepared")
        AssertCalls(GetType(WindowsContingencyInputAdapter).GetMethod("AnalyzePrepared"), GetType(CategoricalReportPreparation), "TwoByTwo")
        AssertCalls(GetType(CategoricalReportPreparation).GetMethod("TwoByTwo"), GetType(ContingencyReportPolicy), "TwoByTwo")
    End Sub

    Private Shared Sub AssertCalls(method As MethodInfo, owner As Type, name As String)
        Dim bytes = method.GetMethodBody().GetILAsByteArray(), found = False
        For index = 0 To bytes.Length - 5
            If bytes(index) <> &H28 AndAlso bytes(index) <> &H6F Then Continue For
            Try
                Dim called = method.Module.ResolveMethod(BitConverter.ToInt32(bytes, index + 1))
                If called.DeclaringType Is owner AndAlso called.Name = name Then found = True
            Catch ex As ArgumentException
            End Try
        Next
        Assert.IsTrue(found, owner.Name & "." & name & " must be used by the shipping route.")
    End Sub
End Class
