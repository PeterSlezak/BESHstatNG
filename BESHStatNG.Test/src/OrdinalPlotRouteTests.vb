Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports System.Threading
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class OrdinalPlotRouteTests
    Private Shared Function Imported(raw As Object(,)) As DataObj
        Dim names = Enumerable.Range(1, raw.GetLength(1)).Select(Function(index) "Column " & index).ToArray()
        Dim result As New DataObj
        result.DataImportRawMatrix(raw, names, firstSourceRow:=37)
        Return result
    End Function

    Private Shared Sub SameTables(expected As ContingencyReportResult, actual As ContingencyReportResult)
        Assert.AreEqual(expected.Success, actual.Success)
        Assert.AreEqual(expected.Tables.Count, actual.Tables.Count)
        For index = 0 To expected.Tables.Count - 1
            CollectionAssert.AreEqual(expected.Tables(index).Header, actual.Tables(index).Header)
            Dim left = expected.Tables(index).Body.Cast(Of Object)().ToArray()
            Dim right = actual.Tables(index).Body.Cast(Of Object)().ToArray()
            CollectionAssert.AreEqual(left, right)
            For cell = 0 To left.Length - 1
                If left(cell) IsNot Nothing Then Assert.AreEqual(left(cell).GetType(), right(cell).GetType())
                If TypeOf left(cell) Is Double Then Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(left(cell))), BitConverter.DoubleToInt64Bits(CDbl(right(cell))))
            Next
        Next
    End Sub

    <DataTestMethod>
    <DataRow("", 0.05, False)> <DataRow("sk-SK", 0.01, False)>
    <DataRow("", 0.01, True)> <DataRow("sk-SK", 0.05, True)>
    Public Sub ActualOrdinalProducerUsesSameRawIntervalsAndPreservesLegacyCulture(culture As String, alpha As Double, rectangular As Boolean)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim raw As Object(,) = If(rectangular, New Object(,) {{9, 3, 1, 0}, {2, 8, 4, 1}, {0, 2, 6, 10}},
                New Object(,) {{9, 3, 1}, {2, 8, 4}, {0, 2, 10}})
            Dim options As New RxCReportOptions With {.Alpha = alpha, .Ordinal = True, .Nominal = True, .Trend = True}
            Dim imported = OrdinalPlotRouteTests.Imported(raw)
            Dim report = Ui0OneRefeditMulticol.PrepareOrdinalReport(imported, options)
            Dim direct = WindowsContingencyInputAdapter.AnalyzeRxC(imported, options)
            Assert.IsTrue(report.Success)
            SameTables(direct, report)
            Assert.AreEqual(4, report.Intervals.Count)
            Dim plots = Ui0OneRefeditMulticol.PrepareOrdinalPlots(report)
            CollectionAssert.AreEqual({"ordinal.tau-b", "ordinal.tau-c", "ordinal.gamma", "ordinal.somers"}, plots.Select(Function(item) item.Key).ToArray())
            Dim legacy = report.Tables.Single(Function(table) table.Header(0) = "Measures of Ordinal Association").Body
            For index = 0 To report.Intervals.Count - 1
                Dim interval = report.Intervals(index), plot = plots(index)
                Assert.AreEqual(interval.Id, plot.Key)
                Assert.IsTrue(plot.Available, plot.Diagnostic)
                Assert.IsFalse(plot.Logarithmic)
                Assert.AreEqual(alpha, interval.Alpha)
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(legacy(index * 4, 1))), BitConverter.DoubleToInt64Bits(interval.Estimate))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(legacy(index * 4 + 1, 1))), BitConverter.DoubleToInt64Bits(interval.StandardError.Value))
                Dim marker = plot.Series.Single(Function(item) item.Markers)
                Dim line = plot.Series.Single(Function(item) item.Name.EndsWith(" interval", StringComparison.Ordinal))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.Estimate), BitConverter.DoubleToInt64Bits(marker.XValues(0)))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.LowerLimit), BitConverter.DoubleToInt64Bits(line.XValues(0)))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.UpperLimit), BitConverter.DoubleToInt64Bits(line.XValues(3)))
                Assert.IsTrue(plot.XMinimum <= -1 AndAlso plot.XMaximum >= 1)
                Assert.IsTrue(plot.XMinimum <= interval.LowerLimit AndAlso plot.XMaximum >= interval.UpperLimit)
                Assert.AreEqual(plots(0).XMinimum, plot.XMinimum) : Assert.AreEqual(plots(0).XMaximum, plot.XMaximum)
                Assert.IsTrue(plot.Series.Any(Function(item) item.Name = "Null association = 0"))
            Next
            StringAssert.Contains(plots(3).Title, "columns as dependent")
            CollectionAssert.AreEqual(Enumerable.Range(37, raw.GetLength(0)).SelectMany(Function(row) Enumerable.Repeat(row, raw.GetLength(1))).ToArray(),
                report.Input.Sources.Select(Function(source) source.WorksheetRow).ToArray())
            Assert.IsTrue(report.Input.Sources.All(Function(source) source.WorksheetColumn = 0))
            SameTables(direct, report)
            imported.CoreTable.ObjectMatrix(0, 0) = 999
            Assert.AreEqual(9, report.Input.CoreCounts(0, 0))
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub UnselectedOrdinalLeavesOtherOptionsAndTablesWithoutPlots()
        Dim imported = OrdinalPlotRouteTests.Imported(New Object(,) {{9, 3, 1}, {2, 8, 4}, {0, 2, 10}})
        Dim options As New RxCReportOptions With {.Nominal = True, .Ordinal = False, .Trend = True}
        Dim report = Ui0OneRefeditMulticol.PrepareOrdinalReport(imported, options)
        Assert.IsTrue(report.Success)
        SameTables(WindowsContingencyInputAdapter.AnalyzeRxC(imported, options), report)
        Assert.AreEqual(0, report.Intervals.Count)
        Assert.AreEqual(0, Ui0OneRefeditMulticol.PrepareOrdinalPlots(report).Count)
    End Sub

    <DataTestMethod> <DataRow("fraction")> <DataRow("missing")> <DataRow("negative")>
    Public Sub InvalidAdmissionHasNoPreparedPlotOrInventedCount(kind As String)
        Dim raw As Object(,) = {{9, 3, 1}, {2, 8, 4}, {0, 2, 10}}
        Select Case kind
            Case "fraction" : raw(0, 0) = 1.5
            Case "missing" : raw(1, 1) = Nothing
            Case "negative" : raw(2, 1) = -1
        End Select
        Dim report = Ui0OneRefeditMulticol.PrepareOrdinalReport(Imported(raw), New RxCReportOptions With {.Ordinal = True})
        Assert.IsFalse(report.Success)
        Assert.AreEqual(0, Ui0OneRefeditMulticol.PrepareOrdinalPlots(report).Count)
    End Sub

    <TestMethod>
    Public Sub UnavailableMeasureDoesNotSuppressOtherStoredMeasuresOrAlterReport()
        Dim options As New RxCReportOptions With {.Ordinal = True}
        Dim report = Ui0OneRefeditMulticol.PrepareOrdinalReport(Imported(New Object(,) {{9, 3, 1}, {2, 8, 4}, {0, 2, 10}}), options)
        Dim stored = report.Intervals.ToArray()
        stored(1) = New ConfidenceIntervalSnapshot(stored(1).Id, stored(1).Label, Double.NaN, Double.NaN, Double.NaN,
            stored(1).Alpha, diagnostic:="Synthetic unavailable measure; no replacement calculation.", available:=False)
        Dim preparedPartial As New ContingencyReportResult(report.Tables, report.Validation.Issues, report.Metrics, stored, report.Input)
        Dim plots = Ui0OneRefeditMulticol.PrepareOrdinalPlots(preparedPartial)
        SameTables(report, preparedPartial)
        Assert.AreEqual(4, plots.Count)
        Assert.IsFalse(plots(1).Available)
        Assert.AreEqual(0, plots(1).Series.Count)
        Assert.IsTrue(plots.Where(Function(item, index) index <> 1).All(Function(item) item.Available))
        StringAssert.Contains(plots(1).Diagnostic, "unavailable")
    End Sub

    <TestMethod>
    Public Sub ShippingSelectedRouteCallsActualReportAndOwnedOutputWithoutRefitting()
        Dim dispatch = GetType(Ui0OneRefeditMulticol).GetMethod("RunRxC", BindingFlags.NonPublic Or BindingFlags.Instance)
        Assert.IsNotNull(dispatch)
        AssertCalls(dispatch, GetType(Ui0OneRefeditMulticol), "RunOrdinalPlots")
        Dim method = GetType(Ui0OneRefeditMulticol).GetMethod("RunOrdinalPlots", BindingFlags.NonPublic Or BindingFlags.Instance)
        Assert.IsNotNull(method)
        AssertCalls(method, GetType(Ui0OneRefeditMulticol), "PrepareOrdinalReport")
        AssertCalls(method, GetType(Ui0OneRefeditMulticol), "PrepareOrdinalPlots")
        AssertCalls(method, GetType(WindowsContingencyPlotOutput), "Execute")
        AssertCalls(GetType(Ui0OneRefeditMulticol).GetMethod("PrepareOrdinalReport", BindingFlags.NonPublic Or BindingFlags.Static), GetType(WindowsContingencyInputAdapter), "AnalyzeRxC")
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
