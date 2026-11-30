Option Explicit On
Option Strict On
Imports BESHStatNG.Core.parametric
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.WorksheetFunctions
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PairedDifferencePlotAdapterTests
    Private Shared Function Admitted(Optional swap As Boolean = False) As TwoGroupsPairedData
        Dim values As Object(,) = {{10, 7}, {20, Nothing}, {Nothing, 32}, {40, 42}, {50, 45}, {60, 58}}
        If swap Then
            For row = 0 To values.GetLength(0) - 1
                Dim first = values(row, 0) : values(row, 0) = values(row, 1) : values(row, 1) = first
            Next
        End If
        Dim imported As New DataObj
        imported.DataImportRawMatrix(values, If(swap, {"After", "Before"}, {"Before", "After"}), firstSourceRow:=21)
        Dim errorText As String = "", result = WindowsPairedInputAdapter.SelectPairs(imported, errorText)
        Assert.AreEqual("", errorText) : Return result
    End Function

    Private Shared Function Tokens(table As Object(,)) As String()
        Return table.Cast(Of Object)().Select(Function(value) If(value Is Nothing, "Nothing",
            value.GetType().FullName & ":" & If(TypeOf value Is Double, BitConverter.DoubleToInt64Bits(Convert.ToDouble(value)).ToString(CultureInfo.InvariantCulture),
            Convert.ToString(value, CultureInfo.InvariantCulture)))).ToArray()
    End Function

    Private Shared Sub SameTable(expected As ResultTable, actual As ResultTable)
        Assert.AreEqual(expected.TotalRows, actual.TotalRows) : Assert.AreEqual(expected.TotalCols, actual.TotalCols)
        CollectionAssert.AreEqual(Tokens(expected.returnSelf()), Tokens(actual.returnSelf()))
        CollectionAssert.AreEqual(expected.PvalColumns, actual.PvalColumns)
        CollectionAssert.AreEqual(expected.PvalCells.ToArray(), actual.PvalCells.ToArray())
        Assert.AreEqual(expected.HeadersTopCount, actual.HeadersTopCount)
        Assert.AreEqual(expected.HeadersLeftCount, actual.HeadersLeftCount)
    End Sub

    <DataTestMethod> <DataRow(False, False)> <DataRow(False, True)> <DataRow(True, False)> <DataRow(True, True)>
    Public Sub ShippingPreparationPreservesOriginalReportWithIndependentPlotAndDescriptiveOptions(plotRequested As Boolean, descriptive As Boolean)
        Dim data = Admitted(), original As New Global.BESHStatNG.Core.parametric.PairedTtest(data.X, {data.name1, data.name2})
        Dim inference = original.compute(), expected = original.wrapResults()
        Dim form As New UiTwoInputRefedits("Paired T-test", HelpTopic.PairedSingleSampleTTests)
        Try
            Dim describe As Func(Of TwoGroupsPairedData, Double(), ResultTable) = Nothing
            If descriptive Then
                expected.Add(form.ComputeDescriptiveStatistics(data, DirectCast(original.Differences.Clone(), Double())))
                describe = Function(input, differences) form.ComputeDescriptiveStatistics(input, differences)
            End If
            Dim prepared = WindowsPairedTtest.Prepare(data, plotRequested, describe)
            CollectionAssert.AreEqual(New Double() {3, -2, 5, 2}, prepared.Differences)
            Assert.AreEqual(expected.Count, prepared.Tables.Count)
            For index = 0 To expected.Count - 1 : SameTable(expected(index), prepared.Tables(index)) : Next
            Assert.AreEqual(1.3587324409735149R, inference.TestStatistics1, 0.000000000000002R)
            Assert.AreEqual(0.26736716820732687R, inference.Pvalue, 0.000000000000002R)
            Assert.AreEqual(7, prepared.Tables(0).PvalCells(0).BodyRow) : Assert.AreEqual(2, prepared.Tables(0).PvalCells(0).BodyColumn)
            If plotRequested Then
                Assert.IsTrue(prepared.Plot.Available, prepared.Plot.Diagnostic)
                CollectionAssert.AreEqual(New Integer() {21, 24, 25, 26}, prepared.Plot.SourceRows)
                CollectionAssert.AreEqual(New Double() {3, -2, 5, 2}, prepared.Plot.Series.Groups(0).Aggregate.RawValues)
                Assert.AreEqual(0.0R, prepared.Plot.Series.Groups(0).Aggregate.LQuartile)
                Assert.AreEqual(2.5R, prepared.Plot.Series.Groups(0).Aggregate.Median)
                Assert.AreEqual(4.0R, prepared.Plot.Series.Groups(0).Aggregate.UQuartile)
                Dim box = WindowsPairedPlotOutput.CreateBox(prepared.Plot, Nothing)
                CollectionAssert.AreEqual(New Double() {0}, box.Q1)
                CollectionAssert.AreEqual(New Double() {2.5}, box.Medians)
                CollectionAssert.AreEqual(New Double() {4}, box.Q3)
                Assert.IsTrue(box.ShowZeroReference)
                Assert.AreSame(prepared.Plot.Axis, box.AxisOverride)
            Else
                Assert.IsNull(prepared.Plot)
            End If
            Dim capture = Environment.GetEnvironmentVariable("BESH_INPUT_CHART_CAPTURE")
            If Not String.IsNullOrWhiteSpace(capture) Then Directory.CreateDirectory(capture)
        If Not String.IsNullOrWhiteSpace(capture) Then File.WriteAllLines(Path.Combine(capture, "paired-report-plot-" & plotRequested & "-descriptive-" & descriptive & ".txt"), prepared.Tables.SelectMany(Function(table) Tokens(table.returnSelf())))
        Finally
            form.Dispose()
        End Try
    End Sub

    <TestMethod>
    Public Sub SwappedInputsReverseIndividualDifferencesAndTWhilePreservingPAndRows()
        Dim first = WindowsPairedTtest.Prepare(Admitted(), True), swapped = WindowsPairedTtest.Prepare(Admitted(True), True)
        CollectionAssert.AreEqual(New Double() {-3, 2, -5, -2}, swapped.Differences)
        CollectionAssert.AreEqual(first.Plot.SourceRows, swapped.Plot.SourceRows)
        Dim a = first.Tables(0).returnSelf(), b = swapped.Tables(0).returnSelf()
        Assert.AreEqual(-CDbl(a(6, 1)), CDbl(b(6, 1)))
        Assert.AreEqual(CDbl(a(7, 1)), CDbl(b(7, 1)))
        Assert.AreEqual("Difference: After - Before", swapped.Plot.Label)
    End Sub

    <TestMethod>
    Public Sub PairedSpillRetainsExactOriginalNumericTypesCellsAndFormat()
        Dim data = Admitted(), prepared = WindowsPairedTtest.Prepare(data, True)
        Dim x As Object(,) = {{10}, {20}, {Nothing}, {40}, {50}, {60}}, y As Object(,) = {{7}, {Nothing}, {32}, {42}, {45}, {58}}
        Dim expected = UdfOutputTables.PrepareResultTableForUdf(prepared.Tables(0))
        Dim actual = DirectCast(ParametricUDFs.TTEST_PAIRED(x, y, "Before,After"), Object(,))
        CollectionAssert.AreEqual(Tokens(expected), Tokens(actual))
    End Sub

    <TestMethod>
    Public Sub PlotSnapshotSurvivesDescriptiveSortingAndDoesNotMutateTestInput()
        Dim data = Admitted(), before = DirectCast(data.X.Clone(), Double(,))
        Dim prepared = WindowsPairedTtest.Prepare(data, True, Function(input, differences)
            Array.Sort(differences)
            Return New ResultTable()
        End Function)
        CollectionAssert.AreEqual(before, data.X)
        CollectionAssert.AreEqual(New Double() {3, -2, 5, 2}, prepared.Differences)
        CollectionAssert.AreEqual(prepared.Differences, prepared.Plot.Differences)
        Dim copy = prepared.Differences : copy(0) = 900
        Assert.AreEqual(3.0R, prepared.Differences(0))
    End Sub

    <TestMethod>
    Public Sub ConstantSmallAndExtremeInputsRetainActualLegacyInferenceOrFailure()
        Dim captures As New List(Of String)
        For Each values In {New Double() {0, 0, 0}, New Double() {3, 3, 3}, New Double() {2}, New Double() {1, 2}, New Double() {-Double.MaxValue, Double.MaxValue}}
            Dim matrix(values.Length - 1, 1) As Double
            For row = 0 To values.Length - 1 : matrix(row, 0) = values(row) : Next
            Dim data As New TwoGroupsPairedData With {.X = matrix, .name1 = "First", .name2 = "Second"}
            Dim expected As List(Of ResultTable) = Nothing, originalFault As Exception = Nothing
            Try
                Dim original As New Global.BESHStatNG.Core.parametric.PairedTtest(matrix, {data.name1, data.name2})
                original.compute() : expected = original.wrapResults()
            Catch failure As Exception
                originalFault = failure
            End Try
            Dim prepared As WindowsPreparedPairedTtest = Nothing, actualFault As Exception = Nothing
            Try
                prepared = WindowsPairedTtest.Prepare(data, True)
            Catch failure As Exception
                actualFault = failure
            End Try
            If originalFault IsNot Nothing Then
                Assert.IsNotNull(actualFault) : Assert.AreEqual(originalFault.GetType(), actualFault.GetType())
                captures.Add("n=" & values.Length & "; inference=" & originalFault.GetType().Name)
            Else
                Assert.IsNull(actualFault)
                SameTable(expected(0), prepared.Tables(0))
                CollectionAssert.AreEqual(values, prepared.Differences)
                captures.Add("n=" & values.Length & "; plot=" & prepared.Plot.Available & "; " & prepared.Plot.Diagnostic)
                captures.AddRange(Tokens(prepared.Tables(0).returnSelf()))
            End If
        Next
        Dim capture = Environment.GetEnvironmentVariable("BESH_INPUT_CHART_CAPTURE")
        If Not String.IsNullOrWhiteSpace(capture) Then Directory.CreateDirectory(capture)
        If Not String.IsNullOrWhiteSpace(capture) Then File.WriteAllLines(Path.Combine(capture, "paired-degenerate-baseline.txt"), captures)
    End Sub

    Private Class OwnedBox
        Friend Deletes As Integer
        Friend Width As Double = 500
        Friend Height As Double = 300
    End Class

    <DataTestMethod> <DataRow("none")> <DataRow("initialize")> <DataRow("dimensions")> <DataRow("cleanup")>
    Public Sub StandardBoxAllocationIdentityIsCapturedBeforeFaultAndCleanupIsAccurate(mode As String)
        Dim owned As New OwnedBox, existing As New OwnedBox, notices = 0
        Dim run As Func(Of OwnedBox) = Function() WindowsPairedPlotOutput.CreateOwned(Of OwnedBox)(Sub(capture)
            capture(owned)
            If mode = "initialize" OrElse mode = "cleanup" Then Throw New InvalidOperationException("initialization")
        End Sub, Sub(item)
            Assert.AreSame(owned, item)
            If mode = "dimensions" Then Throw New InvalidOperationException("dimensions")
        End Sub, Sub(item)
            Assert.AreSame(owned, item) : item.Deletes += 1
            If mode = "cleanup" Then Throw New InvalidOperationException("cleanup")
        End Sub, Sub(failure) notices += 1)
        If mode = "none" Then
            Assert.AreSame(owned, run()) : Assert.AreEqual(0, owned.Deletes)
        ElseIf mode = "cleanup" Then
            Dim failure = Assert.ThrowsException(Of AggregateException)(Sub() run())
            StringAssert.Contains(failure.Message, "cleanup is incomplete")
            Dim wrapped As New InvalidOperationException("paired difference: chart creation failed.", failure)
            StringAssert.Contains(WindowsPairedPlotOutput.DiagnosticDetails(wrapped), "cleanup is incomplete")
            StringAssert.Contains(WindowsPairedPlotOutput.DiagnosticDetails(wrapped), "cleanup")
            Assert.AreEqual(1, notices)
        Else
            Assert.ThrowsException(Of InvalidOperationException)(Sub() run())
        End If
        Assert.AreEqual(If(mode = "none", 0, 1), owned.Deletes)
        Assert.AreEqual(0, existing.Deletes)
    End Sub

    <DataTestMethod> <DataRow("success")> <DataRow("decline")> <DataRow("unavailable")> <DataRow("write")> <DataRow("move")> <DataRow("cleanup")>
    Public Sub PairedChartTransactionReusesConsentCreateWriteMoveAndOwnedCleanup(mode As String)
        Dim plot = WindowsPairedTtest.Prepare(Admitted(), True).Plot
        Dim events As New List(Of String), owned As New OwnedBox, notices = 0, finalLeft = 99.0R
        Dim run As System.Action = Sub() OwnedStatisticalPlotOutput.ExecuteSingle(plot, "paired difference", Function(item) mode <> "unavailable",
            Function(item) "synthetic unavailable", Function() mode <> "decline",
            Function(item, index)
                Assert.AreSame(plot, item) : events.Add("create") : Return owned
            End Function,
            Sub()
                events.Add("write") : finalLeft = 777.0R
                If mode = "write" Then Throw New InvalidOperationException("write")
            End Sub,
            Function() 1000.0R,
            Function(item, top)
                Assert.AreSame(owned, item) : Assert.AreEqual(1024.0R, top)
                Assert.AreEqual(777.0R, finalLeft) : events.Add("move")
                If mode = "move" OrElse mode = "cleanup" Then Throw New InvalidOperationException("move")
                Return top + item.Height
            End Function,
            Sub(item)
                item.Deletes += 1
                If mode = "cleanup" Then Throw New InvalidOperationException("cleanup")
            End Sub, Sub() Return, Sub(failure) notices += 1)
        If mode = "write" Then
            Assert.ThrowsException(Of InvalidOperationException)(run)
        Else
            run()
        End If
        CollectionAssert.AreEqual(If(mode = "decline", New String() {}, If(mode = "unavailable", {"write"}, If(mode = "write", {"create", "write"}, {"create", "write", "move"}))), events.ToArray())
        Assert.AreEqual(If(mode = "write" OrElse mode = "move" OrElse mode = "cleanup", 1, 0), owned.Deletes)
        Assert.AreEqual(If(mode = "unavailable" OrElse mode = "move" OrElse mode = "cleanup", 1, 0), notices)
    End Sub
End Class
