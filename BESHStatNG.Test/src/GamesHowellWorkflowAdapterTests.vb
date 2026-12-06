Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.WorksheetFunctions
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class GamesHowellWorkflowAdapterTests
    Private Shared Function VisibleReader(wide As Boolean) As DunnettInputFollowupTests.GridReader
        Dim reader As New DunnettInputFollowupTests.GridReader
        Dim names = GamesHowellWorkflowTests.VisibleNames(), groups = GamesHowellWorkflowTests.VisibleGroups()
        If wide Then
            For group = 0 To groups.Length - 1
                reader.Put(1, 10 + group, names(group))
                For observation = 0 To groups(group).Length - 1
                    reader.Put(observation + 2, 10 + group, groups(group)(observation))
                Next
            Next
        Else
            reader.Put(1, 5, "unselected outer identity")
            reader.Put(1, 6, "subgroup")
            reader.Put(1, 7, "result")
            Dim seen(groups.Length - 1) As Integer, sequence = GamesHowellWorkflowTests.VisibleGroupSequence()
            For row = 0 To sequence.Length - 1
                Dim group = sequence(row)
                reader.Put(row + 2, 5, "excluded outer")
                reader.Put(row + 2, 6, names(group))
                reader.Put(row + 2, 7, groups(group)(seen(group)))
                seen(group) += 1
            Next
        End If
        Return reader
    End Function

    Private Shared Function FullOptions(alpha As Double) As AnovaGroupedWorkflowOptions
        Return New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, alpha,
            welch:=True, lsd:=True, bonferroni:=True, tukey:=True, gamesHowell:=True,
            homogeneity:=HomogeneityMethods.All, descriptive:=True, boxSummary:=True)
    End Function

    <DataTestMethod> <DataRow(0.05)> <DataRow(0.03)>
    Public Sub ActualFormWholeBoundedAndWideInputsProduceAllVisibleGamesHowellPairs(alpha As Double)
        Dim reference As AnovaGroupedWorkflowResult = Nothing
        Dim referenceSupplements As List(Of ResultTable) = Nothing
        For Each layout In {"whole", "bounded", "wide"}
            Dim wide = layout = "wide", reader = VisibleReader(wide), message = ""
            Using form As New UibyID(HelpTopic.OneWayANOVA)
                form.GroupedRangeReader = reader
                form.optByColumn.Checked = wide
                form.optByID.Checked = Not wide
                form.RefEdit1.txtAddress.Text = If(layout = "bounded", "'Sheet9'!F1:F37", "'Sheet9'!$F:$F")
                form.RefEdit2.txtAddress.Text = If(wide, "'Sheet9'!J1:O8",
                    If(layout = "bounded", "'Sheet9'!G1:G37", "'Sheet9'!$G:$G"))
                Dim data = form.getDataMultipleGroups(message)
                Assert.IsNotNull(data, message)
                CollectionAssert.AreEqual(GamesHowellWorkflowTests.VisibleNames(), data.varNames)
                CollectionAssert.AreEqual(New Integer() {7, 7, 5, 7, 5, 5}, data.X.Select(Function(g) g.Length).ToArray())
                Dim expected = GamesHowellWorkflowTests.VisibleGroups()
                For group = 0 To expected.Length - 1
                    CollectionAssert.AreEqual(expected(group).Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray(),
                        data.X(group).Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
                Next
                Assert.AreEqual(If(wide, 8, 37), reader.MaxReadRows)
                Dim captured = WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data)
                Assert.AreEqual(36, captured.Sources.Count)
                Assert.IsTrue(captured.Sources.Any(Function(source) source.WorksheetRow = If(wide, 8, 37)))
                Dim workflow = WindowsAnovaWorkflowAdapter.AnalyzeCapturedGrouped(captured, FullOptions(alpha))
                Assert.IsTrue(workflow.Success)
                Assert.IsNull(workflow.Dunnett)
                Assert.IsNull(workflow.HsuMcb)
                Assert.IsNull(workflow.CochranC)
                Dim detail = DirectCast(workflow.LegacyAnalysis.Detail, OneWayAnovaApplicationResult)
                Assert.IsNotNull(detail.GamesHowellPlotData)
                Assert.AreEqual(15, detail.GamesHowellPlotData.Labels.Length)
                Assert.AreEqual("1A vs. 7D", detail.GamesHowellPlotData.Labels(14))
                Assert.IsTrue(detail.GamesHowellPlotData.UpperLimits(14) < 0)
                Assert.AreEqual(4, workflow.ComparisonPlots.Count)
                Dim supplements = WindowsAnovaWorkflowAdapter.PrepareSupplements(data, workflow.Options).Tables
                Dim charts = graphics.MultipleComparisonPlotExcel.PrepareLegacyCharts(workflow.ComparisonPlots, supplements)
                Assert.AreEqual(4, charts.Count)
                Assert.AreEqual(15, charts.Single(Function(chart) chart.ProcedureName = "Games-Howell").Estimates.Length)
                If reference Is Nothing Then
                    reference = workflow
                    referenceSupplements = supplements
                Else
                    Assert.AreEqual(reference.LegacyAnalysis.Tables.Count, workflow.LegacyAnalysis.Tables.Count)
                    For index = 0 To reference.LegacyAnalysis.Tables.Count - 1
                        GamesHowellWorkflowTests.AssertTableBits(reference.LegacyAnalysis.Tables(index), workflow.LegacyAnalysis.Tables(index))
                    Next
                    Assert.AreEqual(referenceSupplements.Count, supplements.Count)
                    For index = 0 To supplements.Count - 1
                        GamesHowellWorkflowTests.AssertTableBits(referenceSupplements(index).ToOutputModel(), supplements(index).ToOutputModel())
                    Next
                    Assert.AreEqual(PortableOutputCodec.WriteMcp(DirectCast(reference.LegacyAnalysis.Detail, OneWayAnovaApplicationResult).GamesHowellPlotData),
                        PortableOutputCodec.WriteMcp(detail.GamesHowellPlotData))
                End If
            End Using
        Next
    End Sub

    <TestMethod>
    Public Sub ActualBridgeKeepsOtherMethodsWhenOnlyGamesHowellIsUnavailable()
        Dim data As New MultiGroupsUnpairedData With {.X = GamesHowellWorkflowTests.DegeneratePairGroups(), .varNames = {"A", "B", "C"}}
        Dim before = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data, New AnovaGroupedWorkflowOptions(
            SpreadsheetAnalysisKind.OneWayAnova, lsd:=True, bonferroni:=True, tukey:=True))
        Dim actual = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data, New AnovaGroupedWorkflowOptions(
            SpreadsheetAnalysisKind.OneWayAnova, lsd:=True, bonferroni:=True, tukey:=True, gamesHowell:=True))
        Assert.IsTrue(actual.Success)
        Dim detail = DirectCast(actual.LegacyAnalysis.Detail, OneWayAnovaApplicationResult)
        Assert.IsNull(detail.GamesHowellPlotData)
        Assert.AreEqual(3, actual.ComparisonPlots.Count)
        Assert.IsFalse(actual.ComparisonPlots.Any(Function(plot) plot.ProcedureName = "Games-Howell"))
        Assert.AreEqual(before.LegacyAnalysis.Tables.Count + 1, actual.LegacyAnalysis.Tables.Count)
        For index = 0 To before.LegacyAnalysis.Tables.Count - 1
            GamesHowellWorkflowTests.AssertTableBits(before.LegacyAnalysis.Tables(index), actual.LegacyAnalysis.Tables(index))
        Next
        Dim status = actual.LegacyAnalysis.Tables.Last()
        Assert.AreEqual("Unavailable", GamesHowellWorkflowTests.BodyValue(status, "Availability"))
        Assert.AreEqual("GAMES_HOWELL_DEGENERATE_VARIANCE", GamesHowellWorkflowTests.BodyValue(status, "Diagnostic code"))
        Dim tables As New List(Of ResultTable)
        Dim charts = graphics.MultipleComparisonPlotExcel.PrepareLegacyCharts(actual.ComparisonPlots, tables)
        Assert.AreEqual(3, charts.Count)
        Assert.IsFalse(charts.Any(Function(chart) chart.ProcedureName = "Games-Howell"))
    End Sub

    <TestMethod>
    Public Sub ActualBridgeRetriesDoNotLeakGamesHowellIntoOffOrUnavailableRuns()
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {1, 2, 4, 8},
            New Double() {2, 3, 7, 9}, New Double() {4, 6, 9, 10}}, .varNames = {"A", "B", "C"}}
        Dim onOptions As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, gamesHowell:=True)
        Dim first = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data, onOptions)
        Assert.AreEqual(1, first.ComparisonPlots.Count)
        Dim off = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data, New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova))
        Assert.AreEqual(0, off.ComparisonPlots.Count)
        Assert.AreEqual(1, off.LegacyAnalysis.Tables.Count)
        Dim unavailable = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(New MultiGroupsUnpairedData With {
            .X = GamesHowellWorkflowTests.DegeneratePairGroups(), .varNames = {"A", "B", "C"}}, onOptions)
        Assert.AreEqual(0, unavailable.ComparisonPlots.Count)
        Assert.AreEqual("Unavailable", GamesHowellWorkflowTests.BodyValue(unavailable.LegacyAnalysis.Tables.Last(), "Availability"))
        Dim retried = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data, onOptions)
        Assert.AreEqual(1, retried.ComparisonPlots.Count)
        Assert.AreEqual(2, retried.LegacyAnalysis.Tables.Count)
        Assert.AreEqual(PortableOutputCodec.WriteMcp(first.ComparisonPlots(0)), PortableOutputCodec.WriteMcp(retried.ComparisonPlots(0)))
    End Sub

    <TestMethod>
    Public Sub ActualBridgeCancellationAndInvalidWholeDataStillPropagate()
        Dim valid As New MultiGroupsUnpairedData With {.X = GamesHowellWorkflowTests.VisibleGroups(), .varNames = GamesHowellWorkflowTests.VisibleNames()}
        Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, gamesHowell:=True)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() WindowsAnovaWorkflowAdapter.AnalyzeGrouped(valid, options, New CancellationToken(True)))
        Dim bad = Enumerable.Range(0, 33).Select(Function(g) New Double() {g, g + 0.5R}).ToArray()
        bad(0)(0) = Double.NaN
        Dim observed As Exception = Nothing
        Try
            WindowsAnovaWorkflowAdapter.AnalyzeGrouped(New MultiGroupsUnpairedData With {.X = bad,
                .varNames = Enumerable.Range(0, 33).Select(Function(g) "G" & g).ToArray()}, options)
        Catch ex As Exception
            observed = ex
        End Try
        Assert.IsNotNull(observed)
        Assert.IsInstanceOfType(observed, GetType(ArgumentException), "Invalid whole data must not become a successful unsupported-GH status.")
    End Sub

    Private Shared Function WideUdfInput(groups As Double()(), names As String()) As Object(,)
        Dim input(groups.Max(Function(group) group.Length), groups.Length - 1) As Object
        For group = 0 To groups.Length - 1
            input(0, group) = names(group)
            For observation = 0 To groups(group).Length - 1
                input(observation + 1, group) = groups(group)(observation)
            Next
        Next
        Return input
    End Function

    <DataTestMethod> <DataRow(0.05)> <DataRow(0.03)>
    Public Sub PublicGamesHowellUdfRetainsVisibleBlankOmissionsAndAllFifteenPairs(alpha As Double)
        Dim groups = GamesHowellWorkflowTests.VisibleGroups(), names = GamesHowellWorkflowTests.VisibleNames()
        Dim input = WideUdfInput(groups, names)
        Assert.IsNull(input(6, 2))
        Assert.IsNull(input(7, 2))
        Dim imported As Double()() = Nothing, importedNames As String() = Nothing
        Assert.IsTrue(UdfDataImport.TryGetGroupedNumericColumns(input, imported, importedNames))
        CollectionAssert.AreEqual(names, importedNames)
        CollectionAssert.AreEqual(New Integer() {7, 7, 5, 7, 5, 5}, imported.Select(Function(group) group.Length).ToArray())
        Dim stack = False
        Dim expected = ParametricUdfReports.BuildOneWayMcpTables(groups, names, "GH", alpha, stack)
        Dim raw = expected(1).ToOutputModel()
        Assert.AreEqual(15, raw.RowCount - raw.HeaderTopRows - raw.FooterRows)
        Assert.AreEqual(0.011199122584R, CDbl(raw.Values(raw.HeaderTopRows + 14, 5)), 0.0000001R)
        Dim result = ParametricUDFs.ANOVA1_MCP(input, Nothing, "GH", alpha)
        Assert.IsInstanceOfType(result, GetType(Object(,)))
        Dim spill = DirectCast(result, Object(,))
        Assert.AreEqual(6, spill.GetLength(1))
        Assert.AreEqual(raw.RowCount, spill.GetLength(0))
        CollectionAssert.AreEqual(UdfOutputTables.PrepareResultTableForUdf(expected(1)), spill,
            "Public UDF retains the existing formatted p-value/CI text and complete table shape.")
        Dim last = raw.HeaderTopRows + 14
        Assert.AreEqual("1A vs. 7D", spill(last, 0))
        Dim interval = CStr(spill(last, 1)), upperStart = interval.LastIndexOf(" to ", StringComparison.Ordinal)
        Assert.IsTrue(upperStart >= 0)
        Dim upper = Double.Parse(interval.Substring(upperStart + 4).TrimEnd(")"c), CultureInfo.CurrentCulture)
        Assert.IsTrue(upper < 0, "The public interval excludes zero in the negative 1A-minus-7D direction.")
    End Sub

    <DataTestMethod> <DataRow("GH")> <DataRow("ALL")> <DataRow("BOTH")>
    Public Sub PublicGamesHowellUnavailableUdfKeepsExistingThreeBodyRowShape(selector As String)
        Dim input = WideUdfInput(GamesHowellWorkflowTests.DegeneratePairGroups(), {"A", "B", "C"})
        Dim result = ParametricUDFs.ANOVA1_MCP(input, Nothing, selector, 0.05R)
        Assert.IsInstanceOfType(result, GetType(Object(,)))
        Dim spill = DirectCast(result, Object(,))
        Assert.AreEqual(4, spill.GetLength(0))
        Assert.AreEqual(2, spill.GetLength(1))
        Assert.AreEqual("Games-Howell status", spill(0, 0))
        Assert.AreEqual("Availability", spill(1, 0))
        Assert.AreEqual("Unavailable", spill(1, 1))
        Assert.AreEqual("Reason", spill(2, 0))
        Assert.AreEqual("Policy", spill(3, 0))
    End Sub

    <TestMethod>
    Public Sub PublicGamesHowellUnsupportedGroupDesignStillReturnsValueError()
        Dim groups = Enumerable.Range(0, 33).Select(Function(group) New Double() {group, group + 0.5R}).ToArray()
        Dim names = Enumerable.Range(0, 33).Select(Function(group) "G" & group).ToArray()
        Assert.AreEqual(ExcelError.ExcelErrorValue, ParametricUDFs.ANOVA1_MCP(WideUdfInput(groups, names), Nothing, "GH", 0.05R))
    End Sub

    <DataTestMethod, DataRow("distinct", 15, 0.05), DataRow("hetero", 20, 0.03),
     DataRow("distinct", 32, 0.05), DataRow("hetero", 32, 0.03)>
    Public Sub ActualBridgePreparesEveryLargerPairAndItsManagedChart(design As String, count As Integer, alpha As Double)
        Dim data As New MultiGroupsUnpairedData With {.X = GamesHowellCaseData.Create(design, count), .varNames = GamesHowellCaseData.Names(count)}
        Dim workflow = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data,
            New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, alpha:=alpha, gamesHowell:=True))
        workflow.ThrowIfFailed()
        Dim detail = DirectCast(workflow.LegacyAnalysis.Detail, OneWayAnovaApplicationResult)
        Assert.IsNotNull(detail.GamesHowellPlotData)
        Assert.AreEqual(count * (count - 1) \ 2, detail.GamesHowellPlotData.Labels.Length)
        Assert.AreEqual(1, workflow.ComparisonPlots.Count)
        Dim tables As New List(Of ResultTable)()
        Dim charts = graphics.MultipleComparisonPlotExcel.PrepareLegacyCharts(workflow.ComparisonPlots, tables)
        If count < 20 Then
            Assert.AreEqual(1, charts.Count)
            Assert.AreEqual("Games-Howell", charts(0).ProcedureName)
            Assert.AreEqual(0, tables.Count)
        Else
            'The existing native layout guard encloses every label and refuses
            'heights above6000; numerical availability does not expand that UI.
            Assert.AreEqual(0, charts.Count)
            Assert.AreEqual(1, tables.Count)
            Assert.IsTrue(tables(0).ToOutputModel().Values.Cast(Of Object)().Any(
                Function(value) TypeOf value Is String AndAlso CStr(value).Contains("6000")))
            Assert.AreEqual(count * (count - 1) \ 2, detail.GamesHowellPlotData.Labels.Length)
        End If
        PortableMcpTransportTests.AssertExactMcpRoundTrip("games-howell-windows-large-" & design & count.ToString(CultureInfo.InvariantCulture) &
            If(alpha = 0.05R, "-05", "-03"), detail.GamesHowellPlotData)
    End Sub
End Class
