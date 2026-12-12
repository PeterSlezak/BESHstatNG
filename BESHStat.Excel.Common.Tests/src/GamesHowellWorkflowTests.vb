Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Or BESHSTAT_COMMON_PARALLEL_POLICY Then
<TestClass>
Public Class GamesHowellWorkflowTests
#Else
<TestClass> <DoNotParallelize>
Public Class GamesHowellWorkflowTests
#End If
    'Public owner-supplied visible observations, in admitted first-occurrence order.
    'This helper is linked once into legacy for the actual Windows adapter tests.
    Friend Shared Function VisibleNames() As String()
        Return {"41F", "49E", "66D", "93C", "1A", "7D"}
    End Function

    Friend Shared Function VisibleGroups() As Double()()
        Return {New Double() {0.018, 0.06, 0.06, 0.196, 0.199, 0.228, 0.26},
            New Double() {0.135, 0.156, 0.187, 0.208, 0.226, 0.263, 0.326},
            New Double() {0.014, 0.018, 0.204, 0.208, 0.245},
            New Double() {0.138, 0.15, 0.234, 0.265, 0.376, 0.384, 0.401},
            New Double() {0.037, 0.059, 0.088, 0.101, 0.21},
            New Double() {0.218, 0.267, 0.288, 0.299, 0.366}}
    End Function

    Friend Shared Function VisibleGroupSequence() As Integer()
        Return {0, 0, 0, 1, 1, 1, 0, 0, 1, 1, 0, 0, 1, 1, 2, 2, 3, 3, 2, 2, 3, 2, 3, 3, 3, 3,
            4, 4, 4, 4, 4, 5, 5, 5, 5, 5}
    End Function

    Friend Shared Function DegeneratePairGroups() As Double()()
        Return {New Double() {1, 1, 1, 1}, New Double() {2, 2, 2, 2}, New Double() {0, 2, 4, 6}}
    End Function

    Friend Shared Sub AssertTableBits(expected As ResultTableOutputModel, actual As ResultTableOutputModel)
        Assert.AreEqual(expected.RowCount, actual.RowCount)
        Assert.AreEqual(expected.ColumnCount, actual.ColumnCount)
        Assert.AreEqual(expected.TitleRows, actual.TitleRows)
        Assert.AreEqual(expected.HeaderTopRows, actual.HeaderTopRows)
        Assert.AreEqual(expected.HeaderLeftColumns, actual.HeaderLeftColumns)
        Assert.AreEqual(expected.FooterRows, actual.FooterRows)
        Assert.AreEqual(expected.IsResultTable, actual.IsResultTable)
        CollectionAssert.AreEqual(expected.PvalueColumns.ToArray(), actual.PvalueColumns.ToArray())
        Assert.AreEqual(expected.PvalueCells.Count, actual.PvalueCells.Count)
        For index = 0 To expected.PvalueCells.Count - 1
            Assert.AreEqual(expected.PvalueCells(index).BodyRow, actual.PvalueCells(index).BodyRow)
            Assert.AreEqual(expected.PvalueCells(index).BodyColumn, actual.PvalueCells(index).BodyColumn)
        Next
        For row = 0 To expected.RowCount - 1
            For column = 0 To expected.ColumnCount - 1
                Dim left = expected.Values(row, column), right = actual.Values(row, column)
                If left Is Nothing Then
                    Assert.IsNull(right)
                Else
                    Assert.IsNotNull(right)
                    Assert.AreEqual(left.GetType(), right.GetType())
                    If TypeOf left Is Double Then
                        Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(left)), BitConverter.DoubleToInt64Bits(CDbl(right)))
                    Else
                        Assert.AreEqual(left, right)
                    End If
                End If
            Next
        Next
    End Sub

    Friend Shared Function BodyValue(table As ResultTableOutputModel, key As String) As Object
        For row = table.HeaderTopRows To table.RowCount - table.FooterRows - 1
            If Object.Equals(table.Values(row, 0), key) Then Return table.Values(row, 1)
        Next
        Assert.Fail("Missing status field: " & key)
        Return Nothing
    End Function

    Private Shared Sub CaptureDocument(key As String, source As OutputDocument)
        Dim json = PortableOutputCodec.WriteDocument(source), restored = PortableOutputCodec.ReadDocument(json)
        Assert.AreEqual(source.Artifacts.Count, restored.Artifacts.Count)
        For index = 0 To source.Artifacts.Count - 1
            Dim left = source.Artifacts(index), right = restored.Artifacts(index)
            Assert.AreEqual(left.GetType(), right.GetType())
            Assert.AreEqual(left.Id, right.Id)
            Assert.AreEqual(left.Kind, right.Kind)
            Assert.AreEqual(left.Caption, right.Caption)
            If TypeOf left Is OutputTableArtifact Then
                AssertTableBits(DirectCast(left, OutputTableArtifact).Model, DirectCast(right, OutputTableArtifact).Model)
            End If
        Next
        Assert.AreEqual(json, PortableOutputCodec.WriteDocument(restored))
        Dim selected = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If String.IsNullOrEmpty(selected) Then Return
        Dim directory = Path.Combine(selected, If(Environment.Version.Major < 5, "net48", "net10"))
        System.IO.Directory.CreateDirectory(directory)
        File.WriteAllText(Path.Combine(directory, key & ".json"), json, New UTF8Encoding(False))
    End Sub

    <DataTestMethod> <DataRow(0.05)> <DataRow(0.03)>
    Public Sub VisibleFamilyCompletesAllPairsAndPreservesOtherMethods(alpha As Double)
        Dim before = OneWayAnovaApplicationService.Run(New GroupedNumericData(VisibleNames(), VisibleGroups()),
            New OneWayAnovaAnalysisOptions With {.Alpha = alpha, .IncludeWelch = True, .IncludeFisherLsd = True,
                .IncludeBonferroni = True, .IncludeTukeyKramer = True})
        Dim actual = OneWayAnovaApplicationService.Run(New GroupedNumericData(VisibleNames(), VisibleGroups()),
            New OneWayAnovaAnalysisOptions With {.Alpha = alpha, .IncludeWelch = True, .IncludeFisherLsd = True,
                .IncludeBonferroni = True, .IncludeTukeyKramer = True, .IncludeGamesHowell = True})
        CollectionAssert.AreEqual(VisibleNames(), actual.GroupNames)
        CollectionAssert.AreEqual(New Integer() {7, 7, 5, 7, 5, 5}, actual.GroupCounts)
        Assert.AreEqual(before.Tables.Count + 1, actual.Tables.Count)
        For index = 0 To before.Tables.Count - 1
            AssertTableBits(before.Tables(index), actual.Tables(index))
        Next
        Dim plot = actual.GamesHowellPlotData, gh = actual.Tables.Last()
        Assert.IsNotNull(plot)
        Assert.AreEqual("Games-Howell", plot.ProcedureName)
        Assert.AreEqual(alpha, plot.Alpha)
        Assert.AreEqual(15, plot.Labels.Length)
        Dim row = 0, names = VisibleNames()
        For i = 0 To names.Length - 2
            For j = i + 1 To names.Length - 1
                Assert.AreEqual(names(i) & " vs. " & names(j), plot.Labels(row))
                Assert.AreEqual(row = 14, plot.LowerLimits(row) > 0 OrElse plot.UpperLimits(row) < 0,
                    "Only the independently checked 1A/7D comparison rejects at either alpha.")
                row += 1
            Next
        Next
        'Original absolute probability budget; independent owner references are not regenerated.
        Assert.AreEqual(0.0505627392113R, CDbl(gh.Values(gh.HeaderTopRows + 12, 5)), 0.0000001R)
        Assert.AreEqual(0.011199122584R, CDbl(gh.Values(gh.HeaderTopRows + 14, 5)), 0.0000001R)
        PortableMcpTransportTests.AssertExactMcpRoundTrip("games-howell-visible-" & If(alpha = 0.05R, "05", "03"), plot)
    End Sub

    <TestMethod>
    Public Sub ExpectedUnavailableRetainsOtherTablesAndTransportsAnExplicitStatus()
        Dim names = {"sentinel A", "sentinel B", "sentinel C"}
        Dim before = OneWayAnovaApplicationService.Run(New GroupedNumericData(names, DegeneratePairGroups()),
            New OneWayAnovaAnalysisOptions With {.IncludeFisherLsd = True, .IncludeBonferroni = True, .IncludeTukeyKramer = True})
        Dim workflow = AnovaWorkflowPolicy.RunGrouped(New AssumptionReportInput(DegeneratePairGroups(), names),
            New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, lsd:=True, bonferroni:=True,
                tukey:=True, gamesHowell:=True))
        workflow.ThrowIfFailed()
        Dim actual = DirectCast(workflow.LegacyAnalysis.Detail, OneWayAnovaApplicationResult)
        Assert.IsNull(actual.GamesHowellPlotData)
        Assert.IsFalse(workflow.ComparisonPlots.Any(Function(plot) plot.ProcedureName = "Games-Howell"))
        Assert.AreEqual(3, workflow.ComparisonPlots.Count)
        Assert.AreEqual(before.Tables.Count + 1, actual.Tables.Count)
        For index = 0 To before.Tables.Count - 1
            AssertTableBits(before.Tables(index), actual.Tables(index))
        Next
        Dim status = actual.Tables.Last()
        Assert.AreEqual("Unavailable", BodyValue(status, "Availability"))
        Assert.AreEqual("GAMES_HOWELL_DEGENERATE_VARIANCE", BodyValue(status, "Diagnostic code"))
        Assert.IsFalse(CStr(BodyValue(status, "Reason")).Contains("sentinel"))
        CaptureDocument("games-howell-unavailable-report", OutputDocument.FromResult(workflow.LegacyAnalysis))
    End Sub

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Or BESHSTAT_COMMON_PARALLEL_POLICY Then
    <DoNotParallelize>
    <TestMethod>
    Public Sub ModelRetryClearsUnavailableCancelledAndPreviousGamesHowellState()
#Else
    <TestMethod>
    Public Sub ModelRetryClearsUnavailableCancelledAndPreviousGamesHowellState()
#End If
        Dim data = DegeneratePairGroups(), model As New OneWayANOVA(data, {"A", "B", "C"})
        model.compute()
        Dim failure = Assert.ThrowsException(Of GamesHowellUnavailableException)(Sub() model.GamesHowell())
        Assert.AreEqual(GamesHowellUnavailableReason.DegenerateVariance, failure.Reason)
        Assert.IsNull(model.GamesHowellPlotData)
        For i = 0 To 3
            data(0)(i) = 1 + i * 0.25R
            data(1)(i) = 2 + i * 0.5R
        Next
        model.compute()
        model.GamesHowell(0.05R)
        Dim previous = model.GamesHowellPlotData
        Assert.IsNotNull(previous)
        Assert.AreEqual(2, model.wrapResults().Count, "The prior unavailable status must be gone.")
        Try
            CoreServices.Regression.SetCallbacks(Function() True, Nothing)
            Assert.ThrowsException(Of OperationCanceledException)(Sub() model.GamesHowell(0.05R))
        Finally
            CoreServices.Regression.ClearCallbacks()
        End Try
        Assert.IsNull(model.GamesHowellPlotData)
        Assert.AreEqual(1, model.wrapResults().Count, "Cancellation must expose neither old pairs nor an invented unavailable status.")
        model.GamesHowell(0.03R)
        Assert.IsNotNull(model.GamesHowellPlotData)
        Assert.AreNotSame(previous, model.GamesHowellPlotData)
        Assert.AreEqual(0.03R, model.GamesHowellPlotData.Alpha)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() model.GamesHowell(Double.NaN))
        Assert.IsNull(model.GamesHowellPlotData)
        Assert.AreEqual(1, model.wrapResults().Count)
        model.GamesHowell(0.05R)
        Assert.AreEqual(2, model.wrapResults().Count)
    End Sub

    <DataTestMethod> <DataRow("GH")> <DataRow("ALL")> <DataRow("BOTH")>
    Public Sub UdfExpectedUnavailableKeepsOriginalSummaryAndThreeBodyRowShape(selector As String)
        Dim stack = True
        Dim tables = ParametricUdfReports.BuildOneWayMcpTables(DegeneratePairGroups(), {"A", "B", "C"}, selector, 0.05R, stack)
        Assert.IsFalse(stack)
        Assert.AreEqual(2, tables.Count, "The legacy UDF intentionally returns summary/status, not partial other-MCP output.")
        Dim status = tables(1).ToOutputModel()
        Assert.AreEqual(1, status.HeaderTopRows)
        Assert.AreEqual(4, status.RowCount)
        Assert.AreEqual(2, status.ColumnCount)
        Assert.AreEqual("Games-Howell status", status.Values(0, 0))
        Assert.AreEqual("Unavailable", BodyValue(status, "Availability"))
        Assert.IsNotNull(BodyValue(status, "Reason"))
        Assert.IsNotNull(BodyValue(status, "Policy"))
    End Sub

    <TestMethod>
    Public Sub UdfUnsupportedGroupDesignStillRejectsInsteadOfReturningAStatus()
        Dim data = Enumerable.Range(0, 33).Select(Function(g) New Double() {g, g + 0.5R}).ToArray()
        Dim names = Enumerable.Range(0, 33).Select(Function(g) "G" & g.ToString(CultureInfo.InvariantCulture)).ToArray()
        Dim stack = True
        Dim failure = Assert.ThrowsException(Of GamesHowellUnavailableException)(
            Sub() ParametricUdfReports.BuildOneWayMcpTables(data, names, "GH", 0.05R, stack))
        Assert.AreEqual(GamesHowellUnavailableReason.UnsupportedDesign, failure.Reason)
        Assert.IsFalse(stack)
    End Sub

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Or BESHSTAT_COMMON_PARALLEL_POLICY Then
    <DoNotParallelize>
    <TestMethod>
    Public Sub InvalidWholeDataAndCancellationAreNotMethodOnlySuccess()
#Else
    <TestMethod>
    Public Sub InvalidWholeDataAndCancellationAreNotMethodOnlySuccess()
#End If
        Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, gamesHowell:=True)
        Dim cancelled = AnovaWorkflowPolicy.RunGrouped(New AssumptionReportInput(VisibleGroups(), VisibleNames()),
            options, New CancellationToken(True))
        Assert.IsFalse(cancelled.Success)
        Assert.IsNull(cancelled.LegacyAnalysis)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() cancelled.ThrowIfFailed())
        Dim bad = Enumerable.Range(0, 33).Select(Function(g) New Double() {g, g + 0.5R}).ToArray()
        bad(0)(0) = Double.NaN
        Dim invalid = AnovaWorkflowPolicy.RunGrouped(New AssumptionReportInput(bad,
            Enumerable.Range(0, 33).Select(Function(g) "G" & g).ToArray()), options)
        Assert.IsFalse(invalid.Success)
        Assert.IsNull(invalid.LegacyAnalysis)
        Assert.ThrowsException(Of ArgumentException)(Sub() invalid.ThrowIfFailed())
        Try
            CoreServices.Regression.SetCallbacks(Function() True, Nothing)
            Assert.ThrowsException(Of OperationCanceledException)(Sub() OneWayAnovaApplicationService.Run(
                New GroupedNumericData(VisibleNames(), VisibleGroups()), New OneWayAnovaAnalysisOptions With {.IncludeGamesHowell = True}))
        Finally
            CoreServices.Regression.ClearCallbacks()
        End Try
    End Sub

    <DataTestMethod, DataRow("distinct", 15, 0.05), DataRow("hetero", 20, 0.03),
     DataRow("distinct", 32, 0.05), DataRow("hetero", 32, 0.03)>
    Public Sub LargerFamiliesPrepareCompleteReportsPlotsAndExactTransport(design As String, count As Integer, alpha As Double)
        Dim groups = GamesHowellCaseData.Create(design, count), names = GamesHowellCaseData.Names(count)
        names(0) &= " Ω"
        Dim packet = GamesHowellBounded.Compute(groups, alpha)
        Dim actual = OneWayAnovaApplicationService.Run(New GroupedNumericData(names, groups),
            New OneWayAnovaAnalysisOptions With {.Alpha = alpha, .IncludeGamesHowell = True})
        Dim plot = actual.GamesHowellPlotData, table = actual.Tables.Last()
        Assert.IsNotNull(plot)
        Assert.AreEqual(count * (count - 1) \ 2, plot.Labels.Length)
        CollectionAssert.AreEqual(names, actual.GroupNames)
        CollectionAssert.AreEqual(groups.Select(Function(group) group.Length).ToArray(), actual.GroupCounts)
        For row = 0 To packet.Pairs.Count - 1
            Dim pair = packet.Pairs(row), label = names(pair.I) & " vs. " & names(pair.J)
            Assert.AreEqual(label, plot.Labels(row))
            Assert.AreEqual(label, CStr(table.Values(table.HeaderTopRows + row, 0)))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(pair.Difference), BitConverter.DoubleToInt64Bits(plot.Estimates(row)))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(pair.Lower), BitConverter.DoubleToInt64Bits(plot.LowerLimits(row)))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(pair.Upper), BitConverter.DoubleToInt64Bits(plot.UpperLimits(row)))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(pair.P), BitConverter.DoubleToInt64Bits(CDbl(table.Values(table.HeaderTopRows + row, 5))))
        Next
        Dim key = "games-howell-large-" & design & count.ToString(CultureInfo.InvariantCulture) & If(alpha = 0.05R, "-05", "-03")
        PortableMcpTransportTests.AssertExactMcpRoundTrip(key, plot)
        Dim workflow = AnovaWorkflowPolicy.RunGrouped(New AssumptionReportInput(groups, names),
            New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, alpha:=alpha, gamesHowell:=True))
        workflow.ThrowIfFailed()
        CaptureDocument(key & "-report", OutputDocument.FromResult(workflow.LegacyAnalysis))
    End Sub

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Or BESHSTAT_COMMON_PARALLEL_POLICY Then
    <DoNotParallelize>
    <TestMethod>
    Public Sub OriginalReferenceWorkLimitStillKeepsOtherGuiResults()
#Else
    <TestMethod>
    Public Sub OriginalReferenceWorkLimitStillKeepsOtherGuiResults()
#End If
        Dim previous As Boolean
        AppContext.TryGetSwitch("BESHStatNG.DisableGamesHowellOptimizations", previous)
        Try
            AppContext.SetSwitch("BESHStatNG.DisableGamesHowellOptimizations", True)
            Dim groups = GamesHowellCaseData.Create("distinct", 10), names = GamesHowellCaseData.Names(10)
            Dim actual = OneWayAnovaApplicationService.Run(New GroupedNumericData(names, groups),
                New OneWayAnovaAnalysisOptions With {.Alpha = 0.05R, .IncludeWelch = True, .IncludeFisherLsd = True,
                    .IncludeBonferroni = True, .IncludeGamesHowell = True})
            Assert.IsNull(actual.GamesHowellPlotData)
            Assert.IsNotNull(actual.WelchResult)
            Assert.IsTrue(actual.Tables.Count > 3)
            Assert.AreEqual("GAMES_HOWELL_FAMILY_WORK_LIMIT", BodyValue(actual.Tables.Last(), "Diagnostic code"))
        Finally
            AppContext.SetSwitch("BESHStatNG.DisableGamesHowellOptimizations", previous)
        End Try
    End Sub
End Class
