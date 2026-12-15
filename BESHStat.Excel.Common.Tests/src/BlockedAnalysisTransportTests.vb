Option Explicit On
Option Strict On

Imports System
Imports System.IO
Imports System.Linq
Imports System.Text.Json.Nodes
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class BlockedAnalysisTransportTests
    <DataTestMethod>
    <DataRow(AnalysisIds.RepeatedMeasuresAnova)>
    <DataRow(AnalysisIds.Friedman)>
    Public Sub DispatchedReportRetainsOrderedSourceAndTypedPlots(method As String)
        Dim source = CapturedRange()
        Dim parsed = BlockedSubjectInputAdapter.PrepareWide(source,
            New SpreadsheetBlockParseOptions With {.Header = SpreadsheetHeaderMode.Required},
            New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks))
        Assert.IsTrue(parsed.Success)
        Dim options As SpreadsheetAnalysisOptions
        If method = AnalysisIds.Friedman Then
            options = New FriedmanAnalysisOptions(0.1, False, True, True, True, False)
        Else
            options = New RepeatedMeasuresAnovaAnalysisOptions(0.1, False, False, False, False, False, True)
        End If
        Dim analysis = SharedAnalysisApplicationService.RunDocument(method, parsed.Data, options)
        Assert.IsTrue(analysis.Tables.Any(), String.Join(" ", analysis.Faults.Select(Function(fault) fault.Message)))
        Dim document = OutputDocument.FromPreparedAnalysis(analysis)
        Dim payload = PortableOutputCodec.WriteDocument(document)
        Dim restored = PortableOutputCodec.ReadDocument(payload)
        Assert.AreEqual(payload, PortableOutputCodec.WriteDocument(restored))
        Dim plots = restored.Artifacts.OfType(Of OutputPlotArtifact)().ToArray()
        Assert.AreEqual(If(method = AnalysisIds.Friedman, 3, 1), plots.Length)
        Assert.IsTrue(plots.Any(Function(plot) plot.Data.Kind = "box" AndAlso plot.Data.Sources.Any(Function(cell) cell.WorksheetRow = 44)))
        Dim wire = JsonNode.Parse(payload).AsObject()
        Dim witness = wire("blockedSubjects").AsObject()
        CollectionAssert.AreEqual(New Integer() {0, 2, 3}, witness("admitted").AsArray().
            Select(Function(member) member.GetValue(Of Integer)()).ToArray())
        Dim prefix = If(method = AnalysisIds.Friedman, "friedman", "repeated")
        Save(prefix & "-managed.json", payload)
        witness("admitted")(0) = JsonValue.Create(1)
        Dim broken = wire.ToJsonString()
        Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDocument(broken))
        Save(prefix & "-managed-rejected.json", broken)
        witness("admitted")(0) = JsonValue.Create(0)
        witness("method") = JsonValue.Create(If(method = AnalysisIds.Friedman, AnalysisIds.RepeatedMeasuresAnova, AnalysisIds.Friedman))
        Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDocument(wire.ToJsonString()))
    End Sub

    <TestMethod>
    Public Sub ManagedReaderReplaysIndependentJavaScriptBlockedPayloads()
        Dim directory = Environment.GetEnvironmentVariable("BESHSTAT_BLOCKED_JS_CAPTURES")
        If String.IsNullOrEmpty(directory) Then
            Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDocument("{""version"":3}"))
            Return
        End If
        For Each method In {"repeated", "friedman"}
            Dim payload = File.ReadAllText(Path.Combine(directory, method & "-js.json"))
            Assert.AreEqual(1, PortableOutputCodec.ReadDocument(payload).Artifacts.Count)
            Dim invalid = File.ReadAllText(Path.Combine(directory, method & "-js-rejected.json"))
            Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDocument(invalid))
        Next
    End Sub

    Private Shared Sub Save(name As String, payload As String)
        Dim directory = Environment.GetEnvironmentVariable("BESHSTAT_BLOCKED_MANAGED_CAPTURES")
        If String.IsNullOrEmpty(directory) Then Return
        IO.Directory.CreateDirectory(directory)
        File.WriteAllText(Path.Combine(directory, name), payload)
    End Sub

    Private Shared Function CapturedRange() As SpreadsheetRangeData
        Dim source As New SpreadsheetRangeData With {.WorkbookId = "workbook-a", .WorksheetId = "sheet-a",
            .WorksheetName = "Visits", .Address = "G40:I44", .StartRow = 40, .StartColumn = 7,
            .RowCount = 5, .ColumnCount = 3, .SelectionRevision = "edit-1"}
        source.Rows.Add({"Baseline", "Week 4", "Week 8"}.Select(AddressOf SpreadsheetCellValue.TextCell).ToList())
        Dim observations As Double()() = {New Double() {2, 2, 2}, New Double() {3, 4, 5},
                                           New Double() {1, 1, 2}, New Double() {1, 2, 2}}
        For Each row In observations
            source.Rows.Add(row.Select(AddressOf SpreadsheetCellValue.NumberCell).ToList())
        Next
        source.Rows(2)(1) = SpreadsheetCellValue.BlankCell()
        Return source
    End Function
End Class
