Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports System.Reflection.Emit
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class DescriptiveBoxPreparationTests
    Public Property TestContext As TestContext

    Private Shared Function Bits(values As Double()) As Long()
        Return values.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray()
    End Function
    Private Shared Function Alternating(Optional negativeFirst As Boolean = True) As Double()
        Return Enumerable.Range(0, 40).Select(Function(i) If((i Mod 2 = 0) = negativeFirst, BitConverter.Int64BitsToDouble(Long.MinValue), 0.0R)).ToArray()
    End Function
    Private Shared Function BoxOnly(input As SpreadsheetAnalysisInput) As SpreadsheetAnalysisResult
        Return SharedAnalysisApplicationService.Run(AnalysisIds.DescriptiveStatistics, input,
            New DescriptiveStatisticsAnalysisOptions(Array.Empty(Of DescriptiveStatistic)(), True))
    End Function
    Private Shared Sub Mapping(box As BoxPlotSeriesData, original As Double()())
        Assert.AreEqual(original.Length, box.Groups.Length)
        For g = 0 To original.Length - 1
            Dim group = box.Groups(g), a = group.Aggregate, raw = a.RawValues, sorted = a.SortedValues, order = a.SortedToInput
            Assert.AreEqual(g, group.GroupOrdinal)
            Assert.AreEqual(original(g).Length, a.N)
            CollectionAssert.AreEqual(Bits(original(g)), Bits(raw))
            CollectionAssert.AreEqual(Enumerable.Range(0, raw.Length).ToArray(), order.OrderBy(Function(i) i).ToArray())
            For i = 0 To sorted.Length - 1
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(sorted(i)), BitConverter.DoubleToInt64Bits(raw(order(i))), "group/ordinal " & g & "/" & i)
            Next
            Dim smallFlags = a.SmallOutlierFlags, largeFlags = a.LargeOutlierFlags
            CollectionAssert.AreEqual(Bits(sorted.Where(Function(v, i) smallFlags(i)).ToArray()), Bits(a.SmallOutliers))
            CollectionAssert.AreEqual(Bits(sorted.Where(Function(v, i) largeFlags(i)).ToArray()), Bits(a.LargeOutliers))
        Next
    End Sub
    Private Sub Capture(name As String, document As OutputDocument)
        Dim wire = PortableOutputCodec.WriteDocument(document), path = IO.Path.Combine(TestContext.TestResultsDirectory, name & ".document.json")
        File.WriteAllText(path, wire)
        TestContext.AddResultFile(path)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)))
    End Sub

    <DataTestMethod> <DataRow(True)> <DataRow(False)>
    Public Sub MixedZeroConstantBoxOnlyRetainsEveryBitOrdinalAndValidPreparedPayload(negativeFirst As Boolean)
        Dim values = Alternating(negativeFirst), original = Bits(values), input As New GroupedNumericData({"constant zero ties"}, {values})
        Dim result = BoxOnly(input), detail = DirectCast(result.Detail, DescriptiveStatisticsApplicationResult)
        Assert.AreEqual(0, result.Tables.Count) : Assert.AreEqual(0, detail.Report.Tables.Count)
        Assert.IsNull(detail.Report.BoxPlot) 'Validated no-table report keeps its established semantics.
        Assert.IsNull(detail.Source) : Assert.AreEqual(0, detail.Input.Sources.Count)
        Assert.AreEqual(20, original.Count(Function(b) b = Long.MinValue))
        Assert.AreEqual(20, original.Count(Function(b) b = 0))
        Mapping(detail.BoxPlot, {values})
        Dim selected = DescriptiveStatisticsApplicationService.Run(input, New DescriptiveStatisticsAnalysisOptions({DescriptiveStatistic.Count}, True))
        Dim wire = PortableOutputCodec.WriteBox(detail.BoxPlot)
        StringAssert.Contains(wire, """schema"":""beshstat.plot.box""") : StringAssert.Contains(wire, """version"":1")
        Assert.AreEqual(PortableOutputCodec.WriteBox(selected.BoxPlot), wire, "All stored aggregate, segment, axis and coordinate fields share the prepared owner.")
        Assert.AreEqual(wire, PortableOutputCodec.WriteBox(PortableOutputCodec.ReadBox(wire)))
        Dim plot = detail.PlotArtifacts.Single()
        Assert.IsTrue(plot.Data.TransportAvailable) : Assert.AreEqual(selected.PlotArtifacts.Single().Data.Available, plot.Data.Available)
        Assert.IsTrue(plot.Data.Available) 'The unchanged zero-axis fallback is finite; the box itself remains flat.
        Assert.AreEqual(selected.PlotArtifacts.Single().Data.Diagnostic, plot.Data.Diagnostic) : Assert.IsTrue(plot.Data.Payload.Length > 0)
        Dim segments = detail.BoxPlot.Groups(0).Segments
        CollectionAssert.AreEqual(New Long() {0, 0, 0, 0, 0}, Bits({segments.Blank, segments.Median, segments.Q3, segments.Q3Minus, segments.MedianMinus}))
        Dim document = OutputDocument.FromPreparedAnalysis(result.Document)
        Assert.AreEqual(0, document.Artifacts.OfType(Of OutputTableArtifact)().Count())
        Assert.IsNotNull(document.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data)
        Dim documentWire = PortableOutputCodec.WriteDocument(document)
        StringAssert.Contains(documentWire, """version"":2")
        Capture("mixed-zero-box-only-" & negativeFirst.ToString(), document)
        CollectionAssert.AreEqual(original, Bits(values))
        Dim getter = detail.BoxPlot.Groups(0).Aggregate.RawValues : getter(0) = 99
        CollectionAssert.AreEqual(original, Bits(detail.BoxPlot.Groups(0).Aggregate.RawValues))
        'The independently sorted public constructor is deliberately unchanged.
        Assert.ThrowsException(Of ArgumentException)(Function() PortableOutputCodec.WriteBox(BoxPlotDataCore.Compute({values}, {"constant zero ties"})))
    End Sub

    <TestMethod>
    Public Sub RangeBoxOnlyPreservesPhysicalGapAndSourceIdentityThroughDocument()
        Dim values = Alternating(), range As New SpreadsheetRangeData With {.RowCount = 42, .ColumnCount = 1,
            .StartRow = 5, .StartColumn = 2, .Address = "B5:B46", .WorkbookId = "synthetic-book", .WorkbookName = "synthetic",
            .WorksheetId = "synthetic-sheet", .WorksheetName = "Žltý", .SelectionId = "selection", .SelectionRevision = "revision"}
        range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("constant zero ties")})
        For i = 0 To values.Length - 1
            If i = 20 Then range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.BlankCell()})
            range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(values(i))})
        Next
        Dim before = range.Rows.Where(Function(r) r(0).Kind = SpreadsheetCellKind.Number).Select(Function(r) BitConverter.DoubleToInt64Bits(r(0).NumberValue)).ToArray()
        Dim result = BoxOnly(range), detail = DirectCast(result.Detail, DescriptiveStatisticsApplicationResult)
        Mapping(detail.BoxPlot, {values})
        Assert.AreEqual("synthetic-book", detail.Source.WorkbookId) : Assert.AreEqual("revision", detail.Source.SelectionRevision)
        Assert.AreEqual("B5:B46", detail.Source.Address)
        Assert.AreEqual(40, detail.Input.Sources.Count)
        For i = 0 To 39
            Dim source = detail.Input.Sources(i), row = i + 2 + If(i >= 20, 1, 0)
            Assert.AreEqual(0, source.GroupIndex) : Assert.AreEqual(i, source.ObservationIndex)
            Assert.AreEqual(row, source.SelectedRow) : Assert.AreEqual(1, source.SelectedColumn)
            Assert.AreEqual(row + 4, source.WorksheetRow) : Assert.AreEqual(2, source.WorksheetColumn)
            Assert.AreEqual("synthetic-book", source.WorkbookId) : Assert.AreEqual("synthetic-sheet", source.WorksheetId)
        Next
        Dim document = OutputDocument.FromPreparedAnalysis(result.Document), wire = PortableOutputCodec.WriteDocument(document)
        Dim replay = PortableOutputCodec.ReadDocument(wire).Artifacts.OfType(Of OutputPlotArtifact)().Single().Data
        Assert.IsTrue(replay.TransportAvailable) : Assert.IsTrue(replay.Available)
        CollectionAssert.AreEqual(detail.Input.Sources.Select(Function(s) s.WorksheetRow).ToArray(), replay.Sources.Select(Function(s) s.WorksheetRow).ToArray())
        CollectionAssert.AreEqual(detail.Input.Sources.Select(Function(s) s.ObservationIndex).ToArray(), replay.Sources.Select(Function(s) s.ObservationIndex).ToArray())
        Mapping(replay.BoxPlot, {values})
        Capture("physical-gap-box-only", document)
        CollectionAssert.AreEqual(before, range.Rows.Where(Function(r) r(0).Kind = SpreadsheetCellKind.Number).Select(Function(r) BitConverter.DoubleToInt64Bits(r(0).NumberValue)).ToArray())
    End Sub

    <DataTestMethod>
    <DataRow("ordinary")> <DataRow("outlier")> <DataRow("unequal")> <DataRow("singleton")>
    <DataRow("constant")> <DataRow("positive-zero")> <DataRow("negative-zero")> <DataRow("mixed-zero")> <DataRow("mixed-nonconstant")>
    Public Sub BoxOnlyNeighborsKeepCompletePreparedFactsAndValidLegacyPayloads(fixture As String)
        Dim groups As Double()()
        Select Case fixture
            Case "ordinary" : groups = {New Double() {5, 1, 4, 2, 3}}
            Case "outlier" : groups = {New Double() {2, 2, 2, 3, 4, 100}}
            Case "unequal" : groups = {New Double() {5, 1, 4, 2, 3}, New Double() {9, 2, 5, 2}}
            Case "singleton" : groups = {New Double() {7}}
            Case "constant" : groups = {New Double() {7, 7, 7, 7}}
            Case "positive-zero" : groups = {Enumerable.Repeat(0.0R, 40).ToArray()}
            Case "negative-zero" : groups = {Enumerable.Repeat(BitConverter.Int64BitsToDouble(Long.MinValue), 40).ToArray()}
            Case "mixed-zero" : groups = {Alternating()}
            Case "mixed-nonconstant" : groups = {Alternating().Concat(New Double() {-1, 1, 2, -2}).ToArray()}
            Case Else : Throw New ArgumentException("Unknown frozen fixture.")
        End Select
        Dim names = Enumerable.Repeat("β", groups.Length).ToArray(), before = groups.Select(Function(g) Bits(g)).ToArray()
        Dim input As New GroupedNumericData(names, groups), actual = BoxOnly(input)
        Dim detail = DirectCast(actual.Detail, DescriptiveStatisticsApplicationResult), selected = DescriptiveStatisticsApplicationService.Run(input,
            New DescriptiveStatisticsAnalysisOptions({DescriptiveStatistic.Count}, True))
        Mapping(detail.BoxPlot, groups)
        CollectionAssert.AreEqual(names, detail.BoxPlot.Labels)
        Dim wire = PortableOutputCodec.WriteBox(detail.BoxPlot)
        Assert.AreEqual(PortableOutputCodec.WriteBox(selected.BoxPlot), wire)
        Assert.AreEqual(selected.PlotArtifacts.Single().Data.Available, detail.PlotArtifacts.Single().Data.Available)
        Assert.AreEqual(selected.PlotArtifacts.Single().Data.Diagnostic, detail.PlotArtifacts.Single().Data.Diagnostic)
        If fixture <> "mixed-zero" Then Assert.AreEqual(PortableOutputCodec.WriteBox(BoxPlotDataCore.Compute(groups, names)), wire)
        If fixture = "ordinary" Then
            Dim a = detail.BoxPlot.Groups(0).Aggregate
            Assert.AreEqual(2.0, a.LQuartile) : Assert.AreEqual(3.0, a.Median) : Assert.AreEqual(4.0, a.UQuartile)
            Assert.AreEqual(3.0, a.Mean) : Assert.AreEqual(2.0, a.IQR)
        ElseIf fixture = "outlier" Then
            Dim a = detail.BoxPlot.Groups(0).Aggregate
            Assert.AreEqual(2.0, a.LQuartile) : Assert.AreEqual(2.5, a.Median) : Assert.AreEqual(4.0, a.UQuartile)
            CollectionAssert.AreEqual(New Double() {100}, a.LargeOutliers)
            Assert.AreEqual(0.0, detail.BoxPlot.Groups(0).UpperWhiskerLength)
        End If
        Capture("neighbor-" & fixture, OutputDocument.FromPreparedAnalysis(actual.Document))
        For g = 0 To groups.Length - 1 : CollectionAssert.AreEqual(before(g), Bits(groups(g))) : Next
    End Sub

    <TestMethod>
    Public Sub OverCapBoxOnlyRetainsAllOwningObservationsAndOnlyRefusesOptionalTransport()
        Dim values = Enumerable.Range(0, 100001).Select(Function(i) CDbl(i Mod 19) + 0.125).ToArray()
        Dim input As New GroupedNumericData({"large"}, {values})
        Dim selected = SharedAnalysisApplicationService.Run(AnalysisIds.DescriptiveStatistics, input,
            New DescriptiveStatisticsAnalysisOptions({DescriptiveStatistic.Count, DescriptiveStatistic.Mean}, True))
        Dim boxOnlyResult = BoxOnly(input), detail = DirectCast(boxOnlyResult.Detail, DescriptiveStatisticsApplicationResult)
        Dim prior = DirectCast(selected.Detail, DescriptiveStatisticsApplicationResult)
        Mapping(detail.BoxPlot, {values})
        CollectionAssert.AreEqual(Bits(prior.BoxPlot.Groups(0).Aggregate.SortedValues), Bits(detail.BoxPlot.Groups(0).Aggregate.SortedValues))
        CollectionAssert.AreEqual(prior.BoxPlot.Groups(0).Aggregate.SortedToInput, detail.BoxPlot.Groups(0).Aggregate.SortedToInput)
        For Each result In {boxOnlyResult, selected}
            Dim current = DirectCast(result.Detail, DescriptiveStatisticsApplicationResult), data = current.PlotArtifacts.Single().Data
            Assert.AreEqual(100001, data.BoxPlot.Groups(0).Aggregate.N)
            Assert.IsFalse(data.TransportAvailable) : Assert.IsTrue(data.Available)
            CollectionAssert.AreEqual(Bits(values), Bits(data.BoxPlot.Groups(0).Aggregate.RawValues))
            Dim document = OutputDocument.FromPreparedAnalysis(result.Document)
            Assert.IsNull(document.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data)
            Assert.AreEqual(result.Tables.Count, document.Artifacts.OfType(Of OutputTableArtifact)().Count())
            Assert.IsTrue(document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(d) d.Code = "plot.transport-unavailable"))
            Assert.AreEqual(PortableOutputCodec.WriteDocument(document), PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(document))))
        Next
        Assert.AreEqual(0, boxOnlyResult.Tables.Count) : Assert.AreEqual(2, selected.Tables.Count)
    End Sub

    <TestMethod>
    Public Sub SharedBoxOnlySummaryExplicitlyDisablesShapiroForEligibleSamples()
        Dim policy = GetType(AssumptionReportPolicy), flags = BindingFlags.NonPublic Or BindingFlags.Static
        Dim prepare = policy.GetMethod("PrepareDescriptiveBox", flags), compute = policy.GetMethod("ComputeDescriptiveSummaries", flags)
        Assert.IsNotNull(prepare) : Assert.IsNotNull(compute)
        Dim calls = Instructions(prepare), index = calls.FindIndex(Function(i) i.Item2 = compute.MetadataToken)
        Assert.IsTrue(index >= 4)
        Assert.AreEqual(OpCodes.Ldc_I4_0.Value, calls(index - 4).Item1.Value, "Actual compiled box-only route passes False for SW.")
        Assert.AreEqual(OpCodes.Ldc_I4_1.Value, calls(index - 2).Item1.Value, "The same loop captures box scratch.")
        Assert.AreEqual(1, calls.Where(Function(i) i.Item2 = compute.MetadataToken).Count())
        Dim eligible As Double()() = {New Double() {5, 1, 4, 2, 3}}
        For Each shapiro In {False, True}
            Dim args As Object() = {eligible.Select(Function(g) DirectCast(g.Clone(), Double())).ToArray(), shapiro, CancellationToken.None, True, Nothing}
            Dim summaries = DirectCast(compute.Invoke(Nothing, args), DescriptiveStat())
            Assert.AreEqual(1, summaries.Length)
            Dim fields = summaries(0).wrapSelf(True, New List(Of String) From {"swstat", "swpvalue"})
            Assert.AreEqual(Not shapiro, Double.IsNaN(CDbl(fields(0, 1))))
            Assert.AreEqual(Not shapiro, Double.IsNaN(CDbl(fields(1, 1))))
        Next
        Dim actual = BoxOnly(New GroupedNumericData({"eligible"}, eligible))
        Assert.AreEqual(0, actual.Tables.Count)
        Assert.IsTrue(DirectCast(actual.Detail, DescriptiveStatisticsApplicationResult).PlotArtifacts.Single().Data.TransportAvailable)
        Assert.ThrowsException(Of OperationCanceledException)(Function() DescriptiveStatisticsApplicationService.Run(
            New GroupedNumericData({"eligible"}, eligible), New DescriptiveStatisticsAnalysisOptions(Array.Empty(Of DescriptiveStatistic)(), True), New CancellationToken(True)))
    End Sub

    'Decode actual compiled calls; inspect the boolean argument, not absence of table rows.
    Private Shared Function Instructions(method As MethodInfo) As List(Of Tuple(Of OpCode, Integer))
        Dim opcodes = GetType(OpCodes).GetFields(BindingFlags.Public Or BindingFlags.Static).Where(Function(f) f.FieldType = GetType(OpCode)).
            Select(Function(f) DirectCast(f.GetValue(Nothing), OpCode)).ToDictionary(Function(o) CInt(o.Value) And &HFFFF)
        Dim bytes = method.GetMethodBody().GetILAsByteArray(), output As New List(Of Tuple(Of OpCode, Integer)), offset = 0
        While offset < bytes.Length
            Dim code As Integer = bytes(offset) : offset += 1
            If code = &HFE Then
                code = &HFE00 Or bytes(offset) : offset += 1
            End If
            Dim op = opcodes(code), size = 0, token = 0
            Select Case op.OperandType
                Case OperandType.InlineNone
                Case OperandType.ShortInlineBrTarget, OperandType.ShortInlineI, OperandType.ShortInlineVar : size = 1
                Case OperandType.InlineVar : size = 2
                Case OperandType.InlineI8, OperandType.InlineR : size = 8
                Case OperandType.InlineSwitch : size = 4 + 4 * BitConverter.ToInt32(bytes, offset)
                Case Else : size = 4
            End Select
            If op.OperandType = OperandType.InlineMethod Then token = BitConverter.ToInt32(bytes, offset)
            output.Add(Tuple.Create(op, token)) : offset += size
        End While
        Return output
    End Function
End Class
