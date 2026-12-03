Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class PortableMcpTransportTests
    Private Shared Sub SameBits(expected As Double(), actual As Double())
        CollectionAssert.AreEqual(expected.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray(),
                                  actual.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
    End Sub

    'Also used by the actual Windows Dunnett preparation test after that source is
    'linked into net48. No substitute Common reimplementation of the host adapter.
    Public Shared Function AssertExactMcpRoundTrip(key As String, original As MultipleComparisonPlotData) As MultipleComparisonPlotData
        Dim json = PortableOutputCodec.WriteMcp(original), restored = PortableOutputCodec.ReadMcp(json)
        Assert.AreEqual(original.ProcedureName, restored.ProcedureName)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(original.Alpha), BitConverter.DoubleToInt64Bits(restored.Alpha))
        CollectionAssert.AreEqual(original.Labels, restored.Labels)
        SameBits(original.Estimates, restored.Estimates)
        SameBits(original.LowerLimits, restored.LowerLimits)
        SameBits(original.UpperLimits, restored.UpperLimits)
        Assert.AreNotSame(original.Labels, restored.Labels)
        Assert.AreNotSame(original.Estimates, restored.Estimates)
        Assert.AreNotSame(original.LowerLimits, restored.LowerLimits)
        Assert.AreNotSame(original.UpperLimits, restored.UpperLimits)
        Assert.AreEqual(json, PortableOutputCodec.WriteMcp(restored), "The opt-in profile is deterministic without normalizing source values.")
        Dim selected = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If Not String.IsNullOrEmpty(selected) Then
            Dim directory = Path.Combine(selected, If(Environment.Version.Major < 5, "net48", "net10"))
            System.IO.Directory.CreateDirectory(directory)
            File.WriteAllText(Path.Combine(directory, key & ".json"), json, New UTF8Encoding(False))
        End If
        Return restored
    End Function

    <DataTestMethod> <DataRow(True, False)> <DataRow(False, False)> <DataRow(True, True)> <DataRow(False, True)>
    Public Sub ActualHsuBoundPayloadRetainsDirectionTiesAndGeometry(highest As Boolean, tied As Boolean)
        Dim values As Double()() = {New Double() {1, 2, 4, 5}, If(tied, New Double() {1, 2, 4, 5}, New Double() {3, 5, 6, 8})}
        Dim input As New AssumptionReportInput(values, {"same label", "same label"})
        Dim anova = OneWayAnovaApplicationService.Run(New GroupedNumericData(input.Names, input.Groups))
        Dim direction = If(highest, BestDirection.HighestMean, BestDirection.LowestMean)
        Dim prepared = HsuMcbPrepared.Prepare(input, New HsuMcbOptions(direction, True), 0.05R, anova)
        Assert.IsTrue(prepared.Result.Available, prepared.Result.Diagnostic)
        Assert.IsTrue(prepared.BoundSpec.Available, prepared.BoundSpec.Diagnostic)
        Dim actual = prepared.BoundSpec.ToPlotData()
        Dim restored = AssertExactMcpRoundTrip("hsu-mcp-" & If(highest, "high", "low") & If(tied, "-tied", "-unequal"), actual)
        Assert.AreEqual(If(highest, "Hsu MCB (highest)", "Hsu MCB (lowest)"), restored.ProcedureName)
        Assert.AreEqual(ComparisonChartPolicy.BuildTitle(actual), ComparisonChartPolicy.BuildTitle(restored))
        Assert.AreEqual(ComparisonChartPolicy.AxisTitle(actual), ComparisonChartPolicy.AxisTitle(restored))
        Dim before As New MultipleComparisonGeometry(actual.Estimates, actual.LowerLimits, actual.UpperLimits)
        Dim after As New MultipleComparisonGeometry(restored.Estimates, restored.LowerLimits, restored.UpperLimits)
        SameBits(before.YValues, after.YValues)
        SameBits(before.PlusError, after.PlusError)
        SameBits(before.MinusError, after.MinusError)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(before.MinimumX), BitConverter.DoubleToInt64Bits(after.MinimumX))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(before.MaximumX), BitConverter.DoubleToInt64Bits(after.MaximumX))
        'The supplied source owns these decisions. Their text in the actual labels
        'round-trips; no decision-marker array is invented by the MCP codec.
        Assert.IsTrue(actual.Labels.All(Function(label) label.Contains("candidate")))
    End Sub

    <TestMethod>
    Public Sub ActualLegacyMultipleComparisonPayloadsRetainProcedureAndStoredBounds()
        Dim grouped As New GroupedNumericData({"A", "B", "C"},
            New Double()() {New Double() {1, 2, 4, 5}, New Double() {3, 4, 5, 7}, New Double() {6, 7, 8, 10}})
        Dim result = OneWayAnovaApplicationService.Run(grouped, New OneWayAnovaAnalysisOptions With {
            .IncludeFisherLsd = True, .IncludeBonferroni = True, .IncludeTukeyKramer = True, .IncludeGamesHowell = True})
        Dim actual = {result.FisherLsdPlotData, result.BonferroniPlotData, result.TukeyKramerPlotData, result.GamesHowellPlotData}
        For index = 0 To actual.Length - 1
            Assert.IsNotNull(actual(index))
            AssertExactMcpRoundTrip("legacy-mcp-" & index.ToString(CultureInfo.InvariantCulture), actual(index))
        Next
    End Sub

    <TestMethod>
    Public Sub UnrequestedAndUnsupportedHsuChartsDoNotBecomeInventedMcpPayloads()
        For Each excessiveLabel In {False, True}
            Dim input As New AssumptionReportInput({New Double() {1, 2, 4, 5}, New Double() {3, 5, 6, 8}},
                {If(excessiveLabel, New String("x"c, 241), "Control"), "Treatment"})
            Dim anova = OneWayAnovaApplicationService.Run(New GroupedNumericData(input.Names, input.Groups))
            For Each direction In {BestDirection.HighestMean, BestDirection.LowestMean}
                Dim prepared = HsuMcbPrepared.Prepare(input, New HsuMcbOptions(direction, excessiveLabel), 0.05R, anova)
                Assert.IsTrue(prepared.Result.Available, prepared.Result.Diagnostic)
                If excessiveLabel Then
                    Assert.IsFalse(prepared.BoundSpec.Available)
                    Assert.ThrowsException(Of InvalidOperationException)(Sub() prepared.BoundSpec.ToPlotData())
                Else
                    Assert.IsNull(prepared.BoundSpec, "A default-off chart has no MCP payload to serialize.")
                End If
            Next
        Next
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.WriteMcp(Nothing))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadMcp(Nothing))
    End Sub

    <TestMethod>
    Public Sub RawMcpFieldContractRetainsNullableTextAndFloatingBitPatterns()
        'Transport-field edge coverage only: these raw nonfinite fields are not a
        'claim of drawable MCP geometry or certified statistical inference.
        Dim zero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim nan = BitConverter.Int64BitsToDouble(&H7FF8000000000034L)
        Dim raw As New MultipleComparisonPlotData With {.ProcedureName = Nothing, .Alpha = nan,
            .Labels = New String() {Nothing, String.Empty, New String(Convert.ToChar(&HD800), 1)},
            .Estimates = New Double() {zero, nan, Double.PositiveInfinity},
            .LowerLimits = New Double() {-Double.Epsilon, Double.NegativeInfinity, nan},
            .UpperLimits = New Double() {Double.Epsilon, Double.PositiveInfinity, nan}}
        AssertExactMcpRoundTrip("mcp-raw-field-bits", raw)
    End Sub

    <TestMethod>
    Public Sub McpProfileRejectsAmbiguousShapesAndDoesNotInterpretClrTypeHints()
        Dim input As New GroupedNumericData({"A", "B"}, New Double()() {New Double() {1, 2, 4, 5}, New Double() {3, 5, 6, 8}})
        Dim result = OneWayAnovaApplicationService.Run(input, New OneWayAnovaAnalysisOptions With {.IncludeFisherLsd = True})
        Dim json = PortableOutputCodec.WriteMcp(result.FisherLsdPlotData)
        Dim changed = {
            json.Replace("""version"":1", """version"":2"),
            json.Replace("beshstat.plot.mcp", "beshstat.plot.unknown"),
            json.Insert(1, """version"":1,"),
            json.Insert(1, """__type"":""System.Object:#System"","),
            json.Replace("""alpha"":""", """alpha"":null,""ignoredAlpha"":"""),
            json.Replace("""mcp"":{", """mcp"":null,""ignoredMcp"":{")}
        For Each malformed In changed
            Assert.AreNotEqual(json, malformed)
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadMcp(malformed))
        Next
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadMcp(json & "{}"))
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadMcp("null"))
        Dim wrong As New MultipleComparisonPlotData With {.ProcedureName = "Fisher's LSD", .Alpha = 0.05R,
            .Labels = New String() {"A"}, .Estimates = New Double() {1, 2}, .LowerLimits = New Double() {0, 0}, .UpperLimits = New Double() {2, 3}}
        Assert.ThrowsException(Of ArgumentException)(Sub() PortableOutputCodec.WriteMcp(wrong))
    End Sub
End Class
