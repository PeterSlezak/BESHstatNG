Option Explicit On
Option Strict On
Imports System
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableOutputLegacyTests
    <TestMethod>
    Public Sub ActualMannWhitneyAdapterTransportsRawFdHistogramWithAcceptedDefault()
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {2, 4, 8, 32, 90}, New Double() {1, 3, 5, 6, 9}}, .varNames = {"same 雪", "same 雪"}}
        Dim prepared = WindowsMannWhitneyChart.Prepare(data, False, False, False, True, 0.05R)
        Assert.IsNotNull(prepared.Histogram)
        Assert.IsTrue(prepared.Histogram.Options.PrettyBreaks, "The accepted MW path keeps its existing default; raw input does not imply unsnapped bins.")
        Dim restored = PortableHistogramTransportTests.AssertExactCategoricalRoundTrip("mann-whitney-actual-windows-raw-fd", prepared.Histogram)
        Assert.AreEqual(10, restored.UsableObservationCount)
        Assert.IsTrue(restored.BinMaximum >= 90, "The transported histogram uses original measurements, not pooled ranks.")
        Assert.AreEqual(2, restored.Series.Length)
        Dim off = WindowsMannWhitneyChart.Prepare(data, False, False, False, False, 0.05R)
        Assert.IsNull(off.Histogram, "Default-off means no histogram payload was produced.")
    End Sub

    <TestMethod>
    Public Sub ActualWindowsDunnettPreparationProducesSamePortableMcpFields()
        Dim input As New AssumptionReportInput({New Double() {1, 2, 4, 5}, New Double() {3, 5, 6, 8}}, {"Control", "Treatment"})
        Dim anova = OneWayAnovaApplicationService.Run(New GroupedNumericData(input.Names, input.Groups))
        Dim prepared = DunnettPrepared.Prepare(input, New DunnettOptions(DunnettControlSelection.Choices(input)(0), True), 0.05R, anova)
        Assert.IsTrue(prepared.Result.Available, prepared.Result.Diagnostic)
        Dim diagnostic As String = ""
        Dim original = DunnettMcp.Prepare(prepared.Result, diagnostic)
        Assert.IsNotNull(original, diagnostic)
        Dim restored = PortableMcpTransportTests.AssertExactMcpRoundTrip("dunnett-actual-windows-mcp", original)
        Assert.AreEqual(ComparisonChartPolicy.BuildTitle(original), ComparisonChartPolicy.BuildTitle(restored))
        Dim before As New BESHStatNG.Core.MultipleComparisonGeometry(original.Estimates, original.LowerLimits, original.UpperLimits)
        Dim after As New BESHStatNG.Core.MultipleComparisonGeometry(restored.Estimates, restored.LowerLimits, restored.UpperLimits)
        CollectionAssert.AreEqual(before.PlusError, after.PlusError)
        CollectionAssert.AreEqual(before.MinusError, after.MinusError)
        'The original stored inference still owns marker decisions; the MCP field
        'profile does not claim that this separate host sidecar was serialized.
        Assert.AreEqual(prepared.Result.Comparisons.Length, DunnettMcp.MarkerStyles(prepared.Result).Length)
    End Sub

    <TestMethod>
    Public Sub Net48ReadsSameLosslessPortableTableWithoutExcel()
        Dim values As Object(,) = {{BitConverter.Int64BitsToDouble(Long.MinValue), Double.Epsilon, 9.640677063823476E-37R, Double.NaN, Double.PositiveInfinity, "雪", 7,
            Nothing, "", True, False, CSByte(-128), CByte(255), Short.MinValue, UShort.MaxValue, UInteger.MaxValue, Long.MinValue, ULong.MaxValue,
            BitConverter.ToSingle(BitConverter.GetBytes(Integer.MinValue), 0), Single.Epsilon, Single.MaxValue,
            BitConverter.ToSingle(BitConverter.GetBytes(&H7FC00031), 0), Single.NegativeInfinity,
            New Decimal(New Integer() {12300, 0, 0, &H40000}), New Decimal(New Integer() {0, 0, 0, Integer.MinValue Or &H1C0000}),
            Decimal.MaxValue, New String({Convert.ToChar(&HD800), "x"c, Convert.ToChar(&HDC00)}), ChrW(0) & vbLf, Double.MaxValue,
            BitConverter.Int64BitsToDouble(&H7FF8000000000031L), Double.NegativeInfinity}}
        Dim source = OutputDocument.FromModel(New ResultTableOutputModel(values))
        Dim encoded = PortableOutputCodec.WriteDocument(source)
        Dim restored = DirectCast(PortableOutputCodec.ReadDocument(encoded).Artifacts(0), OutputTableArtifact).Model.Values
        For c As Integer = 0 To values.GetLength(1) - 1
            If values(0, c) Is Nothing Then : Assert.IsNull(restored(0, c)) : Continue For : End If
            Assert.AreEqual(values(0, c).GetType(), restored(0, c).GetType())
            If TypeOf values(0, c) Is Double Then
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(values(0, c))), BitConverter.DoubleToInt64Bits(CDbl(restored(0, c))))
            ElseIf TypeOf values(0, c) Is Single Then
                CollectionAssert.AreEqual(BitConverter.GetBytes(CSng(values(0, c))), BitConverter.GetBytes(CSng(restored(0, c))))
            ElseIf TypeOf values(0, c) Is Decimal Then
                CollectionAssert.AreEqual(Decimal.GetBits(CDec(values(0, c))), Decimal.GetBits(CDec(restored(0, c))))
            Else
                Assert.AreEqual(values(0, c), restored(0, c))
            End If
        Next
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(encoded)))
    End Sub
End Class
