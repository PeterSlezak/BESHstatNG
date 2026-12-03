Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports System.Globalization
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableIntervalTransportTests
    Private Shared Sub Same(expected As ConfidenceIntervalSnapshot, actual As ConfidenceIntervalSnapshot)
        If expected Is Nothing Then : Assert.IsNull(actual) : Return : End If
        Assert.AreEqual(expected.Id, actual.Id) : Assert.AreEqual(expected.Label, actual.Label)
        Assert.AreEqual(expected.Available, actual.Available) : Assert.AreEqual(expected.Diagnostic, actual.Diagnostic)
        CollectionAssert.AreEqual({BitConverter.DoubleToInt64Bits(expected.Estimate), BitConverter.DoubleToInt64Bits(expected.LowerLimit), BitConverter.DoubleToInt64Bits(expected.UpperLimit), BitConverter.DoubleToInt64Bits(expected.Alpha)},
            {BitConverter.DoubleToInt64Bits(actual.Estimate), BitConverter.DoubleToInt64Bits(actual.LowerLimit), BitConverter.DoubleToInt64Bits(actual.UpperLimit), BitConverter.DoubleToInt64Bits(actual.Alpha)})
        Assert.AreEqual(expected.StandardError.HasValue, actual.StandardError.HasValue)
        If expected.StandardError.HasValue Then Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected.StandardError.Value), BitConverter.DoubleToInt64Bits(actual.StandardError.Value))
    End Sub
    Private Shared Function RoundTrip(key As String, source As ConfidenceIntervalSnapshot()) As ConfidenceIntervalSnapshot()
        Dim json = PortableOutputCodec.WriteIntervals(source), restored = PortableOutputCodec.ReadIntervals(json).ToArray()
        Assert.AreEqual(source.Length, restored.Length)
        For i = 0 To source.Length - 1 : Same(source(i), restored(i)) : Next
        Assert.AreEqual(json, PortableOutputCodec.WriteIntervals(restored))
        Dim capture = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If Not String.IsNullOrEmpty(capture) Then
            Dim directory = Path.Combine(capture, If(GetType(Object).Assembly.GetName().Name = "mscorlib", "net48", "net10"))
            System.IO.Directory.CreateDirectory(directory)
            File.WriteAllText(Path.Combine(directory, key & ".json"), json)
        End If
        Return restored
    End Function
    <DataTestMethod> <DataRow(0.05R)> <DataRow(0.03R)> <DataRow(0.999999999999R)>
    Public Sub ActualMethodIdentitiesAndIntervalsFeedSameForest(alpha As Double)
        Dim report = ContingencyReportPolicy.TwoByTwo(ContingencyInputPolicy.FromDialog(12, 8, 5, 15).Data,
            New TwoByTwoReportOptions With {.Alpha = alpha, .OddsRatio = True, .RiskRatio = True})
        Assert.IsTrue(report.Success)
        Dim source = report.Intervals.ToArray(), decoded = RoundTrip("intervals-ratios-" & alpha.ToString("R", CultureInfo.InvariantCulture), source)
        CollectionAssert.AreEqual(source.Select(Function(i) i.Id).ToArray(), decoded.Select(Function(i) i.Id).ToArray())
        Dim before = ContingencyForestPlot.BuildOddsRatio(source), after = ContingencyForestPlot.BuildOddsRatio(decoded)
        Assert.AreEqual(PortableOutputCodec.WritePlot(before), PortableOutputCodec.WritePlot(after))
        Assert.AreEqual(PortableOutputCodec.WritePlot(ContingencyForestPlot.BuildRiskRatio(source)), PortableOutputCodec.WritePlot(ContingencyForestPlot.BuildRiskRatio(decoded)))
    End Sub
    <TestMethod>
    Public Sub ActualOrdinalUntruncatedEndpointsAndUnavailableSupportRemainTyped()
        Dim ordinal = ContingencyReportPolicy.RxC(ContingencyInputPolicy.FromDialog(3, 1, 1, 3).Data, New RxCReportOptions With {.Ordinal = True})
        Dim copy = RoundTrip("intervals-ordinal", ordinal.Intervals.ToArray())
        Dim sourcePlots = OrdinalAssociationPlot.Build(ordinal.Intervals), copies = OrdinalAssociationPlot.Build(copy)
        For i = 0 To copies.Count - 1
            Assert.AreEqual(PortableOutputCodec.WritePlot(sourcePlots(i)), PortableOutputCodec.WritePlot(copies(i)))
        Next
        Dim unsupported = ContingencyReportPolicy.TwoByTwo(ContingencyInputPolicy.FromDialog(50000, 100000, 150000, 200000).Data, New TwoByTwoReportOptions With {.OddsRatio = True})
        Dim restored = RoundTrip("intervals-over-support", unsupported.Intervals.ToArray())
        Assert.IsFalse(restored.Single(Function(i) i.Id = "or.cornfield").Available)
    End Sub
    <TestMethod>
    Public Sub NullDuplicatesAndUnavailableBitsAreNotInventedInference()
        Dim raw = New ConfidenceIntervalSnapshot() {Nothing, New ConfidenceIntervalSnapshot("same", "雪", -0.0R, Double.NegativeInfinity, Double.PositiveInfinity, Double.NaN, Double.Epsilon, "raw fields", False)}
        RoundTrip("intervals-raw-fields", {raw(0), raw(1), raw(1)})
        Dim json = PortableOutputCodec.WriteIntervals(raw)
        For Each invalid In {json & "{}", json.Replace("""version"":1", """version"":2"), json.Replace("""available"":false", """available"":""false"""),
            json.Replace("""items"":[", """items"":null,""ignoredItems"":["), "null"}
            Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadIntervals(invalid))
        Next
        Assert.ThrowsException(Of ArgumentException)(Function() PortableOutputCodec.WriteIntervals(Enumerable.Repeat(raw(1), 1025)))
        Dim immutable = DirectCast(PortableOutputCodec.ReadIntervals(json), System.Collections.Generic.IList(Of ConfidenceIntervalSnapshot))
        Assert.ThrowsException(Of NotSupportedException)(Sub() immutable.Add(raw(1)))
        Assert.AreEqual(0, PortableOutputCodec.ReadIntervals(PortableOutputCodec.WriteIntervals(Array.Empty(Of ConfidenceIntervalSnapshot)())).Count)
    End Sub
End Class
