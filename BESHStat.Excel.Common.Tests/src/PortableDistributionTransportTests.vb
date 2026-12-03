Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Runtime.Serialization.Json
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableDistributionTransportTests
    Private Shared Sub Capture(name As String, json As String)
        Dim destination = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If String.IsNullOrEmpty(destination) Then Return
        Dim folder = Path.Combine(destination, If(GetType(Object).Assembly.GetName().Name = "mscorlib", "net48", "net10"))
        Directory.CreateDirectory(folder)
        File.WriteAllText(Path.Combine(folder, name & ".json"), json, New UTF8Encoding(False))
    End Sub
    Private Shared Function Bits(value As Double) As String
        Return BitConverter.DoubleToInt64Bits(value).ToString("X16", CultureInfo.InvariantCulture)
    End Function
    Private Shared Sub SameNumbers(a As Double(), b As Double())
        CollectionAssert.AreEqual(a.Select(AddressOf Bits).ToArray(), b.Select(AddressOf Bits).ToArray())
    End Sub
    Private Shared Function OldViolinJson(value As ViolinConnectionSpec) As String
        Using stream As New MemoryStream()
            Dim serializer As New DataContractJsonSerializer(GetType(ViolinConnectionSpec))
            serializer.WriteObject(stream, value)
            Return Encoding.UTF8.GetString(stream.ToArray())
        End Using
    End Function
    Private Shared Function ViolinRoundTrip(source As ViolinConnectionSpec, name As String) As ViolinConnectionSpec
        Dim old = OldViolinJson(source), json = PortableOutputCodec.WriteViolinConnections(source)
        Dim actual = PortableOutputCodec.ReadViolinConnections(json)
        Assert.AreEqual(json, PortableOutputCodec.WriteViolinConnections(actual))
        Assert.AreEqual(old, OldViolinJson(source), "Opt-in transport does not change original legacy source bytes.")
        Assert.AreEqual(source.Version, actual.Version) : Assert.AreEqual(source.Series.Length, actual.Series.Length)
        For i = 0 To source.Series.Length - 1
            Dim a = source.Series(i), b = actual.Series(i)
            Assert.AreEqual(a.Role, b.Role) : Assert.AreEqual(a.Name, b.Name) : Assert.AreEqual(a.Points.Length, b.Points.Length)
            For j = 0 To a.Points.Length - 1
                Dim x = a.Points(j), y = b.Points(j)
                Assert.AreEqual(x.GroupOrdinal, y.GroupOrdinal) : Assert.AreEqual(x.GroupName, y.GroupName)
                Assert.AreEqual(x.GroupValueType, y.GroupValueType) : Assert.AreEqual(x.GroupValueText, y.GroupValueText)
                CollectionAssert.AreEqual(x.SourceObservationOrdinals, y.SourceObservationOrdinals)
                Assert.AreEqual(Bits(x.X), Bits(y.X)) : Assert.AreEqual(x.Y.HasValue, y.Y.HasValue)
                If x.Y.HasValue Then Assert.AreEqual(Bits(x.Y.Value), Bits(y.Y.Value))
                Assert.AreEqual(x.StartsSegment, y.StartsSegment)
            Next
            Dim left = a.VisibleEdges(-2, 20), right = b.VisibleEdges(-2, 20)
            Assert.AreEqual(left.Length, right.Length)
            For j = 0 To left.Length - 1 : SameNumbers(left(j).X, right(j).X) : SameNumbers(left(j).Y, right(j).Y) : Next
        Next
        Capture(name, json)
        Return actual
    End Function

    <DataTestMethod>
    <DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)><DataRow(4)><DataRow(5)><DataRow(6)><DataRow(7)>
    Public Sub ActualViolinSelectionsRetainTypedCategoriesInputOrdinalsZeroAndSubnormalBits(mask As Integer)
        Dim negativeZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim values = {Double.NaN, negativeZero, Double.NaN, negativeZero, Double.Epsilon, 2 * Double.Epsilon, 1.0R, 1.0R}
        Dim groups As Object() = {"excluded", "zero", "zero", "zero", 7, 7, True, True}
        Dim result = ViolinPlotCore.Compute(values, groups, New ViolinPlotOptions With {.BandwidthRule = ViolinBandwidthRule.Manual, .ManualBandwidth = 1.0R, .GridPoints = 32})
        Dim spec As New ViolinConnectionSpec(result, New ViolinPlotDomainData(result), New ViolinConnectionOptions With {
            .ConnectMeans = (mask And 1) <> 0, .ConnectMinima = (mask And 2) <> 0, .ConnectMaxima = (mask And 4) <> 0})
        Dim actual = ViolinRoundTrip(spec, "violin-connections-selection-" & mask.ToString(CultureInfo.InvariantCulture))
        For Each series In actual.Series
            CollectionAssert.AreEqual(New Integer() {1, 3}, series.Points(0).SourceObservationOrdinals, "These are original Compute input ordinals, not invented worksheet rows.")
            Assert.AreEqual("System.Int32", series.Points(1).GroupValueType)
            Assert.AreEqual("System.Boolean", series.Points(2).GroupValueType)
            If series.Role = "minimum" OrElse series.Role = "maximum" Then Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(series.Points(0).Y.Value))
            If series.Role = "minimum" Then Assert.AreEqual(1L, BitConverter.DoubleToInt64Bits(series.Points(1).Y.Value))
        Next
    End Sub

    <TestMethod>
    Public Sub ActualUnavailableMeanPreservesPathBreakAndNeighbourSegmentStart()
        Dim result = ViolinPlotCore.Compute({1.0R, 3, 1.0E308R, 1.0E308R, 10, 12}, {"a", "a", "b", "b", "c", "c"},
            New ViolinPlotOptions With {.BandwidthRule = ViolinBandwidthRule.Manual, .ManualBandwidth = 1.0E294R, .GridPoints = 32})
        Dim actual = ViolinRoundTrip(New ViolinConnectionSpec(result, New ViolinPlotDomainData(result, 0, 20),
            New ViolinConnectionOptions With {.ConnectMeans = True, .ConnectMinima = True, .ConnectMaxima = True}), "violin-connections-unavailable-mean")
        Assert.IsFalse(actual.Series(0).Points(1).Y.HasValue)
        Assert.IsTrue(actual.Series(0).Points(1).StartsSegment) : Assert.IsTrue(actual.Series(0).Points(2).StartsSegment)
    End Sub

    Private Shared Function BoxSnapshot(source As PairedDifferencePlotData) As String
        Dim b As New StringBuilder()
        b.Append(source.Label).Append("|").Append(source.Available).Append("|").Append(source.Diagnostic).Append("|")
        b.Append(String.Join(",", source.Differences.Select(AddressOf Bits))).Append("|")
        b.Append(If(source.SourceRows Is Nothing, "NULL", String.Join(",", source.SourceRows))).Append("|")
        If source.Axis IsNot Nothing Then b.Append(String.Join(",", {Bits(source.Axis.Min), Bits(source.Axis.Max), Bits(source.Axis.Scale)}))
        If source.Series Is Nothing Then Return b.ToString()
        b.Append("|").Append(String.Join(",", source.Series.Labels)).Append("|").Append(String.Join(",", source.Series.GroupPositions.Select(AddressOf Bits)))
        Dim axis = source.Series.Axis
        b.Append("|").Append(String.Join(",", {Bits(axis.Min), Bits(axis.Max), Bits(axis.Scale)}))
        For Each g In source.Series.Groups
            Dim a = g.Aggregate, s = g.Segments
            b.Append("|").Append(g.GroupOrdinal).Append(":").Append(a.N)
            For Each values In {g.ObservationX, a.RawValues, a.SortedValues, a.SmallOutliers, a.LargeOutliers}
                b.Append("|").Append(String.Join(",", values.Select(AddressOf Bits)))
            Next
            b.Append("|").Append(String.Join(",", a.SmallOutlierFlags)).Append("|").Append(String.Join(",", a.LargeOutlierFlags))
            b.Append("|").Append(String.Join(",", a.SortedToInput))
            b.Append("|").Append(String.Join(",", {a.LQuartile, a.Median, a.UQuartile, a.IQR, a.Mean, a.Minimum, a.Maximum,
                g.LowerWhiskerLength, g.UpperWhiskerLength, s.Blank, s.Median, s.Q3, s.Q3Minus, s.MedianMinus}.Select(AddressOf Bits)))
        Next
        Return b.ToString()
    End Function
    Private Shared Function PairedRoundTrip(source As PairedDifferencePlotData, name As String) As PairedDifferencePlotData
        Dim before = BoxSnapshot(source), json = PortableOutputCodec.WritePairedDifferences(source), actual = PortableOutputCodec.ReadPairedDifferences(json)
        Assert.AreEqual(before, BoxSnapshot(actual)) : Assert.AreEqual(before, BoxSnapshot(source))
        Assert.AreEqual(json, PortableOutputCodec.WritePairedDifferences(actual))
        If actual.Differences.Length > 0 Then
            Dim copy = actual.Differences : copy(0) = 999
            Assert.AreEqual(before, BoxSnapshot(actual))
        End If
        Capture(name, json)
        Return actual
    End Function

    <TestMethod>
    Public Sub ActualPairedCoreDifferencesRetainFirstMinusSecondAndPhysicalSourceRows()
        Dim data As Double(,) = {{20, 17}, {10, 12}, {15, 10}, {12, 10}, {80, 30}}, names = {"Reading", "Reading"}, rows = {12, 15, 16, 20, 27}
        Dim model As New PairedTtest(data, names)
        model.compute()
        Dim source = PairedDifferencePlotData.Prepare(model.Differences, names(0), names(1), rows)
        Assert.IsTrue(source.Available, source.Diagnostic)
        Dim actual = PairedRoundTrip(source, "paired-differences-actual-core")
        CollectionAssert.AreEqual(New Double() {3, -2, 5, 2, 50}, actual.Differences)
        CollectionAssert.AreEqual(rows, actual.SourceRows) : StringAssert.Contains(actual.Label, "[first]")
        CollectionAssert.AreEqual(New Double() {50}, actual.Series.Groups(0).Aggregate.LargeOutliers)
    End Sub

    <DataTestMethod>
    <DataRow("singleton")><DataRow("constant")><DataRow("ties")><DataRow("negative")><DataRow("zero")>
    <DataRow("empty")><DataRow("nan")><DataRow("overflow")><DataRow("rows-mismatch")>
    Public Sub PairedStoredGeometryAndUnavailableRawFactsAreComplete(kind As String)
        Dim values As Double() = {1, 2, 3, 4, 50}, rows As Integer() = Nothing
        Select Case kind
            Case "singleton" : values = {2}
            Case "constant" : values = {4, 4, 4, 4}
            Case "ties" : values = {1, 1, 2, 2, 3, 3}
            Case "negative" : values = {-1, -2, -3, -4, -50}
            Case "zero" : values = {BitConverter.Int64BitsToDouble(Long.MinValue), 0.0R, 0.0R}
            Case "empty" : values = {}
            Case "nan" : values = {BitConverter.Int64BitsToDouble(&H7FF8000000000031L), 2}
            Case "overflow" : values = {-Double.MaxValue, Double.MaxValue}
            Case "rows-mismatch" : rows = {1}
        End Select
        Dim source = PairedDifferencePlotData.Prepare(values, "First", "Second", rows)
        PairedRoundTrip(source, "paired-differences-" & kind)
        If {"empty", "nan", "overflow", "rows-mismatch"}.Contains(kind) Then Assert.IsFalse(source.Available)
    End Sub

    <TestMethod>
    Public Sub DistributionShapesRolesPermutationsAndBreaksRejectMalformedPayloads()
        Dim result = ViolinPlotCore.Compute({1.0R, 2, 4, 5}, {"a", "a", "b", "b"})
        Dim violin = PortableOutputCodec.WriteViolinConnections(New ViolinConnectionSpec(result, New ViolinPlotDomainData(result), New ViolinConnectionOptions With {.ConnectMeans = True}))
        For Each invalid In {violin.Replace("mean", "unknown"), violin.Replace("""startsSegment"":true", """startsSegment"":false"), violin.Replace("""sourceVersion"":1", """sourceVersion"":2"), violin & "{}"}
            Assert.AreNotEqual(violin, invalid) : Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadViolinConnections(invalid))
        Next
        Dim paired = PortableOutputCodec.WritePairedDifferences(PairedDifferencePlotData.Prepare({3.0R, -2, 5, 2}, "A", "B"))
        For Each invalid In {paired.Replace("""n"":4", """n"":3"), paired.Replace("""sortedToInput"":[1,3,0,2]", """sortedToInput"":[1,1,0,2]"),
            paired.Replace("""smallFlags"":[false,false,false,false]", """smallFlags"":[true,false,false,false]"), paired & "{}"}
            Assert.AreNotEqual(paired, invalid) : Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadPairedDifferences(invalid))
        Next
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadViolinConnections(Nothing))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadPairedDifferences(Nothing))
    End Sub
End Class
