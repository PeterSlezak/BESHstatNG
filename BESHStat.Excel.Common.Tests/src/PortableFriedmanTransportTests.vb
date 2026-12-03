Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Runtime.Serialization.Json
Imports System.Text
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableFriedmanTransportTests
    Private Shared Function Bits(value As Double) As String
        Return BitConverter.DoubleToInt64Bits(value).ToString("X16", CultureInfo.InvariantCulture)
    End Function
    Private Shared Function OldJson(spec As FriedmanPlotSpec) As String
        Using stream As New MemoryStream()
            Dim serializer As New DataContractJsonSerializer(GetType(FriedmanPlotSpec))
            serializer.WriteObject(stream, spec)
            Return Encoding.UTF8.GetString(stream.ToArray())
        End Using
    End Function
    Private Shared Sub Capture(name As String, json As String)
        Dim destination = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If String.IsNullOrEmpty(destination) Then Return
        Dim folder = Path.Combine(destination, If(GetType(Object).Assembly.GetName().Name = "mscorlib", "net48", "net10"))
        Directory.CreateDirectory(folder)
        File.WriteAllText(Path.Combine(folder, name & ".json"), json, New UTF8Encoding(False))
    End Sub
    Private Shared Function Prepared(kind As String, Optional permute As Boolean = False) As FriedmanPlotSpec
        Dim values(11, 3) As Double
        For row = 0 To 11
            For column = 0 To 3
                values(row, column) = row + column + 1
                If kind = "tied" AndAlso column = 1 Then values(row, column) = values(row, 0)
                If kind = "identical" Then values(row, column) = row
            Next
        Next
        If kind = "one" Then values = New Double(,) {{1, 2, 3, 4}}
        If kind = "empty" Then values = DirectCast(Array.CreateInstance(GetType(Double), 0, 4), Double(,))
        If kind = "nan" Then values(0, 0) = Double.NaN
        If permute Then
            Dim shuffled(values.GetLength(0) - 1, 3) As Double
            For row = 0 To values.GetLength(0) - 1
                For column = 0 To 3 : shuffled(row, column) = values(row, 3 - column) : Next
            Next
            values = shuffled
        End If
        Dim names = If(permute, New String() {"D", "same", "", "same"}, New String() {"same", "", "same", "D"})
        If kind = "invalid-label" Then names(0) = "bad" & ChrW(1)
        If kind = "long-label" Then names(0) = New String("x"c, 2000)
        Dim alpha = If(kind = "invalid-alpha", Double.NaN, If(kind = "negative-zero-alpha", BitConverter.Int64BitsToDouble(Long.MinValue), 0.05R))
        Return FriedmanReportPolicy.Prepare(values, names, alpha, New FriedmanPlotOptions(True, True)).Plots
    End Function
    Private Shared Function RoundTrip(source As FriedmanPlotSpec, name As String) As FriedmanPlotSpec
        Dim old = OldJson(source), json = PortableOutputCodec.WriteFriedmanPlot(source), actual = PortableOutputCodec.ReadFriedmanPlot(json)
        Assert.AreEqual(old, OldJson(source), "Opt-in transport does not change original raw source serialization.")
        Assert.AreEqual(old, OldJson(actual), "All stored legacy DataMembers retain their existing representation.")
        Assert.AreEqual(json, PortableOutputCodec.WriteFriedmanPlot(actual))
        Assert.AreEqual(source.Version, actual.Version) : Assert.AreEqual(source.SourceStatus, actual.SourceStatus)
        Assert.AreEqual(source.IsAvailable, actual.IsAvailable) : Assert.AreEqual(source.Diagnostic, actual.Diagnostic)
        Assert.AreEqual(source.MethodIdentifier, actual.MethodIdentifier) : Assert.AreEqual(source.SourceIdentity, actual.SourceIdentity)
        Assert.AreEqual(Bits(source.Alpha), Bits(actual.Alpha)) : Assert.AreEqual(Bits(source.DomainMaximum), Bits(actual.DomainMaximum))
        Assert.AreEqual(source.CD.HasValue, actual.CD.HasValue)
        If source.CD.HasValue Then Assert.AreEqual(Bits(source.CD.Value), Bits(actual.CD.Value))
        Assert.AreEqual(source.TreatmentCount, actual.TreatmentCount) : Assert.AreEqual(source.BlockCount, actual.BlockCount)
        Assert.AreEqual(source.NoWithinBlockDiscrimination, actual.NoWithinBlockDiscrimination)
        Assert.AreEqual(source.HasTies, actual.HasTies) : Assert.AreEqual(source.PValueDecisionDisagreement, actual.PValueDecisionDisagreement)
        Assert.AreEqual(source.Points.Length, actual.Points.Length) : Assert.AreEqual(source.Groups.Length, actual.Groups.Length)
        For i = 0 To source.Points.Length - 1
            Dim a = source.Points(i), b = actual.Points(i)
            Assert.AreEqual(a.Ordinal, b.Ordinal) : Assert.AreEqual(a.Label, b.Label)
            Assert.AreEqual(Bits(a.MeanRank), Bits(b.MeanRank)) : Assert.AreEqual(Bits(a.SumRank), Bits(b.SumRank))
            Assert.AreEqual(Bits(a.NormalizedX), Bits(b.NormalizedX))
        Next
        For i = 0 To source.Groups.Length - 1
            Dim a = source.Groups(i), b = actual.Groups(i)
            CollectionAssert.AreEqual(a.Members, b.Members) : Assert.AreEqual(a.Lane, b.Lane)
            Assert.AreEqual(Bits(a.LeftRank), Bits(b.LeftRank)) : Assert.AreEqual(Bits(a.RightRank), Bits(b.RightRank))
        Next
        'These are existing consumer getters, intentionally called after decode. The
        'reader itself never asks the scene owner to calculate native dimensions.
        Assert.AreEqual(source.NativeAvailable, actual.NativeAvailable) : Assert.AreEqual(source.NativeDiagnostic, actual.NativeDiagnostic)
        If actual.Points.Length > 0 Then
            Dim copy = actual.Points : copy(0) = Nothing
            Assert.IsNotNull(actual.Points(0))
        End If
        If actual.Groups.Length > 0 Then
            Dim members = actual.Groups(0).Members : members(0) = -99
            Assert.AreNotEqual(-99, actual.Groups(0).Members(0))
        End If
        Capture(name, json)
        Return actual
    End Function

    <DataTestMethod>
    <DataRow("ordinary")><DataRow("tied")><DataRow("identical")><DataRow("one")><DataRow("empty")><DataRow("nan")>
    <DataRow("invalid-alpha")><DataRow("negative-zero-alpha")><DataRow("invalid-label")><DataRow("long-label")>
    Public Sub ActualReportProducerStoresRanksProvenanceAndUnavailablePartialFacts(kind As String)
        If kind = "invalid-alpha" OrElse kind = "negative-zero-alpha" Then
            Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() Prepared(kind), "The owning report rejects invalid alpha before a plot object exists.")
            Return
        End If
        Dim source = Prepared(kind), actual = RoundTrip(source, "friedman-" & kind)
        If kind = "identical" Then Assert.AreEqual(True, actual.NoWithinBlockDiscrimination.Value)
        If kind = "long-label" Then
            Assert.IsFalse(actual.IsAvailable) : Assert.AreEqual(4, actual.Points.Length, "Plot-only unavailability retains completed rank/group facts.")
        End If
    End Sub

    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub CultureAndPermutedTreatmentsKeepSourceIdentityAndPointOrdinals(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim source = Prepared("ordinary", True), actual = RoundTrip(source, "friedman-permuted-" & If(culture = "", "invariant", culture))
            CollectionAssert.AreEqual(New Integer() {4, 3, 2, 1}, actual.Points.Select(Function(point) point.Ordinal).ToArray())
            Assert.AreEqual(source.SourceIdentity, actual.SourceIdentity)
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub ExplicitSourceFlagsRankCoordinatesGroupsAndVersionRejectMalformedContracts()
        Dim json = PortableOutputCodec.WriteFriedmanPlot(Prepared("ordinary"))
        Dim invalids = {json.Replace("""sourceStatus"":0", """sourceStatus"":8"), json.Replace("""sourceVersion"":1", """sourceVersion"":2"),
            json.Replace("""ordinal"":1", """ordinal"":2"), json.Replace("""lane"":0", """lane"":1"),
            json.Replace("""normalizedX"":""0000000000000000""", """normalizedX"":""3FF0000000000000"""), json & "{}"}
        For Each invalid In invalids
            Assert.AreNotEqual(json, invalid)
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadFriedmanPlot(invalid))
        Next
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.WriteFriedmanPlot(Nothing))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadFriedmanPlot(Nothing))
    End Sub
    <TestMethod>
    Public Sub ControlledUnavailableStoragePreservesNaNPayloadAndNegativeZeroWithoutInventingInference()
        'Actual report preparation rejects these alpha values before a spec exists.
        'This explicitly known private-field fixture tests only stored published-model
        'fidelity, starting from a genuinely unavailable insufficient-blocks spec.
        Dim alphas = {BitConverter.Int64BitsToDouble(&H7FF8000000000031L), BitConverter.Int64BitsToDouble(Long.MinValue)}
        Dim field = GetType(FriedmanPlotSpec).GetField("alphaValue", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic)
        Assert.IsNotNull(field)
        For i = 0 To alphas.Length - 1
            Dim source = Prepared("one")
            Assert.IsFalse(source.IsAvailable)
            field.SetValue(source, alphas(i))
            Dim actual = RoundTrip(source, "friedman-controlled-storage-alpha-" & i.ToString(CultureInfo.InvariantCulture))
            Assert.IsFalse(actual.IsAvailable)
            Assert.AreEqual(Bits(alphas(i)), Bits(actual.Alpha))
            Assert.AreEqual(source.SourceStatus, actual.SourceStatus)
            Assert.AreEqual(source.Diagnostic, actual.Diagnostic)
            Assert.AreEqual(0, actual.Points.Length)
            Assert.AreEqual(0, actual.Groups.Length)
        Next
    End Sub

End Class
