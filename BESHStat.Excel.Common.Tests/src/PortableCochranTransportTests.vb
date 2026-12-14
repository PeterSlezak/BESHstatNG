Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports System.Globalization
Imports System.Text
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableCochranTransportTests

    <TestMethod>
    Public Sub NamedCochranDocumentChecksItsRecordedSummaryGroupFlagsAndPValueRole()
        Dim source = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "TestData", "TypedOutput", "homogeneity-cochran-office-current.json"))
        Dim restored = PortableOutputCodec.ReadDocument(source)
        Assert.AreEqual(source, PortableOutputCodec.WriteDocument(restored))
        Dim plot = restored.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(artifact) artifact.Id = "plot-cochran")
        Dim typed = plot.Data.CochranPlot.Source
        Dim summaryStart = source.IndexOf(Encoded("Cochran C variance-outlier test"), StringComparison.Ordinal)
        Dim groupStart = source.IndexOf(Encoded("Cochran group [identity]"), StringComparison.Ordinal)
        Assert.IsTrue(summaryStart >= 0 AndAlso groupStart > summaryStart)
        Const replacementBits As String = "3FC0000000000000"
        For Each fact In {("C", typed.Statistic), ("p (upper bound)", typed.ProbabilityBound)}
            Dim before = """,""data"":""" & Encoded(fact.Item1) & """},{""kind"":""double"",""data"":""" & Bits(fact.Item2)
            Dim after = before.Substring(0, before.Length - 16) & replacementBits
            Assert.ThrowsException(Of FormatException)(
                Sub() PortableOutputCodec.ReadDocument(ReplaceAtOrAfter(source, summaryStart, before, after)), fact.Item1)
        Next
        Dim maximumAndFlag = String.Format(CultureInfo.InvariantCulture,
            "{{""kind"":""boolean"",""data"":""{0}""}},{{""kind"":""boolean"",""data"":""{1}""}}",
            typed.Groups(0).IsObservedMaximum.ToString().ToLowerInvariant(), typed.Groups(0).IsFlagged.ToString().ToLowerInvariant())
        Dim flipped = maximumAndFlag.Substring(0, maximumAndFlag.LastIndexOf("""data"":""", StringComparison.Ordinal)) &
            """data"":""" & (Not typed.Groups(0).IsFlagged).ToString().ToLowerInvariant() & """}"
        Assert.ThrowsException(Of FormatException)(
            Sub() PortableOutputCodec.ReadDocument(ReplaceAtOrAfter(source, groupStart, maximumAndFlag, flipped)), "flagged group")
        Assert.ThrowsException(Of FormatException)(
            Sub() PortableOutputCodec.ReadDocument(ReplaceAtOrAfter(source, summaryStart,
                """pvalueCells"":[{""row"":10,""column"":2}]", """pvalueCells"":[]")), "p-value role")
        For Each fact In {("statistic", typed.Statistic), ("probability", typed.ProbabilityBound)}
            Dim before = """" & fact.Item1 & """:""" & Bits(fact.Item2)
            Dim after = """" & fact.Item1 & """:""" & replacementBits
            Dim changed = ReplaceAtOrAfter(plot.Data.Payload, 0, before, after)
            Dim original = Encoded(plot.Data.Payload)
            Assert.ThrowsException(Of FormatException)(
                Sub() PortableOutputCodec.ReadDocument(ReplaceAtOrAfter(source, 0, original, Encoded(changed))), fact.Item1)
        Next
    End Sub

    Private Shared Function Bits(value As Double) As String
        Return BitConverter.DoubleToInt64Bits(value).ToString("X16", CultureInfo.InvariantCulture)
    End Function

    Private Shared Function Encoded(value As String) As String
        Return Convert.ToBase64String(Encoding.Unicode.GetBytes(value)).Replace("/", "\/")
    End Function

    Private Shared Function ReplaceAtOrAfter(body As String, start As Integer, before As String, after As String) As String
        Assert.AreNotEqual(before, after)
        Dim position = body.IndexOf(before, start, StringComparison.Ordinal)
        Assert.IsTrue(position >= start, before)
        Return body.Substring(0, position) & after & body.Substring(position + before.Length)
    End Function

    Private Shared Sub SameNumbers(a As Double(), b As Double())
        CollectionAssert.AreEqual(a.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray(), b.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
    End Sub
    Private Shared Sub Same(a As CochranVarianceSpec, b As CochranVarianceSpec)
        Assert.AreEqual(a.Available, b.Available) : Assert.AreEqual(a.Diagnostic, b.Diagnostic)
        SameNumbers({a.Width, a.Height}, {b.Width, b.Height}) : CollectionAssert.AreEqual(a.Labels.ToArray(), b.Labels.ToArray())
        If a.Scale Is Nothing Then : Assert.IsNull(b.Scale)
        Else : SameNumbers({a.Scale.Min, a.Scale.Max, a.Scale.Scale}, {b.Scale.Min, b.Scale.Max, b.Scale.Scale}) : End If
        If a.Source Is Nothing Then : Assert.IsNull(b.Source) : Return : End If
        Dim x = a.Source, y = b.Source
        Assert.AreEqual(x.SourceIdentity, y.SourceIdentity) : Assert.AreEqual(x.Diagnostic, y.Diagnostic)
        SameNumbers({x.Alpha, x.Statistic, x.Critical, x.ProbabilityBound, x.SumVariance, x.OverallVariance, x.StatisticComplement, x.CriticalVariance, x.PooledVariance, x.VarianceScale, x.ScaledVarianceSum},
            {y.Alpha, y.Statistic, y.Critical, y.ProbabilityBound, y.SumVariance, y.OverallVariance, y.StatisticComplement, y.CriticalVariance, y.PooledVariance, y.VarianceScale, y.ScaledVarianceSum})
        Assert.AreEqual(x.Reject, y.Reject) : Assert.AreEqual(x.BoundaryUnresolved, y.BoundaryUnresolved)
        Assert.AreEqual(x.ProbabilityCalibration, y.ProbabilityCalibration) : Assert.AreEqual(x.CriticalCalibration, y.CriticalCalibration)
        Assert.AreEqual(x.Replicates, y.Replicates) : Assert.AreEqual(x.GroupDegreesOfFreedom, y.GroupDegreesOfFreedom)
        CollectionAssert.AreEqual(x.MaximumIds.ToArray(), y.MaximumIds.ToArray())
        Assert.AreEqual(x.Groups.Count, y.Groups.Count)
        For i = 0 To x.Groups.Count - 1
            Dim g = x.Groups(i), h = y.Groups(i)
            Assert.AreEqual(g.Id, h.Id) : Assert.AreEqual(g.Label, h.Label) : Assert.AreEqual(g.Count, h.Count)
            SameNumbers({g.Variance, g.Share}, {h.Variance, h.Share})
            Assert.AreEqual(g.IsObservedMaximum, h.IsObservedMaximum) : Assert.AreEqual(g.IsFlagged, h.IsFlagged)
        Next
        Assert.AreEqual(a.AccessibleDescription(), b.AccessibleDescription())
        If a.Available Then Assert.AreEqual(a.ToSvg(), b.ToSvg())
    End Sub
    <DataTestMethod> <DataRow("ordinary")> <DataRow("tied")> <DataRow("constant")> <DataRow("unequal")> <DataRow("large")> <DataRow("label")>
    Public Sub ActualVarianceInferenceAndGeometryAreStoredFacts(kind As String)
        Dim values As Double()() = {New Double() {1, 2, 4}, New Double() {2, 3, 5}, New Double() {1, 5, 11}}
        If kind = "tied" Then values = {New Double() {1, 2, 3}, New Double() {2, 3, 4}, New Double() {5, 6, 7}}
        If kind = "constant" Then values = {New Double() {1, 1, 1}, New Double() {2, 2, 2}, New Double() {3, 3, 3}}
        If kind = "unequal" Then values(1) = {1, 2, 3, 4}
        If kind = "large" Then values = values.Select(Function(g) g.Select(Function(v) v * 1.0E+150R).ToArray()).ToArray()
        Dim input As New AssumptionReportInput(values, {If(kind = "label", New String("x"c, 241), "same 雪"), "same 雪", "C"})
        Dim prepared = CochranCPrepared.Prepare(input, New CochranCOptions(True), 0.05R)
        Dim source = CochranVarianceSpec.Build(prepared.Result)
        Dim json = PortableOutputCodec.WriteCochranPlot(source), restored = PortableOutputCodec.ReadCochranPlot(json)
        Same(source, restored) : Assert.AreEqual(json, PortableOutputCodec.WriteCochranPlot(restored))
        Dim capture = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If Not String.IsNullOrEmpty(capture) Then
            Dim directory = Path.Combine(capture, If(GetType(Object).Assembly.GetName().Name = "mscorlib", "net48", "net10"))
            System.IO.Directory.CreateDirectory(directory)
            File.WriteAllText(Path.Combine(directory, "cochran-" & kind & "-plot.json"), json)
        End If
    End Sub
    <TestMethod>
    Public Sub MissingAndMalformedCochranSpecsCannotInventGeometry()
        Dim source = CochranVarianceSpec.Build(Nothing)
        Same(source, PortableOutputCodec.ReadCochranPlot(PortableOutputCodec.WriteCochranPlot(source)))
        Dim json = PortableOutputCodec.WriteCochranPlot(source)
        For Each invalid In {json & "{}", json.Replace("""version"":1", """version"":2"), json.Replace("""labels"":[]", """labels"":null"), "null"}
            Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadCochranPlot(invalid))
        Next
    End Sub
    <TestMethod>
    Public Sub SelfConsistentButOutOfDomainInferenceCannotBecomeAvailableTransport()
        Dim input As New AssumptionReportInput({New Double() {1, 2, 3}, New Double() {2, 3, 4}}, {"A", "B"})
        Dim valid = CochranCPrepared.Prepare(input, New CochranCOptions(True), 0.05R).Result
        For Each kind In {"alpha", "count", "id", "duplicate", "replication", "work"}
            Dim selectedKind = kind
            'Construct an explicitly known internal negative fixture. No production
            'reader activates CLR types or calls a statistical algorithm.
            Dim groups = valid.Groups.Select(Function(g, index)
                Dim id = If(selectedKind = "duplicate", "duplicate", If(selectedKind = "id" AndAlso index = 0, " ", g.Id))
                Dim count = If(selectedKind = "count", 1, If(selectedKind = "replication" AndAlso index = 0, 4, If(selectedKind = "work", 10000, g.Count)))
                Return DirectCast(Activator.CreateInstance(GetType(CochranGroup), Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic,
                    Nothing, New Object() {id, g.Label, count, g.Variance, g.Share, g.IsObservedMaximum, g.IsFlagged}, CultureInfo.InvariantCulture), CochranGroup)
            End Function).ToArray()
            Dim source = DirectCast(Activator.CreateInstance(GetType(CochranCResult), Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic, Nothing,
                New Object() {If(kind = "alpha", Double.NaN, valid.Alpha), valid.Diagnostic, groups, valid.Statistic, valid.Critical, valid.ProbabilityBound,
                    valid.SumVariance, valid.OverallVariance, valid.StatisticComplement, valid.BoundaryUnresolved, valid.SourceIdentity,
                    valid.CriticalVariance, valid.PooledVariance, valid.VarianceScale, valid.ScaledVarianceSum}, CultureInfo.InvariantCulture), CochranCResult)
            Dim raw = CochranVarianceSpec.Build(source)
            Assert.IsTrue(raw.Available, "This negative exercises a static source-domain guard, beyond geometry/derived-caption agreement.")
            Assert.ThrowsException(Of ArgumentException)(Function() PortableOutputCodec.WriteCochranPlot(raw), selectedKind)
        Next
    End Sub
End Class
