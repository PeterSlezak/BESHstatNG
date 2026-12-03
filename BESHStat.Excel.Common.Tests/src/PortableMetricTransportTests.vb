Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableMetricTransportTests
    Private Shared Sub Check(name As String, source As AnalysisMetricArtifact())
        Dim json = PortableOutputCodec.WriteMetrics(source), restored = PortableOutputCodec.ReadMetrics(json)
        Assert.AreEqual(source.Length, restored.Count)
        For i = 0 To source.Length - 1
            Assert.AreEqual(source(i).Name, restored(i).Name) : Assert.AreEqual(source(i).Role, restored(i).Role) : Assert.AreEqual(source(i).Unit, restored(i).Unit)
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(source(i).Value), BitConverter.DoubleToInt64Bits(restored(i).Value))
        Next
        Assert.AreEqual(json, PortableOutputCodec.WriteMetrics(restored))
        Dim capture = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If Not String.IsNullOrEmpty(capture) Then
            Dim directory = Path.Combine(capture, If(GetType(Object).Assembly.GetName().Name = "mscorlib", "net48", "net10"))
            System.IO.Directory.CreateDirectory(directory)
            File.WriteAllText(Path.Combine(directory, name & ".json"), json)
        End If
    End Sub
    <DataTestMethod> <DataRow("anova.oneway")> <DataRow("nonparametric.kruskal-wallis")>
    Public Sub ActualHandlerMetricsRetainOrderRolesValuesAndUnits(id As String)
        Dim input As New GroupedNumericData({"A", "B", "C"}, New Double()() {New Double() {1, 2, 4, 5}, New Double() {3, 4, 5, 7}, New Double() {6, 7, 8, 10}})
        Dim result = SharedAnalysisApplicationService.RunDocument(id, input)
        Assert.IsTrue(result.Metrics.Count > 0)
        Check("metrics-" & id.Replace("."c, "-"c), result.Metrics.ToArray())
    End Sub
    <TestMethod>
    Public Sub SpecialBitsCustomRolesAndMalformedMetricsRemainExplicit()
        Dim values = {BitConverter.Int64BitsToDouble(Long.MinValue), Double.Epsilon, Double.MaxValue, 9.640677063823476E-37R, BitConverter.Int64BitsToDouble(&H7FF8000000000031L), Double.PositiveInfinity, Double.NegativeInfinity}
        Dim source = values.Select(Function(v, i) New AnalysisMetricArtifact("same 雪", v, If(i Mod 2 = 0, AnalysisMetricRole.PValue, AnalysisMetricRole.Statistic), "unit" & Convert.ToChar(&HD800))).ToArray()
        Check("metrics-special-bits", source)
        Dim json = PortableOutputCodec.WriteMetrics(source)
        For Each malformed In {json & "{}", json.Replace("""role"":1", """role"":2"), json.Replace("""version"":1", """version"":2"), json.Replace("""metrics"":[", """metrics"":null,""ignoredMetrics"":["), "null"}
            Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadMetrics(malformed))
        Next
        Assert.ThrowsException(Of ArgumentException)(Function() PortableOutputCodec.WriteMetrics(Enumerable.Repeat(source(0), 1025)))
    End Sub
End Class
