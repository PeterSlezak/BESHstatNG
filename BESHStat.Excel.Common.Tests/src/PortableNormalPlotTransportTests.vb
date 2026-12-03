Option Explicit On
Option Strict On

Imports System
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableNormalPlotTransportTests
    Private Shared Sub Capture(name As String, json As String)
        Dim destination = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If String.IsNullOrEmpty(destination) Then Return
        Dim runtime = If(GetType(Object).Assembly.GetName().Name = "mscorlib", "net48", "net10")
        Dim folder = Path.Combine(destination, runtime)
        Directory.CreateDirectory(folder)
        File.WriteAllText(Path.Combine(folder, name & ".json"), json, New System.Text.UTF8Encoding(False))
    End Sub

    Private Shared Sub EqualBits(expected As Double(), actual As Double())
        Assert.AreEqual(expected.Length, actual.Length)
        For i = 0 To expected.Length - 1
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected(i)), BitConverter.DoubleToInt64Bits(actual(i)), "IEEE slot " & i)
        Next
    End Sub

    Private Shared Sub Same(expected As DetrendedNormalPlotSpec, actual As DetrendedNormalPlotSpec)
        Assert.AreEqual(expected.Available, actual.Available)
        Assert.AreEqual(expected.Diagnostic, actual.Diagnostic)
        Assert.AreEqual(expected.ScoreMethod, actual.ScoreMethod) : Assert.AreEqual(expected.LineMethod, actual.LineMethod)
        Assert.AreEqual(expected.ChartTitle, actual.ChartTitle) : Assert.AreEqual(expected.XAxisTitle, actual.XAxisTitle) : Assert.AreEqual(expected.YAxisTitle, actual.YAxisTitle)
        EqualBits(expected.X, actual.X) : EqualBits(expected.Delta, actual.Delta)
        EqualBits(expected.ZeroLineX, actual.ZeroLineX) : EqualBits(expected.ZeroLineY, actual.ZeroLineY)
        CollectionAssert.AreEqual(expected.SourceOrdinals, actual.SourceOrdinals)
    End Sub

    <DataTestMethod>
    <DataRow("Blom", "SPSS")><DataRow("Blom", "OLS")><DataRow("Blom", "R")>
    <DataRow("Rankit", "SPSS")><DataRow("Rankit", "OLS")><DataRow("Rankit", "R")>
    <DataRow("Van Der Waerden", "SPSS")><DataRow("Van Der Waerden", "OLS")><DataRow("Van Der Waerden", "R")>
    Public Sub ActualProducerMatrixPreservesEveryStoredFact(score As String, line As String)
        Dim stepSize = Math.Pow(2.0R, -30)
        Dim cases As Double()() = {New Double() {250, 0.5, -3, 1.25, 2, 2, 8, 40, -0.75, 12.5},
            New Double() {4, 1, 4, 2, 1}, New Double() {1, 1 + stepSize, 1 + 2 * stepSize, 1 + 3 * stepSize, 1 + 4 * stepSize}}
        Dim datasetIndex As Integer = 0
        For Each values In cases
            Dim before = DirectCast(values.Clone(), Double())
            Dim source = DetrendedNormalPlotSpec.Build(DetrendedNormalPlot.Compute(values, score, line))
            Dim json = PortableOutputCodec.WriteDetrendedNormalPlot(source)
            Dim actual = PortableOutputCodec.ReadDetrendedNormalPlot(json)
            Same(source, actual)
            Assert.AreEqual(json, PortableOutputCodec.WriteDetrendedNormalPlot(actual))
            EqualBits(before, values)
            Capture("normal-" & score.Replace(" ", "-") & "-" & line & "-case-" & datasetIndex.ToString(System.Globalization.CultureInfo.InvariantCulture), json)
            datasetIndex += 1
        Next
    End Sub

    <TestMethod>
    Public Sub MissingAndConstantUnavailablePreserveLabelsAndNoFalseGeometry()
        Dim constant = DetrendedNormalPlot.Build(NormalPlotSeriesData.Project(New NormalPlotObservationOrder({2.0R, 2.0R, 2.0R}), Nothing,
            {1.0R, 2.0R, 3.0R}, "Blom", New Double(,) {{2, 0}, {2, 1}}, "OLS"))
        Dim sources = {DetrendedNormalPlotSpec.Build(Nothing), DetrendedNormalPlotSpec.Build(constant)}
        Dim index As Integer = 0
        For Each source In sources
            Assert.IsFalse(source.Available)
            Dim actual = PortableOutputCodec.ReadDetrendedNormalPlot(PortableOutputCodec.WriteDetrendedNormalPlot(source))
            Same(source, actual) : Assert.AreEqual(0, actual.PointCount) : Assert.AreEqual(0, actual.ZeroLineX.Length)
            Capture("normal-unavailable-" & index.ToString(System.Globalization.CultureInfo.InvariantCulture), PortableOutputCodec.WriteDetrendedNormalPlot(source))
            index += 1
        Next
    End Sub

    <TestMethod>
    Public Sub StoredSourcePermutationAndCopiesRetainGroupRowIdentity()
        Dim values = {4.0R, 1, 4, 2, 1}, rows = {47, 12, 99, 31, 18}
        Dim provenance = Enumerable.Range(0, values.Length).Select(Function(i) New UnivariateObservationSource(1, i, i + 1, 1, rows(i), 4, "", "", "", "")).ToArray()
        Dim groups As New OrderedPlotGroups(New GroupedNumericData({"duplicate", "duplicate"}, New Double()() {New Double() {7}, values}), observationSources:=provenance)
        Dim source = DetrendedNormalPlotSpec.Build(DetrendedNormalPlot.Compute(values, "Blom", "OLS"))
        Dim restored = PortableOutputCodec.ReadDetrendedNormalPlot(PortableOutputCodec.WriteDetrendedNormalPlot(source))
        CollectionAssert.AreEqual({12, 18, 31, 47, 99}, restored.PointOrder(groups, 1).Select(Function(point) point.PhysicalRowId.Value).ToArray())
        Dim x = restored.X, ordinals = restored.SourceOrdinals
        x(0) = 999 : ordinals(0) = 999
        Same(source, restored)
    End Sub

    <TestMethod>
    Public Sub UnavailableUnknownLabelsPreserveAllUtf16CodeUnits()
        Dim label = "unknown" & Convert.ToChar(0) & Convert.ToChar(&HD800)
        Dim raw = NormalPlotSeriesData.Project(New NormalPlotObservationOrder({1.0R, 2.0R, 3.0R}), Nothing, {0.0R, 1.0R, 2.0R}, label,
            New Double(,) {{1, 0}, {3, 2}}, "OLS")
        Dim source = DetrendedNormalPlotSpec.Build(DetrendedNormalPlot.Build(raw))
        Assert.IsFalse(source.Available)
        Same(source, PortableOutputCodec.ReadDetrendedNormalPlot(PortableOutputCodec.WriteDetrendedNormalPlot(source)))
    End Sub

    <TestMethod>
    Public Sub MalformedPermutationReferenceAndVersionRejectWithoutRecomputation()
        Dim source = DetrendedNormalPlotSpec.Build(DetrendedNormalPlot.Compute({1.0R, 2.0R, 3.0R}, "Blom", "OLS"))
        Assert.IsTrue(source.Available)
        Dim json = PortableOutputCodec.WriteDetrendedNormalPlot(source)
        Dim badPermutation = json.Replace("""sourceOrdinals"":[0,1,2]", """sourceOrdinals"":[0,0,2]")
        Assert.AreNotEqual(json, badPermutation)
        Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDetrendedNormalPlot(badPermutation))
        Dim badZero = json.Replace("""zeroLineY"":[""0000000000000000"",""0000000000000000""]", """zeroLineY"":[""3FF0000000000000"",""0000000000000000""]")
        Assert.AreNotEqual(json, badZero)
        Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDetrendedNormalPlot(badZero))
        Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDetrendedNormalPlot(json.Replace("""version"":1", """version"":999")))
        Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDetrendedNormalPlot(json & "{}"))
    End Sub
End Class
