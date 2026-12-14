Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class PortableSymmetryPlotTests
    <TestMethod>
    Public Sub OrderedDistanceGeometryKeepsNativeAxisRolesAndOriginalAdmittedSources()
        Dim admitted = {20.0R, 0, 10, 2, 4}
        Dim positions = {1, 2, 5, 7, 10}
        Dim mapped = New UnivariateObservationSource() {
            New UnivariateObservationSource(0, 0, positions(0), 1, 8, 2, "book", "sheet", "Data", "B8:B17"),
            New UnivariateObservationSource(0, 1, positions(1), 1, 9, 2, "book", "sheet", "Data", "B8:B17"),
            New UnivariateObservationSource(0, 4, positions(4), 1, 0, 2, "book", "sheet", "Data", "B8:B17")}
        Dim label = "Sample " & Convert.ToChar(&H3B1).ToString()
        Dim prepared = SymmetryPlotSpec.Build(0, label, admitted, AssumptionSymmetryMethod.MiaoGelGastwirth, mapped)
        CollectionAssert.AreEqual(New Double() {20, 0, 10, 2, 4}, admitted)
        admitted(0) = -99
        mapped(0) = Nothing
        Dim restored = RoundTrip("symmetry-odd-partial-source", prepared)
        Assert.AreEqual(label, restored.GroupLabel)
        Assert.AreEqual("group-1", restored.GroupId)
        Assert.AreEqual(4.0R, restored.Median.Value)
        CollectionAssert.AreEqual(New Integer() {1, 3, 4, 2, 0}, restored.SortedOrdinals.ToArray())
        Assert.AreEqual(20.0R, restored.Observations(0))
        Assert.AreEqual(8, restored.Sources.Single(Function(source) source.ObservationIndex = 0).WorksheetRow)
        Assert.AreEqual(9, restored.Sources.Single(Function(source) source.ObservationIndex = 1).WorksheetRow)
        Assert.AreEqual(0, restored.Sources.Single(Function(source) source.ObservationIndex = 4).WorksheetRow)
        Assert.IsFalse(restored.Sources.Any(Function(source) source.ObservationIndex = 2))
        Assert.AreEqual("Upper distance to median", restored.Plot.XAxisTitle)
        Assert.AreEqual("Lower distance to median", restored.Plot.YAxisTitle)
        Dim native = SymmetrySeriesData.FromSorted({0, 2, 4, 10, 20}, 4.0R)
        SameBits({16, 6}, restored.Plot.Series(0).XValues)
        SameBits({4, 2}, restored.Plot.Series(0).YValues)
        SameBits({16, 0}, restored.Plot.Series(1).XValues)
        SameBits(native.XValues, restored.Plot.Series(0).XValues)
        SameBits(native.YValues, restored.Plot.Series(0).YValues)
        SameBits(native.ReferenceX, restored.Plot.Series(1).XValues)
        SameBits(native.ReferenceY, restored.Plot.Series(1).YValues)
        SameBits({0, native.Axis.Max, native.Axis.Scale}, {restored.Plot.XMinimum, restored.Plot.XMaximum, restored.Plot.XMajorUnit})
        SameBits({0, native.Axis.Max, native.Axis.Scale}, {restored.Plot.YMinimum, restored.Plot.YMaximum, restored.Plot.YMajorUnit})
        Assert.IsTrue(restored.Plot.Series(0).Markers)
        Assert.IsFalse(restored.Plot.Series(0).Connect)
        Assert.IsFalse(restored.Plot.Series(1).Markers)
        Assert.IsTrue(restored.Plot.Series(1).Connect)
    End Sub

    <TestMethod>
    Public Sub EvenAndTiedSamplesPreserveSignedBitsAndLegacyReferenceEndpoints()
        Dim even = RoundTrip("symmetry-even", SymmetryPlotSpec.Build(1, "Even", {3, -6, 12, -1}, AssumptionSymmetryMethod.CabilioMasaro))
        Assert.AreEqual(1.0R, even.Median.Value)
        SameBits({11, 2}, even.Plot.Series(0).XValues)
        SameBits({7, 2}, even.Plot.Series(0).YValues)
        SameBits({11, 2}, even.Plot.Series(1).XValues)

        Dim ties = {2.0R, BitConverter.Int64BitsToDouble(Long.MinValue), 1, 0, -1}
        Dim signed = RoundTrip("symmetry-signed-zero", SymmetryPlotSpec.Build(0, "Signed", ties, AssumptionSymmetryMethod.MiaoGelGastwirth))
        SameBits(ties, signed.Observations.ToArray())
        CollectionAssert.AreEqual(New Integer() {4, 1, 3, 2, 0}, signed.SortedOrdinals.ToArray())
        Assert.AreEqual(0, signed.Sources.Count)

        Dim left = RoundTrip("symmetry-left-dominant", SymmetryPlotSpec.Build(0, "Left", {2, -3, 5, -21, 0}, AssumptionSymmetryMethod.MiaoGelGastwirth))
        SameBits({5, 2}, left.Plot.Series(0).XValues)
        SameBits({21, 3}, left.Plot.Series(0).YValues)
        SameBits({21, 3}, left.Plot.Series(1).XValues)
    End Sub

    <TestMethod>
    Public Sub UnavailableGeometryDoesNotInventATestOrDrawableSeries()
        Dim unavailable = RoundTrip("symmetry-singleton", SymmetryPlotSpec.Build(0, "Small", {7}, AssumptionSymmetryMethod.CabilioMasaro))
        Assert.IsFalse(unavailable.Available)
        StringAssert.Contains(unavailable.Diagnostic, "at least two admitted observations")
        Assert.AreEqual(0, unavailable.Plot.Series.Count)
        Assert.IsFalse(unavailable.Median.HasValue)
        Assert.AreEqual(7.0R, unavailable.Observations.Single())

        Dim constant = RoundTrip("symmetry-constant", SymmetryPlotSpec.Build(0, "Constant", {7, 7, 7, 7}, AssumptionSymmetryMethod.CabilioMasaro))
        Assert.IsTrue(constant.Available)
        SameBits({0, 0}, constant.Plot.Series(0).XValues)
        SameBits({0, 0}, constant.Plot.Series(1).YValues)

        Dim extreme = RoundTrip("symmetry-unrepresentable", SymmetryPlotSpec.Build(0, "Extreme", {-Double.MaxValue, Double.MaxValue},
            AssumptionSymmetryMethod.MiaoGelGastwirth))
        Assert.IsFalse(extreme.Available)
        StringAssert.Contains(extreme.Diagnostic, "finitely representable")
        Assert.AreEqual(0, extreme.Plot.Series.Count)
        Assert.AreEqual(0.0R, extreme.Median.Value)

        Dim oversized = SymmetryPlotSpec.Build(0, "Too many optional points", New Double(99999) {}, AssumptionSymmetryMethod.CabilioMasaro)
        Assert.IsFalse(oversized.Available)
        StringAssert.Contains(oversized.Diagnostic, "50,000-point limit")
        Assert.AreEqual(0, oversized.Plot.Series.Count)
        Using canceled As New CancellationTokenSource()
            canceled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() SymmetryPlotSpec.Build(0, "Canceled", {0, 1}, AssumptionSymmetryMethod.MiaoGelGastwirth,
                    cancellation:=canceled.Token))
        End Using
    End Sub

    <TestMethod>
    Public Sub ReaderRefusesForgedDistanceReferenceMethodAndPhysicalObservation()
        Dim source = New UnivariateObservationSource(0, 0, 1, 1, 8, 2, "book", "sheet", "Data", "B8:B12")
        Dim prepared = SymmetryPlotSpec.Build(0, "Example", {20, 0, 10, 2, 4}, AssumptionSymmetryMethod.MiaoGelGastwirth, {source})
        Dim wire = PortableOutputCodec.WriteSymmetryPlot(prepared)
        For Each change In {
            ("duplicate-ordinal", """ordinals"":[1,3,4,2,0]", """ordinals"":[1,3,4,2,1]"),
            ("positive-out-of-range", """ordinals"":[1,3,4,2,0]", """ordinals"":[1,3,4,2,99]"),
            ("forged-group", """group"":0", """group"":2"),
            ("forged-relative-coordinate", """selectedRow"":1", """selectedRow"":2"),
            ("invalid-row", """worksheetRow"":8", """worksheetRow"":1048577"),
            ("invalid-method", """method"":""miao-gel-gastwirth""", """method"":""unsupported"""),
            ("forged-median", """median"":""4010000000000000""", """median"":""4020000000000000""")}
            RejectPlot(wire, change.Item1, change.Item2, change.Item3)
        Next
        Dim scatter = PortableOutputCodec.WritePlot(prepared.Plot)
        RejectPlot(wire, "forged-upper-distance", B64(scatter), B64(scatter.Replace("""4030000000000000"",""4018000000000000""", """402E000000000000"",""4018000000000000""")))
        RejectPlot(wire, "axis-roles", B64(scatter), B64(scatter.Replace(B64("Upper distance to median"), B64("Lower distance to median"))))
        RejectPlot(wire, "forged-reference", B64(scatter), B64(scatter.Replace("""4030000000000000"",""0000000000000000""", """4030000000000000"",""3FF0000000000000""")))
        Assert.ThrowsException(Of ArgumentException)(Sub() SymmetryPlotSpec.Build(0, "Example", {20, 0, 10, 2, 4},
            AssumptionSymmetryMethod.MiaoGelGastwirth, {source, source}))
    End Sub

    <TestMethod>
    Public Sub DocumentBindsPassiveSymmetryToTheActualPrimaryResultTable()
        Dim groups = {New Double() {20, 0, 10, 2, 4}, New Double() {7}}
        Dim labels = {"Example", "Small"}
        Dim method = AssumptionSymmetryMethod.CabilioMasaro
        Dim input As New GroupedNumericData(labels, groups)
        Dim actual = SharedAnalysisApplicationService.Run(AnalysisIds.Symmetry, input, New SymmetryAnalysisOptions(method, includeDescriptive:=False))
        Dim wire = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(actual.Document))
        Dim decoded = PortableOutputCodec.ReadDocument(wire)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(decoded))
        Assert.AreEqual(1, decoded.Artifacts.OfType(Of OutputTableArtifact)().Count())
        Dim plotArtifacts = decoded.Artifacts.OfType(Of OutputPlotArtifact)().ToArray()
        Assert.AreEqual(2, plotArtifacts.Length)
        Assert.IsTrue(plotArtifacts(0).Data.SymmetryPlot.Available)
        Assert.IsFalse(plotArtifacts(1).Data.SymmetryPlot.Available)
        Assert.ThrowsException(Of ArgumentException)(Sub() PortableOutputCodec.WriteDocument(New OutputDocument(
            decoded.Artifacts.Where(Function(artifact) artifact.Id <> "plot-symmetry-group-2"))))
        Dim table = decoded.Artifacts.OfType(Of OutputTableArtifact)().Single().Model
        Assert.AreEqual(2, table.PvalueCells.Count)
        Dim first = plotArtifacts(0).Data.SymmetryPlot.Inference
        Assert.IsNotNull(first)
        SameBits({CDbl(table.Values(2, 1)), CDbl(table.Values(3, 1))}, {first.Statistic.Value, first.Probability.Value})
        Dim badMethod = wire.Replace(B64("Cabilio-Masaro"), B64("Miao-Gel-Gastwirth"))
        Assert.AreNotEqual(wire, badMethod)
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadDocument(badMethod))
        Dim badGroup = wire.Replace(B64("plot-symmetry-group-1"), B64("plot-symmetry-group-3"))
        Assert.AreNotEqual(wire, badGroup)
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadDocument(badGroup))
        RejectDocument(wire, "document-statistic", Bits(first.Statistic.Value), "3FE0000000000000")
        RejectDocument(wire, "document-probability", Bits(first.Probability.Value), "3FE0000000000000")
        Const originalRoles As String = """pvalueCells"":[{""row"":2,""column"":1},{""row"":2,""column"":2}]"
        RejectDocument(wire, "document-pvalue-row", originalRoles, """pvalueCells"":[{""row"":1,""column"":1},{""row"":2,""column"":2}]")
        RejectDocument(wire, "document-pvalue-removed", originalRoles, """pvalueCells"":[]")
        Dim nested = plotArtifacts(0).Data.Payload
        Dim withoutInference = Regex.Replace(nested, ",""inference"":\{""statistic"":""[0-9A-F]{16}"",""probability"":""[0-9A-F]{16}""\}", "")
        RejectDocument(wire, "document-missing-inference", B64(nested), B64(withoutInference))

        Dim noPlot = SharedAnalysisApplicationService.Run(AnalysisIds.Symmetry, input,
            New SymmetryAnalysisOptions(method, includeDescriptive:=False, includeSymmetryPlot:=False))
        Dim tableOnly = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(noPlot.Document))
        Assert.AreEqual(tableOnly, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(tableOnly)))
        RejectDocument(tableOnly, "table-only-role", originalRoles, """pvalueCells"":[]")
        RejectDocument(tableOnly, "table-only-probability", Bits(first.Probability.Value), "4000000000000000")
        RejectDocument(tableOnly, "table-only-infinite-statistic", Bits(first.Statistic.Value), "7FF0000000000000")
        Capture("symmetry-result-document", wire)
        Capture("rejected-symmetry-document-method", badMethod)
        Capture("rejected-symmetry-document-group", badGroup)
    End Sub

    <TestMethod>
    Public Sub ActualUnavailableSymmetryAndHomogeneityKeepPairedBlankInferenceAndWarnings()
        Dim groups = {New Double() {1.0E308R, 1.1E308R, 1.0E308R}, New Double() {0, 1, 1, 2, 3, 7, 12}}
        Dim symmetry = SharedAnalysisApplicationService.Run(AnalysisIds.Symmetry, New GroupedNumericData({"Extreme", "Worked"}, groups),
            New SymmetryAnalysisOptions(includeDescriptive:=False))
        Dim wire = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(symmetry.Document))
        Dim decoded = PortableOutputCodec.ReadDocument(wire)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(decoded))
        Dim table = decoded.Artifacts.OfType(Of OutputTableArtifact)().Single().Model
        Assert.IsNull(table.Values(2, 1))
        Assert.IsNull(table.Values(3, 1))
        Assert.AreEqual(0.093643175235510R, CDbl(table.Values(3, 2)), 0.000000000002R)
        Dim first = decoded.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(artifact) artifact.Id = "plot-symmetry-group-1").Data.SymmetryPlot
        Assert.IsNotNull(first.Inference)
        Assert.IsFalse(first.Inference.Statistic.HasValue)
        Assert.IsFalse(first.Inference.Probability.HasValue)
        Assert.AreEqual(1, decoded.Artifacts.OfType(Of OutputDiagnosticArtifact)().Count(Function(artifact) artifact.Code = "ASSUMPTION_INFERENCE_UNAVAILABLE"))
        Dim absent = """" & "kind" & """:""null"",""data"":null"
        Dim pair = "{" & absent & "},{""kind"":""double"",""data"":"""
        Dim forged = pair.Replace("{" & absent & "},", "{""kind"":""double"",""data"":""0000000000000000""},")
        RejectDocument(wire, "forged-unavailable-statistic", pair, forged)
        Capture("symmetry-unavailable-result-document", wire)

        Dim homogeneity = SharedAnalysisApplicationService.Run(AnalysisIds.HomogeneityOfVariance,
            New GroupedNumericData({"Single"}, {New Double() {1, 2, 3, 5, 6, 7}}),
            New HomogeneityAnalysisOptions(includeDescriptive:=False, includeBoxPlot:=False))
        Dim oneGroup = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(homogeneity.Document))
        Dim restored = PortableOutputCodec.ReadDocument(oneGroup)
        Assert.AreEqual(oneGroup, PortableOutputCodec.WriteDocument(restored))
        Dim primary = restored.Artifacts.OfType(Of OutputTableArtifact)().Single().Model
        For row = 3 To 12 Step 3
            Assert.IsNull(primary.Values(row - 1, 1))
            Assert.IsNull(primary.Values(row, 1))
        Next
        Assert.AreEqual(4, restored.Artifacts.OfType(Of OutputDiagnosticArtifact)().Count(Function(artifact) artifact.Code = "ASSUMPTION_INFERENCE_UNAVAILABLE"))
        Assert.AreEqual(4, primary.PvalueCells.Count)
        Capture("homogeneity-unavailable-one-group-document", oneGroup)
    End Sub

    Private Shared Function RoundTrip(name As String, spec As SymmetryPlotSpec) As SymmetryPlotSpec
        Dim json = PortableOutputCodec.WriteSymmetryPlot(spec)
        Dim restored = PortableOutputCodec.ReadSymmetryPlot(json)
        Assert.AreEqual(json, PortableOutputCodec.WriteSymmetryPlot(restored))
        Capture(name, json)
        Return restored
    End Function

    Private Shared Sub RejectPlot(wire As String, name As String, before As String, after As String)
        Assert.AreNotEqual(before, after, name)
        Dim changed = wire.Replace(before, after)
        Assert.AreNotEqual(wire, changed, name)
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadSymmetryPlot(changed), name)
        Capture("rejected-symmetry-" & name, changed)
    End Sub

    Private Shared Sub RejectDocument(wire As String, name As String, before As String, after As String)
        Assert.AreNotEqual(before, after, name)
        Dim changed = wire.Replace(before, after)
        Assert.AreNotEqual(wire, changed, name)
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadDocument(changed), name)
        Capture("rejected-symmetry-" & name, changed)
    End Sub

    Private Shared Function Bits(value As Double) As String
        Return BitConverter.DoubleToInt64Bits(value).ToString("X16", System.Globalization.CultureInfo.InvariantCulture)
    End Function

    Private Shared Sub SameBits(expected As Double(), actual As Double())
        CollectionAssert.AreEqual(expected.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray(),
                                  actual.Select(AddressOf BitConverter.DoubleToInt64Bits).ToArray())
    End Sub

    Private Shared Function B64(value As String) As String
        'The data contract writer escapes forward slashes inside JSON strings.
        Return Convert.ToBase64String(Encoding.Unicode.GetBytes(value)).Replace("/", "\/")
    End Function

    Private Shared Sub Capture(name As String, json As String)
        Dim directoryPath = Environment.GetEnvironmentVariable("BESH_SYMMETRY_CAPTURE")
        If String.IsNullOrEmpty(directoryPath) Then Return
        Directory.CreateDirectory(directoryPath)
        File.WriteAllText(Path.Combine(directoryPath, name & ".json"), json, New UTF8Encoding(False, True))
    End Sub
End Class
