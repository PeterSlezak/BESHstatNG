Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class GroupedPlotTransportLimitTests
    <TestMethod>
    Public Sub AdmittedLargeBoxRetainsInferenceAndFullInMemoryDataWhenTransportIsUnavailable()
        Dim groups = {Enumerable.Range(0, 100001).Select(Function(i) CDbl(i Mod 19) + 0.125).ToArray(), New Double() {2, 3, 4}}
        Dim result = SharedAnalysisApplicationService.Run("anova.oneway", New GroupedNumericData({"A", "B"}, groups),
            New OneWayAnovaAnalysisOptions With {.IncludeBoxPlot = True})
        Dim detail = DirectCast(result.Detail, OneWayAnovaApplicationResult), plot = detail.Supplements.PlotArtifacts.Single()
        Assert.AreEqual(100001, detail.Supplements.BoxPlot.Groups(0).Aggregate.N)
        Assert.AreEqual(100001, plot.Data.BoxPlot.Groups(0).Aggregate.N)
        Assert.IsTrue(plot.Data.Available)
        Assert.IsFalse(plot.Data.TransportAvailable)
        Assert.AreEqual("", plot.Data.Payload)
        Assert.AreEqual(3.7509799678364861, detail.FStatistic, 0.000000000001)
        Dim document = OutputDocument.FromPreparedAnalysis(result.Document)
        Assert.AreEqual(result.Tables.Count, document.Artifacts.OfType(Of OutputTableArtifact)().Count())
        Assert.IsNull(document.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data)
        Assert.IsTrue(document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(d) d.Code = "plot.transport-unavailable"))
        Assert.IsNotNull(PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(document)))
    End Sub
    <TestMethod>
    Public Sub EnclosingDocumentBudgetIsIsolatedFromIndividuallyValidComparisonData()
        Dim names = Enumerable.Range(0, 4).Select(Function(g) Convert.ToChar(65 + g) & New String("x"c, 29999)).ToArray()
        Dim groups = Enumerable.Range(0, 4).Select(Function(g) New Double() {1 + g, 2 + g, 3 + g}).ToArray()
        Dim result = SharedAnalysisApplicationService.Run("anova.oneway", New GroupedNumericData(names, groups),
            New OneWayAnovaAnalysisOptions With {.IncludeFisherLsd = True})
        Dim prepared = DirectCast(result.Detail, OneWayAnovaApplicationResult).Supplements.PlotArtifacts.Single()
        Assert.IsTrue(prepared.Data.TransportAvailable)
        Assert.AreEqual(6, prepared.Data.ComparisonData.Estimates.Length)
        Dim raw As New OutputDocument(result.Document.Tables.Select(Function(t) DirectCast(New OutputTableArtifact("table-" & t.Index, t.Model), OutputArtifact)).Concat(New OutputArtifact() {prepared}))
        Dim ex = Assert.ThrowsException(Of ArgumentException)(Sub() PortableOutputCodec.WriteDocument(raw))
        Assert.AreEqual("Semantic text budget exceeded.", ex.Message)
        Dim document = OutputDocument.FromPreparedAnalysis(result.Document)
        Assert.IsNull(document.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data)
        Assert.AreEqual(result.Tables.Count, document.Artifacts.OfType(Of OutputTableArtifact)().Count())
        Assert.IsNotNull(PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(document)))
        Assert.AreEqual(6, prepared.Data.ComparisonData.Estimates.Length)
        Assert.IsTrue(prepared.Data.ScatterGeometry.Available)
    End Sub
    <TestMethod>
    Public Sub ComparisonSnapshotRemainsImmutableAndOrdinaryTransportStaysExact()
        Dim model As New MultipleComparisonPlotData With {.ProcedureName = "LSD", .Alpha = 0.05,
            .Labels = {"A - B"}, .Estimates = {-1.0}, .LowerLimits = {-2.0}, .UpperLimits = {0.0}}
        Dim plot = OutputPlotData.FromComparison(model), original = plot.Payload
        model.Estimates(0) = 999
        Dim decoded = plot.ComparisonData
        decoded.Estimates(0) = 777
        Assert.AreEqual(-1.0, plot.ComparisonData.Estimates(0))
        Assert.AreEqual(original, PortableOutputCodec.WriteMcp(plot.ComparisonData))
        Assert.IsTrue(plot.TransportAvailable)
        Assert.AreEqual("", plot.TransportDiagnostic)
    End Sub
    <TestMethod>
    Public Sub InvalidComparisonPayloadIsNotClassifiedAsAQuotaFailure()
        Dim malformed As New MultipleComparisonPlotData With {.ProcedureName = "LSD", .Alpha = 0.05,
            .Labels = {"A - B"}, .Estimates = {-1.0}, .LowerLimits = {-2.0, -3.0}, .UpperLimits = {0.0}}
        Assert.ThrowsException(Of ArgumentException)(Sub() OutputPlotData.FromComparison(malformed))
    End Sub
    <TestMethod>
    Public Sub AdmittedOversizedNonNullBoxLabelPreservesPreparedAnalysis()
        'One bounded 16 MiB UTF16 label: the legacy typed admission has no text cap.
        Dim label = New String("x"c, PortableOutputCodec.MaximumCharacters + 1)
        Dim input As New GroupedNumericData({label, "B"}, {New Double() {1, 2, 3}, New Double() {2, 3, 4}})
        Dim baseline = OneWayAnovaApplicationService.Run(input)
        Dim result = OneWayAnovaApplicationService.Run(input, New OneWayAnovaAnalysisOptions With {.IncludeBoxPlot = True})
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(baseline.FStatistic), BitConverter.DoubleToInt64Bits(result.FStatistic))
        Dim plot = result.Supplements.PlotArtifacts.Single().Data
        Assert.IsFalse(plot.TransportAvailable)
        Assert.IsTrue(plot.Available)
        Assert.AreEqual(label.Length, plot.BoxPlot.Labels(0).Length)
        Assert.AreEqual(3, plot.BoxPlot.Groups(0).Aggregate.N)
        Assert.AreEqual(2, result.Tables.Count)
    End Sub
    <TestMethod>
    Public Sub ComparisonCodecQuotaRetainsEveryStoredPairWithoutInference()
        'Synthetic completed DTO only; no statistical model or reference fit runs.
        Const count As Integer = 100001
        Dim data As New MultipleComparisonPlotData With {.ProcedureName = "LSD", .Alpha = 0.05,
            .Labels = Enumerable.Repeat("A - B", count).ToArray(), .Estimates = Enumerable.Repeat(-1.0, count).ToArray(),
            .LowerLimits = Enumerable.Repeat(-2.0, count).ToArray(), .UpperLimits = New Double(count - 1) {}}
        Dim plot = OutputPlotData.FromComparison(data)
        Assert.IsFalse(plot.TransportAvailable)
        Assert.IsFalse(plot.Available) 'Existing 1024-series geometry limit remains binding.
        Assert.AreEqual("", plot.Payload)
        Assert.AreEqual(count, plot.ComparisonData.Estimates.Length)
        Assert.AreEqual(-1.0, plot.ComparisonData.Estimates(count - 1))
        Assert.AreEqual(-2.0, plot.ComparisonData.LowerLimits(count - 1))
        Assert.AreEqual(0.0, plot.ComparisonData.UpperLimits(count - 1))
        Assert.IsFalse(plot.ScatterGeometry.Available)
        data.Estimates(count - 1) = 999
        Assert.AreEqual(-1.0, plot.ComparisonData.Estimates(count - 1))
    End Sub
    <TestMethod>
    Public Sub OversizedSourceMetadataRetainsProvenanceAccessibilityAndIndependentArtifacts()
        Dim address = New String("x"c, PortableOutputCodec.MaximumCharacters + 1)
        Dim source As New UnivariateObservationSource(0, 0, 1, 1, 101, 2, "book", "sheet", "Sheet", address)
        Dim input As New SourcedGroupedNumericData({"A", "B"}, {New Double() {1, 2, 3}, New Double() {2, 3, 4}}, {source})
        Dim result = SharedAnalysisApplicationService.Run("anova.oneway", input, New OneWayAnovaAnalysisOptions With {.IncludeBoxPlot = True})
        Dim prepared = DirectCast(result.Detail, OneWayAnovaApplicationResult).Supplements.PlotArtifacts.Single()
        Assert.IsTrue(prepared.Data.TransportAvailable) 'The nested box codec is valid; enclosing provenance is separately bounded.
        Assert.AreEqual(address.Length, prepared.Data.Sources.Single().Address.Length)
        Dim trailing As New OutputDiagnosticArtifact(prepared.Id & "-transport-unavailable", OutputDiagnosticSeverity.Warning, "independent", "Retain this artifact.")
        Dim document = OutputDocument.FromPreparedAnalysis(result.Document, {trailing})
        Dim projected = document.Artifacts.OfType(Of OutputPlotArtifact)().Single()
        Assert.IsNull(projected.Data)
        Assert.IsTrue(projected.Description.StartsWith(prepared.Description, StringComparison.Ordinal))
        Assert.IsTrue(projected.Description.Contains("portable transport limits"))
        Assert.AreEqual(2, document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Count())
        Assert.IsTrue(document.Artifacts.Any(Function(a) Object.ReferenceEquals(a, trailing)))
        Assert.IsTrue(document.Artifacts.Any(Function(a) a.Id = trailing.Id & "-1"))
        Assert.AreEqual(result.Tables.Count, document.Artifacts.OfType(Of OutputTableArtifact)().Count())
        Assert.IsNotNull(PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(document)))
        Assert.AreEqual(3, prepared.Data.BoxPlot.Groups(0).Aggregate.N)
        Assert.AreEqual(address.Length, prepared.Data.Sources.Single().Address.Length)
    End Sub
End Class
