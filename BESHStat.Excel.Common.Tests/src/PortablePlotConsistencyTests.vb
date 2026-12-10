Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports System.Text
Imports System.Text.RegularExpressions
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class PortablePlotConsistencyTests
    Public Property TestContext As TestContext

    Private Shared Function PreparedComparison() As OutputPlotData
        Dim result = SharedAnalysisApplicationService.RunDocument(AnalysisIds.OneWayAnova,
            New GroupedNumericData({"A", "B", "C"}, {New Double() {1, 2, 3}, New Double() {2, 3, 4}, New Double() {5, 6, 7}}),
            New OneWayAnovaAnalysisOptions With {.IncludeFisherLsd = True, .IncludeBoxPlot = True})
        Return OutputDocument.FromPreparedAnalysis(result).Artifacts.OfType(Of OutputPlotArtifact)().First(Function(p) p.Data.Kind = "comparison").Data
    End Function
    Private Shared Function Document(data As OutputPlotData) As OutputDocument
        Return New OutputDocument({New OutputPlotArtifact("stored", "stored", "Prepared supplementary data", data, "Data; chart not rendered", "Stored representation")})
    End Function
    Private Shared Function RawData(source As OutputPlotData, payload As String, geometry As String,
                                    Optional available As Boolean? = Nothing, Optional diagnostic As String = Nothing,
                                    Optional sources As IEnumerable(Of UnivariateObservationSource) = Nothing) As OutputPlotData
        'Test-only construction of an inconsistent public document payload. Production
        'callers use the owning factories; the serializer must still fail closed.
        Dim ctor = GetType(OutputPlotData).GetConstructor(BindingFlags.Instance Or BindingFlags.NonPublic, Nothing,
            {GetType(String), GetType(String), GetType(String), GetType(Boolean), GetType(String), GetType(IEnumerable(Of UnivariateObservationSource))}, Nothing)
        Assert.IsNotNull(ctor)
        Return DirectCast(ctor.Invoke(New Object() {source.Kind, payload, geometry, If(available, source.Available),
            If(diagnostic, source.Diagnostic), If(sources, source.Sources)}), OutputPlotData)
    End Function
    Private Shared Function ReplaceEncoded(json As String, member As String, value As String) As String
        Dim expression As New Regex("""" & member & """\s*:\s*""((?:\\.|[^""])*)""")
        Dim match = expression.Match(json)
        Assert.IsTrue(match.Success)
        Dim encoded = Convert.ToBase64String(Encoding.Unicode.GetBytes(value))
        Return json.Substring(0, match.Groups(1).Index) & encoded & json.Substring(match.Groups(1).Index + match.Groups(1).Length)
    End Function
    Private Sub Capture(name As String, json As String)
        If TestContext Is Nothing Then Return
        Dim folder = Path.Combine(TestContext.TestRunDirectory, "portable-consistency-" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(folder)
        Dim capturePath = Path.Combine(folder, name & ".json")
        File.WriteAllText(capturePath, json, New UTF8Encoding(False))
        TestContext.AddResultFile(capturePath)
    End Sub
    Private Shared Function ChangedGeometry(data As OutputPlotData, mutation As String) As String
        Dim old = data.ScatterGeometry, series = old.Series.ToArray(), key = old.Key, xTitle = old.XAxisTitle
        If mutation = "order" Then
            Dim first = series(1) : series(1) = series(3) : series(3) = first
        ElseIf mutation = "key" Then
            key = "Other procedure"
        ElseIf mutation = "axis-meaning" Then
            xTitle = "Other measurement"
        Else
            Dim index = If(mutation = "reference", 0, If(mutation = "lower" OrElse mutation = "upper" OrElse mutation = "interval-label" OrElse mutation = "interval-y" OrElse mutation = "line-role", 1, 2))
            Dim oldSeries = series(index), x = oldSeries.XValues, y = oldSeries.YValues, labels = oldSeries.Labels, name = oldSeries.Name
            Dim dashed = oldSeries.Dashed, emphasis = oldSeries.Emphasis
            Select Case mutation
                Case "lower" : x(0) = -2.5 'In-axis reproduced corruption, original -2.9978951602914012.
                Case "upper" : x(1) = 0.75
                Case "estimate" : x(0) = -0.5
                Case "interval-y" : y(0) = 2
                Case "marker-y" : y(0) = 2
                Case "interval-label" : name = "Stored interval: wrong row"
                Case "marker-label" : labels(0) = "wrong row"
                Case "role" : name = "square: reject"
                Case "reference" : x(0) = -0.01
                Case "line-role" : dashed = True
                Case "emphasis-role" : emphasis = True
                Case Else : Throw New ArgumentException("Unknown mutation")
            End Select
            series(index) = New StatisticalPlotSeries(name, x, y, oldSeries.Markers, oldSeries.Connect, labels,
                oldSeries.Color, dashed, emphasis)
        End If
        Dim changed As New StatisticalPlotSpec(key, old.Title, xTitle, old.YAxisTitle,
            old.XMinimum, old.XMaximum, old.XMajorUnit, old.YMinimum, old.YMaximum, old.YMajorUnit,
            old.Logarithmic, series, old.Diagnostic, old.Available)
        Dim json = PortableOutputCodec.WritePlot(changed)
        Assert.IsTrue(PortableOutputCodec.ReadPlot(json).Available, "The isolated scatter reader accepts valid in-axis geometry; the document must bind it to its original numerical payload.")
        Return json
    End Function

    <DataTestMethod>
    <DataRow("lower")> <DataRow("upper")> <DataRow("estimate")> <DataRow("interval-y")> <DataRow("marker-y")>
    <DataRow("interval-label")> <DataRow("marker-label")> <DataRow("role")> <DataRow("reference")> <DataRow("order")>
    <DataRow("key")> <DataRow("axis-meaning")> <DataRow("line-role")> <DataRow("emphasis-role")>
    Public Sub AvailableComparisonGeometryMustMatchStoredNumericalRowsOnReadAndWrite(mutation As String)
        Dim data = PreparedComparison(), positive = PortableOutputCodec.WriteDocument(Document(data))
        Assert.AreEqual(positive, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(positive)))
        If mutation = "lower" Then
            Assert.AreEqual("C007FBB075324E54", BitConverter.DoubleToInt64Bits(data.ComparisonData.LowerLimits(0)).ToString("X16", CultureInfo.InvariantCulture))
        End If
        Dim geometry = ChangedGeometry(data, mutation), negative = ReplaceEncoded(positive, "geometry", geometry)
        Capture("positive-comparison", positive) : Capture("negative-comparison-" & mutation, negative)
        Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDocument(negative))
        Assert.ThrowsException(Of ArgumentException)(Function() PortableOutputCodec.WriteDocument(Document(RawData(data, data.Payload, geometry))))
    End Sub

    <TestMethod>
    Public Sub ComparisonSignedZeroLabelsAndUnavailableGeometryRetainTheirDeclaredSemantics()
        Dim negativeZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim mcp As New MultipleComparisonPlotData With {.ProcedureName = "Fisher's LSD", .Alpha = 0.05,
            .Labels = {"First minus second " & Convert.ToChar(&HD800).ToString()}, .Estimates = {negativeZero}, .LowerLimits = {-1.0}, .UpperLimits = {1.0}}
        Dim data = OutputPlotData.FromComparison(mcp), positive = PortableOutputCodec.WriteDocument(Document(data))
        Dim decoded = DirectCast(PortableOutputCodec.ReadDocument(positive).Artifacts(0), OutputPlotArtifact).Data
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(decoded.ComparisonData.Estimates(0)))
        Assert.AreEqual(mcp.Labels(0), decoded.ScatterGeometry.Series(2).Labels(0))
        Dim plot = data.ScatterGeometry, list = plot.Series.ToArray(), point = list(2)
        list(2) = New StatisticalPlotSeries(point.Name, {0.0}, point.YValues, point.Markers, point.Connect, point.Labels, point.Color, point.Dashed, point.Emphasis)
        Dim geometry = PortableOutputCodec.WritePlot(New StatisticalPlotSpec(plot.Key, plot.Title, plot.XAxisTitle, plot.YAxisTitle,
            plot.XMinimum, plot.XMaximum, plot.XMajorUnit, plot.YMinimum, plot.YMaximum, plot.YMajorUnit, False, list))
        Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDocument(ReplaceEncoded(positive, "geometry", geometry)))
        Dim unavailable = PortableOutputCodec.WritePlot(StatisticalPlotSpec.Unavailable(mcp.ProcedureName, "Stored identity", "Existing scatter transport limit"))
        Dim declared = RawData(data, data.Payload, unavailable, False, "Native chart height guard is independent")
        Dim retained = PortableOutputCodec.WriteDocument(Document(declared))
        Assert.AreEqual(retained, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(retained)))
        Capture("positive-signed-zero", positive) : Capture("positive-unavailable-comparison", retained)
    End Sub

    <DataTestMethod> <DataRow(0, 3)> <DataRow(1, 4)> <DataRow(999, 0)>
    Public Sub PresentBoxSourcesMustBelongToTheirStoredGroupsOnReadAndWrite(group As Integer, observation As Integer)
        Dim box = BoxPlotDataCore.Compute({New Double() {1, 2, 3}, New Double() {2, 4, 6, 8}}, {"A", "B"})
        Dim data = OutputPlotData.FromBox(box), valid As New UnivariateObservationSource(1, 3, 100, 2, 1000000, 2, "book", "sheet", "源", "B1:B1000000")
        Dim partialData = RawData(data, data.Payload, "", sources:={valid}), positive = PortableOutputCodec.WriteDocument(Document(partialData))
        Assert.AreEqual(positive, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(positive)))
        Dim bad As New UnivariateObservationSource(group, observation, 100, 2, 1000000, 2, "book", "sheet", "源", "B1:B1000000")
        Assert.ThrowsException(Of ArgumentException)(Function() PortableOutputCodec.WriteDocument(Document(RawData(data, data.Payload, "", sources:={bad}))))
        Dim negative = positive.Replace("""group"":1", """group"":" & group.ToString(CultureInfo.InvariantCulture)).Replace("""observation"":3", """observation"":" & observation.ToString(CultureInfo.InvariantCulture))
        Capture("positive-partial-box", positive) : Capture("negative-box-membership", negative)
        Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDocument(negative))
        Dim absent = PortableOutputCodec.WriteDocument(Document(data))
        Assert.AreEqual(absent, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(absent)))
    End Sub

    <DataTestMethod> <DataRow("square: reject", "; Reject difference = 0")>
    <DataRow("circle: do not reject", "; Do not reject difference = 0; not equivalence")>
    <DataRow("diamond: numerically unresolved", "; Numerically unresolved at decision boundary; stored strict decision: Reject difference = 0")>
    <DataRow("diamond: numerically unresolved", "; Numerically unresolved at decision boundary; stored strict decision: Do not reject difference = 0")>
    Public Sub DunnettStoredCategoricalDecisionBindsMarkerRoleWithoutNumericRecalculation(role As String, suffix As String)
        Dim raw As New MultipleComparisonPlotData With {.ProcedureName = "Dunnett", .Alpha = 0.05,
            .Labels = {"Treatment vs control" & suffix}, .Estimates = {0.0}, .LowerLimits = {-1.0}, .UpperLimits = {1.0}}
        Dim data = OutputPlotData.FromComparison(raw, {role}), encoded = PortableOutputCodec.WriteDocument(Document(data))
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(encoded)))
        Dim plot = data.ScatterGeometry, list = plot.Series.ToArray(), point = list(2)
        list(2) = New StatisticalPlotSeries("estimate", point.XValues, point.YValues, point.Markers, point.Connect, point.Labels, point.Color, point.Dashed, point.Emphasis)
        Dim wrong = PortableOutputCodec.WritePlot(New StatisticalPlotSpec(plot.Key, plot.Title, plot.XAxisTitle, plot.YAxisTitle,
            plot.XMinimum, plot.XMaximum, plot.XMajorUnit, plot.YMinimum, plot.YMaximum, plot.YMajorUnit, False, list))
        Assert.ThrowsException(Of FormatException)(Function() PortableOutputCodec.ReadDocument(ReplaceEncoded(encoded, "geometry", wrong)))
        Capture("positive-dunnett-role", encoded)
    End Sub
End Class
