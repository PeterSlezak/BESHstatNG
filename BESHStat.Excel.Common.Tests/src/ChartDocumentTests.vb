Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Text.Json.Nodes
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
<DoNotParallelize>
Public Class ChartDocumentTests
    Private Shared ReadOnly AllFeatures As String() = [Enum].GetNames(GetType(ChartFeature))
    Private Shared ReadOnly Destination As SpreadsheetOutputDestination = SpreadsheetOutputDestination.NewWorksheet
    Private Const Context As String = "current-host"
    Private Const SampleText As String = "=Číslo ""žížala"" 🧪 <script>"

    <TestMethod>
    Public Sub PreparedAgreementAndSurvivalUseOneCompositeProjection()
        Dim source = ExamplePlan()
        Dim plan = source.Plan
        Dim native = Route("native", ChartRendererKind.EditableNative, AllFeatures.Except({"RightContinuousStep", "Gaps"}))
        Dim vector = Route("vector", ChartRendererKind.Vector)
        Dim planned = ChartDocumentProjection.Prepare(plan, Report(vector, native), WorksheetRequest())
        Dim frames = PortableOutputCodec.WriteChartDocument(planned.Document).ToArray()
        Dim decoded = PortableOutputCodec.ReadChartDocument(frames)
        CollectionAssert.AreEqual(frames, PortableOutputCodec.WriteChartDocument(decoded).ToArray())
        Assert.AreEqual("prepared-results", decoded.Id)
        CollectionAssert.AreEqual({"native", "vector", Nothing, Nothing},
            planned.Selections.Select(Function(item) item.Decision.Renderer?.Id).ToArray())
        CollectionAssert.AreEqual({"chart.renderer-selected", "chart.renderer-selected", "chart.scientific-unavailable", "chart.reference-only"},
            planned.Selections.Select(Function(item) item.Decision.Code).ToArray())
        CollectionAssert.AreEqual({1, 3, 5, 6}, planned.Selections.Select(Function(item) item.Placement.Index).ToArray())
        For Each item In planned.Selections
            Assert.AreSame(plan.Items(item.Placement.Index), item.Placement)
            Assert.AreEqual(item.Placement.Item.ArtifactId, item.Chart.ArtifactId)
            Assert.AreNotEqual(item.Chart.Id, item.Chart.ArtifactId)
        Next
        Assert.AreEqual("placeholder-not-rendered", planned.Selections(0).Placement.State)
        Assert.AreEqual("nonspatial", planned.Selections(1).Placement.State)
        Assert.AreEqual("placeholder-not-rendered", planned.Selections(2).Placement.State)
        Assert.AreEqual("nonspatial", planned.Selections(3).Placement.State)
        Assert.AreEqual(CompositeOutputKind.Note, plan.Items(2).Item.Kind)
        Assert.AreEqual(CompositeOutputKind.Table, plan.Items.Last().Item.Kind)
        Assert.AreEqual("input.example", decoded.Charts(0).Warnings.Single().Key)
        Assert.AreEqual(SampleText, decoded.Charts(1).Warnings.Single().Text)
        For i = 0 To plan.OccupiedRectangles.Count - 1
            For j = 0 To i - 1
                Assert.IsFalse(plan.OccupiedRectangles(i).Intersects(plan.OccupiedRectangles(j)))
            Next
        Next

        Dim agreement = decoded.Charts(0)
        Dim prepared = source.Agreement.Data.ScatterGeometry
        Assert.AreEqual(prepared.XMinimum, agreement.XAxis.Minimum.Value)
        Assert.AreEqual(prepared.XMaximum, agreement.XAxis.Maximum.Value)
        Assert.AreEqual(prepared.XMajorUnit, agreement.XAxis.MajorUnit.Value)
        Assert.AreEqual(prepared.YMinimum, agreement.YAxis.Minimum.Value)
        Assert.AreEqual(prepared.YMaximum, agreement.YAxis.Maximum.Value)
        Assert.AreEqual(prepared.YMajorUnit, agreement.YAxis.MajorUnit.Value)
        Assert.AreEqual(prepared.XAxisTitle, agreement.XAxis.Title)
        Assert.AreEqual(prepared.YAxisTitle, agreement.YAxis.Title)
        CollectionAssert.AreEqual({ChartSeriesRole.Observation, ChartSeriesRole.Fit, ChartSeriesRole.Reference},
                                  agreement.Series.Select(Function(item) item.Role).ToArray())
        For i = 0 To prepared.Series.Count - 1
            Dim old = prepared.Series(i), chartSeries = agreement.Series(i)
            CollectionAssert.AreEqual(old.XValues, chartSeries.Points.Select(Function(p) p.X.Value).ToArray())
            CollectionAssert.AreEqual(old.YValues, chartSeries.Points.Select(Function(p) p.Y.Value).ToArray())
            CollectionAssert.AreEqual(old.Labels, chartSeries.Points.Where(Function(p) p.Label IsNot Nothing).Select(Function(p) p.Label).ToArray())
            Assert.AreEqual(old.Color, chartSeries.Color.Value)
            Assert.AreEqual(old.Dashed, chartSeries.Dashed)
            Assert.AreEqual(old.Markers, chartSeries.Marker = ChartMarker.Point)
            Assert.AreEqual(old.Connect, chartSeries.Connection = ChartConnection.Straight)
        Next
        CollectionAssert.AreEqual({18, 19, 20, 21, 22, 23, 24, 25},
            agreement.Series(0).Points.Select(Function(p) p.SourceRow.Value).ToArray())
        Assert.AreEqual("capture-2", agreement.Series(0).Points(0).ObservationKey)
        Assert.IsTrue(agreement.Series.Skip(1).SelectMany(Function(item) item.Points).All(Function(p) Not p.SourceRow.HasValue))
        Dim fit = agreement.Series(1).Points
        Dim slope = (fit(1).Y.Value - fit(0).Y.Value) / (fit(1).X.Value - fit(0).X.Value)
        Assert.AreEqual(2.0R, slope)
        Assert.AreEqual(3.0R, fit(0).Y.Value - slope * fit(0).X.Value)
        Assert.IsTrue(agreement.Series(2).Points.All(Function(p) p.X.Value = p.Y.Value))

        Dim survival = decoded.Charts(1)
        Dim preparedSurvival = source.Survival.Data.KaplanMeier
        Assert.AreEqual(preparedSurvival.Options.XUnits, survival.XAxis.Units)
        Assert.AreEqual(preparedSurvival.Options.Title, survival.Title)
        Assert.IsFalse(survival.DisplayTitle)
        Assert.IsTrue(survival.ShowLegend)
        Assert.AreEqual(143, survival.Series.Sum(Function(item) item.Points.Count))
        Assert.AreEqual(5, survival.Series.Where(Function(item) item.Role = ChartSeriesRole.Censor).Sum(Function(item) item.Points.Count))
        For i = 0 To preparedSurvival.Geometry.Count - 1
            Dim old = preparedSurvival.Geometry(i), chartSeries = survival.Series(i)
            CollectionAssert.AreEqual(old.Times.ToArray(), chartSeries.Points.Select(Function(p) p.X.Value).ToArray())
            CollectionAssert.AreEqual(old.Probabilities.ToArray(), chartSeries.Points.Select(Function(p) p.Y).ToArray())
            Assert.AreEqual(old.Group, chartSeries.GroupLabel)
            Assert.IsTrue(chartSeries.Points.All(Function(p) Not p.SourceRow.HasValue))
            If old.Role = KaplanMeierSeriesRole.Censor Then
                Assert.AreEqual(ChartMarker.Plus, chartSeries.Marker)
                Assert.AreEqual(ChartConnection.Disconnected, chartSeries.Connection)
            Else
                Assert.AreEqual(ChartConnection.RightContinuousStep, chartSeries.Connection)
            End If
        Next
        Dim curve = survival.Series.First().Points
        Assert.IsTrue(Enumerable.Range(1, curve.Count - 1).Any(Function(i) curve(i - 1).X.Value = curve(i).X.Value AndAlso
            Not Nullable.Equals(curve(i - 1).Y, curve(i).Y)))
        Assert.IsTrue(survival.Series.Any(Function(item) item.Points.Any(Function(p) Not p.Y.HasValue)))

        Dim oldReference As New OutputDocument({plan.SourceDocument.Artifacts(5)})
        Dim oldBytes = PortableOutputCodec.WriteDocument(oldReference)
        Dim restoredReference = DirectCast(PortableOutputCodec.ReadDocument(oldBytes).Artifacts.Single(), OutputPlotArtifact)
        Assert.IsNull(restoredReference.Data)
        Assert.AreEqual("old-reference", restoredReference.ReferenceKey)
        Assert.AreEqual(oldBytes, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(oldBytes)))
        CheckFixture("prepared-results", frames)
    End Sub

    <TestMethod>
    Public Sub WorksheetExtractAndRaisedOutputUseSamePreparedDocumentAndFreshChoice()
        Dim plan = ExamplePlan().Plan
        Dim table = DirectCast(plan.SourceDocument.Artifacts(0), OutputTableArtifact)
        Dim total = CLng(table.RowCount) * table.ColumnCount
        Dim target = plan.Target.ToTarget()
        Dim dependencies As New Dictionary(Of String, IReadOnlyList(Of ChartTableDependency))(StringComparer.Ordinal) From {
            {"plot-passing-bablok-fit", {New ChartTableDependency(table.Id, table.RowCount, table.ColumnCount, table.RowCount, table.ColumnCount)}}}
        Dim chartRoute = Route("native", ChartRendererKind.EditableNative)
        Dim request = WorksheetRequest()
        Dim clipped = WorksheetOutputPrefix.Create(plan.SourceDocument, target, total - 1)
        Dim blocked = ChartDocumentProjection.Prepare(plan, Report(chartRoute), request, clipped, dependencies)
        Assert.AreEqual(table.Id, clipped.FirstOmittedTable)
        Assert.AreEqual(table.RowCount, clipped.FirstOmittedRow)
        Assert.AreEqual(table.ColumnCount, clipped.FirstOmittedColumn)
        Assert.AreEqual("chart.dependency-omitted", blocked.Selections(0).Decision.Code)
        Assert.AreEqual("chart.extract-omitted", blocked.Selections(1).Decision.Code)
        Assert.AreEqual("placeholder-not-rendered", blocked.Selections(0).Placement.State)
        Assert.AreEqual(total - 1, clipped.Retained)

        Dim raised = WorksheetOutputPrefix.Create(plan.SourceDocument, target, Nothing)
        Dim eligible = ChartDocumentProjection.Prepare(plan, Report(chartRoute), request, raised, dependencies)
        Assert.AreSame(clipped.SourceDocument, raised.SourceDocument)
        Assert.AreSame(plan.SourceDocument, raised.Document)
        Assert.AreSame(blocked.Plan, eligible.Plan)
        Assert.AreEqual("native", eligible.Selections(0).Decision.Renderer.Id)
        Dim transported = PortableOutputCodec.ReadChartDocument(PortableOutputCodec.WriteChartDocument(eligible.Document))
        Assert.AreEqual("chart.dependency-unverified", ChartRendererSelector.SelectRenderer(transported.Charts(0), Report(chartRoute), request).Code)
        Assert.AreEqual("chart.capabilities-stale", ChartRendererSelector.SelectRenderer(transported.Charts(1), Report(chartRoute),
            New ChartRenderRequest("other-host", ChartUse.Worksheet, Destination)).Code)
        Dim switched = ChartDocumentProjection.Prepare(plan, New ChartCapabilityReport("other-host", True, {Route("image", ChartRendererKind.Image)}),
            New ChartRenderRequest("other-host", ChartUse.Worksheet, Destination), raised, dependencies)
        Assert.AreEqual("image", switched.Selections(0).Decision.Renderer.Id)

        Dim foreign = WorksheetOutputPrefix.Create(New OutputDocument(plan.SourceDocument.Artifacts), target, Nothing)
        AssertCode("chart.invalid-binding", Sub() ChartDocumentProjection.Prepare(plan, Report(chartRoute), request, foreign, dependencies))
        dependencies("plot-passing-bablok-fit") = {New ChartTableDependency("missing-table", 1, 1, 1, 1)}
        AssertCode("chart.invalid-binding", Sub() ChartDocumentProjection.Prepare(plan, Report(chartRoute), request, raised, dependencies))
        Using cancelled As New CancellationTokenSource
            cancelled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() ChartDocumentProjection.Prepare(plan, Report(chartRoute), request, cancellation:=cancelled.Token))
        End Using
    End Sub

    <TestMethod>
    Public Sub OrderedCategoriesRatioReferenceScoresAndControlLimitsAreRepresentable()
        Dim pages = PortableOutputCodec.WriteChartDocument(ContractExamples()).ToArray()
        Dim restored = PortableOutputCodec.ReadChartDocument(pages)
        CollectionAssert.AreEqual({"last", "first", "middle"}, restored.Charts(0).XAxis.Categories.Select(Function(item) item.Key).ToArray())
        CollectionAssert.AreEqual({"Ž", "A", "A"}, restored.Charts(0).XAxis.Categories.Select(Function(item) item.Text).ToArray())
        Dim ratioChart = restored.Charts(0), scores = restored.Charts(1), control = restored.Charts(2)
        Assert.AreEqual(ChartScale.Logarithmic, ratioChart.YAxis.Scale)
        Assert.AreEqual("ratio", ratioChart.YAxis.Units)
        Assert.AreEqual(1.0R, ratioChart.Series(1).Points(0).Y.Value)
        Assert.AreEqual("first", ratioChart.Series(0).Points(1).CategoryKey)
        Assert.AreEqual("", ratioChart.Legend(0).Text)
        Assert.IsFalse(ratioChart.Legend.Any(Function(entry) entry.Key = "null"))
        Assert.AreEqual(SampleText, scores.Series(0).Points(0).Label)
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(scores.Series(0).Points(0).X.Value))
        Assert.AreEqual(1L, BitConverter.DoubleToInt64Bits(scores.Series(0).Points(0).Y.Value))
        Assert.AreEqual(101, scores.Series(0).Points(0).SourceRow.Value)
        Assert.AreEqual("profile-a", scores.Series(0).GroupKey)
        Assert.AreEqual(0.0R, control.Series(0).Points(0).Y.Value)
        Assert.IsFalse(control.Series(0).Points(1).Y.HasValue)
        CollectionAssert.AreEqual({ChartSeriesRole.Observation, ChartSeriesRole.Centre, ChartSeriesRole.LowerControl, ChartSeriesRole.UpperControl},
                                  control.Series.Select(Function(item) item.Role).ToArray())
        CheckFixture("contract-examples", pages)
    End Sub

    <TestMethod>
    Public Sub PreparedScientificAndTransportAvailabilityRemainDistinct()
        Dim paired = PairedDifferencePlotData.Prepare({1.0R, 2.0R, 3.0R}, New String("p"c, 3200000), "other")
        Dim data = OutputPlotData.FromPairedDifferences(paired)
        Assert.IsTrue(data.Available)
        Assert.IsFalse(data.TransportAvailable)
        Dim artifact As New OutputPlotArtifact("large-plot", "difference", "Paired result", data, "Pairs", "")
        Dim result = ChartDocumentProjection.Capture("transport", {artifact})
        Dim restored = PortableOutputCodec.ReadChartDocument(PortableOutputCodec.WriteChartDocument(result)).Charts.Single()
        Assert.AreEqual(ChartKind.Unspecified, restored.Kind)
        Assert.AreEqual(ChartAvailability.TransportUnavailable, restored.Availability)
        Assert.AreEqual(data.TransportDiagnostic, restored.Diagnostic)
        Assert.AreEqual(0, restored.Series.Count)
        Assert.AreEqual("chart.transport-unavailable",
            ChartRendererSelector.SelectRenderer(restored, Report(Route("vector", ChartRendererKind.Vector)), WorksheetRequest()).Code)
    End Sub

    <TestMethod>
    Public Sub CapabilityAssessmentIsDeterministicAndUsesOnlyDeclaredRouteSupport()
        Dim chart = ContractExamples().Charts(0)
        Dim native = Route("native", ChartRendererKind.EditableNative, AllFeatures.Concat({"FutureCapability"}))
        Dim incompatible = Route("limited", ChartRendererKind.EditableNative, AllFeatures.Except({"LogAxis", "Intervals"}))
        Dim vector = Route("vector", ChartRendererKind.Vector)
        Dim image = Route("image", ChartRendererKind.Image)
        Dim request = WorksheetRequest()
        For Each caps In {Report(vector, native, image), Report(image, native, vector), Report(native)}
            Assert.AreEqual("native", ChartRendererSelector.SelectRenderer(chart, caps, request).Renderer.Id)
        Next
        Assert.AreEqual("vector", ChartRendererSelector.SelectRenderer(chart, Report(image, incompatible, vector), request).Renderer.Id)
        Assert.AreEqual("image", ChartRendererSelector.SelectRenderer(chart, Report(image), request).Renderer.Id)
        Dim refused = ChartRendererSelector.SelectRenderer(chart, Report(incompatible), request)
        Assert.AreEqual("chart.renderer-unavailable", refused.Code)
        CollectionAssert.AreEqual({"Intervals", "LogAxis"}, refused.Assessments.Single().MissingFeatures.ToArray())
        Assert.AreEqual("chart.editability-required", ChartRendererSelector.SelectRenderer(chart, Report(vector),
            New ChartRenderRequest(Context, ChartUse.Worksheet, Destination, requireEditable:=True)).Assessments.Single().Reasons.Single())
        Assert.AreEqual("chart.fallback-disabled", ChartRendererSelector.SelectRenderer(chart, Report(image),
            New ChartRenderRequest(Context, ChartUse.Worksheet, Destination, allowImage:=False)).Assessments.Single().Reasons.Single())
        Assert.AreEqual("chart.renderer-unavailable", ChartRendererSelector.SelectRenderer(chart, Report(), request).Code)
        Assert.AreEqual("host.unavailable", ChartRendererSelector.SelectRenderer(chart, Nothing, request).Code)
        Assert.AreEqual("host.unavailable", ChartRendererSelector.SelectRenderer(chart, New ChartCapabilityReport(Context, False, {native}), request).Code)
        Assert.AreEqual("chart.capabilities-stale", ChartRendererSelector.SelectRenderer(chart, Report(native),
            New ChartRenderRequest("stale-context", ChartUse.Worksheet, Destination)).Code)
        Dim preview = New ChartRendererCapability("preview", ChartRendererKind.Vector, {ChartUse.Preview}, AllFeatures)
        Dim export = New ChartRendererCapability("export", ChartRendererKind.Vector, {ChartUse.Export}, AllFeatures)
        Assert.AreEqual("preview", ChartRendererSelector.SelectRenderer(chart, Report(preview, export), New ChartRenderRequest(Context, ChartUse.Preview)).Renderer.Id)
        Assert.AreEqual("export", ChartRendererSelector.SelectRenderer(chart, Report(preview, export), New ChartRenderRequest(Context, ChartUse.Export)).Renderer.Id)
        CollectionAssert.AreEqual({"chart.use-unsupported", "output.destination-unsupported"},
            ChartRendererSelector.SelectRenderer(chart, Report(preview), request).Assessments.Single().Reasons.ToArray())
        Dim limited = New ChartRendererCapability("small", ChartRendererKind.Vector, {ChartUse.Worksheet}, AllFeatures,
            {Destination}, maximumPoints:=4, maximumSeries:=1, maximumCategories:=2)
        CollectionAssert.AreEqual({"chart.point-limit", "chart.series-limit", "chart.category-limit"},
            ChartRendererSelector.SelectRenderer(chart, Report(limited), request).Assessments.Single().Reasons.ToArray())
    End Sub

    <TestMethod>
    Public Sub ReadersRejectTargetedMutationsAndNegotiateOptionalMetadata()
        Dim frames = PortableOutputCodec.WriteChartDocument(ContractExamples()).ToArray()
        AssertMutation(frames, "chart.unsupported-version", Sub(root) root("version") = JsonValue.Create(2))
        AssertMutation(frames, "chart.unsupported-semantics", Sub(root) root("required").AsArray().Add("new-interpolation"))
        AssertMutation(frames, "chart.unsupported-semantics", Sub(root) root("chart")("kind") = JsonValue.Create("3D"))
        AssertMutation(frames, "chart.invalid-count", Sub(root) root("chart")("series")(0)("y").AsArray().RemoveAt(0))
        AssertMutation(frames, "chart.invalid-binding", Sub(root) root("chart")("legend")(0)("key") = Encoded("missing"))
        AssertMutation(frames, "chart.duplicate-id", Sub(root) root("chart")("series")(1)("id") = root("chart")("series")(0)("id").DeepClone())
        AssertMutation(frames, "chart.log-domain", Sub(root) root("chart")("series")(0)("y")(0) = JsonValue.Create("0000000000000000"))
        AssertMutation(frames, "chart.invalid-axis", Sub(root) root("chart")("yAxis")("majorUnit") = JsonValue.Create("BFF0000000000000"))
        AssertMutation(frames, "chart.invalid-category", Sub(root) root("chart")("series")(0)("categories")(0) = Encoded("unknown"))
        AssertMutation(frames, "chart.invalid-interval", Sub(root) root("chart")("series")(0)("upper")(0) = JsonValue.Create("3FC0000000000000"))
        AssertMutation(frames, "chart.wire-invalid", Sub(root) root("chart")("series")(0)("y")(0) = JsonValue.Create("invalid"))
        AssertCode("chart.wire-invalid", Sub() ReadFirst(frames, frames(0).Replace("""version"":1", """version"":1,""\u0076ersion"":1")))
        AssertCode("chart.wire-invalid", Sub() ReadFirst(frames, frames(0).Replace("""version"":1", """version"":1.0")))
        AssertCode("chart.invalid-pages", Sub() PortableOutputCodec.ReadChartDocument(frames.Reverse()))
        AssertCode("chart.invalid-pages", Sub() PortableOutputCodec.ReadChartDocument(frames.Take(1)))
        AssertCode("chart.invalid-pages", Sub() PortableOutputCodec.ReadChartDocument(frames.Concat(frames)))
        Dim duplicate = JsonNode.Parse(frames(1))
        duplicate("chart")("id") = JsonNode.Parse(frames(0))("chart")("id").DeepClone()
        AssertCode("chart.duplicate-id", Sub() PortableOutputCodec.ReadChartDocument({frames(0), duplicate.ToJsonString(), frames(2)}))
        Dim extensionFrame = frames(0).Insert(1, """later"":{""version"":1.00001,""size"":1e999},")
        CollectionAssert.AreEqual(frames, PortableOutputCodec.WriteChartDocument(ReadFirst(frames, extensionFrame)).ToArray())
    End Sub

    <TestMethod>
    Public Sub ChartSnapshotIsDetachedAndCultureDoesNotChangeKeys()
        Dim labels = New List(Of ChartLabel) From {New ChartLabel("a", "Z"), New ChartLabel("b", "A")}
        Dim points = {New ChartPoint(Nothing, 1.0R, "a", SampleText)}
        Dim xAxis As New ChartAxis(ChartScale.Categories, categories:=labels)
        Dim series As New List(Of ChartSeries) From {
            New ChartSeries("observations", "", ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point, points)}
        Dim legend = New List(Of ChartLabel) From {New ChartLabel("observations", "")}
        Dim charts As New List(Of ChartDescription) From {New ChartDescription("chart", "source", "ref", "", SampleText,
            "purpose", "", ChartKind.Categorical, ChartAvailability.Available, xAxis, New ChartAxis(ChartScale.Linear), series, legend:=legend)}
        Dim document As New ChartDocument("stable", charts)
        Dim encoded = PortableOutputCodec.WriteChartDocument(document).Single()
        points(0) = New ChartPoint(Nothing, 99.0R, "b")
        labels(0) = New ChartLabel("removed", "New")
        legend.Clear()
        series.Clear()
        charts.Clear()
        Assert.AreEqual(SampleText, document.Charts(0).Series(0).Points(0).Label)
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(document.Charts, IList(Of ChartDescription)).Clear())
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(document.Charts(0).Legend, IList(Of ChartLabel)).Clear())
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(xAxis.Categories, IList(Of ChartLabel)).Clear())
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(document.Charts(0).Series(0).Points, IList(Of ChartPoint)).Clear())
        Dim original = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("sk-SK")
            Assert.AreEqual(encoded, PortableOutputCodec.WriteChartDocument(document).Single())
            Assert.AreEqual(SampleText, PortableOutputCodec.ReadChartDocument({encoded}).Charts(0).Caption)
        Finally
            CultureInfo.CurrentCulture = original
        End Try
    End Sub

    <TestMethod>
    Public Sub BoundedFramesAdmitPointLimitAndRejectOverLimitWithoutTruncation()
        Dim marker As New ChartPoint(0.0R, 1.0R)
        Dim points = Enumerable.Repeat(marker, ChartDocument.MaximumPoints)
        Dim chart As New ChartDescription("limit", "source", "ref", "", "", "", "", ChartKind.XY, ChartAvailability.Available,
            New ChartAxis(ChartScale.Linear), New ChartAxis(ChartScale.Linear),
            {New ChartSeries("series", "", ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point, points)})
        Dim pages = PortableOutputCodec.WriteChartDocument(New ChartDocument("limit", {chart})).ToArray()
        Assert.AreEqual(ChartDocument.MaximumPoints, PortableOutputCodec.ReadChartDocument(pages).Charts(0).Series(0).Points.Count)
        AssertCode("chart.resource-limit",
            Sub()
                Dim extra As New ChartSeries("x", "", ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point, points.Concat({marker}))
            End Sub)
        Dim oversized = Enumerable.Repeat("""""", ChartDocument.MaximumPoints + 1)
        Dim mutated = pages(0).Replace("""observations"":[]", """observations"":[" & String.Join(",", oversized) & "]")
        AssertCode("chart.resource-limit", Sub() PortableOutputCodec.ReadChartDocument({mutated}))
        Dim empty As New ChartDocument("empty", Nothing)
        Assert.AreEqual(0, PortableOutputCodec.ReadChartDocument(PortableOutputCodec.WriteChartDocument(empty)).Charts.Count)
        Using stopped As New CancellationTokenSource()
            Using writer = PortableOutputCodec.WriteChartDocument(ContractExamples(), stopped.Token).GetEnumerator()
                Assert.IsTrue(writer.MoveNext())
                stopped.Cancel()
                Assert.ThrowsException(Of OperationCanceledException)(Sub() writer.MoveNext())
            End Using
            Assert.ThrowsException(Of OperationCanceledException)(Sub() PortableOutputCodec.ReadChartDocument(pages, stopped.Token))
        End Using
    End Sub

    Private Shared Function ExamplePlan() As (Plan As CompositeOutputPlan, Agreement As OutputPlotArtifact, Survival As OutputPlotArtifact)
        Dim agreeRange = RangeWithRows(17, 8, {
            {"Reference", "Test"}, {1.0R, 5.0R}, {2.0R, 7.0R}, {3.0R, 9.0R}, {4.0R, 11.0R},
            {5.0R, 13.0R}, {6.0R, 15.0R}, {7.0R, 17.0R}, {8.0R, 19.0R}})
        Dim prepared = AgreementPairPreparation.PreparePassingBablok(SpreadsheetSelectionTransport.Capture(agreeRange).Data,
            New AgreementPairRoles(0, 1), SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Warn)
        Assert.IsTrue(prepared.Success)
        Dim agreement = SharedAnalysisApplicationService.Run(AnalysisIds.PassingBablok, prepared.Data)
        Dim detail = DirectCast(agreement.Detail, PassingBablokAnalysisResult)

        Dim survivalInput = RangeWithRows(2, 4, {
            {0, 0, "Ž"}, {0, 1, "Ž"}, {0, 1, "Ž"}, {4, 0, "Ž"}, {5, 0, "Ž"}, {6, 1, "Ž"},
            {0, 0, "A"}, {1, 1, "A"}, {4, 1, "A"}, {5, 0, "A"}, {6, 1, "A"}})
        Dim survival = SurvivalApplicationService.RunRange(survivalInput,
            New SurvivalAnalysisOptions(SurvivalAnalysisMode.KaplanMeier, New SurvivalRoleColumns(0, 1, 2),
                SpreadsheetHeaderMode.None, SpreadsheetIncompleteObservationPolicy.Skip,
                New SurvivalOptions With {.DisplayTitle = False, .Title = SampleText, .XUnits = "weeks", .ShowLegend = True}))
        Dim table = OutputDocument.FromPreparedAnalysis(agreement.Document).Artifacts.OfType(Of OutputTableArtifact)().First()
        Dim endTable As New OutputTableArtifact("survival-table", survival.Document.Tables(0).Model)
        Dim unavailable As New OutputPlotArtifact("unavailable", "unavailable-fit", "Scatter",
            OutputPlotData.FromAgreementPlot(StatisticalPlotSpec.Unavailable("unavailable-fit", "Scatter", "No drawable geometry")), "", "")
        Dim legacy As New OutputPlotArtifact("legacy", "old-reference", "Legacy plot")
        Dim warning As New OutputDiagnosticArtifact("input-warning", OutputDiagnosticSeverity.Warning, "input.example", SampleText, "input")
        Dim document As New OutputDocument({table, detail.PlotArtifact, survival.PlotArtifact, warning, unavailable, legacy, endTable})
        Dim items As CompositeOutputItem() = {CompositeOutputItem.FromArtifact(table), CompositeOutputItem.FromArtifact(detail.PlotArtifact, 3, 3),
            CompositeOutputItem.Note("note", "Same captured results", 1, 2, table.Id),
            CompositeOutputItem.FromArtifact(survival.PlotArtifact), CompositeOutputItem.FromArtifact(warning),
            CompositeOutputItem.FromArtifact(unavailable, 2, 2), CompositeOutputItem.FromArtifact(legacy), CompositeOutputItem.FromArtifact(endTable)}
        Dim target = TargetPlanner.Create(New SpreadsheetOutputTarget With {.Destination = Destination,
            .StartRow = 10, .StartColumn = 3, .WorksheetName = "Charts"}, HostCapabilityProfiles.WindowsExcelDna())
        Return (CompositeOutputPlanner.Create("prepared-results", document, items, target), detail.PlotArtifact, survival.PlotArtifact)
    End Function

    Private Shared Function RangeWithRows(row As Integer, column As Integer, cells As Object(,)) As SpreadsheetRangeData
        Dim result As New SpreadsheetRangeData With {.StartRow = row, .StartColumn = column, .WorksheetName = "Data",
            .WorksheetId = "data", .WorkbookId = "workbook", .Address = $"R{row}C{column}",
            .AddressDialect = SpreadsheetAddressDialect.HostNative, .RowCount = cells.GetLength(0), .ColumnCount = cells.GetLength(1)}
        For i = 0 To result.RowCount - 1
            Dim captured As New List(Of SpreadsheetCellValue)
            For j = 0 To result.ColumnCount - 1
                Dim value = cells(i, j)
                captured.Add(If(TypeOf value Is String, SpreadsheetCellValue.TextCell(TryCast(value, String)),
                                SpreadsheetCellValue.NumberCell(Convert.ToDouble(value, CultureInfo.InvariantCulture))))
            Next
            result.Rows.Add(captured)
        Next
        Return result
    End Function

    Private Shared Function ContractExamples() As ChartDocument
        Dim categories = {New ChartLabel("last", "Ž"), New ChartLabel("first", "A"), New ChartLabel("middle", "A")}
        Dim estimates As New ChartSeries("estimates", "", ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point,
            {New ChartPoint(Nothing, 0.5R, "last", "", lower:=0.25R, upper:=0.75R),
             New ChartPoint(Nothing, 2.0R, "first", lower:=1.0R, upper:=4.0R),
             New ChartPoint(Nothing, 1.0R, "middle")})
        Dim unity As New ChartSeries("null", "Unity", ChartSeriesRole.Reference, ChartConnection.Straight, ChartMarker.NoMarker,
            categories.Select(Function(item) New ChartPoint(Nothing, 1.0R, item.Key)), dashed:=True)
        Dim ratio As New ChartDescription("ratio", "ratio-source", "ratio-ref", "Ratios", SampleText, "Intervals", SampleText,
            ChartKind.Categorical, ChartAvailability.Available, New ChartAxis(ChartScale.Categories, "Listed", categories:=categories),
            New ChartAxis(ChartScale.Logarithmic, "Relative effect", "ratio", 0.125R, 8.0R), {estimates, unity},
            displayTitle:=False, showLegend:=True, legend:={New ChartLabel("estimates", "")})
        Dim observations As New ChartSeries("scores", "Scores", ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point,
            {New ChartPoint(BitConverter.Int64BitsToDouble(Long.MinValue), Double.Epsilon, label:=SampleText,
                            sourceRow:=101, observationKey:="id-1"), New ChartPoint(2.0R, -1.0R, sourceRow:=105, observationKey:="id-2")},
            "profile-a", "Profile A", color:=&H112233)
        Dim scores As New ChartDescription("scores", "scores-source", "scores-ref", "Scores", "", "Scores", "",
            ChartKind.XY, ChartAvailability.Available, New ChartAxis(ChartScale.Linear, "PC1"), New ChartAxis(ChartScale.Linear, "PC2"), {observations})
        Dim values As New ChartSeries("measurements", "Measurements", ChartSeriesRole.Observation, ChartConnection.Straight, ChartMarker.Point,
            {New ChartPoint(1.0R, 0.0R), New ChartPoint(2.0R, Nothing), New ChartPoint(3.0R, 2.0R, label:="flag")})
        Dim control As New ChartDescription("control", "control-source", "control-ref", "Control", "", "Ordered measurements", "",
            ChartKind.XY, ChartAvailability.Available, New ChartAxis(ChartScale.Linear, "Sample"),
            New ChartAxis(ChartScale.Linear, "Mass", "kg"), {values, Threshold("centre", ChartSeriesRole.Centre, 1.0R),
            Threshold("lower", ChartSeriesRole.LowerControl, -2.0R), Threshold("upper", ChartSeriesRole.UpperControl, 4.0R)},
            annotations:={New ChartLabel("flag", "Flag supplied by the owning result.")})
        Return New ChartDocument("contract-examples", {ratio, scores, control})
    End Function

    Private Shared Function Threshold(id As String, role As ChartSeriesRole, level As Double) As ChartSeries
        Return New ChartSeries(id, id, role, ChartConnection.Straight, ChartMarker.NoMarker,
            {New ChartPoint(1.0R, level), New ChartPoint(3.0R, level)}, dashed:=True)
    End Function

    Private Shared Function WorksheetRequest() As ChartRenderRequest
        Return New ChartRenderRequest(Context, ChartUse.Worksheet, Destination)
    End Function

    Private Shared Function Route(id As String, kind As ChartRendererKind, Optional features As IEnumerable(Of String) = Nothing) As ChartRendererCapability
        Return New ChartRendererCapability(id, kind, {ChartUse.Worksheet}, If(features, AllFeatures), {Destination})
    End Function

    Private Shared Function Report(ParamArray routes As ChartRendererCapability()) As ChartCapabilityReport
        Return New ChartCapabilityReport(Context, True, routes)
    End Function

    Private Shared Function Encoded(value As String) As JsonNode
        Return JsonValue.Create(Convert.ToBase64String(Encoding.Unicode.GetBytes(value)))
    End Function

    Private Shared Function ReadFirst(frames As String(), first As String) As ChartDocument
        Return PortableOutputCodec.ReadChartDocument({first}.Concat(frames.Skip(1)))
    End Function

    Private Shared Sub AssertMutation(frames As String(), code As String, edit As Action(Of JsonNode))
        Dim first = JsonNode.Parse(frames(0))
        edit(first)
        AssertCode(code, Sub() ReadFirst(frames, first.ToJsonString()))
    End Sub

    <TestMethod>
    Public Sub AvailableChartRequiresAnActualDrawableElement()
        Dim frames = ControlFrames()
        Dim control = JsonNode.Parse(frames(2))("chart")
        Dim wireSeries = control("series")(0).DeepClone()
        wireSeries("marker") = JsonValue.Create("NoMarker")
        wireSeries("labels") = New JsonArray()
        control("annotations") = New JsonArray()
        control("series") = New JsonArray(wireSeries)
        AssertCode("chart.empty-geometry", Sub() ReadControl(frames, control))

        For Each values In {New Double?() {0}, New Double?() {Nothing, Nothing}, New Double?() {0, 0}}
            Dim points = Enumerable.Repeat(1.0R, values.Length).Zip(values, Function(x, y) New ChartPoint(x, y))
            AssertEmptySelection(Measurement("point-run", ChartConnection.Straight, ChartMarker.NoMarker, points.ToArray()))
        Next
        Dim first = Measurement("first", ChartConnection.Straight, ChartMarker.NoMarker, New ChartPoint(1, 0))
        Dim second = Measurement("second", ChartConnection.Straight, ChartMarker.NoMarker, New ChartPoint(2, 0))
        AssertEmptySelection(first, second)
        AssertEmptySelection(Measurement("step", ChartConnection.RightContinuousStep, ChartMarker.NoMarker,
            New ChartPoint(1, 0), New ChartPoint(2, Nothing), New ChartPoint(2, 1)))

        wireSeries("marker") = JsonValue.Create("Point")
        Assert.AreEqual(3, ReadControl(frames, control).Series(0).Points.Count)
        Dim horizontal = Measurement("horizontal", ChartConnection.Straight, ChartMarker.NoMarker,
            New ChartPoint(1, 0), New ChartPoint(2, 0))
        Dim vertical = Measurement("vertical", ChartConnection.RightContinuousStep, ChartMarker.NoMarker,
            New ChartPoint(2, 0), New ChartPoint(2, 1))
        Dim labeled = Measurement("labeled", ChartConnection.Straight, ChartMarker.NoMarker, New ChartPoint(1, 0, label:="visible"))
        Dim interval = Measurement("interval", ChartConnection.Straight, ChartMarker.NoMarker, New ChartPoint(1, 0, upper:=1))
        Dim coincidentCap = Measurement("coincident", ChartConnection.Straight, ChartMarker.NoMarker,
            New ChartPoint(1, 0, lower:=0, upper:=0))
        Dim boundOnly = Measurement("bound-only", ChartConnection.Disconnected, ChartMarker.Point,
            New ChartPoint(1, Nothing, upper:=1))
        For Each valid In {horizontal, vertical, labeled, interval, coincidentCap, boundOnly}
            Assert.IsNotNull(ChartRendererSelector.SelectRenderer(SelectionChart(first, valid),
                Report(Route("native", ChartRendererKind.EditableNative)), WorksheetRequest()).Renderer)
        Next
        AssertEmptySelection(Measurement("empty-label", ChartConnection.Straight, ChartMarker.NoMarker,
            New ChartPoint(1, 0, label:=" ")))
    End Sub

    <TestMethod>
    Public Sub ControlLimitsRequireAnUnambiguousOrderedPairOnTheSameGrid()
        Dim frames = ControlFrames()
        Dim original = JsonNode.Parse(frames(2))("chart")
        Dim inverted = original.DeepClone()
        inverted("series")(2)("y")(1) = JsonValue.Create("4014000000000000")
        AssertCode("chart.invalid-interval", Sub() ReadControl(frames, inverted))
        Dim reversed = original.DeepClone()
        reversed("series") = New JsonArray(original("series").AsArray().Reverse().Select(Function(item) item.DeepClone()).ToArray())
        Assert.AreEqual(ChartSeriesRole.UpperControl, ReadControl(frames, reversed).Series(0).Role)

        Dim lower = ControlLimit("low", ChartSeriesRole.LowerControl, Nothing, New ChartPoint(1, -2), New ChartPoint(3, 5))
        Dim upper = ControlLimit("high", ChartSeriesRole.UpperControl, Nothing, New ChartPoint(1, 4), New ChartPoint(3, 4))
        AssertIntervalSelection(upper, lower)
        Dim equal = ControlLimit("equal", ChartSeriesRole.LowerControl, Nothing, New ChartPoint(1, -2), New ChartPoint(3, 4))
        Dim gap = ControlLimit("gap", ChartSeriesRole.LowerControl, Nothing, New ChartPoint(1, 1), New ChartPoint(3, Nothing))
        Dim differentGrid = ControlLimit("grid", ChartSeriesRole.LowerControl, Nothing, New ChartPoint(1, -2), New ChartPoint(2, 4))
        AssertIntervalSelection(upper, differentGrid)
        AssertIntervalSelection(upper, equal, lower)
        Dim groupedLower = ControlLimit("low-a", ChartSeriesRole.LowerControl, "a", New ChartPoint(1, 8), New ChartPoint(3, 8))
        Dim groupedUpper = ControlLimit("high-a", ChartSeriesRole.UpperControl, "a", New ChartPoint(1, 9), New ChartPoint(3, 9))
        For Each valid As ChartSeries() In New ChartSeries()() {New ChartSeries() {equal, upper}, New ChartSeries() {gap, upper},
            New ChartSeries() {lower}, New ChartSeries() {upper, groupedLower}, New ChartSeries() {equal, upper, groupedLower, groupedUpper}}
            Assert.IsNotNull(ChartRendererSelector.SelectRenderer(SelectionChart(valid),
                Report(Route("native", ChartRendererKind.EditableNative)), WorksheetRequest()).Renderer)
        Next

        Dim repeatedLow = ControlLimit("repeated-low", ChartSeriesRole.LowerControl, Nothing,
            New ChartPoint(1, 0), New ChartPoint(1, 5))
        Dim repeatedHigh = ControlLimit("repeated-high", ChartSeriesRole.UpperControl, Nothing,
            New ChartPoint(1, 1), New ChartPoint(1, 4))
        AssertIntervalSelection(repeatedLow, repeatedHigh)

        Dim categories As New ChartAxis(ChartScale.Categories, categories:={New ChartLabel("z", "same"), New ChartLabel("a", "same")})
        Dim categoricalLow = ControlLimit("categorical-low", ChartSeriesRole.LowerControl, Nothing,
            New ChartPoint(Nothing, 0, "z"), New ChartPoint(Nothing, 0, "a"))
        Dim categoricalHigh = ControlLimit("categorical-high", ChartSeriesRole.UpperControl, Nothing,
            New ChartPoint(Nothing, 1, "z"), New ChartPoint(Nothing, 1, "a"))
        Dim categorical As New ChartDescription("selection", "selection", "selection", "", "", "", "", ChartKind.Categorical,
            ChartAvailability.Available, categories, New ChartAxis(ChartScale.Linear), {categoricalLow, categoricalHigh})
        Assert.IsNotNull(ChartRendererSelector.SelectRenderer(categorical,
            Report(Route("native", ChartRendererKind.EditableNative)), WorksheetRequest()).Renderer)
        Dim reversedHigh = ControlLimit("reversed-high", ChartSeriesRole.UpperControl, Nothing, categoricalHigh.Points.Reverse().ToArray())
        Dim mismatched As New ChartDescription("selection", "selection", "selection", "", "", "", "", ChartKind.Categorical,
            ChartAvailability.Available, categories, New ChartAxis(ChartScale.Linear), {categoricalLow, reversedHigh})
        AssertCode("chart.invalid-interval", Sub() ChartRendererSelector.SelectRenderer(mismatched,
            Report(Route("native", ChartRendererKind.EditableNative)), WorksheetRequest()))
    End Sub

    Private Shared Function ControlFrames() As String()
        Return File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "TestData", "ChartDocument", "contract-examples.jsonl"))
    End Function

    Private Shared Function ReadControl(frames As String(), chart As JsonNode) As ChartDescription
        Dim page = JsonNode.Parse(frames(2))
        page("chart") = chart.DeepClone()
        Return PortableOutputCodec.ReadChartDocument({frames(0), frames(1), page.ToJsonString()}).Charts(2)
    End Function

    Private Shared Function SelectionChart(ParamArray series As ChartSeries()) As ChartDescription
        Return New ChartDescription("selection", "selection", "selection", "", "", "", "", ChartKind.XY,
            ChartAvailability.Available, New ChartAxis(ChartScale.Linear), New ChartAxis(ChartScale.Linear), series)
    End Function

    Private Shared Function Measurement(id As String, connection As ChartConnection, marker As ChartMarker,
                                        ParamArray points As ChartPoint()) As ChartSeries
        Return New ChartSeries(id, "", ChartSeriesRole.Observation, connection, marker, points)
    End Function

    Private Shared Function ControlLimit(id As String, role As ChartSeriesRole, groupKey As String,
                                         ParamArray points As ChartPoint()) As ChartSeries
        Return New ChartSeries(id, "", role, ChartConnection.Straight, ChartMarker.NoMarker, points, groupKey:=groupKey)
    End Function

    Private Shared Sub AssertEmptySelection(ParamArray series As ChartSeries())
        AssertCode("chart.empty-geometry", Sub() ChartRendererSelector.SelectRenderer(SelectionChart(series),
            Report(Route("native", ChartRendererKind.EditableNative)), WorksheetRequest()))
    End Sub

    Private Shared Sub AssertIntervalSelection(ParamArray series As ChartSeries())
        AssertCode("chart.invalid-interval", Sub() ChartRendererSelector.SelectRenderer(SelectionChart(series),
            Report(Route("native", ChartRendererKind.EditableNative)), WorksheetRequest()))
    End Sub

    Private Shared Sub AssertCode(code As String, action As Action)
        Dim failure = Assert.ThrowsException(Of ChartContractException)(action)
        Assert.AreEqual(code, failure.Code, failure.Message)
    End Sub

    Private Shared Sub CheckFixture(name As String, frames As String())
        Dim actual = Environment.GetEnvironmentVariable("BESH_CHART_CAPTURE_PATH")
        If Not String.IsNullOrEmpty(actual) Then File.WriteAllText(Path.Combine(actual, name & ".jsonl"), String.Join(vbLf, frames) & vbLf)
        Dim fixture = Path.Combine(AppContext.BaseDirectory, "TestData", "ChartDocument", name & ".jsonl")
        CollectionAssert.AreEqual(File.ReadAllLines(fixture), frames)
    End Sub
End Class
