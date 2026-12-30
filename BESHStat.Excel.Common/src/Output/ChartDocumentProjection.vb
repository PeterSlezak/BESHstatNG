Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

''' <summary>Provenance from the owning typed agreement series, before the v1 scatter flattens it.</summary>
Friend NotInheritable Class PreparedAgreementChartIdentity
    Public Sub New(series As AgreementPlotPayloadSeries, input As PreparedAgreementPairs)
        Role = series.Role
        If series.Contributors IsNot Nothing Then
            Observations = Array.AsReadOnly(series.Contributors.Select(
                Function(indices) input.Pairs(indices.Single())).Select(
                Function(pair) New ChartObservation(pair)).ToArray())
        Else
            Observations = Array.AsReadOnly(Array.Empty(Of ChartObservation)())
        End If
    End Sub

    Public ReadOnly Property Role As AgreementPlotSeriesRole
    Public ReadOnly Property Observations As IReadOnlyList(Of ChartObservation)

    Friend Structure ChartObservation
        Public Sub New(pair As AgreementPairRecord)
            Key = "capture-" & pair.CaptureOrdinal.ToString(CultureInfo.InvariantCulture)
            Dim reference = pair.Reference.Origin, test = pair.Test.Origin
            If reference IsNot Nothing AndAlso test IsNot Nothing AndAlso
                reference.WorksheetRow > 0 AndAlso reference.WorksheetRow = test.WorksheetRow Then
                Row = reference.WorksheetRow
            ElseIf pair.LegacyWorksheetRow > 0 Then
                Row = pair.LegacyWorksheetRow
            End If
        End Sub

        Public ReadOnly Property Key As String
        Public ReadOnly Property Row As Integer?
    End Structure
End Class

Public NotInheritable Class PlannedChartSelection
    Friend Sub New(placement As CompositeOutputPlacement, chart As ChartDescription, decision As ChartRendererDecision)
        Me.Placement = placement
        Me.Chart = chart
        Me.Decision = decision
    End Sub

    Public ReadOnly Property Placement As CompositeOutputPlacement
    Public ReadOnly Property Chart As ChartDescription
    Public ReadOnly Property Decision As ChartRendererDecision
End Class

Public NotInheritable Class PlannedChartDocument
    Friend Sub New(plan As CompositeOutputPlan, document As ChartDocument, selections As List(Of PlannedChartSelection))
        Me.Plan = plan
        Me.Document = document
        Me.Selections = selections.AsReadOnly()
    End Sub

    Public ReadOnly Property Plan As CompositeOutputPlan
    Public ReadOnly Property Document As ChartDocument
    Public ReadOnly Property Selections As IReadOnlyList(Of PlannedChartSelection)
End Class

''' <summary>Opt-in projection of captured plot artifacts. It performs no fit, host reads or writes.</summary>
Public NotInheritable Class ChartDocumentProjection
    Private Sub New()
    End Sub

    Public Shared Function Capture(documentId As String, artifacts As IEnumerable(Of OutputPlotArtifact),
                                   Optional cancellation As CancellationToken = Nothing) As ChartDocument
        If artifacts Is Nothing Then Throw New ArgumentNullException(NameOf(artifacts))
        Return New ChartDocument(documentId, artifacts.Select(
            Function(artifact) Project(artifact, Nothing, Nothing, cancellation)), cancellation)
    End Function

    ''' <summary>Associate choices with original planned entries, including nonspatial references and placeholders.</summary>
    Public Shared Function Prepare(plan As CompositeOutputPlan, capabilities As ChartCapabilityReport, request As ChartRenderRequest,
                                   Optional extract As WorksheetOutputPrefix = Nothing,
                                   Optional dependencies As IReadOnlyDictionary(Of String, IReadOnlyList(Of ChartTableDependency)) = Nothing,
                                   Optional cancellation As CancellationToken = Nothing) As PlannedChartDocument
        If plan Is Nothing Then Throw New ArgumentNullException(NameOf(plan))
        If request Is Nothing Then Throw New ArgumentNullException(NameOf(request))
        cancellation.ThrowIfCancellationRequested()
        If request.Use = ChartUse.Worksheet Then
            ChartSnapshot.Require(request.Destination.Value = plan.Target.EffectiveDestination,
                                  "chart.invalid-destination", "plan.target")
        End If
        If extract IsNot Nothing Then
            ChartSnapshot.Require(request.Use = ChartUse.Worksheet AndAlso Object.ReferenceEquals(extract.SourceDocument, plan.SourceDocument) AndAlso
                extract.Layout.Destination = plan.Target.EffectiveDestination AndAlso
                extract.Layout.StartRow = plan.Target.StartRow AndAlso extract.Layout.StartColumn = plan.Target.StartColumn AndAlso
                String.Equals(extract.Layout.WorksheetName, plan.Target.WorksheetName, StringComparison.Ordinal),
                "chart.invalid-binding", "plan.extract")
        End If

        Dim artifacts = plan.SourceDocument.Artifacts.ToDictionary(Function(item) item.Id, StringComparer.Ordinal)
        Dim retained As HashSet(Of String) = Nothing
        If extract IsNot Nothing Then
            retained = New HashSet(Of String)(extract.Document.Artifacts.Select(Function(item) item.Id), StringComparer.Ordinal)
        End If
        If dependencies IsNot Nothing Then
            For Each key In dependencies.Keys
                Dim artifact As OutputArtifact = Nothing
                ChartSnapshot.Require(artifacts.TryGetValue(key, artifact) AndAlso TypeOf artifact Is OutputPlotArtifact,
                                      "chart.invalid-binding", key)
            Next
        End If
        Dim warnings = plan.SourceDocument.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            Where(Function(item) item.Severity = OutputDiagnosticSeverity.Warning).
            Select(Function(item) New ChartLabel(item.Code, item.Message)).ToArray()
        Dim charts As New List(Of ChartDescription)
        Dim plotPlacements As New List(Of CompositeOutputPlacement)
        For Each placement In plan.Items
            cancellation.ThrowIfCancellationRequested()
            If placement.Item.Kind <> CompositeOutputKind.PlotPlaceholder Then Continue For
            ChartSnapshot.Require(charts.Count < ChartDocument.MaximumItems, "chart.resource-limit", "plan.charts")
            Dim artifact = DirectCast(artifacts(placement.Item.ArtifactId), OutputPlotArtifact)
            Dim chartDependencies As IReadOnlyList(Of ChartTableDependency) = Nothing
            If dependencies IsNot Nothing Then dependencies.TryGetValue(artifact.Id, chartDependencies)
            charts.Add(Project(artifact, chartDependencies, warnings, cancellation))
            plotPlacements.Add(placement)
        Next
        Dim document As New ChartDocument(plan.DocumentId, charts, cancellation)
        Dim selections As New List(Of PlannedChartSelection)
        For i = 0 To charts.Count - 1
            Dim chart = charts(i)
            Dim placement = plotPlacements(i)
            Dim failure = CheckBinding(chart, artifacts, retained, extract)
            Dim decision = ChartRendererSelector.SelectValidated(chart, capabilities, request, failure, True, cancellation)
            selections.Add(New PlannedChartSelection(placement, chart, decision))
        Next
        Return New PlannedChartDocument(plan, document, selections)
    End Function

    Private Shared Function CheckBinding(chart As ChartDescription, artifacts As Dictionary(Of String, OutputArtifact),
                                         retained As HashSet(Of String), extract As WorksheetOutputPrefix) As String
        Dim failure As String = Nothing
        For Each dependency In chart.Dependencies
            Dim artifact As OutputArtifact = Nothing
            artifacts.TryGetValue(dependency.TableId, artifact)
            Dim table = TryCast(artifact, OutputTableArtifact)
            ChartSnapshot.Require(table IsNot Nothing AndAlso dependency.LastRow <= table.RowCount AndAlso
                dependency.LastColumn <= table.ColumnCount, "chart.invalid-binding", dependency.TableId)
            If extract?.IsCorrespondenceWindow = True Then
                If Not extract.Covers(dependency) Then failure = "chart.dependency-omitted"
            ElseIf retained IsNot Nothing AndAlso
                (Not retained.Contains(table.Id) OrElse
                 (String.Equals(table.Id, extract.FirstOmittedTable, StringComparison.Ordinal) AndAlso
                  (dependency.LastRow > extract.FirstOmittedRow OrElse
                   (dependency.LastRow = extract.FirstOmittedRow AndAlso dependency.LastColumn >= extract.FirstOmittedColumn)))) Then
                failure = "chart.dependency-omitted"
            End If
        Next
        If failure IsNot Nothing Then Return failure
        If retained IsNot Nothing AndAlso Not retained.Contains(chart.ArtifactId) Then
            Dim plot = TryCast(artifacts(chart.ArtifactId), OutputPlotArtifact)
            If plot?.Data?.Kind <> OutputPlotData.PreparedXYKind AndAlso plot?.Data?.Kind <> OutputPlotData.PreparedCategoricalKind AndAlso
                plot?.Data?.Kind <> "ks" Then Return "chart.extract-omitted"
        End If
        Return Nothing
    End Function

    Private Shared Function Project(artifact As OutputPlotArtifact, dependencies As IEnumerable(Of ChartTableDependency),
                                    warnings As IEnumerable(Of ChartLabel), cancellation As CancellationToken) As ChartDescription
        If artifact Is Nothing Then Throw New ArgumentNullException(NameOf(artifact))
        cancellation.ThrowIfCancellationRequested()
        Dim data = artifact.Data
        If data Is Nothing Then Return Unavailable(artifact, ChartAvailability.ReferenceOnly, "Only a logical plot reference is available.", warnings, dependencies)
        If data.Kind = OutputPlotData.PreparedXYKind OrElse data.Kind = OutputPlotData.PreparedCategoricalKind Then
            Dim isXY = data.Kind = OutputPlotData.PreparedXYKind
            Dim kind = If(isXY, ChartKind.XY, ChartKind.Categorical)
            Dim label = If(isXY, "XY", "categorical")
            Try
                Dim chart = If(isXY, data.PreparedXY, data.PreparedCategorical)
                If chart.ArtifactId <> artifact.Id OrElse chart.ReferenceKey <> artifact.ReferenceKey OrElse chart.Kind <> kind Then
                    Return Unavailable(artifact, ChartAvailability.InvalidData, "The prepared " & label & " chart identity is invalid.", warnings, dependencies)
                End If
                Return New ChartDescription(ChartId(artifact), artifact.Id, artifact.ReferenceKey, chart.Title, chart.Caption,
                    chart.Purpose, chart.Description, chart.Kind, chart.Availability, chart.XAxis, chart.YAxis, chart.Series,
                    chart.DisplayTitle, chart.ShowLegend, chart.Legend, chart.Diagnostic,
                    chart.Warnings.Concat(If(warnings, Enumerable.Empty(Of ChartLabel)())),
                    chart.Annotations, chart.Dependencies.Concat(If(dependencies, Enumerable.Empty(Of ChartTableDependency)())))
            Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is FormatException
                Return Unavailable(artifact, ChartAvailability.InvalidData, "The prepared " & label & " geometry is invalid.", warnings, dependencies)
            End Try
        End If
        If Not data.Available Then Return Unavailable(artifact, ChartAvailability.ScientificUnavailable, data.Diagnostic, warnings, dependencies)
        If Not data.TransportAvailable Then Return Unavailable(artifact, ChartAvailability.TransportUnavailable, data.TransportDiagnostic, warnings, dependencies)
        Select Case data.Kind
            Case "ks"
                Return DistributionCurveProjection.KolmogorovSmirnov(artifact, data, dependencies, warnings, cancellation)
            Case DistributionChartProjection.PlotKind, "box", "paired-differences"
                Try
                    Dim chart = If(data.Kind = "box",
                        DistributionChartProjection.Box(artifact, data.BoxPlot, data.Sources, cancellation),
                        If(data.Kind = "paired-differences", DistributionChartProjection.Box(artifact, data.PairedDifferences.Series,
                            data.Sources, cancellation, data.PairedDifferences), data.PreparedDistribution))
                    Return New ChartDescription(ChartId(artifact), artifact.Id, artifact.ReferenceKey, chart.Title, chart.Caption,
                        chart.Purpose, chart.Description, chart.Kind, chart.Availability, chart.XAxis, chart.YAxis, chart.Series,
                        chart.DisplayTitle, chart.ShowLegend, chart.Legend, chart.Diagnostic, warnings, chart.Annotations, dependencies)
                Catch ex As ArgumentException
                    Return Unavailable(artifact, ChartAvailability.InvalidData, "The prepared distribution geometry is invalid.", warnings, dependencies)
                End Try
            Case "kaplan-meier"
                Dim survival As KaplanMeierPlotArtifactData
                Try
                    survival = data.KaplanMeier
                Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is FormatException
                    Return Unavailable(artifact, ChartAvailability.InvalidData,
                                       "The prepared survival payload has invalid coordinates or presentation.", warnings, dependencies)
                End Try
                Return ProjectSurvival(artifact, survival, dependencies, warnings, cancellation)
            Case "agreement-scatter"
                If data.AgreementIdentity IsNot Nothing Then
                    Return ProjectAgreement(artifact, data.ScatterGeometry, data.AgreementIdentity, dependencies, warnings, cancellation)
                End If
        End Select
        Return Unavailable(artifact, ChartAvailability.UnsupportedProjection,
                           "Prepared semantics are unavailable for this plot profile.", warnings, dependencies)
    End Function

    Private Shared Function ProjectAgreement(artifact As OutputPlotArtifact, scatter As StatisticalPlotSpec,
                                             identities As IReadOnlyList(Of PreparedAgreementChartIdentity),
                                             dependencies As IEnumerable(Of ChartTableDependency), warnings As IEnumerable(Of ChartLabel),
                                             cancellation As CancellationToken) As ChartDescription
        ChartSnapshot.Require(scatter.Series.Count = identities.Count, "chart.invalid-binding", artifact.Id)
        Dim series As New List(Of ChartSeries)
        Dim count As Long
        For i = 0 To scatter.Series.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim item = scatter.Series(i), identity = identities(i)
            Dim key As String
            Dim role As ChartSeriesRole
            Select Case identity.Role
                Case AgreementPlotSeriesRole.Observations : key = "observations" : role = ChartSeriesRole.Observation
                Case AgreementPlotSeriesRole.Fit : key = "fit" : role = ChartSeriesRole.Fit
                Case AgreementPlotSeriesRole.Unity : key = "unity" : role = ChartSeriesRole.Reference
                Case Else : Throw New ChartContractException("chart.unsupported-semantics", artifact.Id)
            End Select
            Dim x = item.XValues, y = item.YValues, labels = item.Labels
            count += x.Length
            If count > ChartDocument.MaximumPoints Then
                Return Unavailable(artifact, ChartAvailability.TransportUnavailable, "Chart point budget exceeded.", warnings, dependencies)
            End If
            ChartSnapshot.Require(identity.Observations.Count = 0 OrElse identity.Observations.Count = x.Length,
                                  "chart.invalid-binding", artifact.Id)
            Dim points(x.Length - 1) As ChartPoint
            For j = 0 To x.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim provenance = If(identity.Observations.Count = 0, Nothing, identity.Observations(j))
                points(j) = New ChartPoint(x(j), y(j), label:=If(labels.Length = 0, Nothing, labels(j)),
                                           sourceRow:=provenance.Row, observationKey:=provenance.Key)
            Next
            series.Add(New ChartSeries(key, item.Name, role, If(item.Connect, ChartConnection.Straight, ChartConnection.Disconnected),
                If(item.Markers, ChartMarker.Point, ChartMarker.NoMarker), points, color:=item.Color, dashed:=item.Dashed,
                emphasis:=item.Emphasis, cancellation:=cancellation))
        Next
        Dim xAxis As New ChartAxis(If(scatter.Logarithmic, ChartScale.Logarithmic, ChartScale.Linear), scatter.XAxisTitle,
                                   minimum:=scatter.XMinimum, maximum:=scatter.XMaximum, majorUnit:=scatter.XMajorUnit)
        Dim yAxis As New ChartAxis(ChartScale.Linear, scatter.YAxisTitle,
                                   minimum:=scatter.YMinimum, maximum:=scatter.YMaximum, majorUnit:=scatter.YMajorUnit)
        Return New ChartDescription(ChartId(artifact), artifact.Id, artifact.ReferenceKey, scatter.Title, artifact.Caption,
            artifact.Purpose, artifact.Description, ChartKind.XY, ChartAvailability.Available, xAxis, yAxis, series,
            showLegend:=True, legend:=series.Select(Function(item) New ChartLabel(item.Id, item.Name)),
            diagnostic:=scatter.Diagnostic, warnings:=warnings, dependencies:=dependencies)
    End Function

    Private Shared Function ProjectSurvival(artifact As OutputPlotArtifact, survival As KaplanMeierPlotArtifactData,
                                            dependencies As IEnumerable(Of ChartTableDependency), warnings As IEnumerable(Of ChartLabel),
                                            cancellation As CancellationToken) As ChartDescription
        Dim options = survival.Options
        Dim series As New List(Of ChartSeries)
        Dim legend As New List(Of ChartLabel)
        Dim count As Long
        For Each item In survival.Geometry
            cancellation.ThrowIfCancellationRequested()
            Dim groupKey = "group-" & item.GroupOrdinal.ToString(CultureInfo.InvariantCulture)
            Dim role As ChartSeriesRole
            Dim roleKey As String
            Select Case item.Role
                Case KaplanMeierSeriesRole.Survival : role = ChartSeriesRole.Survival : roleKey = "curve"
                Case KaplanMeierSeriesRole.Censor : role = ChartSeriesRole.Censor : roleKey = "censor"
                Case KaplanMeierSeriesRole.LowerConfidence : role = ChartSeriesRole.LowerConfidence : roleKey = "lower"
                Case KaplanMeierSeriesRole.UpperConfidence : role = ChartSeriesRole.UpperConfidence : roleKey = "upper"
                Case Else : Throw New ChartContractException("chart.unsupported-semantics", artifact.Id)
            End Select
            Dim key = groupKey & "." & roleKey
            Dim censor = role = ChartSeriesRole.Censor
            Dim bound = role = ChartSeriesRole.LowerConfidence OrElse role = ChartSeriesRole.UpperConfidence
            count += item.Times.Count
            If count > ChartDocument.MaximumPoints OrElse series.Count >= ChartDocument.MaximumItems Then
                Return Unavailable(artifact, ChartAvailability.TransportUnavailable, "Chart geometry budget exceeded.", warnings, dependencies)
            End If
            Dim points(item.Times.Count - 1) As ChartPoint
            For i = 0 To points.Length - 1
                cancellation.ThrowIfCancellationRequested()
                points(i) = New ChartPoint(item.Times(i), item.Probabilities(i))
            Next
            series.Add(New ChartSeries(key, item.Name, role,
                If(censor, ChartConnection.Disconnected, ChartConnection.RightContinuousStep),
                If(censor, ChartMarker.Plus, ChartMarker.NoMarker), points,
                groupKey, item.Group, dashed:=bound, emphasis:=role = ChartSeriesRole.Survival,
                colorKey:=groupKey, cancellation:=cancellation))
            If role = ChartSeriesRole.Survival Then legend.Add(New ChartLabel(key, item.Group))
        Next
        Dim annotations = If(survival.Stratified, {New ChartLabel("pooled-within-groups", "Observed curves pooled within groups")}, Nothing)
        Return New ChartDescription(ChartId(artifact), artifact.Id, artifact.ReferenceKey, options.Title, artifact.Caption,
            artifact.Purpose, artifact.Description, ChartKind.XY, ChartAvailability.Available,
            New ChartAxis(ChartScale.Linear, SurvivalChartPresentation.KmTimeTitle(options.XUnits), options.XUnits, minimum:=0),
            New ChartAxis(ChartScale.Linear, SurvivalChartPresentation.ProbabilityTitle, minimum:=0,
                          maximum:=SurvivalChartPresentation.MaximumProbability, majorUnit:=SurvivalChartPresentation.ProbabilityMajorUnit),
            series, displayTitle:=options.DisplayTitle, showLegend:=options.ShowLegend AndAlso legend.Count > 1, legend:=legend,
            warnings:=warnings, annotations:=annotations, dependencies:=dependencies)
    End Function

    Private Shared Function Unavailable(artifact As OutputPlotArtifact, availability As ChartAvailability, reason As String,
                                        warnings As IEnumerable(Of ChartLabel),
                                        dependencies As IEnumerable(Of ChartTableDependency)) As ChartDescription
        Dim kind = If(artifact.Data?.Kind = "kaplan-meier" OrElse artifact.Data?.Kind = "agreement-scatter" OrElse
                      artifact.Data?.Kind = OutputPlotData.PreparedXYKind,
                      ChartKind.XY, ChartKind.Unspecified)
        Return New ChartDescription(ChartId(artifact), artifact.Id, artifact.ReferenceKey, artifact.Caption, artifact.Caption,
            artifact.Purpose, artifact.Description, kind, availability, Nothing, Nothing, Nothing,
            diagnostic:=If(String.IsNullOrWhiteSpace(reason), "Prepared geometry is unavailable.", reason),
            warnings:=warnings, dependencies:=dependencies)
    End Function

    Private Shared Function ChartId(artifact As OutputPlotArtifact) As String
        Return "chart." & artifact.Id
    End Function
End Class
