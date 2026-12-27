Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Public Enum ChartUse
    Preview = 1
    Worksheet = 2
    Export = 3
End Enum

Public Enum ChartRendererKind
    EditableNative = 1
    Vector = 2
    Image = 3
End Enum

''' <summary>Stable feature tokens for a host declaration. Additional host tokens may be ignored by this version.</summary>
Public Enum ChartFeature
    XY
    Categories
    LogAxis
    ExplicitAxis
    ReversedAxis
    Markers
    PlusMarker
    StraightLine
    RightContinuousStep
    Gaps
    Dashes
    Emphasis
    Colors
    PointLabels
    Intervals
    ReferenceLines
    Legend
    Annotations
    AccessibleDescription
    FilledPolygon = 100
    HistogramBins = 101
    CategoryColumns = 102
    GroupPositions = 103
    DiamondMarker = 104
End Enum

Public NotInheritable Class ChartRendererCapability
    Public Sub New(id As String, kind As ChartRendererKind, uses As IEnumerable(Of ChartUse), features As IEnumerable(Of String),
                   Optional destinations As IEnumerable(Of SpreadsheetOutputDestination) = Nothing,
                   Optional maximumPoints As Integer? = Nothing, Optional maximumSeries As Integer? = Nothing,
                   Optional maximumCategories As Integer? = Nothing)
        ChartSnapshot.Id(id, "renderer.id")
        ChartSnapshot.Known(kind, "renderer.kind")
        Me.Id = id
        Me.Kind = kind
        Me.Uses = ChartSnapshot.Copy(uses, ChartDocument.MaximumItems, "renderer.uses")
        Me.Features = ChartSnapshot.Copy(features, ChartDocument.MaximumItems, "renderer.features")
        Me.Destinations = ChartSnapshot.Copy(destinations, ChartDocument.MaximumItems, "renderer.destinations")
        For Each use In Me.Uses
            ChartSnapshot.Known(use, "renderer.uses")
        Next
        For Each destination In Me.Destinations
            ChartSnapshot.Require(HostCapabilityIds.ForDestination(destination) IsNot Nothing,
                "chart.unsupported-semantics", "renderer.destinations")
        Next
        For Each feature In Me.Features
            ChartSnapshot.Id(feature, "renderer.features")
        Next
        For Each maximum In {maximumPoints, maximumSeries, maximumCategories}
            ChartSnapshot.Require(Not maximum.HasValue OrElse maximum.Value >= 0, "chart.invalid-resource-limit", id)
        Next
        Me.MaximumPoints = maximumPoints
        Me.MaximumSeries = maximumSeries
        Me.MaximumCategories = maximumCategories
    End Sub

    Public ReadOnly Property Id As String
    Public ReadOnly Property Kind As ChartRendererKind
    Public ReadOnly Property Uses As IReadOnlyList(Of ChartUse)
    Public ReadOnly Property Features As IReadOnlyList(Of String)
    Public ReadOnly Property Destinations As IReadOnlyList(Of SpreadsheetOutputDestination)
    Public ReadOnly Property MaximumPoints As Integer?
    Public ReadOnly Property MaximumSeries As Integer?
    Public ReadOnly Property MaximumCategories As Integer?
End Class

''' <summary>Detached host declarations for an identified observation of a host and context.</summary>
Public NotInheritable Class ChartCapabilityReport
    Public Sub New(contextId As String, available As Boolean, capabilities As IEnumerable(Of ChartRendererCapability))
        ChartSnapshot.Id(contextId, "capabilities.contextId")
        Me.ContextId = contextId
        Me.Available = available
        Me.Capabilities = ChartSnapshot.Copy(capabilities, ChartDocument.MaximumItems, "capabilities.renderers")
        Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
        For Each renderer In Me.Capabilities
            ChartSnapshot.Require(renderer IsNot Nothing AndAlso ids.Add(renderer.Id), "chart.invalid-capabilities", "capabilities.renderers")
        Next
    End Sub

    Public ReadOnly Property ContextId As String
    Public ReadOnly Property Available As Boolean
    Public ReadOnly Property Capabilities As IReadOnlyList(Of ChartRendererCapability)
End Class

Public NotInheritable Class ChartRenderRequest
    Public Sub New(contextId As String, use As ChartUse, Optional destination As SpreadsheetOutputDestination? = Nothing,
                   Optional requireEditable As Boolean = False, Optional allowVector As Boolean = True,
                   Optional allowImage As Boolean = True)
        ChartSnapshot.Id(contextId, "request.contextId")
        ChartSnapshot.Known(use, "request.use")
        ChartSnapshot.Require((use = ChartUse.Worksheet) = destination.HasValue AndAlso
            (Not destination.HasValue OrElse HostCapabilityIds.ForDestination(destination.Value) IsNot Nothing),
            "chart.invalid-destination", "request.destination")
        Me.ContextId = contextId
        Me.Use = use
        Me.Destination = destination
        Me.RequireEditable = requireEditable
        Me.AllowVector = allowVector
        Me.AllowImage = allowImage
    End Sub

    Public ReadOnly Property ContextId As String
    Public ReadOnly Property Use As ChartUse
    Public ReadOnly Property Destination As SpreadsheetOutputDestination?
    Public ReadOnly Property RequireEditable As Boolean
    Public ReadOnly Property AllowVector As Boolean
    Public ReadOnly Property AllowImage As Boolean
End Class

Public NotInheritable Class ChartRendererAssessment
    Friend Sub New(rendererId As String, reasons As List(Of String), missingFeatures As String())
        Me.RendererId = rendererId
        Me.Reasons = reasons.AsReadOnly()
        Me.MissingFeatures = Array.AsReadOnly(missingFeatures)
    End Sub

    Public ReadOnly Property RendererId As String
    Public ReadOnly Property Reasons As IReadOnlyList(Of String)
    Public ReadOnly Property MissingFeatures As IReadOnlyList(Of String)
End Class

''' <summary>A representability decision. Host preflight, consent and publication are separate operations.</summary>
Public NotInheritable Class ChartRendererDecision
    Friend Sub New(code As String, renderer As ChartRendererCapability, required As String(),
                   Optional assessments As IEnumerable(Of ChartRendererAssessment) = Nothing)
        Me.Code = code
        Me.Renderer = renderer
        RequiredFeatures = Array.AsReadOnly(required)
        Me.Assessments = ChartSnapshot.Copy(assessments, ChartDocument.MaximumItems, "selection.assessments")
    End Sub

    Public ReadOnly Property Code As String
    Public ReadOnly Property Renderer As ChartRendererCapability
    Public ReadOnly Property RequiredFeatures As IReadOnlyList(Of String)
    Public ReadOnly Property Assessments As IReadOnlyList(Of ChartRendererAssessment)
End Class

Public NotInheritable Class ChartRendererSelector
    Private Sub New()
    End Sub

    Public Shared Function SelectRenderer(chart As ChartDescription, capabilities As ChartCapabilityReport,
                                          request As ChartRenderRequest,
                                          Optional cancellation As CancellationToken = Nothing) As ChartRendererDecision
        If chart Is Nothing Then Throw New ArgumentNullException(NameOf(chart))
        ChartValidation.Validate(chart, cancellation)
        Return SelectValidated(chart, capabilities, request, Nothing, False, cancellation)
    End Function

    Friend Shared Function SelectValidated(chart As ChartDescription, capabilities As ChartCapabilityReport,
                                           request As ChartRenderRequest, bindingFailure As String, dependenciesVerified As Boolean,
                                           cancellation As CancellationToken) As ChartRendererDecision
        If request Is Nothing Then Throw New ArgumentNullException(NameOf(request))
        cancellation.ThrowIfCancellationRequested()
        If chart.Availability <> ChartAvailability.Available Then
            Return New ChartRendererDecision(AvailabilityCode(chart.Availability), Nothing, Array.Empty(Of String)())
        End If
        Dim required = Requirements(chart, cancellation)
        If bindingFailure IsNot Nothing Then Return New ChartRendererDecision(bindingFailure, Nothing, required)
        If chart.Dependencies.Count > 0 AndAlso request.Use = ChartUse.Worksheet AndAlso Not dependenciesVerified Then
            Return New ChartRendererDecision("chart.dependency-unverified", Nothing, required)
        End If
        Return Choose(chart, capabilities, request, required, cancellation)
    End Function

    Private Shared Function Choose(chart As ChartDescription, capabilities As ChartCapabilityReport,
                                   request As ChartRenderRequest, required As String(),
                                   cancellation As CancellationToken) As ChartRendererDecision
        If capabilities Is Nothing OrElse Not capabilities.Available Then
            Return New ChartRendererDecision(CapabilityPreflightCodes.HostUnavailable, Nothing, required)
        End If
        If Not String.Equals(request.ContextId, capabilities.ContextId, StringComparison.Ordinal) Then
            Return New ChartRendererDecision("chart.capabilities-stale", Nothing, required)
        End If

        Dim assessments As New List(Of ChartRendererAssessment)
        Dim choice As ChartRendererCapability = Nothing
        Dim points = chart.Series.Sum(Function(series) series.Points.Count)
        For Each renderer In capabilities.Capabilities.OrderBy(Function(route) route.Kind).
            ThenBy(Function(route) route.Id, StringComparer.Ordinal)
            cancellation.ThrowIfCancellationRequested()
            Dim reasons As New List(Of String)
            Dim missing = required.Except(renderer.Features, StringComparer.Ordinal).ToArray()
            If Not renderer.Uses.Contains(request.Use) Then reasons.Add("chart.use-unsupported")
            If request.Destination.HasValue AndAlso Not renderer.Destinations.Contains(request.Destination.Value) Then
                reasons.Add(CapabilityPreflightCodes.UnsupportedDestination)
            End If
            If request.RequireEditable AndAlso renderer.Kind <> ChartRendererKind.EditableNative Then reasons.Add("chart.editability-required")
            If (renderer.Kind = ChartRendererKind.Vector AndAlso Not request.AllowVector) OrElse
                (renderer.Kind = ChartRendererKind.Image AndAlso Not request.AllowImage) Then reasons.Add("chart.fallback-disabled")
            If missing.Length > 0 Then reasons.Add("chart.features-missing")
            If Exceeds(points, renderer.MaximumPoints) Then reasons.Add("chart.point-limit")
            If Exceeds(chart.Series.Count, renderer.MaximumSeries) Then reasons.Add("chart.series-limit")
            If Exceeds(chart.XAxis.Categories.Count, renderer.MaximumCategories) Then reasons.Add("chart.category-limit")
            assessments.Add(New ChartRendererAssessment(renderer.Id, reasons, missing))
            If choice Is Nothing AndAlso reasons.Count = 0 Then choice = renderer
        Next
        Return New ChartRendererDecision(If(choice Is Nothing, "chart.renderer-unavailable", "chart.renderer-selected"),
                                         choice, required, assessments)
    End Function

    Private Shared Function Exceeds(count As Integer, maximum As Integer?) As Boolean
        Return maximum.HasValue AndAlso count > maximum.Value
    End Function

    Private Shared Function AvailabilityCode(availability As ChartAvailability) As String
        Select Case availability
            Case ChartAvailability.ScientificUnavailable : Return "chart.scientific-unavailable"
            Case ChartAvailability.TransportUnavailable : Return "chart.transport-unavailable"
            Case ChartAvailability.ReferenceOnly : Return "chart.reference-only"
            Case ChartAvailability.InvalidData : Return "chart.invalid-prepared-data"
            Case Else : Return "chart.projection-unsupported"
        End Select
    End Function

    Private Shared Function Requirements(chart As ChartDescription, cancellation As CancellationToken) As String()
        Dim result As New HashSet(Of ChartFeature) From {If(chart.Kind = ChartKind.XY, ChartFeature.XY, ChartFeature.Categories)}
        For Each axis In {chart.XAxis, chart.YAxis}
            If axis.Scale = ChartScale.Logarithmic Then result.Add(ChartFeature.LogAxis)
            If axis.Minimum.HasValue OrElse axis.Maximum.HasValue OrElse axis.MajorUnit.HasValue Then result.Add(ChartFeature.ExplicitAxis)
            If axis.Order = ChartAxisOrder.Reverse Then result.Add(ChartFeature.ReversedAxis)
        Next
        If chart.ShowLegend Then result.Add(ChartFeature.Legend)
        If chart.Annotations.Count > 0 Then result.Add(ChartFeature.Annotations)
        If chart.Description.Length > 0 Then result.Add(ChartFeature.AccessibleDescription)
        For Each series In chart.Series
            If series.Marker <> ChartMarker.NoMarker Then result.Add(ChartFeature.Markers)
            If series.Marker = ChartMarker.Plus Then result.Add(ChartFeature.PlusMarker)
            If chart.XAxis.Scale = ChartScale.GroupPositions Then result.Add(ChartFeature.GroupPositions)
            If series.Connection = ChartConnection.FilledPolygon Then result.Add(ChartFeature.FilledPolygon)
            If series.Connection = ChartConnection.HistogramBins Then result.Add(ChartFeature.HistogramBins)
            If series.Connection = ChartConnection.CategoryColumns Then result.Add(ChartFeature.CategoryColumns)
            If series.Marker = ChartMarker.Diamond Then result.Add(ChartFeature.DiamondMarker)
            If series.Connection = ChartConnection.Straight Then result.Add(ChartFeature.StraightLine)
            If series.Connection = ChartConnection.RightContinuousStep Then result.Add(ChartFeature.RightContinuousStep)
            If series.Dashed Then result.Add(ChartFeature.Dashes)
            If series.Emphasis Then result.Add(ChartFeature.Emphasis)
            If series.Color.HasValue OrElse series.ColorKey IsNot Nothing Then result.Add(ChartFeature.Colors)
            Select Case series.Role
                Case ChartSeriesRole.LowerConfidence, ChartSeriesRole.UpperConfidence
                    result.Add(ChartFeature.Intervals)
                Case ChartSeriesRole.Reference, ChartSeriesRole.Centre, ChartSeriesRole.LowerControl, ChartSeriesRole.UpperControl
                    result.Add(ChartFeature.ReferenceLines)
            End Select
            For Each point In series.Points
                cancellation.ThrowIfCancellationRequested()
                If Not point.Y.HasValue Then result.Add(ChartFeature.Gaps)
                If point.Label IsNot Nothing Then result.Add(ChartFeature.PointLabels)
                If point.Lower.HasValue OrElse point.Upper.HasValue Then result.Add(ChartFeature.Intervals)
            Next
        Next
        Return result.Select(Function(feature) feature.ToString()).OrderBy(Function(token) token, StringComparer.Ordinal).ToArray()
    End Function
End Class
