Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Public Enum ChartKind
    Unspecified = 0
    XY = 1
    Categorical = 2
End Enum

Public Enum ChartAvailability
    Available = 1
    ScientificUnavailable = 2
    TransportUnavailable = 3
    ReferenceOnly = 4
    UnsupportedProjection = 5
    InvalidData = 6
End Enum

Public Enum ChartScale
    Linear = 1
    Logarithmic = 2
    Categories = 3
    GroupPositions = 4
End Enum

Public Enum ChartAxisOrder
    Forward = 1
    Reverse = 2
End Enum

Public Enum ChartSeriesRole
    Unspecified = 1
    Observation = 2
    Fit = 3
    Reference = 4
    Survival = 5
    Censor = 6
    LowerConfidence = 7
    UpperConfidence = 8
    Centre = 9
    LowerControl = 10
    UpperControl = 11
    ClusteredHistogram = 12
    StackedHistogram = 13
    MirroredHistogram = 14
    HorizontalHistogram = 15
End Enum

Public Enum ChartConnection
    Disconnected = 1
    Straight = 2
    RightContinuousStep = 3
    FilledPolygon = 4
    HistogramBins = 5
    CategoryColumns = 6
End Enum

Public Enum ChartMarker
    NoMarker = 1
    Point = 2
    Plus = 3
    Diamond = 4
End Enum

Public NotInheritable Class ChartContractException
    Inherits ArgumentException

    Friend Sub New(code As String, location As String)
        MyBase.New(code & ": " & location)
        Me.Code = code
        Me.Location = location
    End Sub

    Public ReadOnly Property Code As String
    Public ReadOnly Property Location As String
End Class

''' <summary>A display label with an independent, stable ordinal key.</summary>
Public NotInheritable Class ChartLabel
    Public Sub New(key As String, text As String)
        Me.Key = key
        Me.Text = If(text, "")
    End Sub

    Public ReadOnly Property Key As String
    Public ReadOnly Property Text As String
End Class

''' <summary>Missing bounds and major unit use automatic scale. Categories retain their supplied order.</summary>
Public NotInheritable Class ChartAxis
    Public Sub New(scale As ChartScale, Optional title As String = "", Optional units As String = "",
                   Optional minimum As Double? = Nothing, Optional maximum As Double? = Nothing,
                   Optional majorUnit As Double? = Nothing, Optional order As ChartAxisOrder = ChartAxisOrder.Forward,
                   Optional categories As IEnumerable(Of ChartLabel) = Nothing)
        Me.Scale = scale
        Me.Title = If(title, "")
        Me.Units = If(units, "")
        Me.Minimum = minimum
        Me.Maximum = maximum
        Me.MajorUnit = majorUnit
        Me.Order = order
        Me.Categories = ChartSnapshot.Copy(categories, ChartDocument.MaximumPoints, "axis.categories")
    End Sub

    Public ReadOnly Property Scale As ChartScale
    Public ReadOnly Property Title As String
    Public ReadOnly Property Units As String
    Public ReadOnly Property Minimum As Double?
    Public ReadOnly Property Maximum As Double?
    Public ReadOnly Property MajorUnit As Double?
    Public ReadOnly Property Order As ChartAxisOrder
    Public ReadOnly Property Categories As IReadOnlyList(Of ChartLabel)
End Class

''' <summary>X is numeric or a category key. An absent Y breaks a stroke at this X. Intervals are in Y units.</summary>
Public Structure ChartPoint
    Public Sub New(x As Double?, y As Double?, Optional categoryKey As String = Nothing,
                   Optional label As String = Nothing, Optional sourceRow As Integer? = Nothing,
                   Optional lower As Double? = Nothing, Optional upper As Double? = Nothing,
                   Optional observationKey As String = Nothing)
        Me.X = x
        Me.Y = y
        Me.CategoryKey = categoryKey
        Me.Label = label
        Me.SourceRow = sourceRow
        Me.Lower = lower
        Me.Upper = upper
        Me.ObservationKey = observationKey
    End Sub

    Public ReadOnly Property X As Double?
    Public ReadOnly Property Y As Double?
    Public ReadOnly Property CategoryKey As String
    Public ReadOnly Property Label As String
    Public ReadOnly Property SourceRow As Integer?
    Public ReadOnly Property Lower As Double?
    Public ReadOnly Property Upper As Double?
    Public ReadOnly Property ObservationKey As String
End Structure

Public NotInheritable Class ChartSeries
    Public Sub New(id As String, name As String, role As ChartSeriesRole, connection As ChartConnection,
                   marker As ChartMarker, points As IEnumerable(Of ChartPoint),
                   Optional groupKey As String = Nothing, Optional groupLabel As String = Nothing,
                   Optional color As Integer? = Nothing, Optional dashed As Boolean = False,
                   Optional emphasis As Boolean = False, Optional colorKey As String = Nothing,
                   Optional cancellation As CancellationToken = Nothing)
        Me.Id = id
        Me.Name = If(name, "")
        Me.Role = role
        Me.Connection = connection
        Me.Marker = marker
        Me.Points = ChartSnapshot.Copy(points, ChartDocument.MaximumPoints, "series.points", cancellation)
        Me.GroupKey = groupKey
        Me.GroupLabel = groupLabel
        Me.Color = color
        Me.Dashed = dashed
        Me.Emphasis = emphasis
        Me.ColorKey = colorKey
    End Sub

    Public ReadOnly Property Id As String
    Public ReadOnly Property Name As String
    Public ReadOnly Property Role As ChartSeriesRole
    Public ReadOnly Property Connection As ChartConnection
    Public ReadOnly Property Marker As ChartMarker
    Public ReadOnly Property Points As IReadOnlyList(Of ChartPoint)
    Public ReadOnly Property GroupKey As String
    Public ReadOnly Property GroupLabel As String
    Public ReadOnly Property Color As Integer?
    Public ReadOnly Property ColorKey As String
    Public ReadOnly Property Dashed As Boolean
    Public ReadOnly Property Emphasis As Boolean
End Class

''' <summary>Result cells a route depends on, by table ID and one-based inclusive matrix coordinates.</summary>
Public NotInheritable Class ChartTableDependency
    Public Sub New(tableId As String, firstRow As Integer, firstColumn As Integer, lastRow As Integer, lastColumn As Integer)
        Me.TableId = tableId
        Me.FirstRow = firstRow
        Me.FirstColumn = firstColumn
        Me.LastRow = lastRow
        Me.LastColumn = lastColumn
    End Sub

    Public ReadOnly Property TableId As String
    Public ReadOnly Property FirstRow As Integer
    Public ReadOnly Property FirstColumn As Integer
    Public ReadOnly Property LastRow As Integer
    Public ReadOnly Property LastColumn As Integer
End Class

Public NotInheritable Class ChartDescription
    Public Sub New(id As String, artifactId As String, referenceKey As String, title As String,
                   caption As String, purpose As String, description As String, kind As ChartKind,
                   availability As ChartAvailability, xAxis As ChartAxis, yAxis As ChartAxis,
                   series As IEnumerable(Of ChartSeries), Optional displayTitle As Boolean = True,
                   Optional showLegend As Boolean = False, Optional legend As IEnumerable(Of ChartLabel) = Nothing,
                   Optional diagnostic As String = "", Optional warnings As IEnumerable(Of ChartLabel) = Nothing,
                   Optional annotations As IEnumerable(Of ChartLabel) = Nothing,
                   Optional dependencies As IEnumerable(Of ChartTableDependency) = Nothing)
        Me.Id = id
        Me.ArtifactId = artifactId
        Me.ReferenceKey = referenceKey
        Me.Title = If(title, "")
        Me.Caption = If(caption, "")
        Me.Purpose = If(purpose, "")
        Me.Description = If(description, "")
        Me.Kind = kind
        Me.Availability = availability
        Me.XAxis = xAxis
        Me.YAxis = yAxis
        Me.Series = ChartSnapshot.Copy(series, ChartDocument.MaximumItems, "chart.series")
        Me.DisplayTitle = displayTitle
        Me.ShowLegend = showLegend
        Me.Legend = ChartSnapshot.Copy(legend, ChartDocument.MaximumItems, "chart.legend")
        Me.Diagnostic = If(diagnostic, "")
        Me.Warnings = ChartSnapshot.Copy(warnings, ChartDocument.MaximumItems, "chart.warnings")
        Me.Annotations = ChartSnapshot.Copy(annotations, ChartDocument.MaximumItems, "chart.annotations")
        Me.Dependencies = ChartSnapshot.Copy(dependencies, ChartDocument.MaximumItems, "chart.dependencies")
    End Sub

    Public ReadOnly Property Id As String
    Public ReadOnly Property ArtifactId As String
    Public ReadOnly Property ReferenceKey As String
    Public ReadOnly Property Title As String
    Public ReadOnly Property Caption As String
    Public ReadOnly Property Purpose As String
    Public ReadOnly Property Description As String
    Public ReadOnly Property Kind As ChartKind
    Public ReadOnly Property Availability As ChartAvailability
    Public ReadOnly Property XAxis As ChartAxis
    Public ReadOnly Property YAxis As ChartAxis
    Public ReadOnly Property Series As IReadOnlyList(Of ChartSeries)
    Public ReadOnly Property DisplayTitle As Boolean
    Public ReadOnly Property ShowLegend As Boolean
    ''' <summary>Ordered series IDs. Missing membership omits an entry. Empty text is valid membership.</summary>
    Public ReadOnly Property Legend As IReadOnlyList(Of ChartLabel)
    Public ReadOnly Property Diagnostic As String
    Public ReadOnly Property Warnings As IReadOnlyList(Of ChartLabel)
    Public ReadOnly Property Annotations As IReadOnlyList(Of ChartLabel)
    Public ReadOnly Property Dependencies As IReadOnlyList(Of ChartTableDependency)
End Class

''' <summary>Immutable, validated chart snapshot. All coordinates are contained in the document.</summary>
Public NotInheritable Class ChartDocument
    Public Const CurrentVersion As Integer = 1
    Public Const MaximumItems As Integer = PortableOutputCodec.MaximumArtifacts
    Public Const MaximumPoints As Integer = PortableOutputCodec.MaximumValues
    ' A complete 4,096-point profile uses 8,193 vertices. Reserve the rest for summaries and observations.
    ' The prepared violin cap also bounds the SVG renderer and its worksheet PNG route.
    Public Const MaximumPreparedViolinPoints As Integer = 10000
    Public Const MaximumPreparedViolinGroups As Integer = 24
    Public Const MaximumPreparedViolinSeries As Integer = 160

    Public Sub New(id As String, charts As IEnumerable(Of ChartDescription), Optional cancellation As CancellationToken = Nothing)
        Me.Id = id
        Me.Charts = ChartSnapshot.Copy(charts, MaximumItems, "document.charts", cancellation)
        Validate(cancellation)
    End Sub

    Public ReadOnly Property Id As String
    Public ReadOnly Property Charts As IReadOnlyList(Of ChartDescription)

    Public Sub Validate(Optional cancellation As CancellationToken = Nothing)
        ChartSnapshot.Id(Id, "document.id")
        Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
        Dim artifacts As New HashSet(Of String)(StringComparer.Ordinal)
        cancellation.ThrowIfCancellationRequested()
        For Each chart In Charts
            ChartSnapshot.Require(chart IsNot Nothing, "chart.invalid", "document.charts")
            ChartSnapshot.Require(ids.Add(chart.Id) AndAlso artifacts.Add(chart.ArtifactId), "chart.duplicate-id", "document.charts")
            ChartValidation.Validate(chart, cancellation)
        Next
    End Sub
End Class

Friend NotInheritable Class ChartSnapshot
    Private Sub New()
    End Sub

    Friend Shared Function Copy(Of T)(values As IEnumerable(Of T), maximum As Integer, location As String,
                                      Optional cancellation As CancellationToken = Nothing) As IReadOnlyList(Of T)
        cancellation.ThrowIfCancellationRequested()
        Dim result As New List(Of T)
        If values IsNot Nothing Then
            For Each value In values
                cancellation.ThrowIfCancellationRequested()
                Require(result.Count < maximum, "chart.resource-limit", location)
                result.Add(value)
            Next
        End If
        Return result.AsReadOnly()
    End Function

    Friend Shared Sub Require(test As Boolean, code As String, location As String)
        If Not test Then Throw New ChartContractException(code, location)
    End Sub

    Friend Shared Sub Id(value As String, location As String)
        Require(Not String.IsNullOrWhiteSpace(value), "chart.invalid-id", location)
        Require(value.Length <= 32767, "chart.resource-limit", location)
    End Sub

    Friend Shared Sub Known(Of T As Structure)(value As T, location As String)
        Require([Enum].IsDefined(GetType(T), value), "chart.unsupported-semantics", location)
    End Sub
End Class
