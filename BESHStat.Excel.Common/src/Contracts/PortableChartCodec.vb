Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Runtime.Serialization
Imports System.Threading

Partial Public NotInheritable Class PortableOutputCodec
    Private Const DistributionFeature As String = "distribution-geometry"
    Private Shared Function NeedsDistributionSemantics(chart As ChartDescription) As Boolean
        Return chart IsNot Nothing AndAlso ((chart.XAxis IsNot Nothing AndAlso chart.XAxis.Scale = ChartScale.GroupPositions) OrElse
            chart.Series.Any(Function(s) s.Connection >= ChartConnection.FilledPolygon OrElse s.Marker = ChartMarker.Diamond))
    End Function

    Private Const ChartDocumentSchema As String = "beshstat.output.chart-document"

    ''' <summary>One bounded JSON frame per chart, in order. An empty document has a single empty frame.</summary>
    Public Shared Iterator Function WriteChartDocument(document As ChartDocument,
                                                       Optional cancellation As CancellationToken = Nothing) As IEnumerable(Of String)
        If document Is Nothing Then Throw New ArgumentNullException(NameOf(document))
        cancellation.ThrowIfCancellationRequested()
        For index = 0 To Math.Max(0, document.Charts.Count - 1)
            cancellation.ThrowIfCancellationRequested()
            Dim chart = If(document.Charts.Count = 0, Nothing, document.Charts(index))
            Dim frame As New ChartWirePage With {.Schema = ChartDocumentSchema, .Version = ChartDocument.CurrentVersion,
                .TextEncoding = TextEncoding, .DocumentId = EncodeText(document.Id, New Budget()), .Index = index,
                .Count = document.Charts.Count, .Required = If(NeedsDistributionSemantics(chart), {DistributionFeature}, Array.Empty(Of String)()),
                .Chart = If(chart Is Nothing, Nothing, CaptureChart(chart, cancellation))}
            Dim json As String
            Using stream As New ChartFrameStream(cancellation)
                NewSerializer(GetType(ChartWirePage)).WriteObject(stream, frame)
                json = Utf8.GetString(stream.ToArray())
            End Using
            Yield json
        Next
    End Function

    ''' <summary>Read a complete ordered document. Partial, duplicate and foreign frames fail.</summary>
    Public Shared Function ReadChartDocument(frames As IEnumerable(Of String),
                                             Optional cancellation As CancellationToken = Nothing) As ChartDocument
        If frames Is Nothing Then Throw New ArgumentNullException(NameOf(frames))
        Dim charts As New List(Of ChartDescription)
        Dim count = -1
        Dim id As String = Nothing
        Dim index = 0
        cancellation.ThrowIfCancellationRequested()
        For Each frameText As String In frames
            cancellation.ThrowIfCancellationRequested()
            ChartSnapshot.Require(count < 0 OrElse index < Math.Max(1, count), "chart.invalid-pages", "extra frame")
            Try
                ChartSnapshot.Require(frameText IsNot Nothing AndAlso frameText.Length > 0, "chart.wire-invalid", "empty frame")
                ChartSnapshot.Require(frameText.Length <= MaximumCharacters, "chart.resource-limit", "chart frame")
                Dim frame = Deserialize(Of ChartWirePage)(frameText, "chart-page", AddressOf ChartWireShape,
                                                           AddressOf ChartWireArrayLimit, cancellation)
                ChartSnapshot.Require(frame.Schema = ChartDocumentSchema AndAlso frame.Version = ChartDocument.CurrentVersion AndAlso
                    frame.TextEncoding = TextEncoding, "chart.unsupported-version", "chart envelope")
                Dim distribution = frame.Required.SequenceEqual({DistributionFeature}, StringComparer.Ordinal)
                ChartSnapshot.Require(frame.Required.Length = 0 OrElse distribution, "chart.unsupported-semantics", "chart.required")
                ChartSnapshot.Require(frame.Count >= 0 AndAlso frame.Count <= ChartDocument.MaximumItems,
                                      "chart.resource-limit", "chart.count")
                Dim currentId = DecodeText(frame.DocumentId, New Budget())
                If count = -1 Then
                    count = frame.Count
                    id = currentId
                End If
                ChartSnapshot.Require(String.Equals(id, currentId, StringComparison.Ordinal) AndAlso
                    frame.Count = count AndAlso frame.Index = index AndAlso ((count = 0) = (frame.Chart Is Nothing)),
                    "chart.invalid-pages", "chart envelope")
                Dim chart = If(frame.Chart Is Nothing, Nothing, RestoreChart(frame.Chart, cancellation))
                ChartSnapshot.Require(distribution = NeedsDistributionSemantics(chart), "chart.unsupported-semantics", "chart.required")
                If chart IsNot Nothing Then charts.Add(chart)
            Catch ex As ArgumentException When Not TypeOf ex Is ChartContractException
                Throw New ChartContractException("chart.wire-invalid", ex.Message)
            End Try
            index += 1
        Next
        ChartSnapshot.Require(count >= 0 AndAlso index = Math.Max(1, count), "chart.invalid-pages", "incomplete document")
        Return New ChartDocument(id, charts, cancellation)
    End Function

    Private Shared Function CaptureChart(chart As ChartDescription, cancellation As CancellationToken) As ChartWireRecord
        Dim budget As New Budget()
        Try
            Return New ChartWireRecord With {.Id = EncodeText(chart.Id, budget), .ArtifactId = EncodeText(chart.ArtifactId, budget),
                .ReferenceKey = EncodeText(chart.ReferenceKey, budget), .Title = EncodeText(chart.Title, budget),
                .Caption = EncodeText(chart.Caption, budget), .Purpose = EncodeText(chart.Purpose, budget),
                .Description = EncodeText(chart.Description, budget), .Kind = chart.Kind.ToString(),
                .Availability = chart.Availability.ToString(), .Diagnostic = EncodeText(chart.Diagnostic, budget),
                .DisplayTitle = chart.DisplayTitle, .ShowLegend = chart.ShowLegend,
                .XAxis = CaptureChartAxis(chart.XAxis, budget, cancellation), .YAxis = CaptureChartAxis(chart.YAxis, budget, cancellation),
                .Series = chart.Series.Select(Function(series) CaptureChartSeries(series, chart.Kind, budget, cancellation)).ToArray(),
                .Legend = CaptureChartLabels(chart.Legend, budget, cancellation), .Warnings = CaptureChartLabels(chart.Warnings, budget, cancellation),
                .Annotations = CaptureChartLabels(chart.Annotations, budget, cancellation),
                .Dependencies = chart.Dependencies.Select(Function(binding) New ChartWireDependency With {
                    .TableId = EncodeText(binding.TableId, budget), .FirstRow = binding.FirstRow, .FirstColumn = binding.FirstColumn,
                    .LastRow = binding.LastRow, .LastColumn = binding.LastColumn}).ToArray()}
        Catch ex As ArgumentException When Not TypeOf ex Is ChartContractException
            Throw New ChartContractException("chart.resource-limit", chart.Id)
        End Try
    End Function

    Private Shared Function RestoreChart(chart As ChartWireRecord, cancellation As CancellationToken) As ChartDescription
        Dim budget As New Budget()
        Dim kind = ChartToken(Of ChartKind)(chart.Kind, "chart.kind")
        Dim count As Long
        For Each series In chart.Series
            cancellation.ThrowIfCancellationRequested()
            ChartSnapshot.Require(series.Count > 0 AndAlso series.Count = series.Y.Length, "chart.invalid-count", "chart.series")
            count += series.Count
            ChartSnapshot.Require(count <= ChartDocument.MaximumPoints, "chart.resource-limit", "chart.series")
        Next
        Return New ChartDescription(DecodeText(chart.Id, budget), DecodeText(chart.ArtifactId, budget),
            DecodeText(chart.ReferenceKey, budget), DecodeText(chart.Title, budget), DecodeText(chart.Caption, budget),
            DecodeText(chart.Purpose, budget), DecodeText(chart.Description, budget), kind,
            ChartToken(Of ChartAvailability)(chart.Availability, "chart.availability"),
            RestoreChartAxis(chart.XAxis, budget, cancellation), RestoreChartAxis(chart.YAxis, budget, cancellation),
            chart.Series.Select(Function(series) RestoreChartSeries(series, kind, budget, cancellation)), chart.DisplayTitle, chart.ShowLegend,
            RestoreChartLabels(chart.Legend, budget, cancellation), DecodeText(chart.Diagnostic, budget),
            RestoreChartLabels(chart.Warnings, budget, cancellation), RestoreChartLabels(chart.Annotations, budget, cancellation),
            chart.Dependencies.Select(Function(binding) New ChartTableDependency(DecodeText(binding.TableId, budget),
                binding.FirstRow, binding.FirstColumn, binding.LastRow, binding.LastColumn)))
    End Function

    Private Shared Function CaptureChartAxis(axis As ChartAxis, budget As Budget, cancellation As CancellationToken) As ChartWireAxis
        If axis Is Nothing Then Return Nothing
        Return New ChartWireAxis With {.Scale = axis.Scale.ToString(), .Order = axis.Order.ToString(), .Title = EncodeText(axis.Title, budget),
            .Units = EncodeText(axis.Units, budget), .Minimum = ChartBits(axis.Minimum), .Maximum = ChartBits(axis.Maximum),
            .MajorUnit = ChartBits(axis.MajorUnit), .Categories = CaptureChartLabels(axis.Categories, budget, cancellation)}
    End Function

    Private Shared Function RestoreChartAxis(axis As ChartWireAxis, budget As Budget, cancellation As CancellationToken) As ChartAxis
        If axis Is Nothing Then Return Nothing
        Return New ChartAxis(ChartToken(Of ChartScale)(axis.Scale, "axis.scale"), DecodeText(axis.Title, budget),
            DecodeText(axis.Units, budget), ChartReadBits(axis.Minimum), ChartReadBits(axis.Maximum), ChartReadBits(axis.MajorUnit),
            ChartToken(Of ChartAxisOrder)(axis.Order, "axis.order"), RestoreChartLabels(axis.Categories, budget, cancellation))
    End Function

    Private Shared Function CaptureChartSeries(series As ChartSeries, kind As ChartKind, budget As Budget,
                                               cancellation As CancellationToken) As ChartWireSeries
        Dim count = series.Points.Count
        Dim x As String() = If(kind = ChartKind.XY, New String(count - 1) {}, Array.Empty(Of String)())
        Dim y(count - 1) As String
        Dim categories As String() = If(kind = ChartKind.Categorical, New String(count - 1) {}, Array.Empty(Of String)())
        Dim labels = OptionalChartColumn(series.Points, Function(p) p.Label IsNot Nothing)
        Dim observations = OptionalChartColumn(series.Points, Function(p) p.ObservationKey IsNot Nothing)
        Dim lower = OptionalChartColumn(series.Points, Function(p) p.Lower.HasValue)
        Dim upper = OptionalChartColumn(series.Points, Function(p) p.Upper.HasValue)
        Dim rows As Integer() = If(series.Points.Any(Function(p) p.SourceRow.HasValue), New Integer(count - 1) {}, Array.Empty(Of Integer)())
        For i = 0 To count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim point = series.Points(i)
            If x.Length > 0 Then x(i) = ChartBits(point.X)
            y(i) = ChartBits(point.Y)
            If categories.Length > 0 Then categories(i) = EncodeText(point.CategoryKey, budget)
            If labels.Length > 0 Then labels(i) = EncodeOptionalChartText(point.Label, budget)
            If observations.Length > 0 Then observations(i) = EncodeOptionalChartText(point.ObservationKey, budget)
            If lower.Length > 0 Then lower(i) = ChartBits(point.Lower)
            If upper.Length > 0 Then upper(i) = ChartBits(point.Upper)
            If rows.Length > 0 Then rows(i) = point.SourceRow.GetValueOrDefault()
        Next
        Return New ChartWireSeries With {.Id = EncodeText(series.Id, budget), .Name = EncodeText(series.Name, budget),
            .Role = series.Role.ToString(), .Connection = series.Connection.ToString(), .Marker = series.Marker.ToString(),
            .GroupKey = EncodeOptionalChartText(series.GroupKey, budget), .GroupLabel = EncodeOptionalChartText(series.GroupLabel, budget),
            .Color = series.Color, .ColorKey = EncodeOptionalChartText(series.ColorKey, budget), .Dashed = series.Dashed, .Emphasis = series.Emphasis,
            .Count = count, .X = x, .Y = y, .Categories = categories, .Labels = labels, .Rows = rows, .Observations = observations,
            .Lower = lower, .Upper = upper}
    End Function

    Private Shared Function OptionalChartColumn(points As IReadOnlyList(Of ChartPoint), present As Func(Of ChartPoint, Boolean)) As String()
        Return If(points.Any(present), New String(points.Count - 1) {}, Array.Empty(Of String)())
    End Function

    Private Shared Function RestoreChartSeries(series As ChartWireSeries, kind As ChartKind, budget As Budget,
                                               cancellation As CancellationToken) As ChartSeries
        Dim count = series.Count
        ChartSnapshot.Require(series.X.Length = If(kind = ChartKind.XY, count, 0) AndAlso
            series.Categories.Length = If(kind = ChartKind.Categorical, count, 0) AndAlso
            {series.Rows.Length, series.Labels.Length, series.Observations.Length, series.Lower.Length, series.Upper.Length}.
                All(Function(length) length = 0 OrElse length = count), "chart.invalid-count", "series.columns")
        Dim points(count - 1) As ChartPoint
        For i = 0 To count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim row = If(series.Rows.Length = 0, 0, series.Rows(i))
            points(i) = New ChartPoint(ChartReadBits(ChartColumn(series.X, i)), ChartReadBits(series.Y(i)),
                If(series.Categories.Length = 0, Nothing, DecodeText(series.Categories(i), budget)),
                DecodeOptionalChartText(ChartColumn(series.Labels, i), budget), If(row = 0, Nothing, CType(row, Integer?)),
                ChartReadBits(ChartColumn(series.Lower, i)), ChartReadBits(ChartColumn(series.Upper, i)),
                DecodeOptionalChartText(ChartColumn(series.Observations, i), budget))
        Next
        Return New ChartSeries(DecodeText(series.Id, budget), DecodeText(series.Name, budget),
            ChartToken(Of ChartSeriesRole)(series.Role, "series.role"), ChartToken(Of ChartConnection)(series.Connection, "series.connection"),
            ChartToken(Of ChartMarker)(series.Marker, "series.marker"), points,
            DecodeOptionalChartText(series.GroupKey, budget), DecodeOptionalChartText(series.GroupLabel, budget),
            series.Color, series.Dashed, series.Emphasis, DecodeOptionalChartText(series.ColorKey, budget), cancellation)
    End Function

    Private Shared Function ChartColumn(values As String(), index As Integer) As String
        Return If(values.Length = 0, "", values(index))
    End Function

    Private Shared Function CaptureChartLabels(labels As IEnumerable(Of ChartLabel), budget As Budget,
                                               cancellation As CancellationToken) As ChartWireLabel()
        Return labels.Select(Function(label)
                                 cancellation.ThrowIfCancellationRequested()
                                 Return New ChartWireLabel With {.Key = EncodeText(label.Key, budget), .Text = EncodeText(label.Text, budget)}
                             End Function).ToArray()
    End Function

    Private Shared Iterator Function RestoreChartLabels(labels As IEnumerable(Of ChartWireLabel), budget As Budget,
                                                        cancellation As CancellationToken) As IEnumerable(Of ChartLabel)
        For Each label In labels
            cancellation.ThrowIfCancellationRequested()
            Yield New ChartLabel(DecodeText(label.Key, budget), DecodeText(label.Text, budget))
        Next
    End Function

    Private Shared Function ChartToken(Of T As Structure)(token As String, location As String) As T
        Dim value As T = Nothing
        ChartSnapshot.Require([Enum].TryParse(token, False, value) AndAlso [Enum].IsDefined(GetType(T), value) AndAlso
            String.Equals(token, value.ToString(), StringComparison.Ordinal), "chart.unsupported-semantics", location)
        Return value
    End Function

    Private Shared Function ChartBits(value As Double?) As String
        Return If(value.HasValue, DoubleBits(value.Value), "")
    End Function

    Private Shared Function ChartReadBits(value As String) As Double?
        Return If(value.Length = 0, Nothing, CType(ReadDouble(value), Double?))
    End Function

    Private Shared Function EncodeOptionalChartText(value As String, budget As Budget) As String
        Return If(value Is Nothing, "", "+" & EncodeText(value, budget))
    End Function

    Private Shared Function DecodeOptionalChartText(value As String, budget As Budget) As String
        If value.Length = 0 Then Return Nothing
        ChartSnapshot.Require(value(0) = "+"c, "chart.wire-invalid", "optional text marker")
        Return DecodeText(value.Substring(1), budget)
    End Function

    Private Shared Function ChartWireShape(owner As String, name As String) As String
        Select Case owner
            Case "chart-page"
                Select Case name
                    Case "schema", "textEncoding", "documentId" : Return "string"
                    Case "version", "index", "count" : Return "number"
                    Case "required" : Return "array:string"
                    Case "chart" : Return "object:chart-record?"
                End Select
            Case "chart-record"
                Select Case name
                    Case "id", "artifactId", "referenceKey", "title", "caption", "purpose", "description", "kind", "availability", "diagnostic" : Return "string"
                    Case "displayTitle", "showLegend" : Return "boolean"
                    Case "xAxis", "yAxis" : Return "object:chart-axis?"
                    Case "series" : Return "array:chart-series"
                    Case "legend", "warnings", "annotations" : Return "array:chart-label"
                    Case "dependencies" : Return "array:chart-dependency"
                End Select
            Case "chart-axis"
                Select Case name
                    Case "scale", "order", "title", "units", "minimum", "maximum", "majorUnit" : Return "string"
                    Case "categories" : Return "array:chart-category"
                End Select
            Case "chart-series"
                Select Case name
                    Case "id", "name", "role", "connection", "marker", "groupKey", "groupLabel", "colorKey" : Return "string"
                    Case "dashed", "emphasis" : Return "boolean"
                    Case "color" : Return "number?"
                    Case "count" : Return "number"
                    Case "x", "y", "categories", "labels", "observations", "lower", "upper" : Return "array:string"
                    Case "rows" : Return "array:number"
                End Select
            Case "chart-label", "chart-category"
                If name = "key" OrElse name = "text" Then Return "string"
            Case "chart-dependency"
                Select Case name
                    Case "tableId" : Return "string"
                    Case "firstRow", "firstColumn", "lastRow", "lastColumn" : Return "number"
                End Select
        End Select
        Return Nothing
    End Function

    Private Shared Function ChartWireArrayLimit(context As String) As Integer
        Select Case context
            Case "array:string", "array:number", "array:chart-category" : Return ChartDocument.MaximumPoints
            Case Else : Return ChartDocument.MaximumItems
        End Select
    End Function

    Private NotInheritable Class ChartFrameStream
        Inherits MemoryStream

        Private ReadOnly cancellation As CancellationToken

        Public Sub New(cancellation As CancellationToken)
            Me.cancellation = cancellation
        End Sub

        Public Overrides Sub Write(buffer As Byte(), offset As Integer, count As Integer)
            cancellation.ThrowIfCancellationRequested()
            ChartSnapshot.Require(count <= MaximumCharacters - Position, "chart.resource-limit", "chart frame")
            MyBase.Write(buffer, offset, count)
        End Sub

        Public Overrides Sub WriteByte(value As Byte)
            cancellation.ThrowIfCancellationRequested()
            ChartSnapshot.Require(Position < MaximumCharacters, "chart.resource-limit", "chart frame")
            MyBase.WriteByte(value)
        End Sub
    End Class

    <DataContract(Namespace:=ContractNamespace)>
    Private NotInheritable Class ChartWirePage
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="documentId", Order:=3, IsRequired:=True)> Public Property DocumentId As String
        <DataMember(Name:="index", Order:=4, IsRequired:=True)> Public Property Index As Integer
        <DataMember(Name:="count", Order:=5, IsRequired:=True)> Public Property Count As Integer
        <DataMember(Name:="required", Order:=6, IsRequired:=True)> Public Property Required As String()
        <DataMember(Name:="chart", Order:=7, IsRequired:=True)> Public Property Chart As ChartWireRecord
    End Class

    <DataContract(Namespace:=ContractNamespace)>
    Private NotInheritable Class ChartWireRecord
        <DataMember(Name:="id", Order:=0, IsRequired:=True)> Public Property Id As String
        <DataMember(Name:="artifactId", Order:=1, IsRequired:=True)> Public Property ArtifactId As String
        <DataMember(Name:="referenceKey", Order:=2, IsRequired:=True)> Public Property ReferenceKey As String
        <DataMember(Name:="title", Order:=3, IsRequired:=True)> Public Property Title As String
        <DataMember(Name:="caption", Order:=4, IsRequired:=True)> Public Property Caption As String
        <DataMember(Name:="purpose", Order:=5, IsRequired:=True)> Public Property Purpose As String
        <DataMember(Name:="description", Order:=6, IsRequired:=True)> Public Property Description As String
        <DataMember(Name:="kind", Order:=7, IsRequired:=True)> Public Property Kind As String
        <DataMember(Name:="availability", Order:=8, IsRequired:=True)> Public Property Availability As String
        <DataMember(Name:="diagnostic", Order:=9, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="displayTitle", Order:=10, IsRequired:=True)> Public Property DisplayTitle As Boolean
        <DataMember(Name:="showLegend", Order:=11, IsRequired:=True)> Public Property ShowLegend As Boolean
        <DataMember(Name:="xAxis", Order:=12, IsRequired:=True)> Public Property XAxis As ChartWireAxis
        <DataMember(Name:="yAxis", Order:=13, IsRequired:=True)> Public Property YAxis As ChartWireAxis
        <DataMember(Name:="series", Order:=14, IsRequired:=True)> Public Property Series As ChartWireSeries()
        <DataMember(Name:="legend", Order:=15, IsRequired:=True)> Public Property Legend As ChartWireLabel()
        <DataMember(Name:="warnings", Order:=16, IsRequired:=True)> Public Property Warnings As ChartWireLabel()
        <DataMember(Name:="annotations", Order:=17, IsRequired:=True)> Public Property Annotations As ChartWireLabel()
        <DataMember(Name:="dependencies", Order:=18, IsRequired:=True)> Public Property Dependencies As ChartWireDependency()
    End Class

    <DataContract(Namespace:=ContractNamespace)>
    Private NotInheritable Class ChartWireAxis
        <DataMember(Name:="scale", Order:=0, IsRequired:=True)> Public Property Scale As String
        <DataMember(Name:="order", Order:=1, IsRequired:=True)> Public Property Order As String
        <DataMember(Name:="title", Order:=2, IsRequired:=True)> Public Property Title As String
        <DataMember(Name:="units", Order:=3, IsRequired:=True)> Public Property Units As String
        <DataMember(Name:="minimum", Order:=4, IsRequired:=True)> Public Property Minimum As String
        <DataMember(Name:="maximum", Order:=5, IsRequired:=True)> Public Property Maximum As String
        <DataMember(Name:="majorUnit", Order:=6, IsRequired:=True)> Public Property MajorUnit As String
        <DataMember(Name:="categories", Order:=7, IsRequired:=True)> Public Property Categories As ChartWireLabel()
    End Class

    <DataContract(Namespace:=ContractNamespace)>
    Private NotInheritable Class ChartWireSeries
        <DataMember(Name:="id", Order:=0, IsRequired:=True)> Public Property Id As String
        <DataMember(Name:="name", Order:=1, IsRequired:=True)> Public Property Name As String
        <DataMember(Name:="role", Order:=2, IsRequired:=True)> Public Property Role As String
        <DataMember(Name:="connection", Order:=3, IsRequired:=True)> Public Property Connection As String
        <DataMember(Name:="marker", Order:=4, IsRequired:=True)> Public Property Marker As String
        <DataMember(Name:="groupKey", Order:=5, IsRequired:=True)> Public Property GroupKey As String
        <DataMember(Name:="groupLabel", Order:=6, IsRequired:=True)> Public Property GroupLabel As String
        <DataMember(Name:="color", Order:=7, IsRequired:=True)> Public Property Color As Integer?
        <DataMember(Name:="colorKey", Order:=8, IsRequired:=True)> Public Property ColorKey As String
        <DataMember(Name:="dashed", Order:=9, IsRequired:=True)> Public Property Dashed As Boolean
        <DataMember(Name:="emphasis", Order:=10, IsRequired:=True)> Public Property Emphasis As Boolean
        <DataMember(Name:="count", Order:=11, IsRequired:=True)> Public Property Count As Integer
        <DataMember(Name:="x", Order:=12, IsRequired:=True)> Public Property X As String()
        <DataMember(Name:="y", Order:=13, IsRequired:=True)> Public Property Y As String()
        <DataMember(Name:="categories", Order:=14, IsRequired:=True)> Public Property Categories As String()
        <DataMember(Name:="labels", Order:=15, IsRequired:=True)> Public Property Labels As String()
        <DataMember(Name:="rows", Order:=16, IsRequired:=True)> Public Property Rows As Integer()
        <DataMember(Name:="observations", Order:=17, IsRequired:=True)> Public Property Observations As String()
        <DataMember(Name:="lower", Order:=18, IsRequired:=True)> Public Property Lower As String()
        <DataMember(Name:="upper", Order:=19, IsRequired:=True)> Public Property Upper As String()
    End Class

    <DataContract(Namespace:=ContractNamespace)>
    Private NotInheritable Class ChartWireLabel
        <DataMember(Name:="key", Order:=0, IsRequired:=True)> Public Property Key As String
        <DataMember(Name:="text", Order:=1, IsRequired:=True)> Public Property Text As String
    End Class

    <DataContract(Namespace:=ContractNamespace)>
    Private NotInheritable Class ChartWireDependency
        <DataMember(Name:="tableId", Order:=0, IsRequired:=True)> Public Property TableId As String
        <DataMember(Name:="firstRow", Order:=1, IsRequired:=True)> Public Property FirstRow As Integer
        <DataMember(Name:="firstColumn", Order:=2, IsRequired:=True)> Public Property FirstColumn As Integer
        <DataMember(Name:="lastRow", Order:=3, IsRequired:=True)> Public Property LastRow As Integer
        <DataMember(Name:="lastColumn", Order:=4, IsRequired:=True)> Public Property LastColumn As Integer
    End Class
End Class
