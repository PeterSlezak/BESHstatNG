Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric

''' <summary>Complete versioned neutral data and geometry, captured before output planning.
''' Replay getters return captured typed data, or decode stored bits when read from transport.
''' Available describes geometry, never a host renderer or native certification.</summary>
Public NotInheritable Class OutputPlotData
    Friend Const PreparedXYKind As String = "prepared-xy"
    Friend Const PreparedCategoricalKind As String = "prepared-categorical"
    Friend Const GraphicsKind As String = "retained-graphics-v1"
    Friend Const GraphicsMaximumCharacters As Integer = 1500000

    ''' <summary>Pairs a bounded vector scene with an optional existing editable XY chart contract.</summary>
    Public Shared Function FromRetainedGraphics(scene As String, diagnostic As String, cancellation As Threading.CancellationToken,
                                                   Optional native As ChartDescription = Nothing) As OutputPlotData
        If scene Is Nothing OrElse scene.Length > GraphicsMaximumCharacters Then Throw New ArgumentException(NameOf(scene))
        If native Is Nothing OrElse scene.Length = 0 Then
            Return New OutputPlotData(GraphicsKind, scene, "", scene.Length > 0, diagnostic)
        End If
        Dim chart = FromPreparedXY(native, cancellation)
        If Not chart.Available Then Return New OutputPlotData(GraphicsKind, scene, "", True, "")
        Return New OutputPlotData(PreparedXYKind, chart.Payload, scene, True, "")
    End Function

    Friend Const PolarKind As String = "polar-drawing-v1"
    Friend Const PolarCapacity As String = "polar.drawing-limit"

    Friend Shared Function FromPolar(result As PolarPlotResult, firstRow As Integer,
                                     displayCulture As Globalization.CultureInfo) As OutputPlotData
        Dim payload = PolarPlotTransport.Write(result, firstRow, displayCulture)
        Return New OutputPlotData(PolarKind, payload, "", payload.Length > 0, If(payload.Length > 0, "", PolarCapacity))
    End Function

    Public ReadOnly Property Polar As PolarDrawing
        Get
            If Kind <> PolarKind OrElse Not Available OrElse Not TransportAvailable Then Return Nothing
            Return PolarPlotTransport.Read(Payload)
        End Get
    End Property

    Friend Const SankeyKind As String = "sankey-topology-v1"
    Friend Const SankeyCapacity As String = "sankey.drawing-limit"

    Friend Shared Function FromSankey(flow As SankeyPlotResult) As OutputPlotData
        Dim payload = SankeyPlotTransport.Write(flow)
        Return New OutputPlotData(SankeyKind, payload, "", payload.Length > 0, If(payload.Length > 0, "", SankeyCapacity))
    End Function

    Public ReadOnly Property Sankey As SankeyPlotResult
        Get
            If Kind <> SankeyKind OrElse Not Available OrElse Not TransportAvailable Then Return Nothing
            Return SankeyPlotTransport.Read(Payload)
        End Get
    End Property
    Private ReadOnly _box As BoxPlotSeriesData
    Private ReadOnly _comparison As MultipleComparisonPlotData
    Private ReadOnly _scatter As StatisticalPlotSpec
    Private ReadOnly _cochran As CochranVarianceSpec
    Friend Sub New(kind As String, payload As String, geometry As String, available As Boolean, diagnostic As String,
                   Optional sources As IEnumerable(Of UnivariateObservationSource) = Nothing)
        Me.Kind = kind : Me.Payload = payload : Me.GeometryPayload = geometry
        Me.Available = available : Me.Diagnostic = diagnostic
        Me.TransportAvailable = True : Me.TransportDiagnostic = ""
        Me.Sources = Array.AsReadOnly(If(sources, Array.Empty(Of UnivariateObservationSource)()).ToArray())
    End Sub
    Private Sub New(kind As String, payload As String, geometry As String, available As Boolean, diagnostic As String,
                    transportAvailable As Boolean, transportDiagnostic As String, box As BoxPlotSeriesData,
                    comparison As MultipleComparisonPlotData, scatter As StatisticalPlotSpec, cochran As CochranVarianceSpec,
                    Optional sources As IEnumerable(Of UnivariateObservationSource) = Nothing,
                    Optional agreementIdentity As IReadOnlyList(Of PreparedAgreementChartIdentity) = Nothing)
        Me.New(kind, payload, geometry, available, diagnostic, sources)
        Me.TransportAvailable = transportAvailable : Me.TransportDiagnostic = transportDiagnostic
        _box = box : _comparison = CopyComparison(comparison) : _scatter = scatter : _cochran = cochran
        Me.AgreementIdentity = agreementIdentity
    End Sub
    Public ReadOnly Property Version As Integer = 1
    Public ReadOnly Property Kind As String
    Public ReadOnly Property Payload As String
    Public ReadOnly Property GeometryPayload As String
    Public ReadOnly Property Available As Boolean
    Public ReadOnly Property Diagnostic As String
    ''' <summary>Nested plot payload serialization availability, independent of geometry/native availability.
    ''' Enclosing provenance/document budgets are checked by the grouped document projection.</summary>
    Public ReadOnly Property TransportAvailable As Boolean
    Public ReadOnly Property TransportDiagnostic As String
    Public ReadOnly Property Sources As IReadOnlyList(Of UnivariateObservationSource)
    Friend ReadOnly Property AgreementIdentity As IReadOnlyList(Of PreparedAgreementChartIdentity)
    Friend Function WithSources(sources As IEnumerable(Of UnivariateObservationSource)) As OutputPlotData
        Return New OutputPlotData(Kind, Payload, GeometryPayload, Available, Diagnostic, TransportAvailable, TransportDiagnostic,
                                  _box, _comparison, _scatter, _cochran, sources, AgreementIdentity)
    End Function
    Friend ReadOnly Property PreparedDistribution As ChartDescription
        Get
            If Kind <> DistributionChartProjection.PlotKind OrElse Not TransportAvailable Then Return Nothing
            Return PortableOutputCodec.ReadChartDocument({Payload}).Charts.Single()
        End Get
    End Property

    Friend Shared Function FromPreparedDistribution(chart As ChartDescription, Optional relatedData As String = "",
                                                    Optional cancellation As Threading.CancellationToken = Nothing) As OutputPlotData
        Dim document As New ChartDocument(chart.ArtifactId, {chart}, cancellation)
        Dim frame = PortableOutputCodec.WriteChartDocument(document, cancellation).Single()
        Return New OutputPlotData(DistributionChartProjection.PlotKind, frame, relatedData, True, "")
    End Function

    Friend Shared Function FromPreparedXY(chart As ChartDescription,
                                          Optional cancellation As Threading.CancellationToken = Nothing) As OutputPlotData
        Return FromPreparedChart(chart, PreparedXYKind, cancellation)
    End Function

    Friend Shared Function FromPreparedCategorical(chart As ChartDescription,
                                                   cancellation As Threading.CancellationToken) As OutputPlotData
        Return FromPreparedChart(chart, PreparedCategoricalKind, cancellation)
    End Function

    Private Shared Function FromPreparedChart(chart As ChartDescription, kind As String,
                                              cancellation As Threading.CancellationToken) As OutputPlotData
        ' Leave room for the UTF-16 base64 wrapping and worksheet page envelope.
        Const maximumNestedFrameCharacters As Integer = 2800000
        Dim frame As String
        Try
            frame = PortableOutputCodec.WriteChartDocument(New ChartDocument(chart.ArtifactId, {chart}, cancellation), cancellation).Single()
        Catch ex As ChartContractException When ex.Code = "chart.resource-limit"
            frame = ""
        End Try
        If frame.Length = 0 OrElse frame.Length > maximumNestedFrameCharacters Then
            chart = New ChartDescription(chart.Id, chart.ArtifactId, chart.ReferenceKey, chart.Title, chart.Caption,
                chart.Purpose, chart.Description, chart.Kind, ChartAvailability.TransportUnavailable, Nothing, Nothing, Nothing,
                diagnostic:=If(kind = PreparedXYKind, "The complete curve exceeds the chart transport capacity.",
                    "The complete contribution plot exceeds the chart transport capacity."))
            frame = PortableOutputCodec.WriteChartDocument(New ChartDocument(chart.ArtifactId, {chart}, cancellation), cancellation).Single()
        End If
        Return New OutputPlotData(kind, frame, "", chart.Availability = ChartAvailability.Available, chart.Diagnostic)
    End Function

    Friend ReadOnly Property PreparedCategorical As ChartDescription
        Get
            If Kind <> PreparedCategoricalKind OrElse Not TransportAvailable Then Return Nothing
            Return PortableOutputCodec.ReadChartDocument({Payload}).Charts.Single()
        End Get
    End Property

    Public ReadOnly Property PreparedXY As ChartDescription
        Get
            If Kind <> PreparedXYKind OrElse Not TransportAvailable Then Return Nothing
            Return PortableOutputCodec.ReadChartDocument({Payload}).Charts.Single()
        End Get
    End Property

    Public ReadOnly Property BoxPlot As BoxPlotSeriesData
        Get
            If Kind <> "box" Then Return Nothing
            Return If(_box, PortableOutputCodec.ReadBox(Payload))
        End Get
    End Property
    Public ReadOnly Property ComparisonData As MultipleComparisonPlotData
        Get
            If Kind <> "comparison" Then Return Nothing
            Return If(_comparison IsNot Nothing, CopyComparison(_comparison), PortableOutputCodec.ReadMcp(Payload))
        End Get
    End Property
    Public ReadOnly Property ScatterGeometry As StatisticalPlotSpec
        Get
            If Kind = "categorical-scatter" OrElse Kind = "agreement-scatter" OrElse Kind = "theil-sen-scatter" OrElse
               Kind = RegressionDiagnosticOutput.PlotKind Then Return If(_scatter, PortableOutputCodec.ReadPlot(Payload))
            If Kind <> "comparison" Then Return Nothing
            Return If(_scatter, PortableOutputCodec.ReadPlot(GeometryPayload))
        End Get
    End Property
    Public Shared Function FromCategoricalPlot(spec As StatisticalPlotSpec) As OutputPlotData
        If spec Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
        Return New OutputPlotData("categorical-scatter", PortableOutputCodec.WritePlot(spec), "",
                                  spec.Available, spec.Diagnostic, True, "", Nothing, Nothing, spec, Nothing)
    End Function
    Public Shared Function FromAgreementPlot(spec As StatisticalPlotSpec) As OutputPlotData
        Return FromAgreementPlot(spec, Nothing)
    End Function
    Friend Shared Function FromAgreementPlot(spec As StatisticalPlotSpec,
                                             identity As IReadOnlyList(Of PreparedAgreementChartIdentity)) As OutputPlotData
        If spec Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
        Return New OutputPlotData("agreement-scatter", PortableOutputCodec.WritePlot(spec), "",
                                  spec.Available, spec.Diagnostic, True, "", Nothing, Nothing, spec, Nothing,
                                  agreementIdentity:=identity)
    End Function
    Friend Shared Function FromTheilSenPlot(spec As StatisticalPlotSpec) As OutputPlotData
        Return New OutputPlotData("theil-sen-scatter", PortableOutputCodec.WritePlot(spec), "",
                                  spec.Available, spec.Diagnostic, True, "", Nothing, Nothing, spec, Nothing)
    End Function
    Friend Shared Function FromRegressionPlot(spec As StatisticalPlotSpec, sources As IEnumerable(Of UnivariateObservationSource)) As OutputPlotData
        Return New OutputPlotData(RegressionDiagnosticOutput.PlotKind, PortableOutputCodec.WritePlot(spec), "",
                                  spec.Available, spec.Diagnostic, True, "", Nothing, Nothing, spec, Nothing, sources)
    End Function
    Public ReadOnly Property CochranPlot As CochranVarianceSpec
        Get
            If Kind <> "cochran" Then Return Nothing
            Return If(_cochran, PortableOutputCodec.ReadCochranPlot(Payload))
        End Get
    End Property
    Public ReadOnly Property FriedmanPlot As FriedmanPlotSpec
        Get
            If Kind <> "friedman" OrElse Not TransportAvailable Then Return Nothing
            Return PortableOutputCodec.ReadFriedmanPlot(Payload)
        End Get
    End Property
    Public Shared Function FromFriedman(spec As FriedmanPlotSpec) As OutputPlotData
        If spec Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
        Return New OutputPlotData("friedman", PortableOutputCodec.WriteFriedmanPlot(spec), "",
                                  spec.NativeAvailable, spec.NativeDiagnostic)
    End Function
    Public ReadOnly Property GrubbsPlot As GrubbsPlotSpec
        Get
            If Kind <> "grubbs" OrElse Not TransportAvailable Then Return Nothing
            Return PortableOutputCodec.ReadGrubbs(Payload)
        End Get
    End Property
    Public ReadOnly Property SymmetryPlot As SymmetryPlotSpec
        Get
            If Kind <> "symmetry" OrElse Not TransportAvailable Then Return Nothing
            Return PortableOutputCodec.ReadSymmetryPlot(Payload)
        End Get
    End Property
    Public ReadOnly Property KaplanMeier As KaplanMeierPlotArtifactData
        Get
            If Kind <> "kaplan-meier" OrElse Not TransportAvailable Then Return Nothing
            Return PortableOutputCodec.ReadKaplanMeierArtifact(Payload, GeometryPayload)
        End Get
    End Property
    Friend Shared Function FromKaplanMeier(plot As KaplanMeierCurvePayload, stratified As Boolean) As OutputPlotData
        Dim payload = PortableOutputCodec.WriteKaplanMeier(plot.ToCoreData())
        Dim presentation = PortableOutputCodec.WriteKaplanMeierPresentation(plot.Options, stratified)
        Return New OutputPlotData("kaplan-meier", payload, presentation, True, "")
    End Function
    Public ReadOnly Property PairedDifferences As PairedDifferencePlotData
        Get
            If Kind <> "paired-differences" OrElse Not TransportAvailable Then Return Nothing
            Return PortableOutputCodec.ReadPairedDifferences(Payload)
        End Get
    End Property
    Public Shared Function FromPairedDifferences(data As PairedDifferencePlotData) As OutputPlotData
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim payload = "", reason = ""
        Try
            payload = PortableOutputCodec.WritePairedDifferences(data)
        Catch ex As ArgumentException When GroupedPlotTransportPolicy.IsLimitFailure(ex) OrElse
            GroupedPlotTransportPolicy.IsOversizedTextFailure(ex, {data.Label, data.Diagnostic})
            reason = GroupedPlotTransportPolicy.UnavailableMessage
        End Try
        Return New OutputPlotData("paired-differences", payload, "", data.Available, data.Diagnostic, reason = "", reason,
                                  Nothing, Nothing, Nothing, Nothing)
    End Function
    Public Shared Function FromSymmetry(spec As SymmetryPlotSpec) As OutputPlotData
        If spec Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
        Dim payload = "", reason = ""
        Try
            payload = PortableOutputCodec.WriteSymmetryPlot(spec)
        Catch ex As ArgumentException When GroupedPlotTransportPolicy.IsLimitFailure(ex) OrElse
            GroupedPlotTransportPolicy.IsOversizedTextFailure(ex, {spec.GroupLabel, spec.Plot.Title, spec.Diagnostic})
            reason = GroupedPlotTransportPolicy.UnavailableMessage
        End Try
        Return New OutputPlotData("symmetry", payload, "", spec.Available, spec.Diagnostic, reason = "", reason,
                                  Nothing, Nothing, Nothing, Nothing)
    End Function
    Friend Shared Function FromGrubbs(spec As GrubbsPlotSpec) As OutputPlotData
        Dim payload = "", reason = ""
        Try
            payload = PortableOutputCodec.WriteGrubbs(spec)
        Catch ex As ArgumentException When GroupedPlotTransportPolicy.IsLimitFailure(ex) OrElse
            GroupedPlotTransportPolicy.IsOversizedTextFailure(ex, {spec.Plot.Title, spec.Diagnostic})
            reason = GroupedPlotTransportPolicy.UnavailableMessage
        End Try
        Return New OutputPlotData("grubbs", payload, "", spec.Available, spec.Diagnostic, reason = "", reason,
                                  Nothing, Nothing, Nothing, Nothing)
    End Function
    Friend Shared Function FromKolmogorovSmirnov(spec As KolmogorovSmirnovPlotSpec,
                                                sources As IEnumerable(Of UnivariateObservationSource)) As OutputPlotData
        Dim payload = "", reason = ""
        Try
            payload = PortableOutputCodec.WriteKolmogorovSmirnovPlot(spec)
        Catch ex As ArgumentException When GroupedPlotTransportPolicy.IsLimitFailure(ex) OrElse
            GroupedPlotTransportPolicy.IsOversizedTextFailure(ex, {spec.GroupLabel, spec.Title, spec.Diagnostic})
            reason = GroupedPlotTransportPolicy.UnavailableMessage
        End Try
        Return New OutputPlotData("ks", payload, "", spec.Available, spec.Diagnostic, reason.Length = 0, reason,
                                  Nothing, Nothing, Nothing, Nothing, sources)
    End Function

    Public Shared Function FromBox(data As BoxPlotSeriesData) As OutputPlotData
        Dim axis = data.Axis
        Dim finite As Func(Of Double, Boolean) = Function(v) Not Double.IsNaN(v) AndAlso Not Double.IsInfinity(v)
        Dim available = {axis.Min, axis.Max, axis.Scale}.All(finite) AndAlso axis.Min < axis.Max AndAlso axis.Scale > 0 AndAlso
            data.Groups.All(Function(g) {g.Aggregate.LQuartile, g.Aggregate.Median, g.Aggregate.UQuartile, g.Aggregate.Mean, g.LowerWhiskerLength, g.UpperWhiskerLength}.All(finite))
        Dim payload = "", transportDiagnostic = ""
        Try
            payload = PortableOutputCodec.WriteBox(data)
        Catch ex As ArgumentException When GroupedPlotTransportPolicy.IsLimitFailure(ex) OrElse GroupedPlotTransportPolicy.IsOversizedTextFailure(ex, data.Labels)
            transportDiagnostic = GroupedPlotTransportPolicy.UnavailableMessage
        End Try
        Return New OutputPlotData("box", payload, "", available,
            If(available, "", "Box plot geometry is not representable; complete stored statistics and observations remain available."),
            transportDiagnostic = "", transportDiagnostic, data, Nothing, Nothing, Nothing)
    End Function
    Public Shared Function FromCochran(data As CochranVarianceSpec) As OutputPlotData
        Dim payload = "", transportDiagnostic = ""
        Try
            payload = PortableOutputCodec.WriteCochranPlot(data)
        Catch ex As ArgumentException When GroupedPlotTransportPolicy.IsLimitFailure(ex) OrElse
            GroupedPlotTransportPolicy.IsOversizedTextFailure(ex, data.Labels.Concat(If(data.Source Is Nothing,
                Array.Empty(Of String)(), data.Source.Groups.Select(Function(g) g.Label).Concat(data.Source.Groups.Select(Function(g) g.Id)).Concat({data.Source.SourceIdentity, data.Source.Diagnostic}))))
            transportDiagnostic = GroupedPlotTransportPolicy.UnavailableMessage
        End Try
        Return New OutputPlotData("cochran", payload, "", data.Available, data.Diagnostic,
            transportDiagnostic = "", transportDiagnostic, Nothing, Nothing, Nothing, data)
    End Function
    Public Shared Function FromComparison(data As MultipleComparisonPlotData,
                                          Optional markerRoles As IEnumerable(Of String) = Nothing,
                                          Optional unavailableReason As String = "") As OutputPlotData
        Dim payload = "", transportDiagnostic = ""
        Try
            payload = PortableOutputCodec.WriteMcp(data)
        Catch ex As ArgumentException When GroupedPlotTransportPolicy.IsLimitFailure(ex) OrElse
            GroupedPlotTransportPolicy.IsOversizedTextFailure(ex, data.Labels.Where(Function(s) s IsNot Nothing).Concat(If(data.ProcedureName Is Nothing, Array.Empty(Of String)(), {data.ProcedureName})))
            transportDiagnostic = GroupedPlotTransportPolicy.UnavailableMessage
        End Try
        Dim spec As StatisticalPlotSpec
        Try
            If data.Estimates.Length > (PortableOutputCodec.MaximumArtifacts - 1) \ 2 Then
                spec = StatisticalPlotSpec.Unavailable(data.ProcedureName, ComparisonChartPolicy.NativeTitle(data),
                    "Complete comparison data retained; the existing scatter transport series budget cannot represent this family's geometry.")
                Return CaptureComparison(data, payload, spec, spec.Diagnostic, transportDiagnostic)
            End If
            Dim values = data.Estimates.Concat(data.LowerLimits).Concat(data.UpperLimits).
                Where(Function(value) Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)).ToArray()
            If values.Length = 0 Then Throw New ArgumentException("No finite comparison estimates or endpoints.")
            Dim axis = ChartAxisScalingCore.Compute(Math.Min(0.0R, values.Min()), Math.Max(0.0R, values.Max()))
            Dim ys = ComparisonCoordinatesCore.OrdinalY(data.Estimates.Length)
            Dim labels = data.Labels, roles = If(markerRoles, Enumerable.Repeat("estimate", ys.Length)).ToArray()
            If roles.Length <> ys.Length Then Throw New ArgumentException("Comparison marker roles must match the admitted pair order.")
            Dim series As New List(Of StatisticalPlotSeries)
            series.Add(New StatisticalPlotSeries("Null/reference = 0", {0.0, 0.0}, {0.5, ys.Length + 0.5}, False, True, dashed:=True))
            For i = 0 To ys.Length - 1
                Dim lower = data.LowerLimits(i), upper = data.UpperLimits(i)
                Dim ends = {lower, upper}.Where(Function(value) Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)).ToArray()
                If ends.Length = 2 AndAlso lower > upper Then Throw New ArgumentException("Comparison interval bounds are reversed.")
                If ends.Length > 0 Then
                    series.Add(New StatisticalPlotSeries("Stored interval: " & labels(i), ends, Enumerable.Repeat(ys(i), ends.Length), False, True))
                End If
                Dim estimate = data.Estimates(i)
                If Not Double.IsNaN(estimate) AndAlso Not Double.IsInfinity(estimate) Then
                    series.Add(New StatisticalPlotSeries(roles(i), {estimate}, {ys(i)}, True, False, {labels(i)}))
                End If
            Next
            spec = New StatisticalPlotSpec(data.ProcedureName, ComparisonChartPolicy.NativeTitle(data), ComparisonChartPolicy.AxisTitle(data),
                "Ordered comparisons", axis.Min, axis.Max, axis.Scale, 0.2, ComparisonChartPolicy.ValueAxisMaximum(ys.Length), 1,
                False, series)
            If unavailableReason <> "" Then
                'Keep complete neutral data. Host-specific chart guards are not a data-loss policy.
                Return CaptureComparison(data, payload, spec, unavailableReason, transportDiagnostic)
            End If
        Catch ex As ArgumentException
            spec = StatisticalPlotSpec.Unavailable(data.ProcedureName, ComparisonChartPolicy.NativeTitle(data), ex.Message)
        Catch ex As ArithmeticException
            spec = StatisticalPlotSpec.Unavailable(data.ProcedureName, ComparisonChartPolicy.NativeTitle(data), "Comparison geometry arithmetic is not representable; complete comparison data retained.")
        End Try
        Return CaptureComparison(data, payload, spec, spec.Diagnostic, transportDiagnostic)
    End Function
    Private Shared Function CaptureComparison(data As MultipleComparisonPlotData, payload As String, spec As StatisticalPlotSpec,
                                              diagnostic As String, transportDiagnostic As String) As OutputPlotData
        Dim geometry = ""
        Try
            geometry = PortableOutputCodec.WritePlot(spec)
        Catch ex As ArgumentException When GroupedPlotTransportPolicy.IsLimitFailure(ex) OrElse
            GroupedPlotTransportPolicy.IsOversizedTextFailure(ex, {spec.Key, spec.Title, spec.XAxisTitle, spec.YAxisTitle, spec.Diagnostic}.Concat(spec.Series.Select(Function(s) s.Name)).Concat(spec.Series.SelectMany(Function(s) s.Labels)))
            transportDiagnostic = GroupedPlotTransportPolicy.UnavailableMessage
        End Try
        Return New OutputPlotData("comparison", payload, geometry, spec.Available, diagnostic,
            transportDiagnostic = "", transportDiagnostic, Nothing, data, spec, Nothing)
    End Function
    Private Shared Function CopyComparison(data As MultipleComparisonPlotData) As MultipleComparisonPlotData
        If data Is Nothing Then Return Nothing
        Return New MultipleComparisonPlotData With {.ProcedureName = data.ProcedureName, .Alpha = data.Alpha,
            .Labels = DirectCast(data.Labels.Clone(), String()), .Estimates = DirectCast(data.Estimates.Clone(), Double()),
            .LowerLimits = DirectCast(data.LowerLimits.Clone(), Double()), .UpperLimits = DirectCast(data.UpperLimits.Clone(), Double())}
    End Function
End Class
