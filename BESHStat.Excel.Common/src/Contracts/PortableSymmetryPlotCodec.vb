Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization

Partial Public NotInheritable Class PortableOutputCodec
    Private Const SymmetrySchema As String = "beshstat.plot.symmetry"

    ''' <summary>Transports an already prepared set of paired distances and its original admitted identities.</summary>
    Public Shared Function WriteSymmetryPlot(spec As SymmetryPlotSpec) As String
        If spec Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
        Dim budget As New Budget()
        ValidateSymmetryGeometry(spec, budget)
        Dim wire As New WireSymmetryPlot With {
            .Group = spec.GroupIndex, .Label = EncodeText(spec.GroupLabel, budget), .Method = SymmetryMethodName(spec.Method),
            .Observations = EncodeDoubles(spec.Observations.ToArray()), .Ordinals = spec.SortedOrdinals.ToArray(),
            .Median = If(spec.Median.HasValue, DoubleBits(spec.Median.Value), Nothing),
            .Sources = CapturePlotSources(spec.Sources, budget), .Scatter = EncodeText(WritePlot(spec.Plot), budget)}
        If spec.Inference IsNot Nothing Then
            wire.Inference = New WireSymmetryInference With {
                .Statistic = If(spec.Inference.Statistic.HasValue, DoubleBits(spec.Inference.Statistic.Value), Nothing),
                .Probability = If(spec.Inference.Probability.HasValue, DoubleBits(spec.Inference.Probability.Value), Nothing)}
        End If
        Return Serialize(New WireSymmetryEnvelope With {.Schema = SymmetrySchema, .Version = 1, .TextEncoding = TextEncoding, .Plot = wire})
    End Function

    Public Shared Function ReadSymmetryPlot(json As String) As SymmetryPlotSpec
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim wire = Deserialize(Of WireSymmetryEnvelope)(json, "symmetry-envelope", AddressOf SymmetryMemberShape)
            ValidateEnvelope(wire.Schema, wire.Version, wire.TextEncoding, SymmetrySchema)
            Dim plot = wire.Plot
            If plot Is Nothing OrElse plot.Group < 0 OrElse plot.Group = Integer.MaxValue OrElse plot.Observations Is Nothing OrElse
                plot.Observations.Length > MaximumValues OrElse plot.Ordinals Is Nothing OrElse
                plot.Ordinals.Length > plot.Observations.Length Then Throw Invalid("Invalid symmetry geometry or admitted sample.")
            Dim budget As New Budget()
            Dim inference As SymmetryInference = Nothing
            If plot.Inference IsNot Nothing Then
                inference = New SymmetryInference(If(plot.Inference.Statistic Is Nothing, Nothing, CType(ReadDouble(plot.Inference.Statistic), Double?)),
                    If(plot.Inference.Probability Is Nothing, Nothing, CType(ReadDouble(plot.Inference.Probability), Double?)))
            End If
            Dim restored As New SymmetryPlotSpec(plot.Group, DecodeText(plot.Label, budget), ReadSymmetryMethod(plot.Method),
                DecodeDoubles(plot.Observations), plot.Ordinals, If(plot.Median Is Nothing, Nothing, CType(ReadDouble(plot.Median), Double?)),
                RestorePlotSources(plot.Sources, budget), ReadPlot(DecodeText(plot.Scatter, budget)), inference)
            ValidateSymmetryGeometry(restored, budget)
            Return restored
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable symmetry plot.", ex)
        End Try
    End Function

    Private Shared Sub ValidateSymmetryGeometry(spec As SymmetryPlotSpec, budget As Budget)
        Dim plot = spec.Plot, sample = spec.Observations, sorted = spec.SortedOrdinals
        budget.AddValues(CLng(sample.Count) + If(plot.Available, sample.Count \ 2 + 2, 0))
        budget.AddMetadata(sorted.Count)
        SymmetryPlotSpec.ValidateSources(spec.GroupIndex, sample.Count, spec.Sources)
        If plot.Key <> "symmetry:" & spec.GroupId OrElse plot.Title <> "Symmetry plot - " & spec.GroupLabel OrElse
            plot.XAxisTitle <> SymmetryPlotSpec.UpperAxis OrElse plot.YAxisTitle <> SymmetryPlotSpec.LowerAxis OrElse
            plot.Logarithmic Then Throw Invalid("Invalid symmetry plot identity or axes.")
        Dim preliminary As String = ""
        If sample.Count < 2 Then
            preliminary = SymmetryPlotSpec.InsufficientGeometry
        ElseIf sample.Any(Function(value) Not SymmetryPlotSpec.Finite(value)) Then
            preliminary = SymmetryPlotSpec.NonfiniteGeometry
        ElseIf sample.Count \ 2 + 2 > SymmetryPlotSpec.MaximumPoints Then
            preliminary = SymmetryPlotSpec.TooManyPoints
        End If
        If preliminary <> "" Then
            If plot.Available OrElse plot.Diagnostic <> preliminary OrElse sorted.Count <> 0 OrElse spec.Median.HasValue Then
                Throw Invalid("Invalid unavailable symmetry sample or geometry.")
            End If
            Return
        End If
        If sorted.Count <> sample.Count Then Throw Invalid("Symmetry sort does not identify every admitted observation.")
        Dim seen As New HashSet(Of Integer)
        Dim prior As Integer = -1
        For Each index In sorted
            If index < 0 OrElse index >= sample.Count OrElse Not seen.Add(index) OrElse
                (prior >= 0 AndAlso (sample(index) < sample(prior) OrElse (sample(index) = sample(prior) AndAlso index < prior))) Then
                Throw Invalid("Invalid or reordered symmetry observation identity.")
            End If
            prior = index
        Next
        Dim pairs = sample.Count \ 2
        Dim midpoint = If(sample.Count Mod 2 = 0, (sample(sorted(pairs - 1)) + sample(sorted(pairs))) / 2.0R, sample(sorted(pairs)))
        If SymmetryPlotSpec.Finite(midpoint) Then
            If Not spec.Median.HasValue OrElse midpoint <> spec.Median.Value Then Throw Invalid("Symmetry median disagrees with sorted observations.")
        ElseIf spec.Median.HasValue Then
            Throw Invalid("Unrepresentable symmetry median must be unavailable.")
        End If
        If Not plot.Available Then
            If plot.Diagnostic <> SymmetryPlotSpec.UnrepresentableGeometry Then Throw Invalid("Invalid unavailable symmetry geometry.")
            Return
        End If
        If Not spec.Median.HasValue OrElse plot.Diagnostic <> "" OrElse plot.Series.Count <> 2 OrElse
            DoubleBits(plot.XMinimum) <> "0000000000000000" OrElse DoubleBits(plot.YMinimum) <> "0000000000000000" OrElse
            DoubleBits(plot.XMaximum) <> DoubleBits(plot.YMaximum) OrElse DoubleBits(plot.XMajorUnit) <> DoubleBits(plot.YMajorUnit) Then
            Throw Invalid("Invalid stored symmetry axis bounds or series.")
        End If
        midpoint = spec.Median.Value
        Dim observed = plot.Series(0), diagonal = plot.Series(1)
        Dim x = observed.XValues, y = observed.YValues, referenceX = diagonal.XValues, referenceY = diagonal.YValues
        If Not HasSymmetrySeriesRole(observed, SymmetryPlotSpec.ObservedSeries, True) OrElse
            Not HasSymmetrySeriesRole(diagonal, SymmetryPlotSpec.IdentitySeries, False) OrElse x.Length <> pairs OrElse referenceX.Length <> 2 Then
            Throw Invalid("Invalid symmetry series roles or pair count.")
        End If
        For i = 0 To pairs - 1
            Dim expectedX = StoredMedianDistance(sample(sorted(sample.Count - 1 - i)), midpoint)
            Dim expectedY = StoredMedianDistance(sample(sorted(i)), midpoint)
            If DoubleBits(x(i)) <> DoubleBits(expectedX) OrElse DoubleBits(y(i)) <> DoubleBits(expectedY) Then
                Throw Invalid("Symmetry distances disagree with the original upper/lower observations.")
            End If
        Next
        'Check the representation of the historical line without recalculating scale or a statistical test.
        Dim first = If(y(0) >= x(0), y(0), x(0))
        Dim last = If(y(0) >= x(0), y(pairs - 1), StoredMedianDistance(sample(sorted(sample.Count - 1 - pairs)), midpoint))
        If DoubleBits(referenceX(0)) <> DoubleBits(first) OrElse DoubleBits(referenceX(1)) <> DoubleBits(last) OrElse
            Not referenceX.Select(AddressOf DoubleBits).SequenceEqual(referenceY.Select(AddressOf DoubleBits)) Then
            Throw Invalid("Symmetry reference is not the stored identity line.")
        End If
    End Sub

    Private Shared Function HasSymmetrySeriesRole(series As StatisticalPlotSeries, name As String, markers As Boolean) As Boolean
        Return series.Name = name AndAlso series.Markers = markers AndAlso series.Connect <> markers AndAlso
            Not series.Emphasis AndAlso Not series.Dashed AndAlso series.Color = 0 AndAlso series.Labels.Length = 0
    End Function

    Private Shared Function StoredMedianDistance(value As Double, median As Double) As Double
        Return If(value <= median, median - value, value - median)
    End Function

    Private Shared Function SymmetryMethodName(method As AssumptionSymmetryMethod) As String
        Select Case method
            Case AssumptionSymmetryMethod.MiaoGelGastwirth : Return "miao-gel-gastwirth"
            Case AssumptionSymmetryMethod.CabilioMasaro : Return "cabilio-masaro"
            Case Else : Throw Invalid("Unknown symmetry test method.")
        End Select
    End Function

    Private Shared Function ReadSymmetryMethod(method As String) As AssumptionSymmetryMethod
        Select Case method
            Case "miao-gel-gastwirth" : Return AssumptionSymmetryMethod.MiaoGelGastwirth
            Case "cabilio-masaro" : Return AssumptionSymmetryMethod.CabilioMasaro
            Case Else : Throw Invalid("Unknown symmetry test method.")
        End Select
    End Function

    Friend Shared Sub ValidateSymmetryOutput(document As OutputDocument)
        Dim plots = document.Artifacts.OfType(Of OutputPlotArtifact)().Where(
            Function(artifact) artifact.Id.StartsWith("plot-symmetry-", StringComparison.Ordinal) OrElse
                artifact.ReferenceKey = "symmetry" OrElse (artifact.Data IsNot Nothing AndAlso artifact.Data.Kind = "symmetry")).ToArray()
        Dim table = document.Artifacts.OfType(Of OutputTableArtifact)().SingleOrDefault(Function(artifact) artifact.Id = "table-0")
        If table Is Nothing OrElse table.RowCount < 2 OrElse table.ColumnCount < 2 Then
            If plots.Length > 0 Then Throw Invalid("Missing primary symmetry result table.")
            Return
        End If
        Dim model = table.Model
        Dim cells = model.Values, groupCount = model.ColumnCount - 1
        Dim caption = TryCast(cells(0, 1), String)
        Dim namedMethod = caption = "Miao-Gel-Gastwirth" OrElse caption = "Cabilio-Masaro"
        If plots.Length = 0 AndAlso Not namedMethod AndAlso Not Object.Equals(cells(1, 0), "Asymetry test") Then Return
        If model.RowCount <> 4 OrElse model.TitleRows <> 0 OrElse model.FooterRows <> 0 OrElse
            model.HeaderTopRows <> 2 OrElse model.HeaderLeftColumns <> 1 OrElse Not model.IsResultTable OrElse
            Not namedMethod OrElse Not Object.Equals(cells(1, 0), "Asymetry test") OrElse
            Not Object.Equals(cells(2, 0), "Test Statistic") OrElse Not Object.Equals(cells(3, 0), "Two-sided P-value") OrElse
            model.PvalueColumns.Count <> 0 OrElse model.PvalueCells.Count <> groupCount Then Throw Invalid("Invalid symmetry result table or p-value roles.")
        If plots.Length > 0 AndAlso plots.Length <> groupCount Then Throw Invalid("The symmetry report must retain one plot reference for each admitted group.")
        Dim warnings = document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Where(
            Function(item) item.Severity = OutputDiagnosticSeverity.Warning).ToLookup(Function(item) item.FieldPath)
        Dim results(groupCount - 1) As SymmetryInference
        For g = 0 To groupCount - 1
            Dim groupColumn = g + 1
            Dim pvalue = model.PvalueCells(g)
            If pvalue.BodyRow <> 2 OrElse pvalue.BodyColumn <> groupColumn OrElse Not TypeOf cells(1, groupColumn) Is String Then
                Throw Invalid("Invalid symmetry group heading or p-value role.")
            End If
            Dim inference = SymmetryInference.FromReportCells(cells(2, groupColumn), cells(3, groupColumn))
            Dim status = warnings("groups[" & g.ToString(Invariant) & "]")
            If (Not inference.Statistic.HasValue) <> status.Any(Function(item) item.Code = "ASSUMPTION_INFERENCE_UNAVAILABLE") Then
                Throw Invalid("Symmetry unavailable cells and their diagnostic disagree.")
            End If
            If status.Any(Function(item) item.Code = "ASSUMPTION_SYMMETRY_ZERO_DISPERSION") AndAlso
                (Not inference.Statistic.HasValue OrElse DoubleBits(inference.Statistic.Value) <> "0000000000000000" OrElse
                 inference.Probability.Value <> 1.0R) Then
                Throw Invalid("The symmetry zero-dispersion convention requires statistic zero and probability one.")
            End If
            results(g) = inference
        Next
        For Each artifact In plots
            Const plotPrefix As String = "plot-symmetry-group-"
            Dim ordinal As Integer
            If Not artifact.Id.StartsWith(plotPrefix, StringComparison.Ordinal) OrElse
                Not Integer.TryParse(artifact.Id.Substring(plotPrefix.Length), Globalization.NumberStyles.None, Invariant, ordinal) OrElse
                ordinal < 1 OrElse ordinal > groupCount OrElse artifact.Id <> plotPrefix & ordinal.ToString(Invariant) OrElse
                artifact.ReferenceKey <> "symmetry" OrElse Not Object.Equals(cells(1, ordinal), artifact.Caption) Then
                Throw Invalid("Invalid symmetry plot reference group identity.")
            End If
            If artifact.Data Is Nothing OrElse Not artifact.Data.TransportAvailable Then Continue For
            Dim spec = artifact.Data.SymmetryPlot
            If spec Is Nothing Then Throw Invalid("Invalid stored symmetry plot kind.")
            Dim methodCaption = If(spec.Method = AssumptionSymmetryMethod.MiaoGelGastwirth, "Miao-Gel-Gastwirth", "Cabilio-Masaro")
            If spec.GroupIndex <> ordinal - 1 OrElse
                artifact.Caption <> spec.GroupLabel OrElse caption <> methodCaption OrElse
                Not Object.Equals(cells(1, spec.GroupIndex + 1), spec.GroupLabel) Then
                Throw Invalid("Symmetry plot method or group disagrees with the primary result table.")
            End If
            Dim stored = spec.Inference
            If stored Is Nothing Then Throw Invalid("Missing stored symmetry group inference in the named report.")
            Dim actual = results(spec.GroupIndex)
            If stored.Statistic.HasValue <> actual.Statistic.HasValue OrElse (stored.Statistic.HasValue AndAlso
                (DoubleBits(stored.Statistic.Value) <> DoubleBits(actual.Statistic.Value) OrElse
                 DoubleBits(stored.Probability.Value) <> DoubleBits(actual.Probability.Value))) Then
                Throw Invalid("Symmetry statistic or probability disagrees with the stored group inference.")
            End If
        Next
    End Sub

    Private Shared Function SymmetryMemberShape(owner As String, name As String) As String
        Select Case owner
            Case "symmetry-envelope"
                Select Case name
                    Case "schema", "textEncoding" : Return "string"
                    Case "version" : Return "number"
                    Case "plot" : Return "object:symmetry-plot"
                End Select
            Case "symmetry-plot"
                Select Case name
                    Case "group" : Return "number"
                    Case "label", "method", "scatter" : Return "string"
                    Case "median" : Return "string?"
                    Case "observations" : Return "array:string"
                    Case "ordinals" : Return "array:number"
                    Case "sources" : Return "array:plot-source"
                    Case "inference" : Return "object:symmetry-inference"
                End Select
            Case "symmetry-inference"
                If name = "statistic" OrElse name = "probability" Then Return "string?"
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="symmetry-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireSymmetryEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="plot", Order:=3, IsRequired:=True)> Public Property Plot As WireSymmetryPlot
    End Class

    <DataContract(Name:="symmetry-plot", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireSymmetryPlot
        <DataMember(Name:="group", Order:=0, IsRequired:=True)> Public Property Group As Integer
        <DataMember(Name:="label", Order:=1, IsRequired:=True)> Public Property Label As String
        <DataMember(Name:="method", Order:=2, IsRequired:=True)> Public Property Method As String
        <DataMember(Name:="observations", Order:=3, IsRequired:=True)> Public Property Observations As String()
        <DataMember(Name:="ordinals", Order:=4, IsRequired:=True)> Public Property Ordinals As Integer()
        <DataMember(Name:="median", Order:=5, IsRequired:=True)> Public Property Median As String
        <DataMember(Name:="sources", Order:=6, IsRequired:=True)> Public Property Sources As WirePlotSource()
        <DataMember(Name:="scatter", Order:=7, IsRequired:=True)> Public Property Scatter As String
        <DataMember(Name:="inference", Order:=8, EmitDefaultValue:=False)> Public Property Inference As WireSymmetryInference
    End Class

    <DataContract(Name:="symmetry-inference", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireSymmetryInference
        <DataMember(Name:="statistic", Order:=0, IsRequired:=True)> Public Property Statistic As String
        <DataMember(Name:="probability", Order:=1, IsRequired:=True)> Public Property Probability As String
    End Class
End Class
