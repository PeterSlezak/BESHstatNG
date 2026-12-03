Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Runtime.Serialization
Imports BESHStatNG.Core

Partial Public NotInheritable Class PortableOutputCodec
    Private Const HistogramSchema As String = "beshstat.plot.histogram"
    Private Const CategoricalHistogramSchema As String = "beshstat.plot.categorical-histogram"

    ''' <summary>Copies completed bins, exact cell types, edges and binning metadata; never bins observations on read.</summary>
    Public Shared Function WriteHistogram(data As HistogramBinningData) As String
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Return Serialize(New WireHistogramEnvelope With {.Schema = HistogramSchema, .Version = 1,
            .TextEncoding = TextEncoding, .Data = CaptureHistogram(data, New Budget())})
    End Function

    Public Shared Function ReadHistogram(json As String) As HistogramBinningData
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim wire = Deserialize(Of WireHistogramEnvelope)(json, "histogram-envelope", AddressOf HistogramMemberShape)
            ValidateEnvelope(wire.Schema, wire.Version, wire.TextEncoding, HistogramSchema)
            Return RestoreHistogram(wire.Data, New Budget())
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable histogram payload.", ex)
        End Try
    End Function

    ''' <summary>Transports the owning grouped result, including its optional raw partition, without regenerating densities or decisions.</summary>
    Public Shared Function WriteCategoricalHistogram(data As CategoricalHistogramResult) As String
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim budget As New Budget(), series = data.Series, mids = data.BinMidpoints
        ValidateCategoricalShape(mids.Length, series.Length, data.SourceObservationCount, data.UsableObservationCount, data.ExcludedObservationCount)
        budget.AddValues(CLng(mids.Length) + series.Length) : budget.AddMetadata(series.Length)
        Dim options = CaptureHistogramOptions(data.Options), captured(series.Length - 1) As WireHistogramSeries
        Dim sampleTotal As Long = 0
        For index = 0 To series.Length - 1
            Dim item = series(index)
            If item Is Nothing Then Throw Invalid("Null categorical histogram series.")
            ValidateHistogramSeries(item.SampleSize, mids.Length, New Double()() {item.Counts, item.PerGroupDensity, item.PooledDensityContribution, item.PerGroupPercent, item.PlotValues})
            sampleTotal += item.SampleSize
            budget.AddValues(5L * mids.Length)
            captured(index) = New WireHistogramSeries With {.Name = EncodeHistogramText(item.Name, budget),
                .GroupValue = CaptureCell(item.GroupValue, budget), .SampleSize = item.SampleSize,
                .Counts = EncodeDoubles(item.Counts), .Density = EncodeDoubles(item.PerGroupDensity),
                .Contribution = EncodeDoubles(item.PooledDensityContribution), .Percent = EncodeDoubles(item.PerGroupPercent),
                .PlotValues = EncodeDoubles(item.PlotValues)}
        Next
        If sampleTotal <> data.UsableObservationCount Then Throw Invalid("Inconsistent categorical sample counts.")
        Dim partition = data.ContractPartition
        Dim wire As New WireCategoricalHistogramData With {.Midpoints = EncodeDoubles(mids), .Series = captured,
            .Options = options, .Width = DoubleBits(data.BinWidth), .Minimum = DoubleBits(data.BinMinimum), .Maximum = DoubleBits(data.BinMaximum),
            .SourceCount = data.SourceObservationCount, .UsableCount = data.UsableObservationCount, .ExcludedCount = data.ExcludedObservationCount,
            .Partition = If(partition Is Nothing, Nothing, CaptureHistogram(partition, budget))}
        Return Serialize(New WireCategoricalHistogramEnvelope With {.Schema = CategoricalHistogramSchema, .Version = 1, .TextEncoding = TextEncoding, .Data = wire})
    End Function

    Public Shared Function ReadCategoricalHistogram(json As String) As CategoricalHistogramResult
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim envelope = Deserialize(Of WireCategoricalHistogramEnvelope)(json, "categorical-histogram-envelope", AddressOf HistogramMemberShape)
            ValidateEnvelope(envelope.Schema, envelope.Version, envelope.TextEncoding, CategoricalHistogramSchema)
            Dim wire = envelope.Data
            If wire Is Nothing OrElse wire.Midpoints Is Nothing OrElse wire.Series Is Nothing Then Throw Invalid("Missing categorical histogram arrays.")
            ValidateCategoricalShape(wire.Midpoints.Length, wire.Series.Length, wire.SourceCount, wire.UsableCount, wire.ExcludedCount)
            Dim budget As New Budget(), options = RestoreHistogramOptions(wire.Options)
            budget.AddValues(CLng(wire.Midpoints.Length) + wire.Series.Length) : budget.AddMetadata(wire.Series.Length)
            Dim series(wire.Series.Length - 1) As CategoricalHistogramSeries, sampleTotal As Long = 0
            For index = 0 To wire.Series.Length - 1
                Dim item = wire.Series(index)
                If item Is Nothing Then Throw Invalid("Null categorical histogram series.")
                If item.Counts Is Nothing OrElse item.Density Is Nothing OrElse item.Contribution Is Nothing OrElse item.Percent Is Nothing OrElse item.PlotValues Is Nothing Then Throw Invalid("Missing categorical series arrays.")
                If item.SampleSize <= 0 OrElse item.Counts.Length <> wire.Midpoints.Length OrElse item.Density.Length <> wire.Midpoints.Length OrElse
                    item.Contribution.Length <> wire.Midpoints.Length OrElse item.Percent.Length <> wire.Midpoints.Length OrElse item.PlotValues.Length <> wire.Midpoints.Length Then Throw Invalid("Invalid categorical series shape.")
                budget.AddValues(5L * wire.Midpoints.Length) : sampleTotal += item.SampleSize
                series(index) = New CategoricalHistogramSeries(DecodeHistogramText(item.Name, budget), RestoreCell(item.GroupValue, budget), item.SampleSize,
                    DecodeDoubles(item.Counts), DecodeDoubles(item.Density), DecodeDoubles(item.Contribution), DecodeDoubles(item.Percent), DecodeDoubles(item.PlotValues))
            Next
            If sampleTotal <> wire.UsableCount Then Throw Invalid("Inconsistent categorical sample counts.")
            Dim partition = If(wire.Partition Is Nothing, Nothing, RestoreHistogram(wire.Partition, budget))
            If partition IsNot Nothing AndAlso partition.Bins.GetLength(0) <> wire.Midpoints.Length Then Throw Invalid("Partition and categorical bin counts differ.")
            Return New CategoricalHistogramResult(DecodeDoubles(wire.Midpoints), series, options, ReadDouble(wire.Width), ReadDouble(wire.Minimum),
                ReadDouble(wire.Maximum), wire.SourceCount, wire.UsableCount, wire.ExcludedCount, partition)
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable categorical histogram payload.", ex)
        End Try
    End Function

    Private Shared Function CaptureHistogram(data As HistogramBinningData, budget As Budget) As WireHistogramData
        Dim bins = data.Bins, edges = data.Edges
        ValidateHistogramShape(bins.GetLength(0), bins.GetLength(1), edges.Length)
        budget.AddValues(edges.Length)
        Return New WireHistogramData With {.Bins = CaptureTable(New OutputTableArtifact("histogram-bins", New ResultTableOutputModel(bins, isResultTable:=False)), budget),
            .Edges = EncodeDoubles(edges), .Width = DoubleBits(data.BinWidth), .Pretty = data.PrettyBreaks,
            .RequestedRule = EncodeHistogramText(data.RequestedRule, budget), .EffectiveRule = EncodeHistogramText(data.EffectiveRule, budget),
            .Diagnostic = EncodeHistogramText(data.Diagnostic, budget)}
    End Function

    Private Shared Function RestoreHistogram(data As WireHistogramData, budget As Budget) As HistogramBinningData
        If data Is Nothing OrElse data.Bins Is Nothing OrElse data.Edges Is Nothing Then Throw Invalid("Missing histogram partition.")
        ValidateHistogramShape(data.Bins.Rows, data.Bins.Columns, data.Edges.Length)
        Dim table = data.Bins
        If table.TitleRows <> 0 OrElse table.HeaderTopRows <> 0 OrElse table.HeaderLeftColumns <> 0 OrElse table.FooterRows <> 0 OrElse table.IsResultTable OrElse
            table.PvalueColumns Is Nothing OrElse table.PvalueColumns.Length <> 0 OrElse table.PvalueCells Is Nothing OrElse table.PvalueCells.Length <> 0 Then Throw Invalid("Histogram cells cannot carry result-table sections or p-value annotations.")
        budget.AddValues(data.Edges.Length)
        Return New HistogramBinningData(RestoreTable(table, budget).Values, DecodeDoubles(data.Edges), ReadDouble(data.Width), data.Pretty,
            DecodeHistogramText(data.RequestedRule, budget), DecodeHistogramText(data.EffectiveRule, budget), DecodeHistogramText(data.Diagnostic, budget))
    End Function

    Private Shared Sub ValidateHistogramShape(rows As Integer, columns As Integer, edges As Integer)
        ValidateDimensions(rows, columns)
        If rows <= 0 OrElse columns <> 2 OrElse CLng(edges) <> CLng(rows) + 1 Then Throw Invalid("Invalid histogram bin or edge shape.")
    End Sub

    Private Shared Sub ValidateCategoricalShape(bins As Integer, groups As Integer, source As Integer, usable As Integer, excluded As Integer)
        If bins <= 0 OrElse groups <= 0 OrElse groups > MaximumArtifacts OrElse bins > MaximumValues OrElse source <= 0 OrElse usable <= 0 OrElse excluded < 0 OrElse
            CLng(usable) + excluded <> source Then Throw Invalid("Invalid categorical histogram shape or observation counts.")
    End Sub

    Private Shared Sub ValidateHistogramSeries(sampleSize As Integer, bins As Integer, arrays As Double()())
        If sampleSize <= 0 Then Throw Invalid("Invalid categorical sample size.")
        For Each values In arrays
            If values Is Nothing OrElse values.Length <> bins Then Throw Invalid("Invalid categorical series shape.")
        Next
    End Sub

    Private Shared Function EncodeHistogramText(value As String, budget As Budget) As String
        Return If(value Is Nothing, Nothing, EncodeText(value, budget))
    End Function
    Private Shared Function DecodeHistogramText(value As String, budget As Budget) As String
        Return If(value Is Nothing, Nothing, DecodeText(value, budget))
    End Function

    Private Shared Function CaptureHistogramOptions(options As CategoricalHistogramOptions) As WireHistogramOptions
        If options Is Nothing Then Throw Invalid("Missing categorical histogram options.")
        Dim plot As String, rule As String, orientation As String
        Select Case options.PlotType
            Case CategoricalHistogramPlotType.BarsWithLegend : plot = "bars-with-legend"
            Case CategoricalHistogramPlotType.StackedBar : plot = "stacked-bar"
            Case CategoricalHistogramPlotType.DifferentSampleSizes : plot = "different-sample-sizes"
            Case CategoricalHistogramPlotType.Comparative : plot = "comparative"
            Case Else : Throw Invalid("Unknown categorical histogram plot type.")
        End Select
        Select Case options.BinningRule
            Case CategoricalHistogramBinningRule.Sturges : rule = "sturges"
            Case CategoricalHistogramBinningRule.Doane : rule = "doane"
            Case CategoricalHistogramBinningRule.Scott : rule = "scott"
            Case CategoricalHistogramBinningRule.FreedmanDiaconis : rule = "freedman-diaconis"
            Case Else : Throw Invalid("Unknown categorical histogram binning rule.")
        End Select
        Select Case options.ComparativeOrientation
            Case CategoricalHistogramComparativeOrientation.Vertical : orientation = "vertical"
            Case CategoricalHistogramComparativeOrientation.Horizontal : orientation = "horizontal"
            Case Else : Throw Invalid("Unknown categorical histogram orientation.")
        End Select
        Return New WireHistogramOptions With {.Pretty = options.PrettyBreaks, .PlotType = plot, .Rule = rule, .Orientation = orientation}
    End Function

    Private Shared Function RestoreHistogramOptions(wire As WireHistogramOptions) As CategoricalHistogramOptions
        If wire Is Nothing Then Throw Invalid("Missing categorical histogram options.")
        Dim options As New CategoricalHistogramOptions With {.PrettyBreaks = wire.Pretty}
        Select Case wire.PlotType
            Case "bars-with-legend" : options.PlotType = CategoricalHistogramPlotType.BarsWithLegend
            Case "stacked-bar" : options.PlotType = CategoricalHistogramPlotType.StackedBar
            Case "different-sample-sizes" : options.PlotType = CategoricalHistogramPlotType.DifferentSampleSizes
            Case "comparative" : options.PlotType = CategoricalHistogramPlotType.Comparative
            Case Else : Throw Invalid("Unknown categorical histogram plot type.")
        End Select
        Select Case wire.Rule
            Case "sturges" : options.BinningRule = CategoricalHistogramBinningRule.Sturges
            Case "doane" : options.BinningRule = CategoricalHistogramBinningRule.Doane
            Case "scott" : options.BinningRule = CategoricalHistogramBinningRule.Scott
            Case "freedman-diaconis" : options.BinningRule = CategoricalHistogramBinningRule.FreedmanDiaconis
            Case Else : Throw Invalid("Unknown categorical histogram binning rule.")
        End Select
        Select Case wire.Orientation
            Case "vertical" : options.ComparativeOrientation = CategoricalHistogramComparativeOrientation.Vertical
            Case "horizontal" : options.ComparativeOrientation = CategoricalHistogramComparativeOrientation.Horizontal
            Case Else : Throw Invalid("Unknown categorical histogram orientation.")
        End Select
        Return options
    End Function

    Private Shared Function HistogramMemberShape(owner As String, member As String) As String
        Select Case owner
            Case "histogram-envelope", "categorical-histogram-envelope"
                Select Case member
                    Case "schema", "textEncoding" : Return "string"
                    Case "version" : Return "number"
                    Case "histogram" : If owner = "histogram-envelope" Then Return "object:histogram-data"
                    Case "categoricalHistogram" : If owner = "categorical-histogram-envelope" Then Return "object:categorical-histogram-data"
                End Select
            Case "histogram-data"
                Select Case member
                    Case "bins" : Return "object:table"
                    Case "edges" : Return "array:string"
                    Case "width" : Return "string"
                    Case "pretty" : Return "boolean"
                    Case "requestedRule", "effectiveRule", "diagnostic" : Return "string?"
                End Select
            Case "categorical-histogram-data"
                Select Case member
                    Case "midpoints" : Return "array:string"
                    Case "series" : Return "array:histogram-series"
                    Case "options" : Return "object:histogram-options"
                    Case "width", "minimum", "maximum" : Return "string"
                    Case "sourceCount", "usableCount", "excludedCount" : Return "number"
                    Case "partition" : Return "object:histogram-data?"
                End Select
            Case "histogram-series"
                Select Case member
                    Case "name" : Return "string?"
                    Case "groupValue" : Return "object:cell"
                    Case "sampleSize" : Return "number"
                    Case "counts", "density", "contribution", "percent", "plotValues" : Return "array:string"
                End Select
            Case "histogram-options"
                Select Case member
                    Case "pretty" : Return "boolean"
                    Case "plotType", "rule", "orientation" : Return "string"
                End Select
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="histogram-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireHistogramEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="histogram", Order:=3, IsRequired:=True)> Public Property Data As WireHistogramData
    End Class
    <DataContract(Name:="categorical-histogram-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireCategoricalHistogramEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="categoricalHistogram", Order:=3, IsRequired:=True)> Public Property Data As WireCategoricalHistogramData
    End Class
    <DataContract(Name:="histogram-data", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireHistogramData
        <DataMember(Name:="bins", Order:=0, IsRequired:=True)> Public Property Bins As WireTable
        <DataMember(Name:="edges", Order:=1, IsRequired:=True)> Public Property Edges As String()
        <DataMember(Name:="width", Order:=2, IsRequired:=True)> Public Property Width As String
        <DataMember(Name:="pretty", Order:=3, IsRequired:=True)> Public Property Pretty As Boolean
        <DataMember(Name:="requestedRule", Order:=4, IsRequired:=True)> Public Property RequestedRule As String
        <DataMember(Name:="effectiveRule", Order:=5, IsRequired:=True)> Public Property EffectiveRule As String
        <DataMember(Name:="diagnostic", Order:=6, IsRequired:=True)> Public Property Diagnostic As String
    End Class
    <DataContract(Name:="categorical-histogram-data", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireCategoricalHistogramData
        <DataMember(Name:="midpoints", Order:=0, IsRequired:=True)> Public Property Midpoints As String()
        <DataMember(Name:="series", Order:=1, IsRequired:=True)> Public Property Series As WireHistogramSeries()
        <DataMember(Name:="options", Order:=2, IsRequired:=True)> Public Property Options As WireHistogramOptions
        <DataMember(Name:="width", Order:=3, IsRequired:=True)> Public Property Width As String
        <DataMember(Name:="minimum", Order:=4, IsRequired:=True)> Public Property Minimum As String
        <DataMember(Name:="maximum", Order:=5, IsRequired:=True)> Public Property Maximum As String
        <DataMember(Name:="sourceCount", Order:=6, IsRequired:=True)> Public Property SourceCount As Integer
        <DataMember(Name:="usableCount", Order:=7, IsRequired:=True)> Public Property UsableCount As Integer
        <DataMember(Name:="excludedCount", Order:=8, IsRequired:=True)> Public Property ExcludedCount As Integer
        <DataMember(Name:="partition", Order:=9, IsRequired:=True)> Public Property Partition As WireHistogramData
    End Class
    <DataContract(Name:="histogram-series", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireHistogramSeries
        <DataMember(Name:="name", Order:=0, IsRequired:=True)> Public Property Name As String
        <DataMember(Name:="groupValue", Order:=1, IsRequired:=True)> Public Property GroupValue As WireCell
        <DataMember(Name:="sampleSize", Order:=2, IsRequired:=True)> Public Property SampleSize As Integer
        <DataMember(Name:="counts", Order:=3, IsRequired:=True)> Public Property Counts As String()
        <DataMember(Name:="density", Order:=4, IsRequired:=True)> Public Property Density As String()
        <DataMember(Name:="contribution", Order:=5, IsRequired:=True)> Public Property Contribution As String()
        <DataMember(Name:="percent", Order:=6, IsRequired:=True)> Public Property Percent As String()
        <DataMember(Name:="plotValues", Order:=7, IsRequired:=True)> Public Property PlotValues As String()
    End Class
    <DataContract(Name:="histogram-options", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireHistogramOptions
        <DataMember(Name:="pretty", Order:=0, IsRequired:=True)> Public Property Pretty As Boolean
        <DataMember(Name:="plotType", Order:=1, IsRequired:=True)> Public Property PlotType As String
        <DataMember(Name:="rule", Order:=2, IsRequired:=True)> Public Property Rule As String
        <DataMember(Name:="orientation", Order:=3, IsRequired:=True)> Public Property Orientation As String
    End Class
End Class
