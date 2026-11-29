Option Explicit On
Option Strict Off
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel

''' <summary>
''' Backwards-compatible Windows entry point for categorical histogram calculations.
''' The options, series and numerical result contracts live in BESHStat.Core.
''' </summary>
Public NotInheritable Class CategoricalHistogram
    Private Sub New()
    End Sub

    Public Shared Function Compute(values As Double(),
                                   groups As Array,
                                   Optional options As CategoricalHistogramOptions = Nothing) As CategoricalHistogramResult
        Return CategoricalHistogramCore.Compute(values, groups, options)
    End Function
End Class

''' <summary>
''' Optional appearance override for one categorical level.
''' </summary>
Public Class CategoricalHistogramSeriesAppearance
    Public Property SeriesName As String
    Public Property FillColor As Nullable(Of Integer)
    Public Property FillTransparency As Nullable(Of Single)
    Public Property OutlineColor As Nullable(Of Integer)
    Public Property OutlineWeight As Nullable(Of Single)
End Class

''' <summary>
''' Excel-specific display settings for <see cref="CategoricalHistogramExcel"/>.
''' </summary>
Public Class CategoricalHistogramAppearance
    Public Property ChartTitle As String = "Categorical histogram"
    Public Property XAxisTitle As String = String.Empty
    Public Property YAxisTitle As String = String.Empty
    Public Property ShowLegend As Boolean = True
    Public Property ShowHorizontalGridlines As Boolean = False
    Public Property LegendPosition As XlLegendPosition = XlLegendPosition.xlLegendPositionRight

    ''' <summary>
    ''' Excel column-chart gap width, from 0 (widest columns) to 500 (narrowest).
    ''' </summary>
    Public Property GapWidth As Integer = 30

    ''' <summary>
    ''' Excel series overlap for clustered columns, from -100 to 100. Zero gives
    ''' conventional side-by-side columns.
    ''' </summary>
    Public Property SeriesOverlap As Integer = 0

    Public Property FillTransparency As Single = 0.0F
    Public Property OutlineWeight As Single = 0.75F
    Public Property OutlineColor As Nullable(Of Integer) = Nothing

    Public Property SeriesColors As Integer() = {
        &HB4771F, &HE7FFF, &H2CA02C, &H2827D6, &HBD6794,
        &H4B568C, &HC277E3, &H7F7F7F, &H22BDBC, &HCFBE17
    }

    Public Property SeriesOverrides As CategoricalHistogramSeriesAppearance() = New CategoricalHistogramSeriesAppearance() {}
End Class

''' <summary>
''' Creates an embedded Excel chart from a <see cref="CategoricalHistogramResult"/>.
''' </summary>
Public NotInheritable Class CategoricalHistogramExcel
    Private Sub New()
    End Sub

    Private NotInheritable Class ResolvedSeriesStyle
        Friend FillColor As Integer
        Friend FillTransparency As Single
        Friend OutlineColor As Integer
        Friend OutlineWeight As Single
    End Class

    Public Shared Function AddChart(ws As Worksheet,
                                    result As CategoricalHistogramResult,
                                    Optional appearance As CategoricalHistogramAppearance = Nothing,
                                    Optional left As Double = 20.0R,
                                    Optional top As Double = 20.0R,
                                    Optional width As Double = 720.0R,
                                    Optional height As Double = 440.0R) As Chart
        If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
        If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
        Return CType(Render(result, appearance, left, top, width, height, Function(kind, x, y, w, h) ws.Shapes.AddChart(kind, x, y, w, h), trace:=NativeBindingTrace()), Chart)
    End Function

    Public Shared Function AddRankChart(ws As Worksheet, ranks As MannWhitneyRankHistogram59, left As Double, top As Double, Optional cancellation As Func(Of Boolean)=Nothing) As Chart
        If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
        If ranks Is Nothing OrElse Not ranks.Available Then Throw New ArgumentException("A completed available pooled-rank snapshot is required.")
        Return CType(Render(ranks, RankAppearance(), left, top, 720, 440, Function(kind, x, y, w, h) ws.Shapes.AddChart(kind,x,y,w,h), cancellation, NativeBindingTrace()), Chart)
    End Function
    Friend Shared Function RankAppearance() As CategoricalHistogramAppearance
        Return New CategoricalHistogramAppearance With {.ChartTitle="Mann–Whitney U / comparative rank histogram",.XAxisTitle="Pooled midrank",.YAxisTitle="Within-group percentage"}
    End Function
    Friend Shared Function Render(result As ICategoricalHistogramData, appearance As CategoricalHistogramAppearance, left As Double, top As Double, width As Double, height As Double, create As Func(Of Integer,Double,Double,Double,Double,Object), Optional cancellation As Func(Of Boolean)=Nothing, Optional trace As Action(Of String)=Nothing) As Object
        If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
        Dim checkpoint As System.Action=Sub()
                                    If cancellation IsNot Nothing AndAlso cancellation() Then Throw New OperationCanceledException()
                                End Sub
        If result.RenderSeries.Length > 255 Then
            Throw New ArgumentException("Excel charts support at most 255 data series for this chart.", NameOf(result))
        End If
        If Not IsFinite(left) OrElse Not IsFinite(top) Then
            Throw New ArgumentOutOfRangeException(NameOf(left), "Chart position must be finite.")
        End If
        If Not IsFinitePositive(width) OrElse Not IsFinitePositive(height) Then
            Throw New ArgumentOutOfRangeException(NameOf(width), "Chart width and height must be finite and positive.")
        End If

        Dim resolvedAppearance As CategoricalHistogramAppearance = If(appearance, New CategoricalHistogramAppearance())
        ValidateAppearance(resolvedAppearance)

        Dim chartType As XlChartType = ResolveChartType(result.Options)

        'Freeze independent data/style descriptors before the first host write.
        Dim categories=DirectCast(result.BinMidpoints.Clone(),Double())
        If categories.Length=0 OrElse categories.Any(Function(v) Not IsFinite(v)) Then Throw New ArgumentException("Chart categories must be nonempty and finite.")
        Dim sources=result.RenderSeries
        Dim bindings As New List(Of SeriesBinding)
        For i=0 To sources.Length-1
            Dim values=ResolvePlottedValues(result.Options,sources(i),i)
            If values.Length<>categories.Length OrElse values.Any(Function(v) Not IsFinite(v)) Then Throw New ArgumentException("Chart category/value lengths must match and all values must be finite.")
            bindings.Add(New SeriesBinding(sources(i).Name,values,ResolveStyle(sources(i).Name,i,resolvedAppearance)))
        Next
        If bindings.Count=0 Then Throw New ArgumentException("Chart requires at least one series.")
        Dim owned As New List(Of BoundSeries)
        Dim phase="create"

        Dim chartShape As Object = Nothing
        Try
            checkpoint()
            chartShape = create(chartType, left, top, width, height)
            checkpoint()
            Dim chart As Object = chartShape.Chart
            'The factory creates the final supported type. No later type writes.
            If CInt(chart.ChartType)<>CInt(chartType) Then Throw New InvalidOperationException("Chart factory returned an unexpected type.")
            Dim seriesCollection As Object = chart.SeriesCollection()
            DeleteAllSeries(seriesCollection) 'Only the newly owned chart.

            phase="series"
            For i=0 To bindings.Count-1
                checkpoint()
                Dim created=New BoundSeries(NewSeries(seriesCollection))
                If owned.Any(Function(item) SameSeries(item.Identity,created.Identity)) Then Throw New InvalidOperationException("NewSeries returned a duplicate identity.")
                owned.Add(created)
                created.UsePrimaryAxis()
                checkpoint()
                If trace IsNot Nothing Then ObserveBindings("after-create-" & (i+1),owned,bindings,categories,chartType,trace,False)
            Next
            phase="values"
            For i=0 To owned.Count-1
                checkpoint()
                owned(i).SetValues(bindings(i).Values)
                If trace IsNot Nothing Then ObserveBindings("after-values-" & (i+1),owned,bindings,categories,chartType,trace,False)
            Next
            phase="categories"
            For Each item In owned
                checkpoint()
                item.SetCategories(categories)
            Next
            phase="bound"
            VerifyBindings(phase,chart,owned,bindings,categories,chartType,trace)
            checkpoint()

            phase="style"
            chart.PlotVisibleOnly = False
            chart.ChartArea.AutoScaleFont = False
            For i=0 To owned.Count-1
                checkpoint()
                ApplySeriesStyle(owned(i).Identity,bindings(i).Label,bindings(i).Style)
            Next
            If trace IsNot Nothing Then ObserveBindings("after-style",owned,bindings,categories,chartType,trace,True)
            phase="formatted"
            ConfigureChart(chart, result, resolvedAppearance)
            checkpoint()
            VerifyBindings(phase,chart,owned,bindings,categories,chartType,trace)
            phase="refresh"
            chart.Refresh()
            checkpoint()
            Return chart
        Catch
            'Only stage metadata; never exception text, labels, arrays or formulas.
            BindingFailureTrace(phase)
            If chartShape IsNot Nothing Then
                Try
                    chartShape.Delete()
                Catch
                End Try
            End If
            Throw
        End Try
    End Function

    Private Shared Sub ConfigureChart(chart As Object,
                                      result As ICategoricalHistogramData,
                                      appearance As CategoricalHistogramAppearance)
        chart.HasTitle = Not String.IsNullOrWhiteSpace(appearance.ChartTitle)
        If chart.HasTitle Then chart.ChartTitle.Text = appearance.ChartTitle

        chart.HasLegend = appearance.ShowLegend
        If chart.HasLegend Then chart.Legend.Position = appearance.LegendPosition

        Dim categoryAxis As Object = chart.Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary)
        categoryAxis.HasTitle = Not String.IsNullOrWhiteSpace(appearance.XAxisTitle)
        If categoryAxis.HasTitle Then categoryAxis.AxisTitle.Text = appearance.XAxisTitle

        Dim valueAxis As Object = chart.Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary)
        valueAxis.HasTitle = True
        valueAxis.AxisTitle.Text = ResolveYAxisTitle(result, appearance)

        If result.Options.PlotType = CategoricalHistogramPlotType.Comparative Then
            ConfigureComparativeAxes(categoryAxis, valueAxis, result)
        Else
            valueAxis.MinimumScale = 0.0R
        End If

        If valueAxis.HasMajorGridlines Then
            If appearance.ShowHorizontalGridlines Then
                valueAxis.MajorGridlines.Format.Line.Visible = True
            Else
                valueAxis.MajorGridlines.Delete()
            End If
        End If

        Dim chartGroup As Object = chart.ChartGroups(1)
        chartGroup.GapWidth = appearance.GapWidth
        If result.Options.PlotType = CategoricalHistogramPlotType.Comparative Then
            'The two groups must occupy the same bin position and extend in opposite
            'directions from zero.
            chartGroup.Overlap = 100
        ElseIf result.Options.PlotType <> CategoricalHistogramPlotType.StackedBar Then
            chartGroup.Overlap = appearance.SeriesOverlap
        End If
    End Sub

    Private Shared Function ResolveYAxisTitle(result As ICategoricalHistogramData,
                                               appearance As CategoricalHistogramAppearance) As String
        If Not String.IsNullOrWhiteSpace(appearance.YAxisTitle) Then Return appearance.YAxisTitle

        Select Case result.Options.PlotType
            Case CategoricalHistogramPlotType.BarsWithLegend, CategoricalHistogramPlotType.StackedBar
                Return "Density"
            Case CategoricalHistogramPlotType.DifferentSampleSizes
                Return "Frequency"
            Case CategoricalHistogramPlotType.Comparative
                Return "Percent"
            Case Else
                Return String.Empty
        End Select
    End Function

    Private Shared Function ResolveChartType(options As CategoricalHistogramOptions) As XlChartType
        If options.PlotType = CategoricalHistogramPlotType.StackedBar Then
            Return XlChartType.xlColumnStacked
        End If

        If options.PlotType = CategoricalHistogramPlotType.Comparative AndAlso
           options.ComparativeOrientation = CategoricalHistogramComparativeOrientation.Horizontal Then
            Return XlChartType.xlBarClustered
        End If

        Return XlChartType.xlColumnClustered
    End Function

    Private Shared Function ResolvePlottedValues(options As CategoricalHistogramOptions,
                                                 sourceSeries As ICategoricalHistogramSeries,
                                                 seriesIndex As Integer) As Double()
        Dim values As Double() = DirectCast(sourceSeries.PlotValues.Clone(),Double())
        If options.PlotType <> CategoricalHistogramPlotType.Comparative Then Return values

        'For vertical comparative histograms group 1 is above zero and group 2 below.
        'For horizontal comparative histograms group 1 is left of zero and group 2 right.
        Dim negate As Boolean
        If options.ComparativeOrientation = CategoricalHistogramComparativeOrientation.Horizontal Then
            negate = (seriesIndex = 0)
        Else
            negate = (seriesIndex = 1)
        End If

        If negate Then
            For i As Integer = 0 To values.Length - 1
                values(i) = -values(i)
            Next
        End If

        Return values
    End Function

    Private Shared Sub ConfigureComparativeAxes(categoryAxis As Object,
                                                valueAxis As Object,
                                                result As ICategoricalHistogramData)
        Dim axisLimit As Double = ResolveComparativeAxisLimit(result)
        valueAxis.MinimumScale = -axisLimit
        valueAxis.MaximumScale = axisLimit
        valueAxis.MajorUnit = ResolveComparativeMajorUnit(axisLimit)

        'Negative values are only a plotting device. Display both sides as positive
        'percentages, as is conventional for back-to-back histograms.
        valueAxis.TickLabels.NumberFormat = "0.##;0.##;0"

        'Keep bin labels at the outer edge (bottom for columns, left for bars) even
        'though the category-axis line itself crosses through zero in the centre.
        categoryAxis.TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionLow

        'CrossesAt is set on the value axis and controls where the category/baseline
        'axis crosses it. Keeping this at zero produces the central mirror baseline.
        valueAxis.CrossesAt = 0.0R
    End Sub

    Private Shared Function ResolveComparativeAxisLimit(result As ICategoricalHistogramData) As Double
        Dim maximumPercent As Double = 0.0R

        For Each item As ICategoricalHistogramSeries In result.RenderSeries
            For Each value As Double In item.PerGroupPercent
                maximumPercent = Math.Max(maximumPercent, Math.Abs(value))
            Next
        Next

        If maximumPercent <= 0.0R Then Return 1.0R

        Dim rawMajorUnit As Double = maximumPercent / 5.0R
        Dim majorUnit As Double = NiceCeiling(rawMajorUnit)
        Return majorUnit * Math.Ceiling(maximumPercent / majorUnit)
    End Function

    Private Shared Function ResolveComparativeMajorUnit(axisLimit As Double) As Double
        If axisLimit <= 0.0R Then Return 1.0R
        Return NiceCeiling(axisLimit / 5.0R)
    End Function

    Private Shared Function NiceCeiling(value As Double) As Double
        If value <= 0.0R OrElse Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Return 1.0R

        Dim exponent As Double = Math.Floor(Math.Log10(value))
        Dim scale As Double = Math.Pow(10.0R, exponent)
        Dim fraction As Double = value / scale
        Dim niceFraction As Double

        If fraction <= 1.0R Then
            niceFraction = 1.0R
        ElseIf fraction <= 2.0R Then
            niceFraction = 2.0R
        ElseIf fraction <= 2.5R Then
            niceFraction = 2.5R
        ElseIf fraction <= 5.0R Then
            niceFraction = 5.0R
        Else
            niceFraction = 10.0R
        End If

        Return niceFraction * scale
    End Function

    Private NotInheritable Class SeriesBinding
        Friend ReadOnly Label As String, Values As Double(), Style As ResolvedSeriesStyle
        Friend Sub New(label As String,values As Double(),style As ResolvedSeriesStyle)
            Me.Label=label : Me.Values=values : Me.Style=style
        End Sub
    End Class

    'Native data setters/getters use the normal typed PIA properties. The Object
    'fallback is solely the managed recording seam; it does not change COM marshalling.
    Private NotInheritable Class BoundSeries
        Friend ReadOnly Identity As Object
        Private ReadOnly native As Microsoft.Office.Interop.Excel.Series
        Friend Sub New(value As Object)
            If value Is Nothing Then Throw New InvalidOperationException("NewSeries returned no series.")
            Identity=value : native=TryCast(value,Microsoft.Office.Interop.Excel.Series)
        End Sub
        Friend Sub UsePrimaryAxis()
            If native IsNot Nothing Then
                native.AxisGroup=XlAxisGroup.xlPrimary
            Else
                Identity.AxisGroup=CInt(XlAxisGroup.xlPrimary)
            End If
        End Sub
        Friend Sub SetValues(value As Double())
            If native IsNot Nothing Then
                native.Values=value.Clone()
            Else
                Identity.Values=value.Clone()
            End If
        End Sub
        Friend Sub SetCategories(value As Double())
            If native IsNot Nothing Then
                native.XValues=value.Clone()
            Else
                Identity.XValues=value.Clone()
            End If
        End Sub
        Friend Function ReadValues() As Object
            If native IsNot Nothing Then Return native.Values
            Return Identity.Values
        End Function
        Friend Function ReadCategories() As Object
            If native IsNot Nothing Then Return native.XValues
            Return Identity.XValues
        End Function
        Friend Function Kind() As Integer
            If native IsNot Nothing Then Return CInt(native.ChartType)
            Return CInt(Identity.ChartType)
        End Function
        Friend Function Axis() As Integer
            If native IsNot Nothing Then Return CInt(native.AxisGroup)
            Return CInt(Identity.AxisGroup)
        End Function
        Friend Function Order() As Integer
            If native IsNot Nothing Then Return native.PlotOrder
            Return CInt(Identity.PlotOrder)
        End Function
        Friend Function PointCount() As Integer
            If native IsNot Nothing Then Return CType(native.Points(),Points).Count
            Return CInt(Identity.Points().Count)
        End Function
    End Class

    Private Shared Function NewSeries(collection As Object) As Object
        Dim native=TryCast(collection,Microsoft.Office.Interop.Excel.SeriesCollection)
        If native IsNot Nothing Then Return native.NewSeries()
        Return collection.NewSeries()
    End Function

    Private Shared Function SameSeries(first As Object,second As Object) As Boolean
        If Object.ReferenceEquals(first,second) Then Return True
        If TypeOf first Is Microsoft.Office.Interop.Excel.Series AndAlso TypeOf second Is Microsoft.Office.Interop.Excel.Series Then Return ExcelDnaOutputTargetAdapter.TargetIdentity(first)=ExcelDnaOutputTargetAdapter.TargetIdentity(second)
        Return False
    End Function

    Private Shared Sub VerifyBindings(phase As String,chart As Object,owned As List(Of BoundSeries),expected As List(Of SeriesBinding),categories As Double(),kind As XlChartType,trace As Action(Of String))
        Dim actualKind=CInt(chart.ChartType),actualCount=CInt(chart.SeriesCollection().Count)
        Dim metadata="categorical-binding phase=" & phase & " series-count=" & actualCount & " expected-count=" & expected.Count & " chart-type=" & actualKind
        If trace IsNot Nothing Then trace(metadata)
        If actualKind<>CInt(kind) OrElse actualCount<>expected.Count Then
            Try : CoreServices.Logger.Warn(metadata) : Catch : End Try
            Throw New InvalidOperationException("Chart binding failed at " & phase & ": chart type/series count.")
        End If
        Dim collection As Object=chart.SeriesCollection()
        Dim native=TryCast(collection,Microsoft.Office.Interop.Excel.SeriesCollection)
        For i=0 To owned.Count-1
            'One-based membership read only; assignments always use NewSeries returns.
            Dim member As Object=If(native Is Nothing,collection.Item(i+1),native.Item(i+1))
            If Not SameSeries(member,owned(i).Identity) Then Throw New InvalidOperationException("Chart binding failed at " & phase & ", series " & (i+1) & ": owned identity/order changed.")
        Next
        ObserveBindings(phase,owned,expected,categories,kind,trace,True)
    End Sub

    Private Shared Sub ObserveBindings(phase As String,owned As List(Of BoundSeries),expected As List(Of SeriesBinding),categories As Double(),kind As XlChartType,trace As Action(Of String),validate As Boolean)
        For i=0 To owned.Count-1
            Dim values As Object=Nothing,x As Object=Nothing
            Dim observedKind As Integer,axis As Integer,order As Integer,points As Integer
            Dim getter="Values"
            Try
                values=owned(i).ReadValues()
                getter="XValues" : x=owned(i).ReadCategories()
                getter="ChartType" : observedKind=owned(i).Kind()
                getter="AxisGroup" : axis=owned(i).Axis()
                getter="PlotOrder" : order=owned(i).Order()
                getter="Points.Count" : points=owned(i).PointCount()
            Catch ex As Exception
                Dim failure="categorical-binding phase=" & phase & " series=" & (i+1) & " getter=" & getter & " failure-type=" & ex.GetType().Name
                If Not validate Then
                    'Before binding, empty-series getters need not be available.
                    If trace IsNot Nothing Then trace(failure)
                    Continue For
                End If
                Try : CoreServices.Logger.Warn(failure) : Catch : End Try
                Throw New InvalidOperationException("Chart binding readback unavailable at " & phase & ", series " & (i+1) & ", getter " & getter & ". Numeric output is retained.")
            End Try
            Dim valueMatch=NumericArrayMatches(values,expected(i).Values),categoryMatch=NumericArrayMatches(x,categories)
            Dim valid=valueMatch AndAlso categoryMatch AndAlso observedKind=CInt(kind) AndAlso axis=CInt(XlAxisGroup.xlPrimary) AndAlso order=i+1 AndAlso points=categories.Length
            Dim metadata="categorical-binding phase=" & phase & " series=" & (i+1) & "/" & expected.Count & " expected=" & categories.Length & " values=" & ArrayMetadata(values) & " categories=" & ArrayMetadata(x) & " values-match=" & valueMatch & " categories-match=" & categoryMatch & " placeholder=" & HasPlaceholder(x) & " type=" & observedKind & " axis=" & axis & " order=" & order & " points=" & points
            If trace IsNot Nothing Then trace(metadata)
            If validate AndAlso Not valid Then
                Try : CoreServices.Logger.Warn(metadata) : Catch : End Try
                Throw New InvalidOperationException("Chart binding failed at " & phase & ", series " & (i+1) & "; category/value/type/order verification failed. Numeric output is retained.")
            End If
        Next
    End Sub

    'Excel can return boxed numeric SAFEARRAYs with arbitrary lower bounds, or
    'row/column vectors. Reject scalars, strings (including "="), and matrices.
    Friend Shared Function NumericArrayMatches(observed As Object,expected As Double()) As Boolean
        Dim vector=TryCast(observed,System.Array)
        If vector Is Nothing OrElse vector.Length<>expected.Length OrElse vector.Length=0 Then Return False
        If vector.Rank<>1 AndAlso Not (vector.Rank=2 AndAlso (vector.GetLength(0)=1 OrElse vector.GetLength(1)=1)) Then Return False
        Dim index=0
        For Each item As Object In vector
            If item Is Nothing Then Return False
            Select Case Type.GetTypeCode(item.GetType())
                Case TypeCode.Byte,TypeCode.SByte,TypeCode.Int16,TypeCode.UInt16,TypeCode.Int32,TypeCode.UInt32,TypeCode.Int64,TypeCode.UInt64,TypeCode.Single,TypeCode.Double,TypeCode.Decimal
                    Dim number=Convert.ToDouble(item,CultureInfo.InvariantCulture)
                    If Not IsFinite(number) OrElse number<>expected(index) Then Return False
                Case Else
                    Return False
            End Select
            index+=1
        Next
        Return True
    End Function

    Private Shared Function ArrayMetadata(value As Object) As String
        Dim a=TryCast(value,System.Array)
        If a Is Nothing Then Return If(value Is Nothing,"null",value.GetType().Name) & ":scalar"
        Return a.GetType().Name & ":rank" & a.Rank & ":length" & a.Length
    End Function
    Private Shared Function HasPlaceholder(value As Object) As Boolean
        If TypeOf value Is String Then Return DirectCast(value,String).Contains("=")
        Dim a=TryCast(value,System.Array)
        Return a IsNot Nothing AndAlso a.Cast(Of Object)().Any(Function(item) TypeOf item Is String AndAlso DirectCast(item,String).Contains("="))
    End Function
    Private Shared Function NativeBindingTrace() As Action(Of String)
        If Environment.GetEnvironmentVariable("BESHSTAT_CATEGORICAL_TRACE")<>"1" Then Return Nothing
        Return Sub(metadata)
                   Try : CoreServices.Logger.Warn(metadata) : Catch : End Try
               End Sub
    End Function
    Private Shared Sub BindingFailureTrace(phase As String)
        Try : CoreServices.Logger.Warn("categorical-binding failure phase=" & phase & "; owned incomplete chart cleanup requested; native visibility NOT_VERIFIED") : Catch : End Try
    End Sub

    Private Shared Sub ApplySeriesStyle(createdSeries As Object, seriesName As String, style As ResolvedSeriesStyle)
        With createdSeries
            .Name = seriesName
            .Format.Fill.Visible = True
            .Format.Fill.Solid()
            .Format.Fill.ForeColor.RGB = style.FillColor
            .Format.Fill.Transparency = style.FillTransparency
            .Format.Line.Visible = True
            .Format.Line.ForeColor.RGB = style.OutlineColor
            .Format.Line.Weight = style.OutlineWeight
            .Border.Color = style.OutlineColor
        End With
    End Sub

    Private Shared Sub DeleteAllSeries(seriesCollection As Object)
        Do While seriesCollection.Count > 0
            seriesCollection.Item(1).Delete()
        Loop
    End Sub

    Private Shared Sub ValidateAppearance(appearance As CategoricalHistogramAppearance)
        If appearance.SeriesColors Is Nothing OrElse appearance.SeriesColors.Length = 0 Then
            Throw New ArgumentException("SeriesColors must contain at least one color.", NameOf(appearance.SeriesColors))
        End If
        If appearance.GapWidth < 0 OrElse appearance.GapWidth > 500 Then
            Throw New ArgumentOutOfRangeException(NameOf(appearance.GapWidth), "GapWidth must be between 0 and 500.")
        End If
        If appearance.SeriesOverlap < -100 OrElse appearance.SeriesOverlap > 100 Then
            Throw New ArgumentOutOfRangeException(NameOf(appearance.SeriesOverlap), "SeriesOverlap must be between -100 and 100.")
        End If
        If Not IsFiniteFraction(appearance.FillTransparency) Then
            Throw New ArgumentOutOfRangeException(NameOf(appearance.FillTransparency), "Fill transparency must be between zero and one.")
        End If
        If Not IsFinitePositive(appearance.OutlineWeight) Then
            Throw New ArgumentOutOfRangeException(NameOf(appearance.OutlineWeight), "Outline weight must be finite and positive.")
        End If

        If appearance.SeriesOverrides IsNot Nothing Then
            For Each item As CategoricalHistogramSeriesAppearance In appearance.SeriesOverrides
                If item Is Nothing Then Continue For
                If item.FillTransparency.HasValue AndAlso Not IsFiniteFraction(item.FillTransparency.Value) Then
                    Throw New ArgumentOutOfRangeException(NameOf(item.FillTransparency), "Series fill transparency must be between zero and one.")
                End If
                If item.OutlineWeight.HasValue AndAlso Not IsFinitePositive(item.OutlineWeight.Value) Then
                    Throw New ArgumentOutOfRangeException(NameOf(item.OutlineWeight), "Series outline weight must be finite and positive.")
                End If
            Next
        End If
    End Sub

    Private Shared Function ResolveStyle(seriesName As String,
                                         seriesIndex As Integer,
                                         appearance As CategoricalHistogramAppearance) As ResolvedSeriesStyle
        Dim fillColor As Integer = appearance.SeriesColors(seriesIndex Mod appearance.SeriesColors.Length)
        Dim fillTransparency As Single = appearance.FillTransparency
        Dim outlineColor As Integer = If(appearance.OutlineColor.HasValue,
                                         appearance.OutlineColor.Value,
                                         fillColor)
        Dim outlineWeight As Single = appearance.OutlineWeight

        If appearance.SeriesOverrides IsNot Nothing Then
            For Each item As CategoricalHistogramSeriesAppearance In appearance.SeriesOverrides
                If item Is Nothing OrElse String.IsNullOrWhiteSpace(item.SeriesName) Then Continue For
                If String.Equals(item.SeriesName.Trim(), seriesName, StringComparison.CurrentCultureIgnoreCase) Then
                    If item.FillColor.HasValue Then fillColor = item.FillColor.Value
                    If item.FillTransparency.HasValue Then fillTransparency = item.FillTransparency.Value
                    If item.OutlineColor.HasValue Then outlineColor = item.OutlineColor.Value
                    If item.OutlineWeight.HasValue Then outlineWeight = item.OutlineWeight.Value
                    Exit For
                End If
            Next
        End If

        Return New ResolvedSeriesStyle With {
            .FillColor = fillColor,
            .FillTransparency = fillTransparency,
            .OutlineColor = outlineColor,
            .OutlineWeight = outlineWeight
        }
    End Function

    Private Shared Function IsFinite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared Function IsFinitePositive(value As Double) As Boolean
        Return IsFinite(value) AndAlso value > 0.0R
    End Function

    Private Shared Function IsFiniteFraction(value As Single) As Boolean
        Return Not Single.IsNaN(value) AndAlso Not Single.IsInfinity(value) AndAlso value >= 0.0F AndAlso value <= 1.0F
    End Function
End Class
