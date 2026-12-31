Option Explicit On
Option Strict Off
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports System
Imports System.Linq
Imports Microsoft.Office.Interop.Excel
Imports BESHStatNG.Excel.Common

Namespace graphics
    'Standard Excel marker-only category chart, with two ordinary line series.
    'The neutral spec contains every value; this host never computes variances.
    Public NotInheritable Class CochranVarianceExcel
        Private Sub New()
        End Sub
        Public Shared Function AddPlot(ws As Worksheet,spec As CochranVarianceSpec,left As Double,top As Double,Optional cancellation As Func(Of Boolean)=Nothing) As Chart
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            Return CType(Render(spec,left,top,Function() ws.Shapes.AddChart(),cancellation),Chart)
        End Function
        Friend Shared Function Render(spec As CochranVarianceSpec,left As Double,top As Double,create As Func(Of Object),Optional cancellation As Func(Of Boolean)=Nothing) As Object
            If spec Is Nothing OrElse Not spec.Available Then Throw New ArgumentException("An available Cochran variance spec is required.")
            If Double.IsNaN(left) OrElse Double.IsInfinity(left) OrElse Double.IsNaN(top) OrElse Double.IsInfinity(top) OrElse Math.Abs(left)>Single.MaxValue OrElse Math.Abs(top)>Single.MaxValue Then Throw New ArgumentException("Finite representable chart position required.")
            Dim checkpoint As System.Action=Sub()
                                                If cancellation IsNot Nothing AndAlso cancellation() Then Throw New OperationCanceledException()
                                            End Sub
            Dim shape As Object=Nothing
            Try
                checkpoint() : shape=create() : checkpoint()
                shape.Left=CSng(left) : shape.Top=CSng(top) : shape.Width=CSng(spec.Width) : shape.Height=CSng(spec.Height)
                Dim chart As Object=shape.Chart
                chart.ChartType=XlChartType.xlLineMarkers
                Do Until chart.SeriesCollection.Count=0 : chart.SeriesCollection(1).Delete() : Loop
                chart.SeriesCollection.NewSeries()
                Dim points As Object=chart.SeriesCollection(1)
                points.Name="Sample variance (square=max; diamond=flagged)"
                points.XValues=spec.Labels.ToArray() : points.Values=spec.Source.Groups.Select(Function(g) g.Variance).ToArray()
                points.ChartType=XlChartType.xlLineMarkers
                points.MarkerStyle=XlMarkerStyle.xlMarkerStyleCircle : points.MarkerSize=7
                points.MarkerForegroundColor=RGB(31,78,121) : points.MarkerBackgroundColor=RGB(31,78,121)
                points.Format.Line.Visible=False 'Never join the variance points.
                For i=0 To spec.Source.Groups.Count-1
                    Dim row=spec.Source.Groups(i)
                    If Not row.IsObservedMaximum Then Continue For
                    Dim point As Object=points.Points(i+1)
                    point.MarkerStyle=If(row.IsFlagged,XlMarkerStyle.xlMarkerStyleDiamond,XlMarkerStyle.xlMarkerStyleSquare)
                    point.MarkerSize=9
                    point.MarkerForegroundColor=If(row.IsFlagged,RGB(192,0,0),RGB(31,78,121))
                    point.MarkerBackgroundColor=point.MarkerForegroundColor
                    point.HasDataLabel=True : point.DataLabel.Text=If(row.IsFlagged,"FLAG","max") : point.DataLabel.Position=0
                Next
                checkpoint()
                For role=0 To 1
                    chart.SeriesCollection.NewSeries()
                    Dim series As Object=chart.SeriesCollection(role+2)
                    series.Name=If(role=0,"Overall sample variance (N-1; descriptive)",spec.CriticalLabel)
                    series.XValues=spec.Labels.ToArray()
                    series.Values=Enumerable.Repeat(If(role=0,spec.Source.OverallVariance,spec.Source.CriticalVariance),spec.Source.GroupCount).ToArray()
                    series.ChartType=XlChartType.xlLine : series.MarkerStyle=XlMarkerStyle.xlMarkerStyleNone
                    series.Format.Line.Visible=True : series.Format.Line.Weight=1.25F
                    series.Format.Line.DashStyle=If(role=0,1,4)
                    series.Format.Line.ForeColor.RGB=If(role=0,RGB(136,136,136),RGB(176,96,32))
                Next
                With chart.Axes(XlAxisType.xlCategory,XlAxisGroup.xlPrimary)
                    .HasTitle=True : .AxisTitle.Text="Group / batch [identity]"
                    .CategoryType=2 : .TickLabelSpacing=1 : .TickMarkSpacing=1
                    .TickLabelPosition=XlTickLabelPosition.xlTickLabelPositionLow
                    .MajorTickMark=XlTickMark.xlTickMarkOutside
                    .TickLabels.Font.Size=9
                End With
                With chart.Axes(XlAxisType.xlValue,XlAxisGroup.xlPrimary)
                    .MinimumScale=0 : .MaximumScale=spec.Scale.Max : .MajorUnit=spec.Scale.Scale
                    .CrossesAt=0 : .HasTitle=True : .AxisTitle.Text="Sample variance (original squared units)"
                End With
                chart.HasLegend=True : chart.Legend.Position=XlLegendPosition.xlLegendPositionBottom
                chart.HasTitle=True : chart.ChartTitle.Text=spec.Title : chart.ChartTitle.Font.Size=12
                ChartAccessibility.Apply(spec.AccessibleDescription(),Sub(value) shape.AlternativeText=value)
                checkpoint() : chart.Refresh() : checkpoint()
                Return chart
            Catch
                If shape IsNot Nothing Then
                    Try
                        shape.Delete()
                    Catch
                    End Try
                End If
                Throw
            End Try
        End Function
    End Class
End Namespace
