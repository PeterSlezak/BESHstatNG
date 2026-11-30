Option Explicit On
Option Strict Off
Imports BESHStatNG.Core.parametric
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.Office.Interop.Excel

Public Interface IDunnettPlotSurface55
    Function Create(left As Double, top As Double, width As Double, height As Double) As String
    Sub Draw(id As String, scene As DunnettPlotScene55)
    Sub Delete(id As String)
End Interface

''' <summary>Retained vector compatibility support. Windows ANOVA now uses
''' MultipleComparisonPlotExcel's standard MCP pipeline; it never creates this overlay.</summary>
Public NotInheritable Class DunnettPlotRenderer55
    Private Sub New()
    End Sub
    Public Shared Function NextTop(reportBottom As Double, ParamArray earlierBottoms As Double()) As Double
        If Not Global.BESHStatNG.Core.parametric.Dunnett53.Finite(reportBottom) OrElse earlierBottoms.Any(Function(v) Not Global.BESHStatNG.Core.parametric.Dunnett53.Finite(v)) Then Throw New ArgumentException("Finite placement bounds are required.")
        Dim result=Math.Max(reportBottom,If(earlierBottoms.Length=0,reportBottom,earlierBottoms.Max()))+24
        If Not Global.BESHStatNG.Core.parametric.Dunnett53.Finite(result) Then Throw New ArgumentException("Chart placement is not representable.")
        Return result
    End Function
    Public Shared Function Render(scene As DunnettPlotScene55, left As Double, top As Double, surface As IDunnettPlotSurface55,
                                  Optional cancellation As Func(Of Boolean)=Nothing, Optional writeSucceeded As Boolean=True,
                                  Optional overwriteAllowed As Boolean=True) As Integer
        If Not writeSucceeded OrElse Not overwriteAllowed Then Return 0
        If scene Is Nothing OrElse Not scene.Available Then Return 0
        If surface Is Nothing Then Throw New ArgumentNullException(NameOf(surface))
        If Not Global.BESHStatNG.Core.parametric.Dunnett53.Finite(left) OrElse Not Global.BESHStatNG.Core.parametric.Dunnett53.Finite(top) OrElse left<0 OrElse top<0 Then Throw New ArgumentException("Finite nonnegative placement is required.")
        Dim owned As String=Nothing
        Dim check As System.Action=Sub()
                                If cancellation IsNot Nothing AndAlso cancellation() Then Throw New OperationCanceledException("Dunnett chart creation cancelled.")
                            End Sub
        Try
            check()
            owned=surface.Create(left,top,scene.Width,scene.Height)
            check()
            surface.Draw(owned,scene)
            check()
            Return 1
        Catch
            If owned IsNot Nothing Then
                Try
                    surface.Delete(owned)
                Catch
                    'Only the newly owned chart is eligible. Preserve the originating error.
                End Try
            End If
            Throw
        End Try
    End Function
End Class

''' <summary>Owned chart container and measured vector overlays, as in accepted specialty charts.
''' Resize redraws only Dunnett55 primitives inside this instance's created container.</summary>
Public NotInheritable Class DunnettExcelSurface55
    Implements IDunnettPlotSurface55
    Private ReadOnly worksheet As Worksheet
    Private ReadOnly created As New Dictionary(Of String,Shape)
    Private Shared ReadOnly overlays As New List(Of Overlay55)
    Public Sub New(ws As Worksheet)
        If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
        worksheet=ws
    End Sub
    Public Function Create(left As Double, top As Double, width As Double, height As Double) As String Implements IDunnettPlotSurface55.Create
        Dim shape As Shape=Nothing, id="BESH.Dunnett55." & Guid.NewGuid().ToString("N")
        Try
            shape=worksheet.Shapes.AddChart(XlChartType.xlXYScatter,left,top,width,height)
            shape.Name=id : shape.AlternativeText="Two-sided single-step Dunnett simultaneous confidence intervals; treatment minus control."
            Dim chart As Chart=shape.Chart, series As SeriesCollection=CType(chart.SeriesCollection(),SeriesCollection)
            While series.Count>0
                series.Item(1).Delete()
            End While
            chart.HasTitle=False : chart.HasLegend=False
            chart.HasAxis(XlAxisType.xlCategory)=False : chart.HasAxis(XlAxisType.xlValue)=False
            chart.ChartArea.AutoScaleFont=False
            Dim chartArea As Object=chart.ChartArea, plotArea As Object=chart.PlotArea
            chartArea.Format.Fill.Visible=-1
            chartArea.Format.Fill.Solid()
            chartArea.Format.Fill.ForeColor.RGB=&HFFFFFF
            chartArea.Format.Line.Visible=0
            plotArea.Format.Fill.Visible=0
            created.Add(id,shape)
            Return id
        Catch
            If shape IsNot Nothing Then
                Try
                    shape.Delete()
                Catch
                End Try
            End If
            created.Remove(id)
            Throw
        End Try
    End Function
    Public Sub Draw(id As String, scene As DunnettPlotScene55) Implements IDunnettPlotSurface55.Draw
        For i=overlays.Count-1 To 0 Step -1
            If Not overlays(i).Alive Then overlays(i).Detach() : overlays.RemoveAt(i)
        Next
        Dim overlay As New Overlay55(created(id).Chart,scene)
        overlays.Add(overlay)
        Try
            overlay.Draw()
        Catch
            overlay.Detach() : overlays.Remove(overlay)
            Throw
        End Try
    End Sub
    Public Sub Delete(id As String) Implements IDunnettPlotSurface55.Delete
        If Not created.ContainsKey(id) Then Return
        Dim chart As Chart=created(id).Chart
        For i=overlays.Count-1 To 0 Step -1
            If overlays(i).Owns(chart) Then overlays(i).Detach() : overlays.RemoveAt(i)
        Next
        created(id).Delete() : created.Remove(id)
    End Sub
    ''' <summary>Actual primitive commands and styling, also exercised on managed recording shapes.</summary>
    Friend Shared Sub DrawPrimitive55(shapes As Object, p As DunnettPrimitive55)
        Dim shape As Object
        If p.Kind="text" Then
            shape=shapes.AddTextbox(1,CSng(p.X),CSng(p.Y),CSng(p.X2),CSng(p.Y2))
            shape.Line.Visible=0 : shape.Fill.Visible=0
            With shape.TextFrame2
                .MarginLeft=0 : .MarginRight=0 : .MarginTop=0 : .MarginBottom=0 : .WordWrap=0
                .TextRange.ParagraphFormat.Alignment=If(p.CenterText,2,1)
                .TextRange.Text=p.Text : .TextRange.Font.Name="Arial" : .TextRange.Font.Size=p.FontSize
                .TextRange.Font.Bold=If(p.Role="title",-1,0) : .TextRange.Font.Fill.ForeColor.RGB=&H473424
            End With
        Else
            If p.Kind="circle" OrElse p.Kind="square" Then
                shape=shapes.AddShape(If(p.Kind="square",1,9),CSng(p.X-5),CSng(p.Y-5),10.0F,10.0F)
                shape.Fill.Visible=-1 : shape.Fill.ForeColor.RGB=If(p.Filled,&H473424,&HFFFFFF)
            Else
                shape=shapes.AddLine(CSng(p.X),CSng(p.Y),CSng(p.X2),CSng(p.Y2))
            End If
            shape.Line.Visible=-1
            shape.Line.ForeColor.RGB=System.Drawing.ColorTranslator.ToOle(System.Drawing.ColorTranslator.FromHtml(p.Stroke))
            shape.Line.Weight=CSng(p.Weight) : shape.Line.DashStyle=If(p.Dashed,4,1)
        End If
        shape.Name="Dunnett55." & p.Id
        shape.AlternativeText=p.Role & "; " & p.Text
    End Sub
    Private NotInheritable Class Overlay55
        Private WithEvents chart As Chart
        Private ReadOnly original As DunnettPlotScene55
        Private drawing As Boolean
        Public Sub New(value As Chart, scene As DunnettPlotScene55)
            chart=value : original=scene
        End Sub
        Public ReadOnly Property Alive As Boolean
            Get
                If chart Is Nothing Then Return False
                Try
                    Dim name=chart.Name : Return True
                Catch
                    Return False
                End Try
            End Get
        End Property
        Public Function Owns(value As Chart) As Boolean
            Return Object.ReferenceEquals(chart,value)
        End Function
        Public Sub Detach()
            chart=Nothing
        End Sub
        Public Sub Draw()
            If chart Is Nothing OrElse drawing Then Return
            drawing=True
            Try
                Dim parent As ChartObject=CType(chart.Parent,ChartObject)
                parent.Width=Math.Ceiling(Math.Max(CDbl(parent.Width),original.Width))
                parent.Height=Math.Ceiling(Math.Max(CDbl(parent.Height),original.Height))
                Dim scene=DunnettPlotScene55.Build(original.Source,CDbl(parent.Width),CDbl(parent.Height))
                If Not scene.Available Then Throw New InvalidOperationException(scene.Diagnostic)
                Dim chartObject As Object=chart, shapes As Object=chartObject.Shapes
                For i=shapes.Count To 1 Step -1
                    If CStr(shapes.Item(i).Name).StartsWith("Dunnett55.",StringComparison.Ordinal) Then shapes.Item(i).Delete()
                Next
                For Each p In scene.Primitives
                    DrawPrimitive55(shapes,p)
                Next
                chart.Refresh()
            Finally
                drawing=False
            End Try
        End Sub
        Private Sub Resized() Handles chart.Resize
            If drawing Then Return
            Try
                Draw()
            Catch
                'Transient close/resize follows existing overlay policy. Initial drawing errors propagate.
            End Try
        End Sub
    End Class
End Class
