Option Explicit On
Option Strict Off
Imports BESHStatNG.Core.nonparametric
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.Office.Interop.Excel

''' <summary>Recording boundary shared by the actual Excel vector adapter and managed tests.</summary>
Public Interface IFriedmanPlotSurface
    Function Create(role As String, left As Double, top As Double, width As Double, height As Double, caption As String) As String
    Sub Draw(id As String, scene As FriedmanPlotScene)
    Function CreateBox(left As Double, top As Double, width As Double, height As Double) As String
    Sub Delete(id As String)
End Interface

Public NotInheritable Class FriedmanPlotRenderer
    Private Sub New()
    End Sub
    Public Shared Function StackTops(origin As Double, heights As Double()) As Double()
        Dim result(heights.Length - 1) As Double
        For i = 0 To heights.Length - 1
            If Double.IsNaN(heights(i)) OrElse Double.IsInfinity(heights(i)) OrElse heights(i) <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(heights))
            result(i) = origin
            origin += heights(i) + 24
        Next
        Return result
    End Function
    Friend Shared Function DescribeDrawings(prepared As FriedmanPreparation, box As graphics.BoxPlot) As NativeWorksheetDrawing()
        Dim result As New List(Of NativeWorksheetDrawing)
        For Each mean In {False, True}
            If Not If(mean, prepared.Options.MeanRank, prepared.Options.CriticalDifference) Then Continue For
            Dim role = If(mean, "mean-rank", "critical-difference")
            If prepared.Plots Is Nothing OrElse Not prepared.Plots.NativeAvailable Then
                result.Add(New NativeWorksheetDrawing("Friedman " & role, Nothing,
                    unavailableReason:=If(prepared.Plots?.NativeDiagnostic, "The retained data do not support the drawing.")))
                Continue For
            End If
            Dim scene = FriedmanPlotScene.Build(prepared.Plots, mean)
            Dim caption = prepared.Inference.MethodIdentifier & "; " & prepared.Plots.NativeDiagnostic
            result.Add(NativeWorksheetDrawing.AtAnchor("Friedman " & role, scene.Width, scene.Height,
                Sub(sheet, anchor, notice)
                    Dim surface As New FriedmanExcelSurface(sheet, Nothing, notice)
                    Dim id = surface.Create(role, CDbl(anchor.Left), CDbl(anchor.Top), scene.Width, scene.Height, caption)
                    Try
                        surface.Draw(id, scene)
                    Catch failure As Exception
                        Try
                            surface.Delete(id)
                        Catch cleanup As Exception
                            failure.Data("OwnedChartCleanupFailure") = cleanup
                        End Try
                        Throw
                    End Try
                End Sub))
        Next
        If box IsNot Nothing Then
            result.Add(NativeWorksheetDrawing.AtAnchor("Box plot", 720, 440,
                Sub(sheet, anchor, notice)
                    Dim surface As New FriedmanExcelSurface(sheet, box, notice)
                    surface.CreateBox(CDbl(anchor.Left), CDbl(anchor.Top), 720, 440)
                End Sub))
        End If
        Return result.ToArray()
    End Function

    Public Shared Function Render(prepared As FriedmanPreparation, left As Double, top As Double,
                                  surface As IFriedmanPlotSurface, box As Boolean,
                                  Optional cancellation As Func(Of Boolean) = Nothing,
                                  Optional writeSucceeded As Boolean = True, Optional overwriteAllowed As Boolean = True) As Integer
        If Not writeSucceeded OrElse Not overwriteAllowed Then Return 0
        If prepared Is Nothing Then Throw New ArgumentNullException(NameOf(prepared))
        If prepared.Plots Is Nothing OrElse Not prepared.Plots.NativeAvailable Then Return 0
        If Double.IsNaN(left) OrElse Double.IsInfinity(left) OrElse Double.IsNaN(top) OrElse Double.IsInfinity(top) Then Throw New ArgumentOutOfRangeException(NameOf(left))
        Dim owned As New List(Of String)
        Dim check As System.Action = Sub()
                                  If cancellation IsNot Nothing AndAlso cancellation() Then Throw New OperationCanceledException("Friedman chart creation cancelled.")
                              End Sub
        Try
            For Each mean As Boolean In New Boolean() {False, True}
                If If(mean, prepared.Options.MeanRank, prepared.Options.CriticalDifference) Then
                    check()
                    Dim scene = FriedmanPlotScene.Build(prepared.Plots, mean)
                    Dim id = surface.Create(If(mean, "mean-rank", "critical-difference"), left, top, scene.Width, scene.Height,
                        prepared.Inference.MethodIdentifier & "; " & prepared.Plots.NativeDiagnostic)
                    owned.Add(id)
                    surface.Draw(id, scene)
                    top += scene.Height + 24
                End If
            Next
            If box Then
                check()
                owned.Add(surface.CreateBox(left, top, 720, 440))
            End If
            check()
            Return owned.Count
        Catch
            For i = owned.Count - 1 To 0 Step -1
                Try
                    surface.Delete(owned(i))
                Catch
                    ' Preserve the original error; no pre-existing objects are enumerated/deleted.
                End Try
            Next
            Throw
        End Try
    End Function
End Class

''' <summary>Excel chart containers with measured vector overlays, following the
''' bullet/specialty overlay convention. Only this surface's creations are owned.</summary>
Public NotInheritable Class FriedmanExcelSurface
    Implements IFriedmanPlotSurface
    Private ReadOnly worksheet As Worksheet
    Private ReadOnly box As graphics.BoxPlot
    Private ReadOnly disclosure As String
    Private ReadOnly shapes As New Dictionary(Of String, Shape)
    Private ReadOnly order As New List(Of String)
    Private baseTop As Double
    Private reflowing As Boolean
    Private Shared ReadOnly overlays As New List(Of FriedmanPlotOverlay)
    Public Sub New(ws As Worksheet, optionalBox As graphics.BoxPlot)
        Me.New(ws, optionalBox, Nothing)
    End Sub
    Friend Sub New(ws As Worksheet, optionalBox As graphics.BoxPlot, disclosure As String)
        worksheet = ws : box = optionalBox : Me.disclosure = disclosure
    End Sub
    ''' <summary>Actual late-bound styling boundary, also executable with managed recording shapes.</summary>
    Friend Shared Sub ApplyPrimitiveAppearance(shape As Object, p As FriedmanPrimitive)
        If p.Kind = "text" Then
            shape.Line.Visible = 0 : shape.Fill.Visible = 0
            With shape.TextFrame2
                .MarginLeft = 0 : .MarginRight = 0 : .MarginTop = 0 : .MarginBottom = 0
                .WordWrap = 0
                .TextRange.Text = p.Text : .TextRange.Font.Name = FriedmanPublicationStyle.FontFamily
                .TextRange.Font.Size = FriedmanPublicationStyle.FontSize(p.Role)
                .TextRange.Font.Bold = If(FriedmanPublicationStyle.Bold(p.Role), -1, 0)
                .TextRange.Font.Fill.ForeColor.RGB = FriedmanPublicationStyle.TextColor(p.Role)
            End With
        Else
            If p.Kind = "circle" OrElse p.Kind = "diamond" Then shape.Fill.ForeColor.RGB = FriedmanPublicationStyle.Fill(p.Kind)
            shape.Line.ForeColor.RGB = FriedmanPublicationStyle.Stroke(p.Role)
            shape.Line.Weight = CSng(p.Weight)
            shape.Line.DashStyle = If(p.Dashed, 4, 1)
        End If
    End Sub
    Public Function Create(role As String, left As Double, top As Double, width As Double, height As Double, caption As String) As String Implements IFriedmanPlotSurface.Create
        Dim id = "BESH.Friedman52." & Guid.NewGuid().ToString("N") & "." & role
        Dim shape As Shape = Nothing
        Try
            shape = worksheet.Shapes.AddChart(XlChartType.xlXYScatter, left, top, width, height)
            shapes.Add(id, shape)
            If order.Count = 0 Then baseTop = top
            order.Add(id)
            shape.Name = id : shape.AlternativeText = role & "; " & caption
            If Not String.IsNullOrEmpty(disclosure) Then shape.AlternativeText &= " " & disclosure
            Dim chart As Chart = shape.Chart
            Dim series As SeriesCollection = CType(chart.SeriesCollection(), SeriesCollection)
            Do While series.Count > 0
                series.Item(1).Delete()
            Loop
            chart.HasTitle = False : chart.HasLegend = False
            chart.HasAxis(XlAxisType.xlCategory) = False : chart.HasAxis(XlAxisType.xlValue) = False
            chart.ChartArea.AutoScaleFont = False
            Dim chartArea As Object = chart.ChartArea, plotArea As Object = chart.PlotArea
            chartArea.Format.Fill.Visible = -1
            chartArea.Format.Fill.Solid()
            chartArea.Format.Fill.ForeColor.RGB = FriedmanPublicationStyle.Background
            chartArea.Format.Line.Visible = 0
            plotArea.Format.Fill.Visible = 0
            Return id
        Catch
            If shape IsNot Nothing Then
                Try
                    shape.Delete()
                Catch
                End Try
            End If
            shapes.Remove(id)
            order.Remove(id)
            Throw
        End Try
    End Function
    Public Sub Draw(id As String, scene As FriedmanPlotScene) Implements IFriedmanPlotSurface.Draw
        For i = overlays.Count - 1 To 0 Step -1
            If Not overlays(i).Alive Then overlays(i).Detach() : overlays.RemoveAt(i)
        Next
        Dim overlay As New FriedmanPlotOverlay(shapes(id).Chart, scene.SourceSpec, scene.MeanRankPlot, AddressOf Reflow)
        overlays.Add(overlay)
        Try
            overlay.Draw()
        Catch
            overlay.Detach() : overlays.Remove(overlay)
            Throw
        End Try
    End Sub
    Public Function CreateBox(left As Double, top As Double, width As Double, height As Double) As String Implements IFriedmanPlotSurface.CreateBox
        If box Is Nothing Then Throw New InvalidOperationException("Box output was not prepared.")
        Dim id = "BESH.Friedman52." & Guid.NewGuid().ToString("N") & ".box"
        box.SetWs = worksheet
        box.CallerOwnsCreatedStatisticalChart=True
        box.CreatedStatisticalChart = Sub(shape)
                                 shapes.Add(id, shape)
                                 order.Add(id)
                                 shape.Name = id
                                 shape.AlternativeText = "Friedman optional box plot"
                                 If Not String.IsNullOrEmpty(disclosure) Then shape.AlternativeText &= " " & disclosure
                                 shape.Left = left : shape.Top = top : shape.Width = width : shape.Height = height
                             End Sub
        Try
            box.AddBoxPlot()
            Return id
        Catch
            If shapes.ContainsKey(id) Then Delete(id)
            Throw
        Finally
            box.CreatedStatisticalChart = Nothing
            box.CallerOwnsCreatedStatisticalChart=False
        End Try
    End Function
    Public Sub Delete(id As String) Implements IFriedmanPlotSurface.Delete
        If Not shapes.ContainsKey(id) Then Return
        Dim chart As Chart = shapes(id).Chart
        For i = overlays.Count - 1 To 0 Step -1
            If overlays(i).Owns(chart) Then overlays(i).Detach() : overlays.RemoveAt(i)
        Next
        shapes(id).Delete()
        shapes.Remove(id)
        order.Remove(id)
    End Sub
    Private Sub Reflow()
        If reflowing Then Return
        reflowing = True
        Try
            For Each id In order.ToArray()
                Try
                    Dim height = shapes(id).Height
                Catch
                    ' A user may have deleted one of this run's containers.
                    shapes.Remove(id) : order.Remove(id)
                End Try
            Next
            Dim heights = order.Select(Function(id) CDbl(shapes(id).Height)).ToArray()
            Dim tops = FriedmanPlotRenderer.StackTops(baseTop, heights)
            For i = 0 To order.Count - 1
                shapes(order(i)).Top = tops(i)
            Next
        Finally
            reflowing = False
        End Try
    End Sub

    Private NotInheritable Class FriedmanPlotOverlay
        Private WithEvents chart As Chart
        Private ReadOnly spec As FriedmanPlotSpec
        Private ReadOnly mean As Boolean
        Private drawing As Boolean
        Private ReadOnly afterResize As System.Action
        Public Sub New(value As Chart, source As FriedmanPlotSpec, meanRank As Boolean, reflow As System.Action)
            chart = value : spec = source : mean = meanRank
            afterResize = reflow
        End Sub
        Public ReadOnly Property Alive As Boolean
            Get
                If chart Is Nothing Then Return False
                Try
                    Dim name = chart.Name
                    Return True
                Catch
                    Return False
                End Try
            End Get
        End Property
        Public Function Owns(value As Chart) As Boolean
            Return Object.ReferenceEquals(chart, value)
        End Function
        Public Sub Detach()
            chart = Nothing
        End Sub
        Public Sub Draw()
            If chart Is Nothing OrElse drawing Then Return
            drawing = True
            Try
                Dim parent As ChartObject = CType(chart.Parent, ChartObject)
                parent.Width = Math.Ceiling(Math.Max(CDbl(parent.Width), FriedmanPlotScene.MinimumWidth(spec)))
                parent.Height = Math.Ceiling(Math.Max(CDbl(parent.Height), FriedmanPlotScene.MinimumHeight(spec)))
                Dim scene = FriedmanPlotScene.Build(spec, mean, CDbl(parent.Width), CDbl(parent.Height))
                Dim chartObject As Object = chart, chartShapes As Object = chartObject.Shapes
                For i = chartShapes.Count To 1 Step -1
                    If CStr(chartShapes.Item(i).Name).StartsWith("Friedman52.", StringComparison.Ordinal) Then chartShapes.Item(i).Delete()
                Next
                For Each p In scene.Primitives
                    Dim shape As Object
                    If p.Kind = "text" Then
                        ' Stable Office enum values through late binding, as in BulletChartExcel.
                        shape = chartShapes.AddTextbox(1, CSng(p.X), CSng(p.Y), CSng(p.X2), CSng(p.Y2))
                    ElseIf p.Kind = "circle" OrElse p.Kind = "diamond" Then
                        Dim radius = CSng(FriedmanPublicationStyle.Radius(p.Kind))
                        shape = chartShapes.AddShape(If(p.Kind = "diamond", 4, 9), CSng(p.X) - radius, CSng(p.Y) - radius, 2 * radius, 2 * radius)
                    Else
                        shape = chartShapes.AddLine(CSng(p.X), CSng(p.Y), CSng(p.X2), CSng(p.Y2))
                    End If
                    ApplyPrimitiveAppearance(shape, p)
                    shape.Name = "Friedman52." & p.Id
                    shape.AlternativeText = p.Role & "; id=" & p.Id & "; " & p.Text & "; source=" & spec.SourceIdentity
                Next
                chart.Refresh()
            Finally
                drawing = False
            End Try
        End Sub
        Private Sub Resized() Handles chart.Resize
            If drawing Then Return
            Try
                Draw()
                afterResize()
            Catch
                ' Same transient-close/resize behavior as existing specialty overlays.
                ' Explicit initial rendering errors propagate through the owning transaction.
            End Try
        End Sub
    End Class
End Class
