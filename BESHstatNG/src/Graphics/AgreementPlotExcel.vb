Option Explicit On
Option Strict Off
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Excel.Common
Imports System
Imports System.Collections.Generic
Imports System.Runtime.CompilerServices
Imports System.Linq
Imports Microsoft.Office.Interop.Excel

''' <summary>Windows projection of stored agreement results; owns only the allocated plot shape.</summary>
Public Module AgreementPlotExcelCompatibility
    Friend Sub AddPreparedPlot(payload As AgreementPlotPayload, ws As Worksheet,
                               Optional bounds As OutputRectangle = Nothing, Optional disclosure As String = Nothing)
        If payload Is Nothing Then Throw New ArgumentNullException(NameOf(payload))
        If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
        If payload.Availability <> AgreementPlotAvailability.Available Then Throw New InvalidOperationException(payload.Reason)
        Dim observed = payload.Series(0)
        Dim shape As Shape = Nothing, chart As Chart = Nothing
        RenderOwnedReferences(Function()
            chart = graphics.GeneralScatterPlotOwned(observed.XValues.ToArray(), observed.YValues.ToArray(),
                payload.YLabel, payload.XLabel, ws, shape, payload.Title)
            Return shape
        End Function, Sub(owned)
                          If bounds IsNot Nothing Then
                              Dim area = ws.Range(ws.Cells(bounds.StartRow, bounds.StartColumn), ws.Cells(bounds.EndRow, bounds.EndColumn))
                              owned.Left = area.Left : owned.Top = area.Top
                              owned.Width = area.Width : owned.Height = area.Height
                          End If
                          DrawPreparedPlot(chart, payload,
                              Sub(value) owned.AlternativeText = If(String.IsNullOrEmpty(disclosure), value, value & " " & disclosure))
                      End Sub, Sub(owned) owned.Delete())
    End Sub

    Friend Sub DrawPreparedPlot(chart As Object, payload As AgreementPlotPayload, assignDescription As Action(Of String))
        If payload.Availability <> AgreementPlotAvailability.Available Then Throw New InvalidOperationException(payload.Reason)
        Dim references = payload.Series.Skip(1).Select(Function(series) New AgreementPlotSeries(series.Name,
            series.XValues.ToArray(), series.YValues.ToArray())).ToArray()
        Dim title = payload.Title
        Select Case payload.Method
            Case AgreementMethod.PassingBablok, AgreementMethod.Deming
                AddRegressionReferences(chart, references)
            Case AgreementMethod.BlandAltman
                For index = 0 To 2
                    AddReferenceSeries(chart, references(index), If(index = 0, RGB(31,119,180), RGB(214,39,40)), 1.5, False, True)
                Next
                If references.Length > 3 Then
                    chart.SeriesCollection.NewSeries()
                    With chart.SeriesCollection(chart.SeriesCollection.Count)
                        .XValues = references(3).XValues : .Values = references(3).YValues : .Name = references(3).Name
                        .MarkerStyle = XlMarkerStyle.xlMarkerStyleDiamond : .MarkerSize = 7 : .Format.Line.Visible = False
                    End With
                End If
                title &= vbLf & "Bias and limits of agreement; not confidence intervals"
            Case AgreementMethod.LinConcordance
                For Each axis In {XlAxisType.xlCategory, XlAxisType.xlValue}
                    chart.Axes(axis).MinimumScale = payload.CommonMinimum.Value
                    chart.Axes(axis).MaximumScale = payload.CommonMaximum.Value
                Next
                chart.SeriesCollection.NewSeries()
                With chart.SeriesCollection(chart.SeriesCollection.Count)
                    .Name = references(0).Name : .XValues = references(0).XValues : .Values = references(0).YValues
                    .MarkerStyle = XlMarkerStyle.xlMarkerStyleNone : .Format.Line.Visible = True
                End With
            Case Else
                Throw New ArgumentException("The selected agreement family has no chart.", NameOf(payload))
        End Select
        ApplyTitles(chart, title, payload.XLabel, payload.YLabel)
        ApplyReferenceSemantics(chart, 2, references.Select(Function(line) line.Name), payload.AccessibleDescription, assignDescription)
    End Sub

    <Extension()>
    Public Sub AddPlot(analysis As Global.BESHStatNG.Core.Agreement.PassinbBablok, ws As Worksheet)
        If analysis Is Nothing Then Throw New ArgumentNullException(NameOf(analysis))
        If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
        Dim data = analysis.GetPlotData()
        Dim references = AgreementPlotPolicy.Regression(data.MinX,data.MaxX,data.Intercept,data.Slope)
        Dim shape As Shape = Nothing, chart As Chart = Nothing
        RenderOwnedReferences(Function()
            chart = graphics.GeneralScatterPlotOwned(data.XValues,data.YValues,data.YName,data.XName,ws,shape,data.Title)
            Return shape
        End Function,Sub(owned)
            AddRegressionReferences(chart,references)
            ApplyTitles(chart,AgreementPlotPolicy.DisplayTitle(data.Title,"Passing-Bablok regression"),data.XName,data.YName)
            ApplyReferenceSemantics(chart,2,references.Select(Function(line) line.Name),AgreementPlotPolicy.DescribeRegression(data.Title,data.XName,data.YName),Sub(value) owned.AlternativeText=value)
        End Sub,Sub(owned) owned.Delete())
    End Sub

    <Extension()>
    Public Sub AddPlot(analysis As Global.BESHStatNG.Core.Agreement.BlandAltmanAgreement, ws As Worksheet)
        If analysis Is Nothing Then Throw New ArgumentNullException(NameOf(analysis))
        If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
        Dim data = analysis.GetPlotData()
        Dim references = AgreementPlotPolicy.Bland(data.XValues,data.Bias,data.LowerLoA,data.UpperLoA,data.ShowSubjectMeans,data.SubjectMeanX,data.SubjectMeanY)
        Dim description = AgreementPlotPolicy.DescribeBland(data.Title,data.XLabel,data.YLabel,analysis.Result)
        Dim shape As Shape = Nothing, chart As Chart = Nothing
        RenderOwnedReferences(Function()
            chart = graphics.GeneralScatterPlotOwned(data.XValues,data.YValues,data.YLabel,data.XLabel,ws,shape,data.Title)
            Return shape
        End Function,Sub(owned)
            For index=0 To 2
                AddReferenceSeries(chart,references(index),If(index=0,RGB(31,119,180),RGB(214,39,40)),1.5,False,True)
            Next
            If references.Count>3 Then
                chart.SeriesCollection.NewSeries()
                With chart.SeriesCollection(chart.SeriesCollection.Count)
                    .XValues=references(3).XValues : .Values=references(3).YValues : .Name=references(3).Name
                    .MarkerStyle=XlMarkerStyle.xlMarkerStyleDiamond : .MarkerSize=7 : .Format.Line.Visible=False
                End With
            End If
            ApplyTitles(chart,AgreementPlotPolicy.DisplayTitle(data.Title,"Bland-Altman agreement") & vbLf & "Bias and limits of agreement; not confidence intervals",data.XLabel,data.YLabel)
            ApplyReferenceSemantics(chart,2,references.Select(Function(line) line.Name),description,Sub(value) owned.AlternativeText=value)
        End Sub,Sub(owned) owned.Delete())
    End Sub

    <Extension()>
    Public Function AddPlot(analysis As Global.BESHStatNG.Core.Agreement.LinConcordanceCorrelation, ws As Worksheet,
                            Optional chartTitle As String="Lin concordance plot") As Chart
        If analysis Is Nothing Then Throw New ArgumentNullException(NameOf(analysis))
        If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
        Dim data=analysis.GetPlotData(AgreementPlotPolicy.DisplayTitle(chartTitle,"Lin concordance plot")), references=AgreementPlotPolicy.Identity(data.MinValue,data.MaxValue)
        Dim shape As Shape=Nothing, chart As Chart=Nothing
        RenderOwnedReferences(Function()
            chart=graphics.GeneralScatterPlotOwned(data.XValues,data.YValues,data.YName,data.XName,ws,shape,data.Title)
            Return shape
        End Function,Sub(owned)
            chart.Axes(XlAxisType.xlCategory).MinimumScale=data.MinValue
            chart.Axes(XlAxisType.xlCategory).MaximumScale=data.MaxValue
            chart.Axes(XlAxisType.xlValue).MinimumScale=data.MinValue
            chart.Axes(XlAxisType.xlValue).MaximumScale=data.MaxValue
            chart.SeriesCollection.NewSeries()
            With chart.SeriesCollection(chart.SeriesCollection.Count)
                .Name=references(0).Name : .XValues=references(0).XValues : .Values=references(0).YValues
                .MarkerStyle=XlMarkerStyle.xlMarkerStyleNone : .Format.Line.Visible=True
            End With
            ApplyTitles(chart,data.Title,data.XName,data.YName)
            ApplyReferenceSemantics(chart,2,references.Select(Function(line) line.Name),AgreementPlotPolicy.DescribeIdentity(data.Title,data.XName,data.YName),Sub(value) owned.AlternativeText=value)
        End Sub,Sub(owned) owned.Delete())
        Return chart
    End Function

    <Extension()>
    Public Sub AddPlot(analysis As Global.BESHStatNG.Core.Agreement.WeightedDemingRegression, ws As Worksheet)
        If analysis Is Nothing Then Throw New ArgumentNullException(NameOf(analysis))
        If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
        Dim data=analysis.GetPlotData(),references=AgreementPlotPolicy.Regression(data.MinX,data.MaxX,data.Intercept,data.Slope)
        Dim shape As Shape=Nothing,chart As Chart=Nothing
        RenderOwnedReferences(Function()
            chart=graphics.GeneralScatterPlotOwned(data.XValues,data.YValues,data.YName,data.XName,ws,shape,data.Title)
            Return shape
        End Function,Sub(owned)
            AddRegressionReferences(chart,references)
            ApplyTitles(chart,AgreementPlotPolicy.DisplayTitle(data.Title,"Deming regression"),data.XName,data.YName)
            ApplyReferenceSemantics(chart,2,references.Select(Function(line) line.Name),AgreementPlotPolicy.DescribeRegression(data.Title,data.XName,data.YName),Sub(value) owned.AlternativeText=value)
        End Sub,Sub(owned) owned.Delete())
    End Sub

    'Reapply required captions after actual series binding. The initialization
    'helper preserves legacy cosmetic fault handling; these semantic setters must
    'propagate a failure through this adapter's owned rollback instead of succeeding
    'with an absent title or quantity label.
    Friend Sub ApplyTitles(chart As Object,title As String,xQuantity As String,yQuantity As String)
        chart.HasTitle=True
        chart.ChartTitle.Text=title
        With chart.Axes(XlAxisType.xlCategory,XlAxisGroup.xlPrimary)
            .HasTitle=True : .AxisTitle.Text=xQuantity
        End With
        With chart.Axes(XlAxisType.xlValue,XlAxisGroup.xlPrimary)
            .HasTitle=True : .AxisTitle.Text=yQuantity
        End With
    End Sub

    Friend Sub AddRegressionReferences(chart As Object,references As IReadOnlyList(Of AgreementPlotSeries))
        AddReferenceSeries(chart,references(0),RGB(255,0,0),1.5,False)
        AddReferenceSeries(chart,references(1),RGB(0,0,255),0.5,True)
    End Sub

    Friend Sub AddReferenceSeries(chart As Object,line As AgreementPlotSeries,color As Integer,weight As Double,dashed As Boolean,Optional formatColor As Boolean=False)
        chart.SeriesCollection.NewSeries()
        With chart.SeriesCollection(chart.SeriesCollection.Count)
            .XValues=line.XValues : .Values=line.YValues : .Name=line.Name
            .MarkerStyle=XlMarkerStyle.xlMarkerStyleNone
            If formatColor Then
                .Format.Line.ForeColor.RGB=color
            Else
                .Border.Color=color
            End If
            .Format.Line.Visible=True : .Format.Line.Weight=weight
            If dashed Then .Format.Line.DashStyle=4
        End With
    End Sub

    'Executed by the actual adapters as well as managed recording charts.
    Friend Sub ApplyReferenceSemantics(chart As Object,firstReference As Integer,names As IEnumerable(Of String),description As String,assignDescription As Action(Of String))
        Dim index=firstReference
        For Each name In names
            chart.SeriesCollection(index).Name=AgreementPlotPolicy.ReferenceLabel(name)
            index+=1
        Next
        chart.HasLegend=True
        ChartAccessibility.Apply(description,assignDescription)
    End Sub

    Friend Function RenderOwnedReferences(Of TOwned As Class)(allocate As Func(Of TOwned),draw As Action(Of TOwned),discard As Action(Of TOwned)) As TOwned
        If allocate Is Nothing OrElse draw Is Nothing OrElse discard Is Nothing Then Throw New ArgumentNullException(NameOf(allocate))
        Dim owned As TOwned=Nothing
        Try
            owned=allocate()
            If owned Is Nothing Then Throw New InvalidOperationException("Chart allocation returned no owned shape.")
            draw(owned)
            Return owned
        Catch failure As Exception
            If owned IsNot Nothing Then
                Try
                    discard(owned)
                Catch cleanup As Exception
                    failure.Data("OwnedChartCleanupFailure")=cleanup
                    If Not TypeOf failure Is OperationCanceledException AndAlso Not TypeOf failure Is DocumentLifecycleException Then
                        Throw New AggregateException("Reference chart creation failed and its owned shape could not be deleted.",failure,cleanup)
                    End If
                End Try
            End If
            Throw
        End Try
    End Function
End Module
