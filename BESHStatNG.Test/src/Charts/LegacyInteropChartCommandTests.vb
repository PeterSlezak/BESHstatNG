Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Collections
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.Remoting.Messaging
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Core.survival
Imports BESHStatNG.Excel.Common
Imports FrozenMultivariateChart
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel=Microsoft.Office.Interop.Excel

<TestClass><DoNotParallelize>
Public Class LegacyInteropChartCommandTests
    'Reuse the managed interop proxy, adding only recording of methods with Object returns.
    Friend NotInheritable Class SeriesRecord
        Friend Name As String
        Friend X As Array
        Friend Y As Array
        Friend Marker As Integer
        Friend Dash As Integer
        Friend HasDataLabels As Boolean?
        Friend ReadOnly Labels As New Dictionary(Of Integer,String)
    End Class

    Friend NotInheritable Class NativeCommands
        Friend ReadOnly Series As New List(Of SeriesRecord)
        Friend ReadOnly Titles As New List(Of String)
        Friend ReadOnly AxisTitles As New List(Of String)
        Friend ReadOnly AxisTitleValues As New Dictionary(Of Integer,String)
        Friend ReadOnly Events As New List(Of String)
        Friend ReadOnly AxisValues As New Dictionary(Of String,Double)
        Friend ClampFirstPcaYExpansion As Boolean
        Friend ReadOnly TitleVisibility As New List(Of Boolean)
        Friend Description As String
        Friend AlternativeWrites As Integer
        Friend Allocations As Integer
        Friend Deletes As Integer
        Friend LegendDeletes As Integer
        Friend FailAlternativeText As Boolean
        Friend FailLabelMember As String
        Friend LabelSetterAttempts As Integer
        Friend ObserveCommand As Action(Of Type,IMethodCallMessage)
        Friend FailNewSeriesAt As Integer
        Friend FailValuesSeriesOrdinal As Integer
        Friend NewSeriesAttempts As Integer
        Friend ReadOnly SeriesLookups As New List(Of Integer)
        Friend ReadOnly EnumeratedSeriesOrdinals As New List(Of Integer)
        Friend ReadOnly NamedSeriesOrdinals As New List(Of Integer)
        Friend InsidePlotArea As Double()
        Friend ReadOnly PlotAreaWrites As New Dictionary(Of String, Double)
        Private ReadOnly cache As New Dictionary(Of String,Object)

        Friend Function Native(Of T As Class)() As T
            Return DirectCast(Proxy(GetType(T),0,0),T)
        End Function
        Private Function Proxy(kind As Type,seriesOrdinal As Integer,point As Integer) As Object
            'Kite's existing Object-typed background helper late-binds Chart itself.
            'Retain the full installed interface metadata on that managed proxy too.
            If kind Is GetType(InteropExcel.Chart) Then kind=FullNativeInterface(kind)
            Dim key=kind.FullName & "|" & seriesOrdinal & "|" & point,value As Object=Nothing
            If cache.TryGetValue(key,value) Then Return value
            Dim state As New ChartDistributionAccessibilityTests.QqState
            state.CallHandler=Function(t,callInfo) Dispatch(t,callInfo,seriesOrdinal,point)
            value=New ChartDistributionAccessibilityTests.QqProxy(kind,state).GetTransparentProxy()
            cache.Add(key,value)
            Return value
        End Function
        Private Shared FullExcelInterop As Assembly
        Private Shared Function FullNativeInterface(embedded As Type) As Type
            SyncLock GetType(NativeCommands)
                If FullExcelInterop Is Nothing Then
                    Dim component=Path.GetFullPath(Path.Combine(Path.GetDirectoryName(GetType(AppGlobals).Assembly.Location),"..","..","..","packages","Microsoft.Office.Interop.Excel.15.0.4795.1001","lib","net20","Microsoft.Office.Interop.Excel.dll"))
                    FullExcelInterop=Assembly.LoadFrom(component)
                End If
                Dim actual=FullExcelInterop.GetType(embedded.FullName,True)
                If Not actual.IsInterface OrElse actual.GUID<>embedded.GUID OrElse Not actual.IsEquivalentTo(embedded) Then Throw New InvalidOperationException("The installed Excel interface does not match the recorded native contract.")
                If embedded.Name.EndsWith("Area",StringComparison.Ordinal) AndAlso actual.GetProperty("Format") Is Nothing Then Throw New InvalidOperationException("The installed Excel area interface has no Format contract.")
                Return actual
            End SyncLock
        End Function

        Private NotInheritable Class RecordedSeriesEnumerator
            Implements IEnumerator
            Private ReadOnly owner As NativeCommands
            Private index As Integer=-1
            Friend Sub New(owner As NativeCommands)
                Me.owner=owner
            End Sub
            Public ReadOnly Property Current As Object Implements IEnumerator.Current
                Get
                    If index<0 OrElse index>=owner.Series.Count Then Throw New InvalidOperationException("Series enumeration has no current item.")
                    owner.EnumeratedSeriesOrdinals.Add(index+1)
                    owner.Events.Add("SeriesCollection.Enumerator.Current(series=" & (index+1).ToString(CultureInfo.InvariantCulture) & ")")
                    Return owner.Proxy(GetType(InteropExcel.Series),index+1,0)
                End Get
            End Property
            Public Function MoveNext() As Boolean Implements IEnumerator.MoveNext
                index+=1
                Dim available=index<owner.Series.Count
                owner.Events.Add("SeriesCollection.Enumerator.MoveNext(" & index.ToString(CultureInfo.InvariantCulture) & ")=" & available.ToString())
                Return available
            End Function
            Public Sub Reset() Implements IEnumerator.Reset
                index=-1
            End Sub
        End Class

        Private Function Done(value As Object) As Tuple(Of Boolean,Object)
            Return Tuple.Create(True,value)
        End Function
        Private Function Ordinal(callInfo As IMethodCallMessage) As Integer
            If callInfo.ArgCount=0 OrElse callInfo.Args(0) Is Nothing OrElse callInfo.Args(0) Is Type.Missing Then Return 0
            If TypeOf callInfo.Args(0) Is IConvertible Then Return Convert.ToInt32(callInfo.Args(0),CultureInfo.InvariantCulture)
            Return 0
        End Function
        Private Shared Function CaptureSeriesValues(value As Object) As Array
            'The native box plot also sends a scalar for each single-point outlier series.
            If TypeOf value Is Double Then Return New Double() {DirectCast(value, Double)}
            Return DirectCast(DirectCast(value, Array).Clone(), Array)
        End Function
        Private Function Dispatch(kind As Type,callInfo As IMethodCallMessage,seriesOrdinal As Integer,point As Integer) As Tuple(Of Boolean,Object)
            Dim method=DirectCast(callInfo.MethodBase,MethodInfo),name=method.Name
            'Full and embedded PIA types have the same proven native contract. Observers
            'retain the exact embedded Type identities used by existing fault assertions.
            Dim recordedKind=GetType(NativeCommands).Assembly.GetType(kind.FullName,False)
            If recordedKind IsNot Nothing AndAlso recordedKind.IsEquivalentTo(kind) Then kind=recordedKind
            Events.Add(kind.Name & "." & name)
            ObserveCommand?.Invoke(kind,callInfo)
            If seriesOrdinal>0 AndAlso point>0 AndAlso If(Series(seriesOrdinal-1).Name,String.Empty).EndsWith(" label",StringComparison.Ordinal) Then
                Dim labelMember=If(kind Is GetType(InteropExcel.DataLabel) AndAlso name="set_Text","Text",
                    If(kind Is GetType(InteropExcel.DataLabel) AndAlso name="set_Position","Position",If(kind Is GetType(InteropExcel.Font) AndAlso name="set_Size","Font","")))
                If labelMember<>"" Then
                    LabelSetterAttempts+=1
                    If FailLabelMember=labelMember Then Throw New InvalidOperationException("synthetic label " & labelMember & " failure")
                End If
            End If
            Select Case name
                Case "get_Shapes" : Return Done(Proxy(GetType(InteropExcel.Shapes),0,0))
                Case "get_Range", "Range" : Return Done(Proxy(GetType(InteropExcel.Range),0,0))
                Case "get_Left" : Return Done(If(method.ReturnType Is GetType(Single),CObj(10.0F),CObj(10.0R)))
                Case "get_Top" : Return Done(If(method.ReturnType Is GetType(Single),CObj(20.0F),CObj(20.0R)))
                Case "AddChart"
                    Allocations+=1 : Return Done(Proxy(GetType(InteropExcel.Shape),0,0))
                Case "get_Chart" : Return Done(Proxy(GetType(InteropExcel.Chart),0,0))
                'Installed Excel Interop supplies these concrete interfaces. Explicit routes
                'also preserve identity when late-bound calls report an Object return type.
                Case "get_ChartArea" : Return Done(Proxy(FullNativeInterface(GetType(InteropExcel.ChartArea)),0,0))
                Case "get_PlotArea" : Return Done(Proxy(FullNativeInterface(GetType(InteropExcel.PlotArea)),0,0))
                Case "get_ChartTitle" : Return Done(Proxy(GetType(InteropExcel.ChartTitle),0,0))
                Case "get_AxisTitle" : Return Done(Proxy(GetType(InteropExcel.AxisTitle),seriesOrdinal,0))
                Case "get_Legend" : Return Done(Proxy(GetType(InteropExcel.Legend),0,0))
                Case "get_TickLabels" : Return Done(Proxy(GetType(InteropExcel.TickLabels),seriesOrdinal,0))
                Case "get_Border" : Return Done(Proxy(GetType(InteropExcel.Border),seriesOrdinal,point))
                Case "get_DataLabel" : Return Done(Proxy(GetType(InteropExcel.DataLabel),seriesOrdinal,point))
                Case "get_Font" : Return Done(Proxy(GetType(InteropExcel.Font),seriesOrdinal,point))
                Case "get_Parent" : Return Done(Proxy(GetType(InteropExcel.ChartObject),0,0))
                Case "SeriesCollection"
                    Dim index=Ordinal(callInfo)
                    Return Done(Proxy(If(index>0,GetType(InteropExcel.Series),GetType(InteropExcel.SeriesCollection)),index,0))
                Case "get_Count"
                    If kind Is GetType(InteropExcel.SeriesCollection) Then Return Done(Series.Count)
                Case "GetEnumerator"
                    If kind Is GetType(InteropExcel.SeriesCollection) Then Return Done(New RecordedSeriesEnumerator(Me))
                Case "NewSeries"
                    NewSeriesAttempts+=1
                    If FailNewSeriesAt=NewSeriesAttempts Then Throw New InvalidOperationException("synthetic NewSeries failure")
                    Series.Add(New SeriesRecord)
                    Return Done(Proxy(GetType(InteropExcel.Series),Series.Count,0))
                Case "Item", "get_Item", "_Default", "get__Default"
                    If kind Is GetType(InteropExcel.SeriesCollection) Then
                        Dim requested=Ordinal(callInfo)
                        SeriesLookups.Add(requested) : Events.Add("SeriesCollection.Item(" & requested.ToString(CultureInfo.InvariantCulture) & ")")
                        If requested<1 OrElse requested>Series.Count Then Throw New ArgumentOutOfRangeException("index","Excel series indices are one-based; index=" & requested.ToString(CultureInfo.InvariantCulture))
                        Return Done(Proxy(GetType(InteropExcel.Series),requested,0))
                    End If
                    If kind Is GetType(InteropExcel.LegendEntries) Then Return Done(Proxy(GetType(InteropExcel.LegendEntry),0,Ordinal(callInfo)))
                    If kind Is GetType(InteropExcel.Points) Then Return Done(Proxy(GetType(InteropExcel.Point),seriesOrdinal,Ordinal(callInfo)))
                    If kind Is GetType(InteropExcel.DataLabels) Then Return Done(Proxy(GetType(InteropExcel.DataLabel),seriesOrdinal,Ordinal(callInfo)))
                Case "LegendEntries"
                    Dim index=Ordinal(callInfo)
                    Return Done(Proxy(If(index>0,GetType(InteropExcel.LegendEntry),GetType(InteropExcel.LegendEntries)),0,index))
                Case "Axes" : Return Done(Proxy(GetType(InteropExcel.Axis),-Ordinal(callInfo),0))
                Case "Points"
                    Dim index=Ordinal(callInfo)
                    Return Done(Proxy(If(index>0,GetType(InteropExcel.Point),GetType(InteropExcel.Points)),seriesOrdinal,index))
                Case "DataLabels"
                    Dim index=Ordinal(callInfo)
                    Return Done(Proxy(If(index>0,GetType(InteropExcel.DataLabel),GetType(InteropExcel.DataLabels)),seriesOrdinal,index))
                Case "get_ErrorBars" : Return Done(Proxy(GetType(InteropExcel.ErrorBars),seriesOrdinal,point))
                Case "get_Format"
                    Dim format=ChartDistributionAccessibilityTests.CreateManagedFormat(GetType(InteropExcel.ChartFormat))
                    If seriesOrdinal>0 Then format.Line.DashChanged=Sub(value) Series(seriesOrdinal-1).Dash=value
                    Return Done(format)
                Case "set_XValues"
                    Series(seriesOrdinal-1).X=CaptureSeriesValues(callInfo.Args(0)) : Return Done(Nothing)
                Case "set_Values"
                    If FailValuesSeriesOrdinal=seriesOrdinal Then Throw New InvalidOperationException("synthetic Values setter failure")
                    Series(seriesOrdinal-1).Y=CaptureSeriesValues(callInfo.Args(0)) : Return Done(Nothing)
                Case "set_HasDataLabels"
                    If kind Is GetType(InteropExcel.Series) Then Series(seriesOrdinal-1).HasDataLabels = CBool(callInfo.Args(0))
                    Return Done(Nothing)
                Case "get_InsideLeft", "get_InsideTop", "get_InsideWidth", "get_InsideHeight"
                    If InsidePlotArea IsNot Nothing Then Return Done(InsidePlotArea(PlotAreaIndex(name)))
                Case "set_InsideLeft", "set_InsideTop", "set_InsideWidth", "set_InsideHeight"
                    If InsidePlotArea IsNot Nothing Then
                        Dim requested = CDbl(callInfo.Args(0))
                        PlotAreaWrites(name) = requested
                        InsidePlotArea(PlotAreaIndex(name)) = Math.Round(requested)
                        Return Done(Nothing)
                    End If
                Case "set_Name"
                    If kind Is GetType(InteropExcel.Series) Then
                        NamedSeriesOrdinals.Add(seriesOrdinal)
                        Events.Add("Series.NameReceiver(" & seriesOrdinal.ToString(CultureInfo.InvariantCulture) & ")")
                        Series(seriesOrdinal-1).Name=CStr(callInfo.Args(0)) : Return Done(Nothing)
                    End If
                Case "set_MarkerStyle"
                    If seriesOrdinal>0 Then Series(seriesOrdinal-1).Marker=Convert.ToInt32(callInfo.Args(0),CultureInfo.InvariantCulture)
                    Return Done(Nothing)
                Case "set_DashStyle"
                    If seriesOrdinal>0 Then Series(seriesOrdinal-1).Dash=Convert.ToInt32(callInfo.Args(0),CultureInfo.InvariantCulture)
                    Return Done(Nothing)
                Case "set_Text"
                    If kind Is GetType(InteropExcel.ChartTitle) Then Titles.Add(CStr(callInfo.Args(0)))
                    If kind Is GetType(InteropExcel.AxisTitle) Then
                        AxisTitles.Add(CStr(callInfo.Args(0))) : AxisTitleValues(seriesOrdinal)=CStr(callInfo.Args(0))
                    End If
                    If kind Is GetType(InteropExcel.DataLabel) AndAlso seriesOrdinal>0 Then Series(seriesOrdinal-1).Labels(point)=CStr(callInfo.Args(0))
                    Return Done(Nothing)
                Case "set_HasTitle"
                    If kind Is GetType(InteropExcel.Chart) Then TitleVisibility.Add(CBool(callInfo.Args(0)))
                    Return Done(Nothing)
                Case "set_Crosses", "set_TickLabelPosition", "set_MajorTickMark"
                    AxisValues(seriesOrdinal & ":" & name) = CDbl(callInfo.Args(0))
                    Return Done(Nothing)
                Case "set_MinimumScale", "set_MaximumScale", "set_MajorUnit", "set_CrossesAt"
                    Dim key = seriesOrdinal & ":" & name
                    Dim requestedAxisValue = CDbl(callInfo.Args(0))
                    Dim prior As Double
                    If ClampFirstPcaYExpansion AndAlso key = "-2:set_MaximumScale" AndAlso
                       AxisValues.TryGetValue(key, prior) AndAlso requestedAxisValue > prior Then
                        ClampFirstPcaYExpansion = False
                        requestedAxisValue = prior / 2.0R
                    End If
                    AxisValues(key) = requestedAxisValue
                    Return Done(Nothing)
                Case "get_MinimumScale", "get_MaximumScale", "get_MajorUnit"
                    Dim axisValue As Double
                    If AxisValues.TryGetValue(seriesOrdinal & ":set_" & name.Substring(4), axisValue) Then Return Done(axisValue)
                Case "set_AlternativeText"
                    AlternativeWrites+=1
                    If FailAlternativeText Then Throw New InvalidOperationException("synthetic native annotation failure")
                    Description=CStr(callInfo.Args(0)) : Return Done(Nothing)
                Case "get_Width" : Return Done(If(DirectCast(callInfo.MethodBase,MethodInfo).ReturnType Is GetType(Single),CObj(560.0F),CObj(560.0R)))
                Case "get_Height" : Return Done(If(DirectCast(callInfo.MethodBase,MethodInfo).ReturnType Is GetType(Single),CObj(340.0F),CObj(340.0R)))
                Case "Delete"
                    If kind Is GetType(InteropExcel.Shape) OrElse kind Is GetType(InteropExcel.ChartObject) OrElse kind Is GetType(InteropExcel.Chart) Then Deletes+=1
                    If kind Is GetType(InteropExcel.Legend) Then LegendDeletes+=1
                    Return Done(Nothing)
            End Select
            Return Tuple.Create(False,DirectCast(Nothing,Object))
        End Function

        Private Shared Function PlotAreaIndex(member As String) As Integer
            Return Array.IndexOf(New String() {"InsideLeft", "InsideTop", "InsideWidth", "InsideHeight"}, member.Substring(4))
        End Function
    End Class

    Private Shared Sub AssertBottom(commands As NativeCommands)
        Assert.AreEqual(CDbl(InteropExcel.XlAxisCrosses.xlAxisCrossesMinimum), commands.AxisValues("-2:set_Crosses"))
        Assert.AreEqual(CDbl(InteropExcel.XlTickLabelPosition.xlTickLabelPositionLow), commands.AxisValues("-1:set_TickLabelPosition"))
        Assert.AreEqual(CDbl(InteropExcel.XlTickMark.xlTickMarkOutside), commands.AxisValues("-1:set_MajorTickMark"))
    End Sub

    <TestMethod>
    Public Sub BottomPlacementDoesNotPinTheScaleOrChangeTheOtherAxis()
        Dim commands As New NativeCommands()
        ExcelChartAxes.PlaceBottom(commands.Native(Of InteropExcel.Chart)())
        AssertBottom(commands)
        Assert.AreEqual(3, commands.AxisValues.Count)
    End Sub

    <TestMethod>
    Public Sub HorizontalBarsUseTheValueAxisForBottomTicks()
        Dim commands As New NativeCommands()
        Dim chart = commands.Native(Of InteropExcel.Chart)()
        Dim percent = DirectCast(chart.Axes(InteropExcel.XlAxisType.xlValue), InteropExcel.Axis)
        Dim bins = DirectCast(chart.Axes(InteropExcel.XlAxisType.xlCategory), InteropExcel.Axis)
        percent.CrossesAt = 0.0R
        ExcelChartAxes.PlaceBottom(percent, bins)
        Assert.AreEqual(CDbl(InteropExcel.XlAxisCrosses.xlAxisCrossesMinimum), commands.AxisValues("-1:set_Crosses"))
        Assert.AreEqual(CDbl(InteropExcel.XlTickLabelPosition.xlTickLabelPositionLow), commands.AxisValues("-2:set_TickLabelPosition"))
        Assert.AreEqual(CDbl(InteropExcel.XlTickMark.xlTickMarkOutside), commands.AxisValues("-2:set_MajorTickMark"))
        Assert.AreEqual(0.0R, commands.AxisValues("-2:set_CrossesAt"))
        Assert.IsFalse(commands.AxisValues.ContainsKey("-2:set_Crosses"))
    End Sub

    Friend Shared Sub Capture(name As String,commands As NativeCommands)
        Dim folder=Environment.GetEnvironmentVariable("BESH_CHART_SEMANTIC_CAPTURE")
        If String.IsNullOrWhiteSpace(folder) Then Return
        Directory.CreateDirectory(folder)
        Dim lines=commands.Events.Concat(commands.Titles).Concat(commands.AxisTitles).Concat({commands.Description}).ToList()
        For i=0 To commands.Series.Count-1
            Dim item=commands.Series(i)
            lines.Add("series=" & (i+1) & ";name=" & item.Name & ";marker=" & item.Marker & ";dash=" & item.Dash)
            If item.X IsNot Nothing Then lines.Add("x=" & String.Join(",",item.X.Cast(Of Object)().Select(Function(value) If(TypeOf value Is Double,BitConverter.DoubleToInt64Bits(CDbl(value)).ToString(CultureInfo.InvariantCulture),CStr(value)))))
            If item.Y IsNot Nothing Then lines.Add("y=" & String.Join(",",item.Y.Cast(Of Object)().Select(Function(value) BitConverter.DoubleToInt64Bits(CDbl(value)).ToString(CultureInfo.InvariantCulture))))
        Next
        File.WriteAllLines(Path.Combine(folder,"net48-" & name),lines)
    End Sub
    Friend Shared Sub Bits(expected As Double(),actual As Array)
        CollectionAssert.AreEqual(expected.Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray(),
            actual.Cast(Of Object)().Select(Function(value) BitConverter.DoubleToInt64Bits(CDbl(value))).ToArray())
    End Sub

    <DataTestMethod> <DataRow(False,False)> <DataRow(True,False)> <DataRow(False,True)> <DataRow(True,True)>
    Public Sub ActualKaplanMeierCommandsKeepCapturedAlphaCiToggleNamedGroupsAndOwnedFailure(plotCi As Boolean,annotationFault As Boolean)
        Assert.IsNull(AppGlobals.app,"Managed proxies must never attach Excel.")
        Dim records=SurvivalWorkflowFixture.Records("KM|Logrank|alpha10"),analysis=SurvivalWorkflowFixture.Km("KM|Logrank|alpha10",records)
        Dim payload=analysis.GetKaplanMeierPlotData(.1),commands As New NativeCommands With {.FailAlternativeText=annotationFault},prior As New NativeCommands
        Assert.AreEqual(.1R,payload.Alpha)
        Dim run As Action=Sub() graphics.KaplanMeierPlotExcel.Plot(payload,commands.Native(Of InteropExcel.Worksheet)(),plotCi,False,"Synthetic KM","days")
        If annotationFault Then
            Assert.ThrowsException(Of InvalidOperationException)(run)
            Assert.AreEqual(1,commands.Deletes)
            Assert.AreEqual(1,commands.AlternativeWrites)
        Else
            run()
            Assert.AreEqual(0,commands.Deletes)
            Assert.AreEqual(1,commands.LegendDeletes)
            Assert.AreEqual(If(plotCi,4,2)*payload.GroupLabels.Length,commands.Series.Count)
            StringAssert.Contains(commands.Description,If(plotCi,"90% pointwise log-log confidence limits (Greenwood)","Confidence limits not plotted"))
            StringAssert.Contains(commands.Titles.Last(),If(plotCi,"90% pointwise log-log","Confidence limits not plotted"))
            For group=0 To payload.GroupLabels.Length-1
                StringAssert.Contains(commands.Description,payload.GroupLabels(group))
                Dim survival=KaplanMeierSeriesGeometry.Survival(payload,group)
                Bits(survival.XValues,commands.Series(group).X) : Bits(survival.YValues,commands.Series(group).Y)
                Assert.AreEqual(New Integer(){1,4,3,5,6,7,8}(group Mod 7),commands.Series(group).Dash)
                If plotCi Then
                    Dim upper=KaplanMeierSeriesGeometry.Confidence(payload,group,True),lower=KaplanMeierSeriesGeometry.Confidence(payload,group,False)
                    Bits(upper.YValues,commands.Series(2*payload.GroupLabels.Length+group).Y)
                    Bits(lower.YValues,commands.Series(3*payload.GroupLabels.Length+group).Y)
                End If
            Next
            Assert.AreEqual(0.0R,commands.AxisValues("-2:set_MinimumScale"))
            Assert.AreEqual(1.0R,commands.AxisValues("-2:set_MaximumScale"))
            AssertBottom(commands)
            Capture("km-native-commands-" & plotCi & ".txt",commands)
        End If
        Assert.AreEqual(1,commands.Allocations)
        Assert.AreEqual(0,prior.Deletes)
        Assert.IsNull(AppGlobals.app)
    End Sub

    Private Shared Function Ca() As CA
        Dim model=MultivariateGeometryCases.CaModel(3)
        Dim flags=BindingFlags.Instance Or BindingFlags.NonPublic
        GetType(CA).GetField("pRowNames",flags).SetValue(model,New String(){"dup","dup","α"})
        GetType(CA).GetField("pColNames",flags).SetValue(model,New String(){"dup","dup","β","β"})
        Return model
    End Function

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualCaContributionCommandsPreserveRowColumnLabelsAndExactProjection(rows As Boolean)
        Dim model=Ca(),commands As New NativeCommands,expected=MultivariatePlotGeometry.Contribution(model,0,rows)
        graphics.CorrespondenceAnalysisPlotExcel.ContributionPlot(model,0,rows,commands.Native(Of InteropExcel.Worksheet)())
        Assert.AreEqual(1,commands.Series.Count)
        Bits(expected,commands.Series(0).Y)
        CollectionAssert.AreEqual(MultivariateChartPresentation.ContributionLabels(model,rows),commands.Series(0).X)
        Assert.AreEqual(Of Boolean?)(False, commands.Series(0).HasDataLabels)
        Assert.AreEqual(0, commands.Series(0).Labels.Count)
        StringAssert.Contains(commands.Description,If(rows,"horizontal: Rows","horizontal: Columns"))
        StringAssert.Contains(commands.Description,"not a significance threshold")
        Assert.AreEqual(0,commands.Deletes)
        Capture("ca-contribution-native-" & rows & ".txt",commands)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub CorrespondenceMapFitsMeasuredInnerPlotAreaWithoutChangingCoordinates(multiple As Boolean)
        Dim model = Ca()
        If multiple Then
            model = New CA
            model.DataMultiple(New String(,) {{"No", "No"}, {"No", "No"}, {"No", "Yes"},
                                              {"Yes", "No"}, {"Yes", "Yes"}, {"Yes", "Yes"}}, New String() {"A", "B"})
            model.Calculate()
        End If
        Dim axes = MultivariatePlotGeometry.CorrespondenceAxes(model)
        Dim xSpan = axes.X.Max - axes.X.Min, ySpan = axes.Y.Max - axes.Y.Min
        Dim commands As New NativeCommands With {.InsidePlotArea = {55.0R, 24.0R, 432.0R, 173.0R}}
        Dim beforeWidth = commands.InsidePlotArea(2), beforeHeight = commands.InsidePlotArea(3)
        Dim chart = commands.Native(Of InteropExcel.Chart)()
        graphics.CorrespondenceAnalysisPlotExcel.CorrespondencePlotCaptured(model, Function() chart)
        Dim pointSeries = MultivariateChartPresentation.CorrespondenceSeries(model, False)
        Bits(pointSeries.XValues, commands.Series(0).X) : Bits(pointSeries.YValues, commands.Series(0).Y)
        Assert.AreEqual(If(multiple, 3, 4), commands.Series.Count)
        Dim inside = chart.PlotArea
        Dim xToY = xSpan / ySpan
        Dim deficit = Function(w As Double, h As Double) If(xToY <= 1, Math.Abs(w - h * xToY), Math.Abs(h - w / xToY))
        Assert.IsTrue(deficit(beforeWidth, beforeHeight) > 1, "The original inner rectangle fails the equal-unit criterion.")
        Assert.AreEqual(0.0R, deficit(commands.PlotAreaWrites("set_InsideWidth"), commands.PlotAreaWrites("set_InsideHeight")), 1.0E-10R)
        Assert.IsTrue(deficit(inside.InsideWidth, inside.InsideHeight) <= 1, "Rounded native plot-area readback stays within one point.")
        Dim lastTitle = commands.Events.FindLastIndex(Function(member) member = "ChartTitle.set_Text")
        Dim firstMeasurement = commands.Events.FindIndex(Function(member) member = "PlotArea.get_InsideWidth")
        Assert.IsTrue(lastTitle >= 0 AndAlso firstMeasurement > lastTitle)
        Assert.AreEqual(0, commands.Deletes)
    End Sub

    <DataTestMethod> <DataRow("score")> <DataRow("loading")> <DataRow("biplot")>
    Public Sub PcaTwoDimensionalChartsFitTheInnerAreaAfterBinding(chartType As String)
        Dim model = MultivariateGeometryCases.PcaModel(3)
        Dim commands As New NativeCommands With {.InsidePlotArea = {55.0R, 24.0R, 432.0R, 173.0R}}
        Dim chart = commands.Native(Of InteropExcel.Chart)()
        Dim labels = New String() {"dup", "001", "dup"}
        Dim expectedX As Double(), expectedY As Double()
        Select Case chartType
            Case "score"
                graphics.PcaPlotExcel.ScorePlot2DCaptured(model, Function() chart, labels)
                expectedX = MultivariatePlotGeometry.Column(model.ReducedDataset, 0)
                expectedY = MultivariatePlotGeometry.Column(model.ReducedDataset, 1)
            Case "loading"
                graphics.PcaPlotExcel.LoadingPlot2DCaptured(model, Function() chart)
                Dim loadings = model.GetLoadings
                expectedX = MultivariatePlotGeometry.LoadingVector(loadings(0, 0))
                expectedY = MultivariatePlotGeometry.LoadingVector(loadings(0, 1))
            Case Else
                Const scale = 0.5R
                graphics.PcaPlotExcel.BiplotCaptured(model, Function() chart, scale, labels)
                Dim biplot = MultivariatePlotGeometry.Biplot(model.ReducedDataset, model.GetLoadings(), model.Eigenvalues,
                    model.ObservationCount, model.VariableCount, scale)
                expectedX = biplot.ScoreX
                expectedY = biplot.ScoreY
        End Select

        Bits(expectedX, commands.Series(0).X)
        Bits(expectedY, commands.Series(0).Y)
        If chartType <> "loading" Then CollectionAssert.AreEqual(labels,
            commands.Series(0).Labels.OrderBy(Function(entry) entry.Key).Select(Function(entry) entry.Value).ToArray())
        AssertBottom(commands)
        Dim xSpan = commands.AxisValues("-1:set_MaximumScale") - commands.AxisValues("-1:set_MinimumScale")
        Dim ySpan = commands.AxisValues("-2:set_MaximumScale") - commands.AxisValues("-2:set_MinimumScale")
        Dim physicalUnit = Math.Min(432.0R / xSpan, 173.0R / ySpan)
        Assert.AreEqual(physicalUnit * xSpan, commands.PlotAreaWrites("set_InsideWidth"), 1.0E-10R)
        Assert.AreEqual(physicalUnit * ySpan, commands.PlotAreaWrites("set_InsideHeight"), 1.0E-10R)
        Dim lastTitle = commands.Events.FindLastIndex(Function(member) member = "ChartTitle.set_Text")
        Dim firstMeasurement = commands.Events.FindIndex(Function(member) member = "PlotArea.get_InsideWidth")
        Assert.IsTrue(lastTitle >= 0 AndAlso firstMeasurement > lastTitle)
        Assert.AreEqual(0, commands.Deletes)
    End Sub

    <DataTestMethod><DataRow(False, False)><DataRow(True, False)><DataRow(False, True)>
    Public Sub PcaNarrowScoreAxisIsPaddedAfterNativeBinding(biplot As Boolean, inwardClamp As Boolean)
        Dim model As New PCA()
        model.dataInputs(New Double(,) {{-100, -1}, {-100, 1}, {100, -1}, {100, 1}},
                         {12, 14, 17, 21}, {"X", "Y"})
        model.settingsInputs(100, 0.000001R, "Covariance")
        model.Calculate("Fixed", 2)
        Dim commands As New NativeCommands With {.InsidePlotArea = {55.0R, 24.0R, 432.0R, 173.0R},
                                                  .ClampFirstPcaYExpansion = inwardClamp}
        Dim chart = commands.Native(Of InteropExcel.Chart)()
        Dim expectedX As Double(), expectedY As Double()
        Dim originalY As ChartAxisScaleResult
        If biplot Then
            Const scale = 0.5R
            graphics.PcaPlotExcel.BiplotCaptured(model, Function() chart, scale)
            Dim geometry = MultivariatePlotGeometry.Biplot(model.ReducedDataset, model.GetLoadings(), model.Eigenvalues,
                model.ObservationCount, model.VariableCount, scale)
            expectedX = geometry.ScoreX
            expectedY = geometry.ScoreY
            originalY = MultivariatePlotGeometry.CombinedAxes(expectedX, expectedY, geometry.LoadingX, geometry.LoadingY).Y
            Bits({0.0R, geometry.LoadingX(0)}, commands.Series(1).X)
            Bits({0.0R, geometry.LoadingY(0)}, commands.Series(1).Y)
        Else
            graphics.PcaPlotExcel.ScorePlot2DCaptured(model, Function() chart)
            expectedX = MultivariatePlotGeometry.Column(model.ReducedDataset, 0)
            expectedY = MultivariatePlotGeometry.Column(model.ReducedDataset, 1)
            originalY = MultivariatePlotGeometry.Axes(expectedX, expectedY).Y
        End If
        Bits(expectedX, commands.Series(0).X)
        Bits(expectedY, commands.Series(0).Y)
        Dim xMin = commands.AxisValues("-1:set_MinimumScale"), xMax = commands.AxisValues("-1:set_MaximumScale")
        Dim yMin = commands.AxisValues("-2:set_MinimumScale"), yMax = commands.AxisValues("-2:set_MaximumScale")
        Dim major = commands.AxisValues("-2:set_MajorUnit")
        Dim width = commands.PlotAreaWrites("set_InsideWidth"), height = commands.PlotAreaWrites("set_InsideHeight")
        Console.WriteLine(FormattableString.Invariant($"Native bounds X [{xMin:R},{xMax:R}], Y [{yMin:R},{yMax:R}], major Y {major:R}, inside {width:R} × {height:R}"))
        Assert.IsTrue(yMin <= expectedY.Min() AndAlso yMax >= expectedY.Max())
        Assert.AreEqual(originalY.Min + originalY.Max, yMin + yMax, 1.0E-10R)
        Assert.AreEqual(width / (xMax - xMin), height / (yMax - yMin), 1.0E-10R)
        If inwardClamp Then
            Assert.IsFalse(commands.ClampFirstPcaYExpansion)
            Assert.AreEqual(originalY.Min, yMin)
            Assert.AreEqual(originalY.Max, yMax)
            Assert.AreEqual(originalY.Scale, major)
        Else
            Assert.IsTrue(yMin < originalY.Min AndAlso yMax > originalY.Max)
            Assert.IsTrue(height * major / (yMax - yMin) >= 18.0R)
            Assert.AreEqual(173.0R, height, 1.0E-10R)
        End If
        Assert.AreEqual(0, commands.Deletes)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualCaMapUsesDifferentGlyphsForDuplicateRowColumnLabelsAndOwnedAnnotationFailure(annotationFault As Boolean)
        Dim model=Ca(),commands As New NativeCommands With {.FailAlternativeText=annotationFault},prior As New NativeCommands
        Dim columns=MultivariateChartPresentation.CorrespondenceSeries(model,False),rows=MultivariateChartPresentation.CorrespondenceSeries(model,True)
        Dim run As Action=Sub() graphics.CorrespondenceAnalysisPlotExcel.CorrespondencePlot(model,commands.Native(Of InteropExcel.Worksheet)())
        If annotationFault Then
            Assert.ThrowsException(Of InvalidOperationException)(run)
            Assert.AreEqual(1,commands.Deletes)
        Else
            run()
            Assert.AreEqual(4,commands.Series.Count)
            Assert.AreEqual(8,commands.Series(0).Marker)
            Assert.AreEqual(3,commands.Series(1).Marker)
            Bits(columns.XValues,commands.Series(0).X) : Bits(columns.YValues,commands.Series(0).Y)
            Bits(rows.XValues,commands.Series(1).X) : Bits(rows.YValues,commands.Series(1).Y)
            Assert.AreEqual("dup",commands.Series(0).Labels(1))
            Assert.AreEqual("dup",commands.Series(1).Labels(1))
            StringAssert.Contains(commands.Description,"Columns use circles; rows, when present, use triangles")
            StringAssert.Contains(commands.Description,"not significance thresholds")
            Assert.AreEqual(0,commands.Deletes)
            Capture("ca-map-native-commands.txt",commands)
        End If
        Assert.AreEqual(1,commands.Allocations)
        Assert.AreEqual(0,prior.Deletes)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualCoxCreationReturnsSameOwnedChartAndAnnotationFailureRetiresOnlyIt(annotationFault As Boolean)
        Dim commands As New NativeCommands With {.FailAlternativeText=annotationFault},prior As New NativeCommands
        Dim times=New Double(){1,2},survival=New Double(){.9,.7}
        If annotationFault Then
            Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.CoxSurvivalPlotExcel.CreateCoxPlot(commands.Native(Of InteropExcel.Worksheet)(),times,survival,123,456))
            Assert.AreEqual(1,commands.Deletes)
        Else
            Dim chart=graphics.CoxSurvivalPlotExcel.CreateCoxPlot(commands.Native(Of InteropExcel.Worksheet)(),times,survival,123,456)
            Assert.AreSame(commands.Native(Of InteropExcel.Chart)(),chart)
            Assert.AreEqual(1,commands.Series.Count)
            Bits(times,commands.Series(0).X) : Bits(survival,commands.Series(0).Y)
            StringAssert.Contains(commands.Description,"Baseline survival from the fitted model")
            graphics.CoxSurvivalPlotExcel.CompleteOwnedCoxPlot(Sub()
                Dim added=DirectCast(chart.SeriesCollection(),InteropExcel.SeriesCollection).NewSeries()
                added.Name="Adjusted survival"
                added.XValues=times : added.Values=New Double(){.8,.6}
            End Sub,Sub(value) DirectCast(chart.Parent,InteropExcel.ChartObject).ShapeRange.AlternativeText=value,
                Sub() DirectCast(chart.Parent,InteropExcel.ChartObject).Delete())
            Assert.AreEqual(1,commands.Allocations,"Completion must not discover or redraw another chart.")
            Assert.AreEqual(2,commands.Series.Count)
            StringAssert.Contains(commands.Description,"Baseline and adjusted survival")
            Assert.AreEqual(0,commands.Deletes)
            Capture("cox-native-created-identity.txt",commands)
        End If
        Assert.AreEqual(0,prior.Deletes)
        CollectionAssert.AreEqual(New Double(){1,2},times)
        CollectionAssert.AreEqual(New Double(){.9,.7},survival)
        Assert.IsNull(AppGlobals.app)
    End Sub

    <TestMethod>
    Public Sub ActualKaplanMeierBlankTitleStillHasRequiredCiAndCensorCaption()
        Dim records=SurvivalWorkflowFixture.Records("KM|Logrank|alpha10"),analysis=SurvivalWorkflowFixture.Km("KM|Logrank|alpha10",records)
        Dim commands As New NativeCommands
        graphics.KaplanMeierPlotExcel.Plot(analysis.GetKaplanMeierPlotData(.1),commands.Native(Of InteropExcel.Worksheet)(),True,False,"","days")
        Assert.IsTrue(commands.TitleVisibility.Last())
        StringAssert.Contains(commands.Titles.Last(),"Kaplan-Meier survival")
        StringAssert.Contains(commands.Titles.Last(),"90% pointwise log-log confidence limits (Greenwood)")
        StringAssert.Contains(commands.Titles.Last(),"+ marks censoring")
        Assert.AreEqual(0,commands.Deletes)
    End Sub

    <TestMethod>
    Public Sub ActualAdjustedCoxAnnotationFaultRetiresSameReturnedChartWithoutRedraw()
        Dim commands As New NativeCommands,prior As New NativeCommands
        Dim chart=graphics.CoxSurvivalPlotExcel.CreateCoxPlot(commands.Native(Of InteropExcel.Worksheet)(),{1.0,2},{.9,.7},123,456)
        Assert.AreSame(commands.Native(Of InteropExcel.Chart)(),chart)
        commands.FailAlternativeText=True
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.CoxSurvivalPlotExcel.CompleteOwnedCoxPlot(Sub()
            Dim added=DirectCast(chart.SeriesCollection(),InteropExcel.SeriesCollection).NewSeries()
            added.Name="Adjusted survival" : added.XValues=New Double(){1,2} : added.Values=New Double(){.8,.6}
        End Sub,Sub(value) DirectCast(chart.Parent,InteropExcel.ChartObject).ShapeRange.AlternativeText=value,
            Sub() DirectCast(chart.Parent,InteropExcel.ChartObject).Delete()))
        Assert.AreEqual(1,commands.Allocations)
        Assert.AreEqual(2,commands.Series.Count)
        Assert.AreEqual(1,commands.Deletes)
        Assert.AreEqual(0,prior.Deletes)
    End Sub

    <DataTestMethod> <DataRow(False,False)> <DataRow(True,False)> <DataRow(False,True)>
    Public Sub ActualGrubbsCandidateCommandsPreserveStoredIdentityWithoutConfirmingAnOutlier(last As Boolean,annotationFault As Boolean)
        Dim values=If(last,New Double(){0,1,1,2,4},New Double(){4,0,1,1,2}),ordinal=If(last,5,1)
        Dim result=Global.BESHStatNG.Core.assumptions.GrubbsDetailed(values,.05)
        Dim sources=Enumerable.Range(0,values.Length).Select(Function(index) New UnivariateObservationSource(0,index,index+1,1,101+index*3,2,"synthetic-book","synthetic-sheet","Measured","B101:B113")).ToArray()
        Dim prepared=GrubbsPlotSpec.Build(result,"g","sample",sources),commands As New NativeCommands With {.FailAlternativeText=annotationFault},prior As New NativeCommands
        If annotationFault Then
            Assert.ThrowsException(Of InvalidOperationException)(Sub() StatisticalPlotExcel.AddPlot(commands.Native(Of InteropExcel.Worksheet)(),prepared.Plot,100,200))
            Assert.AreEqual(1,commands.Deletes)
        Else
            Dim owned=StatisticalPlotExcel.AddPlot(commands.Native(Of InteropExcel.Worksheet)(),prepared.Plot,100,200)
            Dim candidate=commands.Series.Single(Function(item) item.Name="Stored extreme candidates (not flagged)")
            Assert.AreEqual(2,candidate.Marker,"Native candidate diamond remains distinct from ordinary observation circles.")
            Bits({4.0R},candidate.X) : Bits({CDbl(ordinal)},candidate.Y)
            StringAssert.Contains(candidate.Labels(1),"Candidate; not flagged; admitted ordinal=" & ordinal)
            StringAssert.Contains(candidate.Labels(1),"row=" & (101+(ordinal-1)*3))
            StringAssert.Contains(commands.Description,"not flagged: admitted ordinal(s) " & ordinal)
            Assert.IsFalse(commands.Series.Any(Function(item) item.Name.StartsWith("Flagged observation",StringComparison.Ordinal)))
            Assert.AreEqual(5,commands.Series.Where(Function(item) item.Marker>0).Sum(Function(item) item.X.Length))
            Assert.AreEqual(560.0R,owned.Width) : Assert.AreEqual(340.0R,owned.Height)
            Assert.AreEqual(0,commands.Deletes)
            Capture("grubbs-native-candidate-" & ordinal & ".txt",commands)
        End If
        Assert.AreEqual(1,commands.Allocations)
        Assert.AreEqual(0,prior.Deletes)
        Assert.IsFalse(result.Rejected)
        Assert.IsFalse(result.SelectedIndex.HasValue)
        CollectionAssert.AreEqual(values,result.Values)
    End Sub
End Class
