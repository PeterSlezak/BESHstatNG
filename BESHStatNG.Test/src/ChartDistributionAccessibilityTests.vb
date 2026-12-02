Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports System.Reflection.Emit
Imports System.Runtime.Remoting.Messaging
Imports System.Runtime.Remoting.Proxies
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel=Microsoft.Office.Interop.Excel

<TestClass>
Public Class ChartDistributionAccessibilityTests
    Private Shared Sub Capture(name As String, lines As IEnumerable(Of String))
        Dim folder=Environment.GetEnvironmentVariable("BESH_CHART_SEMANTIC_CAPTURE")
        If String.IsNullOrWhiteSpace(folder) Then Return
        Directory.CreateDirectory(folder)
        File.WriteAllLines(Path.Combine(folder,"net48-" & name),lines)
    End Sub

    Public Class RecordedRocShape
        Public ReadOnly Property Chart As New HistogramRenderCommandTests.HistogramChartRecord
        Public FailDescription As Boolean
        Public Deleted As Boolean
        Private text As String
        Public Property AlternativeText As String
            Get
                Return text
            End Get
            Set(value As String)
                If FailDescription Then Throw New InvalidOperationException("synthetic alternative-text failure")
                text=value
            End Set
        End Property
        Public Sub Delete()
            Deleted=True
        End Sub
    End Class

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualRocRendererNamesChanceAndRollsBackOnlyOwnedAnnotationFailure(failDescription As Boolean)
        Dim plot As New graphics.ROC({New Double(){3,4,5},New Double(){0,1,2}}, {"Positive α","Negative <β>"})
        plot.compute(.1)
        Dim before=plot.PlotSeries(),owned As New RecordedRocShape With {.FailDescription=failDescription},prior As New RecordedRocShape
        If failDescription Then
            Assert.ThrowsException(Of InvalidOperationException)(Sub() plot.RenderOwnedChart(Function() owned))
            Assert.IsTrue(owned.Deleted)
            Assert.IsFalse(prior.Deleted)
        Else
            plot.RenderOwnedChart(Function() owned)
            Assert.IsFalse(owned.Deleted)
            Assert.AreEqual(2,owned.Chart.SeriesCollection.Count)
            Assert.AreEqual("ROC curve",owned.Chart.SeriesCollection(1).Name)
            Assert.AreEqual("Chance diagonal",owned.Chart.SeriesCollection(2).Name)
            Assert.IsTrue(owned.Chart.HasLegend)
            CollectionAssert.AreEqual(New Double(){0,1},DirectCast(owned.Chart.SeriesCollection(2).XValues,Double()))
            CollectionAssert.AreEqual(New Double(){0,1},DirectCast(owned.Chart.SeriesCollection(2).Values,Double()))
            CollectionAssert.AreEqual(New Double(){1,1.0R-1.0R/3.0R,1.0R-2.0R/3.0R,0,0,0,0},DirectCast(owned.Chart.SeriesCollection(1).XValues,Double()))
            CollectionAssert.AreEqual(New Double(){1,1,1,1,2.0/3,1.0/3,0},DirectCast(owned.Chart.SeriesCollection(1).Values,Double()))
            StringAssert.Contains(owned.AlternativeText,"Higher marker values indicate positive class")
            StringAssert.Contains(owned.AlternativeText,"Positive α")
            StringAssert.Contains(owned.AlternativeText,"Negative <β>")
            StringAssert.Contains(owned.AlternativeText,"not a significance threshold")
            Capture("roc-semantic-commands.txt",{owned.Chart.ChartTitle.Text,owned.Chart.SeriesCollection(1).Name,owned.Chart.SeriesCollection(2).Name,owned.AlternativeText})
        End If
        CollectionAssert.AreEqual(before.X,plot.PlotSeries().X)
        CollectionAssert.AreEqual(before.Y,plot.PlotSeries().Y)
        CollectionAssert.AreEqual(before.Cutoffs,plot.PlotSeries().Cutoffs)
    End Sub

    <DataTestMethod> <DataRow(False,False)> <DataRow(True,False)> <DataRow(False,True)> <DataRow(True,True)>
    Public Sub ActualHistogramCommandStreamDescribesOnlySelectedOverlayAndBox(overlay As Boolean,box As Boolean)
        Dim plot As New graphics.Histogram({0.0,1,2,3,4,5,6,7})
        plot.compute(overlay,"(Sturges)",box,False)
        Dim before=plot.PlotData(box),chart As New HistogramRenderCommandTests.HistogramChartRecord
        Dim description As String=Nothing,events As New List(Of String)
        plot.RenderAllocatedChart(chart,"Histogram α",box,
            Sub(owned,q1,median,q3,low,high,outliers,xmin,xmax,ymin,ymax,centre,halfHeight)
                Assert.AreSame(chart,owned) : events.Add("box")
            End Sub,
            Sub(value)
                events.Add("describe") : description=value
                Assert.IsTrue(chart.SeriesCollection.Count>=1)
                Assert.IsTrue(chart.HasTitle)
            End Sub)
        Assert.AreEqual(overlay,description.Contains("Fitted normal curve"))
        Assert.AreEqual(box,description.Contains("Horizontal box"))
        StringAssert.Contains(description,"Frequency counts in stored histogram bins")
        StringAssert.Contains(description,"Histogram α")
        Assert.AreEqual("describe",events.Last())
        CollectionAssert.AreEqual(before.Frequencies,plot.PlotData(box).Frequencies)
        CollectionAssert.AreEqual(before.ClassificationEdges,plot.PlotData(box).ClassificationEdges)
        CollectionAssert.AreEqual(before.NormalY,plot.PlotData(box).NormalY)
        Capture("histogram-semantic-" & overlay & "-" & box & ".txt",{chart.ChartTitle.Text,description})
        Assert.ThrowsException(Of InvalidOperationException)(Sub() plot.RenderAllocatedChart(chart,"Histogram α",box,
            Sub(owned,q1,median,q3,low,high,outliers,xmin,xmax,ymin,ymax,centre,halfHeight)
            End Sub,
            Sub(value)
                Throw New InvalidOperationException("synthetic alternative-text failure")
            End Sub))
    End Sub

    <DataTestMethod> <DataRow(False,False)> <DataRow(False,True)> <DataRow(True,False)> <DataRow(True,True)>
    Public Sub ActualBoxAllocationBoundarySeparatesPassiveCallbackFromTransactionOwnership(callerOwns As Boolean,callbackFault As Boolean)
        Dim box As New graphics.BoxPlot(New Double()(){New Double(){1,2,3,4,50}}, {"Synthetic group"})
        box.Calculate() : box.CalcForPlotting()
        Dim shape As New StandardBoxPlotCommandTests.RecordedBoxShape With {.FailAlternativeText=True}
        Dim prior As New StandardBoxPlotCommandTests.RecordedBoxShape,callbackCalls=0
        Assert.IsFalse(box.CallerOwnsCreatedStatisticalChart,"Callback presence must not imply transaction ownership.")
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.BoxPlot.RenderOwnedBox(shape,
            Sub(owned)
                Assert.AreSame(shape,owned)
                callbackCalls+=1
                'Extent-only callbacks may throw too; neither case hands off cleanup.
                If callbackFault Then Throw New InvalidOperationException("synthetic extent/placement callback failure")
                box.RenderAllocatedBox(owned,Nothing,BoxPlotDataCore.Axis({1.0R},{50.0R}))
            End Sub,callerOwns))
        Assert.AreEqual(1,callbackCalls)
        Assert.AreEqual(If(callerOwns,0,1),shape.DeleteCount)
        If callerOwns Then shape.Delete() 'Existing paired/Friedman outer owner handles failure.
        Assert.AreEqual(1,shape.DeleteCount)
        Assert.AreEqual(0,prior.DeleteCount)
        Assert.AreEqual(If(callbackFault,0,10),shape.Chart.SeriesCollection.Count)
    End Sub

    <TestMethod>
    Public Sub LocalBoxCleanupFailureRetainsOriginalFaultAndReportsIncompleteOwnedCleanup()
        Dim shape As New StandardBoxPlotCommandTests.RecordedBoxShape With {.FailDelete=True}
        Dim original As New InvalidOperationException("synthetic annotation failure")
        Dim failure=Assert.ThrowsException(Of AggregateException)(Sub() graphics.BoxPlot.RenderOwnedBox(shape,Sub(owned) Throw original,False))
        Assert.AreSame(original,failure.InnerExceptions(0))
        StringAssert.Contains(failure.Message,"cleanup is incomplete")
        StringAssert.Contains(failure.InnerExceptions(1).Message,"synthetic owned cleanup failure")
        Assert.AreEqual(1,shape.DeleteCount)
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)>
    Public Sub ViolinCaptionKeepsIndependentCoincidentSummaryRoles(mask As Integer)
        Dim result=ViolinPlotCore.Compute({1.0,1,2,2},{"same α","same α","same β","same β"})
        Dim appearance As New ViolinPlotAppearance With {.ConnectMeans=(mask And 1)<>0,.ConnectMinima=(mask And 2)<>0,.ConnectMaxima=(mask And 4)<>0}
        Dim caption=ViolinPlotExcel.ChartCaption(appearance),description=ViolinPlotExcel.ChartDescription(result,appearance)
        Assert.AreEqual((mask And 1)<>0,caption.Contains("means"))
        Assert.AreEqual((mask And 2)<>0,caption.Contains("minima"))
        Assert.AreEqual((mask And 4)<>0,caption.Contains("maxima"))
        StringAssert.Contains(description,"not confidence intervals or significance")
        StringAssert.Contains(description,"same α")
        StringAssert.Contains(description,"same β")
        Capture("violin-semantic-" & mask & ".txt",{caption,description})
    End Sub

    <DataTestMethod> <DataRow(0,False)> <DataRow(1,False)> <DataRow(2,False)> <DataRow(3,False)> <DataRow(3,True)>
    Public Sub SharedCategoricalHistogramKeepsNormalizationAndOrientationMeaning(mode As Integer,horizontal As Boolean)
        Dim options As New CategoricalHistogramOptions With {.PlotType=CType(mode,CategoricalHistogramPlotType),.PrettyBreaks=False,
            .ComparativeOrientation=If(horizontal,CategoricalHistogramComparativeOrientation.Horizontal,CategoricalHistogramComparativeOrientation.Vertical)}
        Dim result=CategoricalHistogramCore.Compute({1.0,2,3,4,5,6,7},{"A","A","A","B","B","B","B"},options)
        Dim appearance As New CategoricalHistogramAppearance With {.ChartTitle="Synthetic distribution",.XAxisTitle="Measurement"}
        Dim description=CategoricalHistogramExcel.ChartDescription(result,appearance),bound As New List(Of Double())
        CategoricalHistogramExcel.BindPreparedSeries(result,appearance,
            Sub(name,categories,values,chartKind,fill,transparency,outline,weight)
                bound.Add(DirectCast(values.Clone(),Double()))
            End Sub)
        Assert.AreEqual(2,bound.Count)
        StringAssert.Contains(description,"A") : StringAssert.Contains(description,"B")
        StringAssert.Contains(description,"no confidence intervals")
        Select Case mode
            Case 0
                StringAssert.Contains(description,"each normalized independently")
                CollectionAssert.AreEqual(result.Series(0).PerGroupDensity,bound(0))
            Case 1
                StringAssert.Contains(description,"normalized together over all groups")
                CollectionAssert.AreEqual(result.Series(0).PooledDensityContribution,bound(0))
            Case 2
                StringAssert.Contains(description,"Raw frequencies")
                CollectionAssert.AreEqual(result.Series(0).Counts,bound(0))
            Case 3
                StringAssert.Contains(description,"Within-group percentages")
                StringAssert.Contains(description,If(horizontal,"Group 1 is left; group 2 is right","Group 1 is above zero; group 2 is below zero"))
                StringAssert.Contains(description,"Bar overlap is not a significance test")
                StringAssert.Contains(description,If(horizontal,"horizontal: Percent","horizontal: Measurement"))
                StringAssert.Contains(description,If(horizontal,"vertical: Measurement","vertical: Percent"))
                Assert.AreEqual(If(horizontal,-100.0R,100.0R),bound(0).Sum(),1E-12)
                Assert.AreEqual(If(horizontal,100.0R,-100.0R),bound(1).Sum(),1E-12)
        End Select
        Capture("categorical-semantic-" & mode & "-" & horizontal & ".txt",{description})
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub CdfDescriptionUsesActuallyPreparedEmpiricalAndFittedRoles(mode As Integer)
        For Each medianRanks In {False,True}
            Dim options As New CumulativeDistributionPlotOptions With {.Mode=CType(mode,CumulativeDistributionPlotMode),
                .EmpiricalMethod=If(medianRanks,CumulativeDistributionEmpiricalMethod.MinitabMedianRank,CumulativeDistributionEmpiricalMethod.ExactEcdf)}
            Dim result=CumulativeDistributionPlotCore.Compute({1.0,2,3,4,5,6,7,8},"sample α",options)
            Dim appearance As New CumulativeDistributionPlotAppearance With {.ShowLegend=False}
            Dim description=CumulativeDistributionPlotExcel.ChartDescription({result},appearance,False)
            StringAssert.Contains(description,"sample α")
            StringAssert.Contains(description,"Percent")
            StringAssert.Contains(description,"not confidence bands or significance thresholds")
            Assert.AreEqual(mode<>2,description.Contains(options.EmpiricalMethod.ToString()))
            Assert.AreEqual(mode<>0,description.Contains("Normal"))
            Capture("cdf-semantic-" & mode & "-" & medianRanks & ".txt",{description})
        Next
    End Sub

    <TestMethod>
    Public Sub BlankLegacyTitlesGetFamilyDescriptionsWithoutEnablingVisibleTitles()
        Dim histogram As New graphics.Histogram({1.0,2,3,4,5})
        histogram.compute(False,"(Sturges)",False,False)
        Dim histogramChart As New HistogramRenderCommandTests.HistogramChartRecord,description As String=Nothing
        histogram.RenderAllocatedChart(histogramChart,"",False,
            Sub(owned,q1,median,q3,low,high,outliers,xmin,xmax,ymin,ymax,centre,halfHeight)
            End Sub,Sub(value) description=value)
        Assert.AreEqual(" [raw bins]",histogramChart.ChartTitle.Text,"The existing raw-bin title marker is preserved even when the optional input caption is empty.")
        StringAssert.Contains(description,"Histogram")
        Dim box As New graphics.BoxPlot(New Double()(){New Double(){1,2,3,4,5}},{"A"}) With {.ChartTitle=""}
        box.Calculate() : box.CalcForPlotting()
        Dim boxShape As New StandardBoxPlotCommandTests.RecordedBoxShape
        box.RenderAllocatedBox(boxShape,Nothing,BoxPlotDataCore.Axis({1.0R},{5.0R}))
        Assert.AreEqual("",boxShape.Chart.ChartTitle.Text)
        StringAssert.Contains(boxShape.AlternativeText,"Box and Whiskers plot")
        Dim categorical=CategoricalHistogramCore.Compute({1.0,2,3,4},{"A","A","B","B"},New CategoricalHistogramOptions)
        Dim catAppearance As New CategoricalHistogramAppearance With {.ChartTitle=""}
        StringAssert.Contains(CategoricalHistogramExcel.ChartDescription(categorical,catAppearance),"Categorical histogram")
        Assert.AreEqual("",catAppearance.ChartTitle)
        Dim violin=ViolinPlotCore.Compute({1.0,1,2,2},{"A","A","B","B"})
        Dim violinAppearance As New ViolinPlotAppearance With {.ChartTitle="",.ConnectMeans=True,.ConnectMinima=True,.ConnectMaxima=True}
        Assert.AreEqual("",ViolinPlotExcel.ChartCaption(violinAppearance))
        description=ViolinPlotExcel.ChartDescription(violin,violinAppearance)
        StringAssert.Contains(description,"Violin plot")
        StringAssert.Contains(description,"Descriptive connections: means; minima; maxima")
        Dim cdf=CumulativeDistributionPlotCore.Compute({1.0,2,3,4,5},"A",New CumulativeDistributionPlotOptions With {.Mode=CumulativeDistributionPlotMode.EmpiricalOnly})
        Dim cdfAppearance As New CumulativeDistributionPlotAppearance With {.ChartTitle=""}
        StringAssert.Contains(CumulativeDistributionPlotExcel.ChartDescription({cdf},cdfAppearance,False),"Empirical cumulative distribution")
        Assert.AreEqual("",cdfAppearance.ChartTitle)
    End Sub

    Friend NotInheritable Class QqState
        Public ReadOnly Events As New List(Of String)
        Public ReadOnly Titles As New List(Of String)
        Public ReadOnly Names As New List(Of String)
        Public ReadOnly X As New List(Of Double())
        Public ReadOnly Y As New List(Of Double())
        Public Description As String
        Public FailDescription As Boolean
        Public Deletes As Integer
        Public SeriesCount As Integer
        Friend CallHandler As Func(Of Type,IMethodCallMessage,Tuple(Of Boolean,Object))
    End Class

    'No-PIA ChartFormat is a marker interface in the shipping assembly. Native Fill/Line
    'are late-bound IDispatch members. These public managed records expose only the
    'used effect-boundary properties, without activating COM or changing source commands.
    Public Class ManagedFormatColor
        Public Property RGB As Integer
        Public Property TintAndShade As Double
        Public Property Brightness As Double
    End Class
    Public Class ManagedFormatPart
        Public Property Visible As Object
        Public SolidCalls As Integer
        Public Sub Solid()
            SolidCalls+=1
        End Sub
        Public Property Weight As Double
        Public Property EndArrowheadStyle As Integer
        Public Property Transparency As Double
        Public ReadOnly Property ForeColor As New ManagedFormatColor
        Public DashChanged As Action(Of Integer)
        Private dash As Integer
        Public Property DashStyle As Integer
            Get
                Return dash
            End Get
            Set(value As Integer)
                dash=value : DashChanged?.Invoke(value)
            End Set
        End Property
    End Class
    Public Class ManagedFormatRecord
        Public ReadOnly Property Fill As New ManagedFormatPart
        Public ReadOnly Property Line As New ManagedFormatPart
    End Class
    Private Shared ReadOnly FormatTypes As New Dictionary(Of Type,Type)
    Friend Shared Function CreateManagedFormat(marker As Type) As ManagedFormatRecord
        SyncLock FormatTypes
            Dim actual As Type=Nothing
            If Not FormatTypes.TryGetValue(marker,actual) Then
                If Not marker.IsInterface OrElse marker.GetMethods().Length<>0 Then Throw New InvalidOperationException("The managed recorder requires the installed empty No-PIA ChartFormat marker interface.")
                Dim assembly=AppDomain.CurrentDomain.DefineDynamicAssembly(New AssemblyName("ManagedChartFormat" & FormatTypes.Count.ToString(CultureInfo.InvariantCulture)),AssemblyBuilderAccess.Run)
                Dim moduleBuilder=assembly.DefineDynamicModule("ManagedChartFormat")
                Dim builder=moduleBuilder.DefineType("ManagedChartFormat",TypeAttributes.Public Or TypeAttributes.Class,GetType(ManagedFormatRecord))
                builder.AddInterfaceImplementation(marker)
                builder.DefineDefaultConstructor(MethodAttributes.Public)
                actual=builder.CreateType()
                FormatTypes.Add(marker,actual)
            End If
            Return DirectCast(Activator.CreateInstance(actual),ManagedFormatRecord)
        End SyncLock
    End Function

    'Only managed interface proxies. No Excel activation or native window exists.
    Friend NotInheritable Class QqProxy
        Inherits RealProxy
        Private ReadOnly kind As Type
        Private ReadOnly state As QqState
        Public Sub New(kind As Type,state As QqState)
            MyBase.New(kind)
            Me.kind=kind : Me.state=state
        End Sub
        Private Function Proxy(t As Type) As Object
            Return New QqProxy(t,state).GetTransparentProxy()
        End Function
        Private Shared InstalledExcelInterop As Assembly
        Private Shared Function NativeMetadataContract(interfaceKind As Type) As Type
            If interfaceKind.Namespace<>"Microsoft.Office.Interop.Excel" Then Return interfaceKind
            SyncLock GetType(QqProxy)
                If InstalledExcelInterop Is Nothing Then
                    Dim component=Path.GetFullPath(Path.Combine(Path.GetDirectoryName(GetType(AppGlobals).Assembly.Location),"..","..","..","packages","Microsoft.Office.Interop.Excel.15.0.4795.1001","lib","net20","Microsoft.Office.Interop.Excel.dll"))
                    InstalledExcelInterop=Assembly.LoadFrom(component)
                End If
                Dim complete=InstalledExcelInterop.GetType(interfaceKind.FullName,True)
                If Not complete.IsInterface OrElse complete.GUID<>interfaceKind.GUID OrElse Not complete.IsEquivalentTo(interfaceKind) Then Throw New InvalidOperationException("Installed Interop metadata does not match the managed native contract.")
                If complete.GetMethods().Length=0 Then
                    'Excel coclass aliases such as Chart inherit their default interface.
                    'VB late binding reflects only directly declared members. Expose the
                    'same-GUID installed default interface, not a fabricated member set.
                    Dim defaults=complete.GetInterfaces().Where(Function(candidate) candidate.GUID=complete.GUID AndAlso candidate.GetMethods().Length>0).ToArray()
                    If defaults.Length=1 Then Return defaults(0)
                    If defaults.Length>1 Then Throw New InvalidOperationException("Installed Interop has ambiguous native default interfaces.")
                End If
                Return complete
            End SyncLock
        End Function

        Public Overrides Function Invoke(message As IMessage) As IMessage
            Dim callInfo=DirectCast(message,IMethodCallMessage)
            Try
                Dim method=DirectCast(callInfo.MethodBase,MethodInfo),value As Object=Nothing
                Dim commandKind=GetType(QqProxy).Assembly.GetType(kind.FullName,False)
                If commandKind Is Nothing OrElse Not commandKind.IsEquivalentTo(kind) Then commandKind=kind
                state.Events.Add(commandKind.Name & "." & method.Name)
                If state.CallHandler IsNot Nothing Then
                    Dim handled=state.CallHandler(commandKind,callInfo)
                    If handled IsNot Nothing AndAlso handled.Item1 Then Return New ReturnMessage(handled.Item2,Nothing,0,callInfo.LogicalCallContext,callInfo)
                End If
                Select Case method.Name
                    'This managed test adapter exposes the installed COM default-interface
                    'metadata needed by VB late binding. It is not a native GetType observation.
                    Case "GetType" : value=NativeMetadataContract(kind)
                    Case "get_Format" : value=CreateManagedFormat(GetType(InteropExcel.ChartFormat))
                    Case "get_Shapes" : value=Proxy(GetType(InteropExcel.Shapes))
                    Case "AddChart" : value=Proxy(GetType(InteropExcel.Shape))
                    Case "get_Chart" : value=Proxy(GetType(InteropExcel.Chart))
                    Case "get_Parent" : value=Proxy(GetType(InteropExcel.ChartObject))
                    Case "SeriesCollection"
                        If callInfo.ArgCount>0 AndAlso TypeOf callInfo.Args(0) Is Integer Then
                            value=Proxy(GetType(InteropExcel.Series))
                        Else
                            value=Proxy(GetType(InteropExcel.SeriesCollection))
                        End If
                    Case "get_Count" : value=state.SeriesCount
                    Case "NewSeries"
                        state.SeriesCount+=1 : value=Proxy(GetType(InteropExcel.Series))
                    Case "Item", "get_Item", "_Default", "get__Default"
                        value=Proxy(GetType(InteropExcel.Series))
                    Case "Axes" : value=Proxy(GetType(InteropExcel.Axis))
                    Case "set_Text"
                        If commandKind Is GetType(InteropExcel.ChartTitle) Then state.Titles.Add(CStr(callInfo.Args(0)))
                    Case "set_Name"
                        If commandKind Is GetType(InteropExcel.Series) Then state.Names.Add(CStr(callInfo.Args(0)))
                    Case "set_XValues" : state.X.Add(DirectCast(DirectCast(callInfo.Args(0),Double()).Clone(),Double()))
                    Case "set_Values" : state.Y.Add(DirectCast(DirectCast(callInfo.Args(0),Double()).Clone(),Double()))
                    Case "set_AlternativeText"
                        If state.FailDescription Then Throw New InvalidOperationException("synthetic alternative-text failure")
                        state.Description=CStr(callInfo.Args(0))
                    Case "Delete"
                        If commandKind Is GetType(InteropExcel.Shape) OrElse commandKind Is GetType(InteropExcel.ChartObject) Then state.Deletes+=1
                    Case Else
                        If method.ReturnType.IsInterface Then
                            value=Proxy(method.ReturnType)
                        ElseIf method.ReturnType.IsValueType AndAlso method.ReturnType IsNot GetType(Void) Then
                            value=Activator.CreateInstance(method.ReturnType)
                        End If
                End Select
                Return New ReturnMessage(value,Nothing,0,callInfo.LogicalCallContext,callInfo)
            Catch failure As Exception
                Return New ReturnMessage(failure,callInfo)
            End Try
        End Function
    End Class

    <DataTestMethod>
    <DataRow("Blom","SPSS")> <DataRow("Blom","OLS")> <DataRow("Blom","R")>
    <DataRow("Rankit","SPSS")> <DataRow("Rankit","OLS")> <DataRow("Rankit","R")>
    <DataRow("Van Der Waerden","SPSS")> <DataRow("Van Der Waerden","OLS")> <DataRow("Van Der Waerden","R")>
    Public Sub ActualOrdinaryQqRoutesConsumeSelectedMethodsAndExactStoredGeometry(score As String,line As String)
        Dim plot As New graphics.NormalPlot({4.0,1,4,2,1},"sample α <x>")
        plot.compute(score) : plot.computeRefLIne(line)
        Dim before=plot.PlotSeries()
        For Each explicitAnchor In {False,True}
            Dim state As New QqState,worksheet=DirectCast(New QqProxy(GetType(InteropExcel.Worksheet),state).GetTransparentProxy(),InteropExcel.Worksheet)
            If explicitAnchor Then
                plot.addChartAt(worksheet,123,456)
            Else
                plot.addChart(worksheet)
            End If
            Assert.AreEqual(0,state.Deletes)
            Assert.AreEqual(2,state.SeriesCount)
            StringAssert.Contains(state.Titles.Last(),score & " scores / " & line & " reference")
            StringAssert.Contains(state.Description,score & " normal scores")
            StringAssert.Contains(state.Description,line & " descriptive reference line")
            StringAssert.Contains(state.Description,"no confidence band or normality-test decision")
            Assert.AreEqual("Descriptive reference: " & line,state.Names.Last())
            CollectionAssert.AreEqual(before.X,state.X(0)) : CollectionAssert.AreEqual(before.Y,state.Y(0))
            CollectionAssert.AreEqual(before.ReferenceX,state.X(1)) : CollectionAssert.AreEqual(before.ReferenceY,state.Y(1))
            Assert.AreEqual(2,state.Events.Where(Function(item) item.EndsWith("set_AlternativeText")).Count(),"The shared scatter description is finalized once with the selected Q-Q reference roles.")
            Assert.IsTrue(state.Events.FindLastIndex(Function(item) item.EndsWith("set_AlternativeText"))>state.Events.FindLastIndex(Function(item) item.EndsWith("set_Values")))
            Capture("qq-semantic-" & score.Replace(" ","-") & "-" & line & "-" & explicitAnchor & ".txt",state.Events.Concat(state.Titles).Concat(state.Names).Concat({state.Description}))
        Next
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualOrdinaryQqAnnotationFailureDeletesOnlyAllocatedObject(explicitAnchor As Boolean)
        Dim plot As New graphics.NormalPlot({1.0,2,3,4,5},"sample")
        plot.compute("Blom") : plot.computeRefLIne("SPSS")
        Dim state As New QqState With {.FailDescription=True},prior As New QqState
        Dim worksheet=DirectCast(New QqProxy(GetType(InteropExcel.Worksheet),state).GetTransparentProxy(),InteropExcel.Worksheet)
        Assert.ThrowsException(Of InvalidOperationException)(Sub()
            If explicitAnchor Then
                plot.addChartAt(worksheet,123,456)
            Else
                plot.addChart(worksheet)
            End If
        End Sub)
        Assert.AreEqual(1,state.Deletes)
        Assert.AreEqual(0,prior.Deletes)
    End Sub

    <TestMethod>
    Public Sub ManagedInteropProxyGetTypeReturnsItsActualInterfaceMetadata()
        Dim state As New QqState
        Dim embedded As Object=New QqProxy(GetType(InteropExcel.Chart),state).GetTransparentProxy()
        Dim contract=embedded.GetType()
        Assert.AreEqual("Microsoft.Office.Interop.Excel._Chart",contract.FullName)
        Assert.AreEqual("Microsoft.Office.Interop.Excel",contract.Assembly.GetName().Name)
        Assert.AreEqual(GetType(InteropExcel.Chart).GUID,contract.GUID)
        Assert.IsTrue(contract.IsEquivalentTo(GetType(InteropExcel._Chart)))
        Assert.IsNotNull(contract.GetProperty("ChartArea"),"The independent installed default contract must include ChartArea.")
        Assert.IsNotNull(contract.GetMethod("SeriesCollection"))
        Assert.IsTrue(state.Events.Contains("Chart.GetType"),"The actual Object.GetType invocation must cross the managed recorder.")
        Dim commands As New LegacyInteropChartCommandTests.NativeCommands
        Dim full As Object=commands.Native(Of InteropExcel.Chart)()
        Assert.AreEqual("Microsoft.Office.Interop.Excel",full.GetType().Assembly.GetName().Name)
        Assert.AreEqual("Microsoft.Office.Interop.Excel._Chart",full.GetType().FullName)
        Assert.IsTrue(full.GetType().IsEquivalentTo(GetType(InteropExcel._Chart)))
        Assert.IsTrue(commands.Events.Contains("Chart.GetType"))
        Assert.IsNull(AppGlobals.app)
    End Sub
End Class
