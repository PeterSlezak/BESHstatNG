Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.ExcelCommon
Imports BESHStatNG.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MannWhitney59AdapterTests
    Friend Class BoundedReader
        Inherits DunnettInputFollowupTests.GridReader
        Implements IColumnBounds59
        Public Function BoundColumn(address As String) As String Implements IColumnBounds59.BoundColumn
            Return MannWhitneyRangeReader59.ResolveBound(address,Function(qualified)
                Dim col=WindowsInputRanges55.Columns(qualified)(0).StartColumn
                Finds.Add(qualified)
                Return Cells.Keys.Where(Function(k) k.StartsWith(col & ":",StringComparison.Ordinal)).Select(Function(k) Integer.Parse(k.Split(":"c)(1))).DefaultIfEmpty(1).Max()
            End Function)
        End Function
    End Class
    Public Class Fill
        Inherits FriedmanPlots52AdapterTests.StyleFill52
        Public Property Transparency As Single
        Public Sub Solid()
        End Sub
    End Class
    Public Class Format
        Public Property Fill As New Fill
        Public Property Line As New FriedmanPlots52AdapterTests.StyleLine52
    End Class
    Public Class Border
        Public Property Color As Integer
    End Class
    Public Class Series
        Public Property Name As String
        Public Property XValues As Object
        Public Property Values As Object
        Public Property ChartType As Integer
        Public Property Format As New Format
        Public Property Border As New Border
    End Class
    Public Class Collection
        Public ReadOnly Items As New List(Of Series)
        Public ReadOnly Property Count As Integer
            Get
                Return Items.Count
            End Get
        End Property
        Public Sub NewSeries()
            Items.Add(New Series)
        End Sub
        Default Public ReadOnly Property Item(index As Integer) As Series
            Get
                Return Items(index)
            End Get
        End Property
    End Class
    Public Class Ticks
        Public Property NumberFormat As String
    End Class
    Public Class Axis
        Inherits DunnettMcpFollowupTests.Axis55
        Public Property TickLabels As New Ticks
    End Class
    Public Class Group
        Public Property GapWidth As Integer
        Public Property Overlap As Integer
    End Class
    Public Class Legend
        Public Property Position As Integer
    End Class
    Public Class Area
        Public Property AutoScaleFont As Boolean
    End Class
    Public Class Chart
        Public Property ChartType As Integer
        Public Property PlotVisibleOnly As Boolean
        Public Property HasTitle As Boolean
        Public Property ChartTitle As New DunnettMcpFollowupTests.Title55
        Public Property HasLegend As Boolean
        Public Property Legend As New Legend
        Public Property ChartArea As New Area
        Public ReadOnly Series As New Collection
        Public ReadOnly X As New Axis,Y As New Axis,Group As New Group
        Public Refreshed As Boolean
        Public Function SeriesCollection() As Collection
            Return Series
        End Function
        Public Function Axes(kind As Integer,group As Integer) As Axis
            Return If(kind=1,X,Y)
        End Function
        Public Function ChartGroups(index As Integer) As Group
            Return Group
        End Function
        Public Sub Refresh()
            Refreshed=True
        End Sub
    End Class
    Public Class Shape
        Public Property Chart As New Chart
        Public Deleted As Boolean
        Public Sub Delete()
            Deleted=True
        End Sub
    End Class
    <TestMethod>
    Public Sub ActualSharedVerticalRendererReceivesPooledRanksAndExistingCommands()
        Dim mw As New nonparametric.MannWhitney({New Double(){1,2,2,5},New Double(){2,4,6}},"A","B")
        mw.Compute() : Dim shape As New Shape
        CategoricalHistogramExcel.Render(mw.RankHistogram,CategoricalHistogramExcel.RankAppearance(),314,987,720,440,Function(kind,x,y,w,h)
                                                                                                                                  Assert.AreEqual(51,kind)
                                                                                                                                  Assert.AreEqual(314.0,x) : Assert.AreEqual(987.0,y)
                                                                                                                                  Return shape
                                                                                                                              End Function)
        Assert.AreEqual(51,shape.Chart.ChartType)
        CollectionAssert.AreEqual(New Double(){25,50,0,25,0},DirectCast(shape.Chart.Series.Items(0).Values,Double()))
        CollectionAssert.AreEqual(New Double(){0,-100/3.0,-100/3.0,0,-100/3.0},DirectCast(shape.Chart.Series.Items(1).Values,Double()))
        CollectionAssert.AreEqual(New Double(){1,3,5,6,7},DirectCast(shape.Chart.Series.Items(1).XValues,Double()))
        Assert.AreEqual(-shape.Chart.Y.MaximumScale,shape.Chart.Y.MinimumScale)
        Assert.AreEqual(0.0,shape.Chart.Y.CrossesAt)
        Assert.AreEqual("0.##;0.##;0",shape.Chart.Y.TickLabels.NumberFormat)
        Assert.AreEqual(-4134,shape.Chart.X.TickLabelPosition)
        Assert.AreEqual(100,shape.Chart.Group.Overlap) : Assert.AreEqual(30,shape.Chart.Group.GapWidth)
        Assert.IsTrue(shape.Chart.HasLegend AndAlso shape.Chart.Refreshed)
        Assert.AreEqual("Pooled midrank",shape.Chart.X.AxisTitle.Text)
        Assert.AreEqual("Within-group percentage",shape.Chart.Y.AxisTitle.Text)
        Dim path=Environment.GetEnvironmentVariable("BESH_5961_CAPTURE")
        If Not String.IsNullOrEmpty(path) Then
            IO.Directory.CreateDirectory(path)
            IO.File.WriteAllText(IO.Path.Combine(path,"rank59.svg"),MannWhitneyRankSvg59.Build(mw.RankHistogram))
            IO.File.WriteAllText(IO.Path.Combine(path,"rank59-record.xml"),New Xml.Linq.XElement("chart",New Xml.Linq.XAttribute("type",shape.Chart.ChartType),New Xml.Linq.XAttribute("minimum",shape.Chart.Y.MinimumScale),New Xml.Linq.XAttribute("maximum",shape.Chart.Y.MaximumScale),New Xml.Linq.XAttribute("overlap",shape.Chart.Group.Overlap),shape.Chart.Series.Items.Select(Function(s) New Xml.Linq.XElement("series",New Xml.Linq.XAttribute("name",s.Name),DirectCast(s.Values,Double()).Select(Function(v) New Xml.Linq.XElement("value",v))))).ToString())
        End If
    End Sub
    <TestMethod>
    Public Sub AllOriginalModesKeepPayloadAndCancellationOwnsOnlyNewChart()
        For Each mode In {CategoricalHistogramPlotType.BarsWithLegend,CategoricalHistogramPlotType.StackedBar,CategoricalHistogramPlotType.DifferentSampleSizes,CategoricalHistogramPlotType.Comparative}
            For Each orientation In {CategoricalHistogramComparativeOrientation.Vertical,CategoricalHistogramComparativeOrientation.Horizontal}
                Dim data=CategoricalHistogramCore.Compute({1.0,2,3,4},New String(){"A","A","B","B"},New CategoricalHistogramOptions With {.PlotType=mode,.ComparativeOrientation=orientation}),shape As New Shape
                CategoricalHistogramExcel.Render(data,Nothing,314,987,720,440,Function(kind,x,y,w,h) shape)
                For i=0 To 1
                    Dim expected=data.Series(i).PlotValues
                    If mode=CategoricalHistogramPlotType.Comparative AndAlso i=If(orientation=CategoricalHistogramComparativeOrientation.Vertical,1,0) Then expected=expected.Select(Function(v) -v).ToArray()
                    CollectionAssert.AreEqual(expected,DirectCast(shape.Chart.Series.Items(i).Values,Double()))
                Next
                Assert.AreEqual(If(mode=CategoricalHistogramPlotType.StackedBar,52,If(mode=CategoricalHistogramPlotType.Comparative AndAlso orientation=CategoricalHistogramComparativeOrientation.Horizontal,57,51)),shape.Chart.ChartType)
            Next
        Next
        Dim spec=CategoricalHistogramCore.Compute({1.0,2},New String(){"A","B"}),owned As New Shape,prior As New Shape,count=0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() CategoricalHistogramExcel.Render(spec,Nothing,0,0,720,440,Function(t,x,y,w,h) owned,Function()
                                                                                                                                                          count+=1 : Return count=2
                                                                                                                                                      End Function))
        Assert.IsTrue(owned.Deleted) : Assert.IsFalse(prior.Deleted)
        owned=New Shape
        Assert.ThrowsException(Of NullReferenceException)(Sub() CategoricalHistogramExcel.Render(spec,Nothing,0,0,720,440,Function(t,x,y,w,h)
                                                                                                                                 owned.Chart=Nothing : Return owned
                                                                                                                             End Function))
        Assert.IsTrue(owned.Deleted)
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualTwoGroupAcquisitionWholeBoundedAndDesignerOff(wide As Boolean)
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            Assert.IsFalse(form.ckMannWhitneyRankHistogram.Checked)
            Assert.IsTrue(form.ckMannWhitneyRankHistogram.Enabled)
            Assert.IsFalse(form.ckMannWhitneyRankHistogram.Bounds.IntersectsWith(form.spinBtnAlpha.Bounds))
            Assert.IsFalse(form.ckMannWhitneyRankHistogram.Bounds.IntersectsWith(form.lblAlpha.Bounds))
            Assert.IsTrue(form.ckMannWhitneyRankHistogram.Right<form.TabPage_Options.Width)
            Dim reader As New BoundedReader
            reader.Put(1,1,If(wide,"A","Group")) : reader.Put(1,2,If(wide,"B","Value"))
            Dim first As Double()={1,2,2,5},second As Double()={2,4,6}
            For i=0 To 3
                reader.Put(i+2,1,If(wide,DirectCast(first(i),Object),"A"))
                If Not wide Then reader.Put(i+2,2,first(i))
            Next
            If wide Then
                reader.Put(2,2,2.0) : reader.Put(4,2,4.0) : reader.Put(5,2,6.0)
            Else
                For Each row In {6,7,8,9} : reader.Put(row,1,"B") : Next
                reader.Put(6,2,2.0) : reader.Put(8,2,4.0) : reader.Put(9,2,6.0)
            End If
            form.GroupedRangeReader55=reader
            form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
            Dim runs As New List(Of TwoGroupsData)
            For Each bounded In {True,False}
                form.RefEdit1.txtAddress.Text="'Sheet7'!" & If(bounded,"A1:A9","$A:$A")
                form.RefEdit2.txtAddress.Text="'Sheet7'!" & If(bounded,"B1:B9","$B:$B")
                Dim message="" : runs.Add(form.AcquireMannWhitneyInput59(message))
                Assert.AreEqual("",message)
                CollectionAssert.AreEqual(first,runs.Last().X1) : CollectionAssert.AreEqual(second,runs.Last().X2)
            Next
            CollectionAssert.AreEqual(runs(0).X1,runs(1).X1) : CollectionAssert.AreEqual(runs(0).X2,runs(1).X2)
            Assert.IsTrue(reader.MaxReadRows<=9)
        End Using
        Using other As New UibyID(HelpTopic.OneWayANOVA)
            Assert.IsFalse(other.ckMannWhitneyRankHistogram.Visible)
        End Using
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)>
    Public Sub ActualProducerKeepsEveryLegacyTableCellTypeFormatAndFlagCombination(mask As Integer)
        For Each n In {6,26}
            For Each alpha In {.05,.01}
                Dim raw={Enumerable.Range(1,n).Select(Function(i) CDbl(i)).ToArray(),Enumerable.Range(2,n-1).Select(Function(i) CDbl(i)).ToArray()},names={"first","second"},shift=(mask And 1)<>0,desc=(mask And 2)<>0,box=(mask And 4)<>0
                Dim baseline As New nonparametric.MannWhitney(raw.Select(Function(g) DirectCast(g.Clone(),Double())).ToArray(),names(0),names(1))
                baseline.Compute() : If shift Then baseline.ComputeShift(alpha)
                Dim expected=baseline.wrapResults()
                Dim legacy As New MultiGroupsUnpairedData With {.X=raw.Select(Function(g) DirectCast(g.Clone(),Double())).ToArray(),.varNames=names}
                If desc Then expected.Add(WindowsAssumptionReportAdapter.Descriptive(legacy))
                If box Then
                    Dim summary=DirectCast(Activator.CreateInstance(GetType(graphics.BoxPlot),New Object(){legacy.X,names,Nothing,""}),graphics.BoxPlot)
                    summary.Calculate() : summary.CalcForPlotting() : expected.Add(summary.wrapResults())
                End If
                For Each plot In {False,True}
                    Dim actual=WindowsMannWhitney59.Prepare(New MultiGroupsUnpairedData With {.X=raw.Select(Function(g) DirectCast(g.Clone(),Double())).ToArray(),.varNames=names},shift,desc,box,plot,alpha)
                    Assert.AreEqual(expected.Count,actual.Tables.Count)
                    For t=0 To expected.Count-1 : AssumptionReport06AdapterTests.Same(expected(t),actual.Tables(t)) : Next
                    Assert.AreEqual(plot,actual.RankHistogram IsNot Nothing)
                    If plot Then Assert.IsTrue(actual.RankHistogram.Available)
                Next
            Next
        Next
    End Sub
    <DataTestMethod> <DataRow("success")> <DataRow("decline")> <DataRow("write-fault")> <DataRow("chart-fault")> <DataRow("cancel")>
    Public Sub ShippingOptionalOutputBoundaryGatesWriterBoxPlacementAndChart(mode As String)
        Dim events As New List(Of String),wrote=False
        Try
            OptionalChartOutput61.Execute(Function() mode<>"decline",Sub()
                events.Add("write")
                If mode="write-fault" Then Throw New InvalidOperationException("write fault")
                wrote=True
            End Sub,Function()
                events.Add("box") : Return 1600.0
            End Function,Sub(top)
                events.Add("chart") : Assert.IsTrue(wrote) : Assert.AreEqual(1624.0,top)
                If mode="chart-fault" Then Throw New InvalidOperationException("chart fault")
            End Sub,Function()
                Assert.IsTrue(wrote) : Return 987.0
            End Function,Function() mode="cancel")
        Catch ex As InvalidOperationException
            Assert.IsTrue(mode="write-fault" OrElse mode="chart-fault")
        Catch ex As OperationCanceledException
            Assert.AreEqual("cancel",mode)
        End Try
        CollectionAssert.AreEqual(If(mode="success" OrElse mode="chart-fault",New String(){"write","box","chart"},If(mode="write-fault",New String(){"write"},New String(){})),events.ToArray())
        If mode="chart-fault" Then Assert.IsTrue(wrote)
        'IL verifies that the real Run methods call the exact tested policy/producer.
        For Each methodName In {"RunMannWhitney","RunHomogeneityVar"}
            Dim method=GetType(UibyID).GetMethod(methodName,Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic),bytes=method.GetMethodBody().GetILAsByteArray(),found=False
            For i=0 To bytes.Length-5
                If bytes(i)<>&H28 Then Continue For
                Try
                    If method.Module.ResolveMethod(BitConverter.ToInt32(bytes,i+1)).DeclaringType Is GetType(OptionalChartOutput61) Then found=True
                Catch ex As ArgumentException
                End Try
            Next
            Assert.IsTrue(found,methodName)
        Next
    End Sub
    <TestMethod>
    Public Sub SeparateWideSheetContextAndCombinedBudgetArePreservedBeforeReads()
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            Dim reader As New BoundedReader
            reader.Put(1,1,"A") : reader.Put(1,2,"B")
            reader.Put(2,1,1.0) : reader.Put(3,1,2.0) : reader.Put(4000,1,17.0)
            reader.Put(2,2,3.0) : reader.Put(3,2,4.0)
            form.GroupedRangeReader55=reader : form.optByColumn.Checked=True
            form.RefEdit1.txtAddress.Text="'Sheet7'!A:A" : form.RefEdit2.txtAddress.Text="'Other sheet'!B:B"
            Dim message="",data=form.AcquireMannWhitneyInput59(message)
            Assert.AreEqual("",message) : CollectionAssert.AreEqual(New Double(){1,2,17},data.X1)
            CollectionAssert.AreEqual(New Double(){3,4},data.X2)
            Assert.IsTrue(reader.Reads.Any(Function(a) a.Contains("Other sheet")))
            Assert.AreEqual(4000,reader.MaxReadRows)
            reader.Reads.Clear()
            form.RefEdit1.txtAddress.Text="'Sheet7'!A1:A6000" : form.RefEdit2.txtAddress.Text="'Other sheet'!B1:B6000"
            Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() form.AcquireMannWhitneyInput59(message))
            Assert.AreEqual(0,reader.Reads.Count)
        End Using
    End Sub
    <TestMethod>
    Public Sub RealOptionalInputGuardRejectsChangedDataOrUiAndFreezesBeforeOwnedOutput()
        Dim context As New DocumentLifecycleSnapshot("book","sheet","Sheet7"),current=True,doc As New WindowsDocumentLifecycle
        Dim lease=doc.Watch(Function() context)
        Using guard As New OptionalChartInputGuard61(doc,Function() current,{lease})
            guard.EnsureCurrent() : guard.NoticeDataChange("unrelated","sheet") : guard.EnsureCurrent()
            guard.NoticeDataChange("book","sheet")
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
        End Using
        doc=New WindowsDocumentLifecycle : lease=doc.Watch(Function() context)
        Using guard As New OptionalChartInputGuard61(doc,Function() current,{lease})
            guard.FreezeInput() : guard.EnsureCurrent()
            current=False
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
        End Using
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            form.OptionalChartLifecycle61=Function() New WindowsDocumentLifecycle
            form.RefEdit1.txtAddress.Text="'Sheet7'!A:A" : form.RefEdit2.txtAddress.Text="'Sheet7'!B:B"
            Using guard=form.CaptureOptionalChartInput61(True)
                guard.EnsureCurrent()
                form.RefEdit1.txtAddress.Text="'Sheet7'!C:C"
                Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
            End Using
        End Using
    End Sub
End Class
