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
        Public OnBounds As System.Action
        Public Function BoundColumn(address As String) As String Implements IColumnBounds59.BoundColumn
            OnBounds?.Invoke()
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
        Public Owner As Collection
        Public Sub Delete()
            Owner.Items.Remove(Me) : Owner.Deleted+=1
        End Sub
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
        Public InvalidIndexes As Integer, Created As Integer, Deleted As Integer, FailOnCreate As Integer
        Public Function NewSeries() As Series
            Created+=1
            Dim value=New Series With {.Owner=Me}
            Items.Add(value)
            If FailOnCreate=Created Then Throw New InvalidOperationException("injected NewSeries fault")
            Return value
        End Function
        Default Public ReadOnly Property Item(index As Integer) As Series
            Get
                If index<1 OrElse index>Count Then
                    InvalidIndexes+=1
                    Throw New ArgumentOutOfRangeException(NameOf(index),"Excel SeriesCollection is one-based.")
                End If
                Return Items(index-1)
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
        Assert.IsTrue(shape.Chart.HasLegend)
        Assert.IsFalse(shape.Chart.Refreshed,"Configured does not assert native painting; refresh is deferred.")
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
    Public Sub ActualTwoGroupAcquisitionWholeBoundedAndAutomaticDesignerPolicy(wide As Boolean)
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            Assert.IsNull(GetType(UibyID).GetField("ckMannWhitneyRankHistogram",Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Public))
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
            Assert.ThrowsException(Of InvalidOperationException)(Sub() other.PrepareMannWhitneyGui61(Nothing))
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
                    If method.Module.ResolveMethod(BitConverter.ToInt32(bytes,i+1)).Name="ExecuteOptionalChart61" Then found=True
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
    <TestMethod>
    Public Sub CorrectionStrictSeriesReturnContractDeletionAndFaultOwnership()
        Dim collection As New Collection,first=collection.NewSeries(),second=collection.NewSeries()
        Assert.AreSame(first,collection.Item(1)) : Assert.AreSame(second,collection.Item(2))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() collection.Item(0).ToString())
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() collection.Item(3).ToString())
        For Each initial In {0,3}
            For Each groups In {1,2,3}
                Dim shape As New Shape,prior As New Shape
                For j=1 To initial : shape.Chart.Series.NewSeries() : Next
                Dim spec=CategoricalHistogramCore.Compute(Enumerable.Range(1,groups*3).Select(Function(v) CDbl(v)).ToArray(),Enumerable.Range(0,groups*3).Select(Function(v) "g" & (v Mod groups)).ToArray())
                CategoricalHistogramExcel.Render(spec,Nothing,314,987,720,440,Function(t,x,y,w,h) shape)
                Assert.AreEqual(initial,shape.Chart.Series.Deleted)
                Assert.AreEqual(initial+groups,shape.Chart.Series.Created)
                Assert.AreEqual(groups,shape.Chart.Series.Count)
                Assert.AreEqual(0,shape.Chart.Series.InvalidIndexes)
                Assert.IsFalse(shape.Deleted OrElse prior.Deleted)
                For j=0 To groups-1
                    Assert.AreEqual(spec.Series(j).Name,shape.Chart.Series.Items(j).Name)
                    CollectionAssert.AreEqual(spec.Series(j).PlotValues,DirectCast(shape.Chart.Series.Items(j).Values,Double()))
                    Assert.AreNotEqual(0,CInt(shape.Chart.Series.Items(j).Format.Fill.Visible))
                Next
            Next
        Next
        For Each fault In {1,2}
            Dim owned As New Shape,prior As New Shape
            owned.Chart.Series.FailOnCreate=fault
            Dim spec=CategoricalHistogramCore.Compute({1.0,2,3,4},New String(){"A","A","B","B"})
            Assert.ThrowsException(Of InvalidOperationException)(Sub() CategoricalHistogramExcel.Render(spec,Nothing,0,0,720,440,Function(t,x,y,w,h) owned))
            Assert.AreEqual(fault,owned.Chart.Series.Created)
            Assert.IsTrue(owned.Deleted) : Assert.IsFalse(prior.Deleted)
        Next
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)>
    Public Sub CorrectionGuiAlwaysRequestsOneRankChartForEveryRemainingFlagCombination(mask As Integer)
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            form.ckEstimateOfShift.Checked=(mask And 1)<>0
            form.ckDescriptiveStatistics.Checked=(mask And 2)<>0
            form.ckBoxPlot.Checked=(mask And 4)<>0
            Dim raw={New Double(){1,2,2,5,7,8},New Double(){2,4,6,9,10,11}}
            Dim actual=form.PrepareMannWhitneyGui61(New MultiGroupsUnpairedData With {.X=raw,.varNames={"Starch","Cereals"}})
            Assert.IsNotNull(actual.RankHistogram) : Assert.IsTrue(actual.RankHistogram.Available)
            Dim optOut=WindowsMannWhitney59.Prepare(New MultiGroupsUnpairedData With {.X=raw,.varNames={"Starch","Cereals"}},form.ckEstimateOfShift.Checked,form.ckDescriptiveStatistics.Checked,form.ckBoxPlot.Checked,False,CDbl(form.spinBtnAlpha.Value))
            Assert.AreEqual(optOut.Tables.Count,actual.Tables.Count)
            For t=0 To actual.Tables.Count-1 : AssumptionReport06AdapterTests.Same(optOut.Tables(t),actual.Tables(t)) : Next
            For Each target In {"range","worksheet","workbook"}
                form.optOutputRange.Checked=target="range" : form.optWorksheet.Checked=target="worksheet" : form.optWorkbook.Checked=target="workbook"
                Dim acquired=""
                OptionalChartOutput61.AcquireTarget(form.SelectedOptionalDestination61(),Sub() acquired="workbook",Sub() acquired="worksheet",Sub() acquired="range")
                Assert.AreEqual(target,acquired)
                Dim wrote=0,charts=0,shape As New Shape
                form.ExecuteOptionalChart61(Nothing,Function() True,Sub() wrote+=1,If(actual.Box Is Nothing,Nothing,DirectCast(Function() 1600.0,Func(Of Double))),Sub(top)
                    charts+=1 : Assert.AreEqual(1,wrote)
                    Assert.AreEqual(If(actual.Box Is Nothing,1024.0,1624.0),top)
                    CategoricalHistogramExcel.Render(actual.RankHistogram,CategoricalHistogramExcel.RankAppearance(),314,top,720,440,Function(t,x,y,w,h) shape)
                End Sub,Function() 1000.0,Sub(ex) Assert.Fail(ex.ToString()))
                Assert.AreEqual(1,charts) : Assert.AreEqual(2,shape.Chart.Series.Created)
                Assert.AreEqual(0,shape.Chart.Series.InvalidIndexes)
            Next
        End Using
    End Sub
    <TestMethod>
    Public Sub CorrectionProductionGuardStartsBeforeAcquisitionRejectsReentryAndRetainsDestination()
        Dim source=New DocumentLifecycleSnapshot("source","data","Sheet7"),target=New DocumentLifecycleSnapshot("target","out","Output")
        Dim sourceDoc As New WindowsDocumentLifecycle,targetDoc As New WindowsDocumentLifecycle
        Dim sourceLease=sourceDoc.Watch(Function() source)
        targetDoc.Watch(Function() target)
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            form.OptionalChartLifecycle61=Function() sourceDoc : form.OptionalChartDestination61=Function() targetDoc
            form.optByColumn.Checked=True
            form.RefEdit1.txtAddress.Text="'Sheet7'!A:A" : form.RefEdit2.txtAddress.Text="'Sheet7'!B:B"
            Dim reader As New BoundedReader
            reader.Put(1,1,"Starch") : reader.Put(1,2,"Cereals")
            For r=2 To 7 : reader.Put(r,1,CDbl(r)) : reader.Put(r,2,CDbl(r+2)) : Next
            form.GroupedRangeReader55=reader
            Using guard=form.BeginOptionalChartRun61()
                Assert.ThrowsException(Of InvalidOperationException)(Sub() form.BeginOptionalChartRun61())
                reader.OnBounds=Sub() sourceLease.Invalidate(DocumentInvalidationReason.DocumentChanged)
                Dim errorText=""
                Assert.ThrowsException(Of DocumentLifecycleException)(Sub() form.AcquireGuardedMannWhitney61(errorText))
            End Using
        End Using
        sourceDoc=New WindowsDocumentLifecycle : targetDoc=New WindowsDocumentLifecycle
        sourceDoc.Watch(Function() source) : targetDoc.Watch(Function() target)
        Using guard As New OptionalChartInputGuard61(sourceDoc,Function() True,Nothing,targetDoc)
            guard.FreezeInput() : guard.EnsureCurrent()
            target=New DocumentLifecycleSnapshot("target","replacement","Output")
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
        End Using
        target=New DocumentLifecycleSnapshot("target","out","Output")
        sourceDoc=New WindowsDocumentLifecycle : targetDoc=New WindowsDocumentLifecycle
        targetDoc.Watch(Function() target)
        Using guard As New OptionalChartInputGuard61(sourceDoc,Function() True,Nothing,targetDoc)
            guard.FreezeInput()
            Dim wrote=False
            Using form As New UibyID(HelpTopic.MannWhitneyTest)
                Assert.ThrowsException(Of DocumentLifecycleException)(Sub() form.ExecuteOptionalChart61(guard,Function()
                    target=New DocumentLifecycleSnapshot("target","out","Output",available:=False) : Return True
                End Function,Sub() wrote=True,Nothing,Nothing,Function() 1000.0,Nothing))
            End Using
            Assert.IsFalse(wrote)
            guard.Dispose()
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
        End Using
    End Sub
    Private Class ProgressAction
        Implements IProgressReporter
        Friend Work As System.Action
        Public Sub Report(percent As Integer,Optional message As String=Nothing) Implements IProgressReporter.Report
            Work()
        End Sub
    End Class
    <TestMethod>
    Public Sub CorrectionProgressRetirementAndChartOnlyFailureAreDistinctFromWriteFailure()
        Dim current=True,doc As New WindowsDocumentLifecycle
        Using guard As New OptionalChartInputGuard61(doc,Function() current)
            Dim progress=New GuardedChartProgress61(guard,New ProgressAction With {.Work=Sub() current=False})
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() progress.Report(50))
        End Using
        Dim wrote=False,noticed=False
        OptionalChartOutput61.Execute(Function() True,Sub() wrote=True,Nothing,Sub(top) Throw New InvalidOperationException("draw"),Function() 987.0,Nothing,Sub(ex) noticed=True)
        Assert.IsTrue(wrote AndAlso noticed)
        'No new chart => no report-bottom read. Existing optional box remains.
        Dim boxes=0
        OptionalChartOutput61.Execute(Function() True,Sub() wrote=True,Function()
            boxes+=1 : Return 1600.0
        End Function,Nothing,Function()
            Throw New InvalidOperationException("must not read extent")
            Return 0.0
        End Function)
        Assert.AreEqual(1,boxes)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() OptionalChartOutput61.Execute(Function() True,Sub() wrote=True,Nothing,Sub(top) Throw New OperationCanceledException(),Function() 987.0,Nothing,Sub(ex) Assert.Fail("Cancellation must propagate")))
    End Sub
    <DataTestMethod> <DataRow(3,0)> <DataRow(4,1)>
    Public Sub CorrectionRetirementBeforeAfterSeriesCleansOnlyIncompleteOwnedChart(stopAt As Integer,created As Integer)
        Dim owned As New Shape,prior As New Shape,checkpoints=0
        Dim spec=CategoricalHistogramCore.Compute({1.0,2,3,4},New String(){"A","A","B","B"})
        Assert.ThrowsException(Of DocumentLifecycleException)(Sub() CategoricalHistogramExcel.Render(spec,Nothing,314,987,720,440,Function(t,x,y,w,h) owned,Function()
            checkpoints+=1
            If checkpoints=stopAt Then Throw New DocumentLifecycleException(DocumentInvalidationReason.WorkbookClosed)
            Return False
        End Function))
        Assert.AreEqual(created,owned.Chart.Series.Created)
        Assert.IsTrue(owned.Deleted) : Assert.IsFalse(prior.Deleted)
    End Sub
    <TestMethod>
    Public Sub CorrectionAutomaticGuiLimitKeepsValidReportAndNoChartExtentRead()
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            form.ckEstimateOfShift.Checked=False : form.ckDescriptiveStatistics.Checked=False : form.ckBoxPlot.Checked=False
            Dim data As New MultiGroupsUnpairedData With {.X={Enumerable.Range(1,130).Select(Function(j) CDbl(j)).ToArray(),Enumerable.Range(131,130).Select(Function(j) CDbl(j)).ToArray()},.varNames={"first","second"}}
            Dim prepared=form.PrepareMannWhitneyGui61(data)
            Assert.IsFalse(prepared.RankHistogram.Available)
            Assert.IsTrue(prepared.Tables.Count>0)
            Assert.IsFalse(String.IsNullOrWhiteSpace(prepared.RankHistogram.Diagnostic))
            Dim writes=0
            form.ExecuteOptionalChart61(Nothing,Function() True,Sub() writes+=1,Nothing,Nothing,Function()
                Assert.Fail("Unavailable chart must not read chart extents.") : Return 0.0
            End Function,Sub(ex) Assert.Fail(ex.ToString()))
            Assert.AreEqual(1,writes)
        End Using
    End Sub
    <TestMethod>
    Public Sub CorrectionReportedHAndGWholeColumnNewWorksheetAllOptionsRoute()
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            form.OptionalChartLifecycle61=Function() New WindowsDocumentLifecycle
            form.optByColumn.Checked=True : form.optWorksheet.Checked=True
            form.ckEstimateOfShift.Checked=True : form.ckDescriptiveStatistics.Checked=True : form.ckBoxPlot.Checked=True
            form.spinBtnAlpha.Value=.05D
            form.RefEdit1.txtAddress.Text="'xyz'!$H:$H" : form.RefEdit2.txtAddress.Text="'xyz'!$G:$G"
            Dim reader As New BoundedReader
            reader.Put(1,8,"Starch") : reader.Put(1,7,"Cereals")
            For j=2 To 7 : reader.Put(j,8,CDbl(j)) : reader.Put(j,7,CDbl(j+2)) : Next
            form.GroupedRangeReader55=reader
            Using guard=form.BeginOptionalChartRun61()
                Dim errorText="",input=form.AcquireGuardedMannWhitney61(errorText)
                Assert.AreEqual("",errorText) : Assert.AreEqual(2,reader.Reads.Count) : Assert.AreEqual(7,reader.MaxReadRows)
                Dim actual=form.PrepareMannWhitneyGui61(New MultiGroupsUnpairedData With {.X={input.X1,input.X2},.varNames={input.name1,input.name2}})
                Assert.IsNotNull(actual.Box) : Assert.IsTrue(actual.RankHistogram.Available)
                Assert.IsTrue(actual.Tables.Count>=3)
                guard.FreezeInput()
                Dim acquired="",writes=0,charts=0,shape As New Shape
                OptionalChartOutput61.AcquireTarget(form.SelectedOptionalDestination61(),Sub() acquired="workbook",Sub() acquired="worksheet",Sub() acquired="range")
                Assert.AreEqual("worksheet",acquired)
                form.ExecuteOptionalChart61(guard,Function() True,Sub() writes+=1,Function() 1600.0,Sub(top)
                    charts+=1 : Assert.AreEqual(1624.0,top)
                    CategoricalHistogramExcel.Render(actual.RankHistogram,CategoricalHistogramExcel.RankAppearance(),314,top,720,440,Function(t,x,y,w,h) shape,AddressOf guard.Checkpoint)
                End Sub,Function() 1000.0,Sub(ex) Assert.Fail(ex.ToString()))
                Assert.AreEqual(1,writes) : Assert.AreEqual(1,charts)
                Assert.AreEqual(2,shape.Chart.Series.Created) : Assert.AreEqual(0,shape.Chart.Series.InvalidIndexes)
                StringAssert.Contains(shape.Chart.Series.Items(0).Name,"Starch")
                StringAssert.Contains(shape.Chart.Series.Items(1).Name,"Cereals")
                Assert.IsTrue(DirectCast(shape.Chart.Series.Items(0).Values,Double()).All(Function(x) x>=0))
                Assert.IsTrue(DirectCast(shape.Chart.Series.Items(1).Values,Double()).All(Function(x) x<=0))
            End Using
        End Using
    End Sub
    <TestMethod>
    Public Sub Redraw61ConfiguredChartMustReturnWithoutInlineRefresh()
        Dim mw As New nonparametric.MannWhitney({New Double(){1,2,2,5},New Double(){2,4,6}},"q","c")
        mw.Compute() : Dim shape As New Shape
        Dim chart=CategoricalHistogramExcel.Render(mw.RankHistogram,CategoricalHistogramExcel.RankAppearance(),314,987,720,440,Function(t,x,y,w,h) shape)
        Assert.AreSame(shape.Chart,chart)
        Assert.AreEqual(2,shape.Chart.Series.Count)
        Assert.IsFalse(shape.Chart.Refreshed,"Ordering contract: final refresh belongs after command return, not inline. This assertion is not a native paint test.")
    End Sub
    Public Class RedrawIdentity61
        Public Id As String
    End Class
    Public Class RedrawSheet61
        Inherits RedrawIdentity61
        Public Property Parent As RedrawIdentity61
        Public ReadOnly Members As New Dictionary(Of String,RedrawEmbedded61)
        Public Lookups As Integer
        Public Function ChartObjects(name As String) As RedrawEmbedded61
            Lookups+=1 : Return Members(name)
        End Function
    End Class
    Public Class RedrawEmbedded61
        Public Property Name As String
        Public Property Parent As RedrawSheet61
        Public Property Chart As RedrawChart61
    End Class
    Public Class RedrawChart61
        Inherits Chart
        Public Id As String="chart"
        Public Property Parent As RedrawEmbedded61
        Public RefreshCalls As Integer,InsideCommand As Boolean=True,FailRefresh As Boolean
        Public ReadOnly Commands As New List(Of String)
        Public Shadows Sub Refresh()
            Assert.IsFalse(InsideCommand,"Only ordering is modelled here, never native pixels.")
            RefreshCalls+=1 : Commands.Add("refresh")
            If FailRefresh Then Throw New InvalidOperationException("injected Refresh fault")
            Refreshed=True
        End Sub
    End Class
    Private Shared Function RedrawIdentity(value As Object) As String
        Return If(TypeOf value Is RedrawChart61,DirectCast(value,RedrawChart61).Id,DirectCast(value,RedrawIdentity61).Id)
    End Function
    <DataTestMethod> <DataRow(True,True)> <DataRow(True,False)> <DataRow(False,True)> <DataRow(False,False)>
    Public Sub Redraw61SyntheticFortyRanksAcquisitionOutputAndDeferredOrdering(wide As Boolean,bounded As Boolean)
        Dim q=New Double(){1,3,4,5,6,8,11,12,13,17,22,23,24,25,26,28,31,36,37,39},c=Enumerable.Range(1,40).Select(Function(i) CDbl(i)).Except(q).ToArray()
        For Each box In {False,True}
            For Each destination In {0,1}
                Using form As New UibyID(HelpTopic.MannWhitneyTest)
                    form.OptionalChartLifecycle61=Function() New WindowsDocumentLifecycle
                    form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
                    form.optOutputRange.Checked=destination=0 : form.optWorksheet.Checked=destination=1
                    form.ckEstimateOfShift.Checked=False : form.ckDescriptiveStatistics.Checked=False : form.ckBoxPlot.Checked=box
                    form.RefEdit1.txtAddress.Text="'Sheet3'!" & If(bounded,"A1:A41","$A:$A")
                    form.RefEdit2.txtAddress.Text="'Sheet3'!" & If(bounded,"B1:B41","$B:$B")
                    Dim reader As New BoundedReader
                    reader.Put(1,1,If(wide,"q","Group")) : reader.Put(1,2,If(wide,"c","Value"))
                    For j=0 To 19
                        reader.Put(j+2,1,If(wide,DirectCast(q(j),Object),"q"))
                        reader.Put(j+2,2,If(wide,c(j),q(j)))
                        If Not wide Then reader.Put(j+22,1,"c") : reader.Put(j+22,2,c(j))
                    Next
                    form.GroupedRangeReader55=reader
                    Using guard=form.BeginOptionalChartRun61()
                        Dim message="",input=form.AcquireGuardedMannWhitney61(message)
                        Assert.AreEqual("",message) : CollectionAssert.AreEqual(q,input.X1) : CollectionAssert.AreEqual(c,input.X2)
                        Assert.IsTrue(reader.MaxReadRows<=41)
                        Dim data As New MultiGroupsUnpairedData With {.X={input.X1,input.X2},.varNames={input.name1,input.name2}}
                        Dim prepared=form.PrepareMannWhitneyGui61(data),noPlot=WindowsMannWhitney59.Prepare(data,False,False,box,False,.05)
                        For t=0 To noPlot.Tables.Count-1 : AssumptionReport06AdapterTests.Same(noPlot.Tables(t),prepared.Tables(t)) : Next
                        Dim shape As New Shape,chart As New RedrawChart61,callbacks As New List(Of System.Action),owner As New CategoricalRefreshOwner61,ticket As CategoricalRefreshTicket61=Nothing,cleanups=0,writes=0
                        shape.Chart=chart
                        guard.FreezeInput()
                        form.ExecuteOptionalChart61(guard,Function() True,Sub()
                            writes+=1 : chart.Commands.Add("write")
                        End Sub,If(box,DirectCast(Function() 1600.0,Func(Of Double)),Nothing),Sub(top)
                            chart.Commands.Add("draw") : Assert.AreEqual(If(box,1624.0,1024.0),top)
                            CategoricalHistogramExcel.Render(prepared.RankHistogram,CategoricalHistogramExcel.RankAppearance(),314,top,720,440,Function(kind,x,y,w,h) shape,AddressOf guard.Checkpoint,Sub(completed)
                                Assert.AreSame(chart,completed) : chart.Commands.Add("configured")
                                ticket=CategoricalHistogramExcel.CompleteOwnedChart61(owner,Function() True,Function() True,Sub() chart.Refresh(),Sub() cleanups+=1,Sub(warning) Assert.Fail(warning),Sub(action) callbacks.Add(action))
                            End Sub)
                        End Sub,Function() 1000.0,Sub(ex) Assert.Fail(ex.ToString()))
                        Assert.AreEqual(1,writes) : Assert.AreEqual(1,callbacks.Count) : Assert.AreEqual(0,chart.RefreshCalls)
                        Assert.AreEqual(2,chart.Series.Created) : Assert.AreEqual(0,chart.Series.InvalidIndexes)
                        For series=0 To 1
                            Dim values=DirectCast(chart.Series.Items(series).Values,Double()),ranks=DirectCast(chart.Series.Items(series).XValues,Double())
                            CollectionAssert.AreEqual(Enumerable.Range(1,40).Select(Function(x) CDbl(x)).ToArray(),ranks)
                            Assert.AreEqual(40,values.Length) : Assert.AreEqual(20,values.Count(Function(x) x<>0))
                            Assert.AreEqual(100.0,values.Sum(Function(x) Math.Abs(x)))
                            For j=0 To 39 : Assert.AreEqual(If(If(series=0,q,c).Contains(j+1),If(series=0,5.0,-5.0),0.0),values(j)) : Next
                        Next
                        Assert.AreEqual(51,chart.ChartType) : Assert.AreEqual(-chart.Y.MaximumScale,chart.Y.MinimumScale)
                        Assert.AreEqual(100,chart.Group.Overlap) : Assert.AreEqual(30,chart.Group.GapWidth)
                        guard.Dispose() 'The independent output ticket must survive normal source cleanup.
                        chart.Commands.Add("command-return") : chart.InsideCommand=False
                        callbacks(0)() : callbacks(0)() : ticket.Queue(Sub(action) Assert.Fail("Duplicate queue"))
                        Assert.AreEqual(1,chart.RefreshCalls) : Assert.AreEqual(1,cleanups)
                        Assert.AreEqual("RefreshCommandCompleted",ticket.Outcome)
                        CollectionAssert.AreEqual(New String(){"write","draw","configured","command-return","refresh"},chart.Commands.ToArray())
                        Dim folder=Environment.GetEnvironmentVariable("BESH_5961_CAPTURE")
                        If Not String.IsNullOrEmpty(folder) Then
                            IO.Directory.CreateDirectory(folder)
                            Dim record=New Xml.Linq.XElement("managed-order",New Xml.Linq.XAttribute("native-visibility","NOT_VERIFIED"),New Xml.Linq.XAttribute("wide",wide),New Xml.Linq.XAttribute("bounded",bounded),New Xml.Linq.XAttribute("box",box),New Xml.Linq.XAttribute("destination",destination),New Xml.Linq.XAttribute("left",314),New Xml.Linq.XAttribute("top",If(box,1624,1024)),chart.Commands.Select(Function(x) New Xml.Linq.XElement("command",x)),chart.Series.Items.Select(Function(s) New Xml.Linq.XElement("series",New Xml.Linq.XAttribute("name",s.Name),New Xml.Linq.XElement("ranks",String.Join(",",DirectCast(s.XValues,Double()))),New Xml.Linq.XElement("values",String.Join(",",DirectCast(s.Values,Double()))))))
                            record.Save(IO.Path.Combine(folder,$"redraw-{wide}-{bounded}-{box}-{destination}.xml"))
                        End If
                    End Using
                End Using
            Next
        Next
    End Sub
    <DataTestMethod> <DataRow("success")> <DataRow("screen-off")> <DataRow("stale")> <DataRow("retired")> <DataRow("refresh-fault")> <DataRow("queue-fault")> <DataRow("closed-target")>
    Public Sub Redraw61OneShotFaultRetirementAndDisabledState(mode As String)
        Dim queue As New List(Of System.Action),calls=0,cleanups=0,warnings=0,screen=mode<>"screen-off",events=False,calculation= -4135,owner As New CategoricalRefreshOwner61
        Dim ticket As New CategoricalRefreshTicket61(Function()
            If mode="closed-target" Then Throw New DocumentLifecycleException(DocumentInvalidationReason.WorkbookClosed)
            Return mode<>"stale"
        End Function,Function() screen,Sub()
            calls+=1 : If mode="refresh-fault" Then Throw New InvalidOperationException("refresh")
        End Sub,Sub() cleanups+=1,Sub(message) warnings+=1)
        owner.Adopt(ticket)
        ticket.Queue(Sub(action)
            If mode="queue-fault" Then Throw New InvalidOperationException("queue")
            queue.Add(action)
        End Sub)
        If mode="retired" Then owner.Retire()
        If queue.Count>0 Then queue(0)() : queue(0)()
        Assert.AreEqual(If(mode="success" OrElse mode="refresh-fault",1,0),calls)
        Assert.AreEqual(1,cleanups) : Assert.AreEqual(If({"screen-off","refresh-fault","queue-fault"}.Contains(mode),1,0),warnings)
        Assert.AreEqual(mode<>"screen-off",screen) : Assert.IsFalse(events) : Assert.AreEqual(-4135,calculation)
    End Sub
    <TestMethod>
    Public Sub Redraw61ExactSessionSheetChartMembershipNotNameOrActiveChart()
        Dim app As New RedrawIdentity61 With {.Id="session"},book As New RedrawIdentity61 With {.Id="book"},sheet As New RedrawSheet61 With {.Id="sheet",.Parent=book},chart As New RedrawChart61
        Dim embedded As New RedrawEmbedded61 With {.Name="owned",.Parent=sheet,.Chart=chart}
        chart.Parent=embedded : sheet.Members.Add("owned",embedded)
        Dim valid As Func(Of Object,Boolean)=Function(current) CategoricalHistogramExcel.IsOwnedChartCurrent61(app,current,sheet,chart,"session","book","sheet","chart",AddressOf RedrawIdentity)
        Assert.IsTrue(valid(app))
        Assert.IsFalse(valid(New RedrawIdentity61 With {.Id="session"})) 'Even identical text does not prove same session object.
        sheet.Members.Clear() : embedded.Name="renamed" : sheet.Members.Add("renamed",embedded)
        Assert.IsTrue(valid(app))
        sheet.Members("renamed")=New RedrawEmbedded61 With {.Name="renamed",.Parent=sheet,.Chart=New RedrawChart61 With {.Id="replacement"}}
        Assert.IsFalse(valid(app))
        sheet.Members.Clear() : Assert.IsFalse(valid(app))
        sheet.Id="replacement-sheet" : Assert.IsFalse(valid(app))
    End Sub
    <TestMethod>
    Public Sub Redraw61FormDisposalAndSupersedingRunRetirePendingWithoutTouchingChart()
        Dim callbacks As New List(Of System.Action),calls=0,cleanup=0
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            Dim owner=DirectCast(GetType(UibyID).GetField("categoricalRefresh61",Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Instance).GetValue(form),CategoricalRefreshOwner61)
            For i=0 To 1
                Dim ticket As New CategoricalRefreshTicket61(Function() True,Function() True,Sub() calls+=1,Sub() cleanup+=1,Nothing)
                owner.Adopt(ticket) : ticket.Queue(Sub(action) callbacks.Add(action))
            Next
            form.Dispose()
        End Using
        For Each callback In callbacks : callback() : Next
        Assert.AreEqual(0,calls) : Assert.AreEqual(2,cleanup)
    End Sub
    <TestMethod>
    Public Sub Redraw61CompletionFaultKeepsConfiguredChartAndTablesAndDeclineQueuesNothing()
        Dim raw=CategoricalHistogramCore.Compute({1.0,2,3,4},New String(){"q","q","c","c"}),owned As New Shape,prior As New Shape,completions=0
        Assert.ThrowsException(Of InvalidOperationException)(Sub() CategoricalHistogramExcel.Render(raw,Nothing,0,0,720,440,Function(t,x,y,w,h) owned,completed:=Sub(chart)
            completions+=1 : Throw New InvalidOperationException("finalization setup")
        End Sub))
        Assert.AreEqual(1,completions) : Assert.IsFalse(owned.Deleted OrElse prior.Deleted)
        OptionalChartOutput61.Execute(Function() False,Sub() Assert.Fail("write"),Nothing,Sub(top) Assert.Fail("draw"),Function() 1000.0)
    End Sub
    <TestMethod>
    Public Sub Redraw61NativeEntriesAndShippingRoutesUseTheTestedCompletionSeam()
        Dim flags=Reflection.BindingFlags.Public Or Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Static Or Reflection.BindingFlags.Instance
        For Each pair In {Tuple.Create(GetType(CategoricalHistogramExcel),"AddChartOwned61","Render"),Tuple.Create(GetType(CategoricalHistogramExcel),"AddRankChartOwned61","Render"),Tuple.Create(GetType(CategoricalHistogramExcel),"QueueFinalRefresh61","CompleteOwnedChart61"),Tuple.Create(GetType(UibyID),"RunMannWhitney","AddRankChartOwned61"),Tuple.Create(GetType(UibyID),"RunCategoricalHistogram","AddChartOwned61")}
            Assert.IsTrue(HasRedrawCallPath61(pair.Item1.GetMethod(pair.Item2,flags),pair.Item3),pair.Item2 & " -> " & pair.Item3)
        Next
    End Sub
    Private Shared Function HasRedrawCallPath61(root As Reflection.MethodBase,target As String) As Boolean
        'VB emits the MW draw delegate in a nested closure. Follow its ldftn as
        'well as calls, bounded to this owning type and its generated closures.
        Dim pending As New Queue(Of Reflection.MethodBase),seen As New HashSet(Of Integer)
        pending.Enqueue(root)
        While pending.Count>0 AndAlso seen.Count<128
            Dim method=pending.Dequeue()
            If Not seen.Add(method.MetadataToken) Then Continue While
            Dim body=method.GetMethodBody()
            If body Is Nothing Then Continue While
            Dim bytes=body.GetILAsByteArray()
            For i=0 To bytes.Length-5
                Dim tokenAt= -1
                If bytes(i)=&H28 OrElse bytes(i)=&H6F Then tokenAt=i+1
                If i<bytes.Length-5 AndAlso bytes(i)=&HFE AndAlso bytes(i+1)=&H6 Then tokenAt=i+2
                If tokenAt<0 OrElse tokenAt+4>bytes.Length Then Continue For
                Try
                    Dim called=method.Module.ResolveMethod(BitConverter.ToInt32(bytes,tokenAt))
                    If called.Name=target Then Return True
                    If called.Module Is root.Module AndAlso called.DeclaringType.FullName.StartsWith(root.DeclaringType.FullName,StringComparison.Ordinal) Then pending.Enqueue(called)
                Catch ex As ArgumentException
                End Try
            Next
        End While
        Return False
    End Function
End Class
