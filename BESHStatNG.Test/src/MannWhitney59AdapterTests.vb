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
        Private label As String
        Public Property Name As String
            Get
                Return label
            End Get
            Set(value As String)
                Owner.Events.Add("name:" & Owner.Items.IndexOf(Me))
                label=value : Owner.Styled=True
            End Set
        End Property
        Private storedCategories As Object
        Public Property XValues As Object
            Get
                Owner.Events.Add("read-x:" & Owner.Items.IndexOf(Me))
                Return Owner.ReadArray(storedCategories,Me,True)
            End Get
            Set(value As Object)
                If Owner.EnforceDataFirst Then Assert.IsTrue(Owner.Items.Count=2 AndAlso Owner.Items.All(Function(item) item.RawValues IsNot Nothing),"All series Values must precede every XValues assignment.")
                Owner.Events.Add("x:" & Owner.Items.IndexOf(Me))
                storedCategories=value
            End Set
        End Property
        Public Function RawCategories() As Object
            Return storedCategories
        End Function
        Public RawValues As Object
        Public Property Values As Object
            Get
                Owner.Events.Add("read-v:" & Owner.Items.IndexOf(Me))
                Return Owner.ReadArray(RawValues,Me,False)
            End Get
            Set(value As Object)
                If Owner.EnforceDataFirst Then Assert.AreEqual(2,Owner.Items.Count,"All NewSeries calls must precede Values.")
                Owner.Events.Add("v:" & Owner.Items.IndexOf(Me))
                RawValues=value
            End Set
        End Property
        Public ReadOnly Property ChartType As Integer
            Get
                Return If(Owner.Mode="wrong-type",57,Owner.ChartKind)
            End Get
        End Property
        Private axis As Integer=1
        Public Property AxisGroup As Integer
            Get
                Return If(Owner.Mode="secondary",2,axis)
            End Get
            Set(value As Integer)
                axis=value
            End Set
        End Property
        Public ReadOnly Property PlotOrder As Integer
            Get
                Return If(Owner.Mode="wrong-order",1,Owner.Items.IndexOf(Me)+1)
            End Get
        End Property
        Public Function Points() As PointSet
            Return New PointSet With {.Count=If(Owner.Mode="point-count",1,If(TryCast(RawValues,Array)?.Length,0))}
        End Function
        Private seriesFormat As New Format
        Public ReadOnly Property Format As Format
            Get
                Owner.Events.Add("style:" & Owner.Items.IndexOf(Me))
                Return seriesFormat
            End Get
        End Property
        Public Property Border As New Border
    End Class
    Public Class PointSet
        Public Property Count As Integer
    End Class
    Public Class Collection
        Public ReadOnly Items As New List(Of Series)
        Public ReadOnly Events As New List(Of String)
        Public EnforceDataFirst As Boolean
        Public ChartKind As Integer=51, Mode As String="normal", Styled As Boolean, Formatted As Boolean
        Public Function ReadArray(value As Object,item As Series,categories As Boolean) As Object
            If Items.IndexOf(item)<>0 Then Return value
            If categories Then
                Select Case Mode
                    Case "placeholder" : Return New Object(){"="}
                    Case "scalar" : Return 1.0
                    Case "empty" : Return New Object(){}
                    Case "null" : Return Nothing
                    Case "short" : Return DirectCast(value,Double()).Take(1).ToArray()
                    Case "string-number" : Return DirectCast(value,Double()).Select(Function(v) v.ToString(Globalization.CultureInfo.InvariantCulture)).ToArray()
                    Case "lost-first" : If Created>=2 Then Return Nothing
                    Case "post-style" : If Styled Then Return New Object(){"="}
                    Case "post-format" : If Formatted Then Return New Object(){"="}
                    Case "getter-fault" : Throw New InvalidOperationException("synthetic getter fault")
                End Select
            Else
                If Mode="wrong-sign" Then Return DirectCast(value,Double()).Select(Function(v) -v).ToArray()
                If Mode="short-values" Then Return DirectCast(value,Double()).Take(1).ToArray()
            End If
            If {"one-based","zero-based","row","column"}.Contains(Mode) Then
                Dim data=DirectCast(value,Double()),lower=If(Mode="zero-based",0,1)
                Dim a As Array=If(Mode="row",Array.CreateInstance(GetType(Object),{1,data.Length},{1,1}),If(Mode="column",Array.CreateInstance(GetType(Object),{data.Length,1},{1,1}),Array.CreateInstance(GetType(Object),{data.Length},{lower})))
                For j=0 To data.Length-1
                    If Mode="row" Then
                        a.SetValue(data(j),1,j+1)
                    ElseIf Mode="column" Then
                        a.SetValue(data(j),j+1,1)
                    Else
                        a.SetValue(data(j),j+lower)
                    End If
                Next
                Return a
            End If
            Return value
        End Function
        Public ReadOnly Property Count As Integer
            Get
                Return Items.Count
            End Get
        End Property
        Public InvalidIndexes As Integer, Created As Integer, Deleted As Integer, FailOnCreate As Integer
        Public Function NewSeries() As Series
            Created+=1 : Events.Add("new:" & (Created-1))
            Dim value=New Series With {.Owner=Me}
            Items.Add(value)
            If FailOnCreate=Created Then Throw New InvalidOperationException("injected NewSeries fault")
            If Mode="extra-series" AndAlso Created=2 Then Items.Add(New Series With {.Owner=Me})
            If Mode="duplicate-return" AndAlso Created=2 Then Return Items(0)
            Return value
        End Function
        Default Public ReadOnly Property Item(index As Integer) As Series
            Get
                If index<1 OrElse index>Count Then
                    InvalidIndexes+=1
                    Throw New ArgumentOutOfRangeException(NameOf(index),"Excel SeriesCollection is one-based.")
                End If
                If Mode="wrong-member" Then Return Items(Count-index)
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
            Get
                Return Series.ChartKind
            End Get
            Set(value As Integer)
                Series.Events.Add("factory:" & value)
                Series.ChartKind=value
            End Set
        End Property
        Public Property PlotVisibleOnly As Boolean
        Private titled As Boolean
        Public Property HasTitle As Boolean
            Get
                Return titled
            End Get
            Set(value As Boolean)
                Series.Events.Add("configure") : Series.Formatted=True : titled=value
            End Set
        End Property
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
            Series.Events.Add("axis:" & kind)
            Return If(kind=1,X,Y)
        End Function
        Public Function ChartGroups(index As Integer) As Group
            Return Group
        End Function
        Public Sub Refresh()
            Series.Events.Add("refresh")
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
                                                                                                                                  Return Factory(shape,kind)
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
                CategoricalHistogramExcel.Render(data,Nothing,314,987,720,440,Function(kind,x,y,w,h) Factory(shape,kind))
                For i=0 To 1
                    Dim expected=data.Series(i).PlotValues
                    If mode=CategoricalHistogramPlotType.Comparative AndAlso i=If(orientation=CategoricalHistogramComparativeOrientation.Vertical,1,0) Then expected=expected.Select(Function(v) -v).ToArray()
                    CollectionAssert.AreEqual(expected,DirectCast(shape.Chart.Series.Items(i).Values,Double()))
                Next
                Assert.AreEqual(If(mode=CategoricalHistogramPlotType.StackedBar,52,If(mode=CategoricalHistogramPlotType.Comparative AndAlso orientation=CategoricalHistogramComparativeOrientation.Horizontal,57,51)),shape.Chart.ChartType)
            Next
        Next
        Dim spec=CategoricalHistogramCore.Compute({1.0,2},New String(){"A","B"}),owned As New Shape,prior As New Shape,count=0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() CategoricalHistogramExcel.Render(spec,Nothing,0,0,720,440,Function(t,x,y,w,h) Factory(owned,t),Function()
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
                CategoricalHistogramExcel.Render(spec,Nothing,314,987,720,440,Function(t,x,y,w,h) Factory(shape,t))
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
            Assert.ThrowsException(Of InvalidOperationException)(Sub() CategoricalHistogramExcel.Render(spec,Nothing,0,0,720,440,Function(t,x,y,w,h) Factory(owned,t)))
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
                    CategoricalHistogramExcel.Render(actual.RankHistogram,CategoricalHistogramExcel.RankAppearance(),314,top,720,440,Function(t,x,y,w,h) Factory(shape,t))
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
        Assert.ThrowsException(Of DocumentLifecycleException)(Sub() CategoricalHistogramExcel.Render(spec,Nothing,314,987,720,440,Function(t,x,y,w,h) Factory(owned,t),Function()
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
                    CategoricalHistogramExcel.Render(actual.RankHistogram,CategoricalHistogramExcel.RankAppearance(),314,top,720,440,Function(t,x,y,w,h) Factory(shape,t),AddressOf guard.Checkpoint)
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
    Public Sub DataFirstAllValuesBeforeAnyCategoriesContract()
        Dim mw As New nonparametric.MannWhitney({New Double(){1,2,2,5},New Double(){2,4,6}},"A","B")
        mw.Compute()
        Dim shape As New Shape
        shape.Chart.Series.EnforceDataFirst=True
        CategoricalHistogramExcel.Render(mw.RankHistogram,Nothing,0,0,720,440,Function(t,x,y,w,h) Factory(shape,t))
        CollectionAssert.AreEqual(New String(){"new:0","new:1","v:0","v:1","x:0","x:1"},shape.Chart.Series.Events.Where(Function(e) Not e.StartsWith("factory:",StringComparison.Ordinal)).Take(6).ToArray())
    End Sub
    Private Shared Function Factory(shape As Shape,kind As Integer) As Shape
        shape.Chart.ChartType=kind
        Return shape
    End Function
    <DataTestMethod> <DataRow("normal")> <DataRow("zero-based")> <DataRow("one-based")> <DataRow("row")> <DataRow("column")>
    Public Sub DataFirstBindingReadbackRepresentationsAndOrderedPhases(mode As String)
        Dim mw As New nonparametric.MannWhitney({New Double(){1,2,2,5},New Double(){2,4,6}},"A","B")
        mw.Compute()
        Dim shape As New Shape,events=shape.Chart.Series.Events
        shape.Chart.Series.Mode=mode
        CategoricalHistogramExcel.Render(mw.RankHistogram,Nothing,0,0,720,440,Function(t,x,y,w,h) Factory(shape,t))
        CollectionAssert.AreEqual(New String(){"factory:51","new:0","new:1","v:0","v:1","x:0","x:1","read-v:0","read-x:0","read-v:1","read-x:1","name:0"},events.Take(12).ToArray())
        Assert.IsTrue(events.IndexOf("name:1")<events.IndexOf("configure"))
        Assert.IsTrue(events.IndexOf("axis:2")<events.LastIndexOf("read-v:0"))
        Assert.AreEqual("refresh",events.Last())
        Assert.AreEqual(2,events.Where(Function(e) e="read-x:0").Count())
        Assert.AreEqual(2,events.Where(Function(e) e="read-x:1").Count())
        Assert.AreEqual(1,events.Where(Function(e) e="v:0").Count()) : Assert.AreEqual(1,events.Where(Function(e) e="x:0").Count())
        Capture("binding-" & mode,shape)
    End Sub
    <DataTestMethod> <DataRow("placeholder")> <DataRow("scalar")> <DataRow("empty")> <DataRow("null")> <DataRow("short")> <DataRow("short-values")> <DataRow("wrong-sign")> <DataRow("string-number")> <DataRow("lost-first")> <DataRow("post-style")> <DataRow("post-format")> <DataRow("wrong-type")> <DataRow("secondary")> <DataRow("wrong-order")> <DataRow("point-count")> <DataRow("duplicate-return")> <DataRow("getter-fault")> <DataRow("extra-series")> <DataRow("wrong-member")>
    Public Sub DataFirstAdversarialBindingKeepsReportAndDeletesOnlyIncompleteOwnedChart(mode As String)
        Dim mw As New nonparametric.MannWhitney({New Double(){1,2,2,5},New Double(){2,4,6}},"A","B")
        mw.Compute()
        Dim shape As New Shape,prior As New Shape,writes=0,failures=0
        shape.Chart.Series.Mode=mode
        OptionalChartOutput61.Execute(Function() True,Sub() writes+=1,Nothing,Sub(top)
            CategoricalHistogramExcel.Render(mw.RankHistogram,Nothing,0,top,720,440,Function(t,x,y,w,h) Factory(shape,t))
        End Sub,Function() 1000.0,Nothing,Sub(ex)
            failures+=1 : StringAssert.Contains(ex.Message.ToLowerInvariant(),"series")
        End Sub)
        Assert.AreEqual(1,writes) : Assert.AreEqual(1,failures)
        Assert.IsTrue(shape.Deleted) : Assert.IsFalse(prior.Deleted OrElse shape.Chart.Refreshed)
        Assert.IsTrue(shape.Chart.Series.Created<=2)
        Assert.AreEqual(0,shape.Chart.Series.InvalidIndexes)
    End Sub
    <TestMethod>
    Public Sub DataFirstFortyAndTwoHundredRanksHalfTiesZerosAndEquivalentOrdinaryPayload()
        For Each n In {20,100}
            Dim first=Enumerable.Range(1,n).Select(Function(v) CDbl(v)).ToArray(),second=Enumerable.Range(n+1,n).Select(Function(v) CDbl(v)).ToArray()
            Dim mw As New nonparametric.MannWhitney({first,second},"A","B")
            mw.Compute()
            Dim rank As New Shape
            CategoricalHistogramExcel.Render(mw.RankHistogram,Nothing,0,0,720,440,Function(t,x,y,w,h) Factory(rank,t))
            For i=0 To 1
                CollectionAssert.AreEqual(Enumerable.Range(1,n*2).Select(Function(v) CDbl(v)).ToArray(),DirectCast(rank.Chart.Series.Items(i).XValues,Double()))
                Dim values=DirectCast(rank.Chart.Series.Items(i).Values,Double())
                Assert.AreEqual(n,values.Count(Function(v) v<>0)) : Assert.AreEqual(100.0,values.Sum(Function(v) Math.Abs(v)),0.000000000001)
                For j=0 To n*2-1 : Assert.AreEqual(If(j<n,If(i=0,100.0/n,0),If(i=1,-100.0/n,0)),values(j)) : Next
            Next
            'An ordinary one-observation-per-bin payload with the same 40/200 midpoints.
            Dim ordinary=CategoricalHistogramCore.Compute(first.Concat(second).ToArray(),Enumerable.Repeat("A",n).Concat(Enumerable.Repeat("B",n)).ToArray(),New CategoricalHistogramOptions With {.PlotType=CategoricalHistogramPlotType.Comparative})
            Dim direct As New Shape
            CategoricalHistogramExcel.Render(EquivalentOrdinary(mw.RankHistogram),Nothing,0,0,720,440,Function(t,x,y,w,h) Factory(direct,t))
            For i=0 To 1
                CollectionAssert.AreEqual(DirectCast(rank.Chart.Series.Items(i).XValues,Double()),DirectCast(direct.Chart.Series.Items(i).XValues,Double()))
                CollectionAssert.AreEqual(DirectCast(rank.Chart.Series.Items(i).Values,Double()),DirectCast(direct.Chart.Series.Items(i).Values,Double()))
            Next
            Assert.IsTrue(ordinary.BinMidpoints.Length<n*2,"Ordinary histogram genuinely bins; the controlled shared input avoids attributing that difference to COM.")
            Capture("ranks-" & (n*2),rank)
        Next
        Dim tied As New nonparametric.MannWhitney({New Double(){1,2},New Double(){2,4}},"A","B")
        tied.Compute() : CollectionAssert.AreEqual(New Double(){1,2.5,4},tied.RankHistogram.BinMidpoints)
        Dim half As New Shape
        CategoricalHistogramExcel.Render(tied.RankHistogram,Nothing,0,0,720,440,Function(t,x,y,w,h) Factory(half,t))
        CollectionAssert.AreEqual(New Double(){1,2.5,4},DirectCast(half.Chart.Series.Items(0).XValues,Double()))
        Capture("half-ranks",half)
    End Sub
    Private Shared Function EquivalentOrdinary(source As ICategoricalHistogramData) As CategoricalHistogramResult
        'Construct real ordinary contract instances only in managed synthetic tests;
        'no production constructor/API or binning change is needed for this control.
        Dim flags=Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic
        Dim series=source.RenderSeries.Select(Function(item)
            Dim values=item.PlotValues
            Return DirectCast(Activator.CreateInstance(GetType(CategoricalHistogramSeries),flags,Nothing,New Object(){item.Name,item.Name,source.BinMidpoints.Length\2,values,values,values,values,values},Globalization.CultureInfo.InvariantCulture),CategoricalHistogramSeries)
        End Function).ToArray()
        Return DirectCast(Activator.CreateInstance(GetType(CategoricalHistogramResult),flags,Nothing,New Object(){source.BinMidpoints,series,source.Options,1.0,0.5,CDbl(source.BinMidpoints.Length)+0.5,source.BinMidpoints.Length,source.BinMidpoints.Length,0},Globalization.CultureInfo.InvariantCulture),CategoricalHistogramResult)
    End Function
    Private Shared Sub Capture(id As String,shape As Shape)
        Dim folder=Environment.GetEnvironmentVariable("BESH_5961_CAPTURE")
        If String.IsNullOrEmpty(folder) Then Return
        IO.Directory.CreateDirectory(folder)
        Dim record=New Xml.Linq.XElement("managed-contract",New Xml.Linq.XAttribute("native","NOT_RUN"),shape.Chart.Series.Events.Select(Function(e) New Xml.Linq.XElement("event",e)),shape.Chart.Series.Items.Select(Function(s) New Xml.Linq.XElement("series",New Xml.Linq.XElement("categories",String.Join(",",DirectCast(s.RawCategories(),Double()).Select(Function(v) v.ToString("R",Globalization.CultureInfo.InvariantCulture)))),New Xml.Linq.XElement("values",String.Join(",",DirectCast(s.RawValues,Double()).Select(Function(v) v.ToString("R",Globalization.CultureInfo.InvariantCulture)))))))
        record.Save(IO.Path.Combine(folder,id & ".xml"))
    End Sub
    <DataTestMethod> <DataRow(True,True)> <DataRow(True,False)> <DataRow(False,True)> <DataRow(False,False)>
    Public Sub DataFirstActualGuiAcquisitionAndOutputLayouts(wide As Boolean,bounded As Boolean)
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
                    reader.Put(1,1,If(wide,"A","Group")) : reader.Put(1,2,If(wide,"B","Value"))
                    For j=1 To 20
                        reader.Put(j+1,1,If(wide,DirectCast(CDbl(j),Object),"A"))
                        reader.Put(j+1,2,CDbl(If(wide,j+20,j)))
                        If Not wide Then reader.Put(j+21,1,"B") : reader.Put(j+21,2,CDbl(j+20))
                    Next
                    form.GroupedRangeReader55=reader
                    Using guard=form.BeginOptionalChartRun61()
                        Dim message="",input=form.AcquireGuardedMannWhitney61(message)
                        Assert.AreEqual("",message) : Assert.IsTrue(reader.MaxReadRows<=41)
                        Dim data As New MultiGroupsUnpairedData With {.X={input.X1,input.X2},.varNames={input.name1,input.name2}}
                        Dim prepared=form.PrepareMannWhitneyGui61(data),withoutChart=WindowsMannWhitney59.Prepare(data,False,False,box,False,.05)
                        For t=0 To withoutChart.Tables.Count-1 : AssumptionReport06AdapterTests.Same(withoutChart.Tables(t),prepared.Tables(t)) : Next
                        guard.FreezeInput()
                        Dim acquired="",writes=0,shape As New Shape
                        OptionalChartOutput61.AcquireTarget(form.SelectedOptionalDestination61(),Sub() acquired="workbook",Sub() acquired="worksheet",Sub() acquired="range")
                        Assert.AreEqual(If(destination=0,"range","worksheet"),acquired)
                        form.ExecuteOptionalChart61(guard,Function() True,Sub() writes+=1,If(box,DirectCast(Function() 1600.0,Func(Of Double)),Nothing),Sub(top)
                            Assert.AreEqual(1,writes) : Assert.AreEqual(If(box,1624.0,1024.0),top)
                            CategoricalHistogramExcel.Render(prepared.RankHistogram,CategoricalHistogramExcel.RankAppearance(),314,top,720,440,Function(t,x,y,w,h) Factory(shape,t),AddressOf guard.Checkpoint)
                        End Sub,Function() 1000.0,Sub(ex) Assert.Fail(ex.ToString()))
                        Assert.AreEqual(1,writes) : Assert.AreEqual(2,shape.Chart.Series.Created)
                        Assert.IsTrue(shape.Chart.Refreshed AndAlso Not shape.Deleted)
                        Capture($"gui-{wide}-{bounded}-{box}-{destination}",shape)
                    End Using
                End Using
            Next
        Next
    End Sub
    <TestMethod>
    Public Sub DataFirstOrdinaryModesGroupsStylesAndOptionalMetadataTrace()
        For Each mode In {CategoricalHistogramPlotType.BarsWithLegend,CategoricalHistogramPlotType.StackedBar,CategoricalHistogramPlotType.DifferentSampleSizes,CategoricalHistogramPlotType.Comparative}
            For Each horizontal In {False,True}
                Dim groups=If(mode=CategoricalHistogramPlotType.Comparative,2,3)
                Dim data=CategoricalHistogramCore.Compute(Enumerable.Range(1,groups*8).Select(Function(v) CDbl(v)).ToArray(),Enumerable.Range(0,groups*8).Select(Function(v) "g" & (v Mod groups)).ToArray(),New CategoricalHistogramOptions With {.PlotType=mode,.ComparativeOrientation=If(horizontal,CategoricalHistogramComparativeOrientation.Horizontal,CategoricalHistogramComparativeOrientation.Vertical)})
                Dim shape As New Shape,metadata As New List(Of String)
                For j=1 To 3 : shape.Chart.Series.NewSeries() : Next
                Dim appearance As New CategoricalHistogramAppearance With {.GapWidth=47,.SeriesOverlap=20,.ShowLegend=False,.ChartTitle="synthetic-title",.XAxisTitle="synthetic-axis",.SeriesColors={123,456,789},.FillTransparency=.25F,.OutlineWeight=1.5F}
                CategoricalHistogramExcel.Render(data,appearance,314,987,720,440,Function(t,x,y,w,h) Factory(shape,t),trace:=Sub(m) metadata.Add(m))
                Assert.AreEqual(3,shape.Chart.Series.Deleted) : Assert.AreEqual(groups,shape.Chart.Series.Count)
                Assert.AreEqual(47,shape.Chart.Group.GapWidth) : Assert.IsFalse(shape.Chart.HasLegend)
                Assert.AreEqual("synthetic-title",shape.Chart.ChartTitle.Text)
                For i=0 To groups-1
                    CollectionAssert.AreEqual(data.BinMidpoints,DirectCast(shape.Chart.Series.Items(i).XValues,Double()))
                    Dim values=data.Series(i).PlotValues
                    If mode=CategoricalHistogramPlotType.Comparative AndAlso i=If(horizontal,0,1) Then values=values.Select(Function(v) -v).ToArray()
                    CollectionAssert.AreEqual(values,DirectCast(shape.Chart.Series.Items(i).Values,Double()))
                    Assert.AreEqual(appearance.SeriesColors(i),shape.Chart.Series.Items(i).Format.Fill.ForeColor.RGB)
                    Assert.AreEqual(.25F,shape.Chart.Series.Items(i).Format.Fill.Transparency)
                    Assert.AreEqual(1.5F,shape.Chart.Series.Items(i).Format.Line.Weight)
                Next
                Assert.IsTrue(metadata.Any(Function(m) m.Contains("phase=after-values-2 series=1/")))
                Assert.IsTrue(metadata.Any(Function(m) m.Contains("phase=after-style")))
                Assert.IsTrue(metadata.Any(Function(m) m.Contains("phase=formatted") AndAlso m.Contains("categories-match=True")))
                Assert.IsFalse(metadata.Any(Function(m) m.Contains("synthetic") OrElse m.Contains("g0") OrElse m.Contains("formula")))
                Capture($"ordinary-{mode}-{horizontal}",shape)
                Dim folder=Environment.GetEnvironmentVariable("BESH_5961_CAPTURE")
                If Not String.IsNullOrEmpty(folder) Then IO.File.WriteAllLines(IO.Path.Combine(folder,$"metadata-{mode}-{horizontal}.txt"),metadata)
            Next
        Next
    End Sub
    <TestMethod>
    Public Sub DataFirstRejectsInvalidDescriptorBeforeHostWritesAndDoesNotChangeSourceArrays()
        Dim source As New SyntheticData
        For Each fault In {"short","nonfinite-values","nonfinite-categories"}
            source.Fault=fault
            Assert.ThrowsException(Of ArgumentException)(Sub() CategoricalHistogramExcel.Render(source,Nothing,0,0,720,440,Function(t,x,y,w,h)
                Assert.Fail("Invalid descriptors must fail before chart creation.") : Return Nothing
            End Function))
        Next
        source.Fault=""
        Dim shape As New Shape
        CategoricalHistogramExcel.Render(source,Nothing,0,0,720,440,Function(t,x,y,w,h) Factory(shape,t))
        CollectionAssert.AreEqual(New Double(){1,2.5,4},source.Categories)
        CollectionAssert.AreEqual(New Double(){0,50,50},source.Second.Values)
    End Sub
    Private Class SyntheticSeries
        Implements ICategoricalHistogramSeries
        Friend Values As Double()={50,50,0}
        Public ReadOnly Property Name As String Implements ICategoricalHistogramSeries.Name
            Get
                Return "synthetic-private-label"
            End Get
        End Property
        Public ReadOnly Property PlotValues As Double() Implements ICategoricalHistogramSeries.PlotValues
            Get
                Return DirectCast(Values.Clone(),Double())
            End Get
        End Property
        Public ReadOnly Property PerGroupPercent As Double() Implements ICategoricalHistogramSeries.PerGroupPercent
            Get
                Return PlotValues
            End Get
        End Property
    End Class
    Private Class SyntheticData
        Implements ICategoricalHistogramData
        Friend Fault As String="", Categories As Double()={1,2.5,4}
        Friend First As New SyntheticSeries,Second As New SyntheticSeries With {.Values={0,50,50}}
        Public ReadOnly Property BinMidpoints As Double() Implements ICategoricalHistogramData.BinMidpoints
            Get
                Return If(Fault="nonfinite-categories",New Double(){1,Double.NaN,4},Categories)
            End Get
        End Property
        Public ReadOnly Property RenderSeries As ICategoricalHistogramSeries() Implements ICategoricalHistogramData.RenderSeries
            Get
                Return {If(Fault="short",New SyntheticSeries With {.Values={1}},If(Fault="nonfinite-values",New SyntheticSeries With {.Values={1,Double.PositiveInfinity,4}},First)),Second}
            End Get
        End Property
        Public ReadOnly Property Options As CategoricalHistogramOptions Implements ICategoricalHistogramData.Options
            Get
                Return New CategoricalHistogramOptions With {.PlotType=CategoricalHistogramPlotType.Comparative}
            End Get
        End Property
    End Class
    <TestMethod>
    Public Sub DataFirstArrayContractRejectsCoercionMatricesAndNonfiniteNumbers()
        Dim expected As Double()={1,2,3,4}
        For Each invalid As Object In New Object(){Nothing,1.0,New Double(){},New Double(){1,2,3},New Object(){1,2,3,"4"},New Object(){1,2,3,"="},New Double(){1,2,3,Double.NaN},New Double(){1,2,3,Double.NegativeInfinity},New Double(,){{1,2},{3,4}},New Boolean(){True,True,True,True}}
            Assert.IsFalse(CategoricalHistogramExcel.NumericArrayMatches(invalid,expected))
        Next
        Dim shifted=Array.CreateInstance(GetType(Object),{4},{5})
        For i=0 To 3 : shifted.SetValue(expected(i),i+5) : Next
        Assert.IsTrue(CategoricalHistogramExcel.NumericArrayMatches(shifted,expected))
    End Sub
    <TestMethod>
    Public Sub DataFirstNativeAndGuiRoutesReachActualSharedRenderer()
        Dim flags=Reflection.BindingFlags.Public Or Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Static Or Reflection.BindingFlags.Instance
        For Each pair In {Tuple.Create(GetType(CategoricalHistogramExcel),"AddChart","Render"),Tuple.Create(GetType(CategoricalHistogramExcel),"AddRankChart","Render"),Tuple.Create(GetType(UibyID),"RunCategoricalHistogram","AddChart"),Tuple.Create(GetType(UibyID),"RunMannWhitney","AddRankChart")}
            Assert.IsTrue(CallsMethod(pair.Item1.GetMethod(pair.Item2,flags),pair.Item3),pair.Item2 & " -> " & pair.Item3)
        Next
    End Sub
    Private Shared Function CallsMethod(root As Reflection.MethodBase,target As String) As Boolean
        Dim pending As New Queue(Of Reflection.MethodBase),seen As New HashSet(Of Integer)
        pending.Enqueue(root)
        While pending.Count>0 AndAlso seen.Count<128
            Dim method=pending.Dequeue()
            If Not seen.Add(method.MetadataToken) Then Continue While
            Dim body=method.GetMethodBody()
            If body Is Nothing Then Continue While
            Dim bytes=body.GetILAsByteArray()
            For i=0 To bytes.Length-5
                Dim at= -1
                If bytes(i)=&H28 OrElse bytes(i)=&H6F Then at=i+1
                If i<bytes.Length-5 AndAlso bytes(i)=&HFE AndAlso bytes(i+1)=&H6 Then at=i+2
                If at<0 OrElse at+4>bytes.Length Then Continue For
                Try
                    Dim called=method.Module.ResolveMethod(BitConverter.ToInt32(bytes,at))
                    If called.Name=target Then Return True
                    If called.Module Is root.Module AndAlso called.DeclaringType.FullName.StartsWith(root.DeclaringType.FullName,StringComparison.Ordinal) Then pending.Enqueue(called)
                Catch ex As ArgumentException
                End Try
            Next
        End While
        Return False
    End Function
End Class
