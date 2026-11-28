Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.ExcelCommon
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MannWhitney59AdapterTests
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
            Dim reader As New DunnettInputFollowupTests.GridReader
            reader.Put(1,1,If(wide,"A","Group")) : reader.Put(1,2,If(wide,"B","Value"))
            For i=0 To 3
                reader.Put(i+2,1,If(wide,DirectCast(CDbl(i),Object),"A"))
                reader.Put(i+2,2,If(wide,DirectCast(CDbl(i+1),Object),DirectCast(CDbl(i),Object)))
            Next
            If Not wide Then
                For i=0 To 2 : reader.Put(i+6,1,"B") : reader.Put(i+6,2,CDbl(i+1)) : Next
            End If
            form.GroupedRangeReader55=reader
            form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
            Dim runs As New List(Of TwoGroupsData)
            For Each bounded In {True,False}
                form.RefEdit1.txtAddress.Text="'Sheet7'!" & If(bounded,"A1:A8","$A:$A")
                form.RefEdit2.txtAddress.Text="'Sheet7'!" & If(bounded,"B1:B8","$B:$B")
                Dim message="" : runs.Add(form.AcquireMannWhitneyInput59(message))
                Assert.AreEqual("",message)
            Next
            CollectionAssert.AreEqual(runs(0).X1,runs(1).X1) : CollectionAssert.AreEqual(runs(0).X2,runs(1).X2)
            Assert.IsTrue(reader.MaxReadRows<=8)
        End Using
        Using other As New UibyID(HelpTopic.OneWayANOVA)
            Assert.IsFalse(other.ckMannWhitneyRankHistogram.Visible)
        End Using
    End Sub
End Class
