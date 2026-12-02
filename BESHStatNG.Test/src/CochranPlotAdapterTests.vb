Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Xml.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class CochranPlotAdapterTests
    Public Class Point
        Inherits DunnettMcpFollowupTests.DunnettPlotPoint
        Public Shadows Property MarkerStyle As Integer
        Public Property MarkerSize As Integer
        Public Property MarkerForegroundColor As Integer
        Public Property MarkerBackgroundColor As Integer
    End Class
    Public Class Series
        Inherits DunnettMcpFollowupTests.DunnettPlotSeries
        Public ReadOnly CapturedPoints As New Dictionary(Of Integer,Point)
        Public Shadows Function Points(index As Integer) As Point
            If FailLabel Then Throw New InvalidOperationException("injected drawing fault")
            If Not CapturedPoints.ContainsKey(index) Then CapturedPoints.Add(index,New Point)
            Return CapturedPoints(index)
        End Function
    End Class
    Public Class Collection
        Inherits DunnettMcpFollowupTests.DunnettPlotSeriesCollection
        Public Shadows Sub NewSeries()
            Items.Add(New Series With {.FailLabel=FailLabel})
        End Sub
    End Class
    Public Class Ticks
        Public Property Font As New FriedmanPlotsAdapterTests.FriedmanPlotStyleFont
    End Class
    Public Class Axis
        Inherits DunnettMcpFollowupTests.DunnettPlotAxis
        Public Property CategoryType As Integer
        Public Property TickLabelSpacing As Integer
        Public Property TickMarkSpacing As Integer
        Public Property TickLabels As New Ticks
    End Class
    Public Class Chart
        Public Property ChartType As Integer
        Public Property HasLegend As Boolean
        Public Property HasTitle As Boolean
        Public Property ChartTitle As New DunnettMcpFollowupTests.DunnettPlotTitle
        Public Property Legend As New MannWhitneyChartAdapterTests.Legend
        Public ReadOnly Collection As New Collection
        Public ReadOnly X As New Axis,Y As New Axis
        Public Refreshed As Boolean
        Public Function SeriesCollection(Optional index As Integer=0) As Object
            Return If(index=0,DirectCast(Collection,Object),Collection.Items(index-1))
        End Function
        Public Function Axes(kind As Integer,group As Integer) As Axis
            Return If(kind=1,X,Y)
        End Function
        Public Sub Refresh()
            Refreshed=True
        End Sub
    End Class
    Public Class Shape
        Public Property Left As Single
        Public Property Top As Single
        Public Property Width As Single
        Public Property Height As Single
        Private description As String
        Public FailDescription As Boolean
        Public Property AlternativeText As String
            Get
                Return description
            End Get
            Set(value As String)
                If FailDescription Then Throw New InvalidOperationException("synthetic alternative-text failure")
                description=value
            End Set
        End Property
        Public Property Chart As New Chart
        Public Deleted As Boolean
        Public Sub Delete()
            Deleted=True
        End Sub
    End Class
    <DataTestMethod> <DataRow(.05,True)> <DataRow(.01,False)>
    Public Sub ActualPointRendererHasTenUnjoinedVariancesAndTwoStoredLines(alpha As Double,flagged As Boolean)
        Dim result=CochranCPreparation.Prepare(CochranPlotTests.Input(),alpha),spec=CochranVarianceSpec.Build(result),shape As New Shape
        graphics.CochranVarianceExcel.Render(spec,314,987,Function() shape)
        Assert.AreEqual(314.0F,shape.Left) : Assert.AreEqual(987.0F,shape.Top)
        Assert.AreEqual(CSng(spec.Height),shape.Height)
        Assert.AreEqual(65,shape.Chart.ChartType) : Assert.AreEqual(3,shape.Chart.Collection.Count)
        Dim data=DirectCast(shape.Chart.Collection.Items(0),Series),overall=shape.Chart.Collection.Items(1),critical=shape.Chart.Collection.Items(2)
        Assert.AreEqual(0,data.Format.Line.Visible) : Assert.AreEqual(8,data.MarkerStyle)
        Assert.AreEqual(4,overall.ChartType) : Assert.AreEqual(4,critical.ChartType)
        Assert.AreEqual(1,overall.Format.Line.DashStyle) : Assert.AreEqual(4,critical.Format.Line.DashStyle)
        Assert.AreEqual(If(flagged,2,1),data.CapturedPoints(6).MarkerStyle)
        Assert.AreEqual(If(flagged,"FLAG","max"),data.CapturedPoints(6).DataLabel.Text)
        Assert.AreEqual(1,data.CapturedPoints.Count)
        CollectionAssert.AreEqual(result.Groups.Select(Function(g) g.Variance).ToArray(),DirectCast(data.Values,Double()))
        CollectionAssert.AreEqual(Enumerable.Repeat(result.OverallVariance,10).ToArray(),DirectCast(overall.Values,Double()))
        CollectionAssert.AreEqual(Enumerable.Repeat(result.CriticalVariance,10).ToArray(),DirectCast(critical.Values,Double()))
        CollectionAssert.AreEqual(spec.Labels.ToArray(),DirectCast(data.XValues,String()))
        Assert.AreEqual(0.0,shape.Chart.Y.MinimumScale) : Assert.AreEqual(spec.Scale.Max,shape.Chart.Y.MaximumScale)
        Assert.AreEqual(spec.Title,shape.Chart.ChartTitle.Text)
        Assert.IsTrue(shape.Chart.HasLegend AndAlso shape.Chart.Refreshed)
        StringAssert.Contains(shape.AlternativeText,"sample variances")
        StringAssert.Contains(shape.AlternativeText,"alpha=" & alpha.ToString("G",CultureInfo.InvariantCulture))
        StringAssert.Contains(shape.AlternativeText,If(flagged,"flagged","observed maximum; not flagged"))
        Assert.AreEqual(1,shape.Chart.X.TickLabelSpacing)
        Dim folder=Environment.GetEnvironmentVariable("BESH_5961_CAPTURE")
        If Not String.IsNullOrEmpty(folder) Then
            IO.Directory.CreateDirectory(folder)
            Dim x As New XElement("windows-chart",New XAttribute("type",shape.Chart.ChartType),New XAttribute("alpha",alpha),New XAttribute("left",shape.Left),New XAttribute("top",shape.Top),New XAttribute("width",shape.Width),New XAttribute("height",shape.Height),New XAttribute("max",shape.Chart.Y.MaximumScale),New XAttribute("title",shape.Chart.ChartTitle.Text))
            For Each row In shape.Chart.Collection.Items
                x.Add(New XElement("series",New XAttribute("name",row.Name),New XAttribute("type",row.ChartType),New XAttribute("lineVisible",row.Format.Line.Visible),New XAttribute("dash",row.Format.Line.DashStyle),DirectCast(row.Values,Double()).Select(Function(v,i) New XElement("point",New XAttribute("ordinal",i),New XAttribute("value",v),New XAttribute("label",DirectCast(row.XValues,String())(i))))))
            Next
            x.Save(IO.Path.Combine(folder,"cochran61-commands-" & alpha.ToString(CultureInfo.InvariantCulture) & ".xml"))
            CochranPlotTests.Capture("gear61-windows-" & alpha.ToString(CultureInfo.InvariantCulture),spec)
        End If
    End Sub
    <TestMethod>
    Public Sub CancelFaultRepeatAndUnavailableNeverDeletePriorChart()
        Dim spec=CochranVarianceSpec.Build(CochranCPreparation.Prepare(CochranPlotTests.Input(),.05)),prior As New Shape,owned As New Shape,creates=0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() graphics.CochranVarianceExcel.Render(spec,314,987,Function()
                                                                                                                           creates+=1 : Return owned
                                                                                                                       End Function,Function() True))
        Assert.AreEqual(0,creates)
        Dim checks=0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() graphics.CochranVarianceExcel.Render(spec,314,987,Function() owned,Function()
                                                                                                                                          checks+=1 : Return checks=3
                                                                                                                                      End Function))
        Assert.IsTrue(owned.Deleted) : Assert.IsFalse(prior.Deleted)
        owned=New Shape With {.FailDescription=True}
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.CochranVarianceExcel.Render(spec,314,987,Function() owned))
        Assert.IsTrue(owned.Deleted) : Assert.IsFalse(prior.Deleted)
        owned=New Shape : owned.Chart.Collection.FailLabel=True
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.CochranVarianceExcel.Render(spec,314,987,Function() owned))
        Assert.IsTrue(owned.Deleted) : Assert.IsFalse(prior.Deleted)
        For i=0 To 1
            owned=New Shape : graphics.CochranVarianceExcel.Render(spec,314,987,Function() owned)
            Assert.IsFalse(owned.Deleted) : Assert.AreEqual(3,owned.Chart.Collection.Count)
        Next
        Assert.ThrowsException(Of ArgumentException)(Sub() graphics.CochranVarianceExcel.Render(CochranVarianceSpec.Build(Nothing),314,987,Function() owned))
    End Sub
    <TestMethod>
    Public Sub ActualDesignerDefaultAndStandaloneAdapterMaskAreAdditive()
        For Each tag In {HelpTopic.HomogeneityOfVariance,HelpTopic.OneWayANOVA,HelpTopic.KruskalWallisTest,HelpTopic.MannWhitneyTest,HelpTopic.OneWayRepeatedMeasuresANOVA}
            Using form As New UibyID(tag)
                Assert.IsFalse(form.ckCochranC.Checked)
                Assert.AreEqual(form.grpHomogeneityVariances,form.ckCochranC.Parent)
                Assert.IsNull(form.CreateCochranGuiOptions())
                form.ckCochranC.Checked=True
                If tag=HelpTopic.OneWayANOVA OrElse tag=HelpTopic.HomogeneityOfVariance Then
                    Assert.IsTrue(form.CreateCochranGuiOptions().VariancePlot)
                    Assert.IsTrue(form.ckCochranC.Enabled)
                    Assert.IsTrue(form.ckCochranC.Right<form.grpHomogeneityVariances.Width)
                Else
                    Assert.IsNull(form.CreateCochranGuiOptions()) : Assert.IsFalse(form.ckCochranC.Enabled)
                End If
            End Using
        Next
        Dim data As New MultiGroupsUnpairedData With {.X=CochranPlotTests.Gear(),.varNames=Enumerable.Range(1,10).Select(Function(i) "Batch " & i).ToArray()}
        Dim old=WindowsAssumptionReportAdapter.Prepare(data,New AssumptionReportOptions(AssumptionReportKind.Homogeneity,homogeneity:=HomogeneityMethods.All))
        Dim added=WindowsAssumptionReportAdapter.Prepare(data,New AssumptionReportOptions(AssumptionReportKind.Homogeneity,New CochranCOptions(True),homogeneity:=HomogeneityMethods.All))
        AssumptionReportAdapterTests.Same(old.Tables(0),added.Tables(0))
        Assert.AreEqual(3,added.Tables.Count) : Assert.AreEqual(2,added.Computation.CochranC.Tables.Count)
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub GearWholeBoundedLongWideUsesActualReaderAndOneResult(wide As Boolean)
        Dim outputs As New List(Of CochranCResult),gear=CochranPlotTests.Gear()
        For Each whole In {False,True}
            Using form As New UibyID(HelpTopic.HomogeneityOfVariance)
                Dim reader As New DunnettInputFollowupTests.GridReader
                If wide Then
                    For g=0 To 9
                        reader.Put(1,g+1,"Batch " & (g+1))
                        For r=0 To 9 : reader.Put(r+2,g+1,gear(g)(r)) : Next
                    Next
                Else
                    reader.Put(1,1,"Batch") : reader.Put(1,2,"Value")
                    For g=0 To 9 : For r=0 To 9
                            reader.Put(g*10+r+2,1,"Batch " & (g+1)) : reader.Put(g*10+r+2,2,gear(g)(r))
                    Next : Next
                End If
                form.GroupedRangeReader=reader : form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
                form.RefEdit1.txtAddress.Text="'Sheet7'!" & If(whole,"A:A","A1:A101")
                form.RefEdit2.txtAddress.Text="'Sheet7'!" & If(wide,If(whole,"A:J","A1:J11"),If(whole,"B:B","B1:B101"))
                Dim message="",data=form.getDataMultipleGroups(message)
                Assert.IsNotNull(data,message)
                Assert.AreEqual(10,data.X.Length) : Assert.IsTrue(data.X.All(Function(g) g.Length=10))
                Dim prepared=WindowsAssumptionReportAdapter.Prepare(data,New AssumptionReportOptions(AssumptionReportKind.Homogeneity,New CochranCOptions(True)))
                outputs.Add(prepared.Computation.CochranC.Result)
                Assert.IsTrue(reader.MaxReadRows<=101)
            End Using
        Next
        Assert.AreEqual(outputs(0).Statistic,outputs(1).Statistic)
        Assert.AreEqual(outputs(0).SourceIdentity,outputs(1).SourceIdentity)
        Assert.AreEqual(outputs(0).OverallVariance,outputs(1).OverallVariance)
        CollectionAssert.AreEqual(outputs(0).Groups.Select(Function(g) g.Variance).ToArray(),outputs(1).Groups.Select(Function(g) g.Variance).ToArray())
    End Sub
    <TestMethod>
    Public Sub CorrectionTiedMaximumReportsAndMarkersKeepEveryIdentity()
        For Each extras In {1,18}
            Dim groups={New Double(){1,2,5},New Double(){2,1,5}}.Concat(Enumerable.Range(0,extras).Select(Function(j) New Double(){0,0,0})).ToArray()
            Dim result=CochranC.Analyze(groups,Enumerable.Range(0,groups.Length).Select(Function(j) "g" & j).ToArray(),Enumerable.Repeat("duplicate",groups.Length).ToArray())
            Assert.IsTrue(result.Available,result.Diagnostic)
            Assert.AreEqual(extras=18,result.Reject)
            CollectionAssert.AreEqual(New String(){"g0","g1"},result.MaximumIds.ToArray())
            Dim prepared As New CochranCPrepared(result,True),shape As New Shape
            graphics.CochranVarianceExcel.Render(prepared.Plot,314,987,Function() shape)
            Dim data=DirectCast(shape.Chart.Collection.Items(0),Series)
            For j=0 To 1
                Assert.IsTrue(result.Groups(j).IsObservedMaximum)
                Assert.AreEqual(result.Reject,result.Groups(j).IsFlagged)
                Assert.AreEqual(If(result.Reject,2,1),data.CapturedPoints(j+1).MarkerStyle)
                Dim report=prepared.Tables(1).ToArtifact(1).Model
                Assert.AreEqual(True,CBool(report.Values(j+1,5)))
                Assert.AreEqual(result.Reject,CBool(report.Values(j+1,6)))
                StringAssert.Contains(CStr(report.Values(j+1,0)),"g" & j)
            Next
        Next
    End Sub
End Class
