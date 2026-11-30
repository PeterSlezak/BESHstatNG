Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports System.Xml.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class HsuMcb58AdapterTests
    <TestMethod>
    Public Sub ShippingMcbEntryUsesTheSameManagedRecordedStandardPipeline()
        Dim method=GetType(graphics.MultipleComparisonPlotExcel).GetMethod("AddHsuMcbData58",Reflection.BindingFlags.Static Or Reflection.BindingFlags.NonPublic)
        Dim bytes=method.GetMethodBody().GetILAsByteArray(),found=False
        For i=0 To bytes.Length-5
            If bytes(i)<>&H28 Then Continue For
            Try
                If method.Module.ResolveMethod(BitConverter.ToInt32(bytes,i+1)).Name="RenderMcp55" Then found=True
            Catch ex As ArgumentException
            End Try
        Next
        Assert.IsTrue(found)
    End Sub
    <DataTestMethod> <DataRow(True,.05)> <DataRow(False,.05)> <DataRow(True,.01)> <DataRow(False,.01)>
    Public Sub ActualMcpCommandsKeepAllRowsExactAsymmetricErrorsTitlesStylesAndStack(highest As Boolean,alpha As Double)
        Dim direction=If(highest,BestDirection.HighestMean,BestDirection.LowestMean),result=HsuMcb57Tests.Replay("unequal",direction,alpha),prepared=HsuMcb58Tests.Prepared(result),diagnostic=""
        Dim data=HsuMcbMcp58.Prepare(prepared,diagnostic)
        Assert.IsNotNull(data,diagnostic)
        Dim dunnett=DunnettMcp55.Prepare(Dunnett55Tests.RetainedWorked(alpha).Result,diagnostic)
        Dim preceding=DunnettPlotRenderer55.NextTop(987,1300,1600),top=DunnettPlotRenderer55.NextTop(987,preceding+graphics.MultipleComparisonPlotExcel.SuggestedHeight(dunnett),1600)
        Assert.AreEqual(24.0,top-(preceding+graphics.MultipleComparisonPlotExcel.SuggestedHeight(dunnett)))
        Dim shape As New DunnettMcpFollowupTests.Shape55
        graphics.MultipleComparisonPlotExcel.RenderMcp55(data,314,top,560,Function() shape)
        Assert.IsFalse(shape.Deleted)
        Assert.AreEqual(CSng(top),shape.Top) : Assert.AreEqual(314.0F,shape.Left)
        Assert.AreEqual(CSng(prepared.BoundSpec.Height),shape.Height)
        Assert.AreEqual(2,shape.Chart.Collection.Count)
        Dim series=shape.Chart.Collection.Items(0),zero=shape.Chart.Collection.Items(1)
        Assert.AreEqual(8,series.MarkerStyle) : Assert.AreEqual(7,series.MarkerSize)
        Assert.AreEqual(31 Or (78<<8) Or (121<<16),series.MarkerForegroundColor)
        Assert.AreEqual(1,series.ErrorBars.EndStyle)
        Assert.AreEqual(-4168,series.Direction) : Assert.AreEqual(-4114,series.ErrorType)
        Assert.AreEqual(4,zero.Format.Line.DashStyle)
        Assert.IsFalse(shape.Chart.HasLegend)
        Assert.AreEqual(-4142,shape.Chart.Y.TickLabelPosition)
        Assert.AreEqual(ComparisonChartPolicy35.BuildTitle(data),shape.Chart.ChartTitle.Text)
        Assert.AreEqual("Mean minus best of other means",shape.Chart.X.AxisTitle.Text)
        CollectionAssert.AreEqual(New Double(){0,0},DirectCast(zero.XValues,Double()))
        Assert.AreEqual(prepared.BoundSpec.Scale.Min,shape.Chart.X.MinimumScale)
        Assert.AreEqual(prepared.BoundSpec.Scale.Max,shape.Chart.X.MaximumScale)
        Dim x As New XElement("MCB-MCP",New XAttribute("direction",CInt(direction)),New XAttribute("alpha",alpha),New XAttribute("title",shape.Chart.ChartTitle.Text),New XAttribute("axisTitle",shape.Chart.X.AxisTitle.Text),New XAttribute("min",shape.Chart.X.MinimumScale),New XAttribute("max",shape.Chart.X.MaximumScale),New XAttribute("left",shape.Left),New XAttribute("top",shape.Top),New XAttribute("height",shape.Height),New XAttribute("zero",0),New XAttribute("zeroDash",zero.Format.Line.DashStyle),New XAttribute("marker",series.MarkerStyle),New XAttribute("legend",shape.Chart.HasLegend))
        For i=0 To result.Comparisons.Count-1
            Dim row=result.Comparisons(i)
            Assert.AreEqual(row.Estimate,DirectCast(series.XValues,Double())(i))
            Assert.AreEqual(row.Upper-row.Estimate,series.Plus(i))
            Assert.AreEqual(row.Estimate-row.Lower,series.Minus(i))
            Assert.AreEqual(data.Labels(i),series.Labels(i).DataLabel.Text)
            Assert.AreEqual(0,series.Labels(i).DataLabel.Position)
            Assert.IsTrue(series.Plus(i)>=0 AndAlso series.Minus(i)>=0)
            x.Add(New XElement("row",New XAttribute("id",row.Group.Id),New XAttribute("label",series.Labels(i).DataLabel.Text),New XAttribute("estimate",DirectCast(series.XValues,Double())(i)),New XAttribute("lower",row.Lower),New XAttribute("upper",row.Upper),New XAttribute("plus",series.Plus(i)),New XAttribute("minus",series.Minus(i)),New XAttribute("y",DirectCast(series.Values,Double())(i)),New XAttribute("retained",row.Retained),New XAttribute("boundary",row.Boundary)))
        Next
        DunnettInputFollowupTests.Capture("MCB-MCP-" & CInt(direction) & "-" & alpha.ToString(Globalization.CultureInfo.InvariantCulture),x)
    End Sub
    <TestMethod>
    Public Sub CancellationFaultRepeatAndUnavailableOwnOnlyNewCharts()
        Dim result=HsuMcb58Tests.SmallFamily(0,alpha:=.5),prepared=HsuMcb58Tests.Prepared(result),diagnostic="",data=HsuMcbMcp58.Prepare(prepared,diagnostic)
        Dim existing As New DunnettMcpFollowupTests.Shape55,owned As New DunnettMcpFollowupTests.Shape55,creates=0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp55(data,314,987,560,Function()
                                                                                                                                     creates+=1 : Return owned
                                                                                                                                 End Function,Function() True))
        Assert.AreEqual(0,creates)
        Dim checks=0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp55(data,314,987,560,Function() owned,Function()
                                                                                                                                                       checks+=1 : Return checks=2
                                                                                                                                                   End Function))
        Assert.IsTrue(owned.Deleted) : Assert.IsFalse(existing.Deleted)
        owned=New DunnettMcpFollowupTests.Shape55 : owned.Chart.Collection.FailLabel=True
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp55(data,314,987,560,Function() owned))
        Assert.IsTrue(owned.Deleted) : Assert.IsFalse(existing.Deleted)
        For i=0 To 1
            Dim nextShape As New DunnettMcpFollowupTests.Shape55
            graphics.MultipleComparisonPlotExcel.RenderMcp55(data,314,987,560,Function() nextShape)
            CollectionAssert.AreEqual(New Double(){0,0},nextShape.Chart.Collection.Items(0).Plus)
            CollectionAssert.AreEqual(New Double(){0,0},nextShape.Chart.Collection.Items(0).Minus)
            Assert.IsFalse(nextShape.Deleted)
        Next
        Assert.IsNull(HsuMcbMcp58.Prepare(HsuMcb58Tests.Prepared(result,False),diagnostic))
        Assert.IsFalse(String.IsNullOrWhiteSpace(diagnostic))
        Dim largeLabel=HsuMcb58Tests.SmallFamily(1,label:=New String("L"c,241)),unavailable=HsuMcb58Tests.Prepared(largeLabel)
        Assert.IsTrue(unavailable.Result.Available) : Assert.AreEqual(3,unavailable.Tables.Count)
        Assert.IsNull(HsuMcbMcp58.Prepare(unavailable,diagnostic))
        Assert.IsFalse(String.IsNullOrWhiteSpace(diagnostic))
    End Sub
    <TestMethod>
    Public Sub TwentyRowsUseTheActualSharedRendererAndNoNativeObject()
        Dim prepared=HsuMcb58Tests.Prepared(HsuMcb57Tests.Replay("domain-8",BestDirection.HighestMean,.05)),diagnostic="",data=HsuMcbMcp58.Prepare(prepared,diagnostic),shape As New DunnettMcpFollowupTests.Shape55
        Assert.IsNotNull(data,diagnostic)
        graphics.MultipleComparisonPlotExcel.RenderMcp55(data,314,987,560,Function() shape)
        Assert.AreEqual(20,shape.Chart.Collection.Items(0).Labels.Count)
        Assert.AreEqual(CSng(prepared.BoundSpec.Height),shape.Height)
        Assert.IsTrue(shape.Height<=6000)
    End Sub
End Class
