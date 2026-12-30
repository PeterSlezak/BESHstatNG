Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports System.Xml.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class HsuMcbPlotAdapterTests
    <TestMethod>
    Public Sub ShippingMcbEntryUsesTheSameManagedRecordedStandardPipeline()
        For Each method In GetType(graphics.MultipleComparisonPlotExcel).GetMethods(Reflection.BindingFlags.Static Or Reflection.BindingFlags.NonPublic).Where(Function(candidate) candidate.Name="AddHsuMcbData")
        Dim bytes=method.GetMethodBody().GetILAsByteArray(),found=False
        For i=0 To bytes.Length-5
            If bytes(i)<>&H28 Then Continue For
            Try
                If method.Module.ResolveMethod(BitConverter.ToInt32(bytes,i+1)).Name="RenderMcp" Then found=True
            Catch ex As ArgumentException
            End Try
        Next
        Assert.IsTrue(found)
        Next
    End Sub
    <DataTestMethod> <DataRow(True,.05)> <DataRow(False,.05)> <DataRow(True,.01)> <DataRow(False,.01)>
    Public Sub ActualMcpCommandsKeepAllRowsExactAsymmetricErrorsTitlesStylesAndStack(highest As Boolean,alpha As Double)
        Dim direction=If(highest,BestDirection.HighestMean,BestDirection.LowestMean),result=HsuMcbPreparationTests.Replay("unequal",direction,alpha),prepared=HsuMcbPlotTests.Prepared(result),diagnostic=""
        Dim data=HsuMcbMcp.Prepare(prepared,diagnostic)
        Assert.IsNotNull(data,diagnostic)
        Dim dunnett=DunnettMcp.Prepare(DunnettPlotTests.RetainedWorked(alpha).Result,diagnostic)
        Dim preceding=DunnettPlotRenderer.NextTop(987,1300,1600),top=DunnettPlotRenderer.NextTop(987,preceding+graphics.MultipleComparisonPlotExcel.SuggestedHeight(dunnett),1600)
        Assert.AreEqual(24.0,top-(preceding+graphics.MultipleComparisonPlotExcel.SuggestedHeight(dunnett)))
        Dim shape As New DunnettMcpFollowupTests.DunnettPlotShape
        graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,top,560,Function() shape)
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
        Assert.AreEqual(ComparisonChartPolicy.BuildTitle(data) & vbLf & "Constrained zero bounds are not equivalence",shape.Chart.ChartTitle.Text)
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
        Dim result=HsuMcbPlotTests.SmallFamily(0,alpha:=.5),prepared=HsuMcbPlotTests.Prepared(result),diagnostic="",data=HsuMcbMcp.Prepare(prepared,diagnostic)
        Dim existing As New DunnettMcpFollowupTests.DunnettPlotShape,owned As New DunnettMcpFollowupTests.DunnettPlotShape,creates=0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function()
                                                                                                                                     creates+=1 : Return owned
                                                                                                                                 End Function,Function() True))
        Assert.AreEqual(0,creates)
        Dim checks=0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function() owned,Function()
                                                                                                                                                       checks+=1 : Return checks=2
                                                                                                                                                   End Function))
        Assert.IsTrue(owned.Deleted) : Assert.IsFalse(existing.Deleted)
        owned=New DunnettMcpFollowupTests.DunnettPlotShape : owned.Chart.Collection.FailLabel=True
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function() owned))
        Assert.IsTrue(owned.Deleted) : Assert.IsFalse(existing.Deleted)
        For i=0 To 1
            Dim nextShape As New DunnettMcpFollowupTests.DunnettPlotShape
            graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function() nextShape)
            CollectionAssert.AreEqual(New Double(){0,0},nextShape.Chart.Collection.Items(0).Plus)
            CollectionAssert.AreEqual(New Double(){0,0},nextShape.Chart.Collection.Items(0).Minus)
            Assert.IsFalse(nextShape.Deleted)
        Next
        Assert.IsNull(HsuMcbMcp.Prepare(HsuMcbPlotTests.Prepared(result,False),diagnostic))
        Assert.IsFalse(String.IsNullOrWhiteSpace(diagnostic))
        Dim largeLabel=HsuMcbPlotTests.SmallFamily(1,label:=New String("L"c,241)),unavailable=HsuMcbPlotTests.Prepared(largeLabel)
        Assert.IsTrue(unavailable.Result.Available) : Assert.AreEqual(3,unavailable.Tables.Count)
        Assert.IsNull(HsuMcbMcp.Prepare(unavailable,diagnostic))
        Assert.IsFalse(String.IsNullOrWhiteSpace(diagnostic))
    End Sub
    <TestMethod>
    Public Sub TwentyRowsUseTheActualSharedRendererAndNoNativeObject()
        Dim prepared=HsuMcbPlotTests.Prepared(HsuMcbPreparationTests.Replay("domain-8",BestDirection.HighestMean,.05)),diagnostic="",data=HsuMcbMcp.Prepare(prepared,diagnostic),shape As New DunnettMcpFollowupTests.DunnettPlotShape
        Assert.IsNotNull(data,diagnostic)
        graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function() shape)
        Assert.AreEqual(20,shape.Chart.Collection.Items(0).Labels.Count)
        Assert.AreEqual(CSng(prepared.BoundSpec.Height),shape.Height)
        Assert.IsTrue(shape.Height<=6000)
    End Sub
    <DataTestMethod>
    <DataRow(True, "en-US")> <DataRow(False, "sk-SK")>
    Public Sub ExactBestOtherTieSurvivesNativeInputAndRecordedOutput(wide As Boolean, cultureName As String)
        Dim original = Globalization.CultureInfo.CurrentCulture
        Dim originalUi = Globalization.CultureInfo.CurrentUICulture
        Try
            Dim culture = Globalization.CultureInfo.GetCultureInfo(cultureName)
            Globalization.CultureInfo.CurrentCulture = culture
            Globalization.CultureInfo.CurrentUICulture = culture
            Dim reader As New DunnettInputFollowupTests.GridReader
            Dim groups = {New Double() {0, 0.1, 1.5}, New Double() {0.1, 0.5, 1}, New Double() {0, 0.1, 0.2}}
            Dim labels = {"A", "B", "C"}
            If Not wide Then
                reader.Put(1, 2, "ID")
                reader.Put(1, 3, "Value")
            End If
            For i = 0 To groups.Length - 1
                If wide Then reader.Put(1, 2 + i, labels(i))
                For j = 0 To groups(i).Length - 1
                    If wide Then
                        reader.Put(j + 2, i + 2, groups(i)(j))
                    Else
                        reader.Put(i * 3 + j + 2, 2, labels(i))
                        reader.Put(i * 3 + j + 2, 3, groups(i)(j))
                    End If
                Next
            Next
            Dim message = ""
            Dim input = WindowsInputRanges.AcquireGrouped(Not wide, "'Data'!B1:B10",
                If(wide, "'Data'!B1:D4", "'Data'!C1:C10"), reader.WorkbookName, AddressOf reader.Read, message)
            Assert.IsNotNull(input, message)
            Dim result = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(input,
                New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, dunnett:=Nothing,
                    hsuMcb:=New HsuMcbOptions(BestDirection.HighestMean, True)))
            Dim prepared = result.HsuMcb
            Assert.IsTrue(prepared.Result.Available, prepared.Result.Diagnostic)
            Dim report = prepared.Tables(1).ToLegacyTable().ToOutputModel()
            Dim diagnostic = "", chart = HsuMcbMcp.Prepare(prepared, diagnostic)
            Assert.IsNotNull(chart, diagnostic)
            Dim recording As New DunnettMcpFollowupTests.DunnettPlotShape
            graphics.MultipleComparisonPlotExcel.RenderMcp(chart, 314, 987, 560, Function() recording)
            Dim points = recording.Chart.Collection.Items(0)
            CollectionAssert.AreEqual(New Double() {0, 0}, DirectCast(recording.Chart.Collection.Items(1).XValues, Double()))
            Dim refs = {"B [admitted:1]", "A [admitted:0]", "A [admitted:0]; B [admitted:1]"}
            Dim capture As New XElement("hsu-tie", New XAttribute("layout", If(wide, "Column", "ID")), New XAttribute("culture", cultureName))
            For i = 0 To 2
                Dim row = prepared.Result.Comparisons(i), r = report.TitleRows + report.HeaderTopRows + i
                Assert.AreEqual(refs(i), CStr(report.Values(r, 3)))
                Assert.AreEqual(i < 2, CBool(report.Values(r, 9)))
                Assert.AreEqual("Retained candidate", CStr(report.Values(r, 8)))
                Assert.IsInstanceOfType(report.Values(r, 5), GetType(Double))
                Assert.AreEqual(If(i < 2, 0.0, -13.0 / 30.0), CDbl(report.Values(r, 5)), 1.0E-16)
                Assert.AreEqual(row.Estimate, DirectCast(points.XValues, Double())(i))
                Assert.AreEqual(row.Upper, row.Estimate + points.Plus(i), 1.0E-15)
                Assert.AreEqual(row.Lower, row.Estimate - points.Minus(i), 1.0E-15)
                StringAssert.Contains(points.Labels(i).DataLabel.Text, row.Group.Id)
                capture.Add(New XElement("row", New XAttribute("id", row.Group.Id), New XAttribute("bestOthers", CStr(report.Values(r, 3))),
                    New XAttribute("observedBest", CBool(report.Values(r, 9))), New XAttribute("candidate", CStr(report.Values(r, 8))),
                    New XAttribute("estimate", row.Estimate), New XAttribute("lower", row.Lower), New XAttribute("upper", row.Upper)))
            Next
            DunnettInputFollowupTests.Capture("hsu-exact-tie-" & cultureName, capture)
        Finally
            Globalization.CultureInfo.CurrentCulture = original
            Globalization.CultureInfo.CurrentUICulture = originalUi
        End Try
    End Sub
End Class
