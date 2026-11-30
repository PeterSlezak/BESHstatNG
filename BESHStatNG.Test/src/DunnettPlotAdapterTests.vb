Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Windows.Forms
Imports System.Xml.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class DunnettPlotAdapterTests
    Public Class DunnettPlotParagraph
        Public Property Alignment As Integer
    End Class
    Public Class DunnettPlotRange
        Inherits FriedmanPlotsAdapterTests.FriedmanPlotStyleRange
        Public Property ParagraphFormat As New DunnettPlotParagraph
    End Class
    Public Class DunnettPlotFrame
        Inherits FriedmanPlotsAdapterTests.FriedmanPlotStyleFrame
        Public Shadows Property TextRange As New DunnettPlotRange
    End Class
    Public Class DunnettPlotDrawingShape
        Inherits FriedmanPlotsAdapterTests.FriedmanPlotStyleShape
        Public Shadows Property TextFrame2 As New DunnettPlotFrame
        Public Property Name As String=""
        Public Property AlternativeText As String=""
        Public Property Kind As String
        Public Property Arguments As Double()
    End Class
    Public Class DunnettPlotDrawingShapes
        Public ReadOnly Items As New List(Of DunnettPlotDrawingShape)
        Public FailAt As Integer
        Private Function Add(kind As String, values As Double()) As DunnettPlotDrawingShape
            If FailAt>0 AndAlso Items.Count+1=FailAt Then Throw New InvalidOperationException("primitive draw fault")
            Dim shape As New DunnettPlotDrawingShape With {.Kind=kind,.Arguments=values}
            Items.Add(shape) : Return shape
        End Function
        Public Function AddTextbox(orientation As Integer, x As Single,y As Single,w As Single,h As Single) As DunnettPlotDrawingShape
            Return Add("text",{orientation,x,y,w,h})
        End Function
        Public Function AddShape(kind As Integer,x As Single,y As Single,w As Single,h As Single) As DunnettPlotDrawingShape
            Return Add("shape",{kind,x,y,w,h})
        End Function
        Public Function AddLine(x As Single,y As Single,x2 As Single,y2 As Single) As DunnettPlotDrawingShape
            Return Add("line",{x,y,x2,y2})
        End Function
    End Class
    Public Class DunnettPlotRecorder
        Implements IDunnettPlotSurface
        Public ReadOnly Created As New List(Of String)
        Public ReadOnly Deleted As New List(Of String)
        Public ReadOnly Shapes As New DunnettPlotDrawingShapes
        Public ReadOnly Placements As New List(Of Double())
        Public FailCreate As Boolean
        Public Function Create(left As Double,top As Double,width As Double,height As Double) As String Implements IDunnettPlotSurface.Create
            If FailCreate Then Throw New InvalidOperationException("create fault")
            Dim id="new-" & (Created.Count+1).ToString(CultureInfo.InvariantCulture)
            Created.Add(id) : Placements.Add({left,top,width,height}) : Return id
        End Function
        Public Sub Draw(id As String,scene As DunnettPlotScene) Implements IDunnettPlotSurface.Draw
            For Each p In scene.Primitives
                DunnettExcelSurface.DrawPrimitive(Shapes,p)
            Next
        End Sub
        Public Sub Delete(id As String) Implements IDunnettPlotSurface.Delete
            Assert.IsTrue(Created.Contains(id)) : Deleted.Add(id)
        End Sub
    End Class
    <TestMethod>
    Public Sub ActualAdapterCommandsMatchTheStoredSceneStylesAndNonDefaultPlacement()
        Dim scene=DunnettPlotTests.RetainedWorked(0.05).Scene, recorder As New DunnettPlotRecorder
        Dim top=DunnettPlotRenderer.NextTop(987,1300,1600)
        Assert.AreEqual(1624.0,top)
        Assert.AreEqual(1,DunnettPlotRenderer.Render(scene,314,top,recorder))
        CollectionAssert.AreEqual(New Double(){314,1624,scene.Width,scene.Height},recorder.Placements(0))
        Assert.AreEqual(scene.Primitives.Length,recorder.Shapes.Items.Count)
        For i=0 To scene.Primitives.Length-1
            Dim p=scene.Primitives(i), s=recorder.Shapes.Items(i)
            Assert.AreEqual("Dunnett55." & p.Id,s.Name)
            If p.Kind="line" Then
                CollectionAssert.AreEqual(New Double(){CDbl(CSng(p.X)),CDbl(CSng(p.Y)),CDbl(CSng(p.X2)),CDbl(CSng(p.Y2))},s.Arguments)
                Assert.AreEqual(If(p.Dashed,4,1),s.Line.DashStyle)
                Assert.AreEqual(CSng(p.Weight),s.Line.Weight)
            ElseIf p.Kind="text" Then
                Assert.AreEqual(p.Text,s.TextFrame2.TextRange.Text)
                Assert.AreEqual("Arial",s.TextFrame2.TextRange.Font.Name)
                Assert.AreEqual(p.FontSize,s.TextFrame2.TextRange.Font.Size)
                Assert.AreEqual(If(p.CenterText,2,1),s.TextFrame2.TextRange.ParagraphFormat.Alignment)
                Assert.AreEqual(0.0,s.TextFrame2.MarginLeft)
                Assert.AreEqual(0.0,s.TextFrame2.MarginRight)
                Assert.AreEqual(CDbl(CSng(p.X))+CDbl(CSng(p.X2))/2,s.Arguments(1)+s.Arguments(3)/2)
            Else
                Assert.AreEqual(If(p.Filled,&H473424,&HFFFFFF),s.Fill.ForeColor.RGB)
            End If
        Next
        Dim directory=DunnettPlotTests.CaptureDirectory()
        If Not String.IsNullOrEmpty(directory) Then
            DunnettPlotTests.Capture("windows-scene",scene)
            Dim root As New XElement("recording",New XAttribute("left",314),New XAttribute("top",top),New XAttribute("reportBottom",987),New XAttribute("earlierBottom1",1300),New XAttribute("earlierBottom2",1600))
            For Each shape In recorder.Shapes.Items
                root.Add(New XElement("command",New XAttribute("id",shape.Name),New XAttribute("kind",shape.Kind),
                    New XAttribute("arguments",String.Join(",",shape.Arguments.Select(Function(v) v.ToString("R",CultureInfo.InvariantCulture)))),
                    New XAttribute("text",shape.TextFrame2.TextRange.Text),New XAttribute("alignment",shape.TextFrame2.TextRange.ParagraphFormat.Alignment),New XAttribute("marginLeft",shape.TextFrame2.MarginLeft),New XAttribute("marginRight",shape.TextFrame2.MarginRight),New XAttribute("dash",shape.Line.DashStyle),New XAttribute("weight",shape.Line.Weight),New XAttribute("font",shape.TextFrame2.TextRange.Font.Name),
                    New XAttribute("fontSize",shape.TextFrame2.TextRange.Font.Size),New XAttribute("lineColor",shape.Line.ForeColor.RGB),New XAttribute("fillColor",shape.Fill.ForeColor.RGB)))
            Next
            Dim document As New XDocument(root)
            document.Save(Global.System.IO.Path.Combine(directory,"windows-recording.xml"))
        End If
    End Sub
    <TestMethod>
    Public Sub FailureCancellationRepeatedRunsAndOverwriteDeclineOwnOnlyNewCharts()
        Dim scene=DunnettPlotScene.Build(DunnettPlotTests.SingleFamily(1))
        Dim declined As New DunnettPlotRecorder
        Assert.AreEqual(0,DunnettPlotRenderer.Render(scene,314,987,declined,overwriteAllowed:=False))
        Assert.AreEqual(0,DunnettPlotRenderer.Render(scene,314,987,declined,writeSucceeded:=False))
        Assert.AreEqual(0,declined.Created.Count)
        Dim createFault As New DunnettPlotRecorder With {.FailCreate=True}
        Assert.ThrowsException(Of InvalidOperationException)(Sub() DunnettPlotRenderer.Render(scene,314,987,createFault))
        Assert.AreEqual(0,createFault.Deleted.Count)
        Dim drawingFault As New DunnettPlotRecorder : drawingFault.Shapes.FailAt=5
        Assert.ThrowsException(Of InvalidOperationException)(Sub() DunnettPlotRenderer.Render(scene,314,987,drawingFault))
        CollectionAssert.AreEqual(New String(){"new-1"},drawingFault.Deleted.ToArray())
        Dim cancelled As New DunnettPlotRecorder, checks=0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() DunnettPlotRenderer.Render(scene,314,987,cancelled,Function()
                                                                                                                                 checks+=1 : Return checks=2
                                                                                                                             End Function))
        CollectionAssert.AreEqual(New String(){"new-1"},cancelled.Deleted.ToArray())
        Dim repeated As New DunnettPlotRecorder
        For i=1 To 2
            Assert.AreEqual(1,DunnettPlotRenderer.Render(scene,314,987,repeated))
        Next
        Assert.AreEqual(2,repeated.Created.Count)
        Assert.AreEqual(0,repeated.Deleted.Count)
    End Sub
    <DataTestMethod> <DataRow(-8.0)> <DataRow(0.0)> <DataRow(8.0)> <DataRow(1.0E-150)> <DataRow(1.0E150)>
    Public Sub ActualExcelParagraphAlignmentMatchesSvgAndMeasuredBoxCenters(value As Double)
        Dim extreme=value<>0 AndAlso (Math.Abs(value)<1.0E-100 OrElse Math.Abs(value)>1.0E100)
        Dim scene=DunnettPlotScene.Build(DunnettPlotTests.SingleFamily(If(extreme,-1,value),If(extreme,value,1),New String("L"c,120)))
        Assert.IsTrue(scene.Available,scene.Diagnostic)
        For Each primitive In scene.Primitives.Where(Function(p) p.Kind="text")
            Dim shapes As New DunnettPlotDrawingShapes
            DunnettExcelSurface.DrawPrimitive(shapes,primitive)
            Dim shape=shapes.Items.Single()
            Assert.AreEqual(If(primitive.CenterText,2,1),shape.TextFrame2.TextRange.ParagraphFormat.Alignment)
            Assert.AreEqual(0.0,shape.TextFrame2.MarginLeft)
            Assert.AreEqual(0.0,shape.TextFrame2.MarginRight)
        Next
        DunnettPlotTests.AssertTextAlignment(scene)
    End Sub
    <TestMethod>
    Public Sub ActualLegacyUdfSpillsAreCapturedWithoutNativeExcel()
        Dim input As Object(,)={{"A","C","B","D"},{11,8,7,13},{12,9,8,14},{13,10,9,15},{14,11,10,16},{Nothing,12,11,17},{Nothing,Nothing,12,18},{Nothing,Nothing,Nothing,19}}
        Dim calls As New Dictionary(Of String,Object) From {
            {"ANOVA1",WorksheetFunctions.ParametricUDFs.ANOVA1(input)},
            {"ANOVA1_WELCH",WorksheetFunctions.ParametricUDFs.ANOVA1_WELCH(input)}}
        For Each selector In {"tukey","gh","lsd","bonferroni","all"}
            calls.Add("ANOVA1_MCP_" & selector,WorksheetFunctions.ParametricUDFs.ANOVA1_MCP(input,Nothing,selector,0.05))
        Next
        Dim root As New XElement("spills")
        For Each item In calls
            Assert.IsInstanceOfType(item.Value,GetType(Object(,)),item.Key)
            Dim values=DirectCast(item.Value,Object(,)), spill As New XElement("spill",New XAttribute("name",item.Key),New XAttribute("rows",values.GetLength(0)),New XAttribute("columns",values.GetLength(1)))
            Assert.IsTrue(values.GetLength(0)>1 AndAlso values.GetLength(1)>=5)
            For r=0 To values.GetLength(0)-1
                For c=0 To values.GetLength(1)-1
                    Dim value=values(r,c), text=If(value Is Nothing,"",Convert.ToString(value,CultureInfo.InvariantCulture))
                    If TypeOf value Is Double Then text=CDbl(value).ToString("R",CultureInfo.InvariantCulture)
                    spill.Add(New XElement("cell",New XAttribute("row",r),New XAttribute("column",c),New XAttribute("type",If(value Is Nothing,"null",value.GetType().FullName)),New XAttribute("value",text)))
                Next
            Next
            root.Add(spill)
        Next
        Dim directory=DunnettPlotTests.CaptureDirectory()
        If Not String.IsNullOrEmpty(directory) Then
            Global.System.IO.Directory.CreateDirectory(directory)
            Dim document As New XDocument(root)
            document.Save(Global.System.IO.Path.Combine(directory,"legacy-udf-spills.xml"))
        End If
    End Sub
End Class
