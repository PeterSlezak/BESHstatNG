Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Xml.Linq
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class DunnettMcpFollowupTests
    <TestMethod>
    Public Sub BothShippingEntriesDelegateToTheRecordedCommonPipeline()
        Dim owner=GetType(graphics.MultipleComparisonPlotExcel)
        For Each name In {"AddPlot","AddDunnettData"}
            For Each method In owner.GetMethods(Reflection.BindingFlags.Static Or Reflection.BindingFlags.Public Or Reflection.BindingFlags.NonPublic).Where(Function(candidate) candidate.Name=name)
            Dim bytes=method.GetMethodBody().GetILAsByteArray(),found=False
            For i=0 To bytes.Length-5
                If bytes(i)<>&H28 Then Continue For
                Try
                    If method.Module.ResolveMethod(BitConverter.ToInt32(bytes,i+1)).Name="RenderMcp" Then found=True
                Catch ex As ArgumentException
                End Try
            Next
            Assert.IsTrue(found,name & " must use the same command pipeline exercised by managed drawings.")
            Next
        Next
    End Sub
    Public Class DunnettPlotErrorBars
        Public Property EndStyle As Integer
        Public Property Format As New DunnettPlotFormat
    End Class
    Public Class DunnettPlotFormat
        Public Property Line As New FriedmanPlotsAdapterTests.FriedmanPlotStyleLine
    End Class
    Public Class DunnettPlotTitle
        Public Property Text As String
        Public Property Font As New FriedmanPlotsAdapterTests.FriedmanPlotStyleFont
    End Class
    Public Class DunnettPlotPoint
        Public Property HasDataLabel As Boolean
        Public FailMarker As Boolean
        Public MarkerWrites As Integer
        Private marker As Integer
        Public Property MarkerStyle As Integer
            Get
                Return marker
            End Get
            Set(value As Integer)
                MarkerWrites+=1
                If FailMarker Then Throw New InvalidOperationException("injected point marker fault")
                marker=value
            End Set
        End Property
        Public Property DataLabel As New DunnettPlotLabel
    End Class
    Public Class DunnettPlotLabel
        Inherits DunnettPlotTitle
        Public FailPosition As Boolean
        Public PositionWrites As Integer
        Private positionValue As Integer
        Public Property Position As Integer
            Get
                Return positionValue
            End Get
            Set(value As Integer)
                PositionWrites+=1
                If FailPosition Then Throw New InvalidOperationException("injected label position fault")
                positionValue=value
            End Set
        End Property
    End Class
    Public Class DunnettPlotAxis
        Public Property MinimumScale As Double
        Public Property MaximumScale As Double
        Public Property MajorUnit As Double
        Public Property CrossesAt As Double
        Public Property HasTitle As Boolean
        Public Property HasMajorGridlines As Boolean
        Public Property MajorUnitIsAuto As Boolean
        Public Property ReversePlotOrder As Boolean
        Public Property TickLabelPosition As Integer
        Public Property MajorTickMark As Integer
        Public Property AxisTitle As New DunnettPlotTitle
        Public Property MajorGridlines As New DunnettPlotGrid
    End Class
    Public Class DunnettPlotGrid
        Public Deleted As Boolean
        Public Property Border As New SemanticChartBorder
        Public Sub Delete()
            Deleted=True
        End Sub
    End Class
    Public Class SemanticChartBorder
        Public Property Color As Integer
        Public Property Weight As Integer
    End Class
    Public Class SemanticChartLegendEntry
        Public Property Deleted As Boolean
        Public Sub Delete()
            Deleted = True
        End Sub
    End Class

    Public Class SemanticChartLegend
        Public ReadOnly Entries As New Dictionary(Of Integer, SemanticChartLegendEntry)
        Public Function LegendEntries(index As Integer) As SemanticChartLegendEntry
            Dim entry As SemanticChartLegendEntry = Nothing
            If Not Entries.TryGetValue(index, entry) Then
                entry = New SemanticChartLegendEntry()
                Entries.Add(index, entry)
            End If
            Return entry
        End Function
        Public Property Position As Integer
        Public Property Font As New FriedmanPlotsAdapterTests.FriedmanPlotStyleFont
    End Class
    Public Class DunnettPlotSeries
        Public Property Name As String
        Public Property XValues As Object
        Public Property Values As Object
        Public Property ChartType As Integer
        Public Property MarkerStyle As Integer
        Public Property MarkerSize As Integer
        Public Property MarkerForegroundColor As Integer
        Public Property MarkerBackgroundColor As Integer
        Public Property Border As New SemanticChartBorder
        Public Property Format As New DunnettPlotFormat
        Public Property ErrorBars As New DunnettPlotErrorBars
        Public Plus As Double(), Minus As Double(), Direction As Integer, Include As Integer, ErrorType As Integer
        Public FailLabel As Boolean
        Public FailLabelPosition As Boolean
        Public FailMarker As Boolean
        Public ReadOnly Labels As New List(Of DunnettPlotPoint)
        Public Sub ErrorBar(Direction As Integer, Include As Integer, Type As Integer, Amount As Object, MinusValues As Object)
            Me.Direction=Direction : Me.Include=Include : ErrorType=Type
            Plus=DirectCast(Amount,Double()) : Minus=DirectCast(MinusValues,Double())
        End Sub
        Public Sub ApplyDataLabels()
        End Sub
        Public Function Points(Optional index As Integer=0) As Object
            If FailLabel Then Throw New InvalidOperationException("injected label fault")
            If index=0 Then Return New DunnettPlotPointCount With {.Count=DirectCast(XValues,Double()).Length}
            While Labels.Count<index : Labels.Add(New DunnettPlotPoint With {.FailMarker=FailMarker,.DataLabel=New DunnettPlotLabel With {.FailPosition=FailLabelPosition}}) : End While
            Return Labels(index-1)
        End Function
    End Class
    Public Class DunnettPlotPointCount
        Public Property Count As Integer
    End Class
    Public Class DunnettPlotSeriesCollection
        Public FailLabelsForAllSeries As Boolean
        Public ReadOnly Items As New List(Of DunnettPlotSeries)
        Public FailLabel As Boolean
        Public FailLabelPosition As Boolean
        Public FailMarker As Boolean
        Public ReadOnly Property Count As Integer
            Get
                Return Items.Count
            End Get
        End Property
        Public Sub NewSeries()
            Items.Add(New DunnettPlotSeries With {.FailLabel=FailLabel AndAlso (Items.Count=0 OrElse FailLabelsForAllSeries),.FailLabelPosition=FailLabelPosition AndAlso Items.Count=0,.FailMarker=FailMarker AndAlso Items.Count=0})
        End Sub
    End Class
    Public Class DunnettPlotChart
        Public Property ChartType As Integer
        Public Property HasLegend As Boolean=True
        Public Property HasTitle As Boolean
        Public Property Legend As New SemanticChartLegend
        Public Property ChartTitle As New DunnettPlotTitle
        Public ReadOnly Collection As New DunnettPlotSeriesCollection
        Public ReadOnly X As New DunnettPlotAxis, Y As New DunnettPlotAxis
        Public Function SeriesCollection(Optional index As Integer=0) As Object
            Return If(index=0,DirectCast(Collection,Object),Collection.Items(index-1))
        End Function
        Public Function Axes(type As Integer,Optional group As Integer=1) As DunnettPlotAxis
            Assert.AreEqual(1,group)
            Return If(type=1,X,Y)
        End Function
    End Class
    Public Class DunnettPlotShape
        Public Property Left As Single
        Public Property Top As Single
        Public Property Width As Single
        Public Property Height As Single
        Public Property Chart As New DunnettPlotChart
        Private alternative As String=""
        Public FailAlternativeText As Boolean
        Public AlternativeTextWrites As Integer
        Public DeleteCount As Integer
        Public Property AlternativeText As String
            Get
                Return alternative
            End Get
            Set(value As String)
                AlternativeTextWrites+=1
                If FailAlternativeText Then Throw New InvalidOperationException("injected alternative text fault")
                alternative=value
            End Set
        End Property
        Public Deleted As Boolean
        Public FailDelete As Boolean
        Public Sub Delete()
            DeleteCount+=1
            If FailDelete Then Throw New InvalidOperationException("injected owned delete fault")
            Deleted=True
        End Sub
    End Class
    <DataTestMethod> <DataRow(0.05)> <DataRow(0.01)>
    Public Sub ReviewedStoredIntervalsUseActualSharedMcpCommandsAndAppearance(alpha As Double)
        Dim prepared=DunnettPlotTests.RetainedWorked(alpha), diagnostic=""
        Dim data=DunnettMcp.Prepare(prepared.Result,diagnostic)
        Assert.IsNotNull(data,diagnostic)
        Dim shape As New DunnettPlotShape, top=DunnettPlotRenderer.NextTop(987,1300,1600)
        Dim chart=graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,top,560,Function() shape)
        Assert.AreSame(shape.Chart,chart)
        Assert.IsFalse(shape.Deleted)
        Assert.AreEqual(314.0F,shape.Left) : Assert.AreEqual(1624.0F,shape.Top)
        Assert.AreEqual(CSng(graphics.MultipleComparisonPlotExcel.SuggestedHeight(data)),shape.Height)
        Assert.AreEqual(2,shape.Chart.Collection.Count)
        Dim points=shape.Chart.Collection.Items(0),zero=shape.Chart.Collection.Items(1)
        Assert.AreEqual(8,points.MarkerStyle) 'xlMarkerStyleCircle
        Assert.AreEqual(7,points.MarkerSize)
        Assert.AreEqual(31 Or (78<<8) Or (121<<16),points.MarkerForegroundColor)
        Assert.AreEqual(points.MarkerForegroundColor,points.MarkerBackgroundColor)
        Assert.AreEqual(1,points.ErrorBars.EndStyle)
        Assert.AreEqual(-4168,points.Direction) 'xlX
        Assert.AreEqual(-4114,points.ErrorType) 'xlErrorBarTypeCustom
        Assert.AreEqual(1,points.Include) 'xlBoth
        Assert.AreEqual(4,zero.Format.Line.DashStyle)
        CollectionAssert.AreEqual(New Double(){0,0},DirectCast(zero.XValues,Double()))
        Assert.IsFalse(shape.Chart.HasLegend)
        Assert.AreEqual("Two-sided single-step Dunnett simultaneous " & ((1-alpha)*100).ToString("0") & "% CIs" & vbLf & "Treatment minus control; null = 0",shape.Chart.ChartTitle.Text)
        Assert.AreEqual("Treatment minus control",shape.Chart.X.AxisTitle.Text)
        Assert.AreEqual(CInt(InteropExcel.XlTickLabelPosition.xlTickLabelPositionLow), shape.Chart.X.TickLabelPosition)
        Assert.AreEqual(CInt(InteropExcel.XlTickMark.xlTickMarkOutside), shape.Chart.X.MajorTickMark)
        Assert.AreEqual(shape.Chart.Y.MinimumScale, shape.Chart.Y.CrossesAt)
        For i=0 To data.Estimates.Length-1
            Dim row=prepared.Result.Comparisons(i)
            Assert.AreEqual(row.Difference,DirectCast(points.XValues,Double())(i))
            Assert.AreEqual(row.Upper-row.Difference,points.Plus(i))
            Assert.AreEqual(row.Difference-row.Lower,points.Minus(i))
            Assert.IsTrue(shape.Chart.X.MinimumScale<=row.Lower AndAlso shape.Chart.X.MaximumScale>=row.Upper)
            Assert.AreEqual(data.Labels(i),points.Labels(i).DataLabel.Text)
            Assert.IsTrue(points.Labels(i).HasDataLabel)
            Assert.IsTrue(data.Labels(i).Contains(row.Group.Id) AndAlso data.Labels(i).Contains(prepared.Result.Control.Id))
            Assert.AreEqual(0,points.Labels(i).DataLabel.Position) 'xlLabelPositionAbove
        Next
        Assert.IsTrue(shape.Chart.X.MinimumScale<=0 AndAlso shape.Chart.X.MaximumScale>=0)
        Dim capture As New XElement("MCP",New XAttribute("title",shape.Chart.ChartTitle.Text),New XAttribute("xTitle",shape.Chart.X.AxisTitle.Text),
            New XAttribute("left",shape.Left),New XAttribute("top",shape.Top),New XAttribute("width",shape.Width),New XAttribute("height",shape.Height),New XAttribute("min",shape.Chart.X.MinimumScale),New XAttribute("max",shape.Chart.X.MaximumScale),New XAttribute("major",shape.Chart.X.MajorUnit),
            New XAttribute("markerStyle",points.MarkerStyle),New XAttribute("markerColor",points.MarkerForegroundColor),New XAttribute("markerSize",points.MarkerSize),New XAttribute("errorCap",points.ErrorBars.EndStyle),New XAttribute("errorDirection",points.Direction),New XAttribute("errorType",points.ErrorType),New XAttribute("errorInclude",points.Include),
            New XAttribute("legend",shape.Chart.HasLegend),New XAttribute("yLabels",shape.Chart.Y.TickLabelPosition),New XAttribute("zeroDash",zero.Format.Line.DashStyle),
            New XElement("zero",New XAttribute("x",String.Join(",",DirectCast(zero.XValues,Double()))),New XAttribute("y",String.Join(",",DirectCast(zero.Values,Double())))))
        For i=0 To data.Estimates.Length-1
            capture.Add(New XElement("row",New XAttribute("label",points.Labels(i).DataLabel.Text),New XAttribute("labelPosition",points.Labels(i).DataLabel.Position),New XAttribute("y",DirectCast(points.Values,Double())(i)),New XAttribute("estimate",DirectCast(points.XValues,Double())(i)),New XAttribute("lower",data.LowerLimits(i)),New XAttribute("upper",data.UpperLimits(i)),New XAttribute("plus",points.Plus(i)),New XAttribute("minus",points.Minus(i))))
        Next
        DunnettInputFollowupTests.Capture("MCP-" & alpha.ToString(Globalization.CultureInfo.InvariantCulture),capture)
        data.Estimates(0)=999
        Assert.AreNotEqual(999.0,prepared.Result.Comparisons(0).Difference)
    End Sub
    <TestMethod>
    Public Sub ActualPipelineCancelsCleansOnlyOwnedChartAndPropagatesDrawingFault()
        Dim diagnostic="",data=DunnettMcp.Prepare(DunnettPlotTests.RetainedWorked(0.05).Result,diagnostic)
        Dim prior As New DunnettPlotShape, createCalls=0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function()
                                                                                                                                     createCalls+=1 : Return New DunnettPlotShape
                                                                                                                                 End Function,Function() True))
        Assert.AreEqual(0,createCalls)
        Dim owned As New DunnettPlotShape,checks=0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function() owned,Function()
                                                                                                                                                       checks+=1 : Return checks=2
                                                                                                                                                   End Function))
        Assert.IsTrue(owned.Deleted) : Assert.IsFalse(prior.Deleted)
        owned=New DunnettPlotShape : owned.Chart.Collection.FailLabel=True
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function() owned))
        Assert.IsTrue(owned.Deleted) : Assert.IsFalse(prior.Deleted)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function()
                                                                                                                                     Throw New InvalidOperationException("creation fault")
                                                                                                                                 End Function))
        For i=1 To 2
            Dim repeated As New DunnettPlotShape
            graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function() repeated)
            Assert.IsFalse(repeated.Deleted)
        Next
        Assert.IsFalse(prior.Deleted)
    End Sub
    <TestMethod>
    Public Sub LegacyTukeyUsesSamePipelineWithoutAppearanceOrHeightChange()
        Dim data As New MultipleComparisonPlotData With {.ProcedureName="Tukey-Kramer",.Alpha=0.05,.Labels={"A vs B"},.Estimates={1.0},.LowerLimits={-2.0},.UpperLimits={5.0}}
        Dim shape As New DunnettPlotShape
        graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function() shape)
        Assert.AreEqual(320.0F,shape.Height)
        Assert.AreEqual("Tukey-Kramer Simultaneous 95% CIs" & vbLf & "Differences of Means",shape.Chart.ChartTitle.Text)
        CollectionAssert.AreEqual(New Double(){4},shape.Chart.Collection.Items(0).Plus)
        CollectionAssert.AreEqual(New Double(){3},shape.Chart.Collection.Items(0).Minus)
        Assert.AreEqual("A vs B",shape.Chart.Collection.Items(0).Labels(0).DataLabel.Text)
    End Sub
    <DataTestMethod> <DataRow(-8.0,1.0)> <DataRow(0.0,1.0)> <DataRow(8.0,1.0)> <DataRow(-1.0,1.0E-150)> <DataRow(-1.0,1.0E150)>
    Public Sub SignedExtremeAndLongUnicodeLabelsUseStoredIntervalsAndReadableHeight(difference As Double,scale As Double)
        Dim result=DunnettPlotTests.SingleFamily(difference,scale,New String("Ž"c,120)),diagnostic=""
        Dim data=DunnettMcp.Prepare(result,diagnostic)
        Assert.IsNotNull(data,diagnostic)
        Dim shape As New DunnettPlotShape
        graphics.MultipleComparisonPlotExcel.RenderMcp(data,314,987,560,Function() shape)
        Assert.AreEqual(result.Comparisons(0).Difference,DirectCast(shape.Chart.Collection.Items(0).XValues,Double())(0))
        Assert.AreEqual(8,shape.Chart.Collection.Items(0).MarkerStyle)
        Assert.IsTrue(data.Labels(0).Contains(vbLf))
        Assert.IsTrue(shape.Height>=320 AndAlso shape.Height<=6000)
    End Sub
    <TestMethod>
    Public Sub WindowsAxisUnavailabilityHasSeparateDiagnosticAndPreservesInference()
        Dim result=DunnettPlotTests.SingleFamily(1.7E158,1.0E150),diagnostic=""
        Assert.IsTrue(result.Available)
        Assert.IsFalse(DunnettPlotScene.Build(result).Available)
        Dim data=DunnettMcp.Prepare(result,diagnostic)
        Assert.IsNull(data)
        Assert.IsTrue(diagnostic.StartsWith("Windows Dunnett MCP chart:",StringComparison.Ordinal))
        Assert.IsTrue(result.Available)
        Assert.IsNull(DunnettMcp.Prepare(DunnettPlotTests.SingleFamily(1,label:=New String("x"c,241)),diagnostic))
        Assert.IsFalse(String.IsNullOrWhiteSpace(diagnostic))
    End Sub
End Class
