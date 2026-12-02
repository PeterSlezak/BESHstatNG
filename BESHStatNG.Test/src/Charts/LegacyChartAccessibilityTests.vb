Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.StatisticalProcessControl
Imports SurvivalControlChartReference
Imports Microsoft.Office.Interop.Excel
Imports Microsoft.VisualStudio.TestTools.UnitTesting

'These invoke the shipping shape methods with managed objects at the COM effect boundary.
'They do not construct Excel, ChartObject, a workbook, or an RCW.
<TestClass>
Public Class LegacyChartAccessibilityTests
    Private Const Flags As BindingFlags = BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Instance Or BindingFlags.Static

    Private Shared Function Payload(owner As Type, name As String, ParamArray values As Object()) As Object
        Dim target = owner.GetNestedType(name, BindingFlags.NonPublic)
        Dim result = Activator.CreateInstance(target, True)
        For i = 0 To values.Length - 1 Step 2
            target.GetField(CStr(values(i)), Flags).SetValue(result, values(i + 1))
        Next
        Return result
    End Function

    Private Shared Sub DrawBullet(role As String, probe As SemanticShapeCollection)
        Dim owner = GetType(BulletChartExcel)
        Dim item = BulletChartCore.ComputeBasic({"Latency Ω"}, {12.0}, {10.0}, New Double(,) {{10, 20, 30}}).Items(0)
        Dim layout = Payload(owner, "DrawingLayout", "PlotLeft", 10.0, "PlotWidth", 300.0, "BandHeight", 20.0)
        Dim row = Payload(owner, "RowLayout", "BandCentreY", 50.0, "BandTop", 40.0)
        owner.GetMethod(role, Flags).Invoke(Nothing, {probe, item, New BulletChartAppearance(), layout, row, 0})
    End Sub

    <TestMethod>
    Public Sub KaplanMeierShippingDashPatternMatchesNamedNoncolorCycle()
        Dim method = GetType(graphics.KaplanMeierPlotExcel).GetMethod("SurvivalGroupDashStyle", Flags)
        Dim expected As Integer() = {1, 4, 3, 5, 6, 7, 8, 1}
        For i = 0 To expected.Length - 1
            Assert.AreEqual(expected(i), CInt(method.Invoke(Nothing, {i})))
        Next
    End Sub

    <DataTestMethod>
    <DataRow(8, True)><DataRow(1, True)><DataRow(2, True)><DataRow(3, True)>
    <DataRow(-4168, False)><DataRow(9, False)><DataRow(5, False)><DataRow(-4115, False)>
    Public Sub ShippingDumbbellEndpointRoleCommandsPreserveSelectedMarkerShape(style As Integer, supportsFill As Boolean)
        Dim chosen = CType(style, XlMarkerStyle)
        Dim first As New EndpointSeriesProbe With {.MarkerStyle = chosen, .MarkerBackgroundColor = 123}
        Dim second As New EndpointSeriesProbe With {.MarkerStyle = chosen, .MarkerBackgroundColor = 456}
        Assert.AreEqual(supportsFill, DumbbellPlotExcel.SupportsFilledEndpointMarker(chosen))
        DumbbellPlotExcel.ApplyEndpointRole(first, True, "Before Ω", chosen, 123, 16777215)
        DumbbellPlotExcel.ApplyEndpointRole(second, False, "After Ω", chosen, 456, 16777215)
        Assert.AreEqual(chosen, first.MarkerStyle)
        Assert.AreEqual(chosen, second.MarkerStyle)
        StringAssert.Contains(first.Name, "Before Ω (first")
        StringAssert.Contains(second.Name, "After Ω (second")
        Assert.AreEqual(If(supportsFill, 16777215, 123), first.MarkerBackgroundColor)
        Assert.AreEqual(456, second.MarkerBackgroundColor)
        Assert.AreEqual(supportsFill, first.Name.Contains("hollow"))
        Assert.AreEqual(supportsFill, second.Name.Contains("filled"))
    End Sub

    <DataTestMethod><DataRow("none")><DataRow("append")><DataRow("annotation")><DataRow("cleanup")>
    Public Sub ShippingCoxCompletionUsesSameOwnedIdentityAndRetiresOnlyThatOwner(fault As String)
        Dim owned As New CoxOwnerProbe(), unrelated As New CoxOwnerProbe()
        Dim events As New List(Of String)
        Dim append As System.Action = Sub()
            events.Add("append")
            owned.Adjusted += 1
            If fault = "append" Then Throw New InvalidOperationException("append failure")
        End Sub
        Dim annotate As System.Action(Of String) = Sub(text)
            events.Add("annotation")
            owned.AnnotationAttempts += 1
            If fault = "annotation" OrElse fault = "cleanup" Then Throw New InvalidOperationException("annotation failure")
            owned.Description = text
        End Sub
        Dim retire As System.Action = Sub()
            events.Add("retire")
            owned.Deleted += 1
            If fault = "cleanup" Then Throw New Exception("secondary cleanup failure")
        End Sub
        If fault = "none" Then
            graphics.CoxSurvivalPlotExcel.CompleteOwnedCoxPlot(append, annotate, retire)
            StringAssert.Contains(owned.Description, "Baseline and adjusted survival")
            Assert.AreEqual(0, owned.Deleted)
            CollectionAssert.AreEqual(New String(){"append", "annotation"}, events.ToArray())
        Else
            Dim ex = Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.CoxSurvivalPlotExcel.CompleteOwnedCoxPlot(append, annotate, retire))
            Assert.AreEqual(If(fault = "append", "append failure", "annotation failure"), ex.Message)
            Assert.AreEqual(1, owned.Deleted)
            If fault = "cleanup" Then
                Assert.IsTrue(ex.Data.Contains("OwnedChartCleanupFailure"))
                Assert.AreEqual("secondary cleanup failure", DirectCast(ex.Data("OwnedChartCleanupFailure"), Exception).Message)
            End If
        End If
        Assert.AreEqual(1, owned.Adjusted)
        Assert.AreEqual(If(fault = "append", 0, 1), owned.AnnotationAttempts)
        Assert.AreEqual(0, unrelated.Adjusted)
        Assert.AreEqual(0, unrelated.Deleted)
        Assert.AreEqual(0, unrelated.AnnotationAttempts)
    End Sub

    <DataTestMethod><DataRow(0)><DataRow(7)>
    Public Sub ShippingSpcPointLabelUsesActualOneBasedPointAndRuleText(index As Integer)
        Dim series As New SpcLabelSeriesProbe()
        graphics.SpcControlChartExcel.SetPointLabel(series, index, "R1,2", 123, 8.0, XlDataLabelPosition.xlLabelPositionAbove)
        Assert.AreEqual(index + 1, series.RequestedPoint)
        Assert.IsTrue(series.Point.HasDataLabel)
        Assert.AreEqual("R1,2", series.Point.DataLabel.Text)
        Assert.AreEqual(123, series.Point.DataLabel.Font.Color)
        Assert.AreEqual(8.0, series.Point.DataLabel.Font.Size)
    End Sub

    <DataTestMethod><DataRow("text")><DataRow("position")><DataRow("font")>
    Public Sub ShippingSpcRequestedLabelAndStyleFaultIsNotFalseSuccess(fault As String)
        Dim series As New SpcLabelSeriesProbe()
        series.Point.DataLabel.Fault = fault
        series.Point.DataLabel.Font.Fault = fault
        Dim failure = Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.SpcControlChartExcel.SetPointLabel(
            series, 0, "R1", 123, 8.0, XlDataLabelPosition.xlLabelPositionAbove))
        StringAssert.Contains(failure.Message, "synthetic " & fault)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ShippingSpcStageGeometryAndAlternativeTextAreConsumedOrFaultPropagates(fault As Boolean)
        Dim panel = OriginalControlChartSignalPresentation.Panel(11)
        Dim fit As New SpcFitResult(ControlChartRenderingFixture.Request(), {panel.Panel})
        Dim projection = SpcUnivariateChartProjectionPolicy.Project(fit)
        Dim owner = GetType(graphics.SpcControlChartExcel)
        Dim axis = owner.GetMethod("MarshalAxis", Flags).Invoke(Nothing, {projection})
        Dim chart As New SpcStageChartProbe()
        chart.Shapes.FailAlternativeText = fault
        Dim draw As System.Action = Sub() owner.GetMethod("AddStageBoundaries", Flags).Invoke(Nothing, {chart, axis, New graphics.SpcControlChartAppearanceOptions()})
        If fault Then
            Dim failure = Assert.ThrowsException(Of TargetInvocationException)(draw)
            Dim inner As Exception = failure
            While inner.InnerException IsNot Nothing
                inner = inner.InnerException
            End While
            Assert.IsInstanceOfType(inner, GetType(InvalidOperationException))
        Else
            draw()
            Assert.AreEqual(1, chart.Shapes.Shapes.Count)
            CollectionAssert.AreEqual(New Single(){210, 20, 210, 220}, chart.Shapes.Shapes(0).Coordinates)
            StringAssert.Contains(chart.Shapes.Shapes(0).AlternativeText, "Stage boundary: Phase I to Monitoring")
        End If
    End Sub

    <DataTestMethod><DataRow("DrawActualBar")><DataRow("DrawTargetMarker")><DataRow("DrawQualitativeBands")>
    Public Sub ShippingBulletShapesConsumeStoredRolesAndGeometry(role As String)
        Dim probe As New SemanticShapeCollection()
        DrawBullet(role, probe)
        Assert.IsTrue(probe.Shapes.Count > 0)
        For Each shape In probe.Shapes
            StringAssert.Contains(shape.AlternativeText, "Latency Ω")
            Assert.IsFalse(String.IsNullOrEmpty(shape.Name))
        Next
        If role = "DrawActualBar" Then
            Assert.AreEqual(1, probe.Shapes.Count)
            StringAssert.Contains(probe.Shapes(0).AlternativeText, "Actual bar")
            StringAssert.Contains(probe.Shapes(0).AlternativeText, "12; target marker = 10")
            Assert.AreEqual(120.0F, probe.Shapes(0).Coordinates(2))
        ElseIf role = "DrawTargetMarker" Then
            StringAssert.Contains(probe.Shapes(0).AlternativeText, "Target marker")
            Assert.AreEqual(110.0F, probe.Shapes(0).Coordinates(0))
        Else
            Assert.AreEqual(3, probe.Shapes.Count)
            StringAssert.Contains(probe.Shapes(1).AlternativeText, "10 to 20")
        End If
        CollectionAssert.AreEqual(New String(){"create", "alternative-text"}, probe.Events.Take(2).ToArray())
    End Sub

    Private Shared Sub DrawSankeyNode(probe As SemanticShapeCollection)
        Dim owner = GetType(SankeyPlotExcel), result = SankeyPlotCore.Compute(New String(){"A & Ω"}, New String(){"B < C"}, New Double(){5})
        Dim node = result.Nodes.First(Function(n) n.StageIndex = 0)
        Dim style = Payload(owner, "ResolvedCategoryStyle", "NodeColor", 123, "RibbonColor", 456)
        Dim layout = Payload(owner, "DrawingLayout", "StageCentreLeft", 20.0, "StageCentreRight", 320.0, "PlotTop", 20.0, "PlotHeight", 200.0)
        owner.GetMethod("DrawNode", Flags).Invoke(Nothing, {probe, node, style, New SankeyPlotAppearance(), layout, 0})
    End Sub

    <TestMethod>
    Public Sub ShippingSankeyNodeCarriesLabelStageValueOnActualShapeCommand()
        Dim probe As New SemanticShapeCollection()
        DrawSankeyNode(probe)
        Assert.AreEqual(1, probe.Shapes.Count)
        StringAssert.Contains(probe.Shapes(0).AlternativeText, "Sankey node A & Ω; stage 1; value 5")
        Assert.AreEqual(123, probe.Shapes(0).Fill.ForeColor.RGB)
        Assert.AreEqual(18.0F, probe.Shapes(0).Coordinates(2))
    End Sub

    <DataTestMethod><DataRow("DrawActualBar")><DataRow("DrawTargetMarker")><DataRow("DrawQualitativeBands")><DataRow("SankeyNode")>
    Public Sub ShippingShapeAlternativeTextFailureDoesNotReturnFalseSuccess(role As String)
        Dim probe As New SemanticShapeCollection With {.FailAlternativeText = True}
        Dim errorResult = Assert.ThrowsException(Of TargetInvocationException)(Sub()
            If role = "SankeyNode" Then
                DrawSankeyNode(probe)
            Else
                DrawBullet(role, probe)
            End If
        End Sub)
        Dim inner As Exception = errorResult
        While inner.InnerException IsNot Nothing
            inner = inner.InnerException
        End While
        Assert.IsInstanceOfType(inner, GetType(InvalidOperationException))
        StringAssert.Contains(inner.Message, "annotation failure")
        Assert.AreEqual(1, probe.Shapes.Count)
        Assert.AreEqual(0, probe.DeleteCount)
    End Sub
End Class

Public Class SemanticShapeCollection
    Public ReadOnly Shapes As New List(Of SemanticShapeProbe)
    Public ReadOnly Events As New List(Of String)
    Public Property FailAlternativeText As Boolean
    Public Property DeleteCount As Integer
    Public Function AddShape(kind As Integer, x As Single, y As Single, width As Single, height As Single) As Object
        Return Create({x, y, width, height})
    End Function
    Public Function AddLine(x1 As Single, y1 As Single, x2 As Single, y2 As Single) As Object
        Return Create({x1, y1, x2, y2})
    End Function
    Private Function Create(coordinates As Single()) As Object
        Events.Add("create")
        Dim shape As New SemanticShapeProbe(Me, coordinates)
        Shapes.Add(shape)
        Return shape
    End Function
End Class
Public Class SemanticShapeProbe
    Private ReadOnly owner As SemanticShapeCollection
    Private description As String
    Public Sub New(owner As SemanticShapeCollection, coordinates As Single())
        Me.owner = owner : Me.Coordinates = coordinates
    End Sub
    Public ReadOnly Coordinates As Single()
    Public Property Name As String
    Public ReadOnly Fill As New SemanticShapeFill
    Public ReadOnly Line As New SemanticShapeFill
    Public Property AlternativeText As String
        Get
            Return description
        End Get
        Set(value As String)
            owner.Events.Add("alternative-text")
            If owner.FailAlternativeText Then Throw New InvalidOperationException("Synthetic annotation failure")
            description = value
        End Set
    End Property
End Class
Public Class SemanticShapeFill
    Public Property Visible As Boolean
    Public Property Transparency As Single
    Public Property Weight As Single
    Public Property DashStyle As Integer
    Public ReadOnly ForeColor As New SemanticShapeColor
    Public Sub Solid()
    End Sub
End Class
Public Class SemanticShapeColor
    Public Property RGB As Integer
End Class
Public Class EndpointSeriesProbe
    Public Property Name As String
    Public Property MarkerStyle As XlMarkerStyle
    Public Property MarkerBackgroundColor As Integer
End Class
Public Class CoxOwnerProbe
    Public Property Adjusted As Integer
    Public Property AnnotationAttempts As Integer
    Public Property Deleted As Integer
    Public Property Description As String
End Class
Public Class SpcLabelSeriesProbe
    Public RequestedPoint As Integer
    Public ReadOnly Point As New SpcLabelPointProbe
    Public Function Points(index As Integer) As Object
        RequestedPoint = index
        Return Point
    End Function
End Class
Public Class SpcLabelPointProbe
    Public Property HasDataLabel As Boolean
    Public ReadOnly DataLabel As New SpcDataLabelProbe
End Class
Public Class SpcDataLabelProbe
    Public Fault As String = ""
    Private caption As String
    Private location As XlDataLabelPosition
    Public ReadOnly Font As New SpcDataLabelFontProbe
    Public Property Text As String
        Get
            Return caption
        End Get
        Set(value As String)
            If Fault = "text" Then Throw New InvalidOperationException("synthetic text failure")
            caption = value
        End Set
    End Property
    Public Property Position As XlDataLabelPosition
        Get
            Return location
        End Get
        Set(value As XlDataLabelPosition)
            If Fault = "position" Then Throw New InvalidOperationException("synthetic position failure")
            location = value
        End Set
    End Property
End Class
Public Class SpcDataLabelFontProbe
    Public Fault As String = ""
    Private ink As Integer
    Public Property Size As Double
    Public Property Color As Integer
        Get
            Return ink
        End Get
        Set(value As Integer)
            If Fault = "font" Then Throw New InvalidOperationException("synthetic font failure")
            ink = value
        End Set
    End Property
End Class
Public Class SpcStageChartProbe
    Public ReadOnly PlotArea As New SpcStagePlotAreaProbe
    Public ReadOnly Shapes As New SemanticShapeCollection
    Public Sub Refresh()
    End Sub
End Class
Public Class SpcStagePlotAreaProbe
    Public ReadOnly Property InsideLeft As Double = 10
    Public ReadOnly Property InsideTop As Double = 20
    Public ReadOnly Property InsideWidth As Double = 300
    Public ReadOnly Property InsideHeight As Double = 200
End Class
