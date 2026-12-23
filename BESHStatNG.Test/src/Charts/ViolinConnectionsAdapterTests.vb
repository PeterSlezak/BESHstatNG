Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Reflection
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text.RegularExpressions
Imports System.ComponentModel
Imports System.Runtime.Remoting.Messaging
Imports System.Runtime.Remoting.Proxies
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common

<TestClass>
Public Class ViolinConnectionsAdapterTests
    Private Const Flags As BindingFlags = BindingFlags.NonPublic Or BindingFlags.Static

    ''' <summary>Managed COM-interface proxy; never activates Excel, a form or COM.</summary>
    Private Class CollectionProxy
        Inherits RealProxy
        Public ReadOnly Indices As New List(Of Integer)
        Public ReadOnly Labels As New ViolinConnectionLabelSeries()
        Private count As Integer
        Public Sub New(t As Type)
            MyBase.New(t)
        End Sub
        Public Overrides Function Invoke(message As IMessage) As IMessage
            Dim callInfo = DirectCast(message, IMethodCallMessage)
            Try
                Dim m = DirectCast(callInfo.MethodBase, MethodInfo)
                Dim value As Object = Nothing
                Select Case m.Name
                    Case "get_Count" : value = count
                    Case "NewSeries"
                        count += 1
                        value = New CollectionProxy(m.ReturnType).GetTransparentProxy()
                    Case "GetEnumerator" : value = New Object() {Labels}.GetEnumerator()
                    Case "get_Item", "_Default", "get__Default", "Item"
                        Dim index = Convert.ToInt32(callInfo.Args(0))
                        Indices.Add(index)
                        If index < 1 Then Throw New ArgumentOutOfRangeException("index", "Excel series indices start at one.")
                        value = New CollectionProxy(m.ReturnType).GetTransparentProxy()
                    Case "Points" : value = New ViolinConnectionLabelPoint()
                    Case Else
                        If m.ReturnType.IsInterface Then
                            value = New CollectionProxy(m.ReturnType).GetTransparentProxy()
                        ElseIf m.ReturnType.IsValueType Then
                            value = Activator.CreateInstance(m.ReturnType)
                        End If
                End Select
                Return New ReturnMessage(value, Nothing, 0, callInfo.LogicalCallContext, callInfo)
            Catch ex As Exception
                Return New ReturnMessage(ex, callInfo)
            End Try
        End Function
    End Class

    Private Class ViolinConnectionChartState
        Public Deleted As Boolean
        Public FailureAttempted As Boolean
        Public Labels As CollectionProxy
    End Class

    ''' <summary>Executes the actual AddChart failure boundary using only managed
    ''' interface proxies. No COM activation, worksheet or native window exists.</summary>
    Private Class ViolinConnectionChartProxy
        Inherits RealProxy
        Private ReadOnly state As ViolinConnectionChartState
        Public Sub New(t As Type, state As ViolinConnectionChartState)
            MyBase.New(t)
            Me.state = state
        End Sub
        Public Overrides Function Invoke(message As IMessage) As IMessage
            Dim callInfo = DirectCast(message, IMethodCallMessage)
            Try
                Dim method = DirectCast(callInfo.MethodBase, MethodInfo)
                Dim value As Object = Nothing
                Select Case method.Name
                    Case "get_ChartArea"
                        state.FailureAttempted = True
                        Throw New InvalidOperationException("Injected managed chart setup failure")
                    Case "Delete" : state.Deleted = True
                    Case "SeriesCollection" : value = state.Labels.GetTransparentProxy()
                    Case "Axes"
                        value = New ViolinConnectionChartProxy(GetType(ViolinPlotExcel).Assembly.GetType("Microsoft.Office.Interop.Excel.Axis", True), state).GetTransparentProxy()
                    Case "get_InsideWidth" : value = 300.0
                    Case "get_InsideHeight" : value = 200.0
                    Case Else
                        If method.ReturnType.IsInterface Then
                            value = New ViolinConnectionChartProxy(method.ReturnType, state).GetTransparentProxy()
                        ElseIf method.ReturnType.IsValueType AndAlso method.ReturnType IsNot GetType(Void) Then
                            value = Activator.CreateInstance(method.ReturnType)
                        End If
                End Select
                Return New ReturnMessage(value, Nothing, 0, callInfo.LogicalCallContext, callInfo)
            Catch ex As Exception
                Return New ReturnMessage(ex, callInfo)
            End Try
        End Function
    End Class

    <TestMethod>
    Public Sub ActualChartFailureDeletesTheChartAndRethrows()
        Dim state As New ViolinConnectionChartState With {.Labels = New CollectionProxy(GetType(ViolinPlotExcel).GetMethod("AddCategoryLabelSeries", Flags).GetParameters()(0).ParameterType)}
        Dim method = GetType(ViolinPlotExcel).GetMethod("AddChart")
        Dim worksheet = New ViolinConnectionChartProxy(method.GetParameters()(0).ParameterType, state).GetTransparentProxy()
        Dim result = ViolinPlotCore.Compute({1, 3, 10, 12}, {"a", "a", "b", "b"})
        Dim ex = Assert.ThrowsException(Of TargetInvocationException)(Sub() method.Invoke(Nothing,
            {worksheet, result, New ViolinPlotAppearance With {.ConnectMeans = True}, 20.0, 20.0, 720.0, 440.0}))
        Assert.IsTrue(state.FailureAttempted, ex.ToString())
        Assert.IsTrue(state.Deleted)
        Assert.IsInstanceOfType(ex.InnerException, GetType(InvalidOperationException))
        Assert.AreEqual("Injected managed chart setup failure", ex.InnerException.Message)
    End Sub

    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)><DataRow(4)><DataRow(5)><DataRow(6)><DataRow(7)>
    Public Sub ActualAppearanceAndShapeRendererHonorAllSelections(mask As Integer)
        Dim result = ViolinPlotCore.Compute({1, 3, 10, 12, 14, -4, 0}, {"Z", "Z", "A", "A", "A", "M", "M"})
        For markerMask As Integer = 0 To 15
            Dim appearance As New ViolinPlotAppearance With {.ConnectMeans = (mask And 1) <> 0,
                .ConnectMinima = (mask And 2) <> 0, .ConnectMaxima = (mask And 4) <> 0,
                .ShowMean = (markerMask And 1) <> 0, .ShowMedian = (markerMask And 2) <> 0, .ShowInnerBox = (markerMask And 4) <> 0,
                .ShowIndividualObservations = (markerMask And 8) <> 0, .YAxisMinimum = -5, .YAxisMaximum = 15}
            Dim domain As New ViolinPlotDomainData(result, -5, 15)
            Dim spec = ViolinPlotExcel.CreateConnectionSpec(result, domain, appearance)
            Dim roles = {"mean", "minimum", "maximum"}
            CollectionAssert.AreEqual(roles.Where(Function(role, i) (mask And (1 << i)) <> 0).ToArray(), spec.Series.Select(Function(s) s.Role).ToArray())
            Dim context = GetType(ViolinPlotExcel).GetMethod("ResolveAxisContext", Flags).Invoke(Nothing, {result, appearance})
            Dim shapes As New ViolinConnectionRecordingShapes()
            GetType(ViolinPlotExcel).GetMethod("DrawConnectionPaths", Flags).Invoke(Nothing,
                {shapes, spec, context, 10.0, 20.0, 300.0, 200.0, appearance})
            Assert.AreEqual(spec.Series.Length * 2, shapes.Lines.Count)
            Dim expected = New Double()() {New Double() {2, 12, -2}, New Double() {1, 10, -4}, New Double() {3, 14, 0}}
            For seriesIndex As Integer = 0 To spec.Series.Length - 1
                Dim index = Array.IndexOf(roles, spec.Series(seriesIndex).Role)
                For edge As Integer = 0 To 1
                    Dim line = shapes.Lines(seriesIndex * 2 + edge)
                    CollectionAssert.AreEqual(New Single() {CSng(60 + edge * 100), CSng(20 + (15 - expected(index)(edge)) * 10),
                        CSng(160 + edge * 100), CSng(20 + (15 - expected(index)(edge + 1)) * 10)}, line.Coordinates)
                    Assert.AreEqual(spec.Series(seriesIndex).Name, line.AlternativeText)
                    Assert.AreEqual(appearance.SeriesColors(index), line.Line.ForeColor.RGB)
                    Assert.AreEqual(New Integer() {1, 4, 3}(index), line.Line.DashStyle)
                Next
            Next
        Next
        Dim defaults As New ViolinPlotAppearance()
        Assert.IsFalse(defaults.ConnectMeans OrElse defaults.ConnectMinima OrElse defaults.ConnectMaxima)
    End Sub

    <TestMethod>
    Public Sub CustomBoundsClipAtTrueIntersectionsAndShapeFailuresPropagate()
        Dim result = ViolinPlotCore.Compute({-4, 8}, {"a", "b"})
        Dim appearance As New ViolinPlotAppearance With {.ConnectMeans = True, .YAxisMinimum = 0, .YAxisMaximum = 2}
        Dim context = GetType(ViolinPlotExcel).GetMethod("ResolveAxisContext", Flags).Invoke(Nothing, {result, appearance})
        Dim spec = ViolinPlotExcel.CreateConnectionSpec(result, New ViolinPlotDomainData(result, 0, 2), appearance)
        Dim shapes As New ViolinConnectionRecordingShapes()
        Dim method = GetType(ViolinPlotExcel).GetMethod("DrawConnectionPaths", Flags)
        method.Invoke(Nothing, {shapes, spec, context, 0.0, 0.0, 200.0, 100.0, appearance})
        Assert.AreEqual(1, shapes.Lines.Count)
        Assert.AreEqual(CSng(50 + 100.0 / 3), shapes.Lines(0).Coordinates(0), 0.0001F)
        Assert.AreEqual(100.0F, shapes.Lines(0).Coordinates(1))
        Assert.AreEqual(100.0F, shapes.Lines(0).Coordinates(2))
        Assert.AreEqual(0.0F, shapes.Lines(0).Coordinates(3))
        Dim failing As New ViolinConnectionRecordingShapes With {.Fail = True}
        Dim ex = Assert.ThrowsException(Of TargetInvocationException)(Sub() method.Invoke(Nothing, {failing, spec, context, 0.0, 0.0, 200.0, 100.0, appearance}))
        Assert.IsInstanceOfType(ex.InnerException, GetType(InvalidOperationException))
        'AddChart's existing outer Catch deletes the chart and rethrows. The new
        'drawing call stays inside DrawViolins, within that cleanup boundary.
    End Sub

    <TestMethod>
    Public Sub EffectivelyVerticalClippedMeanEdgeReachesBothVisibleBounds()
        Dim result = ViolinPlotCore.Compute({-1.0E16, 1.0E16}, {"a", "b"})
        Dim appearance As New ViolinPlotAppearance With {.ConnectMeans = True, .YAxisMinimum = -1, .YAxisMaximum = 1}
        Dim context = GetType(ViolinPlotExcel).GetMethod("ResolveAxisContext", Flags).Invoke(Nothing, {result, appearance})
        Dim spec = ViolinPlotExcel.CreateConnectionSpec(result, New ViolinPlotDomainData(result, -1, 1), appearance)
        Dim shapes As New ViolinConnectionRecordingShapes()
        GetType(ViolinPlotExcel).GetMethod("DrawConnectionPaths", Flags).Invoke(Nothing,
            {shapes, spec, context, 0.0, 0.0, 200.0, 100.0, appearance})
        Assert.AreEqual(1, shapes.Lines.Count)
        CollectionAssert.AreEqual(New Single() {100, 100, 100, 0}, shapes.Lines(0).Coordinates)
    End Sub

    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub ActualLongAndWidePostImportPreparationUsesTheSameRunSpec(culture As String)
        Dim old = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim imported As New DataObj()
            imported.DataImportRawMatrix(New Object(,) {{"Z", 1}, {"Z", 3}, {"A", 10}, {"A", 12}, {"A", 14}, {"M", -4}, {"M", 0}, {"empty", Nothing}, {Nothing, 999}}, {"Group", "Value"}, CharCols:=0)
            Dim prepare = GetType(UibyID).GetMethod("PrepareGroupedContinuousById", Flags)
            Dim data = prepare.Invoke(Nothing, {imported})
            Dim preparedValues = DirectCast(data.GetType().GetField("Values").GetValue(data), Double())
            Dim preparedGroups = DirectCast(data.GetType().GetField("Groups").GetValue(data), Object())
            Dim longResult = Global.BESHStatNG.Core.ViolinPlotCore.Compute(preparedValues, preparedGroups)
            Dim values As New List(Of Double)(), groups As New List(Of Object)()
            Dim append = GetType(UibyID).GetMethod("AppendGroupedColumnObservations", Flags)
            Dim columns As Object()(,) = {New Object(,) {{"Z"}, {1}, {3}, {Nothing}}, New Object(,) {{"A"}, {10}, {12}, {14}}, New Object(,) {{"M"}, {-4}, {0}, {Nothing}}}
            For i As Integer = 0 To 2
                Dim column As New DataObj()
                column.DataImportRawMatrix(columns(i), {"Value"}, firstSourceRow:=10)
                append.Invoke(Nothing, {column, True, 10, New String() {"Z", "A", "M"}(i), values, groups})
            Next
            Dim wideResult = Global.BESHStatNG.Core.ViolinPlotCore.Compute(values.ToArray(), groups.ToArray())
            For i As Integer = 0 To 2
                Assert.AreEqual(longResult.Series(i).Name, wideResult.Series(i).Name)
                CollectionAssert.AreEqual(longResult.Series(i).Observations, wideResult.Series(i).Observations)
            Next
            Dim names As New Dictionary(Of String, Integer)(StringComparer.CurrentCultureIgnoreCase)
            Dim unique = GetType(UibyID).GetMethod("MakeUniqueGroupedColumnName", Flags)
            Assert.AreEqual("Z", unique.Invoke(Nothing, {"Z", names}))
            Assert.AreEqual("z (2)", unique.Invoke(Nothing, {"z", names}))
            Dim textHeader As New DataObj()
            textHeader.DataImportRawMatrix(New Object(,) {{"0"}, {5}, {Nothing}}, {"Value"}, firstSourceRow:=10)
            Dim headerValues As New List(Of Double)(), headerGroups As New List(Of Object)()
            append.Invoke(Nothing, {textHeader, True, 10, "0", headerValues, headerGroups})
            CollectionAssert.AreEqual(New Double() {5}, headerValues.ToArray())
            headerValues.Clear() : headerGroups.Clear()
            append.Invoke(Nothing, {textHeader, False, 0, "A", headerValues, headerGroups})
            CollectionAssert.AreEqual(New Double() {0, 5}, headerValues.ToArray())
            Dim appearance As New ViolinPlotAppearance With {.ConnectMeans = True, .ConnectMinima = True, .ConnectMaxima = True}
            For Each result In {longResult, wideResult}
                Dim spec = ViolinPlotExcel.CreateConnectionSpec(result, New ViolinPlotDomainData(result), appearance)
                CollectionAssert.AreEqual(New Double() {2, 12, -2}, spec.Series(0).Points.Select(Function(p) p.Y.Value).ToArray())
            Next
        Finally
            CultureInfo.CurrentCulture = old
        End Try
    End Sub

    <TestMethod>
    Public Sub CompiledViolinControlsKeepDefaultOffOptionsAndChartOwnership()
        Dim root As New DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory)
        While Not File.Exists(Path.Combine(root.FullName, "AGENTS.md"))
            root = root.Parent
            Assert.IsNotNull(root)
        End While
        Dim source = File.ReadAllText(Path.Combine(root.FullName, "BESHstatNG", "src", "UI", "UibyID.vb"))
        Dim designer = File.ReadAllText(Path.Combine(root.FullName, "BESHstatNG", "src", "UI", "UibyID.Designer.vb"))
        Dim allUiSource = String.Join(vbLf, Directory.GetFiles(Path.Combine(root.FullName, "BESHstatNG", "src", "UI"), "UibyID*.vb").Select(Function(path) File.ReadAllText(path)))
        Dim defaultAttribute = DirectCast(TypeDescriptor.GetProperties(GetType(System.Windows.Forms.CheckBox))("Checked").Attributes(GetType(DefaultValueAttribute)), DefaultValueAttribute)
        Assert.IsNotNull(defaultAttribute)
        Assert.AreEqual(False, defaultAttribute.Value, "Independent framework checkbox default")
        Dim labels As New Dictionary(Of String, String) From {{"Means", "Connect means"}, {"Minima", "Connect min"}, {"Maxima", "Connect max"}}
        For Each role In {"Means", "Minima", "Maxima"}
            Dim control = "cbViolinConnect" & role
            Assert.IsNotNull(GetType(UibyID).GetProperty(control, BindingFlags.Instance Or BindingFlags.NonPublic Or BindingFlags.Public))
            StringAssert.Contains(source, ".Connect" & role & " = Me." & control & ".Checked")
            Assert.AreEqual(GetType(System.Windows.Forms.CheckBox), GetType(UibyID).GetProperty(control, BindingFlags.Instance Or BindingFlags.NonPublic Or BindingFlags.Public).PropertyType)
            Assert.AreEqual(1, Regex.Matches(designer, "^\s*Me\." & control & " = New System\.Windows\.Forms\.CheckBox\(\)\s*$", RegexOptions.Multiline Or RegexOptions.IgnoreCase).Count)
            Dim assignments = Regex.Matches(allUiSource, "\b(?:Me\.)?" & control & "\.(Checked|CheckState)\s*=\s*([^\r\n:]+)", RegexOptions.IgnoreCase).Cast(Of Match)().ToList()
            For Each block As Match In Regex.Matches(allUiSource, "^\s*With\s+(?:Me\.)?" & control & "\b(.*?)^\s*End\s+With\b", RegexOptions.Multiline Or RegexOptions.Singleline Or RegexOptions.IgnoreCase)
                assignments.AddRange(Regex.Matches(block.Groups(1).Value, "(?<!\w)\.(Checked|CheckState)\s*=\s*([^\r\n:]+)", RegexOptions.IgnoreCase).Cast(Of Match)())
                Assert.IsFalse(Regex.IsMatch(block.Groups(1).Value, "\.DataBindings\b", RegexOptions.IgnoreCase))
            Next
            For Each assignment As Match In assignments
                Dim value = assignment.Groups(2).Value.Split("'"c)(0).Trim()
                If String.Equals(assignment.Groups(1).Value, "Checked", StringComparison.OrdinalIgnoreCase) Then
                    Assert.IsTrue(String.Equals("False", value, StringComparison.OrdinalIgnoreCase))
                Else
                    Assert.IsTrue(Regex.IsMatch(value, "^(?:(?:System\.Windows\.Forms\.)?CheckState\.)Unchecked$", RegexOptions.IgnoreCase))
                End If
            Next
            Assert.IsFalse(Regex.IsMatch(allUiSource, "\b" & control & "\.DataBindings\b", RegexOptions.IgnoreCase))
            Assert.IsFalse(Regex.IsMatch(allUiSource, "ApplyResources\s*\(\s*(?:Me\.)?" & control & "\b", RegexOptions.IgnoreCase))
            Dim textValues = Regex.Matches(designer, "\b(?:Me\.)?" & control & "\.Text\s*=\s*""([^""]*)""", RegexOptions.IgnoreCase)
            Assert.AreEqual(1, textValues.Count)
            Assert.AreEqual(labels(role), textValues(0).Groups(1).Value)
            StringAssert.Contains(designer, "Me.grpScalingDisplay.Controls.Add(Me." & control & ")")
        Next
        StringAssert.Contains(source, "Me.RunViolinPlot(groupedData)")
        Dim runStart = source.IndexOf("Private Sub RunViolinPlot(", StringComparison.Ordinal)
        Assert.IsTrue(runStart >= 0)
        Dim runEnd = source.IndexOf("End Sub", runStart, StringComparison.Ordinal)
        Dim command = source.Substring(runStart, runEnd - runStart)
        StringAssert.Contains(command, "NativeWorksheetDrawing.AtAnchor(""Violin plot"", width, height,")
        StringAssert.Contains(command, "Sub(sheet, anchor, notice) ViolinPlotExcel.AddChart(sheet, result, appearance, CDbl(anchor.Left), CDbl(anchor.Top), width, height)")
        StringAssert.Contains(command, "PublishWorksheetTables(Array.Empty(Of ResultTable)(), {drawing})")
        Assert.IsFalse(command.Contains("GetResultWriter"))
        StringAssert.Contains(source, "Return Me.getGroupedContinuousDataByColumn(strErr)")
        StringAssert.Contains(source, "Return Me.getGroupedContinuousDataById(strErr)")
        Dim renderer = File.ReadAllText(Path.Combine(root.FullName, "BESHstatNG", "src", "Graphics", "ViolinPlot.vb"))
        Assert.AreEqual(1, renderer.Split(New String() {"seriesCollection.NewSeries()"}, StringSplitOptions.None).Length - 1,
                        "Only the existing category-label series is created; connections are shapes.")
        StringAssert.Contains(renderer, "chartShape.Delete()")
        Assert.IsTrue(renderer.IndexOf("DrawConnectionPaths(chartShapes,", StringComparison.Ordinal) < renderer.IndexOf("For groupIndex As Integer", StringComparison.Ordinal))
        Assert.IsTrue(renderer.IndexOf("DrawConnectionPaths(chartShapes,", StringComparison.Ordinal) > renderer.IndexOf("Private Shared Sub DrawViolins", StringComparison.Ordinal))
    End Sub

    <TestMethod>
    Public Sub ExistingLabelSeriesUsesLinqEnumerationWithoutComIndexZero()
        Dim result = ViolinPlotCore.Compute({1, 3, 10, 12, 14, -4, 0}, {"Z", "Z", "A", "A", "A", "M", "M"})
        Dim appearance As New ViolinPlotAppearance()
        Dim context = GetType(ViolinPlotExcel).GetMethod("ResolveAxisContext", Flags).Invoke(Nothing, {result, appearance})
        Dim method = GetType(ViolinPlotExcel).GetMethod("AddCategoryLabelSeries", Flags)
        Dim proxy As New CollectionProxy(method.GetParameters()(0).ParameterType)
        method.Invoke(Nothing, {proxy.GetTransparentProxy(), result.Series, context, appearance})
        Assert.AreEqual(0, proxy.Indices.Count, "The existing code uses LINQ enumeration, not COM index zero.")
        Assert.AreEqual("Category labels", proxy.Labels.Name)
        CollectionAssert.AreEqual(New Double() {1, 2, 3}, DirectCast(proxy.Labels.XValues, Double()))
    End Sub
End Class

Public Class ViolinConnectionLabelSeries
    Public Property Name As String
    Public Property ChartType As Integer
    Public Property XValues As Object
    Public Property Values As Object
    Public Property MarkerStyle As Integer
    Public Property Format As New ViolinConnectionFormat()
    Public Sub ApplyDataLabels(kind As Integer)
    End Sub
    Public Function Points(index As Integer) As ViolinConnectionLabelPoint
        Return New ViolinConnectionLabelPoint()
    End Function
End Class
Public Class ViolinConnectionFormat
    Public Property Line As New ViolinConnectionLineFormat()
End Class
Public Class ViolinConnectionLineFormat
    Public Property Visible As Boolean
    Public Property ForeColor As New ViolinConnectionColor()
    Public Property Weight As Single
    Public Property DashStyle As Integer
End Class
Public Class ViolinConnectionColor
    Public Property RGB As Integer
End Class
Public Class ViolinConnectionRecordedLine
    Public Property Coordinates As Single()
    Public Property Name As String
    Public Property AlternativeText As String
    Public Property Line As New ViolinConnectionLineFormat()
End Class
Public Class ViolinConnectionRecordingShapes
    Public ReadOnly Lines As New List(Of ViolinConnectionRecordedLine)()
    Public Property Fail As Boolean
    Public Function AddLine(x1 As Single, y1 As Single, x2 As Single, y2 As Single) As ViolinConnectionRecordedLine
        If Fail Then Throw New InvalidOperationException("Injected managed drawing failure")
        Dim item As New ViolinConnectionRecordedLine With {.Coordinates = {x1, y1, x2, y2}}
        Lines.Add(item)
        Return item
    End Function
End Class

Public Class ViolinConnectionLabelPoint
    Public Property DataLabel As New ViolinConnectionLabel()
End Class
Public Class ViolinConnectionLabel
    Public Property Text As String
    Public Property Position As Integer
    Public Property Font As New ViolinConnectionLabelFont()
End Class
Public Class ViolinConnectionLabelFont
    Public Property Size As Double
End Class
