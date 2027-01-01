Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Runtime.Remoting.Messaging
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.ChartPreparation
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel = Microsoft.Office.Interop.Excel

<TestClass>
Public Class JitterWindowsTests
    Private Shared ReadOnly Culture As CultureInfo = CultureInfo.GetCultureInfo("en-US")

    <DataTestMethod>
    <DataRow(True)>
    <DataRow(False)>
    Public Sub NativeScatterBindsEveryObservationAndKeepsKeyedFallback(linkedLabels As Boolean)
        Dim report = JitterChartPreparation.Prepare(Snapshot(), Nothing, SpreadsheetHeaderMode.Auto,
                    JitterPlotLayout.CenteredStacks, 0.3R, False, False, Culture)
        Dim mock As New WorkbookCommands(linkedLabels, report)
        Dim fallback = False
        JitterPlotExcel.Render(mock.Proxy(Of InteropExcel.Worksheet)(AddressOf mock.SheetCall),
            New OutputRectangle(22, 7, 58, 24), New OutputRectangle(10, 7, 14, 12),
            New OutputRectangle(5, 7, 7, 9), New OutputRectangle(17, 7, 19, 7), report,
            "Test scatter", 0, 7, True, 720, 440, Culture, Sub() fallback = True)

        Assert.AreEqual(InteropExcel.XlChartType.xlXYScatter, mock.AddedType)
        Assert.AreEqual(2 + If(linkedLabels, 1, 0), mock.Series.Count)
        Assert.AreEqual(Not linkedLabels, mock.Legend)
        Assert.AreEqual(Not linkedLabels, fallback)
        Assert.AreEqual(0, mock.DeletedShapes)
        Assert.AreEqual("=""1 | Group A""", mock.Series(0).Name)
        Assert.AreEqual("=""2 | =Group B""", mock.Series(1).Name)
        Assert.IsTrue(mock.Series.Take(2).All(Function(series) series.Style = InteropExcel.XlMarkerStyle.xlMarkerStyleCircle AndAlso
            series.Kind = InteropExcel.XlChartType.xlXYScatter AndAlso series.Line = InteropExcel.XlLineStyle.xlLineStyleNone AndAlso
            Not series.Smooth AndAlso series.Size = 7))
        CollectionAssert.AreEqual(New String() {"K11:K13", "K14:K14"}, mock.Series.Take(2).Select(Function(s) s.X.Address).ToArray())
        CollectionAssert.AreEqual(New String() {"L11:L13", "L14:L14"}, mock.Series.Take(2).Select(Function(s) s.Y.Address).ToArray())
        CollectionAssert.AreEqual(New Double() {0.7R, 1.3R, 1.0R}, mock.Values(mock.Series(0).X))
        CollectionAssert.AreEqual(New Double() {10, 10, 20}, mock.Values(mock.Series(0).Y))
        CollectionAssert.AreEqual(New Double() {2}, mock.Values(mock.Series(1).X))
        CollectionAssert.AreEqual(New Double() {-2}, mock.Values(mock.Series(1).Y))
        mock.Cells(Tuple.Create(14, 12)) = -1
        CollectionAssert.AreEqual(New Double() {-1}, mock.Values(mock.Series(1).Y))
        CollectionAssert.AreEqual(New Double() {10, 10, 20}, mock.Values(mock.Series(0).Y))
        mock.Cells(Tuple.Create(14, 12)) = -2
        CollectionAssert.AreEqual(New Double() {-2}, mock.Values(mock.Series(1).Y))

        Dim x = mock.Axes(InteropExcel.XlAxisType.xlCategory)
        Assert.AreEqual(If(linkedLabels, 0.5R, 0.0R), CDbl(x("MinimumScale")))
        Assert.AreEqual(If(linkedLabels, 2.5R, 3.0R), CDbl(x("MaximumScale")))
        If linkedLabels Then
            Assert.AreEqual(InteropExcel.XlMarkerStyle.xlMarkerStyleNone, mock.Series(2).Style)
            Assert.AreEqual("G6:G7", mock.Series(2).X.Address)
            Assert.AreEqual("G18:G19", mock.Series(2).Y.Address)
            CollectionAssert.AreEqual(New String() {"='O''Brien'!$H$6", "='O''Brien'!$H$7"}, mock.Labels.ToArray())
            Assert.IsTrue(mock.LabelPositions.All(Function(pos) pos = InteropExcel.XlDataLabelPosition.xlLabelPositionBelow))
        Else
            Assert.AreEqual(1.0R, CDbl(x("MajorUnit")))
            Assert.AreEqual("[<1]"""";[>2]"""";0", mock.AxisFormat)
        End If
    End Sub

    <TestMethod>
    Public Sub TypedSnapshotRetainsPhysicalRowsAndRefusesStaleAcquisition()
        Dim stale = False
        Dim reference = SpreadsheetRangeReference.FromAddress("B5:C8", "Input", "Control.xlsx")
        Dim raw As Object(,) = {{"One", "Two"}, {0.0R, 10.0R}, {Nothing, 20.0R}, {-4.0R, Nothing}}
        Dim source = WindowsPlotInputPlan.Prepare({reference}, {0}, Function(index) 8, Function(index, admitted) raw,
            ensureCurrent:=Sub()
                               If stale Then Throw New InvalidOperationException("Stale worksheet.")
                           End Sub)
        Dim snapshot = UiJitterPlot.Snapshot(source, 0)
        Dim report = JitterChartPreparation.Prepare(snapshot, Nothing, SpreadsheetHeaderMode.Auto,
                    JitterPlotLayout.Jitter, 0.25R, False, False, Culture)
        Assert.AreEqual(4, report.PointCount)
        CollectionAssert.AreEqual(New Integer() {6, 8, 6, 7}, report.Groups.SelectMany(Function(g) g.Points).
            Select(Function(pt) pt.SourceRow).ToArray())
        Assert.AreEqual(0.0R, report.Groups(0).Points(0).Value)
        Assert.AreEqual(2, report.Excluded)
        stale = True
        Assert.ThrowsException(Of InvalidOperationException)(Sub() source.EnsureCurrent())
    End Sub

    <TestMethod>
    Public Sub OutputPlanningChargesEveryLinkedCellAndAllowsTablesOnly()
        Dim result = JitterChartPreparation.Prepare(Snapshot(), Nothing, SpreadsheetHeaderMode.Auto,
                    JitterPlotLayout.CenteredStacks, 0.3R, False, False, Culture)
        Dim drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
        Dim report = JitterPlotExcel.Prepare(result, "Output test", 0, 5, True, 720, 440, False, Culture, Nothing, drawings)
        Dim target As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.NewWorksheet,
            .WorksheetName = "Result", .StartRow = 5, .StartColumn = 7}
        Dim pointsAndGroups = (result.PointCount + 1) * 6 + (result.Groups.Count + 1) * 3
        Dim exact = WorksheetOutputPrefix.Create(report, target, pointsAndGroups)
        Assert.AreEqual(CLng(pointsAndGroups), exact.Retained)
        Assert.IsNotNull(drawings.Single().ResolveDependencies(exact.Layout))
        Dim oneShort = WorksheetOutputPrefix.Create(report, target, pointsAndGroups - 1)
        Assert.ThrowsException(Of ArgumentException)(Sub() drawings.Single().ResolveDependencies(oneShort.Layout))
        Dim full = WorksheetOutputPrefix.Create(report, target, pointsAndGroups + result.Groups.Count + 1)
        Assert.AreEqual(3, full.Layout.Placements.Count)
        Assert.IsNotNull(drawings.Single().ResolveDependencies(full.Layout))
        Dim tables = JitterPlotExcel.Prepare(result, "Tables", 0, 5, True, 720, 440, True, Culture, Nothing, drawings)
        Assert.AreEqual(2, tables.Artifacts.Count)
        Assert.AreEqual(0, drawings.Count)
    End Sub

    Private Shared Function Snapshot() As SpreadsheetRangeData
        Return New SpreadsheetRangeData With {.StartRow = 1, .StartColumn = 1, .RowCount = 4, .ColumnCount = 2,
            .WorksheetName = "Input", .Rows = New List(Of List(Of SpreadsheetCellValue)) From {
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Group A"), SpreadsheetCellValue.TextCell("=Group B")},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(10), SpreadsheetCellValue.NumberCell(-2)},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(10), SpreadsheetCellValue.BlankCell()},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(20), SpreadsheetCellValue.BlankCell()}
            }}
    End Function

    Private NotInheritable Class RecordedSeries
        Friend Name As String
        Friend X As SpreadsheetRangeAddress
        Friend Y As SpreadsheetRangeAddress
        Friend Kind As InteropExcel.XlChartType
        Friend Style As InteropExcel.XlMarkerStyle
        Friend Line As InteropExcel.XlLineStyle
        Friend Smooth As Boolean
        Friend Size As Integer
    End Class

    Private NotInheritable Class WorkbookCommands
        Friend ReadOnly Cells As New Dictionary(Of Tuple(Of Integer, Integer), Double)
        Friend ReadOnly Series As New List(Of RecordedSeries)
        Friend ReadOnly Labels As New List(Of String)
        Friend ReadOnly LabelPositions As New List(Of InteropExcel.XlDataLabelPosition)
        Friend ReadOnly Axes As New Dictionary(Of InteropExcel.XlAxisType, Dictionary(Of String, Object))
        Friend AddedType As InteropExcel.XlChartType
        Friend AxisFormat As String
        Friend Legend As Boolean
        Friend DeletedShapes As Integer
        Private ReadOnly acceptLabels As Boolean
        Private ReadOnly report As JitterWorksheetReport

        Friend Sub New(acceptLabels As Boolean, report As JitterWorksheetReport)
            Me.acceptLabels = acceptLabels
            Me.report = report
            For Each sample In report.Groups
                Dim row = 10 + sample.FirstPointRow
                For Each item In sample.Points
                    Cells.Add(Tuple.Create(row, 11), item.X)
                    Cells.Add(Tuple.Create(row, 12), item.Y)
                    row += 1
                Next
            Next
        End Sub

        Friend Function Values(range As SpreadsheetRangeAddress) As Double()
            Return Enumerable.Range(range.StartRow, range.RowCount).
                Select(Function(row) Cells(Tuple.Create(row, range.StartColumn))).ToArray()
        End Function

        Friend Function Proxy(Of T As Class)(handler As Func(Of Type, IMethodCallMessage, Tuple(Of Boolean, Object))) As T
            Dim state As New ChartDistributionAccessibilityTests.QqState With {.CallHandler = handler}
            Return DirectCast(New ChartDistributionAccessibilityTests.QqProxy(GetType(T), state).GetTransparentProxy(), T)
        End Function

        Private Shared Function Reply(Optional value As Object = Nothing) As Tuple(Of Boolean, Object)
            Return Tuple.Create(True, value)
        End Function

        Private Function Range(address As String) As InteropExcel.Range
            Return Proxy(Of InteropExcel.Range)(
                Function(kind, callInfo)
                    If callInfo.MethodName = "get_Address" Then Return Reply(address)
                    Return Nothing
                End Function)
        End Function

        Friend Function SheetCall(kind As Type, callInfo As IMethodCallMessage) As Tuple(Of Boolean, Object)
            Select Case callInfo.MethodName
                Case "get_Name" : Return Reply("O'Brien")
                Case "get_Cells"
                    Return Reply(Proxy(Of InteropExcel.Range)(
                        Function(ignored, cellCall)
                            Dim address = SpreadsheetRangeAddress.Parse(
                                SpreadsheetRangeAddress.ColumnLetters(CInt(cellCall.Args(1))) & CInt(cellCall.Args(0)))
                            Return Reply(Range(address.Address))
                        End Function))
                Case "get_Range", "Range"
                    Return Reply(Range(CStr(callInfo.Args(0))))
                Case "get_Shapes" : Return Reply(Proxy(Of InteropExcel.Shapes)(AddressOf ChartCall))
                Case Else : Return Nothing
            End Select
        End Function

        Private Function ChartCall(kind As Type, callInfo As IMethodCallMessage) As Tuple(Of Boolean, Object)
            Select Case callInfo.MethodName
                Case "AddChart"
                    AddedType = CType(callInfo.Args(0), InteropExcel.XlChartType)
                    Return Reply(Proxy(Of InteropExcel.Shape)(AddressOf ChartCall))
                Case "get_Chart"
                    Return Reply(Proxy(Of InteropExcel.Chart)(AddressOf ChartCall))
                Case "Delete"
                    DeletedShapes += 1
                    Return Reply()
                Case "set_HasLegend"
                    Legend = CBool(callInfo.Args(0))
                    Return Reply()
                Case "SeriesCollection"
                    Return Reply(Proxy(Of InteropExcel.SeriesCollection)(AddressOf ChartCall))
                Case "get_Count" : Return Reply(Series.Count)
                Case "NewSeries"
                    Dim item As New RecordedSeries
                    Series.Add(item)
                    Return Reply(Proxy(Of InteropExcel.Series)(Function(native, args) SeriesCall(item, args)))
                Case "Axes"
                    Dim axis = CType(callInfo.Args(0), InteropExcel.XlAxisType)
                    Dim properties As New Dictionary(Of String, Object)
                    Axes.Add(axis, properties)
                    Return Reply(Proxy(Of InteropExcel.Axis)(
                        Function(native, args)
                            Dim member = args.MethodName
                            If member = "get_TickLabels" Then Return Reply(Proxy(Of InteropExcel.TickLabels)(AddressOf ChartCall))
                            If member.StartsWith("set_", StringComparison.Ordinal) Then properties(member.Substring(4)) = args.Args(0)
                            Return Nothing
                        End Function))
                Case "set_NumberFormat"
                    AxisFormat = CStr(callInfo.Args(0))
                    Return Reply()
                Case Else : Return Nothing
            End Select
        End Function

        Private Function SeriesCall(series As RecordedSeries, args As IMethodCallMessage) As Tuple(Of Boolean, Object)
            Select Case args.MethodName
                Case "set_Name" : series.Name = CStr(args.Args(0))
                Case "set_XValues" : series.X = SpreadsheetRangeAddress.Parse(DirectCast(args.Args(0), InteropExcel.Range).Address)
                Case "set_Values" : series.Y = SpreadsheetRangeAddress.Parse(DirectCast(args.Args(0), InteropExcel.Range).Address)
                Case "set_ChartType" : series.Kind = CType(args.Args(0), InteropExcel.XlChartType)
                Case "set_Smooth" : series.Smooth = CBool(args.Args(0))
                Case "set_MarkerStyle" : series.Style = CType(args.Args(0), InteropExcel.XlMarkerStyle)
                Case "set_MarkerSize" : series.Size = CInt(args.Args(0))
                Case "Delete" : Me.Series.Remove(series)
                Case "ApplyDataLabels"
                    If Not acceptLabels Then Throw New COMException("Mock linked labels unavailable.")
                Case "get_Border"
                    Return Reply(Proxy(Of InteropExcel.Border)(
                        Function(native, borderCall)
                            series.Line = CType(borderCall.Args(0), InteropExcel.XlLineStyle)
                            Return Reply()
                        End Function))
                Case "Points"
                    Dim center = CInt(args.Args(0))
                    Return Reply(Proxy(Of InteropExcel.Point)(
                        Function(native, pointCall)
                            If pointCall.MethodName <> "get_DataLabel" Then Return Nothing
                            Return Reply(Proxy(Of InteropExcel.DataLabel)(
                                Function(labelType, labelCall)
                                    Select Case labelCall.MethodName
                                        Case "set_Formula" : Labels.Add(CStr(labelCall.Args(0))) : Return Reply()
                                        Case "set_Position"
                                            LabelPositions.Add(CType(labelCall.Args(0), InteropExcel.XlDataLabelPosition))
                                            Return Reply()
                                        Case "get_Text" : Return Reply(report.Groups(center - 1).Caption)
                                        Case Else : Return Nothing
                                    End Select
                                End Function))
                        End Function))
                Case Else : Return Nothing
            End Select
            Return Reply()
        End Function
    End Class
End Class
