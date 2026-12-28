Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.ExceptionServices
Imports System.Runtime.Remoting.Messaging
Imports System.Threading
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel = Microsoft.Office.Interop.Excel

<TestClass><DoNotParallelize>
Public Class CorrespondenceDestinationTests
    Private NotInheritable Class RecordedRange
        Friend ReadOnly Row As Integer
        Friend ReadOnly Column As Integer
        Friend ReadOnly Rows As Integer
        Friend ReadOnly Columns As Integer

        Friend Sub New(row As Integer, column As Integer, Optional rows As Integer = 1, Optional columns As Integer = 1)
            Me.Row = row
            Me.Column = column
            Me.Rows = rows
            Me.Columns = columns
        End Sub
    End Class

    'These are managed interface proxies. No Excel application, COM server,
    'workbook file or native UI is created. The actual destination helper and
    'actual CA chart commands execute against this recorded effect boundary.
    Private NotInheritable Class DestinationWorld
        Friend ReadOnly Events As New List(Of String)
        Friend ReadOnly SourceCharts As New List(Of LegacyInteropChartCommandTests.NativeCommands)
        Friend ReadOnly OutputCharts As New List(Of LegacyInteropChartCommandTests.NativeCommands)
        Friend ReadOnly NewBookCharts As New List(Of LegacyInteropChartCommandTests.NativeCommands)
        Friend ReadOnly Application As InteropExcel.Application
        Friend ReadOnly SourceBook As InteropExcel.Workbook
        Friend ReadOnly OutputBook As InteropExcel.Workbook
        Friend ReadOnly NewBook As InteropExcel.Workbook
        Friend ReadOnly SourceSheet As InteropExcel.Worksheet
        Friend ReadOnly OutputSheet As InteropExcel.Worksheet
        Friend ReadOnly AddedSheet As InteropExcel.Worksheet
        Friend ReadOnly NewBookSheet As InteropExcel.Worksheet
        Friend ReadOnly NormalityEvents As New List(Of String)
        Friend ReadOnly NormalityValues As New List(Of Object(,))
        Friend ReadOnly PreflightCells As New List(Of Tuple(Of String, Integer, Integer))
        Friend ReadOnly NativeFormats As New List(Of Tuple(Of String, Integer, Integer, String))
        Friend ReadOnly HighlightedSpearmanCells As New List(Of Tuple(Of String, Integer, Integer))
        Friend ReadOnly HighlightedWilcoxonCells As New List(Of Tuple(Of String, Integer, Integer))
        Private ReadOnly recordedTableCells As New Dictionary(Of Tuple(Of String, Integer, Integer), Object)
        Friend ReadOnly PairedReportAnchors As New List(Of Double)
        Friend ReadOnly PairedChartTops As New List(Of Double)
        Friend ReadOnly ProbeNormality As Boolean
        Friend ChartKind As String = "box"
        Friend Fault As String
        Friend SourceOpen As Boolean = True
        Friend WorkbookAdds As Integer
        Friend WorksheetAdds As Integer
        Friend OutputRangeReads As Integer
        Friend ActiveOwnerReads As Integer

        Friend Sub New(Optional probeNormality As Boolean = False)
            Me.ProbeNormality = probeNormality
            Application = Native(Of InteropExcel.Application)("application")
            SourceBook = Native(Of InteropExcel.Workbook)("source-book")
            OutputBook = Native(Of InteropExcel.Workbook)("output-book")
            NewBook = Native(Of InteropExcel.Workbook)("new-book")
            SourceSheet = Native(Of InteropExcel.Worksheet)("source-sheet")
            OutputSheet = Native(Of InteropExcel.Worksheet)("output-sheet")
            AddedSheet = Native(Of InteropExcel.Worksheet)("added-sheet")
            NewBookSheet = Native(Of InteropExcel.Worksheet)("new-book-sheet")
        End Sub

        Friend Function PairedOperations(sourceContext As Object, address As String,
                                         outputContext As Object) As OptionalChartCaptureOperations
            Dim source = DirectCast(sourceContext, InteropExcel.Worksheet)
            Assert.AreSame(SourceSheet, source)
            Dim anchor As InteropExcel.Range = Nothing
            Dim sourceSnapshot As Func(Of DocumentLifecycleSnapshot) =
                Function() New DocumentLifecycleSnapshot(SourceBook.Name, source.Name, source.Name)
            Return New OptionalChartCaptureOperations With {
                .CreateLifecycle = Function(outputOnly) New WindowsDocumentLifecycle(),
                .CaptureSources = Sub(lifecycle, leases, unused)
                                      leases.Add(lifecycle.Watch(sourceSnapshot))
                                  End Sub,
                .SourceWorkbook = Function() source.Parent,
                .ReadOutputAddress = Function() address,
                .ResolveOutput = Function(selected)
                                     Assert.AreSame(OutputBook, outputContext)
                                     Dim sheet = WorksheetFromRefAdress(selected, DirectCast(outputContext, InteropExcel.Workbook))
                                     anchor = sheet.Range(selected)
                                     Return Tuple.Create(CObj(sheet.Parent), CObj(sheet))
                                 End Function,
                .ObserveDestination = Function(book, sheet)
                                          Dim workbookName = DirectCast(book, InteropExcel.Workbook).Name
                                          Dim sheetName = If(sheet Is Nothing, Nothing, DirectCast(sheet, InteropExcel.Worksheet).Name)
                                          Return New DocumentLifecycleSnapshot(workbookName, sheetName, sheetName)
                                      End Function,
                .AttachInputEvents = Sub(guard) guard.AttachDetach(Sub() Return),
                .NewWorkbookWriter = Function()
                                         Dim book = Application.Workbooks.Add()
                                         Return New ExcelDnaResultWriter(1, 1) With {.wb = book, .ws = DirectCast(book.Worksheets.Item(1), InteropExcel.Worksheet)}
                                     End Function,
                .NewWorksheetWriter = Function(book)
                                          Dim selected = DirectCast(book, InteropExcel.Workbook)
                                          Return New ExcelDnaResultWriter(1, 1) With {.wb = selected, .ws = DirectCast(selected.Worksheets.Add(), InteropExcel.Worksheet)}
                                      End Function,
                .RangeWriter = Function(book, sheet, selected)
                                   Return New ExcelDnaResultWriter(anchor.Row, anchor.Column) With {
                                       .wb = DirectCast(book, InteropExcel.Workbook), .ws = DirectCast(sheet, InteropExcel.Worksheet)}
                               End Function,
                .WriterTarget = Function(writer) Tuple.Create(CObj(writer.wb), CObj(writer.ws))
            }
        End Function

        Private Function Native(Of T As Class)(identity As String) As T
            Return DirectCast(Proxy(GetType(T), identity), T)
        End Function

        Private Function Proxy(kind As Type, identity As String, Optional rectangle As RecordedRange = Nothing) As Object
            Dim state As New ChartDistributionAccessibilityTests.QqState
            state.CallHandler = Function(t, message) Dispatch(t, identity, message, rectangle)
            Return New ChartDistributionAccessibilityTests.QqProxy(kind, state).GetTransparentProxy()
        End Function

        Private Shared Function Done(value As Object) As Tuple(Of Boolean, Object)
            Return Tuple.Create(True, value)
        End Function

        Private Function Book(identity As String) As InteropExcel.Workbook
            If identity.StartsWith("output", StringComparison.Ordinal) Then Return OutputBook
            If identity.StartsWith("new-book", StringComparison.Ordinal) Then Return NewBook
            Return SourceBook
        End Function

        Private Function Sheet(identity As String) As InteropExcel.Worksheet
            If identity.StartsWith("output", StringComparison.Ordinal) Then Return OutputSheet
            If identity.StartsWith("new-book", StringComparison.Ordinal) Then Return NewBookSheet
            If identity.StartsWith("added", StringComparison.Ordinal) Then Return AddedSheet
            Return SourceSheet
        End Function

        Private Function Charts(identity As String) As List(Of LegacyInteropChartCommandTests.NativeCommands)
            If identity.StartsWith("output", StringComparison.Ordinal) Then Return OutputCharts
            If identity.StartsWith("new-book", StringComparison.Ordinal) Then Return NewBookCharts
            Return SourceCharts
        End Function

        Private Function Dispatch(kind As Type, identity As String, message As IMethodCallMessage,
                                  rectangle As RecordedRange) As Tuple(Of Boolean, Object)
            Dim method = DirectCast(message.MethodBase, MethodInfo), name = method.Name
            Events.Add(identity & ":" & kind.Name & "." & name)
            If name = "get_ActiveWorkbook" OrElse name = "get_ActiveSheet" OrElse name = "get_ActiveChart" Then
                ActiveOwnerReads += 1
                Throw New InvalidOperationException("CA destinations must not rediscover an active owner.")
            End If
            If kind Is GetType(InteropExcel.Application) AndAlso name = "get_Workbooks" Then Return Done(Proxy(GetType(InteropExcel.Workbooks), "workbooks"))
            If kind Is GetType(InteropExcel.Workbooks) Then
                If name = "Add" Then
                    WorkbookAdds += 1
                    If ProbeNormality Then NormalityEvents.Add("create|New.xlsx")
                    Return Done(NewBook)
                End If
                If name = "get_Item" OrElse name = "Item" Then
                    Dim selected = Convert.ToString(message.Args(0), CultureInfo.InvariantCulture)
                    If selected = "Source.xlsx" Then Return Done(If(SourceOpen, SourceBook, Nothing))
                    If selected = "Output.xlsx" Then Return Done(OutputBook)
                    If selected = "New.xlsx" Then Return Done(NewBook)
                    Throw New InvalidOperationException("Unexpected workbook identity: " & selected)
                End If
            End If
            If kind Is GetType(InteropExcel.Workbook) Then
                If name = "get_Name" Then Return Done(If(identity = "source-book", "Source.xlsx", If(identity = "output-book", "Output.xlsx", "New.xlsx")))
                If name = "get_Application" Then Return Done(Application)
                If name = "get_Worksheets" Then Return Done(Proxy(method.ReturnType, identity & "-worksheets"))
                If name = "get_Charts" Then Return Done(Proxy(method.ReturnType, identity & "-charts"))
                If ChartKind = "wilcoxon" AndAlso (name = "get_ReadOnly" OrElse name = "get_ProtectStructure") Then Return Done(False)
            End If
            If kind.FullName = "Microsoft.Office.Interop.Excel.Sheets" Then
                If name = "Add" Then
                    If identity.EndsWith("-charts", StringComparison.Ordinal) Then
                        Dim commands As New LegacyInteropChartCommandTests.NativeCommands
                        Charts(identity).Add(commands)
                        Return Done(commands.Native(Of InteropExcel.Chart)())
                    End If
                    Assert.AreEqual("source-book-worksheets", identity, "New Worksheet must use the captured source book.")
                    WorksheetAdds += 1
                    If ProbeNormality Then NormalityEvents.Add("create|Source.xlsx/added-sheet")
                    Return Done(AddedSheet)
                End If
                If name = "get_Item" OrElse name = "Item" OrElse name = "get__Default" Then
                    If identity = "source-book-worksheets" AndAlso Object.Equals(message.Args(0), "Results") Then Return Done(AddedSheet)
                    Return Done(Sheet(identity))
                End If
            End If
            If kind Is GetType(InteropExcel.Worksheet) Then
                If name = "get_Name" Then Return Done(If(identity = "output-sheet", "Output", If(identity = "source-sheet", "Source", "Results")))
                If name = "get_Parent" Then Return Done(Book(identity))
                If name = "get_Columns" Then Return Done(Proxy(GetType(InteropExcel.Range), identity & "-columns"))
                If name = "get_Rows" Then Return Done(Proxy(GetType(InteropExcel.Range), identity & "-rows"))
                If ChartKind = "wilcoxon" AndAlso name = "get_ProtectContents" Then Return Done(Fault = "protected")
                If ProbeNormality AndAlso name = "get_Cells" Then
                    Return Done(Proxy(GetType(InteropExcel.Range), identity & "|cells", New RecordedRange(1, 1)))
                End If
                If name = "get_Range" OrElse name = "Range" Then
                    If ProbeNormality AndAlso TypeOf message.Args(0) Is InteropExcel.Range Then
                        Dim first = DirectCast(message.Args(0), InteropExcel.Range)
                        Dim last = DirectCast(message.Args(1), InteropExcel.Range)
                        Return Done(Proxy(GetType(InteropExcel.Range), identity & "|block",
                                          New RecordedRange(first.Row, first.Column, last.Row - first.Row + 1, last.Column - first.Column + 1)))
                    End If
                    If ChartKind = "paired" OrElse ChartKind = "spearman" OrElse ChartKind = "wilcoxon" Then
                        Dim address = SpreadsheetRangeAddress.Parse(CStr(message.Args(0)))
                        If identity = "output-sheet" Then
                            Assert.AreEqual("J2:J2", address.Address)
                            OutputRangeReads += 1
                            NormalityEvents.Add("resolve|Output.xlsx/output-sheet|J2")
                        Else
                            Assert.AreEqual("source-sheet", identity)
                        End If
                        Return Done(Proxy(GetType(InteropExcel.Range), identity & "|selection",
                                          New RecordedRange(address.StartRow, address.StartColumn, address.RowCount, address.ColumnCount)))
                    End If
                    If identity = "source-sheet" AndAlso ProbeNormality Then
                        Dim address = SpreadsheetRangeAddress.Parse(CStr(message.Args(0)))
                        Return Done(Proxy(GetType(InteropExcel.Range), identity & "|selection",
                            New RecordedRange(address.StartRow, address.StartColumn, address.RowCount, address.ColumnCount)))
                    End If
                    Assert.AreEqual("output-sheet", identity)
                    OutputRangeReads += 1
                    If ProbeNormality Then
                        Assert.AreEqual("J2:J2", CStr(message.Args(0)))
                        NormalityEvents.Add("resolve|Output.xlsx/output-sheet|J2")
                        Return Done(Proxy(GetType(InteropExcel.Range), "output-sheet|selection", New RecordedRange(2, 10)))
                    End If
                    Assert.AreEqual("C7:D9", CStr(message.Args(0)))
                    Return Done(Proxy(GetType(InteropExcel.Range), "output-range"))
                End If
                If name = "get_Shapes" Then Return Done(Proxy(GetType(InteropExcel.Shapes), identity & "-shapes"))
            End If
            If kind Is GetType(InteropExcel.Shapes) AndAlso name = "AddChart" Then
                If ChartKind = "paired" AndAlso Fault = "allocate" Then
                    NormalityEvents.Add("allocation-fault")
                    Throw New InvalidOperationException("managed paired chart allocation fault")
                End If
                Dim commands As New LegacyInteropChartCommandTests.NativeCommands With {.FailAlternativeText =
                    (Fault = "chart" AndAlso (ChartKind <> "symmetry" OrElse Charts(identity).Count = 0)) OrElse
                    (ChartKind = "paired" AndAlso Fault = "cleanup")}
                If ProbeNormality Then NormalityEvents.Add(ChartKind & "|" & Book(identity).Name & "/" & identity.Replace("-shapes", ""))
                If ChartKind = "paired" Then
                    commands.ObserveCommand = Sub(nativeKind, callInfo)
                        If nativeKind IsNot GetType(InteropExcel.Shape) Then Return
                        Dim command = DirectCast(callInfo.MethodBase, MethodInfo).Name
                        If command = "set_Top" Then
                            PairedChartTops.Add(CDbl(callInfo.Args(0)))
                            NormalityEvents.Add("paired-position|" & PairedChartTops.Last().ToString(CultureInfo.InvariantCulture))
                            If (Fault = "move" OrElse Fault = "cleanup") AndAlso PairedChartTops.Count = 1 Then Throw New InvalidOperationException("managed paired move fault")
                        ElseIf command = "Delete" Then
                            NormalityEvents.Add("paired-delete")
                            If Fault = "cleanup" Then Throw New InvalidOperationException("managed paired cleanup fault")
                        End If
                    End Sub
                End If
                Charts(identity).Add(commands)
                Return Done(commands.Native(Of InteropExcel.Shape)())
            End If
            If kind Is GetType(InteropExcel.Areas) Then
                If name = "get_Count" Then Return Done(1)
            End If
            If kind Is GetType(InteropExcel.Range) Then
                If name = "get_Areas" Then Return Done(Proxy(GetType(InteropExcel.Areas), identity))
                If rectangle IsNot Nothing Then Return DispatchNormalityRange(identity, name, message, rectangle)
                If name = "get_Count" Then Return Done(If(identity.EndsWith("-rows", StringComparison.Ordinal), 1048576, 16384))
                If name = "get_Worksheet" Then Return Done(OutputSheet)
                If name = "get_Row" Then Return Done(7)
                If name = "get_Column" Then Return Done(3)
            End If
            If ProbeNormality AndAlso kind Is GetType(InteropExcel.Borders) AndAlso
                (name = "get_Item" OrElse name = "get__Default") Then Return Done(Proxy(GetType(InteropExcel.Border), identity))
            If (ChartKind = "spearman" OrElse ChartKind = "wilcoxon") AndAlso kind Is GetType(InteropExcel.Font) AndAlso name = "set_Color" Then
                If Convert.ToInt32(message.Args(0), CultureInfo.InvariantCulture) = RGB(50, 255, 50) Then
                    Dim highlights = If(ChartKind = "spearman", HighlightedSpearmanCells, HighlightedWilcoxonCells)
                    highlights.Add(Tuple.Create(identity.Split("|"c)(0), rectangle.Row, rectangle.Column))
                End If
                Return Done(Nothing)
            End If
            Return Tuple.Create(False, DirectCast(Nothing, Object))
        End Function

        Private Function DispatchNormalityRange(identity As String, name As String, message As IMethodCallMessage,
                                                 rectangle As RecordedRange) As Tuple(Of Boolean, Object)
            Select Case name
                Case "get_Row" : Return Done(rectangle.Row)
                Case "get_Column" : Return Done(rectangle.Column)
                Case "get_Font"
                    If ChartKind = "spearman" OrElse ChartKind = "wilcoxon" Then Return Done(Proxy(GetType(InteropExcel.Font), identity, rectangle))
                Case "get_MergeCells" : Return Done(ChartKind = "wilcoxon" AndAlso Fault = "merged")
                Case "get_HasFormula" : Return Done(False)
                Case "get_Left" : Return Done(CDbl((rectangle.Column - 1) * 54))
                Case "get_Top"
                    Dim top = CDbl((rectangle.Row - 1) * 16)
                    If ChartKind = "paired" AndAlso NormalityValues.Count > 0 Then PairedReportAnchors.Add(top)
                    Return Done(top)
                Case "get_Width" : Return Done(CDbl(rectangle.Columns * 54))
                Case "get_Height" : Return Done(CDbl(rectangle.Rows * 16))
                Case "set_NumberFormat"
                    If rectangle.Rows = 1 AndAlso rectangle.Columns = 1 Then NativeFormats.Add(
                        Tuple.Create(identity.Split("|"c)(0), rectangle.Row, rectangle.Column,
                                     Convert.ToString(message.Args(message.ArgCount - 1), CultureInfo.InvariantCulture)))
                    Return Done(Nothing)
                Case "get_Worksheet" : Return Done(Sheet(identity))
                Case "get_Count" : Return Done(rectangle.Rows * rectangle.Columns)
                Case "get_Rows"
                    Return Done(Proxy(GetType(InteropExcel.Range), identity & "|rows",
                                      New RecordedRange(rectangle.Row, rectangle.Column, rows:=rectangle.Rows)))
                Case "get_Columns"
                    Return Done(Proxy(GetType(InteropExcel.Range), identity & "|columns",
                                      New RecordedRange(rectangle.Row, rectangle.Column, columns:=rectangle.Columns)))
                Case "get_Cells"
                    Return Done(Proxy(GetType(InteropExcel.Range), identity & "|cells", rectangle))
                Case "get_Item", "get__Default", "Item", "_Default"
                    Dim row = Convert.ToInt32(message.Args(0), CultureInfo.InvariantCulture)
                    Dim column = If(message.ArgCount > 1 AndAlso message.Args(1) IsNot Type.Missing,
                                    Convert.ToInt32(message.Args(1), CultureInfo.InvariantCulture), 1)
                    Dim sheetIdentity = identity.Split("|"c)(0)
                    Return Done(Proxy(GetType(InteropExcel.Range), sheetIdentity & "|cell",
                                      New RecordedRange(rectangle.Row + row - 1, rectangle.Column + column - 1)))
                Case "get_Value", "get_Value2", "get_Formula"
                    Dim sheetIdentity = identity.Split("|"c)(0)
                    Dim isInspection = (identity.Contains("|block") AndAlso name = "get_Value2") OrElse name = "get_Value"
                    If isInspection Then
                        If PreflightCells.Count = 0 Then
                            NormalityEvents.Add($"preflight|{Book(sheetIdentity).Name}/{sheetIdentity}|{rectangle.Row}|{rectangle.Column}")
                        End If
                        For r = rectangle.Row To rectangle.Row + rectangle.Rows - 1
                            For c = rectangle.Column To rectangle.Column + rectangle.Columns - 1
                                PreflightCells.Add(Tuple.Create(sheetIdentity, r, c))
                            Next
                        Next
                        If Fault = "preflight" Then Throw New InvalidOperationException("controlled destination preflight failure")
                    End If
                    Dim occupied = Fault = "declined" OrElse Fault = "approved" OrElse
                        (ChartKind = "spearman" AndAlso Fault = "stale") OrElse
                        (ChartKind = "wilcoxon" AndAlso {"stale-source", "stale-target", "cancel"}.Contains(Fault))
                    Dim values = Array.CreateInstance(GetType(Object), {rectangle.Rows, rectangle.Columns}, {1, 1})
                    For r = 1 To rectangle.Rows
                        For c = 1 To rectangle.Columns
                            Dim value As Object = Nothing
                            Dim position = Tuple.Create(sheetIdentity, rectangle.Row + r - 1, rectangle.Column + c - 1)
                            If name <> "get_Formula" Then
                                If Not recordedTableCells.TryGetValue(position, value) AndAlso occupied AndAlso
                                    position.Item2 = 2 AndAlso position.Item3 = 10 AndAlso sheetIdentity = "output-sheet" Then value = "managed occupied cell"
                            End If
                            values.SetValue(value, r, c)
                        Next
                    Next
                    Return Done(If(rectangle.Rows * rectangle.Columns = 1, values.GetValue(1, 1), values))
                Case "get_Comment" : Return Done(Nothing)
                Case "AddComment" : Return Done(Proxy(GetType(InteropExcel.Comment), identity))
                Case "set_Value", "set_Value2"
                    Dim values = DirectCast(message.Args(message.ArgCount - 1), Object(,))
                    If name = "set_Value2" Then
                        values = DirectCast(values.Clone(), Object(,))
                        For r = 0 To values.GetLength(0) - 1
                            For c = 0 To values.GetLength(1) - 1
                                Dim text = TryCast(values(r, c), String)
                                If text IsNot Nothing AndAlso text.StartsWith("'", StringComparison.Ordinal) Then values(r, c) = text.Substring(1)
                            Next
                        Next
                    End If
                    Dim sheetIdentity = identity.Split("|"c)(0)
                    NormalityEvents.Add($"table|{Book(sheetIdentity).Name}/{sheetIdentity}|{rectangle.Row}|{rectangle.Column}|{values.GetLength(0)}|{values.GetLength(1)}|{values(0, 0)}")
                    If Fault = "table" Then Throw New InvalidOperationException("controlled native table failure")
                    If ChartKind = "wilcoxon" AndAlso Fault = "partial" AndAlso NormalityValues.Count = 1 Then
                        Throw New InvalidOperationException("controlled later Wilcoxon table failure")
                    End If
                    NormalityValues.Add(DirectCast(values.Clone(), Object(,)))
                    For row = 0 To values.GetLength(0) - 1
                        For column = 0 To values.GetLength(1) - 1
                            recordedTableCells(Tuple.Create(sheetIdentity, rectangle.Row + row, rectangle.Column + column)) = values(row, column)
                        Next
                    Next
                    Return Done(Nothing)
            End Select
            Return Tuple.Create(False, DirectCast(Nothing, Object))
        End Function
    End Class

    Private Shared Sub OnSta(body As Action)
        Dim failure As Exception = Nothing
        Dim worker As New Thread(Sub()
                                    Try
                                        body()
                                    Catch ex As Exception
                                        failure = ex
                                    End Try
                                End Sub)
        worker.IsBackground = True
        worker.SetApartmentState(ApartmentState.STA)
        worker.Start()
        Assert.IsTrue(worker.Join(10000), "Managed CA destination boundary exceeded deadline.")
        If failure IsNot Nothing Then Throw failure
    End Sub

    Private Shared Sub BindOutput(control As Excel2007RefEdit, world As DestinationWorld, address As String)
        BindRefEdit(control, world.OutputBook, world.OutputSheet, address)
    End Sub

    Private Shared Sub BindRefEdit(control As Excel2007RefEdit, book As InteropExcel.Workbook,
                                   sheet As InteropExcel.Worksheet, address As String)
        Dim owner = GetType(Excel2007RefEdit).GetField("inputOwner", BindingFlags.NonPublic Or BindingFlags.Instance).GetValue(control)
        control.Address = address
        owner.GetType().GetMethod("Publish", BindingFlags.NonPublic Or BindingFlags.Instance).Invoke(owner, {CObj(book), CObj(sheet)})
    End Sub

    Private Shared Function CoreBits(model As CA) As Long()
        Dim values As New List(Of Double)
        values.AddRange(model.Eigenvalues)
        values.AddRange(model.Percents.Cast(Of Double)())
        For axis = 0 To model.FactorCount - 1
            values.AddRange(model.RowFactors(axis))
            values.AddRange(model.ColFactors(axis))
            values.AddRange(model.RowContribution(axis))
            values.AddRange(model.ColContribution(axis))
        Next
        Return values.Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray()
    End Function

    Private NotInheritable Class PairedDestinationReader
        Implements IGroupedRangeReader
        Friend ReadOnly Grid As New DunnettInputFollowupTests.GridReader
        Friend ReadOnly Joins As New List(Of String)
        Public ReadOnly Property WorkbookName As String Implements IGroupedRangeReader.WorkbookName
            Get
                Return "Source.xlsx"
            End Get
        End Property
        Public Function Read(address As String, characterColumn As Integer) As DataObj Implements IGroupedRangeReader.Read
            Joins.Add(address)
            Return Grid.Read(address, characterColumn)
        End Function
    End Class

    Private NotInheritable Class RecordedFormErrors
        Implements IErrorReporter
        Friend ReadOnly Faults As New List(Of Exception)
        Public Sub LogAndThrow(err As Exception, Optional bThrow As Boolean = True, Optional bShowMsg As Boolean = False,
                               Optional context As String = Nothing) Implements IErrorReporter.LogAndThrow
            Faults.Add(err)
        End Sub
    End Class

    <DataTestMethod>
    <DataRow(HelpTopic.LinsCCC, False)>
    <DataRow(HelpTopic.DemingRegression, True)>
    <DataRow(HelpTopic.TheilSenSimpleRegression, False)>
    Public Sub AgreementOutputOnePreviewsBeforeCreatingNativeDestinations(topic As HelpTopic, newWorkbook As Boolean)
        OnSta(Sub()
                  Dim world As New DestinationWorld(True)
                  Dim fixture As New RefEditFormAcquisitionTests.WorksheetValues
                  fixture.Put(20, 1, "Reference")
                  fixture.Put(20, 11, "Test")
                  For i = 1 To 8
                      fixture.Put(20 + i, 1, CDbl(i))
                      fixture.Put(20 + i, 11, i * 0.9R + (i Mod 3) * 0.08R)
                  Next
                  Dim savedApp = AppGlobals.app, savedOptions = AppGlobals.gSettings, savedErrors = CoreServices.Errors
                  Try
                      Dim errors As New RecordedFormErrors
                      CoreServices.Errors = errors
                      AppGlobals.gSettings = New BeshStatNgSettings With {.WorksheetOutputCells = 1}
                      Using form As New UiTwoInputRefedits("Agreement", CInt(topic))
                          form.ckFirstRow.Checked = True
                          form.optWorkbook.Checked = newWorkbook
                          form.optWorksheet.Checked = Not newWorkbook
                          form.InputOperationFactory = AddressOf fixture.Prepare
                          BindRefEdit(form.RefEdit1, world.SourceBook, world.SourceSheet, "A20:A28")
                          BindRefEdit(form.RefEdit2, world.SourceBook, world.SourceSheet, "K20:K28")
                          AppGlobals.app = world.Application
                          Dim capturedGuard As OptionalChartInputGuard = Nothing
                          form.WorksheetSourceObserver =
                              Function(inputs, current)
                                  Dim lifecycle As New WindowsDocumentLifecycle
                                  Dim lease = lifecycle.Watch(Function() WindowsDocumentLifecycle.Observe(world.Application, world.SourceBook, world.SourceSheet))
                                  capturedGuard = New OptionalChartInputGuard(lifecycle, current, {lease})
                                  Return capturedGuard
                              End Function
                          Dim permit As Boolean = False
                          Dim previews As New List(Of String)
                          Dim notices As New List(Of String)
                          form.PublicationPreviewConfirmation =
                              Function(message)
                                  Assert.AreEqual(0, world.WorkbookAdds + world.WorksheetAdds)
                                  Assert.AreEqual(0, world.NormalityValues.Count)
                                  previews.Add(message)
                                  Return permit
                              End Function
                          form.PublicationNotice = Sub(message) notices.Add(message)
                          Dim command = GetType(UiTwoInputRefedits).GetMethod("btCompute_Click", BindingFlags.Instance Or BindingFlags.NonPublic)
                          command.Invoke(form, {form, Global.System.EventArgs.Empty})
                          Assert.AreEqual(0, world.WorkbookAdds + world.WorksheetAdds)
                          Assert.AreEqual(0, world.NormalityValues.Count)
                          Dim acquiredReads = fixture.Reads.ToArray()
                          permit = True
                          command.Invoke(form, {form, Global.System.EventArgs.Empty})
                          CollectionAssert.AreEqual(acquiredReads, fixture.Reads.ToArray(), "Changing publication consent reuses the fitted report.")
                          Assert.AreEqual(2, previews.Count, String.Join(Environment.NewLine, errors.Faults.Select(Function(errorValue) errorValue.ToString())))
                          StringAssert.Contains(previews(0), "1 of")
                          Assert.AreEqual(If(newWorkbook, 1, 0), world.WorkbookAdds)
                          Assert.AreEqual(If(newWorkbook, 0, 1), world.WorksheetAdds)
                          Assert.AreEqual(1, world.NormalityValues.Sum(Function(values) values.Length))
                          Assert.IsTrue(notices.Any(Function(message) message.Contains("Output truncated")))
                          Assert.IsNotNull(capturedGuard)
                      End Using
                  Finally
                      AppGlobals.app = savedApp
                      AppGlobals.gSettings = savedOptions
                      CoreServices.Errors = savedErrors
                  End Try
              End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("range", False, False, "")>
    <DataRow("range", True, False, "")>
    <DataRow("range", False, True, "")>
    <DataRow("range", True, True, "approved")>
    <DataRow("worksheet", True, True, "")>
    <DataRow("workbook", False, True, "")>
    <DataRow("range", True, True, "declined")>
    <DataRow("range", False, True, "allocate")>
    <DataRow("range", True, True, "chart")>
    <DataRow("range", False, True, "move")>
    <DataRow("range", False, True, "cleanup")>
    <DataRow("range", True, True, "table")>
    <DataRow("range", False, True, "preflight")>
    Public Sub ActualPairedFormDispatchRetainsJoinedRowsAndChartFirstOutput(mode As String, descriptive As Boolean,
                                                                            chart As Boolean, fault As String)
        OnSta(Sub()
                  Dim world As New DestinationWorld(True) With {.ChartKind = "paired", .Fault = fault}
                  Dim reader As New PairedDestinationReader
                  reader.Grid.Put(20, 1, "Before") : reader.Grid.Put(20, 11, "After")
                  Dim first As Object() = {10.0, 20.0, Nothing, 40.0, 50.0, 60.0}
                  Dim second As Object() = {7.0, Nothing, 32.0, 42.0, 45.0, 58.0}
                  For i = 0 To first.Length - 1
                      reader.Grid.Put(21 + i, 1, first(i)) : reader.Grid.Put(21 + i, 11, second(i))
                  Next
                  Dim previousApp = AppGlobals.app, previousErrors = CoreServices.Errors
                  Dim errors As New RecordedFormErrors, notices As New List(Of Exception)
                  Dim occupied = fault = "approved" OrElse fault = "declined"
                  Dim consentCount = 0
                  Try
                      Assert.IsNull(previousApp, "No live Excel is permitted for this recording.")
                      CoreServices.Errors = errors
                      'The form begins detached, as in the managed refedit tests. Install the
                      'recorder only after binding the two explicit selected owners below.
                      Using form As New UiTwoInputRefedits("Paired T-test", CInt(HelpTopic.PairedSingleSampleTTests))
                          Assert.IsTrue(form.ckDescriptiveStatistics.Checked)
                          Assert.IsFalse(form.ckPairedDifferenceBoxPlot.Checked)
                          form.ckDescriptiveStatistics.Checked = descriptive
                          form.ckPairedDifferenceBoxPlot.Checked = chart
                          form.optOutputRange.Checked = mode = "range"
                          form.optWorksheet.Checked = mode = "worksheet"
                          form.optWorkbook.Checked = mode = "workbook"
                          form.PairedRangeReader = reader
                          form.PairedChartOperationsFactory = AddressOf world.PairedOperations
                          BindRefEdit(form.RefEdit1, world.SourceBook, world.SourceSheet, "A20:A26")
                          BindRefEdit(form.RefEdit2, world.SourceBook, world.SourceSheet, "K20:K26")
                          form.PublicationPreviewConfirmation = Function(message) True
                          form.PublicationNotice = Sub(message) world.NormalityEvents.Add("notice|" & message)
                          If mode = "range" Then BindOutput(form.RefEditOutput, world, "J2")
                          form.PairedOverwriteConfirmation = Function()
                                                                consentCount += 1
                                                                world.NormalityEvents.Add("consent|" & fault)
                                                                Return fault = "approved"
                                                            End Function
                          form.PairedChartNotice = Sub(exception)
                                                      notices.Add(exception)
                                                      world.NormalityEvents.Add("chart-only-warning")
                                                  End Sub
                          AppGlobals.app = world.Application
                          Dim handler = GetType(UiTwoInputRefedits).GetMethod("btCompute_Click", BindingFlags.NonPublic Or BindingFlags.Instance)
                          handler.Invoke(form, {form, System.EventArgs.Empty})
                      End Using
                  Finally
                      AppGlobals.app = previousApp
                      CoreServices.Errors = previousErrors
                  End Try
                  Console.WriteLine(String.Join(Environment.NewLine, world.NormalityEvents))
                  Console.WriteLine(String.Join(Environment.NewLine, errors.Faults.Select(Function(err) err.ToString())))
                  Assert.AreEqual(0, world.ActiveOwnerReads, String.Join("|", world.Events))
                  If fault = "table" OrElse fault = "preflight" Then
                      If fault = "table" Then
                          Assert.IsTrue(world.NormalityEvents.Any(Function(item) item.StartsWith("notice|Output may be partially written", StringComparison.Ordinal)))
                      Else
                          Assert.AreEqual(1, errors.Faults.Count)
                          StringAssert.Contains(errors.Faults(0).Message, "controlled")
                      End If
                  Else
                      Assert.AreEqual(0, errors.Faults.Count, String.Join(Environment.NewLine, errors.Faults.Select(Function(err) err.Message)))
                  End If
                  Assert.AreEqual(1, reader.Joins.Count)
                  StringAssert.Contains(reader.Joins(0), "A20:A26")
                  StringAssert.Contains(reader.Joins(0), "K20:K26")
                  Assert.AreEqual(2, reader.Grid.Reads.Count)
                  Assert.AreEqual(If(occupied, 1, 0), consentCount)
                  Assert.AreEqual(If(mode = "worksheet", 1, 0), world.WorksheetAdds)
                  Assert.AreEqual(If(mode = "workbook", 1, 0), world.WorkbookAdds)
                  Dim startRow = If(mode = "range", 2, 1), startColumn = If(mode = "range", 10, 1)
                  Dim destination = If(mode = "range", "output-sheet", If(mode = "worksheet", "added-sheet", "new-book-sheet"))
                  If mode = "range" Then Assert.AreEqual(Tuple.Create(destination, startRow, startColumn), world.PreflightCells.First())
                  If mode <> "range" Then Assert.AreEqual(0, world.PreflightCells.Count)
                  Dim wrote = fault <> "declined" AndAlso fault <> "table" AndAlso fault <> "preflight"
                  Assert.AreEqual(If(wrote, If(descriptive, 2, 1), 0), world.NormalityValues.Count)
                  If wrote Then
                      Dim report = world.NormalityValues(0)
                      Assert.AreEqual(4, report(1, 1))
                      Assert.AreEqual(2.0R, CDbl(report(2, 1)), 0.000000000001R)
                      Assert.AreEqual(1.3587324409735149R, CDbl(report(6, 1)), 0.000000000001R)
                      Assert.AreEqual(0.2673671682073266R, CDbl(report(7, 1)), 0.000000000001R)
                      Dim format = ExcelDnaResultWriter.ResolvePValueNumberFormat(Nothing, AppGlobals.PValuePresentation)
                      Assert.IsTrue(world.NativeFormats.Contains(Tuple.Create(destination, startRow + 7, startColumn + 1, format)))
                  End If
                  Dim allocated = chart AndAlso fault <> "declined" AndAlso fault <> "preflight" AndAlso fault <> "allocate" AndAlso fault <> "table"
                  Dim charts = world.OutputCharts.Concat(world.SourceCharts).Concat(world.NewBookCharts).ToArray()
                  Assert.AreEqual(If(allocated, 1, 0), charts.Length)
                  If allocated Then
                      Dim firstChart = world.NormalityEvents.FindIndex(Function(item) item.StartsWith("paired|", StringComparison.Ordinal))
                      Dim firstTable = world.NormalityEvents.FindIndex(Function(item) item.StartsWith("table|", StringComparison.Ordinal))
                      Assert.IsTrue(firstTable >= 0 AndAlso firstChart > firstTable, String.Join("|", world.NormalityEvents))
                      Assert.AreEqual(1, world.PairedChartTops.Count)
                      Assert.IsTrue(world.PairedChartTops.Last() >= (startRow + world.NormalityValues.Sum(Function(block) block.GetLength(0)) - 1) * 16)
                      Assert.AreEqual(If(fault = "chart" OrElse fault = "move", 1, 0), charts(0).Deletes)
                      If fault = "cleanup" Then Assert.IsTrue(world.NormalityEvents.Contains("paired-delete"))
                  End If
                  If {"allocate", "chart", "move", "cleanup"}.Contains(fault) Then
                      Assert.IsTrue(world.NormalityEvents.Any(Function(item) item.Contains("Paired-difference box")))
                  End If
                  If fault = "cleanup" Then Assert.IsTrue(world.NormalityEvents.Any(Function(item) item.Contains("cleanup could not be confirmed")))
                  DunnettInputFollowupTests.Capture("paired-form-" & mode & "-" & descriptive & "-" & chart & "-" & If(fault = "", "accepted", fault),
                      New System.Xml.Linq.XElement("paired-form", world.NormalityEvents.Select(Function(item) New System.Xml.Linq.XElement("native-effect", item)),
                          reader.Grid.Reads.Select(Function(item) New System.Xml.Linq.XElement("input-read", item)),
                          world.NormalityValues.Select(Function(values) New System.Xml.Linq.XElement("table",
                              values.Cast(Of Object)().Select(Function(value) New System.Xml.Linq.XElement("cell",
                                  If(value Is Nothing, Nothing, New System.Xml.Linq.XAttribute("type", value.GetType().FullName)), value))))))
              End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("range", False, "")>
    <DataRow("range", True, "approved")>
    <DataRow("worksheet", True, "")>
    <DataRow("workbook", False, "")>
    <DataRow("range", True, "declined")>
    <DataRow("range", False, "stale")>
    Public Sub ActualSpearmanFormUsesPhysicalPairsAndWritesToTheConsentedDestination(mode As String, descriptive As Boolean, condition As String)
        OnSta(Sub()
                  Dim world As New DestinationWorld(True) With {.ChartKind = "spearman", .Fault = condition}
                  Dim input As New RefEditFormAcquisitionTests.WorksheetValues
                  input.Put(20, 1, "Before")
                  input.Put(20, 11, "After")
                  Dim first As Object() = {10.0R, 20.0R, Nothing, 40.0R, 50.0R, 60.0R}
                  Dim second As Object() = {7.0R, Nothing, 32.0R, 42.0R, 45.0R, 58.0R}
                  For i = 0 To first.Length - 1
                      input.Put(21 + i, 1, first(i))
                      input.Put(21 + i, 11, second(i))
                  Next
                  Dim previousApp = AppGlobals.app, previousErrors = CoreServices.Errors, previousDefaults = CoreServices.AnalysisDefaults
                  Dim errors As New RecordedFormErrors
                  Dim consents = 0
                  Try
                      Assert.IsNull(previousApp, "Managed Spearman tests must not use a live Excel application.")
                      CoreServices.Errors = errors
                      CoreServices.AnalysisDefaults = New AnalysisDefaultsOptions(defaultAlpha:=0.05R)
                      Using form As New UiTwoInputRefedits("Spearman Rank Correlation", CInt(HelpTopic.SpearmanRankCorrelation))
                          Assert.IsTrue(form.ckDescriptiveStatistics.Checked)
                          Assert.IsFalse(form.ckPairedDifferenceBoxPlot.Visible)
                          Assert.AreEqual(0.001D, form.spinBtnAlphaGlobal.Minimum)
                          Assert.AreEqual(0.999D, form.spinBtnAlphaGlobal.Maximum)
                          Assert.AreEqual(0.05D, form.spinBtnAlphaGlobal.Value)
                          form.spinBtnAlphaGlobal.Value = 0.1D
                          form.ckFirstRow.Checked = True
                          form.ckDescriptiveStatistics.Checked = descriptive
                          form.optOutputRange.Checked = mode = "range"
                          form.optWorksheet.Checked = mode = "worksheet"
                          form.optWorkbook.Checked = mode = "workbook"
                          form.InputOperationFactory = AddressOf input.Prepare
                          BindRefEdit(form.RefEdit1, world.SourceBook, world.SourceSheet, "A20:A26")
                          BindRefEdit(form.RefEdit2, world.SourceBook, world.SourceSheet, "K20:K26")
                          form.PublicationPreviewConfirmation = Function(message) True
                          form.PublicationNotice = Sub(message) world.NormalityEvents.Add("notice|" & message)
                          If mode = "range" Then BindOutput(form.RefEditOutput, world, "J2")
                          form.PairedOverwriteConfirmation = Function()
                                                                consents += 1
                                                                If condition = "stale" Then world.SourceOpen = False
                                                                Return condition <> "declined"
                                                            End Function
                          AppGlobals.app = world.Application
                          Dim handler = GetType(UiTwoInputRefedits).GetMethod("btCompute_Click", BindingFlags.NonPublic Or BindingFlags.Instance)
                          handler.Invoke(form, {form, Global.System.EventArgs.Empty})
                      End Using
                  Finally
                      AppGlobals.app = previousApp
                      CoreServices.Errors = previousErrors
                      CoreServices.AnalysisDefaults = previousDefaults
                  End Try
                  Assert.AreEqual(0, world.ActiveOwnerReads, String.Join("|", world.Events))
                  If condition = "stale" Then
                      Assert.IsTrue(errors.Faults.Count = 1 OrElse world.NormalityEvents.Any(Function(item) item.StartsWith("notice|", StringComparison.Ordinal)))
                  Else
                      Assert.AreEqual(0, errors.Faults.Count, String.Join("|", errors.Faults.Select(Function(err) err.Message)))
                  End If
                  Assert.AreEqual(2, input.Reads.Count)
                  StringAssert.Contains(input.Reads(0), "A20:A26")
                  StringAssert.Contains(input.Reads(1), "K20:K26")
                  Assert.AreEqual(If(condition = "", 0, 1), consents)
                  Assert.AreEqual(If(mode = "worksheet", 1, 0), world.WorksheetAdds)
                  Assert.AreEqual(If(mode = "workbook", 1, 0), world.WorkbookAdds)
                  Assert.AreEqual(0, world.OutputCharts.Count + world.SourceCharts.Count + world.NewBookCharts.Count)
                  Dim row = If(mode = "range", 2, 1), col = If(mode = "range", 10, 1)
                  Dim destination = If(mode = "range", "output-sheet", If(mode = "worksheet", "added-sheet", "new-book-sheet"))
                  If mode = "range" Then Assert.AreEqual(Tuple.Create(destination, row, col), world.PreflightCells.First())
                  If mode <> "range" Then Assert.AreEqual(0, world.PreflightCells.Count)
                  Dim wrote = condition <> "declined" AndAlso condition <> "stale"
                  Assert.AreEqual(If(wrote, If(descriptive, 2, 1), 0), world.NormalityValues.Count)
                  If wrote Then
                      Dim report = world.NormalityValues(0)
                      Assert.AreEqual(10, report.GetLength(0))
                      Assert.AreEqual("Spearman rank correlation coefficient", report(0, 0))
                      Assert.AreEqual(4, report(1, 1))
                      Assert.AreEqual(1.0R, CDbl(report(2, 1)), 0.0R)
                      Assert.AreEqual("NE", report(3, 1))
                      Assert.AreEqual(0.0R, CDbl(report(4, 1)), 0.0R)
                      Assert.AreEqual(2.0R / 24.0R, CDbl(report(7, 1)), 0.000000000001R)
                      Dim exactCell = Tuple.Create(destination, row + 7, col + 1)
                      Assert.IsTrue(world.HighlightedSpearmanCells.Contains(exactCell),
                                    "The executed .10 alpha highlights the exact p .0833, while the global alpha is .05.")
                      If descriptive Then
                          Dim description = world.NormalityValues(1)
                          Assert.AreEqual(3, description.GetLength(1))
                          Assert.AreEqual("Descriptive Statistics", description(0, 0))
                          Assert.AreEqual("Before", description(1, 1))
                          Assert.AreEqual("After", description(1, 2))
                      End If
                  End If
                  DunnettInputFollowupTests.Capture("spearman-form-" & mode & "-" & descriptive & "-" & If(condition = "", "accepted", condition),
                      New System.Xml.Linq.XElement("spearman-form",
                          input.Reads.Select(Function(item) New System.Xml.Linq.XElement("input-read", item)),
                          world.NormalityEvents.Select(Function(item) New System.Xml.Linq.XElement("effect", item)),
                          world.HighlightedSpearmanCells.Select(Function(item) New System.Xml.Linq.XElement("highlight", item.ToString())),
                          world.NormalityValues.Select(Function(values) New System.Xml.Linq.XElement("table",
                              values.Cast(Of Object)().Select(Function(value) New System.Xml.Linq.XElement("cell",
                                  If(value Is Nothing, Nothing, New System.Xml.Linq.XAttribute("type", value.GetType().FullName)), value))))))
              End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("range", True, True, "")>
    <DataRow("worksheet", True, False, "")>
    <DataRow("workbook", False, True, "")>
    <DataRow("range", False, False, "missing-pairs")>
    <DataRow("range", True, False, "selected-alpha")>
    <DataRow("range", True, True, "declined")>
    <DataRow("range", True, True, "approved")>
    <DataRow("range", True, False, "protected")>
    <DataRow("range", True, False, "merged")>
    <DataRow("range", True, False, "overlap-first")>
    <DataRow("range", True, False, "overlap-second")>
    <DataRow("range", True, True, "stale-source")>
    <DataRow("range", True, True, "stale-target")>
    <DataRow("range", True, True, "cancel")>
    <DataRow("range", True, True, "preflight")>
    <DataRow("range", True, True, "table")>
    <DataRow("range", True, True, "partial")>
    Public Sub ActualWilcoxonFormRecordsJoinedRowsProgressAndTableOnlyConsent(mode As String, includeSign As Boolean,
                                                                             descriptive As Boolean, condition As String)
        OnSta(Sub()
                  Dim world As New DestinationWorld(True) With {.ChartKind = "wilcoxon", .Fault = condition}
                  Dim reader As New PairedDestinationReader
                  reader.Grid.Put(20, 1, "Before") : reader.Grid.Put(20, 11, "After")
                  Dim missing = condition = "missing-pairs"
                  Dim first As Object() = If(missing, New Object() {10.0R, 20.0R, Nothing, 40.0R, 50.0R, 60.0R}, New Object() {11.0R, 12.0R, 13.0R, 14.0R, 15.0R, 16.0R})
                  Dim second As Object() = If(missing, New Object() {7.0R, Nothing, 32.0R, 42.0R, 45.0R, 58.0R}, New Object() {10.0R, 10.0R, 10.0R, 10.0R, 10.0R, 10.0R})
                  For index = 0 To first.Length - 1
                      reader.Grid.Put(21 + index, 1, first(index)) : reader.Grid.Put(21 + index, 11, second(index))
                  Next
                  Dim previousApp = AppGlobals.app, previousErrors = CoreServices.Errors, previousDefaults = CoreServices.AnalysisDefaults
                  Dim errors As New RecordedFormErrors
                  Dim consents = 0, progress = -1
                  Dim outputRow = If(mode = "range", 2, 1), outputColumn = If(mode = "range", 10, 1)
                  Dim destination = If(mode = "range", "output-sheet", If(mode = "worksheet", "added-sheet", "new-book-sheet"))
                  Try
                      Assert.IsNull(previousApp, "This recording must not use a live Excel application.")
                      CoreServices.Errors = errors
                      CoreServices.AnalysisDefaults = New AnalysisDefaultsOptions(defaultAlpha:=0.05R)
                      Using form As New UiTwoInputRefedits("Wilcoxon Signed Rank Test", CInt(HelpTopic.WilcoxonSignedRankTest))
                          form.PublicationPreviewConfirmation = Function(message) True
                          form.PublicationNotice = Sub(message) world.NormalityEvents.Add("notice|" & message)
                          Assert.IsTrue(form.ckSignTest.Checked)
                          Assert.IsTrue(form.ckDescriptiveStatistics.Checked)
                          Assert.IsTrue(form.optWorksheet.Checked)
                          Assert.IsFalse(form.ckPairedDifferenceBoxPlot.Enabled)
                          Assert.AreEqual(0.001D, form.spinBtnAlphaGlobal.Minimum)
                          Assert.AreEqual(0.999D, form.spinBtnAlphaGlobal.Maximum)
                          Assert.AreEqual(0.05D, form.spinBtnAlphaGlobal.Value)
                          If condition = "selected-alpha" Then form.spinBtnAlphaGlobal.Value = 0.02D
                          form.ckSignTest.Checked = includeSign
                          form.ckDescriptiveStatistics.Checked = descriptive
                          form.optOutputRange.Checked = mode = "range"
                          form.optWorksheet.Checked = mode = "worksheet"
                          form.optWorkbook.Checked = mode = "workbook"
                          form.PairedRangeReader = reader
                          BindRefEdit(form.RefEdit1, world.SourceBook, world.SourceSheet, "A20:A26")
                          BindRefEdit(form.RefEdit2, world.SourceBook, world.SourceSheet, "K20:K26")
                          If condition = "overlap-first" OrElse condition = "overlap-second" Then
                              BindRefEdit(form.RefEditOutput, world.SourceBook, world.SourceSheet, If(condition = "overlap-first", "A20", "K20"))
                          ElseIf mode = "range" Then
                              BindOutput(form.RefEditOutput, world, "J2")
                          End If
                          form.PairedOverwriteConfirmation = Function()
                                                                consents += 1
                                                                If condition = "stale-source" Then world.SourceOpen = False
                                                                If condition = "stale-target" Then form.RefEditOutput.txtAddress.Text = "J3"
                                                                If condition = "cancel" Then form.spinBtnAlphaGlobal.Value = 0.11D
                                                                Return condition <> "declined"
                                                            End Function
                          AppGlobals.app = world.Application
                          Dim handler = GetType(UiTwoInputRefedits).GetMethod("btCompute_Click", BindingFlags.NonPublic Or BindingFlags.Instance)
                          handler.Invoke(form, {form, Global.System.EventArgs.Empty})
                          progress = form.progressBarExactCalc.Value
                      End Using
                  Finally
                      AppGlobals.app = previousApp
                      CoreServices.Errors = previousErrors
                      CoreServices.AnalysisDefaults = previousDefaults
                  End Try

                  Assert.AreEqual(1, reader.Joins.Count)
                  StringAssert.Contains(reader.Joins(0), "A20:A26")
                  StringAssert.Contains(reader.Joins(0), "K20:K26")
                  Assert.AreEqual(2, reader.Grid.Reads.Count)
                  Assert.AreEqual(100, progress)
                  Assert.AreEqual(0, world.OutputCharts.Count + world.SourceCharts.Count + world.NewBookCharts.Count)
                  Assert.AreEqual(If(mode = "worksheet", 1, 0), world.WorksheetAdds)
                  Assert.AreEqual(If(mode = "workbook", 1, 0), world.WorkbookAdds)
                  Dim expectedConsent = {"declined", "approved", "stale-source", "stale-target", "cancel"}.Contains(condition)
                  Assert.AreEqual(If(expectedConsent, 1, 0), consents)
                  Dim failed = {"protected", "merged", "overlap-first", "overlap-second", "stale-source", "stale-target", "preflight", "table", "partial"}.Contains(condition)
                  Dim messages = world.NormalityEvents.Where(Function(item) item.StartsWith("notice|", StringComparison.Ordinal)).Count()
                  If failed Then
                      Assert.AreEqual(1, errors.Faults.Count + messages)
                  Else
                      Assert.AreEqual(0, errors.Faults.Count)
                  End If
                  Dim refused = failed OrElse condition = "declined" OrElse condition = "cancel"
                  If refused Then
                      Assert.AreEqual(If(condition = "partial", 1, 0), world.NormalityValues.Count)
                  Else
                      Assert.AreEqual(2 + If(includeSign, 1, 0) + If(descriptive, 1, 0), world.NormalityValues.Count)
                      Dim report = world.NormalityValues(0)
                      Assert.AreEqual("Wilcoxon Signed Rank Test", report(0, 0))
                      Assert.AreEqual(If(missing, 4, 6), report(1, 1))
                      Assert.AreEqual(If(missing, 4, 6), report(2, 1))
                      Assert.AreEqual(If(missing, 8.5R, 21.0R), CDbl(report(3, 1)), 0.0R)
                      Assert.AreEqual(If(missing, 0.269294136719737R, 0.036031686218234R), CDbl(report(5, 1)), 0.000000000001R)
                      Assert.AreEqual("Hodges-Lehmann estimate of shift", world.NormalityValues(1)(0, 0))
                      If includeSign Then
                          Dim sign = world.NormalityValues(2)
                          Assert.AreEqual("Sign Test", sign(0, 0))
                          Assert.AreEqual(0.03125R, CDbl(sign(3, 1)), 0.000000000000001R)
                      End If
                      If descriptive Then
                          Dim description = world.NormalityValues.Last()
                          Assert.AreEqual(4, description.GetLength(1))
                          Assert.AreEqual("Difference: Before - After", description(1, 3))
                          Assert.IsNull(description(18, 2), "A constant second measurement has no Shapiro–Wilk p-value.")
                          Assert.AreEqual("Unavailable descriptive or Shapiro–Wilk values are blank.", description(19, 0))
                      End If
                      Dim approximate = Tuple.Create(destination, outputRow + 5, outputColumn + 1)
                      Dim upper = Tuple.Create(destination, outputRow + 8, outputColumn + 1)
                      Assert.AreEqual(Not missing AndAlso condition <> "selected-alpha", world.HighlightedWilcoxonCells.Contains(approximate))
                      If Not missing Then Assert.IsTrue(world.HighlightedWilcoxonCells.Contains(upper))
                      If condition = "selected-alpha" Then StringAssert.Contains(CStr(world.NormalityValues(1)(2, 0)), "98%")
                  End If
                  DunnettInputFollowupTests.Capture("wilcoxon-form-" & mode & "-" & includeSign & "-" & descriptive & "-" & If(condition = "", "accepted", condition),
                      New System.Xml.Linq.XElement("wilcoxon-form",
                          New System.Xml.Linq.XAttribute("progress", progress), New System.Xml.Linq.XAttribute("consents", consents),
                          New System.Xml.Linq.XAttribute("selected-alpha", If(condition = "selected-alpha", 0.02R, 0.05R)),
                          reader.Grid.Reads.Select(Function(item) New System.Xml.Linq.XElement("input-read", item)),
                          world.NormalityEvents.Select(Function(item) New System.Xml.Linq.XElement("effect", item)),
                          world.PreflightCells.Select(Function(item) New System.Xml.Linq.XElement("preflight",
                              New System.Xml.Linq.XAttribute("sheet", item.Item1), New System.Xml.Linq.XAttribute("row", item.Item2),
                              New System.Xml.Linq.XAttribute("column", item.Item3))),
                          world.NativeFormats.Select(Function(item) New System.Xml.Linq.XElement("format",
                              New System.Xml.Linq.XAttribute("sheet", item.Item1), New System.Xml.Linq.XAttribute("row", item.Item2),
                              New System.Xml.Linq.XAttribute("column", item.Item3), item.Item4)),
                          world.HighlightedWilcoxonCells.Select(Function(item) New System.Xml.Linq.XElement("highlight", item.ToString())),
                          world.NormalityValues.Select(Function(values, tableIndex) New System.Xml.Linq.XElement("table",
                              New System.Xml.Linq.XAttribute("index", tableIndex), New System.Xml.Linq.XAttribute("rows", values.GetLength(0)),
                              New System.Xml.Linq.XAttribute("columns", values.GetLength(1)),
                              Enumerable.Range(0, values.Length).Select(Function(index)
                                  Dim row = index \ values.GetLength(1), column = index Mod values.GetLength(1)
                                  Dim value = values(row, column)
                                  Return New System.Xml.Linq.XElement("cell",
                                      New System.Xml.Linq.XAttribute("row", row), New System.Xml.Linq.XAttribute("column", column),
                                      New System.Xml.Linq.XAttribute("type", If(value Is Nothing, "blank", value.GetType().FullName)),
                                      If(TypeOf value Is Double,
                                         New System.Xml.Linq.XAttribute("bits", BitConverter.DoubleToInt64Bits(CDbl(value)).ToString("x16", CultureInfo.InvariantCulture)),
                                         Nothing), value)
                              End Function))),
                          errors.Faults.Select(Function(item) New System.Xml.Linq.XElement("failure", item.ToString()))))
              End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("range", True, True, "")>
    <DataRow("worksheet", True, True, "")>
    <DataRow("workbook", True, True, "")>
    <DataRow("range", False, False, "")>
    <DataRow("range", True, False, "")>
    <DataRow("range", False, True, "")>
    <DataRow("range", True, True, "declined")>
    <DataRow("range", True, True, "preflight")>
    <DataRow("range", True, True, "table")>
    Public Sub ActualNoKsFormRecordsDestinationConsentAndReportFirstOrder(mode As String, descriptive As Boolean,
                                                                         box As Boolean, fault As String)
        OnSta(Sub()
                  Dim world As New DestinationWorld(probeNormality:=True) With {.Fault = fault}
                  Dim previous = AppGlobals.app
                  Try
                      Assert.IsNull(previous, "This recording must use only a managed Excel interface.")
                      AppGlobals.app = world.Application
                      Using form As New UibyID(HelpTopic.NormalityTests)
                          form.WorksheetPublicationPreview = Function(message) True
                          form.WorksheetPublicationNotice = Sub(message) world.NormalityEvents.Add("notice|" & message)
                          form.optByColumn.Checked = True
                          form.optByID.Checked = False
                          form.ckKolmogorovSmirnov.Checked = False
                          form.ckDescriptiveStatistics.Checked = descriptive
                          form.ckBoxPlot.Checked = box
                          form.optOutputRange.Checked = mode = "range"
                          form.optWorksheet.Checked = mode = "worksheet"
                          form.optWorkbook.Checked = mode = "workbook"
                          BindRefEdit(form.RefEdit2, world.SourceBook, world.SourceSheet, "'[Source.xlsx]Source'!A1:A9")
                          If mode = "range" Then
                              BindOutput(form.RefEditOutput, world, "'[Output.xlsx]Output'!J2")
                          Else
                              form.RefEditOutput.Address = "stale disabled range"
                              form.RefEditOutput.InputWorksheetName =
                                  Function() As String
                                      Throw New InvalidOperationException("The disabled destination must not be resolved.")
                                  End Function
                          End If
                          form.NormalityOverwriteConfirmation =
                              Function()
                                  Assert.AreEqual("declined", fault, "Only the occupied explicit cell should ask.")
                                  world.NormalityEvents.Add("consent|declined")
                                  Return False
                              End Function
                          Assert.IsNull(form.BeginOptionalChartRun())
                          Dim execute As Action = Sub() RunNoKs(form, NormalityData())
                          If fault = "preflight" Then
                              Dim failure = Assert.ThrowsException(Of InvalidOperationException)(execute)
                              Assert.AreEqual(If(fault = "preflight", "controlled destination preflight failure",
                                                 "controlled native table failure"), failure.Message)
                              world.NormalityEvents.Add("fault|" & failure.Message)
                          Else
                              execute()
                          End If

                          Dim target = If(mode = "range", "Output.xlsx/output-sheet",
                                          If(mode = "worksheet", "Source.xlsx/added-sheet", "New.xlsx/new-book-sheet"))
                          Dim startRow = If(mode = "range", 2, 1)
                          Dim startColumn = If(mode = "range", 10, 1)
                          Dim expected = WindowsAssumptionReportAdapter.Prepare(NormalityData(),
                              New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=descriptive, boxSummary:=box))
                          Dim report As New ProcessListofResultTables(expected.Tables)
                          Dim expectsOutput = fault = ""
                          Dim expectedEvents As New List(Of String) From {
                              If(mode = "range", "resolve|Output.xlsx/output-sheet|J2",
                                 If(mode = "worksheet", "create|Source.xlsx/added-sheet", "create|New.xlsx")),
                              $"preflight|{target}|{startRow}|{startColumn}"}
                          Dim nextRow = startRow
                          For index = 0 To If(expectsOutput, expected.Tables.Count, If(fault = "table", 1, 0)) - 1
                              Dim model = expected.Tables(index).ToOutputModel()
                              expectedEvents.Add($"table|{target}|{nextRow}|{startColumn}|{model.RowCount}|{model.ColumnCount}|{model.Values(0, 0)}")
                              If expectsOutput Then CollectionAssert.AreEqual(model.Values.Cast(Of Object)().ToArray(),
                                                                              world.NormalityValues(index).Cast(Of Object)().ToArray())
                              nextRow += model.RowCount + 1
                          Next
                          If expectsOutput AndAlso box Then expectedEvents.Add("box|" & target)
                          If fault = "declined" Then
                              expectedEvents.Add("consent|declined")
                              expectedEvents.Add("notice|Output overwrite cancelled. No writes performed.")
                          End If
                          If fault = "preflight" Then expectedEvents.Add("fault|controlled destination preflight failure")
                          If fault = "table" Then expectedEvents.Add("notice|Output may be partially written. No rollback was attempted.")
                          AssertReportEffects(expectedEvents, world.NormalityEvents, mode)
                          Assert.AreEqual(mode = "range", world.OutputRangeReads > 0)
                          Assert.AreEqual(If(mode = "worksheet", 1, 0), world.WorksheetAdds)
                          Assert.AreEqual(If(mode = "workbook", 1, 0), world.WorkbookAdds)
                          Assert.AreEqual(0, world.ActiveOwnerReads)
                          Assert.AreEqual(If(expectsOutput, expected.Tables.Count, 0), world.NormalityValues.Count)
                          Dim charts = world.OutputCharts.Concat(world.SourceCharts).Concat(world.NewBookCharts).ToArray()
                          Assert.AreEqual(If(expectsOutput AndAlso box, 1, 0), charts.Length)
                          If charts.Length > 0 Then
                              Assert.AreEqual(0, charts(0).Deletes)
                              CollectionAssert.Contains(charts(0).Titles, "Box and Whiskers plot")
                          End If
                          If expectsOutput Then CheckRetainedInspection(world, mode, startRow, startColumn, expected.Tables)
                          Console.WriteLine("NORMALITY_NATIVE_FORM|" & mode & "|descriptive=" & descriptive &
                                            "|box=" & box & "|probed=" & world.PreflightCells.Count &
                                            "|reportRows=" & (report.TotRows + expected.Tables.Count - 1) &
                                            "|reportColumns=" & report.TotCols & "|" & String.Join(";", world.NormalityEvents))
                      End Using
                  Finally
                      AppGlobals.app = previous
                  End Try
              End Sub)
    End Sub

    Private Shared Sub AssertReportEffects(expected As IEnumerable(Of String), actual As IEnumerable(Of String), mode As String)
        Dim meaningful As Func(Of String, Boolean) =
            Function(item) Not item.StartsWith("resolve|", StringComparison.Ordinal) AndAlso
                Not (mode <> "range" AndAlso item.StartsWith("preflight|", StringComparison.Ordinal))
        CollectionAssert.AreEqual(expected.Where(meaningful).ToArray(), actual.Where(meaningful).ToArray(), String.Join("|", actual))
    End Sub

    Private Shared Sub CheckRetainedInspection(world As DestinationWorld, mode As String, startRow As Integer,
                                                startColumn As Integer, tables As IEnumerable(Of ResultTable))
        If mode <> "range" Then
            Assert.AreEqual(0, world.PreflightCells.Count)
            Return
        End If
        Dim expected As New List(Of Tuple(Of String, Integer, Integer))
        Dim row = startRow
        For Each table In tables
            Dim model = table.ToOutputModel()
            For r = row To row + model.RowCount - 1
                For c = startColumn To startColumn + model.ColumnCount - 1
                    expected.Add(Tuple.Create("output-sheet", r, c))
                Next
            Next
            row += model.RowCount + 1
        Next
        CollectionAssert.AreEquivalent(expected.ToArray(), world.PreflightCells.Distinct().ToArray())
    End Sub

    Private Shared Function NormalityData() As MultiGroupsUnpairedData
        Return New MultiGroupsUnpairedData With {
            .X = {New Double() {3.0R, 1.0R, 2.0R, 2.0R, 1.0R, 2.0R, 3.0R, 2.0R}},
            .varNames = {"A"}}
    End Function

    Private Shared Sub RunNoKs(form As UibyID, data As MultiGroupsUnpairedData)
        Dim method = GetType(UibyID).GetMethod("RunNormality", BindingFlags.Instance Or BindingFlags.NonPublic)
        Try
            method.Invoke(form, {data})
        Catch ex As TargetInvocationException When ex.InnerException IsNot Nothing
            ExceptionDispatchInfo.Capture(ex.InnerException).Throw()
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("range", AssumptionOutlierMethod.Rosner, True, True, "")>
    <DataRow("worksheet", AssumptionOutlierMethod.Rosner, True, True, "")>
    <DataRow("workbook", AssumptionOutlierMethod.Rosner, True, True, "")>
    <DataRow("range", AssumptionOutlierMethod.Rosner, False, False, "")>
    <DataRow("range", AssumptionOutlierMethod.Rosner, True, False, "")>
    <DataRow("range", AssumptionOutlierMethod.Rosner, False, True, "")>
    <DataRow("range", AssumptionOutlierMethod.None, False, False, "")>
    <DataRow("range", AssumptionOutlierMethod.None, True, False, "")>
    <DataRow("range", AssumptionOutlierMethod.None, False, True, "")>
    <DataRow("range", AssumptionOutlierMethod.None, True, True, "")>
    <DataRow("range", AssumptionOutlierMethod.Rosner, True, True, "preflight")>
    <DataRow("range", AssumptionOutlierMethod.Rosner, True, True, "table")>
    Public Sub ActualReportFirstOutlierFormWritesLegacyTablesBeforeBox(mode As String, method As AssumptionOutlierMethod,
                                                                       descriptive As Boolean, box As Boolean, fault As String)
        OnSta(Sub()
                  Dim world As New DestinationWorld(probeNormality:=True) With {.Fault = fault}
                  Dim previous = AppGlobals.app
                  Try
                      Assert.IsNull(previous, "This recording must use only a managed Excel interface.")
                      AppGlobals.app = world.Application
                      Using form As New UibyID(HelpTopic.UnivariateOutliers)
                          form.WorksheetPublicationPreview = Function(message) True
                          form.WorksheetPublicationNotice = Sub(message) world.NormalityEvents.Add("notice|" & message)
                          form.optByColumn.Checked = True
                          form.optByID.Checked = False
                          form.optGrubbs.Checked = False
                          form.optRosner.Checked = method = AssumptionOutlierMethod.Rosner
                          form.spinBtnAlphaOutliers.Value = 0.05D
                          form.ckDescriptive_Outliers.Checked = descriptive
                          form.ckBoxPlot_Outliers.Checked = box
                          form.optOutputRange.Checked = mode = "range"
                          form.optWorksheet.Checked = mode = "worksheet"
                          form.optWorkbook.Checked = mode = "workbook"
                          BindRefEdit(form.RefEdit2, world.SourceBook, world.SourceSheet, "'[Source.xlsx]Source'!A8:A38")
                          If mode = "range" Then
                              BindOutput(form.RefEditOutput, world, "'[Output.xlsx]Output'!J2")
                          Else
                              form.RefEditOutput.Address = "stale disabled range"
                              form.RefEditOutput.InputWorksheetName =
                                  Function() As String
                                      Throw New InvalidOperationException("The disabled destination must not be resolved.")
                                  End Function
                          End If
                          Assert.IsNull(form.BeginOptionalChartRun())
                          If fault <> "preflight" Then
                              RunReportFirstOutliers(form, MultipleExtremeOutlierData())
                          Else
                              Dim failure = Assert.ThrowsException(Of InvalidOperationException)(
                                  Sub() RunReportFirstOutliers(form, MultipleExtremeOutlierData()))
                              Assert.AreEqual(If(fault = "preflight", "controlled destination preflight failure",
                                                 "controlled native table failure"), failure.Message)
                              world.NormalityEvents.Add("fault|" & failure.Message)
                          End If

                          Dim target = If(mode = "range", "Output.xlsx/output-sheet",
                                          If(mode = "worksheet", "Source.xlsx/added-sheet", "New.xlsx/new-book-sheet"))
                          Dim row = If(mode = "range", 2, 1)
                          Dim column = If(mode = "range", 10, 1)
                          Dim expected As New List(Of ResultTable)
                          Dim values = MultipleExtremeOutlierData()
                          expected.Add(LegacyAssumptionCharacterization.RunOutliers(values, False, method = AssumptionOutlierMethod.Rosner, 0.05D))
                          If descriptive Then expected.Add(LegacyAssumptionCharacterization.ComputeDescriptiveStats(values))
                          If box Then
                              Dim legacyBox = DirectCast(Activator.CreateInstance(GetType(graphics.BoxPlot),
                                  New Object() {values.X, values.varNames, Nothing, ""}), graphics.BoxPlot)
                              legacyBox.Calculate()
                              legacyBox.CalcForPlotting()
                              expected.Add(legacyBox.wrapResults())
                          End If
                          Dim report As New ProcessListofResultTables(expected)
                          Dim recorded As New List(Of String) From {
                              If(mode = "range", "resolve|Output.xlsx/output-sheet|J2",
                                 If(mode = "worksheet", "create|Source.xlsx/added-sheet", "create|New.xlsx")),
                              $"preflight|{target}|{row}|{column}"}
                          Dim tableAttempts = If(fault = "", expected.Count, If(fault = "table", 1, 0))
                          For i = 0 To tableAttempts - 1
                              Dim expectedTable = expected(i).ToOutputModel()
                              recorded.Add($"table|{target}|{row}|{column}|{expectedTable.RowCount}|{expectedTable.ColumnCount}|{expectedTable.Values(0, 0)}")
                              If fault = "" Then
                                  CollectionAssert.AreEqual(expectedTable.Values.Cast(Of Object)().ToArray(),
                                                            world.NormalityValues(i).Cast(Of Object)().ToArray())
                              End If
                              row += expectedTable.RowCount + 1
                          Next
                          If box AndAlso fault = "" Then recorded.Add("box|" & target)
                          If fault = "preflight" Then recorded.Add("fault|controlled destination preflight failure")
                          If fault = "table" Then recorded.Add("notice|Output may be partially written. No rollback was attempted.")
                          AssertReportEffects(recorded, world.NormalityEvents, mode)
                          Assert.AreEqual(If(fault = "", expected.Count, 0), world.NormalityValues.Count)
                          Assert.AreEqual(mode = "range", world.OutputRangeReads > 0)
                          Assert.AreEqual(If(mode = "worksheet", 1, 0), world.WorksheetAdds)
                          Assert.AreEqual(If(mode = "workbook", 1, 0), world.WorkbookAdds)
                          Assert.AreEqual(0, world.ActiveOwnerReads)
                          If fault = "" Then CheckRetainedInspection(world, mode, If(mode = "range", 2, 1), column, expected)
                          Dim charts = world.OutputCharts.Concat(world.SourceCharts).Concat(world.NewBookCharts).ToArray()
                          Assert.AreEqual(If(fault = "" AndAlso box, 1, 0), charts.Length)
                          If charts.Length > 0 Then
                              Assert.AreEqual(0, charts(0).Deletes)
                              CollectionAssert.Contains(charts(0).Titles, "Box and Whiskers plot")
                              Dim onePointValues = charts(0).Series.Where(Function(series) series.Y IsNot Nothing AndAlso series.Y.Length = 1).
                                  Select(Function(series) series.Y.GetValue(0)).OfType(Of Double)().ToArray()
                              CollectionAssert.Contains(onePointValues, -40.0R)
                              CollectionAssert.Contains(onePointValues, 50.0R)
                          End If
                          Console.WriteLine($"OUTLIERS_NATIVE_FORM|{method}|{mode}|descriptive={descriptive}|box={box}|{String.Join(";", world.NormalityEvents)}")
                      End Using
                  Finally
                      AppGlobals.app = previous
                  End Try
              End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("range", 8.0R, -8.1R)>
    <DataRow("worksheet", 7.3R, -8.3R)>
    <DataRow("workbook", 8.0R, -8.1R)>
    Public Sub ActualReportFirstRosnerWritesTheCorrectedRemovalPrefix(mode As String, first As Double, second As Double)
        OnSta(Sub()
                  Dim world As New DestinationWorld(probeNormality:=True)
                  Dim previous = AppGlobals.app
                  Try
                      Assert.IsNull(previous, "This recording must use only a managed Excel interface.")
                      AppGlobals.app = world.Application
                      Using form As New UibyID(HelpTopic.UnivariateOutliers)
                          form.optGrubbs.Checked = False
                          form.optRosner.Checked = True
                          form.spinBtnAlphaOutliers.Value = 0.05D
                          form.ckDescriptive_Outliers.Checked = False
                          form.ckBoxPlot_Outliers.Checked = True
                          form.optOutputRange.Checked = mode = "range"
                          form.optWorksheet.Checked = mode = "worksheet"
                          form.optWorkbook.Checked = mode = "workbook"
                          BindRefEdit(form.RefEdit2, world.SourceBook, world.SourceSheet, "'[Source.xlsx]Source'!A8:A38")
                          form.WorksheetPublicationPreview = Function(message) True
                          form.WorksheetPublicationNotice = Sub(message) world.NormalityEvents.Add("notice|" & message)
                          If mode = "range" Then BindOutput(form.RefEditOutput, world, "'[Output.xlsx]Output'!J2")
                          form.optByID.Checked = False
                          Assert.IsNull(form.BeginOptionalChartRun())

                          Dim sample = New Double() {first, second}.Concat(Enumerable.Range(0, 28).Select(Function(i) CDbl(i Mod 7 - 3))).ToArray()
                          Dim data As New MultiGroupsUnpairedData With {.X = {sample}, .varNames = {"A"}}
                          RunReportFirstOutliers(form, data)

                          Dim result = world.NormalityValues(0)
                          Dim outlierLabel = Enumerable.Range(0, result.GetLength(0)).
                              Single(Function(row) Object.Equals("List of Outliers:", result(row, 1)))
                          Assert.AreEqual(2, result(outlierLabel - 1, 1))
                          Assert.AreEqual(second, result(outlierLabel + 1, 1))
                          Assert.AreEqual(first, result(outlierLabel + 2, 1))
                          Assert.IsTrue(result(outlierLabel + 3, 1) Is Nothing OrElse Object.Equals("", result(outlierLabel + 3, 1)))
                          Assert.AreEqual(2, world.NormalityValues.Count)
                          Dim target = If(mode = "range", "Output.xlsx/output-sheet",
                                          If(mode = "worksheet", "Source.xlsx/added-sheet", "New.xlsx/new-book-sheet"))
                          Dim rowAnchor = If(mode = "range", 2, 1)
                          Dim columnAnchor = If(mode = "range", 10, 1)
                          If mode = "range" Then Assert.IsTrue(world.NormalityEvents.Contains($"preflight|{target}|{rowAnchor}|{columnAnchor}"))
                          If mode <> "range" Then Assert.AreEqual(0, world.PreflightCells.Count)
                          Dim written = world.NormalityEvents.Where(Function(item) item.StartsWith("table|", StringComparison.Ordinal)).ToArray()
                          Assert.AreEqual(2, written.Length)
                          StringAssert.StartsWith(written(0), $"table|{target}|{rowAnchor}|{columnAnchor}|")
                          StringAssert.StartsWith(written(1), $"table|{target}|")
                          Assert.IsTrue(world.NormalityEvents.IndexOf($"box|{target}") > world.NormalityEvents.IndexOf(written.Last()))
                          Dim stableEvents = world.NormalityEvents.Where(Function(item) Not item.StartsWith("preflight|", StringComparison.Ordinal)).ToArray()
                          Assert.AreEqual(1, stableEvents.Count(Function(item) item = $"box|{target}"))
                          Assert.AreEqual(0, stableEvents.Count(Function(item) item.StartsWith("notice|", StringComparison.Ordinal)))
                          Assert.AreEqual(If(mode = "range", 5, 4), stableEvents.Length)
                          Assert.AreEqual(0, world.ActiveOwnerReads)
                          Dim events = String.Join(";", world.NormalityEvents)
                          Console.WriteLine(FormattableString.Invariant($"ROSNER_CORRECTED_NATIVE|{mode}|{first},{second}|k=2|values={second},{first}|{events}"))
                      End Using
                  Finally
                      AppGlobals.app = previous
                  End Try
              End Sub)
    End Sub


    Private Shared Function MultipleExtremeOutlierData() As MultiGroupsUnpairedData
        Dim sample = New Double() {50, -40}.Concat(Enumerable.Range(0, 28).Select(Function(i) CDbl(i Mod 7 - 3))).ToArray()
        Return New MultiGroupsUnpairedData With {.X = {sample}, .varNames = {"A"}}
    End Function

    Private Shared Sub RunReportFirstOutliers(form As UibyID, data As MultiGroupsUnpairedData)
        Dim method = GetType(UibyID).GetMethod("RunOutliers", BindingFlags.Instance Or BindingFlags.NonPublic)
        Try
            method.Invoke(form, {data})
        Catch ex As TargetInvocationException When ex.InnerException IsNot Nothing
            ExceptionDispatchInfo.Capture(ex.InnerException).Throw()
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("homogeneity", "range", True, True, "")>
    <DataRow("homogeneity", "worksheet", True, True, "")>
    <DataRow("homogeneity", "workbook", False, False, "")>
    <DataRow("homogeneity", "range", True, True, "preflight")>
    <DataRow("homogeneity", "range", True, True, "table")>
    <DataRow("homogeneity", "range", True, True, "declined")>
    <DataRow("homogeneity", "range", True, True, "approved")>
    <DataRow("symmetry", "range", True, True, "")>
    <DataRow("symmetry", "worksheet", False, True, "")>
    <DataRow("symmetry", "workbook", True, False, "")>
    <DataRow("symmetry", "range", True, True, "preflight")>
    <DataRow("symmetry", "range", True, True, "table")>
    <DataRow("symmetry", "range", True, True, "chart")>
    <DataRow("symmetry", "range", True, True, "declined")>
    <DataRow("symmetry", "range", True, True, "approved")>
    Public Sub ActualAssumptionFormsKeepNativeTableFormatsBeforeBoundCharts(
            analysis As String, mode As String, descriptive As Boolean, chart As Boolean, fault As String)
        OnSta(Sub()
                  Dim symmetry = analysis = "symmetry"
                  Dim kind = If(symmetry, AssumptionReportKind.Symmetry, AssumptionReportKind.Homogeneity)
                  Dim topic = If(symmetry, HelpTopic.Symmetry, HelpTopic.HomogeneityOfVariance)
                  Dim world As New DestinationWorld(True) With {.Fault = fault, .ChartKind = If(symmetry, "symmetry", "box")}
                  Dim occupied = fault = "declined" OrElse fault = "approved"
                  Dim consentCount As Integer
                  Dim previous = AppGlobals.app
                  Try
                      Assert.IsNull(previous, "This recording uses managed interfaces only.")
                      AppGlobals.app = world.Application
                      Using form As New UibyID(topic)
                          Assert.IsTrue(form.ckFlignerKilleen.Checked AndAlso form.ckLevene.Checked AndAlso
                                        form.ckSquaredRanks.Checked AndAlso form.ckBartlett.Checked)
                          Assert.IsTrue(form.ckDescriptiveStatistics.Checked AndAlso form.ckBoxPlot.Checked)
                          Assert.IsTrue(form.optMGG.Checked AndAlso form.ckSymmetryPlot.Checked AndAlso form.ckDescriptive_Symmetry.Checked)
                          Assert.IsFalse(form.ckCochranC.Checked)
                          form.ckDescriptiveStatistics.Checked = descriptive
                          form.ckBoxPlot.Checked = chart
                          form.ckDescriptive_Symmetry.Checked = descriptive
                          form.ckSymmetryPlot.Checked = chart
                          form.optOutputRange.Checked = mode = "range"
                          form.optWorksheet.Checked = mode = "worksheet"
                          form.optWorkbook.Checked = mode = "workbook"
                          form.VarianceSymmetryOverwriteConfirmation =
                              Function()
                                  Assert.IsTrue(occupied)
                                  consentCount += 1
                                  world.NormalityEvents.Add("consent|" & fault)
                                  Return fault = "approved"
                              End Function
                          BindRefEdit(form.RefEdit2, world.SourceBook, world.SourceSheet, "'[Source.xlsx]Source'!A8:C15")
                          form.WorksheetPublicationPreview = Function(message) True
                          form.WorksheetPublicationNotice = Sub(message) world.NormalityEvents.Add("notice|" & message)
                          If mode = "range" Then BindOutput(form.RefEditOutput, world, "'[Output.xlsx]Output'!J2")
                          Assert.IsNull(form.BeginOptionalChartRun())

                          form.optByColumn.Checked = True
                          Dim input = If(symmetry, SymmetryRecordingInput(), HomogeneityRecordingInput())
                          Dim expected = WindowsAssumptionReportAdapter.Prepare(
                              New MultiGroupsUnpairedData With {.X = input.X.Select(Function(g) DirectCast(g.Clone(), Double())).ToArray(),
                                                               .varNames = DirectCast(input.varNames.Clone(), String())},
                              New AssumptionReportOptions(kind, homogeneity:=HomogeneityMethods.All, descriptive:=descriptive,
                                                          boxSummary:=Not symmetry AndAlso chart))
                          Dim method = GetType(UibyID).GetMethod(If(symmetry, "RunSymmetry", "RunHomogeneityVar"),
                                                               BindingFlags.Instance Or BindingFlags.NonPublic)
                          Dim execute As Action = Sub()
                                                      Try
                                                          method.Invoke(form, {input})
                                                      Catch ex As TargetInvocationException When ex.InnerException IsNot Nothing
                                                          ExceptionDispatchInfo.Capture(ex.InnerException).Throw()
                                                      End Try
                                                  End Sub
                          If fault <> "preflight" Then
                              execute()
                          Else
                              Dim failure = Assert.ThrowsException(Of InvalidOperationException)(execute)
                              If fault = "preflight" Then StringAssert.Contains(failure.Message, "controlled destination preflight failure")
                              If fault = "table" Then StringAssert.Contains(failure.Message, "controlled native table failure")
                              If fault = "chart" Then world.NormalityEvents.Add("chart-fault|" & failure.Message)
                          End If

                          Dim writes = fault = "" OrElse fault = "chart" OrElse fault = "approved"
                          Dim target = If(mode = "range", "output-sheet", If(mode = "worksheet", "added-sheet", "new-book-sheet"))
                          Dim startRow = If(mode = "range", 2, 1)
                          Dim startColumn = If(mode = "range", 10, 1)
                          If mode = "range" Then Assert.AreEqual(Tuple.Create(target, startRow, startColumn), world.PreflightCells(0))
                          If mode <> "range" Then Assert.AreEqual(0, world.PreflightCells.Count)
                          Assert.AreEqual(If(occupied, 1, 0), consentCount)
                          If occupied Then
                              Dim consentIndex = world.NormalityEvents.IndexOf("consent|" & fault)
                              Assert.IsTrue(consentIndex > world.NormalityEvents.FindIndex(Function(item) item.StartsWith("preflight|", StringComparison.Ordinal)))
                              If fault = "declined" Then
                                  Assert.IsFalse(world.NormalityEvents.Any(Function(item) item.StartsWith("table|", StringComparison.Ordinal)))
                                  Assert.AreEqual(0, world.NativeFormats.Count)
                              End If
                          End If
                          Assert.AreEqual(If(mode = "worksheet", 1, 0), world.WorksheetAdds)
                          Assert.AreEqual(If(mode = "workbook", 1, 0), world.WorkbookAdds)
                          Assert.AreEqual(0, world.ActiveOwnerReads)
                          Assert.AreEqual(If(writes, expected.Tables.Count, 0), world.NormalityValues.Count)
                          If writes Then
                              Dim format = ExcelDnaResultWriter.ResolvePValueNumberFormat(Nothing, AppGlobals.PValuePresentation)
                              Dim expectedPvalueCells As New List(Of Tuple(Of String, Integer, Integer, String))
                              Dim tableRow = startRow
                              For index = 0 To expected.Tables.Count - 1
                                  Dim model = expected.Tables(index).ToOutputModel()
                                  CollectionAssert.AreEqual(model.Values.Cast(Of Object)().ToArray(),
                                                            world.NormalityValues(index).Cast(Of Object)().ToArray())
                                  For Each pvalue In UdfSpillPreparation.PvalueCells(model, model.RowCount, model.ColumnCount)
                                      expectedPvalueCells.Add(Tuple.Create(target, tableRow + pvalue.RowOrdinal,
                                                                           startColumn + pvalue.ColumnOrdinal, format))
                                  Next
                                  tableRow += model.RowCount + 1
                              Next
                              CollectionAssert.AreEqual(expectedPvalueCells.ToArray(),
                                  world.NativeFormats.Where(Function(item) item.Item4 = format).ToArray(),
                                  "All actual p-value number format writes follow the native report metadata.")
                          End If
                          Dim charts = world.OutputCharts.Concat(world.SourceCharts).Concat(world.NewBookCharts).ToArray()
                          Dim expectedCharts = If(writes AndAlso chart, If(symmetry, input.X.Length, 1), 0)
                          Assert.AreEqual(expectedCharts, charts.Length)
                          If charts.Length > 0 Then
                              Dim firstChart = world.NormalityEvents.FindIndex(Function(item) item.StartsWith(world.ChartKind & "|", StringComparison.Ordinal))
                              Dim lastTable = world.NormalityEvents.FindLastIndex(Function(item) item.StartsWith("table|", StringComparison.Ordinal))
                              Assert.IsTrue(lastTable >= 0 AndAlso firstChart > lastTable)
                              Assert.AreEqual(If(mode = "range", expectedCharts, 0), world.OutputCharts.Count)
                              Assert.AreEqual(If(mode = "worksheet", expectedCharts, 0), world.SourceCharts.Count)
                              Assert.AreEqual(If(mode = "workbook", expectedCharts, 0), world.NewBookCharts.Count)
                              Assert.AreEqual(If(fault = "chart", 1, 0), charts.Sum(Function(item) item.Deletes))
                              If symmetry AndAlso fault = "" Then
                                  LegacyInteropChartCommandTests.Bits({4.0R, 2.0R, 1.0R}, charts(0).Series(0).X)
                                  LegacyInteropChartCommandTests.Bits({4.0R, 2.0R, 1.0R}, charts(0).Series(0).Y)
                                  LegacyInteropChartCommandTests.Bits({10.0R, 5.0R, 1.0R}, charts(1).Series(0).X)
                                  LegacyInteropChartCommandTests.Bits({2.0R, 1.0R, 1.0R}, charts(1).Series(0).Y)
                                  LegacyInteropChartCommandTests.Bits({8.5R, 2.5R, 0.5R}, charts(2).Series(0).X)
                                  LegacyInteropChartCommandTests.Bits({1.5R, 0.5R, 0.5R}, charts(2).Series(0).Y)
                              End If
                          End If
                          Console.WriteLine($"VARIANCE_SYMMETRY_NATIVE|{analysis}|{mode}|{fault}|{String.Join(";", world.NormalityEvents)}")
                      End Using
                  Finally
                      AppGlobals.app = previous
                  End Try
              End Sub)
    End Sub

    Private Shared Function HomogeneityRecordingInput() As MultiGroupsUnpairedData
        Return New MultiGroupsUnpairedData With {.X = {New Double() {1, 2, 3, 5, 6, 7}, New Double() {1, 1, 2, 4, 8, 12},
                                                        New Double() {3, 4, 5, 6, 7, 8}}, .varNames = {"A", "B", "C"}}
    End Function

    Private Shared Function SymmetryRecordingInput() As MultiGroupsUnpairedData
        Return New MultiGroupsUnpairedData With {.X = {New Double() {-4, -2, -1, 0, 1, 2, 4}, New Double() {0, 1, 1, 2, 3, 7, 12},
                                                        New Double() {0, 1, 1, 2, 4, 10}}, .varNames = {"A", "B", "C"}}
    End Function

    <DataTestMethod><DataRow("range")><DataRow("worksheet")><DataRow("workbook")>
    Public Sub ActualCaDestinationHelperAndRendererKeepSelectedOwnersAndRawGeometry(mode As String)
        OnSta(Sub()
                  Dim world As New DestinationWorld, previous = AppGlobals.app
                  Try
                      AppGlobals.app = world.Application
                      Using destination As New Excel2007RefEdit
                          If mode = "range" Then
                              BindOutput(destination, world, "'[Output.xlsx]Output'!C7:D9")
                          Else
                              destination.Address = "stale invalid disabled output"
                              destination.InputWorksheetName = Function() As String
                                                                   Throw New InvalidOperationException("Disabled output must not be evaluated.")
                                                               End Function
                          End If
                          Dim writer = UIprocedures.CreateRefEditResultWriter(mode = "workbook", mode = "worksheet", destination, world.SourceBook)
                          Assert.AreSame(If(mode = "workbook", world.NewBook, If(mode = "worksheet", world.SourceBook, world.OutputBook)), writer.wb)
                          Assert.AreSame(If(mode = "workbook", world.NewBookSheet, If(mode = "worksheet", world.AddedSheet, world.OutputSheet)), writer.ws)
                          Assert.AreEqual(If(mode = "range", 7, 1), writer.RowID)
                          Assert.AreEqual(If(mode = "range", 3, 1), writer.ColID)
                          Assert.AreEqual(If(mode = "range", 1, 0), world.OutputRangeReads, "The output range is resolved only for the selected range mode.")
                          Dim input As MultivariateContingencyInput = Nothing, counts(,) As Integer = Nothing
                          Dim acquired = CorrespondenceInputRouteTests.Acquired(CorrespondenceInputRouteTests.Counts(0), False)
                          Dim model = WindowsMultivariateWorkflowAdapter.PrepareCa(acquired, False, input, counts), coreBefore = CoreBits(model)
                          Assert.IsFalse(input.HasLabelColumn)
                          Assert.IsFalse(input.CandidateOnly)
                          CollectionAssert.AreEqual(CorrespondenceInputRouteTests.Counts(0), counts)
                          Dim projection = MultivariateComponentProjectionPolicy.SimpleCa(input, model, counts)
                          Dim expectedContributions = projection.PlotData.Where(Function(binding) binding.Request.Kind = MultivariatePlotKind.Contribution).
                              Select(Function(binding) MultivariatePlotGeometry.Contribution(model, binding.Request.Axis, binding.Request.RowContribution)).ToArray()
                          Dim columns = MultivariateChartPresentation.CorrespondenceSeries(model, False)
                          Dim rows = MultivariateChartPresentation.CorrespondenceSeries(model, True)
                          Dim expectedXTitle = MultivariateChartPresentation.CorrespondenceCaption(model.Percents(0, 0), 1)
                          Dim expectedYTitle = MultivariateChartPresentation.CorrespondenceCaption(model.Percents(1, 0), 2)
                          Dim warnings As IReadOnlyList(Of String)
                          If mode = "workbook" Then
                              warnings = WindowsMultivariateWorkflowAdapter.RenderCaAvailable(projection, model, workbook:=DirectCast(writer.ws.Parent, InteropExcel.Workbook))
                          Else
                              warnings = WindowsMultivariateWorkflowAdapter.RenderCaAvailable(projection, model, writer.ws)
                          End If
                          Assert.AreEqual(0, warnings.Count)
                          Dim charts = If(mode = "workbook", world.NewBookCharts, If(mode = "worksheet", world.SourceCharts, world.OutputCharts))
                          Assert.AreEqual(5, charts.Count)
                          Dim selected = 0, contributionIndex = 0
                          For Each binding In projection.PlotData
                              Dim commands = charts(selected)
                              If binding.Request.Kind = MultivariatePlotKind.Contribution Then
                                  LegacyInteropChartCommandTests.Bits(expectedContributions(contributionIndex), commands.Series(0).Y)
                                  contributionIndex += 1
                              Else
                                  LegacyInteropChartCommandTests.Bits(columns.XValues, commands.Series(0).X)
                                  LegacyInteropChartCommandTests.Bits(columns.YValues, commands.Series(0).Y)
                                  LegacyInteropChartCommandTests.Bits(rows.XValues, commands.Series(1).X)
                                  LegacyInteropChartCommandTests.Bits(rows.YValues, commands.Series(1).Y)
                                  Assert.AreEqual(expectedXTitle, commands.AxisTitleValues(-1))
                                  Assert.AreEqual(expectedYTitle, commands.AxisTitleValues(-2))
                              End If
                              Assert.AreEqual(0, commands.Deletes)
                              LegacyInteropChartCommandTests.Capture("ca-destination-" & mode & "-" & selected.ToString(CultureInfo.InvariantCulture) & ".txt", commands)
                              selected += 1
                          Next
                          CollectionAssert.AreEqual(coreBefore, CoreBits(model))
                          Assert.AreEqual(If(mode = "workbook", 1, 0), world.WorkbookAdds)
                          Assert.AreEqual(If(mode = "worksheet", 1, 0), world.WorksheetAdds)
                          Assert.AreEqual(5, world.SourceCharts.Count + world.OutputCharts.Count + world.NewBookCharts.Count)
                          Assert.AreEqual(0, world.ActiveOwnerReads)
                          Console.WriteLine("CA_DESTINATION_COMMANDS|" & mode & "|" & String.Join("|", world.Events))
                      End Using
                  Finally
                      AppGlobals.app = previous
                  End Try
              End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("independence", 0)><DataRow("rank-one-4x4", 1)><DataRow("centered-profile", 1)>
    Public Sub CorrespondenceRankGatesRecordedReportAndDeferredCharts(caseId As String, rank As Integer)
        Dim admitted As Integer(,)
        Select Case caseId
            Case "independence" : admitted = New Integer(,) {{3, 6, 9}, {2, 4, 6}, {1, 2, 3}}
            Case "rank-one-4x4" : admitted = New Integer(,) {{1, 2, 1, 2}, {2, 1, 2, 1}, {4, 2, 4, 2}, {2, 4, 2, 4}}
            Case Else : admitted = New Integer(,) {{2, 3, 4}, {3, 4, 5}, {4, 5, 6}}
        End Select

        OnSta(Sub()
                  Dim input As MultivariateContingencyInput = Nothing, counts(,) As Integer = Nothing
                  Dim source = CorrespondenceInputRouteTests.Acquired(admitted, False)
                  Dim model = WindowsMultivariateWorkflowAdapter.PrepareCa(source, False, input, counts)
                  Dim projection = MultivariateComponentProjectionPolicy.SimpleCa(input, model, counts)
                  Assert.AreEqual(rank, model.ResolvedFactorCount)
                  Assert.IsTrue(model.FactorCount >= 2)
                  CollectionAssert.AreEqual(admitted, counts)
                  If rank = 0 Then Assert.AreEqual(0.0R, model.Eigenvalues.Sum())
                  If caseId = "rank-one-4x4" Then Assert.AreEqual(1.0R / 9.0R, model.Eigenvalues(0), 0.000000000001R)
                  Dim tables = MultivariateComponentProjectionPolicy.CaReport(projection, counts, CorrespondenceReport.CoreResultTables(model, "N/A")).LegacyTables()
                  Dim warnings = WindowsMultivariateWorkflowAdapter.AppendCorrespondenceChartWarnings(projection, model, tables)
                  Assert.AreEqual(If(rank = 0, 5, 3), warnings.Count)
                  Assert.IsTrue(warnings.All(Function(warning) warning.Contains(If(rank = 0, "total inertia is zero", "needs 2 resolved axes"))))

                  Dim report As New DeferredWorksheetWorkbook()
                  Dim sheet = report.Add("CA recorded results")
                  Dim sections As New ProcessListofResultTables(tables)
                  sections.writeToSheet(sheet, True)
                  Dim world As New DestinationWorld(True)
                  RecordCorrespondenceReport(world, sheet)
                  Dim spectrum = world.NormalityValues.Single(Function(cells) Object.Equals(cells(0, 0), "Axis Inertia Contribution"))
                  Dim rowProfile = world.NormalityValues.Single(Function(cells) Object.Equals(cells(0, 0), "Principal Coordinates for Rows"))
                  Dim columnAxis = world.NormalityValues.Where(Function(cells) Object.Equals(cells(0, 0), If(rank = 0, "Axis 1", "Axis 2"))).Last()
                  Assert.AreEqual("N/A", CStr(columnAxis(2, 2)))
                  Assert.AreEqual("N/A", CStr(columnAxis(2, 3)))
                  Assert.AreEqual("N/A", CStr(columnAxis(2, 4)))
                  Assert.IsInstanceOfType(columnAxis(2, 1), GetType(Double), "The stored coordinate remains numeric.")
                  If rank = 0 Then
                      Assert.AreEqual("N/A", CStr(spectrum(2, 2)))
                      Assert.AreEqual("N/A", CStr(spectrum(2, 3)))
                      Assert.AreEqual("N/A", CStr(rowProfile(2, 1)))
                      Assert.AreEqual("N/A", CStr(rowProfile(2, 4)))
                      Assert.AreEqual(0.0R, DirectCast(rowProfile(2, 3), Double))
                  Else
                      Assert.AreEqual(100.0R, DirectCast(spectrum(2, 2), Double), 0.000000000001R)
                  End If
                  If caseId = "centered-profile" Then
                      Dim rowAxis = world.NormalityValues.First(Function(cells) Object.Equals(cells(0, 0), "Axis 1"))
                      Assert.AreEqual("N/A", CStr(rowProfile(3, 1)))
                      Assert.AreEqual("N/A", CStr(rowAxis(3, 2)))
                      Assert.AreEqual(0.0R, DirectCast(rowAxis(3, 3), Double))
                      Assert.AreEqual("N/A", CStr(rowAxis(3, 4)))
                  End If
                  For Each content In world.NormalityValues
                      Assert.IsTrue(content.Cast(Of Object)().OfType(Of Double)().All(Function(value) Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)))
                  Next

                  For Each chartSheet In {False, True}
                      Dim before = world.OutputCharts.Count
                      Dim drawings = WindowsMultivariateWorkflowAdapter.PlanCorrespondenceDrawings(projection, model, chartSheet)
                      Assert.AreEqual(If(rank = 0, 0, 2), drawings.Count)
                      For Each plannedDrawing As NativeWorksheetDrawing In drawings
                          Assert.IsNull(plannedDrawing.UnavailableReason)
                          plannedDrawing.Render(world.OutputSheet, New OutputRectangle(7, 3, 7, 3), Nothing)
                      Next
                      Dim charts = world.OutputCharts.Skip(before).ToArray()
                      Assert.AreEqual(drawings.Count, charts.Length)
                      If rank > 0 Then
                          LegacyInteropChartCommandTests.Bits(model.RowContribution(0), charts(0).Series(0).Y)
                          LegacyInteropChartCommandTests.Bits(model.ColContribution(0), charts(1).Series(0).Y)
                      End If
                      For index = 0 To charts.Length - 1
                          LegacyInteropChartCommandTests.Capture("ca1-rank-" & caseId & "-" & chartSheet & "-" & index & ".txt", charts(index))
                      Next
                  Next
                  CaptureCorrespondenceReport(caseId, world)
              End Sub)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub CorrespondenceMcaRankControlsRecordLiteralUnavailableCells(hasVaryingVariable As Boolean)
        OnSta(Sub()
                  Dim raw(5, If(hasVaryingVariable, 1, 0)) As Object
                  For row = 0 To 5
                      raw(row, 0) = "constant"
                      If hasVaryingVariable Then raw(row, 1) = If(row < 2, "rare", "usual")
                  Next
                  Dim names = If(hasVaryingVariable, {"Fixed", "Varying"}, {"Fixed"})
                  Dim acquisition = CoreDataTable.FromObjectMatrix(raw, names, firstSourceRow:=17)
                  Dim operation As New WindowsImportOperation(1, Function(index) acquisition, Nothing)
                  Dim data As New DataObj()
                  WindowsMultivariateWorkflowAdapter.ImportMca(operation, data, False)
                  CollectionAssert.AreEqual(Enumerable.Range(17, 6).ToArray(), data.RowIds)

                  Dim projection As MultivariateComponentProjection = Nothing
                  Dim model = WindowsMultivariateWorkflowAdapter.PrepareMca(data, False, names, projection)
                  Assert.AreEqual(If(hasVaryingVariable, 1, 0), model.ResolvedFactorCount)
                  Dim tables = projection.ToReport(CorrespondenceReport.CoreResultTables(model, "N/A")).LegacyTables()
                  Dim warnings = WindowsMultivariateWorkflowAdapter.AppendCorrespondenceChartWarnings(projection, model, tables)
                  Assert.AreEqual(If(hasVaryingVariable, 2, 3), warnings.Count)
                  Dim deferred As New DeferredWorksheetWorkbook()
                  WindowsMultivariateWorkflowAdapter.WriteMcaData(deferred.Add("Data"), data.FinalData, model, projection)
                  Dim results = deferred.Add("MCA results", beforeSheet:="Data")
                  Dim sections As New ProcessListofResultTables(tables)
                  sections.writeToSheet(results, True)
                  WindowsMultivariateWorkflowAdapter.PlanMcaDrawings(deferred, projection, model)

                  Dim world As New DestinationWorld(True)
                  RecordCorrespondenceReport(world, results)
                  Dim burt = world.NormalityValues.Single(Function(cells) Object.Equals(cells(0, 0), "Burt Table"))
                  Assert.AreEqual(6, DirectCast(burt(3, 2), Integer))
                  Dim spectrum = world.NormalityValues.Single(Function(cells) Object.Equals(cells(0, 0), "Axis Inertia Contribution"))
                  Dim profile = world.NormalityValues.Single(Function(cells) Object.Equals(cells(0, 0), "Principal Coordinates for Columns/Rows"))
                  Dim axis = world.NormalityValues.Single(Function(cells) Object.Equals(cells(0, 0), "Axis 1"))
                  Assert.AreEqual("N/A", CStr(profile(2, 2)))
                  Assert.AreEqual("N/A", CStr(axis(2, 3)))
                  Assert.AreEqual("N/A", CStr(axis(2, 5)))
                  If hasVaryingVariable Then
                      Assert.AreEqual(0.5R, DirectCast(spectrum(2, 1), Double), 0.000000000001R)
                      Assert.AreEqual(100.0R, DirectCast(spectrum(2, 2), Double), 0.000000000001R)
                      Assert.AreEqual(0.0R, DirectCast(axis(2, 4), Double))
                  Else
                      Assert.AreEqual("N/A", CStr(spectrum(2, 2)))
                      Assert.AreEqual("N/A", CStr(spectrum(2, 3)))
                      Assert.AreEqual("N/A", CStr(profile(2, 5)))
                      Assert.AreEqual("N/A", CStr(axis(2, 4)))
                  End If

                  Dim chartField = GetType(DeferredWorksheetWorkbook).GetField("charts", BindingFlags.Instance Or BindingFlags.NonPublic)
                  Dim chartCommands = DirectCast(chartField.GetValue(deferred), Collections.IList)
                  Assert.AreEqual(If(hasVaryingVariable, 1, 0), chartCommands.Count)
                  If hasVaryingVariable Then
                      Dim draw = DirectCast(chartCommands(0).GetType().GetProperty("Item2").GetValue(chartCommands(0)), System.Delegate)
                      draw.DynamicInvoke(world.OutputBook)
                      Dim chart = world.OutputCharts.Single()
                      LegacyInteropChartCommandTests.Bits(model.ColContribution(0), chart.Series(0).Y)
                      LegacyInteropChartCommandTests.Capture("ca1-rank-mca-mixed.txt", chart)
                  End If
                  CaptureCorrespondenceReport(If(hasVaryingVariable, "mca-mixed-constant", "mca-constant"), world)
              End Sub)
    End Sub

    Private Shared Sub RecordCorrespondenceReport(world As DestinationWorld, sheet As WorksheetReportSheet)
        Dim remaining As Long?, requested As Long, retained As Long, omission As String = Nothing
        Dim planned = DeferredWorksheetWorkbook.PlanSheetValues(sheet, remaining, requested, retained, omission)
        Assert.AreEqual(requested, retained)
        Assert.IsNull(omission)
        Using WindowsWorksheetIo.BeginCommand()
            Dim writer As New ExcelDnaResultWriter With {.ws = world.OutputSheet, .WriteLiteralText = True}
            For Each block In planned
                Dim cells = DirectCast(block.Artifact, OutputTableArtifact).Model
                writer.WriteAuthorizedOutputBlock(New ResultTableOutputBlock(block.Bounds.StartRow, block.Bounds.StartColumn, cells),
                    Nothing, Nothing, False, block.Bounds)
            Next
        End Using
    End Sub

    Private Shared Sub CaptureCorrespondenceReport(caseId As String, world As DestinationWorld)
        Dim directory = Environment.GetEnvironmentVariable("BESH_CHART_SEMANTIC_CAPTURE")
        If String.IsNullOrWhiteSpace(directory) Then Return
        Dim lines As New List(Of String)
        For Each block In world.NormalityValues
            lines.Add(CStr(block(0, 0)))
            For row = 1 To block.GetUpperBound(0)
                Dim cells(block.GetLength(1) - 1) As String
                For column = 0 To block.GetUpperBound(1)
                    Dim value = block(row, column)
                    cells(column) = If(TypeOf value Is Double, CDbl(value).ToString("R", CultureInfo.InvariantCulture),
                        Convert.ToString(value, CultureInfo.InvariantCulture))
                Next
                lines.Add(String.Join("|", cells))
            Next
        Next
        IO.File.WriteAllLines(IO.Path.Combine(directory, "ca1-written-" & caseId & ".txt"), lines)
    End Sub

    <DataTestMethod><DataRow("closed-source")><DataRow("whole-column-output")>
    Public Sub ActualCaDestinationHelperRejectsInvalidSelectedOwnerBeforeChartAllocation(kind As String)
        OnSta(Sub()
                  Dim world As New DestinationWorld, previous = AppGlobals.app
                  Try
                      AppGlobals.app = world.Application
                      Using destination As New Excel2007RefEdit
                          If kind = "closed-source" Then
                              world.SourceOpen = False
                              Assert.ThrowsException(Of ArgumentException)(Function() UIprocedures.CreateRefEditResultWriter(False, True, destination, world.SourceBook))
                          Else
                              BindOutput(destination, world, "'[Output.xlsx]Output'!C:C")
                              Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() UIprocedures.CreateRefEditResultWriter(False, False, destination, world.SourceBook))
                          End If
                          Assert.AreEqual(0, world.WorkbookAdds)
                          Assert.AreEqual(0, world.WorksheetAdds)
                          Assert.AreEqual(0, world.OutputRangeReads)
                          Assert.AreEqual(0, world.SourceCharts.Count + world.OutputCharts.Count + world.NewBookCharts.Count)
                          Assert.AreEqual(0, world.ActiveOwnerReads)
                      End Using
                  Finally
                      AppGlobals.app = previous
                  End Try
              End Sub)
    End Sub
End Class
