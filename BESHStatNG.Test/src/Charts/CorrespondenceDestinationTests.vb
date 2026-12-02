Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.Remoting.Messaging
Imports System.Threading
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel = Microsoft.Office.Interop.Excel

<TestClass><DoNotParallelize>
Public Class CorrespondenceDestinationTests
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
        Friend SourceOpen As Boolean = True
        Friend WorkbookAdds As Integer
        Friend WorksheetAdds As Integer
        Friend OutputRangeReads As Integer
        Friend ActiveOwnerReads As Integer

        Friend Sub New()
            Application = Native(Of InteropExcel.Application)("application")
            SourceBook = Native(Of InteropExcel.Workbook)("source-book")
            OutputBook = Native(Of InteropExcel.Workbook)("output-book")
            NewBook = Native(Of InteropExcel.Workbook)("new-book")
            SourceSheet = Native(Of InteropExcel.Worksheet)("source-sheet")
            OutputSheet = Native(Of InteropExcel.Worksheet)("output-sheet")
            AddedSheet = Native(Of InteropExcel.Worksheet)("added-sheet")
            NewBookSheet = Native(Of InteropExcel.Worksheet)("new-book-sheet")
        End Sub

        Private Function Native(Of T As Class)(identity As String) As T
            Return DirectCast(Proxy(GetType(T), identity), T)
        End Function

        Private Function Proxy(kind As Type, identity As String) As Object
            Dim state As New ChartDistributionAccessibilityTests.QqState
            state.CallHandler = Function(t, message) Dispatch(t, identity, message)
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

        Private Function Dispatch(kind As Type, identity As String, message As IMethodCallMessage) As Tuple(Of Boolean, Object)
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
                    Return Done(AddedSheet)
                End If
                If name = "get_Item" OrElse name = "Item" OrElse name = "get__Default" Then Return Done(Sheet(identity))
            End If
            If kind Is GetType(InteropExcel.Worksheet) Then
                If name = "get_Name" Then Return Done(If(identity = "output-sheet", "Output", If(identity = "source-sheet", "Source", "Results")))
                If name = "get_Parent" Then Return Done(Book(identity))
                If name = "get_Columns" Then Return Done(Proxy(GetType(InteropExcel.Range), identity & "-columns"))
                If name = "get_Rows" Then Return Done(Proxy(GetType(InteropExcel.Range), identity & "-rows"))
                If name = "get_Range" OrElse name = "Range" Then
                    Assert.AreEqual("output-sheet", identity)
                    OutputRangeReads += 1
                    Assert.AreEqual("C7:D9", CStr(message.Args(0)))
                    Return Done(Proxy(GetType(InteropExcel.Range), "output-range"))
                End If
                If name = "get_Shapes" Then Return Done(Proxy(GetType(InteropExcel.Shapes), identity & "-shapes"))
            End If
            If kind Is GetType(InteropExcel.Shapes) AndAlso name = "AddChart" Then
                Dim commands As New LegacyInteropChartCommandTests.NativeCommands
                Charts(identity).Add(commands)
                Return Done(commands.Native(Of InteropExcel.Shape)())
            End If
            If kind Is GetType(InteropExcel.Range) Then
                If name = "get_Count" Then Return Done(If(identity.EndsWith("-rows", StringComparison.Ordinal), 1048576, 16384))
                If name = "get_Worksheet" Then Return Done(OutputSheet)
                If name = "get_Row" Then Return Done(7)
                If name = "get_Column" Then Return Done(3)
            End If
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
        Dim owner = GetType(Excel2007RefEdit).GetField("inputOwner", BindingFlags.NonPublic Or BindingFlags.Instance).GetValue(control)
        owner.GetType().GetMethod("Publish", BindingFlags.NonPublic Or BindingFlags.Instance).Invoke(owner, {CObj(world.OutputBook), CObj(world.OutputSheet)})
        control.Address = address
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
