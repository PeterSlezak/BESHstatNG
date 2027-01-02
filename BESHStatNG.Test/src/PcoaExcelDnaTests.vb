Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading.Tasks
Imports System.Reflection
Imports System.Threading
Imports BESHStatNG
Imports BESHStatNG.WorksheetFunctions
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.Multivariate
Imports System.Windows.Forms

<TestClass>
Public Class PcoaExcelDnaTests
    <TestMethod>
    Public Sub AllEightFormulaWrappersUseTheSameSnapshotAndTypedErrors()
        RunSta(Sub()
                   Dim oldScope = PcoaFunctions.SimulatedCallerScope
                   Try
                       PcoaFunctions.SimulatedCallerScope = "test-a"
                       PcoaFunctions.SimulatedScheduler = Function(id, startFit) startFit(CancellationToken.None).GetAwaiter().GetResult()
                       Dim data As Object(,) = {{0.0, 0.0}, {4.0, 0.0}, {0.0, 3.0}, {4.0, 3.0}}
                       Dim handle = PcoaFunctions.PCOA_FIT(data, "raw", 2.0, "none", "euclidean")
                       StringAssert.StartsWith(CStr(handle), "PCOA:")
                       PcoaFunctions.SimulatedCallerCell = "B2"
                       Dim direct = DirectCast(PcoaFunctions.PCOA(data, "raw", 0.8), Object(,))
                       CollectionAssert.AreEqual(New Object() {1, 2, 3, 4},
                                                 Enumerable.Range(1, 4).Select(Function(i) direct(i, 0)).ToArray())
                       Dim scores = DirectCast(PcoaFunctions.PCOA_SCORES(handle), Object(,))
                       CollectionAssert.AreEqual(direct.Cast(Of Object)().ToArray(), scores.Cast(Of Object)().ToArray())
                       Dim result = DirectCast(PcoaFunctions.PCOA_EIGEN(handle), Object(,))
                       Assert.AreEqual(16.0, CDbl(result(1, 1)), 1.0E-10)
                       Assert.IsInstanceOfType(PcoaFunctions.PCOA_SUMMARY(handle), GetType(Object(,)))
                       Dim matrix = DirectCast(PcoaFunctions.PCOA_MATRIX(handle, "fitted", False), Object(,))
                       Assert.AreEqual(5.0, CDbl(matrix(0, 3)), 1.0E-10)
                       Assert.AreEqual(7, DirectCast(PcoaFunctions.PCOA_PAIRS(handle), Object(,)).GetLength(0))
                       Assert.AreEqual(1.0, Math.Abs(CDbl(DirectCast(PcoaFunctions.PCOA_VECTORS(handle), Object(,))(1, 2))), 1.0E-10)
                       PcoaFunctions.SimulatedCallerScope = "test-b"
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_SCORES(handle))
                       Assert.AreEqual(ExcelError.ExcelErrorRef, PcoaFunctions.PCOA_FIT(New Object(,) {{0.0, ExcelError.ExcelErrorRef}, {1.0, 0.0}}))
                       Assert.AreEqual(ExcelError.ExcelErrorValue, PcoaFunctions.PCOA(New Object(,) {{0.0, 2.0}, {1.0, 0.0}}))
                   Finally
                       PcoaFunctions.SimulatedCallerScope = oldScope
                       PcoaFunctions.SimulatedScheduler = Nothing
                   End Try
               End Sub)
    End Sub

    <TestMethod>
    Public Sub ExcelFunctionNamesArgumentsAndDesignerControlsArePresent()
        RunSta(Sub()
                   Dim names = {"PCOA", "PCOA_FIT", "PCOA_SUMMARY", "PCOA_EIGEN", "PCOA_SCORES", "PCOA_MATRIX", "PCOA_PAIRS", "PCOA_VECTORS"}
                   Dim methods = GetType(PcoaFunctions).GetMethods(BindingFlags.Public Or BindingFlags.Static)
                   Dim fit = methods.Single(Function(item) item.Name = "PCOA_FIT")
                   Dim once = methods.Single(Function(item) item.Name = "PCOA")
                   For Each name In names
                       Dim registration = methods.Single(Function(item) item.Name = name).GetCustomAttribute(Of ExcelFunctionAttribute)()
                       Assert.AreEqual("BESH.MULTI." & name, registration.Name)
                       StringAssert.EndsWith(registration.HelpTopic, "/methods/principal-coordinates-analysis/")
                   Next
                   CollectionAssert.AreEqual(fit.GetParameters().Select(Function(arg) arg.Name).ToArray(),
                                             once.GetParameters().Select(Function(arg) arg.Name).ToArray())
                   Assert.AreEqual(12, fit.GetParameters().Length)
                   Assert.AreEqual(11, fit.GetParameters().Count(Function(arg) arg.IsOptional))
                   Using dialog As New UiPcoa()
                       Assert.AreEqual(HelpTopic.PrincipalCoordinatesAnalysis, dialog.Tag)
                       Assert.AreEqual(1, dialog.Controls.Find("inputRange", True).Length)
                       Assert.AreEqual(1, dialog.Controls.Find("descriptorRange", True).Length)
                       Assert.AreEqual(1, dialog.Controls.Find("runButton", True).Length)
                       Assert.AreEqual("runButton", DirectCast(dialog.AcceptButton, Windows.Forms.Control).Name)
                   End Using
               End Sub)
    End Sub

    <TestMethod>
    Public Sub NativeFitReturnsPendingBeforeCompleting()
        RunSta(Sub()
                   Const scope As String = "pending-lifecycle"
                   PcoaFunctions.SimulatedCallerScope = scope
                   Dim slots As New Dictionary(Of String, ControlledCalculation)
                   Dim issued As New List(Of ControlledCalculation)
                   PcoaFunctions.SimulatedScheduler = Function(id, startFit)
                       Dim slot As ControlledCalculation = Nothing
                       If Not slots.TryGetValue(id, slot) Then
                           slot = New ControlledCalculation(startFit)
                           slots.Add(id, slot)
                           issued.Add(slot)
                       End If
                       Return If(slot.Signal, ExcelError.ExcelErrorNA)
                   End Function
                   Dim distances As Object(,) = {{0.0, 1.0}, {1.0, 0.0}}
                   Dim callerThread = Thread.CurrentThread.ManagedThreadId
                   Using entered As New ManualResetEventSlim(), resumeFit As New ManualResetEventSlim()
                       Dim fits = 0
                       PcoaFunctions.SimulatedFitStarting = Sub(token)
                           If Thread.CurrentThread.ManagedThreadId = callerThread Then Throw New InvalidOperationException("Fit ran on the caller.")
                           If Interlocked.Increment(fits) <> 1 Then Return
                           entered.Set()
                           resumeFit.Wait()
                       End Sub
                       Try
                           Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_FIT(distances))
                           Dim first = issued.Single()
                           Dim held = first.Start(CancellationToken.None)
                           Assert.IsTrue(entered.Wait(TimeSpan.FromSeconds(5)))
                           Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_FIT(distances))
                           Assert.AreEqual(1, issued.Count)
                           Dim newWeights As Object(,) = {{2.0}, {2.0}}
                           Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_FIT(distances, weights:=newWeights))
                           issued.Last().Complete()
                           Dim handle = CStr(PcoaFunctions.PCOA_FIT(distances, weights:=newWeights))
                           StringAssert.StartsWith(handle, "PCOA:")
                           Assert.AreEqual(handle, PcoaFunctions.PCOA_FIT(distances, weights:=newWeights))
                           Assert.IsFalse(held.IsCompleted)
                           resumeFit.Set()
                           Assert.AreEqual(ExcelError.ExcelErrorNA, held.GetAwaiter().GetResult())
                           Assert.AreEqual(handle, PcoaFunctions.PCOA_FIT(distances, weights:=newWeights))
                           Dim spectrum = DirectCast(PcoaFunctions.PCOA_EIGEN(handle), Object(,))
                           Assert.AreEqual(1.0, CDbl(spectrum(1, 1)), 1.0E-12)
                           Assert.AreEqual(2, fits)

                           PcoaFunctions.SimulatedCallerCell = "B2"
                           Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA(distances))
                           Using cancelled As New CancellationTokenSource()
                               cancelled.Cancel()
                               issued.Last().Signal = issued.Last().Start(cancelled.Token).GetAwaiter().GetResult()
                           End Using
                           Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA(distances))
                           Dim obsolete = issued.Last()
                           PcoaFunctions.RetireWorkbookScope(scope)
                           obsolete.Complete()
                           Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_SUMMARY(handle))
                           Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA(distances))
                           issued.Last().Complete()
                           Dim spill = DirectCast(PcoaFunctions.PCOA(distances), Object(,))
                           Assert.AreEqual(3, spill.GetLength(0))
                           Assert.AreEqual(2, spill.GetLength(1))
                       Finally
                           resumeFit.Set()
                           PcoaFunctions.RetireWorkbookScope(scope)
                           PcoaFunctions.SimulatedScheduler = Nothing
                           PcoaFunctions.SimulatedFitStarting = Nothing
                           PcoaFunctions.SimulatedCallerCell = Nothing
                       End Try
                   End Using
               End Sub)
    End Sub

    <TestMethod>
    Public Sub NativeFitRefreshesEvictedHandleOnFirstRecalculation()
        RunSta(Sub()
                   Console.WriteLine($"PC10 controlled native STA process: {IntPtr.Size * 8}-bit")
                   Const scope = "evicted-fit-refresh"
                   Const foreign = "evicted-fit-foreign"
                   PcoaFunctions.SimulatedCallerScope = scope
                   PcoaFunctions.SimulatedHandleTime = Diagnostics.Stopwatch.GetTimestamp()
                   Dim slots As New Dictionary(Of String, ControlledCalculation)
                   Dim issued As New List(Of ControlledCalculation)
                   Dim publishedTokens As New List(Of Object)
                   Dim fits = 0
                   PcoaFunctions.SimulatedFitStarting = Sub(token) Interlocked.Increment(fits)
                   PcoaFunctions.SimulatedScheduler = Function(id, startFit)
                       Dim slot As ControlledCalculation = Nothing
                       If Not slots.TryGetValue(id, slot) Then
                           slot = New ControlledCalculation(startFit)
                           slots.Add(id, slot)
                           issued.Add(slot)
                       End If
                       Return If(slot.Signal, ExcelError.ExcelErrorNA)
                   End Function
                   Dim distances As Object(,) = {{0.0, 1.0}, {1.0, 0.0}}
                   Try
                       For i = 1 To 17
                           PcoaFunctions.SimulatedCallerCell = "A" & i.ToString(Globalization.CultureInfo.InvariantCulture)
                           Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_FIT(distances))
                           issued.Last().Complete()
                           Dim handle = PcoaFunctions.PCOA_FIT(distances)
                           StringAssert.StartsWith(CStr(handle), "PCOA:")
                           publishedTokens.Add(handle)
                       Next
                       Assert.AreEqual(17, fits)
                       Assert.AreEqual(17, issued.Count)
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_EIGEN(publishedTokens(0)))
                       Assert.IsInstanceOfType(PcoaFunctions.PCOA_EIGEN(publishedTokens(16)), GetType(Object(,)))
                       Assert.AreEqual(17, fits, "Getters do not start a fit.")

                       PcoaFunctions.SimulatedCallerCell = "A1"
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_FIT(distances))
                       Assert.AreEqual(18, issued.Count, "First recalculation must schedule the replacement.")
                       Dim replacement = issued.Last()
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_FIT(distances))
                       Assert.AreEqual(18, issued.Count)
                       replacement.Complete()
                       Dim fresh = PcoaFunctions.PCOA_FIT(distances)
                       StringAssert.StartsWith(CStr(fresh), "PCOA:")
                       Assert.AreNotEqual(publishedTokens(0), fresh)
                       Assert.AreEqual(fresh, PcoaFunctions.PCOA_FIT(distances))
                       Assert.AreEqual(18, fits)
                       Dim spectrum = DirectCast(PcoaFunctions.PCOA_EIGEN(fresh), Object(,))
                       Assert.AreEqual(0.5, CDbl(spectrum(1, 1)), 1.0E-12)
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_EIGEN(publishedTokens(0)))
                       PcoaFunctions.SimulatedCallerScope = foreign
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_EIGEN(fresh))
                       PcoaFunctions.SimulatedCallerScope = scope

                       PcoaFunctions.SimulatedCallerCell = "A2"
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_FIT(distances))
                       Assert.AreEqual(19, issued.Count)
                       Dim cancelledSlot = issued.Last()
                       Using cancelled As New CancellationTokenSource()
                           cancelled.Cancel()
                           Assert.AreEqual(ExcelError.ExcelErrorNA, cancelledSlot.Start(cancelled.Token).GetAwaiter().GetResult())
                       End Using
                       PcoaFunctions.SimulatedCallerCell = "A3"
                       Dim changed As Object(,) = {{0.0, 2.0}, {2.0, 0.0}}
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_FIT(changed))
                       Assert.AreEqual(20, issued.Count)
                       Dim changedSlot = issued.Last()
                       PcoaFunctions.SimulatedCallerCell = "A2"
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_FIT(distances))
                       Assert.AreEqual(21, issued.Count)
                       issued.Last().Complete()
                       Dim recovered = PcoaFunctions.PCOA_FIT(distances)
                       StringAssert.StartsWith(CStr(recovered), "PCOA:")
                       PcoaFunctions.SimulatedCallerCell = "A3"
                       changedSlot.Complete()
                       Dim newer = PcoaFunctions.PCOA_FIT(changed)
                       spectrum = DirectCast(PcoaFunctions.PCOA_EIGEN(newer), Object(,))
                       Assert.AreEqual(2.0, CDbl(spectrum(1, 1)), 1.0E-12)
                       Assert.AreEqual(20, fits)
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_EIGEN(publishedTokens(1)))
                       Assert.AreEqual(20, fits)

                       PcoaFunctions.SimulatedHandleTime += 30L * 60L * Diagnostics.Stopwatch.Frequency
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_EIGEN(newer))
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_FIT(changed))
                       Assert.AreEqual(22, issued.Count)
                       Dim closing = issued.Last()
                       PcoaFunctions.RetireWorkbookScope(scope)
                       closing.Complete()
                       Assert.AreEqual(ExcelError.ExcelErrorNA, closing.Signal)
                       Assert.AreEqual(ExcelError.ExcelErrorNA, PcoaFunctions.PCOA_EIGEN(recovered))
                       Assert.AreEqual(20, fits)
                   Finally
                       PcoaFunctions.RetireWorkbookScope(scope)
                       PcoaFunctions.RetireWorkbookScope(foreign)
                   End Try
               End Sub)
    End Sub

    Private NotInheritable Class ControlledCalculation
        Friend ReadOnly Start As Func(Of CancellationToken, Task(Of Object))
        Friend Property Signal As Object
        Friend Sub New(start As Func(Of CancellationToken, Task(Of Object)))
            Me.Start = start
        End Sub
        Friend Sub Complete()
            Signal = Start(CancellationToken.None).GetAwaiter().GetResult()
        End Sub
    End Class

    <TestMethod>
    Public Sub NativeGettersPropagateRefBeforeLookup()
        RunSta(Sub()
                   Const scope As String = "native-getter-errors"
                   PcoaFunctions.SimulatedCallerScope = scope
                   PcoaFunctions.SimulatedScheduler = Function(id, startFit) startFit(CancellationToken.None).GetAwaiter().GetResult()
                   PcoaFunctions.SimulatedHandleTime = Diagnostics.Stopwatch.GetTimestamp()
                   Try
                       Dim getters As Func(Of Object, Object)() = {
                           AddressOf PcoaFunctions.PCOA_SUMMARY,
                           Function(value) PcoaFunctions.PCOA_EIGEN(value),
                           Function(value) PcoaFunctions.PCOA_SCORES(value),
                           Function(value) PcoaFunctions.PCOA_MATRIX(value, "fitted"),
                           AddressOf PcoaFunctions.PCOA_PAIRS,
                           Function(value) PcoaFunctions.PCOA_VECTORS(value)}
                       For Each getter In getters
                           Assert.AreEqual(ExcelError.ExcelErrorRef, getter(ExcelError.ExcelErrorRef))
                           Assert.AreEqual(ExcelError.ExcelErrorNA, getter("PCOA:00000000000000000000000000000000"))
                       Next
                       Dim distances As Object(,) = {{0.0, 1.0}, {1.0, 0.0}}
                       Dim handle = PcoaFunctions.PCOA_FIT(distances)
                       StringAssert.StartsWith(CStr(handle), "PCOA:")
                       PcoaFunctions.SimulatedCallerScope = "native-getter-foreign"
                       For Each getter In getters
                           Assert.AreEqual(ExcelError.ExcelErrorNA, getter(handle))
                       Next
                       PcoaFunctions.SimulatedCallerScope = scope
                       PcoaFunctions.SimulatedHandleTime += 30L * 60L * Diagnostics.Stopwatch.Frequency
                       For Each getter In getters
                           Assert.AreEqual(ExcelError.ExcelErrorNA, getter(handle))
                       Next
                   Finally
                       PcoaFunctions.RetireWorkbookScope(scope)
                   End Try
               End Sub)
    End Sub

    <TestMethod>
    Public Sub NativeAdmissionPreflightsReferencesAndSpillBudgets()
        RunSta(Sub()
                   Const scope As String = "native-reference-admission"
                   PcoaFunctions.SimulatedCallerScope = scope
                   PcoaFunctions.SimulatedScheduler = Function(id, startFit) startFit(CancellationToken.None).GetAwaiter().GetResult()
                   Dim reads = 0, fits = 0
                   Dim sheet As New IntPtr(37)
                   Dim square As New ExcelReference(19, 20, 0, 1, sheet)
                   Dim ids As New ExcelReference(19, 20, 2, 2, sheet)
                   Dim weights As New ExcelReference(19, 20, 3, 3, sheet)
                   PcoaFunctions.SimulatedFitStarting = Sub(token) Interlocked.Increment(fits)
                   PcoaFunctions.SimulatedReferenceReader = Function(reference)
                       reads += 1
                       Select Case reference.ColumnFirst
                           Case 0 : Return New Object(,) {{0.0, 1.0}, {1.0, 0.0}}
                           Case 2 : Return New Object(,) {{"A"}, {"a"}}
                           Case 3 : Return New Object(,) {{1.0}, {2.0}}
                           Case Else : Return New Object(,) {{0.0, 0.0}, {4.0, 0.0}, {0.0, 3.0}, {4.0, 3.0}}
                       End Select
                   End Function
                   Try
                       PcoaFunctions.SimulatedInputLimit = 3
                       Assert.AreEqual(ExcelError.ExcelErrorNum, PcoaFunctions.PCOA_FIT(square))
                       PcoaFunctions.SimulatedInputLimit = 7
                       Assert.AreEqual(ExcelError.ExcelErrorNum, PcoaFunctions.PCOA_FIT(square, labels:=ids, weights:=weights))
                       Assert.AreEqual(0, reads)
                       Assert.AreEqual(0, fits)
                       PcoaFunctions.SimulatedInputLimit = 8
                       Dim handle = PcoaFunctions.PCOA_FIT(square, labels:=ids, weights:=weights)
                       StringAssert.StartsWith(CStr(handle), "PCOA:")
                       Assert.AreEqual(3, reads)
                       Assert.AreEqual(1, fits)
                       For Each spillCase In New Tuple(Of Integer, Func(Of Object))() {
                           Tuple.Create(12, CType(Function() PcoaFunctions.PCOA_PAIRS(handle), Func(Of Object))),
                           Tuple.Create(9, CType(Function() PcoaFunctions.PCOA_MATRIX(handle, "fitted"), Func(Of Object))),
                           Tuple.Create(4, CType(Function() PcoaFunctions.PCOA_MATRIX(handle, "fitted", False), Func(Of Object))),
                           Tuple.Create(6, CType(Function() PcoaFunctions.PCOA_VECTORS(handle, New Object(,) {{0.0}, {1.0}}, False), Func(Of Object)))}
                           PcoaFunctions.SimulatedOutputLimit = spillCase.Item1 - 1
                           Assert.AreEqual(ExcelError.ExcelErrorNum, spillCase.Item2.Invoke())
                           PcoaFunctions.SimulatedOutputLimit = spillCase.Item1
                           Assert.AreEqual(spillCase.Item1, DirectCast(spillCase.Item2.Invoke(), Object(,)).Length)
                       Next
                       PcoaFunctions.SimulatedCallerCell = "C3"
                       PcoaFunctions.SimulatedInputLimit = 6
                       PcoaFunctions.SimulatedOutputLimit = 5
                       Assert.AreEqual(ExcelError.ExcelErrorNum, PcoaFunctions.PCOA(square, labels:=weights, weights:=weights))
                       PcoaFunctions.SimulatedOutputLimit = 6
                       Dim spill = DirectCast(PcoaFunctions.PCOA(square, labels:=weights, weights:=weights), Object(,))
                       Assert.AreEqual(1.0, spill(1, 0))
                       Assert.AreEqual(2.0, spill(2, 0))

                       PcoaFunctions.SimulatedCallerCell = "H2"
                       PcoaFunctions.SimulatedInputLimit = 8
                       PcoaFunctions.SimulatedOutputLimit = 15
                       Dim raw As New ExcelReference(19, 22, 4, 5, sheet)
                       Dim rawSpill = DirectCast(PcoaFunctions.PCOA(raw, "raw"), Object(,))
                       CollectionAssert.AreEqual(New Object() {1, 2, 3, 4},
                                                 Enumerable.Range(1, 4).Select(Function(i) rawSpill(i, 0)).ToArray())
                   Finally
                       PcoaFunctions.RetireWorkbookScope(scope)
                   End Try
               End Sub)
    End Sub

    <TestMethod>
    Public Sub NativeWideListwiseSummaryRetainsEveryOmission()
        RunSta(Sub()
                   Const scope As String = "native-wide-omissions"
                   PcoaFunctions.SimulatedCallerScope = scope
                   PcoaFunctions.SimulatedScheduler = Function(id, startFit) startFit(CancellationToken.None).GetAwaiter().GetResult()
                   Try
                       Dim raw(71, 511) As Object
                       For j = 0 To 511
                           raw(0, j) = 0.0
                           raw(1, j) = If(j = 0, 1.0, 0.0)
                       Next
                       Dim handle = PcoaFunctions.PCOA_FIT(raw, "raw", missing:="listwise")
                       Dim summary = DirectCast(PcoaFunctions.PCOA_SUMMARY(handle), Object(,))
                       Assert.AreEqual(70, Enumerable.Range(1, summary.GetLength(0) - 1).Count(
                           Function(i) CStr(summary(i, 0)).StartsWith("Omitted selection row ", StringComparison.Ordinal)))
                       Assert.AreEqual(72, summary(2, 1))
                       Assert.AreEqual(2, summary(3, 1))
                       Assert.AreEqual(0.5, CDbl(DirectCast(PcoaFunctions.PCOA_EIGEN(handle), Object(,))(1, 1)), 1.0E-12)
                       Assert.AreEqual(1.0, CDbl(DirectCast(PcoaFunctions.PCOA_MATRIX(handle, "original", False), Object(,))(0, 1)), 1.0E-12)
                   Finally
                       PcoaFunctions.RetireWorkbookScope(scope)
                   End Try
               End Sub)
    End Sub

    <TestMethod>
    Public Sub NativeDialogReusesFitAndPublishesLinkedSeriesOnSta()
        RunSta(Sub()
                   Dim original = AppGlobals.app
                   Dim settings = AppGlobals.GetCurrentSettings()
                   Dim inputLimit = settings.WorksheetInputCells
                   Dim outputLimit = settings.WorksheetOutputCells
                   Dim events = Excel2007RefEdit.ManagedWorkbookEvents
                   Dim selectionEvents = Excel2007RefEdit.ManagedSelectionEvents
                   Dim confirmation = StatisticalOutputSession.ManagedOutputConfirmation
                   Dim failure As Runtime.ExceptionServices.ExceptionDispatchInfo = Nothing
                   Using loopContext As New ApplicationContext(), dispatcher As New Control()
                       Dim window = dispatcher.Handle
                       dispatcher.BeginInvoke(New Action(Async Sub()
                           Try
                               Dim book As New AncovaWindowsTests.AncovaWorkbookProbe()
                               AppGlobals.app = book.Application
                               Excel2007RefEdit.ManagedWorkbookEvents = Function(owner, handler) Sub() Return
                               Excel2007RefEdit.ManagedSelectionEvents = Function(owner, handler) Sub() Return
                               StatisticalOutputSession.ManagedOutputConfirmation = Function(kind) False
                               settings.WorksheetInputCells = Nothing
                               settings.WorksheetOutputCells = Nothing
                               Dim rectangle As Double(,) = {{0, 0}, {4, 0}, {0, 3}, {4, 3}}
                               For i = 0 To 3
                                   For j = 0 To 1
                                       book.Values((i + 1, j + 1)) = rectangle(i, j)
                                   Next
                               Next
                               Using dialog As New UiPcoa()
                                   Dim mode = FindControl(Of ComboBox)(dialog, "modeChoice")
                                   Dim input = FindControl(Of Excel2007RefEdit)(dialog, "inputRange")
                                   Dim output = FindControl(Of Excel2007RefEdit)(dialog, "RefEditOutput")
                                   Dim toRange = FindControl(Of RadioButton)(dialog, "optOutputRange")
                                   Dim toSheet = FindControl(Of RadioButton)(dialog, "optWorksheet")
                                   Dim status = FindControl(Of TextBox)(dialog, "statusText")
                                   Dim run = FindControl(Of Button)(dialog, "runButton")
                                   Dim stopButton = FindControl(Of Button)(dialog, "stopButton")
                                   mode.SelectedIndex = CInt(PcoaInputMode.Raw)
                                   input.Address = "'Trials'' data'!A1:B4"
                                   Assert.IsTrue(toSheet.Checked)
                                   Assert.IsFalse(output.Enabled)
                                   toRange.Checked = True
                                   Assert.IsTrue(output.Enabled)
                                   Assert.IsFalse(toSheet.Checked)
                                   output.Address = "'Trials'' data'!A1"
                                   For Each name In {"screeBox", "cumulativeBox", "shepardBox"}
                                       FindControl(Of CheckBox)(dialog, name).Checked = True
                                   Next
                                   Dim fits = 0
                                   dialog.BeforeFitEvaluation = Sub(token) Interlocked.Increment(fits)
                                   settings.WorksheetInputCells = 7
                                   Await dialog.Execute(True)
                                   Assert.AreEqual(0, fits, status.Text)
                                   Assert.AreEqual(0, book.Mutations)
                                   settings.WorksheetInputCells = 8
                                   Await dialog.Execute(True)
                                   Assert.AreEqual(1, fits, status.Text)
                                   Assert.AreEqual("&Write results", run.Text, status.Text)
                                   Assert.AreEqual(0, book.Mutations)

                                   Await dialog.Execute(False)
                                   Assert.AreEqual(0, book.Mutations, status.Text)
                                   Assert.AreEqual(1, fits)
                                   output.Address = "'Trials'' data'!G1"
                                   Dim fixture As New SpreadsheetRangeData With {.RowCount = 4, .ColumnCount = 2}
                                   For i = 0 To 3
                                       fixture.Rows.Add(New List(Of SpreadsheetCellValue) From {
                                           SpreadsheetCellValue.NumberCell(rectangle(i, 0)), SpreadsheetCellValue.NumberCell(rectangle(i, 1))})
                                   Next
                                   Dim options As New PcoaAnalysisOptions With {.Mode = PcoaInputMode.Raw, .ShowScree = True,
                                       .ShowCumulative = True, .ShowShepard = True}
                                   Dim expected = PcoaReport.Create(PcoaApplicationService.Fit(fixture, options), options)
                                   Dim testDrawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
                                   Dim exact = AncovaChartExcel.Prepare(expected, testDrawings).Artifacts.OfType(Of OutputTableArtifact)().
                                       Sum(Function(table) CLng(table.RowCount) * table.ColumnCount)
                                   settings.WorksheetOutputCells = exact - 1
                                   Await dialog.Execute(False)
                                   Assert.AreEqual(0, book.Mutations, status.Text)
                                   Assert.AreEqual(1, fits)

                                   settings.WorksheetOutputCells = exact
                                   Await dialog.Execute(False)
                                   Assert.AreEqual(1, fits, status.Text)
                                   Assert.AreEqual(4, book.Charts.Count, status.Text)
                                   Dim mapX = book.LinkedValues(0, 0, False)
                                   Dim mapY = book.LinkedValues(0, 0, True)
                                   Assert.AreEqual(4, mapX.Length)
                                   Assert.AreEqual(4, mapY.Length)
                                   For i = 0 To 3
                                       Assert.AreEqual(2.0, Math.Abs(mapX(i)), 1.0E-12)
                                       Assert.AreEqual(1.5, Math.Abs(mapY(i)), 1.0E-12)
                                   Next
                                   Dim scree = book.LinkedValues(1, 0, True)
                                   Assert.AreEqual(16.0, scree(0), 1.0E-10)
                                   Assert.AreEqual(9.0, scree(1), 1.0E-10)
                                   Assert.AreEqual(1.0, book.LinkedValues(2, 0, True).Last(), 1.0E-10)
                                   CollectionAssert.AreEqual(book.LinkedValues(3, 1, False), book.LinkedValues(3, 1, True))
                                   Assert.AreEqual(5.0, book.LinkedValues(3, 1, True).Last(), 1.0E-10)
                                   Assert.AreEqual(1, book.AccessThreads.Count)

                                   Dim starts As New TaskCompletionSource(Of Boolean)(TaskCreationOptions.RunContinuationsAsynchronously)
                                   dialog.BeforeFitEvaluation = Sub(token)
                                       Interlocked.Increment(fits)
                                       starts.TrySetResult(True)
                                       token.WaitHandle.WaitOne()
                                       token.ThrowIfCancellationRequested()
                                   End Sub
                                   Dim writes = book.Mutations
                                   input.Address = "'Trials'' data'!A1:B3"
                                   Await dialog.Execute(False)
                                   Assert.AreEqual(writes, book.Mutations, status.Text)
                                   Assert.AreEqual("&Run", run.Text, status.Text)

                                   Dim awaiting = dialog.Execute(False)
                                   Dim progressed = Await Task.WhenAny(starts.Task, awaiting, Task.Delay(TimeSpan.FromSeconds(5)))
                                   Assert.AreSame(starts.Task, progressed, status.Text)
                                   toSheet.Checked = True
                                   Assert.IsFalse(output.Enabled)
                                   Await awaiting
                                   Assert.AreEqual(writes, book.Mutations)
                                   StringAssert.Contains(status.Text, "cancelled")
                                   dialog.BeforeFitEvaluation = Sub(token) Interlocked.Increment(fits)
                                   Await dialog.Execute(True)
                                   Assert.AreEqual(3, fits, status.Text)
                                   Assert.AreEqual(writes, book.Mutations)

                                   Dim anotherBook As New AncovaWindowsTests.AncovaWorkbookProbe()
                                   input.ExcelConnector = anotherBook.Application
                                   Await dialog.Execute(False)
                                   Assert.AreEqual("&Run", run.Text, status.Text)
                                   Assert.AreEqual(writes, book.Mutations)
                                   Assert.AreEqual(0, anotherBook.Mutations)

                                   input.Address = ""
                                   input.ExcelConnector = book.Application
                                   input.Address = "'Trials'' data'!A1:B3"
                                   Dim closing As New TaskCompletionSource(Of Boolean)(TaskCreationOptions.RunContinuationsAsynchronously)
                                   dialog.BeforeFitEvaluation = Sub(token)
                                       Interlocked.Increment(fits)
                                       closing.TrySetResult(True)
                                       token.WaitHandle.WaitOne()
                                       token.ThrowIfCancellationRequested()
                                   End Sub
                                   Dim unfinished = dialog.Execute(False)
                                   Assert.AreSame(closing.Task, Await Task.WhenAny(closing.Task, unfinished, Task.Delay(TimeSpan.FromSeconds(5))), status.Text)
                                   dialog.Dispose()
                                   Await unfinished
                                   Assert.AreEqual(4, fits)
                                   Assert.AreEqual(writes, book.Mutations)
                                   Console.WriteLine($"PCoA controlled STA testhost: {IntPtr.Size * 8}-bit")
                               End Using

                               ' A disabled range must not be resolved when writing a new sheet or workbook.
                               settings.WorksheetInputCells = Nothing
                               settings.WorksheetOutputCells = Nothing
                               Using dialog As New UiPcoa()
                                   Dim status = FindControl(Of TextBox)(dialog, "statusText")
                                   Dim run = FindControl(Of Button)(dialog, "runButton")
                                   Dim fits = 0
                                   dialog.BeforeFitEvaluation = Sub(token) Interlocked.Increment(fits)
                                   FindControl(Of ComboBox)(dialog, "modeChoice").SelectedIndex = CInt(PcoaInputMode.Raw)
                                   dialog.inputRange.Address = "'Trials'' data'!A1:B4"
                                   dialog.RefEditOutput.Address = "invalid!"
                                   Dim writes = book.Mutations
                                   Assert.AreEqual(0, book.Created.Count)
                                   Await dialog.Execute(False)
                                   Assert.AreEqual(1, book.Created.Count, status.Text)
                                   Assert.AreEqual(1, book.Created(0).Charts.Count, status.Text)
                                   Dim firstSheet = DirectCast(book.Application.Worksheets.Item("Output 1"), Microsoft.Office.Interop.Excel.Worksheet)
                                   Assert.AreSame(book.Application.ActiveWorkbook, firstSheet.Parent)

                                   dialog.optWorkbook.Checked = True
                                   Assert.IsFalse(dialog.optWorksheet.Checked)
                                   Assert.IsFalse(dialog.RefEditOutput.Enabled)
                                   Assert.AreEqual("&Write results", run.Text, status.Text)
                                   Await dialog.Execute(False)
                                   Assert.AreEqual(2, book.Created.Count, status.Text)
                                   Assert.AreEqual(1, book.Created(1).Charts.Count, status.Text)
                                   Dim secondSheet = DirectCast(book.Application.Worksheets.Item("Output 2"), Microsoft.Office.Interop.Excel.Worksheet)
                                   Assert.AreNotSame(firstSheet.Parent, secondSheet.Parent)
                                   Assert.AreEqual(writes, book.Mutations)
                                   Assert.AreEqual(1, fits, status.Text)

                                   ' A typed address on a previously blank input must invalidate the retained fit.
                                   dialog.labelRange.Address = "'Trials'' data'!C1:C4"
                                   Await dialog.Execute(False)
                                   Assert.AreEqual("&Run", run.Text, status.Text)
                                   Assert.AreEqual(2, book.Created.Count)
                                   Assert.AreEqual(writes, book.Mutations)
                                   Assert.AreEqual(1, fits)
                               End Using
                           Catch ex As Exception
                               failure = Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(ex)
                           Finally
                               AppGlobals.app = original
                               settings.WorksheetInputCells = inputLimit
                               settings.WorksheetOutputCells = outputLimit
                               Excel2007RefEdit.ManagedWorkbookEvents = events
                               Excel2007RefEdit.ManagedSelectionEvents = selectionEvents
                               StatisticalOutputSession.ManagedOutputConfirmation = confirmation
                               loopContext.ExitThread()
                           End Try
                       End Sub))
                       Application.Run(loopContext)
                   End Using
                   failure?.Throw()
               End Sub, TimeSpan.FromSeconds(45))
    End Sub

    Private Shared Function FindControl(Of T As Control)(form As Form, name As String) As T
        Return DirectCast(form.Controls.Find(name, True).Single(), T)
    End Function

    Private Shared Sub RunSta(action As Action, Optional timeout As TimeSpan = Nothing)
        Dim failure As Runtime.ExceptionServices.ExceptionDispatchInfo = Nothing
        Dim thread As New Thread(Sub()
                                     Try
                                         action()
                                     Catch errorThrown As Exception
                                         failure = Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(errorThrown)
                                     End Try
                                 End Sub)
        thread.IsBackground = True
        thread.SetApartmentState(ApartmentState.STA)
        thread.Start()
        Assert.IsTrue(thread.Join(If(timeout = TimeSpan.Zero, TimeSpan.FromSeconds(15), timeout)))
        failure?.Throw()
    End Sub
End Class
