Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports System.IO
Imports System.Threading
Imports System.Runtime.ExceptionServices
Imports System.Text
Imports System.Runtime.Serialization
Imports System.Windows.Forms
Imports BESHStatNG
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class SampleSizeNativeFrameworkTests
    Public Shared Iterator Function WorksheetCases() As IEnumerable(Of Object())
        For mode As Integer = 0 To 12
            For Each fixture In {"default", "changed"}
                For Each inputChoice As String In {"unset", "1"}
                    For Each output In {"unset", "1", "2", "one-short", "exact", "above"}
                        Yield {mode, fixture, inputChoice, output}
                    Next
                Next
            Next
        Next
    End Function

    <DataTestMethod, DynamicData(NameOf(WorksheetCases), DynamicDataSourceType.Method)>
    Public Sub RibbonCalculateAndSaveEmitExactWorksheetPrefix(mode As Integer, fixture As String, input As String, output As String)
        OnSta(Sub() CheckPublication(mode, fixture, input, output, "approved"))
    End Sub

    <DataTestMethod>
    <DataRow("declined")> <DataRow("workbook-changed")> <DataRow("settings-changed")>
    <DataRow("protected")> <DataRow("write-failure")> <DataRow("notice-failure")> <DataRow("invalid")>
    Public Sub RibbonPublicationFailuresHaveTruthfulEffects(scenario As String)
        OnSta(Sub() CheckPublication(9, "default", "unset", "2", scenario))
    End Sub

    Private Shared Sub CheckPublication(mode As Integer, fixture As String, input As String, output As String, scenario As String)
        Dim callback As String, id As String, choice As Integer = 0
        Select Case mode
            Case 0 : callback = "OnbtmSSlogrankPressed" : id = "btn9_5logrank"
            Case 1, 2 : callback = "OnbtmSScoxPressed" : id = "btn9_6cox" : choice = If(mode = 1, 1, 0)
            Case 3 : callback = "OnbtmSSiccPressed" : id = "btn9_7icc"
            Case 4 : callback = "OnbtmSSblandaltmanPressed" : id = "btn9_8ba"
            Case 5, 6, 7 : callback = "OnbtmIndPropPressed" : id = "btn9_4IndProp" : choice = If(mode = 7, 0, mode - 4)
            Case 8 : callback = "OnbtmSinglePropPressed" : id = "btn9_3SingleProp"
            Case 9 : callback = "OnbtmSampleSizePairedTPressed" : id = "btn9_1PairedT"
            Case Else : callback = "OnbtmSampleSizeUnPairedTPressed" : id = "btn9_2UnPairedT" : choice = If(mode = 12, 0, mode - 9)
        End Select
        Dim host As New RecordingSizingHost(scenario)
        Dim expectedLengths = {10, 8, 8, 7, 6, 11, 12, 11, 5, 5, 7, 10, 7}
        Dim expectedLength = expectedLengths(mode)
        Dim inputCap As Long? = If(input = "1", CType(1L, Long?), Nothing)
        Dim cap As Long? = Nothing
        Select Case output
            Case "1", "2" : cap = Long.Parse(output, CultureInfo.InvariantCulture)
            Case "one-short" : cap = expectedLength - 1
            Case "exact" : cap = expectedLength
            Case "above" : cap = expectedLength + 1
        End Select
        host.Persist(inputCap, cap)
        host.ExpectedInputAtLaunch = inputCap
        host.AtLaunch = True
        Dim form As Ui12SampleSizeTtestSingleProp = Nothing
        Dim ribbon As New Global.BESHStatNG.Ribbon With {
            .SampleSizeHost = host, .PresentSampleSizeForm = Sub(window)
                form = window
                form.StartPosition = FormStartPosition.Manual
                form.Left = -20000
                form.Show()
            End Sub}
        GetType(Global.BESHStatNG.Ribbon).GetMethod(callback).Invoke(ribbon, {Nothing})
        Assert.IsTrue(host.ObservedLaunchOptions)
        host.AtLaunch = False
        Using form
            If form.cbHypothesisType.Items.Count > 0 Then form.cbHypothesisType.SelectedIndex = choice
            Dim method = CType(mode, SampleSizePlanningMethod)
            Dim values = SampleSizePlanningDefaults.Inputs(method)
            Dim ordered = If(mode = 1 OrElse mode = 2, {values(0), values(1), values(3), values(2)}, values)
            Dim widgets = {form.tbMeanDiff, form.tbSD, form.tbKappa, form.tbCustom4}
            For i = 0 To ordered.Length - 1
                widgets(i).Text = ordered(i).ToString("R", CultureInfo.InvariantCulture)
            Next
            Dim alpha = If(fixture = "default", 0.05R, 0.03R)
            form.spinBtnAlpha.Value = CDec(alpha)
            form.spinBtnBeta.Value = 0.2D
            If scenario = "invalid" Then
                form.tbSD.Text = "0"
                form.btCompute.PerformClick()
                Assert.AreEqual("", form.tbOutput.Text)
                form.btnSaveToSheet.PerformClick()
                Assert.AreEqual(0, host.Created)
                Return
            End If
            Dim beforeCalculation = host.Settings()
            Assert.AreEqual(inputCap, beforeCalculation.WorksheetInputCells)
            Assert.AreEqual(cap, beforeCalculation.WorksheetOutputCells)
            form.btCompute.PerformClick()
            Assert.AreEqual(0, host.WorkbookMetadataReads, "The scalar calculation has no worksheet or workbook input.")
            Assert.AreEqual(0, host.Cells.Count)
            Dim request As New SampleSizePlanningRequest(method, alpha, If(mode = 4, Double.NaN, 0.2R), values,
                                                        observationsPerSubject:=If(mode = 3, 2, 0))
            Dim projected = SampleSizePlanningPolicy.Calculate(request).Text
            Assert.AreEqual(projected, form.tbOutput.Text)
            Dim complete = {form.Text}.Concat(form.tbOutput.Lines).ToArray()
            Assert.AreEqual(expectedLength, complete.Length)
            If scenario = "approved" Then
                host.Decline = True
                form.btnSaveToSheet.PerformClick()
                Assert.AreEqual(0, host.Created)
                Assert.AreEqual(0, host.Cells.Count)
                host.Decline = False
            End If
            form.btnSaveToSheet.PerformClick()
            Dim count = CInt(Math.Min(complete.LongLength, cap.GetValueOrDefault(Long.MaxValue)))
            Dim refused = {"declined", "workbook-changed", "settings-changed", "protected"}.Contains(scenario)
            Dim actual = If(refused, 0, If(scenario = "write-failure", 1, count))
            Assert.AreEqual(If(refused, 0, 1), host.Created)
            CollectionAssert.AreEqual(Enumerable.Range(1, actual).Select(Function(row) row & ":1").ToArray(), host.Coordinates.ToArray())
            CollectionAssert.AreEqual(complete.Take(actual).ToArray(), host.Cells.ToArray())
            If scenario = "approved" Then
                Assert.AreEqual(count < complete.Length, host.Note IsNot Nothing)
                Assert.AreEqual(2, host.Previews.Count)
                Assert.AreEqual(host.Previews(0), host.Previews(1))
                StringAssert.Contains(host.Previews(1), $"{count} of {complete.Length} result positions")
                Assert.IsFalse(host.Previews(1).Contains("Input truncated"))
                form.tbOutput.Clear()
                form.tbMeanDiff.Clear()
                form.btCompute.PerformClick()
                Assert.AreEqual("", form.tbOutput.Text)
                form.btnSaveToSheet.PerformClick()
                Assert.AreEqual(1, host.Created)
                Assert.AreEqual(actual, host.Cells.Count)
                Dim key = $"Windows/{id}/{mode}/{fixture}/{input}/{output}"
                Dim runId = Guid.NewGuid().ToString("N")
                Dim receipt = Convert.ToBase64String(Encoding.UTF8.GetBytes(String.Join(ChrW(0), host.Cells)))
                Dim fullReport = Convert.ToBase64String(Encoding.UTF8.GetBytes(String.Join(ChrW(0), complete)))
                Dim preview = Convert.ToBase64String(Encoding.UTF8.GetBytes(host.Previews(1)))
                Console.WriteLine($"worksheet-receipt|{key}|{runId}|{complete.Length}|{actual}|{receipt}")
                Console.WriteLine($"worksheet-context|{key}|{runId}|{input}|{If(cap.HasValue, cap.ToString(), "unset")}|{host.WorkbookMetadataReads}|0|{preview}|{fullReport}")
            End If
        End Using
    End Sub

    Private Shared Sub OnSta(run As System.Action)
        Dim failure As ExceptionDispatchInfo = Nothing
        Dim worker As New Thread(Sub()
                                     Try
                                         CultureInfo.CurrentCulture = CultureInfo.InvariantCulture
                                         run()
                                     Catch ex As Exception
                                         failure = ExceptionDispatchInfo.Capture(ex)
                                     End Try
                                 End Sub)
        worker.SetApartmentState(ApartmentState.STA)
        worker.Start()
        Assert.IsTrue(worker.Join(TimeSpan.FromSeconds(30)))
        If failure IsNot Nothing Then failure.Throw()
    End Sub

    Private NotInheritable Class RecordingSizingHost
        Inherits SampleSizeWorksheetHost

        Private ReadOnly scenario As String
        Private ReadOnly store As BeshStatNgSettingsStore
        Private book As New Object()
        Friend ReadOnly Coordinates As New List(Of String)
        Friend ReadOnly Cells As New List(Of String)
        Friend ReadOnly Previews As New List(Of String)
        Friend AtLaunch As Boolean
        Friend ObservedLaunchOptions As Boolean
        Friend ExpectedInputAtLaunch As Long?
        Friend WorkbookMetadataReads As Integer
        Friend Created As Integer
        Friend Decline As Boolean
        Friend Note As String

        Friend Sub New(kind As String)
            scenario = kind
            Dim folder = Path.Combine(If(Environment.GetEnvironmentVariable("VSTEST_ARTIFACTS_DIRECTORY"), Path.GetTempPath()), "sample-size-settings", Guid.NewGuid().ToString("N"))
            Directory.CreateDirectory(folder)
            store = New BeshStatNgSettingsStore(folder)
        End Sub

        Friend Sub Persist(input As Long?, output As Long?)
            store.Save(New BeshStatNgSettings With {.WorksheetInputCells = input, .WorksheetOutputCells = output})
            Assert.AreEqual(input, Settings().WorksheetInputCells)
            Assert.AreEqual(output, Settings().WorksheetOutputCells)
        End Sub
        Friend Overrides ReadOnly Property DecimalSeparator As String = "."
        Friend Overrides ReadOnly Property ThousandsSeparator As String = ","
        Friend Overrides Function Settings() As BeshStatNgSettings
            Dim observed = store.Load()
            If AtLaunch Then
                Assert.AreEqual(ExpectedInputAtLaunch, observed.WorksheetInputCells)
                ObservedLaunchOptions = True
            End If
            Return observed
        End Function
        Friend Overrides Function ActiveWorkbook() As Object
            WorkbookMetadataReads += 1
            Return book
        End Function
        Friend Overrides Function CanCreateSheet(candidate As Object) As Boolean
            Return scenario <> "protected" AndAlso Object.ReferenceEquals(candidate, book)
        End Function
        Friend Overrides Function CreateSheet(candidate As Object) As Object
            Assert.IsTrue(Object.ReferenceEquals(candidate, book))
            Created += 1
            Return Me
        End Function
        Friend Overrides Sub WriteLiteral(sheet As Object, row As Integer, column As Integer, value As String)
            Assert.AreSame(Me, sheet)
            If scenario = "write-failure" AndAlso row = 2 Then Throw New IOException("controlled worksheet failure")
            Coordinates.Add($"{row}:{column}")
            Cells.Add(value)
        End Sub
        Friend Overrides Function MarkOutput(sheet As Object, message As String) As Boolean
            Assert.AreSame(Me, sheet)
            Note = message
            Return True
        End Function
        Friend Overrides Function Confirm(owner As Form, message As String) As Boolean
            Assert.AreEqual(0, Created)
            Previews.Add(message)
            If scenario = "workbook-changed" Then book = New Object()
            If scenario = "settings-changed" Then Persist(1L, 3L)
            Return Not Decline AndAlso scenario <> "declined"
        End Function
        Friend Overrides Sub Notify(owner As Form, message As String, title As String, icon As MessageBoxIcon)
            If scenario = "notice-failure" Then Throw New IOException("controlled notification failure")
        End Sub
    End Class

    Public Shared Iterator Function Variants() As IEnumerable(Of Object())
        For Each method As SampleSizePlanningMethod In [Enum].GetValues(GetType(SampleSizePlanningMethod))
            For Each culture In {"", "en-US", "sk-SK"}
                Yield {CInt(method), culture}
            Next
        Next
    End Function

    <DataTestMethod, DynamicData(NameOf(Variants), DynamicDataSourceType.Method)>
    Public Sub ActualNativeRunAppendsTwiceWithExactLegacyParagraphs(methodValue As Integer, culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Dim controls As New List(Of Control)
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim method = CType(methodValue, SampleSizePlanningMethod)
            Dim values = SampleSizePlanningDefaults.Inputs(method)
            ' Only the Excel-dependent constructor is bypassed. The shipping Run method and real controls execute.
            Dim form = DirectCast(FormatterServices.GetUninitializedObject(GetType(Ui12SampleSizeTtestSingleProp)), Ui12SampleSizeTtestSingleProp)
            Dim textboxes = Enumerable.Range(0, 4).Select(Function(i) New TextBox With {.Text = ""}).ToArray()
            Dim names = {"tbMeanDiff", "tbSD", "tbKappa", "tbCustom4"}
            Dim effective = DirectCast(values.Clone(), Double())
            If method = SampleSizePlanningMethod.CoxEventCountBinaryCovariate OrElse method = SampleSizePlanningMethod.CoxEventCountContinuousCovariate Then
                effective = {values(0), values(1), values(3), values(2)}
            End If
            For i = 0 To textboxes.Length - 1
                If i < effective.Length Then textboxes(i).Text = effective(i).ToString("R", CultureInfo.CurrentCulture)
                Assign(form, names(i), textboxes(i))
                controls.Add(textboxes(i))
            Next
            Dim alpha As New NumericUpDown With {.DecimalPlaces = 3, .Minimum = 0.001D, .Maximum = 0.999D, .Value = 0.05D}
            Dim beta As New NumericUpDown With {.DecimalPlaces = 3, .Minimum = 0.001D, .Maximum = 0.999D, .Value = 0.2D}
            Dim output As New TextBox With {.Multiline = True}
            Dim choice As New ComboBox
            Dim selected = If(method.ToString().StartsWith("NonInferiority", StringComparison.Ordinal), "Noninferiority",
                If(method.ToString().StartsWith("Equivalence", StringComparison.Ordinal), "Equivalence",
                If(method = SampleSizePlanningMethod.CoxEventCountContinuousCovariate, "Continuous Covariate", "Superiority")))
            choice.Items.Add(selected)
            choice.SelectedIndex = 0
            Assign(form, "spinBtnAlpha", alpha)
            Assign(form, "spinBtnBeta", beta)
            Assign(form, "tbOutput", output)
            Assign(form, "cbHypothesisType", choice)
            controls.AddRange({alpha, beta, output, choice})
            Dim owner = SampleSizePlanningDescriptions.Describe(method).Family
            Dim runName As String
            Select Case owner
                Case SampleSizeFamily.PairedT : runName = "RunPTtest"
                Case SampleSizeFamily.UnpairedT : runName = "RunUPTtest"
                Case SampleSizeFamily.SingleProportion : runName = "RunSingleProp"
                Case SampleSizeFamily.IndependentProportions : runName = "RunIndependentProp"
                Case SampleSizeFamily.LogRank : runName = "RunLogRank"
                Case SampleSizeFamily.Cox : runName = "RunCox"
                Case SampleSizeFamily.Icc : runName = "RunICC"
                Case Else : runName = "RunBlandAltman"
            End Select
            Dim request As New SampleSizePlanningRequest(method, 0.05, If(method = SampleSizePlanningMethod.BlandAltmanLoASampleSize, Double.NaN, 0.2), values,
                observationsPerSubject:=If(method = SampleSizePlanningMethod.IccHypothesisTestSampleSize, 2, 0))
            Dim expected = SampleSizePlanningPolicy.Calculate(request).Text
            Dim run = GetType(Ui12SampleSizeTtestSingleProp).GetMethod(runName, BindingFlags.Instance Or BindingFlags.NonPublic)
            run.Invoke(form, Nothing)
            Assert.AreEqual(expected, output.Text)
            run.Invoke(form, Nothing)
            Assert.AreEqual(expected & expected, output.Text)
            Dim writes As New List(Of String)
            Ui12SampleSizeTtestSingleProp.SavePlanningLines("Native planning", output.Lines,
                Sub() writes.Add("new worksheet"),
                Sub(row, column, value) writes.Add(row.ToString(CultureInfo.InvariantCulture) & "/" & column.ToString(CultureInfo.InvariantCulture) & "=" & value))
            Assert.AreEqual("new worksheet", writes(0))
            Assert.AreEqual("1/1=Native planning", writes(1))
            CollectionAssert.AreEqual(output.Lines, writes.Skip(2).Select(Function(value) value.Substring(value.IndexOf("="c) + 1)).ToArray())
            writes.Clear()
            Ui12SampleSizeTtestSingleProp.SavePlanningLines("Native planning", output.Lines,
                Sub() writes.Add("new worksheet"), Sub(row, column, value) writes.Add(row & "/" & column & "=" & value), 2)
            CollectionAssert.AreEqual({"new worksheet", "1/1=Native planning", "2/1=" & output.Lines(0)}, writes)
            writes.Clear()
            Ui12SampleSizeTtestSingleProp.SavePlanningLines("Native planning", output.Lines,
                Sub() writes.Add("new worksheet"), Sub(row, column, value) writes.Add(row & "/" & column & "=" & value), 2,
                Function()
                    Assert.AreEqual(0, writes.Count)
                    Return False
                End Function)
            Assert.AreEqual(0, writes.Count, "Declining the preview must precede workbook mutation.")
        Finally
            For Each control In controls
                control.Dispose()
            Next
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    Private Shared Sub Assign(form As Ui12SampleSizeTtestSingleProp, name As String, value As Object)
        GetType(Ui12SampleSizeTtestSingleProp).GetProperty(name, BindingFlags.Instance Or BindingFlags.NonPublic Or BindingFlags.Public).SetValue(form, value)
    End Sub
End Class
