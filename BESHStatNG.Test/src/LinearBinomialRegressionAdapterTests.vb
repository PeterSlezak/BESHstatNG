Option Explicit On
Option Strict On
Imports BESHStatNG.Core.WorksheetCompatibility
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Windows.Forms
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.regression, BESHStatNG.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports Udfs = BESHStatNG.WorksheetFunctions

<TestClass>
Public Class LinearBinomialRegressionAdapterTests
    <TestMethod>
    Public Sub NativeLongSelectionTextRefusesPartialPublicationAndRetries()
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Linear Model", CInt(HelpTopic.MultipleLinearRegressionLM))
                Dim names = {"Y"}.Concat(Enumerable.Range(1, 8).Select(Function(i) "X" & i.ToString() & New String("a"c, 148))).ToArray()
                form.lbY.Items.Add("Y")
                For i = 1 To 8
                    form.lbSelectedVariables.Items.Add(names(i))
                    form.lbSelectedVariables.SetSelected(i - 1, True)
                Next
                GetType(UiGLM).GetMethod("btAddEffect_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
                    Invoke(form, {form.btAddEffect, Global.System.EventArgs.Empty})
                Dim cells(16, 8) As Object
                For j = 0 To 8
                    cells(0, j) = names(j)
                    For i = 0 To 15
                        Dim bits = i And If(j = 0, 15, j)
                        Dim sign = 1 - 2 * ((bits Xor (bits >> 1) Xor (bits >> 2) Xor (bits >> 3)) And 1)
                        cells(i + 1, j) = sign + If(j = 0, 100, 0)
                    Next
                Next
                Dim input As New glmData
                Dim importer As New WindowsImportOperation(1, Function(index) CoreDataTable.FromObjectMatrix(cells, names), Nothing)
                importer.ImportInto(0, input)
                form.ckModelSelection.Checked = True
                form.ckSelectionTriples.Checked = True
                Dim weights = Array.Empty(Of String)()
                Dim book = form.FitLmWorkbook(input, form.CaptureLmOptions(weights), Array.Empty(Of Integer)(), weights)(False, False)
                Dim lm = book.ReportSheets.Single(Function(sheet) sheet.Name = "LM")
                Dim limited As Long? = 80, requested As Long, retained As Long, omitted As String = Nothing
                Assert.ThrowsException(Of RegressionSelectionOutputLimitException)(
                    Sub() DeferredWorksheetWorkbook.PlanSheetValues(lm, limited, requested, retained, omitted))
                Assert.AreEqual(0L, retained)
                Dim writes As New List(Of OutputBlockPlacement)
                Dim previous = AppGlobals.gSettings
                Try
                    AppGlobals.gSettings = New BeshStatNgSettings With {.WorksheetOutputCells = 80L}
                    Dim recorder As New DeferredRegressionPublication With {
                        .Confirm = Function(notice) False, .CurrentOutputLimit = Function() AppGlobals.GetCurrentSettings().WorksheetOutputCells,
                        .Write = Sub(sheet, entry) writes.Add(entry)}
                    Using session As New WorksheetReportSession()
                        session.BeginDetachedWorkbook(AddressOf importer.Verify)
                        session.CompleteWorkbook(book, importer)
                        Assert.ThrowsException(Of RegressionSelectionOutputLimitException)(Sub() session.PublishWorkbook(form, recorder))
                        Assert.AreEqual(0, writes.Count)
                        AppGlobals.gSettings.WorksheetOutputCells = Nothing
                        recorder.Write = Sub(sheet, entry)
                                             If sheet = "LM" Then writes.Add(entry)
                                         End Sub
                        session.PublishWorkbook(form, recorder)
                    End Using
                Finally
                    AppGlobals.gSettings = previous
                End Try
                Dim summary = DirectCast(writes.First().Artifact, OutputTableArtifact).Model.Values
                Dim following = writes.Single(Function(item) Equals(DirectCast(item.Artifact, OutputTableArtifact).Model.Values(0, 0),
                    RegressionSelectionReport.ContinuationTitle))
                Dim detail = DirectCast(following.Artifact, OutputTableArtifact).Model.Values
                Dim expected = Enumerable.Range(1, 8).SelectMany(Function(i) Enumerable.Range(i + 1, 8 - i).
                    Select(Function(j) names(i) & ":" & names(j))).Concat(
                    Enumerable.Range(1, 8).SelectMany(Function(i) Enumerable.Range(i + 1, 8 - i).
                        SelectMany(Function(j) Enumerable.Range(j + 1, 8 - j).Select(Function(k) names(i) & ":" & names(j) & ":" & names(k)))))
                For Each field In {"Generated candidates", "Upper terms"}
                    Dim row = Enumerable.Range(0, summary.GetLength(0)).Single(Function(i) Equals(summary(i, 0), field))
                    Dim extra = Enumerable.Range(2, detail.GetLength(0) - 2).Where(Function(i) CInt(detail(i, 1)) = row + 1 AndAlso CInt(detail(i, 2)) = 2).
                        OrderBy(Function(i) CInt(detail(i, 3))).Select(Function(i) CStr(detail(i, 4)))
                    Dim actual = CStr(summary(row, 1)) & String.Concat(extra)
                    Assert.AreEqual(If(field = "Upper terms", 35213, 33989), actual.Length)
                    Assert.AreEqual(String.Join(" + ", If(field = "Upper terms", names.Skip(1).Concat(expected), expected)), actual)
                Next
                Assert.IsTrue(following.Bounds.StartRow > writes.First().Bounds.EndRow)
                Dim attempts = Enumerable.Range(0, summary.GetLength(0)).Single(Function(i) Equals(summary(i, 0), "Fit attempts"))
                Assert.AreEqual(9, CInt(summary(attempts, 1)))
            End Using
        End Sub)
    End Sub
    <TestMethod>
    Public Sub NativeGeneratedTieUsesAuthoredMainOrder()
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Linear Model", CInt(HelpTopic.MultipleLinearRegressionLM))
                Dim names = {"Y", "Z", "A", "B"}
                form.lbY.Items.Add("Y")
                For i = 1 To 3
                    form.lbSelectedVariables.Items.Add(names(i))
                    form.lbSelectedVariables.SetSelected(i - 1, True)
                Next
                GetType(UiGLM).GetMethod("btAddEffect_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
                    Invoke(form, {form.btAddEffect, Global.System.EventArgs.Empty})
                Dim cells(48, 3) As Object
                For j = 0 To 3
                    cells(0, j) = names(j)
                Next
                For i = 0 To 7
                    Dim a = If((i And 1) = 0, 1, -1), d = If((i And 2) = 0, 1, -1), z = If((i And 4) = 0, 1, -1)
                    For j = 0 To 5
                        Dim b = If(j = 5, -z, z), row = 1 + 6 * i + j
                        cells(row, 0) = 100 + 5 * a * z + 5 * a * b + 10 * d
                        cells(row, 1) = z : cells(row, 2) = a : cells(row, 3) = b
                    Next
                Next
                Dim input As New glmData
                Dim importer As New WindowsImportOperation(1, Function(index) CoreDataTable.FromObjectMatrix(cells, names), Nothing)
                importer.ImportInto(0, input)
                form.ckModelSelection.Checked = True
                form.ckSelectionPairs.Checked = True
                form.ckSelectionBlock.Checked = True
                form.ckResidualsLM.Checked = True
                form.cbSelectionCriterion.SelectedItem = "Custom penalty"
                form.numSelectionPenalty.Value = 5D
                Dim weights = Array.Empty(Of String)()
                Dim book = form.FitLmWorkbook(input, form.CaptureLmOptions(weights), Array.Empty(Of Integer)(), weights)(False, False)
                Dim report = NativeSelectionValues(book, "LM")
                CollectionAssert.Contains(report, "1 + Z + A + A:Z")
                CollectionAssert.Contains(report, "Z + A + A:Z")
                Assert.AreEqual(1, report.Count(Function(cell) Equals(cell, "Add block")))
                Assert.IsTrue(report.OfType(Of Double)().Any(Function(value) Math.Abs(value + 7.8519684155R) < 1.0E-9R))
                Dim fitted = book.ReportSheets.Single(Function(sheet) sheet.Name = "Data").Blocks.
                    Select(Function(block) block.Model.Values).Single(Function(values) Equals(values(0, 0), "Fitted"))
                Assert.AreEqual(325.0R / 3, CDbl(fitted(6, 0)), 1.0E-9R)
            End Using
        End Sub)
    End Sub
    <TestMethod>
    Public Sub InvalidAutomaticScopeRetainsNativeProtectAndStart()
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Linear Model", CInt(HelpTopic.MultipleLinearRegressionLM))
                form.lbY.Items.Add("Y")
                For i = 1 To 24
                    form.lbSelectedVariables.Items.Add("X" & i.ToString())
                    form.lbSelectedVariables.SetSelected(i - 1, True)
                Next
                Dim flags = Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic
                GetType(UiGLM).GetMethod("btAddEffect_Click", flags).Invoke(form, {form.btAddEffect, Global.System.EventArgs.Empty})
                Dim manual = form.lbSelectedEffectsList.Items.Cast(Of String)().ToArray()
                form.ckModelSelection.Checked = True
                form.ckSelectionPairs.Checked = True
                form.ckSelectionCustomStart.Checked = True
                Dim pick = Sub(caption As String, column As Integer)
                               form.gridSelection.Rows.Cast(Of DataGridViewRow)().Single(Function(row) Equals(row.Cells(0).Value, caption)).
                                   Cells(column).Value = True
                           End Sub
                For Each caption In {"X1", "X2", "X1:X2"}
                    pick(caption, 1)
                Next
                For Each caption In {"X3", "X1:X3"}
                    pick(caption, 2)
                Next
                Dim capture = GetType(UiGLM).GetMethod("CaptureSelectionOptions", flags)
                Dim saved = DirectCast(capture.Invoke(form, Nothing), StepwiseOptions)
                Assert.AreEqual(3, saved.Forced.Count)
                Assert.AreEqual(5, saved.Start.Count)
                form.ckSelectionTriples.Checked = True
                StringAssert.Contains(form.txtSelectionPreview.Text, "2,048")
                Assert.IsFalse(form.gridSelection.Enabled)
                Dim weights = Array.Empty(Of String)()
                Assert.ThrowsException(Of ArgumentException)(
                    Sub() form.FitLmWorkbook(Nothing, form.CaptureLmOptions(weights), Array.Empty(Of Integer)(), weights))
                For i = 1 To 2
                    Dim refusal = Assert.ThrowsException(Of Reflection.TargetInvocationException)(Sub() capture.Invoke(form, Nothing))
                    Assert.IsInstanceOfType(refusal.InnerException, GetType(ArgumentException))
                    form.TabControl1.SelectedTab = form.TabPageBuildModel
                    form.TabControl1.SelectedTab = form.TabPageSelection
                Next
                form.ckSelectionTriples.Checked = False
                Dim restored = DirectCast(capture.Invoke(form, Nothing), StepwiseOptions)
                CollectionAssert.AreEqual(saved.Forced.ToArray(), restored.Forced.ToArray())
                CollectionAssert.AreEqual(saved.Start.ToArray(), restored.Start.ToArray())
                CollectionAssert.AreEqual(manual, form.lbSelectedEffectsList.Items.Cast(Of String)().ToArray())
                form.listSelectionPool.SetItemChecked(2, False)
                StringAssert.Contains(form.txtSelectionPreview.Text, "Removed terms")
                form.listSelectionPool.SetItemChecked(2, True)
                restored = DirectCast(capture.Invoke(form, Nothing), StepwiseOptions)
                Assert.AreEqual(4, restored.Start.Count)
                form.ckSelectionCustomStart.Checked = False
                form.ckSelectionTriples.Checked = True
                form.ckSelectionTriples.Checked = False
                restored = DirectCast(capture.Invoke(form, Nothing), StepwiseOptions)
                Assert.IsNull(restored.Start)
                CollectionAssert.AreEqual(saved.Forced.ToArray(), restored.Forced.ToArray())
                form.ckModelSelection.Checked = False
                form.ckModelSelection.Checked = True
                restored = DirectCast(capture.Invoke(form, Nothing), StepwiseOptions)
                Assert.AreEqual(0, restored.Forced.Count)
            End Using
        End Sub)
    End Sub
    Private NotInheritable Class MemoryWriter
        Inherits ResultTableWriterBase
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Protected Overrides Sub WriteOutputBlock(block As ResultTableOutputBlock)
            Blocks.Add(block)
        End Sub
    End Class

    <DataTestMethod>
    <DataRow(False)><DataRow(True)>
    Public Sub WindowsStepwiseFormPublishesSelectedLmThroughDeferredWriter(supplied As Boolean)
        Dim failure As Exception = Nothing
        Dim runner As New Threading.Thread(Sub()
            Try
                Using form As New UiGLM("Linear Model", CInt(HelpTopic.MultipleLinearRegressionLM))
                    Dim names = If(supplied, {"Y", "A", "B", "C", "D", "Weight"}, {"Y", "A", "B", "C", "D"})
                    form.lbY.Items.Add("Y")
                    If supplied Then
                        form.lbWeights.Items.Add("Weight")
                        form.cbLmWeightMethod.SelectedIndex = CInt(LinearModelWeightMethod.Supplied) - 1
                        form.cbLmWeightScaling.SelectedItem = "Mean = 1"
                        form.ckLmOutputWeights.Checked = True
                    End If
                    For i As Integer = 1 To 4
                        form.lbSelectedVariables.Items.Add(names(i))
                        form.lbSelectedVariables.SetSelected(i - 1, True)
                    Next
                    Dim add = GetType(UiGLM).GetMethod("btAddEffect_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic)
                    add.Invoke(form, {form.btAddEffect, Global.System.EventArgs.Empty})
                    Assert.AreEqual(4, form.lbSelectedEffectsList.Items.Count)
                    Dim cells(16, names.Length - 1) As Object
                    For col As Integer = 0 To names.Length - 1
                        cells(0, col) = names(col)
                    Next
                    For i As Integer = 0 To 15
                        Dim a = If((i And 1) = 0, -1, 1), b = If((i And 2) = 0, -1, 1)
                        Dim c = If((i And 4) = 0, -1, 1), d = If((i And 8) = 0, -1, 1)
                        cells(i + 1, 0) = 100 + 15 * a + 5 * b + 2 * c + 5 * a * b
                        cells(i + 1, 1) = a : cells(i + 1, 2) = b : cells(i + 1, 3) = c : cells(i + 1, 4) = d
                        If supplied Then cells(i + 1, 5) = If(i < 8, 1.0R, 3.0R)
                    Next
                    Dim importer As New WindowsImportOperation(1, Function(index) CoreDataTable.FromObjectMatrix(cells, names), Nothing)
                    Dim data As New glmData With {.bWeights = supplied}
                    importer.ImportInto(0, data)
                    Assert.IsFalse(form.ckModelSelection.Checked)
                    form.ckModelSelection.Checked = True
                    Dim weights = Array.Empty(Of String)()
                    Dim render = form.FitLmWorkbook(data, form.CaptureLmOptions(weights), Array.Empty(Of Integer)(), weights)
                    Dim workbook = render(supplied, supplied)
                    Dim selected = workbook.ReportSheets.Single(Function(sheet) sheet.Name = "LM")
                    Dim budget As Long?, required As Long, retained As Long, firstOmitted As String = Nothing
                    Dim blocks = DeferredWorksheetWorkbook.PlanSheetValues(selected, budget, required, retained, firstOmitted)
                    Dim published = blocks.Where(Function(block) TypeOf block.Artifact Is OutputTableArtifact).
                        SelectMany(Function(block) DirectCast(block.Artifact, OutputTableArtifact).Model.Values.Cast(Of Object)()).ToArray()
                    CollectionAssert.Contains(published, "Model selection")
                    CollectionAssert.Contains(published, "1 + A + B + C")
                    CollectionAssert.Contains(published, "Accepted selection path")
                    Assert.IsNull(firstOmitted)
                    form.ckModelSelection.Checked = False
                    form.lbSelectedEffectsList.Items.RemoveAt(3)
                    Dim ordinaryNames = If(supplied, {"Y", "A", "B", "C", "Weight"}, {"Y", "A", "B", "C"})
                    Dim ordinaryCells(16, ordinaryNames.Length - 1) As Object
                    For row As Integer = 0 To 16
                        For col As Integer = 0 To 3
                            ordinaryCells(row, col) = cells(row, col)
                        Next
                        If supplied Then ordinaryCells(row, 4) = cells(row, 5)
                    Next
                    Dim ordinaryData As New glmData With {.bWeights = supplied}
                    Dim ordinaryImporter As New WindowsImportOperation(1,
                        Function(index) CoreDataTable.FromObjectMatrix(ordinaryCells, ordinaryNames), Nothing)
                    ordinaryImporter.ImportInto(0, ordinaryData)
                    Dim ordinary = form.FitLmWorkbook(ordinaryData, form.CaptureLmOptions(weights),
                        Array.Empty(Of Integer)(), weights)(supplied, supplied)
                    AssertNativeNumericParity(NativeSelectionValues(workbook, "LM", omitSelectionTables:=True),
                        NativeSelectionValues(ordinary, "LM", False))
                    AssertNativeNumericParity(NativeSelectionValues(workbook, "Data"), NativeSelectionValues(ordinary, "Data", False))
                    If supplied Then
                        Dim weightedPlot = workbook.ReportSheets.Single(Function(sheet) sheet.Name = "Weighted residual plot")
                        Assert.AreEqual(1, weightedPlot.Drawings.Count)
                        AssertRegressionChartBindings(workbook, ordinary)
                        Dim dataSheet = workbook.ReportSheets.Single(Function(sheet) sheet.Name = "Data")
                        Dim dataBlocks = DeferredWorksheetWorkbook.PlanSheetValues(dataSheet, budget, required, retained, firstOmitted)
                        Dim export = dataBlocks.Select(Function(block) DirectCast(block.Artifact, OutputTableArtifact).Model.Values).
                            Single(Function(values) Equals(values(0, 0), "Initial fitted response"))
                        For row As Integer = 1 To 16
                            Assert.AreEqual(If(row <= 8, 0.5R, 1.5R), CDbl(export(row, 5)), 1.0E-12R)
                        Next
                    End If
                End Using
            Catch ex As Exception
                failure = ex
            End Try
        End Sub)
        runner.SetApartmentState(Threading.ApartmentState.STA)
        runner.Start()
        Assert.IsTrue(runner.Join(TimeSpan.FromSeconds(30)))
        If failure IsNot Nothing Then Throw failure
    End Sub


    <DataTestMethod>
    <DataRow(3)>
    <DataRow(2)>
    Public Sub SW7NativeThresholdDeletesBeforeAdditionsAtExactBudget(fitBudget As Integer)
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Linear Model", CInt(HelpTopic.MultipleLinearRegressionLM))
                Dim names = {"Y", "A", "B", "C", "D"}
                form.lbY.Items.Add(names(0))
                For col As Integer = 1 To 4
                    form.lbSelectedVariables.Items.Add(names(col))
                    form.lbSelectedVariables.SetSelected(col - 1, True)
                Next
                GetType(UiGLM).GetMethod("btAddEffect_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
                    Invoke(form, {form.btAddEffect, Global.System.EventArgs.Empty})
                Dim cells(16, 4) As Object
                For col As Integer = 0 To 4
                    cells(0, col) = names(col)
                Next
                For row As Integer = 0 To 15
                    Dim a = If((row And 1) = 0, -1, 1), b = If((row And 2) = 0, -1, 1)
                    Dim c = If((row And 4) = 0, -1, 1), d = If((row And 8) = 0, -1, 1)
                    cells(row + 1, 0) = 100 + 15 * a + 5 * b + 2 * c + 5 * a * b
                    cells(row + 1, 1) = a : cells(row + 1, 2) = b : cells(row + 1, 3) = c : cells(row + 1, 4) = d
                Next
                Dim data As New glmData
                Dim importer As New WindowsImportOperation(1, Function(index) CoreDataTable.FromObjectMatrix(cells, names), Nothing)
                importer.ImportInto(0, data)
                form.TabControl1.SelectedTab = form.TabPageSelection
                form.ckModelSelection.Checked = True
                GetType(UiGLM).GetMethod("SynchronizeSelectionScope", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
                    Invoke(form, Nothing)
                Assert.AreEqual(4, form.gridSelection.Rows.Count)
                form.cbSelectionDirection.SelectedIndex = CInt(StepwiseDirection.Both)
                form.cbSelectionCriterion.SelectedItem = "Significance thresholds"
                form.ckSelectionCustomStart.Checked = True
                form.ckSelectionTrace.Checked = True
                form.numSelectionBudget.Value = fitBudget
                form.gridSelection.Rows(0).Cells(1).Value = True
                form.gridSelection.Rows(1).Cells(1).Value = True
                form.gridSelection.Rows(2).Cells(2).Value = True
                Dim weights = Array.Empty(Of String)()
                If fitBudget = 2 Then
                    Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                        Sub() form.FitLmWorkbook(data, form.CaptureLmOptions(weights), Array.Empty(Of Integer)(), weights))
                    StringAssert.Contains(refusal.Message.ToLowerInvariant(), "budget")
                    Return
                End If
                Dim report = form.FitLmWorkbook(data, form.CaptureLmOptions(weights), Array.Empty(Of Integer)(), weights)(False, False)
                Dim values = NativeSelectionValues(report, "LM")
                CollectionAssert.Contains(values, "1 + A + B")
                Assert.IsFalse(values.Contains("1 + A + B + C + D"))
                Assert.IsTrue(values.OfType(Of Double)().Any(Function(value) Math.Abs(value - 0.191069649230084R) < 1.0E-10R))
                Dim summary = report.ReportSheets.Single(Function(sheet) sheet.Name = "LM")
                Dim budget As Long?, required As Long, retained As Long, omitted As String = Nothing
                Dim blocks = DeferredWorksheetWorkbook.PlanSheetValues(summary, budget, required, retained, omitted)
                Dim model = blocks.Select(Function(block) TryCast(block.Artifact, OutputTableArtifact)).
                    First(Function(table) table IsNot Nothing AndAlso Equals(table.Model.Values(0, 0), "Model selection")).Model.Values
                Dim metric As Func(Of String, Object) =
                    Function(label) model(Enumerable.Range(0, model.GetLength(0)).
                        Single(Function(row) Equals(model(row, 0), label)), 1)
                Assert.AreEqual(3, CInt(metric("Fit attempts")))
                Assert.AreEqual(1, CInt(metric("Cache hits")))
                Assert.AreEqual(1, CInt(metric("Accepted moves")))
            End Using
        End Sub)
    End Sub

    <TestMethod>
    Public Sub NativeGeneratedPairAndBlockStayIndependentThroughDeferredOutput()
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Linear Model", CInt(HelpTopic.MultipleLinearRegressionLM))
                Dim names = {"Y", "A", "B"}
                form.lbY.Items.Add("Y")
                form.lbSelectedVariables.Items.AddRange(New Object() {"A", "B"})
                form.lbSelectedVariables.SetSelected(0, True)
                form.lbSelectedVariables.SetSelected(1, True)
                GetType(UiGLM).GetMethod("btAddEffect_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
                    Invoke(form, {form.btAddEffect, Global.System.EventArgs.Empty})
                Dim cells(16, 2) As Object
                For col = 0 To 2
                    cells(0, col) = names(col)
                Next
                For row = 0 To 15
                    Dim a = If((row And 1) = 0, -1, 1)
                    Dim b = If((row And 2) = 0, -1, 1)
                    Dim c = If((row And 4) = 0, -1, 1)
                    cells(row + 1, 0) = 100 + 5 * a * b + 2 * c
                    cells(row + 1, 1) = a
                    cells(row + 1, 2) = b
                Next
                Dim input As New glmData
                Dim importer As New WindowsImportOperation(1, Function(index) CoreDataTable.FromObjectMatrix(cells, names), Nothing)
                importer.ImportInto(0, input)
                form.TabControl1.SelectedTab = form.TabPageSelection
                form.ckModelSelection.Checked = True
                Assert.IsFalse(form.ckSelectionPairs.Checked)
                Assert.IsFalse(form.ckSelectionBlock.Checked)
                form.ckSelectionPairs.Checked = True
                Assert.AreEqual(3, form.gridSelection.Rows.Count)
                Assert.AreEqual(2, form.lbSelectedEffectsList.Items.Count)
                Dim stamp = GetType(UiGLM).GetMethod("SelectionStamp", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic)
                Dim beforePoolEdit = CStr(stamp.Invoke(form, Nothing))
                form.listSelectionPool.SetItemChecked(1, False)
                Assert.AreEqual(2, form.gridSelection.Rows.Count)
                Assert.AreNotEqual(beforePoolEdit, CStr(stamp.Invoke(form, Nothing)))
                form.listSelectionPool.SetItemChecked(1, True)
                Assert.AreEqual(beforePoolEdit, CStr(stamp.Invoke(form, Nothing)))
                Dim weights = Array.Empty(Of String)()
                Dim ordinary = form.FitLmWorkbook(input, form.CaptureLmOptions(weights), Array.Empty(Of Integer)(), weights)(False, False)
                Assert.IsFalse(NativeSelectionValues(ordinary, "LM").Contains("Add block"))
                form.ckSelectionBlock.Checked = True
                form.numSelectionBudget.Value = 3D
                Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                    Sub() form.FitLmWorkbook(input, form.CaptureLmOptions(weights), Array.Empty(Of Integer)(), weights))
                form.numSelectionBudget.Value = 4D
                Dim fitted = form.FitLmWorkbook(input, form.CaptureLmOptions(weights), Array.Empty(Of Integer)(), weights)(False, False)
                Dim values = NativeSelectionValues(fitted, "LM")
                CollectionAssert.Contains(values, "Add block")
                CollectionAssert.Contains(values, "1 + A + B + A:B")
                Assert.IsTrue(values.OfType(Of Double)().Any(Function(value) Math.Abs(value - 77.5867428405R) < 1.0E-9R))
                form.cbSelectionDirection.SelectedIndex = CInt(StepwiseDirection.Backward)
                Assert.IsFalse(form.ckSelectionBlock.Enabled)
                form.ckModelSelection.Checked = False
                Assert.IsFalse(form.ckSelectionBlock.Checked)
                Assert.IsFalse(form.ckSelectionPairs.Checked)
                Assert.AreEqual(2, form.lbSelectedEffectsList.Items.Count)
            End Using
        End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("NB2")>
    <DataRow("ZIP")>
    <DataRow("Fixed NB")>
    Public Sub NativeCountWorkflowsFitGeneratedQuadraticBlock(kind As String)
        RunNativeSelectionOnSta(Sub()
            Dim topic = If(kind = "ZIP", HelpTopic.ZeroInflatedPoissonRegression,
                           If(kind = "NB2", HelpTopic.NegativeBinomialRegressionNB2, HelpTopic.GeneralizedLinearModelsGLM))
            Using form As New UiGLM(kind, CInt(topic))
                AuthorNumericEffect(form)
                If kind = "ZIP" Then
                    form.lbSelectedVariablesLogistic.Items.Add("Z")
                    form.lbSelectedVariablesLogistic.SetSelected(0, True)
                    GetType(UiGLM).GetMethod("btAddEffectLogistic_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
                        Invoke(form, {form.btAddEffectLogistic, Global.System.EventArgs.Empty})
                ElseIf kind = "Fixed NB" Then
                    form.cbFamily.SelectedItem = "Negative Binomial"
                    form.cbLink.SelectedItem = "Log"
                End If
                Dim low = {0, 0, 0, 0, 1, 2, 3, 4, 5, 6, 7, 8}
                Dim high = {0, 0, 0, 0, 4, 6, 7, 8, 9, 10, 11, 13}
                Dim countCells(144, 1) As Object, zeroCells(144, 1) As Object
                countCells(0, 0) = "Y" : countCells(0, 1) = "X"
                zeroCells(0, 0) = "Y" : zeroCells(0, 1) = "Z"
                Dim row = 1
                For x = -1 To 1
                    For Each z In {-1, 1}
                        For replicate = 1 To 2
                            For Each y In If(x = 0, low, high)
                                countCells(row, 0) = y : countCells(row, 1) = x
                                zeroCells(row, 0) = y : zeroCells(row, 1) = z
                                row += 1
                            Next
                        Next
                    Next
                Next
                Dim importer As New WindowsImportOperation(2, Function(role) If(role = 0,
                    CoreDataTable.FromObjectMatrix(countCells, {"Y", "X"}), CoreDataTable.FromObjectMatrix(zeroCells, {"Y", "Z"})), Nothing)
                Dim count As New glmData, zero As New glmData
                importer.ImportInto(0, count)
                importer.ImportInto(1, zero)
                form.ckModelSelection.Checked = True
                form.ckSelectionPowers.Checked = True
                form.ckSelectionBlock.Checked = True
                Dim report As Object()
                Select Case kind
                    Case "ZIP"
                        report = NativeSelectionValues(form.PrepareZipWorkbook(count, False, zero, False), "Zero-Inflated Poisson")
                        CollectionAssert.Contains(report, "1 + Z")
                        Assert.IsTrue(report.OfType(Of Double)().Any(Function(value) Math.Abs(value - 645.8385159395593R) < 1.0E-6R))
                    Case "NB2"
                        report = NativeSelectionValues(form.PrepareNb2Workbook(count, False), "GLM NB2")
                        Assert.IsTrue(report.OfType(Of Double)().Any(Function(value) Math.Abs(value - 762.8540207979913R) < 1.0E-6R))
                    Case Else
                        report = NativeSelectionValues(form.PrepareGlmWorkbook(count, False), "GLM")
                End Select
                CollectionAssert.Contains(report, "1 + X + X^2")
                CollectionAssert.Contains(report, "Add block")
            End Using
        End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("Log", 1.0R, "1 + X", -4.733232740785411R)>
    <DataRow("Log", 10.0R, "1", 1.1886903962505073R)>
    <DataRow("Identity", 1.0R, "1 + X", -4.733232740785411R)>
    <DataRow("Power", 1.0R, "1 + X", -4.733232740785411R)>
    Public Sub SW4NativeFixedNbPublishesTheQualifiedSelection(link As String, alpha As Double, formula As String, aicDelta As Double)
        Dim failure As Exception = Nothing
        Dim runner As New Threading.Thread(Sub()
            Try
                Using form As New UiGLM("Generalized Linear Models", CInt(HelpTopic.GeneralizedLinearModelsGLM))
                    form.cbFamily.SelectedItem = "Negative Binomial"
                    form.cbLink.SelectedItem = link
                    If link = "Power" Then form.tbPower.Text = (0.5R).ToString(CultureInfo.CurrentCulture)
                    form.tbDispersionParameterNB2.Text = alpha.ToString(CultureInfo.CurrentCulture)
                    form.lbY.Items.Add("Y")
                    form.lbSelectedVariables.Items.Add("X")
                    form.lbSelectedVariables.SetSelected(0, True)
                    Dim add = GetType(UiGLM).GetMethod("btAddEffect_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic)
                    add.Invoke(form, {form.btAddEffect, Global.System.EventArgs.Empty})
                    Assert.AreEqual(1, form.lbSelectedEffectsList.Items.Count)
                    Dim cells(16, 1) As Object
                    Dim counts = {1, 2, 2, 3, 6, 8, 9, 13}
                    cells(0, 0) = "Y" : cells(0, 1) = "X"
                    For i As Integer = 0 To 15
                        cells(i + 1, 0) = counts(i \ 2)
                        cells(i + 1, 1) = If(i < 8, -1.0R, 1.0R)
                    Next
                    Dim importer As New WindowsImportOperation(1,
                        Function(index) CoreDataTable.FromObjectMatrix(cells, {"Y", "X"}), Nothing)
                    Dim data As New glmData
                    importer.ImportInto(0, data)
                    form.ckModelSelection.Checked = True
                    form.ckSelectionTrace.Checked = True
                    form.ckResiduals.Checked = True
                    form.ckCovarMatrix.Checked = True
                    Dim workbook = form.PrepareGlmWorkbook(data, False)
                    Dim report = workbook.ReportSheets.Single(Function(sheet) sheet.Name = "GLM")
                    Dim budget As Long?, required As Long, retained As Long, omitted As String = Nothing
                    Dim blocks = DeferredWorksheetWorkbook.PlanSheetValues(report, budget, required, retained, omitted)
                    Dim published = blocks.Where(Function(block) TypeOf block.Artifact Is OutputTableArtifact).
                        SelectMany(Function(block) DirectCast(block.Artifact, OutputTableArtifact).Model.Values.Cast(Of Object)()).ToArray()
                    CollectionAssert.Contains(published, "Fixed NB dispersion")
                    CollectionAssert.Contains(published, formula)
                    Assert.IsTrue(published.OfType(Of Double)().Any(Function(value) Math.Abs(value - aicDelta) < 1.0E-8R))
                    Assert.IsNull(omitted)
                    form.ckModelSelection.Checked = False
                    If formula = "1" Then form.lbSelectedEffectsList.Items.Clear()
                    Dim ordinary = form.PrepareGlmWorkbook(data, False)
                    AssertNativeNumericParity(NativeSelectionValues(workbook, "GLM", omitSelectionTables:=True),
                        NativeSelectionValues(ordinary, "GLM", False))
                    AssertNativeNumericParity(NativeSelectionValues(workbook, "Data"), NativeSelectionValues(ordinary, "Data", False))
                End Using
            Catch ex As Exception
                failure = ex
            End Try
        End Sub)
        runner.SetApartmentState(Threading.ApartmentState.STA)
        runner.Start()
        Assert.IsTrue(runner.Join(TimeSpan.FromSeconds(30)))
        If failure IsNot Nothing Then Throw failure
    End Sub

    <DataTestMethod>
    <DataRow("Gaussian", "Identity")>
    <DataRow("Gaussian", "Log")>
    <DataRow("Gaussian", "Sqrt")>
    <DataRow("Gaussian", "Inverse")>
    <DataRow("Gaussian", "Power")>
    <DataRow("Gamma", "Inverse")>
    <DataRow("Gamma", "Log")>
    <DataRow("Gamma", "Identity")>
    <DataRow("Gamma", "Sqrt")>
    <DataRow("Gamma", "Power")>
    <DataRow("Binomial", "Logit")>
    <DataRow("Binomial", "Probit")>
    <DataRow("Binomial", "Log")>
    <DataRow("Binomial", "Identity")>
    <DataRow("Poisson", "Log")>
    <DataRow("Poisson", "Identity")>
    <DataRow("Poisson", "Sqrt")>
    <DataRow("Poisson", "Power")>
    Public Sub SW7NativeGlmSelectionRecordsOrdinaryFinalModels(family As String, link As String)
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Generalized Linear Models", CInt(HelpTopic.GeneralizedLinearModelsGLM))
                form.cbFamily.SelectedItem = family
                form.cbLink.SelectedItem = link
                Assert.AreEqual(link, form.cbLink.SelectedItem)
                If link = "Power" Then form.tbPower.Text = (0.5R).ToString(CultureInfo.CurrentCulture)
                AuthorNumericEffect(form)
                Dim response As Double()
                Select Case family
                    Case "Binomial"
                        response = Enumerable.Range(0, 40).Select(Function(i) If(i Mod 20 < If(i < 20, 5, 15), 1.0R, 0.0R)).ToArray()
                    Case "Poisson"
                        response = {0, 1, 1, 2, 2, 3, 0, 4, 5, 6, 8, 9}
                    Case "Gamma"
                        response = {1.01R, 1.03R, 1.05R, 1.07R, 1.31R, 1.33R, 1.35R, 1.37R}
                        If link = "Inverse" Then response = response.Select(Function(value) value * 1.0E12R).ToArray()
                    Case Else
                        response = {1, 2, 2, 3, 6, 8, 9, 13}
                End Select
                Dim offset = family = "Poisson" AndAlso link = "Log"
                Dim cells(response.Length, If(offset, 2, 1)) As Object
                Dim names = If(offset, {"Y", "X", "Offset"}, {"Y", "X"})
                For col As Integer = 0 To names.Length - 1
                    cells(0, col) = names(col)
                Next
                For row As Integer = 0 To response.Length - 1
                    cells(row + 1, 0) = response(row)
                    cells(row + 1, 1) = If(row < response.Length \ 2, -1.0R, 1.0R)
                    If offset Then cells(row + 1, 2) = If(row Mod 2 = 0, -0.15R, 0.15R)
                Next
                Dim importer As New WindowsImportOperation(1, Function(index) CoreDataTable.FromObjectMatrix(cells, names), Nothing)
                Dim data As New glmData With {.bOffset = offset}
                importer.ImportInto(0, data)
                form.ckResiduals.Checked = True
                form.ckCovarMatrix.Checked = True
                If family = "Binomial" Then
                    form.cbPerformClasification.Checked = True
                    form.cbOutputTresholdTable.Checked = True
                    form.cbOutputCalibrationTable.Checked = True
                    form.cbBrierScore.Checked = True
                End If
                form.ckModelSelection.Checked = True
                Dim book = form.PrepareGlmWorkbook(data, False)
                Dim report = NativeSelectionValues(book, "GLM")
                CollectionAssert.Contains(report, "1 + X")
                If family = "Gamma" AndAlso link = "Inverse" Then
                    Assert.IsTrue(report.OfType(Of Double)().Any(Function(value) Math.Abs(value - 410.2464855944R) < 1.0E-7R))
                End If
                Dim fitted = NativeSelectionValues(book, "Data")
                CollectionAssert.Contains(fitted, "Prediction")
                If family = "Gamma" AndAlso link = "Inverse" Then
                    Assert.IsTrue(fitted.OfType(Of Double)().Any(Function(value) Math.Abs(value / 1.0E12R - 1.34R) < 1.0E-8R))
                End If
                If offset Then CollectionAssert.Contains(fitted, "Offset")
                form.ckModelSelection.Checked = False
                Dim ordinary = form.PrepareGlmWorkbook(data, False)
                AssertNativeNumericParity(fitted, NativeSelectionValues(ordinary, "Data", False))
                AssertNativeNumericParity(NativeSelectionValues(book, "GLM", omitSelectionTables:=True),
                    NativeSelectionValues(ordinary, "GLM", False))
                If family = "Binomial" Then
                    AssertNativeNumericParity(NativeSelectionValues(book, "GLM Classification"),
                        NativeSelectionValues(ordinary, "GLM Classification", False))
                    Dim drawings = book.ReportSheets.Single(Function(sheet) sheet.Name = "GLM Classification").Drawings
                    CollectionAssert.AreEqual({"ROC curve", "Calibration plot"}, drawings.Select(Function(chart) chart.Name).ToArray())
                    AssertRegressionChartBindings(book, ordinary)
                End If
            End Using
        End Sub)
    End Sub

    <TestMethod>
    Public Sub SW7NativeNb2RecordsAnInterceptOnlyWinner()
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Negative Binomial Regression", CInt(HelpTopic.NegativeBinomialRegressionNB2))
                AuthorNumericEffect(form)
                Dim counts = {0, 0, 1, 3, 6, 0, 1, 2, 7, 10}
                Dim cells(10, 1) As Object
                cells(0, 0) = "Y" : cells(0, 1) = "X"
                For row As Integer = 0 To counts.Length - 1
                    cells(row + 1, 0) = counts(row)
                    cells(row + 1, 1) = If(row < 5, -1.0R, 1.0R)
                Next
                Dim importer As New WindowsImportOperation(1, Function(index) CoreDataTable.FromObjectMatrix(cells, {"Y", "X"}), Nothing)
                Dim data As New glmData
                importer.ImportInto(0, data)
                form.ckModelSelection.Checked = True
                form.ckResiduals.Checked = True
                Dim book = form.PrepareNb2Workbook(data, False)
                Dim report = NativeSelectionValues(book, "GLM NB2")
                CollectionAssert.Contains(report, "1")
                Dim fitted = NativeSelectionValues(book, "Data")
                CollectionAssert.DoesNotContain(fitted, "X")
                CollectionAssert.Contains(fitted, "Prediction")
                Assert.IsTrue(fitted.OfType(Of Double)().Any(Function(value) Math.Abs(value - 3.0R) < 1.0E-8R))
                form.ckModelSelection.Checked = False
                form.lbSelectedEffectsList.Items.Clear()
                Dim ordinary = form.PrepareNb2Workbook(data, False)
                AssertNativeNumericParity(fitted, NativeSelectionValues(ordinary, "Data", False))
                AssertNativeNumericParity(NativeSelectionValues(book, "GLM NB2", omitSelectionTables:=True),
                    NativeSelectionValues(ordinary, "GLM NB2", False))
            End Using
        End Sub)
    End Sub

    <TestMethod>
    Public Sub SW7NativeZipRecordsTheFixedInflationFormulaAndJointLikelihood()
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Zero-Inflated Poisson Regression", CInt(HelpTopic.ZeroInflatedPoissonRegression))
                AuthorNumericEffect(form)
                form.lbSelectedVariablesLogistic.Items.Add("Z")
                form.lbSelectedVariablesLogistic.SetSelected(0, True)
                GetType(UiGLM).GetMethod("btAddEffectLogistic_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
                    Invoke(form, {form.btAddEffectLogistic, Global.System.EventArgs.Empty})
                Dim source As Integer()() = {
                    New Integer() {0, 0, 0, 0, 1, 1, 1, 2, 2, 2, 3, 4},
                    New Integer() {0, 0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3},
                    New Integer() {0, 0, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6},
                    New Integer() {0, 0, 0, 0, 0, 0, 1, 2, 3, 4, 5, 6}}
                Dim countCells(48, 2) As Object, zeroCells(48, 1) As Object
                countCells(0, 0) = "Y" : countCells(0, 1) = "X" : countCells(0, 2) = "Offset"
                zeroCells(0, 0) = "Y" : zeroCells(0, 1) = "Z"
                For row As Integer = 0 To 47
                    Dim group = row \ 12
                    countCells(row + 1, 0) = source(group)(row Mod 12)
                    zeroCells(row + 1, 0) = countCells(row + 1, 0)
                    countCells(row + 1, 1) = If(group < 2, -1.0R, 1.0R)
                    countCells(row + 1, 2) = If(row Mod 2 = 0, -0.15R, 0.15R)
                    zeroCells(row + 1, 1) = If(group Mod 2 = 0, -1.0R, 1.0R)
                Next
                Dim importer As New WindowsImportOperation(2, Function(index)
                    Return If(index = 0, CoreDataTable.FromObjectMatrix(countCells, {"Y", "X", "Offset"}),
                           CoreDataTable.FromObjectMatrix(zeroCells, {"Y", "Z"}))
                End Function, Nothing)
                Dim count As New glmData With {.bOffset = True}, zero As New glmData
                importer.ImportInto(0, count)
                importer.ImportInto(1, zero)
                form.tbEps.Text = (1.0E-9R).ToString("R", CultureInfo.CurrentCulture)
                form.tbEMiterations.Text = "300"
                form.ckModelSelection.Checked = True
                form.ckResiduals.Checked = True
                Dim book = form.PrepareZipWorkbook(count, False, zero, False)
                Dim report = NativeSelectionValues(book, "Zero-Inflated Poisson")
                CollectionAssert.Contains(report, "1 + X")
                CollectionAssert.Contains(report, "1 + Z")
                Assert.IsTrue(report.OfType(Of Double)().Any(Function(value) Math.Abs(value + 74.6780205138694R) < 2.0E-8R))
                form.ckModelSelection.Checked = False
                Dim ordinary = form.PrepareZipWorkbook(count, False, zero, False)
                AssertNativeNumericParity(NativeSelectionValues(book, "Data"), NativeSelectionValues(ordinary, "Data", False))
                AssertNativeNumericParity(NativeSelectionValues(book, "Zero-Inflated Poisson", omitSelectionTables:=True),
                    NativeSelectionValues(ordinary, "Zero-Inflated Poisson", False))
            End Using
        End Sub)
    End Sub

    <DataTestMethod>
    <DataRow(False)><DataRow(True)>
    Public Sub SW7NativeOwnerQueueCancelsOrClosesWithoutACompletedReport(closeForm As Boolean)
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Generalized Linear Models", CInt(HelpTopic.GeneralizedLinearModelsGLM))
                form.cbFamily.SelectedItem = "Gaussian"
                form.cbLink.SelectedItem = "Identity"
                AuthorNumericEffect(form)
                Dim cells As Object(,) = {{"Y", "X"}, {1, -1}, {2, -1}, {2, -1}, {3, -1},
                                          {6, 1}, {8, 1}, {9, 1}, {13, 1}}
                Dim importer As New WindowsImportOperation(1,
                    Function(index) CoreDataTable.FromObjectMatrix(cells, {"Y", "X"}), Nothing)
                Dim data As New glmData
                importer.ImportInto(0, data)
                form.ckModelSelection.Checked = True
                Dim handle = form.Handle
                Assert.AreNotEqual(IntPtr.Zero, handle)
                Dim flags = Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic
                Dim begin = GetType(UiGLM).GetMethod("BeginRegressionComputation", flags)
                Dim finish = GetType(UiGLM).GetMethod("EndRegressionComputation", flags)
                Dim interrupt = GetType(UiGLM).GetMethod("btInterrupt_Click", flags)
                Dim ownerThread = Threading.Thread.CurrentThread.ManagedThreadId
                Dim callbackThread = 0
                begin.Invoke(form, Nothing)
                Try
                    form.BeginInvoke(New Action(Sub()
                        callbackThread = Threading.Thread.CurrentThread.ManagedThreadId
                        If closeForm Then
                            form.Close()
                        Else
                            interrupt.Invoke(form, {form.btInterrupt, Global.System.EventArgs.Empty})
                        End If
                    End Sub))
                    Assert.ThrowsException(Of OperationCanceledException)(Sub() form.PrepareGlmWorkbook(data, False))
                    Assert.AreEqual(ownerThread, callbackThread)
                    Assert.IsFalse(form.IsDisposed)
                Finally
                    finish.Invoke(form, Nothing)
                End Try
                If closeForm Then
                    Assert.IsTrue(form.IsDisposed)
                Else
                    Dim book = form.PrepareGlmWorkbook(data, False)
                    CollectionAssert.Contains(NativeSelectionValues(book, "GLM"), "1 + X")
                    Using retained As New WorksheetReportSession()
                        Dim stale As Boolean = False
                        retained.BeginDetachedWorkbook(Sub()
                            If stale Then Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
                        End Sub)
                        retained.CompleteWorkbook(book, Sub() importer.Verify(), Nothing)
                        Assert.IsTrue(retained.CanReplay())
                        stale = True
                        Assert.IsFalse(retained.CanReplay())
                    End Using
                End If
            End Using
        End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("Poisson")>
    <DataRow("Negative Binomial")>
    Public Sub SW7NativeCombinedCountBoundaryRefusesInferenceAndSelection(family As String)
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Generalized Linear Models", CInt(HelpTopic.GeneralizedLinearModelsGLM))
                form.cbFamily.SelectedItem = family
                form.cbLink.SelectedItem = "Log"
                form.lbY.Items.Add("Y")
                For Each term In {"A", "B"}
                    form.lbSelectedVariables.Items.Add(term)
                    form.lbSelectedVariables.SetSelected(form.lbSelectedVariables.Items.Count - 1, True)
                Next
                GetType(UiGLM).GetMethod("btAddEffect_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
                    Invoke(form, {form.btAddEffect, Global.System.EventArgs.Empty})
                Dim values(8, 3) As Object
                Dim names = {"Y", "A", "B", "Offset"}
                Dim counts = {0, 0, 0, 0, 2, 3, 4, 5}
                For col As Integer = 0 To names.Length - 1
                    values(0, col) = names(col)
                Next
                For row As Integer = 0 To 7
                    Dim x = If(row < 4, -1, 1)
                    values(row + 1, 0) = counts(row)
                    values(row + 1, 1) = row Mod 4
                    values(row + 1, 2) = row Mod 4 + (x - 1) / 2.0R
                    values(row + 1, 3) = If(row Mod 2 = 0, -0.15R, 0.15R)
                Next
                Dim importer As New WindowsImportOperation(1, Function(index) CoreDataTable.FromObjectMatrix(values, names), Nothing)
                Dim data As New glmData With {.bOffset = True}
                importer.ImportInto(0, data)
                Dim ordinary = NativeSelectionValues(form.PrepareGlmWorkbook(data, False), "GLM", False)
                Assert.IsTrue(ordinary.OfType(Of String)().Any(Function(value) value.Contains("boundary")))
                CollectionAssert.DoesNotContain(ordinary, "AIC")
                form.ckModelSelection.Checked = True
                form.cbSelectionDirection.SelectedIndex = CInt(StepwiseDirection.Backward)
                Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() form.PrepareGlmWorkbook(data, False))
                StringAssert.Contains(refusal.Report.Issues(0).Message, "InvalidStart")
                StringAssert.Contains(refusal.Report.Issues(0).Message, "finite maximum")
            End Using
        End Sub)
    End Sub

    <DataTestMethod>
    <DataRow(True)>
    <DataRow(False)>
    Public Sub SW8SW9NativeZipRefusesBoundaryAndPublishesInterior(boundary As Boolean)
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Zero-Inflated Poisson Regression", CInt(HelpTopic.ZeroInflatedPoissonRegression))
                AuthorNumericEffect(form)
                Dim n = If(boundary, 20, 26)
                If boundary Then
                    form.lbSelectedVariablesLogistic.Items.Add("Z")
                    form.lbSelectedVariablesLogistic.SetSelected(0, True)
                    GetType(UiGLM).GetMethod("btAddEffectLogistic_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
                        Invoke(form, {form.btAddEffectLogistic, Global.System.EventArgs.Empty})
                End If
                Dim countCells(n, 1) As Object, zeroCells(n, If(boundary, 1, 0)) As Object
                countCells(0, 0) = "Y" : countCells(0, 1) = "X"
                zeroCells(0, 0) = "Y"
                If boundary Then zeroCells(0, 1) = "Z"
                For row As Integer = 0 To n - 1
                    countCells(row + 1, 0) = If(boundary,
                        If(row = 0 OrElse (row >= 10 AndAlso row < 18), 0, If(row < 10, 1, 2)),
                        If(row < 12, 0, If(row < 16, 2, If(row < 20, 4, 9))))
                    countCells(row + 1, 1) = If(boundary, row Mod 2, If(row < 20, 0, 1))
                    zeroCells(row + 1, 0) = countCells(row + 1, 0)
                    If boundary Then zeroCells(row + 1, 1) = If(row < 10, -1, 1)
                Next
                Dim importer As New WindowsImportOperation(2, Function(index)
                    Return If(index = 0, CoreDataTable.FromObjectMatrix(countCells, {"Y", "X"}),
                           CoreDataTable.FromObjectMatrix(zeroCells, If(boundary, {"Y", "Z"}, {"Y"})))
                End Function, Nothing)
                Dim count As New glmData(), zero As New glmData()
                importer.ImportInto(0, count)
                importer.ImportInto(1, zero)
                form.ckModelSelection.Checked = True
                If boundary Then
                    Dim failure = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                        Sub() form.PrepareZipWorkbook(count, False, zero, False))
                    StringAssert.Contains(failure.Report.Issues(0).Message, "ZIP inflation boundary")
                Else
                    Dim book = form.PrepareZipWorkbook(count, False, zero, False)
                    Dim report = NativeSelectionValues(book, "Zero-Inflated Poisson")
                    CollectionAssert.Contains(report, "1 + X")
                    Assert.IsTrue(report.OfType(Of Double)().Any(Function(value) Math.Abs(value - 90.750457116629R) < 2.0E-6R))
                    form.ckModelSelection.Checked = False
                    Dim ordinary = form.PrepareZipWorkbook(count, False, zero, False)
                    AssertNativeNumericParity(NativeSelectionValues(book, "Data"), NativeSelectionValues(ordinary, "Data", False))
                End If
            End Using
        End Sub)
    End Sub

    <DataTestMethod>
    <DataRow(True)><DataRow(False)>
    Public Sub SW12NativeOrderedInflationContrast(boundary As Boolean)
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Zero-Inflated Poisson Regression", CInt(HelpTopic.ZeroInflatedPoissonRegression))
                AuthorNumericEffect(form)
                form.lbSelectedVariablesLogistic.Items.Add("Z")
                form.lbSelectedVariablesLogistic.SetSelected(0, True)
                GetType(UiGLM).GetMethod("btAddEffectLogistic_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
                    Invoke(form, {form.btAddEffectLogistic, Global.System.EventArgs.Empty})
                Dim values = If(boundary, New Integer() {0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0},
                    New Integer() {0, 0, 0, 2, 3, 4, 0, 0, 0, 0, 0, 0, 0, 1, 2, 2, 3, 3, 4, 5, 0})
                Dim countCells(21, 1) As Object, zeroCells(21, 1) As Object
                countCells(0, 0) = "Y" : countCells(0, 1) = "X"
                zeroCells(0, 0) = "Y" : zeroCells(0, 1) = "Z"
                For row = 0 To 20
                    countCells(row + 1, 0) = values(row)
                    countCells(row + 1, 1) = If(row Mod 2 = 0, -1, 1)
                    zeroCells(row + 1, 0) = values(row)
                    zeroCells(row + 1, 1) = If(row < 6, -1, If(row < 20, 0, 1))
                Next
                Dim importer As New WindowsImportOperation(2, Function(role) If(role = 0,
                    CoreDataTable.FromObjectMatrix(countCells, {"Y", "X"}), CoreDataTable.FromObjectMatrix(zeroCells, {"Y", "Z"})), Nothing)
                Dim count As New glmData(), zero As New glmData()
                importer.ImportInto(0, count)
                importer.ImportInto(1, zero)
                form.tbEMiterations.Text = "500"
                form.ckResiduals.Checked = True
                form.ckModelSelection.Checked = True
                If boundary Then
                    Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                        Sub() form.PrepareZipWorkbook(count, False, zero, False))
                    StringAssert.Contains(refusal.Message, "ordered inflation contrast")
                Else
                    Dim selected = form.PrepareZipWorkbook(count, False, zero, False)
                    Dim valuesWritten As New List(Of Object)
                    selected.Publish(Nothing, AddressOf importer.Verify, Nothing, recording:=New DeferredRegressionPublication With {
                        .Confirm = Function(notice) True,
                        .CurrentOutputLimit = Function() AppGlobals.GetCurrentSettings().WorksheetOutputCells,
                        .Write = Sub(sheet, entry) valuesWritten.AddRange(DirectCast(entry.Artifact, OutputTableArtifact).Model.Values.Cast(Of Object)())})
                    Assert.IsTrue(valuesWritten.OfType(Of Double)().Any(Function(value) Math.Abs(value - 66.986656251827R) < 2.0E-7R))
                End If
                form.ckModelSelection.Checked = False
                form.lbSelectedEffectsList.Items.Clear()
                Dim ordinary = form.PrepareZipWorkbook(count, False, zero, False)
                Dim report = NativeSelectionValues(ordinary, "Zero-Inflated Poisson", False)
                If boundary Then
                    Assert.IsTrue(report.OfType(Of String)().Any(Function(message) message.Contains("ordered inflation contrast")))
                    Dim writes = 0
                    Dim refusal = Assert.ThrowsException(Of ArgumentException)(Sub() ordinary.Publish(form, AddressOf importer.Verify, Nothing,
                        recording:=New DeferredRegressionPublication With {.Write = Sub(sheet, entry) writes += 1}))
                    StringAssert.Contains(refusal.Message, "ordered inflation contrast")
                    Assert.AreEqual(0, writes)
                Else
                    Assert.IsTrue(report.OfType(Of Double)().Any(Function(value) Math.Abs(value + 30.493328125913R) < 1.0E-7R))
                End If
            End Using
        End Sub)
    End Sub

    <DataTestMethod, DoNotParallelize>
    <DataRow("dropped")><DataRow("permuted")><DataRow("omission")><DataRow("role")><DataRow("destination")><DataRow("consent")>
    Public Sub SW14NativeFreshnessRejectsStalePublicationAndReusesFreshFit(change As String)
        RunNativeSelectionOnSta(Sub()
            Dim saved = AppGlobals.gSettings
            Try
                AppGlobals.gSettings = New BeshStatNgSettings With {.WorksheetInputCells = 65, .WorksheetOutputCells = 100}
                Using form As New UiGLM("Linear Model", CInt(HelpTopic.MultipleLinearRegressionLM))
                    Dim names = {"Y", "A", "B", "C", "D"}
                    form.lbY.Items.Add("Y")
                    For col = 1 To 4
                        form.lbSelectedVariables.Items.Add(names(col))
                        form.lbSelectedVariables.SetSelected(col - 1, True)
                    Next
                    GetType(UiGLM).GetMethod("btAddEffect_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
                        Invoke(form, {form.btAddEffect, Global.System.EventArgs.Empty})
                    Dim contents(16, 4) As Object
                    For col = 0 To 4
                        contents(0, col) = names(col)
                    Next
                    For row = 0 To 15
                        Dim a = 2 * (row And 1) - 1, b = 2 * ((row >> 1) And 1) - 1
                        Dim c = 2 * ((row >> 2) And 1) - 1, d = 2 * ((row >> 3) And 1) - 1
                        contents(row + 1, 0) = 100 + 15 * a + 5 * b + 2 * c + 5 * a * b
                        contents(row + 1, 1) = a : contents(row + 1, 2) = b
                        contents(row + 1, 3) = c : contents(row + 1, 4) = d
                    Next
                    If change = "omission" Then contents(4, 4) = Nothing
                    Dim raw As New RetainedRegressionValues()
                    Dim read As Func(Of Integer, Integer, Integer, Object) = Function(role, col, row) contents(row - 1, col)
                    Dim attempts = 0, acquisitions = 0, consentChecks = 0
                    Dim importerWarning As String = Nothing
                    Dim writes As New List(Of OutputBlockPlacement)
                    Using scope = WindowsWorksheetIo.BeginCommand(Function(notice)
                                                                      StringAssert.Contains(notice, "truncated")
                                                                      consentChecks += 1
                                                                      Return change <> "consent"
                                                                  End Function)
                        Dim importer As New WindowsImportOperation(1, Function(role)
                            acquisitions += 1
                            Dim prefix As WorksheetCellPrefix = Nothing
                            Dim captured = ExcelDnaDataImporter.ImportLegacySelection("Input!A1:E17",
                                {"A1:A17", "B1:B17", "C1:C17", "D1:D17", "E1:E17"}, "Input",
                                Function(col, row) raw.Capture(role, col, row, read(role, col, row)), extract:=prefix)
                            importerWarning = prefix.Describe("Input!A1:E17")
                            Return captured
                        End Function, Nothing, verifyRetainedValues:=Sub() raw.Verify(read))
                        Dim data As New glmData
                        importer.ImportInto(0, data)
                        importer.InputWarning = importerWarning
                        If change = "consent" Then
                            Assert.ThrowsException(Of OperationCanceledException)(Sub() importer.ConfirmInput())
                            Assert.AreEqual(1, consentChecks)
                            Assert.AreEqual(0, attempts)
                            Assert.AreEqual(0, writes.Count)
                            Return
                        End If
                        importer.ConfirmInput()
                        form.ckModelSelection.Checked = True
                        Dim flags = Array.Empty(Of String)()
                        attempts += 1
                        Dim fit = form.FitLmWorkbook(data, form.CaptureLmOptions(flags), Array.Empty(Of Integer)(), flags)
                        Dim report = fit(False, False)
                        Dim recorder As New DeferredRegressionPublication With {
                            .Confirm = Function(notice)
                                           StringAssert.Contains(notice, RegressionSelection.InferenceWarning)
                                           Return True
                                       End Function,
                            .CurrentOutputLimit = Function() If(change = "destination", 101L, 100L),
                            .Write = Sub(sheet, entry) writes.Add(entry)}
                        Using session As New WorksheetReportSession()
                            Dim rolesChanged As Boolean = False
                            session.BeginDetachedWorkbook(Sub()
                                If rolesChanged Then Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
                            End Sub)
                            session.CompleteWorkbook(report, importer)
                            Select Case change
                                Case "dropped" : contents(2, 4) = 99
                                Case "permuted"
                                    For column = 0 To 4
                                        Dim first = contents(1, column)
                                        contents(1, column) = contents(2, column)
                                        contents(2, column) = first
                                    Next
                                Case "omission" : contents(4, 4) = -1
                                Case "role" : rolesChanged = True
                            End Select
                            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() session.PublishWorkbook(form, recorder))
                            Assert.AreEqual(0, writes.Count)
                            If change = "destination" Then
                                recorder.CurrentOutputLimit = Function() 100L
                                session.ProjectWorkbook(fit(False, False))
                                session.PublishWorkbook(form, recorder)
                                Assert.IsTrue(writes.Count > 0)
                                Assert.AreEqual(100L, writes.Sum(Function(block) CLng(block.RowCount) * block.ColumnCount))
                            End If
                            Assert.AreEqual(1, acquisitions)
                            Assert.AreEqual(1, attempts)
                        End Using
                    End Using
                End Using
            Finally
                AppGlobals.gSettings = saved
            End Try
        End Sub)
    End Sub

    <TestMethod>
    Public Sub SW14NativeEditedOffsetRejectsRetainedPoissonPublication()
        RunNativeSelectionOnSta(Sub()
            Using form As New UiGLM("Generalized Linear Models", CInt(HelpTopic.GeneralizedLinearModelsGLM))
                form.cbFamily.SelectedItem = "Poisson"
                form.cbLink.SelectedItem = "Log"
                AuthorNumericEffect(form)
                Dim cells As Object(,) = {{"Y", "X", "Offset"}, {0, -1, -0.15}, {1, -1, 0.15}, {1, -1, -0.15}, {2, -1, 0.15},
                    {0, 1, -0.15}, {3, 1, 0.15}, {5, 1, -0.15}, {7, 1, 0.15}}
                Dim values As New RetainedRegressionValues()
                Dim read As Func(Of Integer, Integer, Integer, Object) = Function(role, column, row) cells(row - 1, column)
                Dim acquisitions = 0
                Dim operation As New WindowsImportOperation(1, Function(role)
                    acquisitions += 1
                    Return ExcelDnaDataImporter.ImportLegacySelection("Input!A1:C9", {"A1:A9", "B1:B9", "C1:C9"},
                        "Input", Function(column, row) values.Capture(role, column, row, read(role, column, row)))
                End Function, Nothing, verifyRetainedValues:=Sub() values.Verify(read))
                Dim data As New glmData With {.bOffset = True}
                operation.ImportInto(0, data)
                form.ckModelSelection.Checked = True
                Dim report = form.PrepareGlmWorkbook(data, False)
                Dim writes = 0
                Dim recorder As New DeferredRegressionPublication With {
                    .Confirm = Function(notice) True,
                    .CurrentOutputLimit = Function() AppGlobals.GetCurrentSettings().WorksheetOutputCells,
                    .Write = Sub(sheet, entry) writes += 1}
                Using session As New WorksheetReportSession()
                    session.BeginDetachedWorkbook(AddressOf operation.Verify)
                    session.CompleteWorkbook(report, operation)
                    cells(2, 2) = 0.22R
                    Assert.ThrowsException(Of DocumentLifecycleException)(Sub() session.PublishWorkbook(form, recorder))
                    Assert.AreEqual(0, writes)
                    Assert.AreEqual(1, acquisitions)
                End Using
            End Using
        End Sub)
    End Sub

    Private Shared Sub AssertRegressionChartBindings(selected As DeferredWorksheetWorkbook, ordinary As DeferredWorksheetWorkbook)
        Dim record = Function(book As DeferredWorksheetWorkbook, mode As String) As String()
                         Dim lines As New List(Of String)
                         book.Publish(Nothing, Sub()
                                              End Sub, Nothing, recording:=New DeferredRegressionPublication With {
                             .Confirm = Function(notice) True,
                             .CurrentOutputLimit = Function() AppGlobals.GetCurrentSettings().WorksheetOutputCells,
                             .Write = Sub(sheet, entry) RecordNativeWorksheetBlock(sheet, mode & "-published", entry),
                             .Draw = Sub(sheet, drawing)
                                         drawing.ReplaySeries?.Invoke(Sub(index, kind, name, x, y)
                                             Assert.AreEqual(x.Length, y.Length)
                                             Assert.IsTrue(x.All(Function(value) Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)))
                                             Assert.IsTrue(y.All(Function(value) Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)))
                                             Dim key = String.Join("|", sheet, drawing.Name, index.ToString(), kind.ToString(), name)
                                             Dim full As Func(Of Double, String) = Function(value) value.ToString("R", CultureInfo.InvariantCulture)
                                             Console.WriteLine(String.Join("|", "SW14 chart", mode, key, String.Join(",", x.Select(full)), String.Join(",", y.Select(full))))
                                             Dim format As Func(Of Double, String) = Function(value) value.ToString("G10", CultureInfo.InvariantCulture)
                                             lines.Add(String.Join("|", key, String.Join(",", x.Select(format)), String.Join(",", y.Select(format))))
                                         End Sub)
                                     End Sub})
                         Return lines.ToArray()
                     End Function
        Dim actual = record(selected, "selected")
        Assert.IsTrue(actual.Length > 0)
        CollectionAssert.AreEqual(record(ordinary, "ordinary"), actual)
    End Sub

    Private Shared Sub AuthorNumericEffect(form As UiGLM)
        form.lbY.Items.Add("Y")
        form.lbSelectedVariables.Items.Add("X")
        form.lbSelectedVariables.SetSelected(0, True)
        GetType(UiGLM).GetMethod("btAddEffect_Click", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).
            Invoke(form, {form.btAddEffect, Global.System.EventArgs.Empty})
        Assert.AreEqual(1, form.lbSelectedEffectsList.Items.Count)
    End Sub

    Private Shared Function NativeSelectionValues(book As DeferredWorksheetWorkbook, caption As String,
                                                  Optional selection As Boolean = True,
                                                  Optional omitSelectionTables As Boolean = False) As Object()
        Assert.AreEqual(If(selection, RegressionSelection.InferenceWarning, Nothing), book.TruncatedOutputNotice)
        Dim sheet = book.ReportSheets.Single(Function(item) item.Name = caption)
        Dim budget As Long?, required As Long, retained As Long, omitted As String = Nothing
        Dim blocks = DeferredWorksheetWorkbook.PlanSheetValues(sheet, budget, required, retained, omitted)
        Assert.IsNull(omitted)
        Dim mode = If(selection, "selected-planned", "ordinary-planned")
        For Each block In blocks
            RecordNativeWorksheetBlock(caption, mode, block)
        Next
        Dim tables = blocks.Select(Function(block) TryCast(block.Artifact, OutputTableArtifact)).Where(Function(table) table IsNot Nothing)
        If omitSelectionTables Then
            tables = tables.Where(Function(table)
                Dim heading = TryCast(table.Model.Values(0, 0), String)
                Return heading <> "Model selection" AndAlso heading <> "Accepted selection path" AndAlso heading <> "Considered moves"
            End Function)
        End If
        Return tables.SelectMany(Function(table) table.Model.Values.Cast(Of Object)()).ToArray()
    End Function

    Private Shared Sub RecordNativeWorksheetBlock(sheet As String, mode As String, block As OutputBlockPlacement)
        Dim table = TryCast(block.Artifact, OutputTableArtifact)
        If table Is Nothing OrElse Not block.IsPlaced Then Return
        Dim values = table.Model.Values
        Dim cells As New List(Of String)
        For row As Integer = 0 To block.RowCount - 1
            For col As Integer = 0 To block.ColumnCount - 1
                Dim value = values(row, col)
                If value Is Nothing Then
                    cells.Add("Blank:")
                Else
                    Dim display = If(TypeOf value Is Double, DirectCast(value, Double).ToString("R", CultureInfo.InvariantCulture), Convert.ToString(value, CultureInfo.InvariantCulture))
                    cells.Add(value.GetType().Name & ":" & Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(display)))
                End If
            Next
        Next
        Console.WriteLine(String.Join("|", "SW14 cells", mode, sheet, block.ArtifactId, block.Index.ToString(),
            block.Bounds.StartRow.ToString(), block.Bounds.StartColumn.ToString(), block.RowCount.ToString(), block.ColumnCount.ToString(),
            String.Join(",", cells)))
    End Sub

    Private Shared Sub AssertNativeNumericParity(selected As Object(), ordinary As Object())
        Assert.AreEqual(ordinary.Length, selected.Length)
        For i As Integer = 0 To selected.Length - 1
            If TypeOf ordinary(i) Is Double AndAlso TypeOf selected(i) Is Double Then
                Dim expected = CDbl(ordinary(i)), actual = CDbl(selected(i))
                If Double.IsNaN(expected) Then
                    Assert.IsTrue(Double.IsNaN(actual))
                ElseIf Not Double.IsInfinity(expected) Then
                    Assert.AreEqual(expected, actual, 1.0E-8R * Math.Max(1.0R, Math.Abs(expected)), $"cell {i}")
                Else
                    Assert.AreEqual(expected, actual)
                End If
            ElseIf TypeOf ordinary(i) Is String AndAlso CStr(ordinary(i)).StartsWith("Computational time", StringComparison.Ordinal) Then
                Assert.IsTrue(TypeOf selected(i) Is String AndAlso CStr(selected(i)).StartsWith("Computational time", StringComparison.Ordinal))
            Else
                Assert.AreEqual(ordinary(i), selected(i), $"cell {i}")
            End If
        Next
    End Sub

    Private Shared Sub RunNativeSelectionOnSta(check As Action)
        Dim failure As Exception = Nothing
        Dim runner As New Threading.Thread(Sub()
            Try
                check()
            Catch ex As Exception
                failure = ex
            End Try
        End Sub)
        runner.SetApartmentState(Threading.ApartmentState.STA)
        runner.Start()
        Assert.IsTrue(runner.Join(TimeSpan.FromSeconds(30)))
        If failure IsNot Nothing Then System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw()
    End Sub

    <TestMethod>
    Public Sub SW4NativeFixedDispersionControlsValidateOnSta()
        Dim failure As Exception = Nothing
        Dim runner As New Threading.Thread(Sub()
            Try
                Threading.Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("sk-SK")
                Using form As New UiGLM("Generalized Linear Models", CInt(HelpTopic.GeneralizedLinearModelsGLM))
                    form.cbFamily.SelectedItem = "Negative Binomial"
                    form.cbLink.SelectedItem = "Log"
                    Assert.AreEqual("Negative Binomial", form.cbFamily.SelectedItem)
                    Dim reader = GetType(UiGLM).GetMethod("ReadRegressionSettings", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic)
                    Dim capture As Func(Of RegressionOptions) =
                        Function() DirectCast(reader.Invoke(form, {RegressionAnalysisKind.GeneralizedLinearModel}), RegressionOptions)
                    form.tbDispersionParameterNB2.Text = ""
                    Assert.AreEqual(1.0R, capture().Dispersion.Value)
                    form.tbDispersionParameterNB2.Text = "2,5"
                    Assert.AreEqual(2.5R, capture().Dispersion.Value)
                    For Each invalid In {"-1", "0", "NaN", "infinity", "invalid"}
                        form.tbDispersionParameterNB2.Text = invalid
                        Dim fault = Assert.ThrowsException(Of Reflection.TargetInvocationException)(Sub() capture())
                        StringAssert.Contains(fault.InnerException.Message.ToLowerInvariant(), "dispersion")
                    Next
                    form.tbDispersionParameterNB2.Text = "1"
                    form.cbLink.SelectedItem = "Power"
                    form.tbPower.Text = "0"
                    Dim powerFault = Assert.ThrowsException(Of Reflection.TargetInvocationException)(Sub() capture())
                    StringAssert.Contains(powerFault.InnerException.Message, "Power exponent")
                End Using
            Catch ex As Exception
                failure = ex
            End Try
        End Sub)
        runner.SetApartmentState(Threading.ApartmentState.STA)
        runner.Start()
        Assert.IsTrue(runner.Join(TimeSpan.FromSeconds(30)))
        If failure IsNot Nothing Then Throw failure
    End Sub

    <DataTestMethod>
    <DataRow(False)><DataRow(True)>
    Public Sub WindowsLmOptionsAndDeferredPublisherUseActualWeightFit(reordered As Boolean)
        Dim failure As Exception = Nothing
        Dim runner As New Threading.Thread(Sub()
            Try
                Using form As New UiGLM("Linear Model", CInt(HelpTopic.MultipleLinearRegressionLM))
                    form.lbY.Items.Add("Y")
                    form.lbSelectedEffectsList.Items.Add("X")
                    form.cbLmWeightMethod.SelectedIndex = CInt(LinearModelWeightMethod.AbsoluteResidualSd) - 1
                    form.ckLmAuxIntercept.Checked = False
                    form.cbLmSe.SelectedIndex = CInt(LinearModelCovariance.HC3)
                    form.ckLmOutputWeights.Checked = True
                    form.ckResidualsLM.Checked = False
                    Dim weightingKeys = If(reordered, {"Z"}, {"X"})
                    Dim options = form.CaptureLmOptions(weightingKeys)
                    Assert.IsTrue(form.ckIntercept.Checked)
                    Assert.AreEqual(LinearModelWeightScaling.MeanOne, options.Weighting.Scaling)
                    Assert.IsFalse(options.Weighting.IncludeAuxiliaryIntercept)
                    Dim response As Double() = {5, 8, 7, 10, 14, 10, 18, 14, 24, 16}
                    Dim names = If(reordered, {"Y", "X", "Z"}, {"Y", "X"})
                    Dim cells(10, names.Length - 1) As Object
                    For i = 0 To names.Length - 1
                        cells(0, i) = names(i)
                    Next
                    For i = 0 To response.Length - 1
                        Dim x = If(reordered, 10 - i, i + 1)
                        cells(i + 1, 0) = response(x - 1)
                        cells(i + 1, 1) = CDbl(x)
                        If reordered AndAlso i <> 3 Then cells(i + 1, 2) = CDbl(x)
                    Next
                    Dim data As New glmData
                    Dim importer As New WindowsImportOperation(1, Function(index) CoreDataTable.FromObjectMatrix(cells, names), Nothing)
                    importer.ImportInto(0, data)
                    Assert.AreEqual(If(reordered, 9, 10), data.nRows)
                    Dim fitted = form.FitLmWorkbook(data, options, {If(reordered, 2, 1)}, weightingKeys)
                    Assert.AreEqual(2, fitted(False, False).ReportSheets.Count)
                    Dim workbook = fitted(True, True)
                    Assert.AreEqual(1, workbook.ReportSheets.Single(Function(sheet) sheet.Name = "Weighted residual plot").Drawings.Count)
                    Dim recorded As New List(Of Object(,))
                    For Each sheet In workbook.ReportSheets
                        Dim available As Long?, requested As Long, retained As Long, omitted As String = Nothing
                        Dim plan = DeferredWorksheetWorkbook.PlanSheetValues(sheet, available, requested, retained, omitted)
                        Assert.IsNull(omitted)
                        recorded.AddRange(plan.Select(Function(block) DirectCast(block.Artifact, OutputTableArtifact).Model.Values))
                    Next
                    Dim values = recorded.Single(Function(grid) Equals(grid(0, 0), "Initial fitted response"))
                    If Not reordered Then
                        Assert.AreEqual(6.452579827864R, CDbl(values(1, 5)), 1.0E-10R)
                        Assert.IsTrue(recorded.Any(Function(grid) grid.Cast(Of Object)().OfType(Of Double)().
                            Any(Function(value) Math.Abs(value - 0.2834005173893R) < 1.0E-10R)))
                    End If
                    Assert.IsTrue(recorded.Any(Function(grid) grid.Cast(Of Object)().Contains("HC3 Std. Error")))
                    Dim dataSheet = workbook.ReportSheets.Single(Function(sheet) sheet.Name = "Data")
                    Dim budget As Long?, requestedCells As Long, retainedCells As Long, firstOmitted As String = Nothing
                    Dim dataPlan = DeferredWorksheetWorkbook.PlanSheetValues(dataSheet, budget, requestedCells, retainedCells, firstOmitted)
                    Assert.AreEqual(requestedCells, retainedCells)
                    Dim cap As Long? = 27
                    requestedCells = 0 : retainedCells = 0
                    Dim capped = DeferredWorksheetWorkbook.PlanSheetValues(dataSheet, cap, requestedCells, retainedCells, firstOmitted)
                    Assert.AreEqual(27L, retainedCells)
                    Assert.IsNotNull(firstOmitted)
                    Assert.AreEqual(27L, capped.Sum(Function(block) CLng(block.RowCount) * block.ColumnCount))
                    Dim rowIds = DirectCast(dataPlan.Single(Function(block) block.Bounds.StartRow = 2 AndAlso block.Bounds.StartColumn = 1).Artifact,
                                            OutputTableArtifact).Model.Values
                    Dim refitCells(10, 2) As Object
                    refitCells(0, 0) = "Y" : refitCells(0, 1) = "X" : refitCells(0, 2) = "Exported"
                    For i = 1 To 10
                        refitCells(i, 0) = cells(i, 0)
                        refitCells(i, 1) = cells(i, 1)
                    Next
                    For i = 0 To data.nRows - 1
                        Dim row = CInt(rowIds(i, 0))
                        Assert.IsInstanceOfType(values(i + 1, 5), GetType(Double))
                        refitCells(row - 1, 2) = values(i + 1, 5)
                    Next
                    Dim suppliedData As New glmData With {.bWeights = True}
                    importer = New WindowsImportOperation(1,
                        Function(index) CoreDataTable.FromObjectMatrix(refitCells, {"Y", "X", "Exported"}), Nothing)
                    importer.ImportInto(0, suppliedData)
                    form.lbWeights.Items.Add("Exported")
                    form.cbLmWeightMethod.SelectedIndex = CInt(LinearModelWeightMethod.Supplied) - 1
                    Dim supplied = form.CaptureLmOptions(Array.Empty(Of String)())
                    Assert.AreEqual(LinearModelWeightScaling.Original, supplied.Weighting.Scaling)
                    Dim refit = form.FitLmWorkbook(suppliedData, supplied, Array.Empty(Of Integer)(), Array.Empty(Of String)())(True, True)
                    Dim refitBlocks As New List(Of Object(,))
                    For Each sheet In refit.ReportSheets
                        budget = Nothing
                        Dim plan = DeferredWorksheetWorkbook.PlanSheetValues(sheet, budget, requestedCells, retainedCells, firstOmitted)
                        refitBlocks.AddRange(plan.Select(Function(block) DirectCast(block.Artifact, OutputTableArtifact).Model.Values))
                    Next
                    Dim refitValues = refitBlocks.Single(Function(grid) Equals(grid(0, 0), "Initial fitted response"))
                    For row = 1 To data.nRows
                        For col = 5 To 7
                            Assert.AreEqual(CDbl(values(row, col)), CDbl(refitValues(row, col)), 1.0E-12R)
                        Next
                    Next
                    Dim originalCoefficients = recorded.Single(Function(grid) grid.Cast(Of Object)().Contains("HC3 Std. Error"))
                    Dim refitCoefficients = refitBlocks.Single(Function(grid) grid.Cast(Of Object)().Contains("HC3 Std. Error"))
                    Dim originalNumbers = originalCoefficients.Cast(Of Object)().OfType(Of Double)().ToArray()
                    Dim refitNumbers = refitCoefficients.Cast(Of Object)().OfType(Of Double)().ToArray()
                    Assert.AreEqual(originalNumbers.Length, refitNumbers.Length)
                    For i = 0 To originalNumbers.Length - 1
                        Assert.AreEqual(originalNumbers(i), refitNumbers(i), 1.0E-12R)
                    Next
                    Dim controls = form.TabPageOptions_LinearModel.Controls.Cast(Of Windows.Forms.Control)().ToArray()
                    For i = 0 To controls.Length - 1
                        For j = i + 1 To controls.Length - 1
                            Assert.IsFalse(controls(i).Bounds.IntersectsWith(controls(j).Bounds), controls(i).Name & " and " & controls(j).Name)
                        Next
                    Next
                    Assert.IsTrue(form.cbLmWeightMethod.TabIndex < form.lbLmWeightPredictors.TabIndex)
                End Using
            Catch ex As Exception
                failure = ex
            End Try
        End Sub)
        runner.SetApartmentState(Threading.ApartmentState.STA)
        runner.Start()
        Assert.IsTrue(runner.Join(TimeSpan.FromSeconds(15)))
        If failure IsNot Nothing Then Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw()
    End Sub

    <DataTestMethod>
    <DataRow("LM-ordinary", "")><DataRow("LM-alternate", "")><DataRow("Gaussian-ordinary", "")><DataRow("Gaussian-alternate", "")><DataRow("Binomial-ordinary", "")><DataRow("Binomial-alternate", "")>
    <DataRow("LM-ordinary", "sk-SK")><DataRow("LM-alternate", "sk-SK")><DataRow("Gaussian-ordinary", "sk-SK")><DataRow("Gaussian-alternate", "sk-SK")><DataRow("Binomial-ordinary", "sk-SK")><DataRow("Binomial-alternate", "sk-SK")>
    Public Sub ShippingAdapterAndTableWriterConsumeFamilyProjection(name As String, culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim f = LinearBinomialRegressionFixture.Fit(name), linear = name.StartsWith("LM"), alternate = name.EndsWith("alternate")
            Dim req = LinearBinomialRegressionPolicyTests.Request(f, linear, name.StartsWith("Binomial"), alternate, Not (linear AndAlso alternate), vectors:=Not linear OrElse alternate)
            Dim raw As New glmData With {.RowIds = f.Ids, .bOffset = Not linear, .bWeights = Not linear OrElse alternate,
                .OffsetData = f.Offset, .WeightData = f.Weights, .OffsetVarName = "offset", .WeightVarName = "weight"}
            Dim request = WindowsRegressionRequestAdapter.Capture(req.Kind, "y", raw, f.Data, f.Names, req.Primary.Effects, req.Options)
            Dim intent = LinearBinomialRegressionPolicy.Project(request, If(linear AndAlso alternate, TermSumOfSquaresType.TypeI, TermSumOfSquaresType.TypeIII))
            Assert.IsTrue(intent.Validation.IsValid, String.Join("; ", intent.Validation.Diagnostics.Select(Function(d) d.Code & ": " & d.Message)))
            Dim report = Global.BESHStatNG.Excel.Common.LinearBinomialRegressionPolicy.Compose(intent, f.Tables, Enumerable.Range(0, f.Fitted.GetLength(0)).Select(Function(i) f.Fitted(i, 0)).ToArray(), f.Residual, f.Converged, If(linear, 0.05, 0.1))
            CollectionAssert.AreEqual(f.Ids, report.Rows.RowIds)
            Dim oldWriter As New MemoryWriter, projectedWriter As New MemoryWriter
            Dim originalTables As New ProcessListofResultTables(f.Tables), projectedTables As New ProcessListofResultTables(report.LegacyTables())
            originalTables.writeToSheet(oldWriter, True)
            projectedTables.writeToSheet(projectedWriter, True)
            SameBlocks(oldWriter.Blocks, projectedWriter.Blocks)
            oldWriter = New MemoryWriter : projectedWriter = New MemoryWriter
            oldWriter.write(f.Residual) : projectedWriter.write(report.Rows.Residuals)
            SameBlocks(oldWriter.Blocks, projectedWriter.Blocks)
            oldWriter = New MemoryWriter : projectedWriter = New MemoryWriter
            oldWriter.write(Enumerable.Range(0, f.Fitted.GetLength(0)).Select(Function(i) f.Fitted(i, 0)).ToArray(), True)
            projectedWriter.write(report.Rows.Fitted)
            SameBlocks(oldWriter.Blocks, projectedWriter.Blocks)
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    Private Shared Sub SameBlocks(a As List(Of ResultTableOutputBlock), b As List(Of ResultTableOutputBlock))
        Assert.AreEqual(a.Count, b.Count)
        For i = 0 To a.Count - 1
            Assert.AreEqual(a(i).StartRow, b(i).StartRow) : Assert.AreEqual(a(i).StartColumn, b(i).StartColumn)
            Dim x = a(i).Model, y = b(i).Model
            Assert.AreEqual(x.HeaderTopRows, y.HeaderTopRows) : Assert.AreEqual(x.HeaderLeftColumns, y.HeaderLeftColumns)
            Assert.AreEqual(x.TitleRows, y.TitleRows) : Assert.AreEqual(x.FooterRows, y.FooterRows)
            Assert.AreEqual(x.IsResultTable, y.IsResultTable)
            CollectionAssert.AreEqual(x.PvalueColumns, y.PvalueColumns)
            CollectionAssert.AreEqual(x.PvalueCells, y.PvalueCells)
            CollectionAssert.AreEqual(x.Values.Cast(Of Object)().ToArray(), y.Values.Cast(Of Object)().ToArray())
        Next
    End Sub

    <TestMethod>
    Public Sub PostFitClassificationUsesCurrentOptionsAndUnchangedFacade()
        Dim f = LinearBinomialRegressionFixture.Fit("Binomial-ordinary"), request = LinearBinomialRegressionPolicyTests.Request(f, False, True, False)
        Dim y = Enumerable.Range(0, f.Data.GetLength(0)).Select(Function(i) f.Data(i, 0)).ToArray()
        Dim p = Enumerable.Range(0, f.Data.GetLength(0)).Select(Function(i) f.Fitted(i, 0)).ToArray()
        Dim current = request.Options : current.Classification = True : current.Threshold = 0.7
        current.Calibration = True : current.CalibrationBins = 5 : current.ThresholdTable = True : current.Brier = True
        Dim classification = BinaryClassificationReporting.ComposeGlmReport(y, p, f.Weights, current, Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.ComputeWeightedEventRate(y, f.Weights))
        Dim plan As New LinearBinomialClassificationPlan(request, current, classification)
        current.Threshold = 0.1 : current.Calibration = False
        Assert.AreEqual(0.7, plan.Options.Threshold) : Assert.IsFalse(request.Options.Classification)
        CollectionAssert.AreEqual(f.Ids, plan.RowIds)
        CollectionAssert.AreEqual({"ROC", "Calibration"}, plan.ChartHooks.ToArray())
        Dim a As New MemoryWriter, b As New MemoryWriter
        Dim originalTables As New ProcessListofResultTables(classification.LegacyTables()), projectedTables As New ProcessListofResultTables(plan.LegacyTables())
        originalTables.writeToSheet(a, True)
        projectedTables.writeToSheet(b, True)
        SameBlocks(a.Blocks, b.Blocks)
    End Sub

    <TestMethod>
    Public Sub StrictDiagnosticsStayObservationalInShippingAdapter()
        Dim f = RegressionWorkflowFixture.Load("glm_gaussian_full.csv"), raw As New glmData With {.RowIds = f.Ids, .bWeights = True, .WeightData = f.Weights, .WeightVarName = "weight"}
        raw.WeightData(0) = -1
        Dim request = WindowsRegressionRequestAdapter.Capture(RegressionAnalysisKind.LinearModel, "y", raw, f.Data, f.Names,
            RegressionEffectModel.FromProjection(f.Names.Skip(1), New Dictionary(Of String, TermSpec)), New RegressionOptions)
        Dim intent = LinearBinomialRegressionPolicy.Project(request)
        Assert.IsFalse(intent.Validation.IsValid)
        Assert.IsTrue(intent.Validation.Diagnostics.Any(Function(d) d.FieldPath = "weights"))
    End Sub

    <DataTestMethod>
    <DataRow(1)>
    <DataRow(3)>
    Public Sub LinearModelNativePreparationAndWorksheetFunctionsPreserveOfficeHandControl(ssType As Integer)
        Dim response() As Double = {1, 3, 4, 8, 9}
        Dim selected(,) As Object = {{1R, 0R}, {3R, 1R}, {4R, 2R}, {8R, 3R}, {9R, 4R}}
        Dim physicalRows = {4, 5, 7, 8, 9}
        Dim catalog = RegressionVariableCatalog.Build({"X"}, {"X"})
        Dim spec As RegressionFormulaDesignSpec = Nothing, errorMessage As String = Nothing
        Assert.IsTrue(RegressionFormulaParser.TryParseFormulaToDesignSpec("'X'", catalog, spec, errorMessage), errorMessage)
        Dim raw As New glmData With {.FinalData = selected, .nRows = 5, .nCols = 2, .RowIds = physicalRows}
        Dim data(,) As Double = Nothing, names() As String = Nothing, groups As Dictionary(Of String, Integer()) = Nothing
        RegressionDesignCore.BuildExpandedLmDataMatrix(raw, "Y", spec.EffectItems, spec.TermSpecs, True, data, names, groups)
        Dim request = WindowsRegressionRequestAdapter.Capture(RegressionAnalysisKind.LinearModel, "Y", raw, data, names,
            RegressionEffectModel.FromProjection(spec.EffectItems, spec.TermSpecs, True),
            New RegressionOptions With {.Alpha = 0.1, .Residuals = True})
        Dim intent = LinearBinomialRegressionPolicy.Project(request, CType(ssType, TermSumOfSquaresType), groups)
        Assert.IsTrue(intent.Validation.IsValid)
        Dim native As New LinearModel()
        LinearBinomialRegressionPolicy.ConfigureUdfFit(native, request.Options)
        native.Data(request.Primary.Data, request.Primary.Names, request.Primary.RowIds)
        native.Fit(intent.IncludeIntercept, intent.TermGroups, intent.SumOfSquares)
        Dim report = LinearBinomialRegressionPolicy.Compose(intent, native.wrapResults(), native.Fitted, native.AllResiduals_toPrint)
        CollectionAssert.AreEqual(physicalRows, report.Rows.RowIds)
        Assert.AreEqual(0.1R, report.ActualFitAlpha, 0.0R)
        Assert.AreEqual(0.8R, native.results.Coeffs_est(0), 0.00000000001R)
        Assert.AreEqual(2.1R, native.results.Coeffs_est(1), 0.00000000001R)
        Dim scope = If(ssType = 1, "type1", "type3")
        Dim y(4, 0) As Object, x(4, 0) As Object
        For row As Integer = 0 To 4
            y(row, 0) = response(row)
            x(row, 0) = selected(row, 1)
        Next
        Dim handle = Udfs.LinearModelUDFs.LM_FIT(y, x, "X", formula:="'X'", formulaAddressing:="names", alpha:=0.1R)
        Assert.IsInstanceOfType(handle, GetType(String))
        Try
            Dim summary = DirectCast(Udfs.LinearModelUDFs.LM_SUMMARY(handle), Object(,))
            Dim anova = DirectCast(Udfs.LinearModelUDFs.LM_ANOVA(handle, scope), Object(,))
            Assert.AreEqual(0.8R, CDbl(summary(1, 2)), 0.00000000001R)
            Assert.IsTrue(anova.Cast(Of Object)().Any(Function(value) TypeOf value Is Double AndAlso
                Math.Abs(CDbl(value) - 44.1R) < 0.00000000001R))
            Dim folder = Environment.GetEnvironmentVariable("BESHSTAT_LINEAR_MODEL_NATIVE_CAPTURES")
            If Not String.IsNullOrEmpty(folder) Then
                Directory.CreateDirectory(folder)
                Dim artifacts = OutputDocument.FromAnalysis(report.Document).Artifacts.ToList()
                artifacts.Add(New OutputTableArtifact("compiled-worksheet-coefficients", New ResultTableOutputModel(summary)))
                artifacts.Add(New OutputTableArtifact("compiled-worksheet-term-anova", New ResultTableOutputModel(anova)))
                Dim rows(4, 3) As Object
                For row As Integer = 0 To 4
                    rows(row, 0) = physicalRows(row)
                    rows(row, 1) = data(row, 1)
                    rows(row, 2) = native.Fitted(row)
                    rows(row, 3) = native.Residuals(row)
                Next
                artifacts.Add(New OutputTableArtifact("compiled-native-row-axis", New ResultTableOutputModel(rows)))
                File.WriteAllText(Path.Combine(folder, "native-" & scope & ".json"),
                    PortableOutputCodec.WriteDocument(New OutputDocument(artifacts)))
            End If
        Finally
            Udfs.LinearModelUDFs.LM_DROP(handle)
        End Try
    End Sub

    <TestMethod>
    Public Sub LinearModelWorksheetAnovaPreservesTinyOverallAndTermTails()
        Dim y(19, 0) As Object, x(19, 0) As Object
        For i As Integer = 0 To 19
            x(i, 0) = CDbl(i)
            y(i, 0) = 1.0R + 2.0R * i + If(i Mod 2 = 0, 0.01R, -0.01R)
        Next
        Dim handle = Udfs.LinearModelUDFs.LM_FIT(y, x, "X", formula:="'X'", formulaAddressing:="names")
        Assert.IsInstanceOfType(handle, GetType(String))
        Try
            Dim artifacts As New List(Of OutputArtifact)
            For Each scope In {"overall", "type1", "type3"}
                Dim table = DirectCast(Udfs.LinearModelUDFs.LM_ANOVA(handle, scope), Object(,))
                Assert.AreEqual(24117736.5R, CDbl(table(2, 4)), 0.00001R, scope)
                Dim displayedTail = PValuePresentation.FormatForDisplay(1.33258798660923825E-56R,
                    Global.BESHStatNG.AppInfrastructure.AppGlobals.PValuePresentation)
                Assert.AreEqual(displayedTail, CStr(table(2, 5)), scope)
                artifacts.Add(New OutputTableArtifact("compiled-worksheet-tail-" & scope, New ResultTableOutputModel(table)))
            Next
            Dim folder = Environment.GetEnvironmentVariable("BESHSTAT_LINEAR_MODEL_NATIVE_CAPTURES")
            If Not String.IsNullOrEmpty(folder) Then
                Directory.CreateDirectory(folder)
                File.WriteAllText(Path.Combine(folder, "native-tiny-tail.json"),
                    PortableOutputCodec.WriteDocument(New OutputDocument(artifacts)))
            End If
        Finally
            Udfs.LinearModelUDFs.LM_DROP(handle)
        End Try
    End Sub
End Class
