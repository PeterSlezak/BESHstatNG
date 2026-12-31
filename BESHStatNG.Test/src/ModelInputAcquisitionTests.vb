Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports System.Reflection.Emit
Imports BESHStatNG
Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.CausalInference
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ModelInputAcquisitionTests
    Private Shared Function Legacy(addresses As String(), matrix As Object(,)) As CoreDataTable
        Return ExcelDnaDataImporter.ImportLegacySelection("selected original", addresses, "Data",
            Function(column, row) matrix(row - 1, column))
    End Function

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub RegressionRolePlanPreservesExactRowsOffsetAndWeights(whole As Boolean)
        Dim selected = If(whole, {"A:A", "B:B", "C:C", "D:D"}, {"A1:A9", "B1:B9", "C1:C9", "D1:D9"})
        Dim metadata As Integer, reads As Integer
        Dim planned = ExcelDnaDataImporter.PlanImportSelections({selected}, {False},
            Function(role, address)
                metadata += 1
                Return If(address.StartsWith("B", StringComparison.Ordinal), 9, 8)
            End Function)
        CollectionAssert.AreEqual({"A1:A9", "B1:B9", "C1:C9", "D1:D9"}, planned(0))
        Dim matrix As Object(,) = {{"y", "x", "offset", "weight"}, {1.0, 10.0, 0.1, 1.0},
            {2.0, Nothing, 0.2, 2.0}, {3.0, 30.0, 0.3, 3.0}, {4.0, 40.0, Nothing, 4.0},
            {5.0, 50.0, 0.5, 5.0}, {6.0, 60.0, 0.6, Nothing}, {7.0, 70.0, 0.7, 7.0},
            {Nothing, 99.0, Nothing, Nothing}}
        Dim operation As New WindowsImportOperation(1,
            Function(index)
                Assert.AreEqual(If(whole, 4, 0), metadata, "All selected-column bounds precede payload.")
                reads += 1
                Return Legacy(planned(index), matrix)
            End Function, Nothing)
        Dim target As New glmData With {.bOffset = True, .bWeights = True}
        operation.ImportInto(0, target)
        CollectionAssert.AreEqual({2, 4, 6, 8}, target.RowIds)
        CollectionAssert.AreEqual({0.1, 0.3, 0.5, 0.7}, target.OffsetData)
        CollectionAssert.AreEqual({1.0, 3.0, 5.0, 7.0}, target.WeightData)
        CollectionAssert.AreEqual({1.0, 10.0, 3.0, 30.0, 5.0, 50.0, 7.0, 70.0}, target.DataDbl.Cast(Of Double)().ToArray())
        Assert.AreEqual(1, reads)
    End Sub

    <DataTestMethod><DataRow(False, False)><DataRow(True, False)><DataRow(False, True)><DataRow(True, True)>
    Public Sub PreparedPsmRolesIntersectOriginalRowsAndIgnoreDisabledScore(whole As Boolean, supplied As Boolean)
        Dim model As Object(,) = {{"t", "x"}, {1.0, 1.1}, {0.0, Nothing}, {1.0, 1.3},
            {0.0, 1.4}, {1.0, 1.5}, {0.0, 1.6}, {1.0, 1.7}}
        Dim outcome As Object(,) = {{"y"}, {10.0}, {7.0}, {Nothing}, {6.0}, {9.0}, {8.0}, {11.0}}
        Dim score As Object(,) = {{"score"}, {0.2}, {0.3}, {0.35}, {Nothing}, {0.4}, {0.5}, {0.6}}
        Dim ids As Object(,) = {{"id"}, {"duplicate"}, {"duplicate"}, {"fourth"}, {"fifth"}, {Nothing}, {"seventh"}, {"eighth"}}
        Dim exact As Object(,) = {{"exact"}, {"A"}, {"B"}, {"A"}, {"B"}, {"A"}, {"B"}, {Nothing}}
        Dim matrices As New List(Of Object(,)) From {model, outcome}
        Dim selections As New List(Of String()) From {New String() {"A:A", "B:B"}, New String() {"C:C"}}
        If supplied Then
            matrices.Add(score) : selections.Add({"D:D"})
        End If
        matrices.Add(ids) : selections.Add({"E:E"})
        matrices.Add(exact) : selections.Add({"F:F"})
        If Not whole Then selections = selections.Select(Function(columns) columns.Select(Function(c) c.Substring(0, 1) & "1:" & c.Substring(0, 1) & "8").ToArray()).ToList()
        Dim metadata As Integer
        Dim planned = ExcelDnaDataImporter.PlanImportSelections(selections.ToArray(), selections.Select(Function(value) False).ToArray(),
            Function(role, address)
                metadata += 1
                Return 8
            End Function)
        Dim acquired As New List(Of Integer)
        Dim operation As New WindowsImportOperation(matrices.Count,
            Function(index)
                Assert.AreEqual(If(whole, If(supplied, 6, 5), 0), metadata)
                acquired.Add(index)
                Return Legacy(planned(index), matrices(index))
            End Function, Nothing)
        Dim spec As New PsmDataImportSpec With {.TreatmentKey = "t", .OutcomeKey = "y", .IdKey = "id",
            .ExactGroupKeys = New List(Of String) From {"exact"}, .SuppliedScoreKey = "stale-score-key",
            .ScoreMethod = If(supplied, PsmScoreMethod.Supplied, PsmScoreMethod.LogisticRegression)}
        Dim target As New psmData With {.RawCovariateKeys = New List(Of String) From {"x"},
            .EffectiveEffectItems = New List(Of Object) From {"x"}, .PropensityTermSpecs = New Dictionary(Of String, TermSpec)(StringComparer.Ordinal)}
        target.ImportPreparedWorksheetRoles(spec, operation)
        Dim expectedRows = If(supplied, {2, 7}, {2, 5, 7})
        CollectionAssert.AreEqual(expectedRows, target.RowIds)
        CollectionAssert.AreEqual(expectedRows, target.AlignedAxis.SourceRowIds())
        CollectionAssert.AreEqual(expectedRows, target.OutcomeData.RowIds)
        CollectionAssert.AreEqual(expectedRows, target.IdData.RowIds)
        CollectionAssert.AreEqual(expectedRows, target.ExactGroupData.RowIds)
        CollectionAssert.AreEqual(Enumerable.Range(0, matrices.Count).ToArray(), acquired)
        CollectionAssert.AreEqual(If(supplied, {10.0, 8.0}, {10.0, 6.0, 8.0}), target.OutcomeData.DataDbl.Cast(Of Double)().ToArray())
        If supplied Then
            CollectionAssert.AreEqual({0.2, 0.5}, target.SuppliedScoreData.DataDbl.Cast(Of Double)().ToArray())
        Else
            Assert.IsNull(target.SuppliedScoreData, "A retained disabled selector must not acquire score data.")
        End If
    End Sub

    <TestMethod>
    Public Sub PreparedWorksheetExactRoleRetainsNumericTextAndCaseIdentity()
        Dim model As Object(,) = {{"t", "x"}, {1.0R, 1.0R}, {0.0R, 2.0R}, {1.0R, 3.0R}, {0.0R, 4.0R},
            {1.0R, 5.0R}, {0.0R, 6.0R}}
        Dim exact As Object(,) = {{"site", "code"}, {"A | B", 1}, {"A | B", 1.0R}, {"A | B", "1"}, {"A | B", "1"},
            {"a | b", 1.0R}, {"A | B ", 1.0R}}
        Dim spec As New PsmDataImportSpec With {.TreatmentKey = "t",
            .ExactGroupKeys = New List(Of String) From {"site", "code"}}
        Dim data As New psmData With {.RawCovariateKeys = New List(Of String) From {"x"},
            .EffectiveEffectItems = New List(Of Object) From {"x"}, .PropensityTermSpecs = New Dictionary(Of String, TermSpec)}
        Dim operation As New WindowsImportOperation(2, Function(role)
            If role = 0 Then Return Legacy({"A11:A17", "B11:B17"}, model)
            Return Legacy({"C11:C17", "D11:D17"}, exact)
        End Function, Nothing)
        data.ImportPreparedWorksheetRoles(spec, operation)
        Dim keys = data.Input.ExactGroupKeys
        Assert.AreEqual(keys(0), keys(1))
        Assert.AreEqual(keys(2), keys(3))
        Assert.AreEqual(4, keys.Distinct(StringComparer.Ordinal).Count())
        Assert.AreEqual("""A | B"" | 1", data.Input.ExactGroupLabels(0))
        Assert.AreEqual("""A | B"" | ""1""", data.Input.ExactGroupLabels(2))
        Assert.AreNotEqual(PsmExactGroup.FromCells({9007199254740992L}).Key, PsmExactGroup.FromCells({9007199254740993L}).Key)
        Assert.AreEqual(PsmExactGroup.FromCells({0.0R}).Key, PsmExactGroup.FromCells({-0.0R}).Key)
        Assert.AreEqual(PsmExactGroup.FromCells({0.125D}).Key, PsmExactGroup.FromCells({0.125R}).Key)
    End Sub

    <DataTestMethod><DataRow("A:A", "B:B")><DataRow("$A:$A", "$B:$B")>
    <DataRow("$A$1:$A$1048576", "$B$1:$B$1048576")><DataRow("A1:A7", "B1:B7")>
    Public Sub SurvivalFormReferenceUsesOneOwnerAndPreservesRoleOrder(time As String, status As String)
        Const qualifier As String = "'[Selected.xlsx]O''Brien, Trial!One'!"
        Dim characterColumns As Integer
        Dim reference = Ui4KMandLogRank.BuildSurvivalInputReference(qualifier & time, qualifier & status,
            qualifier & "C:C", qualifier & "D:D", "Selected.xlsx", characterColumns)
        Dim columns = WindowsInputRanges.Columns(reference)
        Assert.AreEqual(2, characterColumns)
        CollectionAssert.AreEqual({3, 4, 1, 2}, columns.Select(Function(c) c.StartColumn).ToArray())
        Assert.IsTrue(columns.All(Function(c) c.WorkbookName = "Selected.xlsx" AndAlso c.WorksheetName = "O'Brien, Trial!One"))
        Assert.AreEqual(If(time = "A1:A7", 7, SpreadsheetRangeAddress.ExcelMaxRows), columns(2).EndRow)
    End Sub

    <DataTestMethod><DataRow("'[Other.xlsx]Data'!A:A", "'Data'!B:B")>
    <DataRow("'Data'!A:A", "'Other'!B:B")><DataRow("'Data'!A:B", "'Data'!C:C")>
    <DataRow("'Data'!A:A,C:C", "'Data'!B:B")><DataRow("", "'Data'!B:B")>
    Public Sub SurvivalFormRejectsMismatchedOrUnsupportedRolesBeforeRead(time As String, status As String)
        Dim characterColumns As Integer
        Assert.ThrowsException(Of ArgumentException)(Function() Ui4KMandLogRank.BuildSurvivalInputReference(time, status, "", "", "Selected.xlsx", characterColumns))
    End Sub

    <TestMethod>
    Public Sub LastPsmRoleOverBudgetRejectsBeforeAnyConsumerPayload()
        Dim reads As Integer
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Sub()
                Dim plan = ExcelDnaDataImporter.PlanImportSelections({New String() {"A:A", "B:B"}, New String() {"C:C"}, New String() {"D:D"}, New String() {"E:E"}, New String() {"F:F"}},
                    {False, False, False, False, False}, Function(role, address) If(role = 4, 10001, 2))
                Dim operation As New WindowsImportOperation(plan.Length,
                    Function(index)
                        reads += 1
                        Return Legacy(plan(index), New Object(,) {{1.0}})
                    End Function, Nothing)
                operation.ImportInto(0, New psmData())
            End Sub)
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub CapturedOwnerBecomingStaleBeforeOutputPreventsWrites()
        Dim stale As Boolean, writes As Integer
        Dim operation As New WindowsImportOperation(1, Function(index) CoreDataTable.FromObjectMatrix(New Object(,) {{1.0}}, {"x"}),
            Sub()
                If stale Then Throw New ArgumentException("Selected workbook closed.")
            End Sub)
        operation.ImportInto(0, New DataObj())
        stale = True
        Assert.ThrowsException(Of ArgumentException)(
            Sub()
                operation.Verify()
                writes += 1
            End Sub)
        Assert.AreEqual(0, writes)
    End Sub

    Private Shared Function Calls(method As MethodInfo, Optional startOffset As Integer = 0,
                                 Optional byteLength As Integer = -1) As List(Of MethodBase)
        Dim code = method.GetMethodBody().GetILAsByteArray(), result As New List(Of MethodBase)
        Dim codes = GetType(OpCodes).GetFields(BindingFlags.Public Or BindingFlags.Static).
            Where(Function(field) field.FieldType Is GetType(OpCode)).Select(Function(field) DirectCast(field.GetValue(Nothing), OpCode)).
            ToDictionary(Function(value) CInt(value.Value) And &HFFFF)
        Dim position As Integer = startOffset
        Dim endOffset = If(byteLength < 0, code.Length, startOffset + byteLength)
        While position < endOffset
            Dim key As Integer = code(position) : position += 1
            If key = &HFE Then
                key = &HFE00 Or CInt(code(position)) : position += 1
            End If
            Dim instruction = codes(key), size As Integer
            Select Case instruction.OperandType
                Case OperandType.InlineNone : size = 0
                Case OperandType.ShortInlineBrTarget, OperandType.ShortInlineI, OperandType.ShortInlineVar : size = 1
                Case OperandType.InlineVar : size = 2
                Case OperandType.InlineI8, OperandType.InlineR : size = 8
                Case OperandType.InlineSwitch : size = 4 + 4 * BitConverter.ToInt32(code, position)
                Case Else : size = 4
            End Select
            If instruction.OperandType = OperandType.InlineMethod Then result.Add(method.Module.ResolveMethod(BitConverter.ToInt32(code, position)))
            position += size
        End While
        Return result
    End Function

    <DataTestMethod><DataRow("UiGLM", "btCalculate_Click")><DataRow("Ui13GEE", "GetData")>
    <DataRow("Ui4Cox", "GetData")><DataRow("Ui18MMRM", "GetData")><DataRow("Ui19LMM", "GetData")>
    <DataRow("psmData", "DataImportFromWorksheet")><DataRow("Ui4KMandLogRank", "PrepareSurvivalImport")>
    Public Sub CompiledModelAndSurvivalRoutesUseCollectiveInputPlanning(typeName As String, methodName As String)
        Dim owner = GetType(UiGLM).Assembly.GetType("BESHStatNG." & typeName, throwOnError:=True)
        Dim method = owner.GetMethod(methodName, BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Instance)
        Assert.IsNotNull(method)
        If typeName = "UiGLM" Then method = ScopedWorksheetCalculation(owner, method)
        Assert.AreEqual(1, Calls(method).Where(Function(callSite) callSite.DeclaringType Is GetType(ExcelDnaDataImporter) AndAlso callSite.Name = "PrepareImports").Count())
    End Sub

    <TestMethod>
    Public Sub CompiledSurvivalEntriesUseTheSharedAcquisitionAndOriginalTypedAreas()
        Dim form = GetType(Ui4KMandLogRank)
        Dim instance = BindingFlags.Instance Or BindingFlags.NonPublic
        For Each entry In {"getData", "ReadAalenJohansenRanges"}
            Assert.AreEqual(1, Calls(form.GetMethod(entry, instance)).Where(Function(site) site.Name = "PrepareSurvivalImport").Count())
        Next
        Dim areas = form.GetMethod("SurvivalSourceAreas", BindingFlags.Static Or BindingFlags.NonPublic)
        Assert.AreEqual(1, Calls(areas).Where(Function(site) site.DeclaringType Is GetType(WindowsImportOperation) AndAlso site.Name = "Acquire").Count())
        Assert.AreEqual(1, Calls(areas).Where(Function(site) site.DeclaringType Is GetType(ExcelDnaDataImporter) AndAlso
            site.Name = "GetPhysicalImportEvidence").Count())
    End Sub

    <DataTestMethod><DataRow(False, False)><DataRow(False, True)><DataRow(True, False)><DataRow(True, True)>
    Public Sub MixedModelAcquisitionEntryClearsOldCancellationButPreservesActiveCancellation(lmm As Boolean, active As Boolean)
        Dim failure As Exception = Nothing
        Dim worker As New System.Threading.Thread(
            Sub()
                Try
                    Dim form As System.Windows.Forms.Form = If(lmm,
                        DirectCast(New Ui19LMM("Synthetic LMM entry", CInt(HelpTopic.LinearMixedModelsLMM)), System.Windows.Forms.Form),
                        DirectCast(New Ui18MMRM("Synthetic MMRM entry", CInt(HelpTopic.MixedModelsForRepeatedMeasuresMMRM)), System.Windows.Forms.Form))
                    Using form
                        Dim owner = form.GetType(), flags = BindingFlags.Instance Or BindingFlags.NonPublic
                        Dim prefix = If(lmm, "pLmm", "pMmrm")
                        Dim running = owner.GetField(prefix & "CalculationRunning", flags)
                        Dim cancelled = owner.GetField(prefix & "CancelRequested", flags)
                        running.SetValue(form, active) : cancelled.SetValue(form, True)
                        Assert.IsNull(owner.GetField("pWorksheet", flags).GetValue(form))
                        'Empty role lists stop before any worksheet/COM access, after the
                        'actual shipping acquisition-entry state policy has executed.
                        Dim acquire = owner.GetMethod("GetData", flags)
                        Dim missing = Assert.ThrowsException(Of TargetInvocationException)(
                            Function() acquire.Invoke(form, New Object() {Nothing, Nothing}))
                        Assert.IsInstanceOfType(missing.InnerException, GetType(ArgumentNullException))
                        Dim snapshot As New MixedModelWorksheetLimits(23L, 151L, Nothing)
                        Assert.ThrowsException(Of TargetInvocationException)(
                            Function() acquire.Invoke(form, New Object() {snapshot, Nothing}))
                        Assert.AreEqual(active, CBool(cancelled.GetValue(form)))
                        Assert.AreEqual(active, CBool(running.GetValue(form)))
                    End Using
                Catch ex As Exception
                    failure = ex
                End Try
            End Sub)
        worker.IsBackground = True
        worker.SetApartmentState(System.Threading.ApartmentState.STA)
        worker.Start()
        Assert.IsTrue(worker.Join(30000), "Managed mixed-model entry exceeded its deadline.")
        If failure IsNot Nothing Then Throw failure
    End Sub

    <TestMethod>
    Public Sub GeeTriggerFinallyOwnsCleanupForValidationAndAcquisitionFailures()
        Dim flags = BindingFlags.Instance Or BindingFlags.NonPublic, owner = GetType(Ui13GEE)
        Dim trigger = ScopedWorksheetCalculation(owner, owner.GetMethod("btCalculate_Click", flags))
        Dim fit = owner.GetMethod("RunGEE", flags)
        Assert.IsTrue(trigger.GetMethodBody().ExceptionHandlingClauses.Cast(Of ExceptionHandlingClause)().
            Where(Function(clause) clause.Flags = ExceptionHandlingClauseOptions.Finally).
            Any(Function(clause) Calls(trigger, clause.HandlerOffset, clause.HandlerLength).
                Any(Function(method) method.DeclaringType Is owner AndAlso method.Name = "EndRegressionComputation")))
        Assert.IsFalse(Calls(fit).Any(Function(method) method.DeclaringType Is owner AndAlso method.Name = "EndRegressionComputation"))
    End Sub

    Private Shared Function ScopedWorksheetCalculation(owner As Type, entry As MethodInfo) As MethodInfo
        Dim sites = Calls(entry)
        Assert.AreEqual(1, sites.Where(Function(site) site.DeclaringType.FullName = "BESHStatNG.WindowsWorksheetIo" AndAlso
            site.Name = "BeginCommand").Count())
        Dim calculation = sites.Single(Function(site) site.DeclaringType Is owner AndAlso site.Name = "ExecuteWorksheetAnalysis")
        Return DirectCast(calculation, MethodInfo)
    End Function

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub MixedModelEditorValidatesRolesWithoutScanningWorksheetValues(lmm As Boolean)
        Dim owner = If(lmm, GetType(Ui19LMM), GetType(Ui18MMRM))
        Dim method = owner.GetMethod("TryRequireNumericColumn", BindingFlags.Instance Or BindingFlags.NonPublic)
        Dim callsInEditor = Calls(method)
        Assert.IsTrue(callsInEditor.Any(Function(called) called.Name = "ContainsKey"))
        Assert.IsFalse(callsInEditor.Any(Function(called) called.Name = "CountNonmissing" OrElse called.Name = "get_Range"))
        Dim acquisition = owner.GetMethod("GetData", BindingFlags.Instance Or BindingFlags.NonPublic)
        Assert.IsTrue(Calls(acquisition).Any(Function(called) called.Name = "PrepareImports"))
    End Sub
End Class
