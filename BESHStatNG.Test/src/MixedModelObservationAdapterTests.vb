Option Explicit On
Option Strict On

Imports System
Imports System.Collections
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class MixedModelObservationAdapterTests
    Private Shared Function PhysicalRaw(f As MixedModelWorkflowFixture) As DataObj
        Dim first = f.Rows.Min() - 1, last = f.Rows.Max(), cells(last - first, 3) As Object
        cells(0, 0) = "subject" : cells(0, 1) = "response" : cells(0, 2) = "visit" : cells(0, 3) = "x"
        For i = 0 To f.Y.Length - 1
            Dim position = f.Rows(i) - first
            cells(position, 0) = f.Subjects(i) : cells(position, 1) = f.Y(i)
            cells(position, 2) = f.Visit(i) : cells(position, 3) = f.X(i, 1)
        Next
        Dim address = "A" & first.ToString(CultureInfo.InvariantCulture) & ":D" & last.ToString(CultureInfo.InvariantCulture)
        Dim table = Global.BESHStatNG.ExcelDnaDataImporter.ImportPhysicalSelection("'Row alignment'!" & address, {address},
            Function(addresses)
                Dim selected As New SpreadsheetRangeSelection With {.SelectionId = "mixed-observation-input"}
                For Each area In addresses
                    selected.Ranges.Add(SpreadsheetRangeReference.FromAddress(area, "Row alignment", "Synthetic.xlsx"))
                Next
                Return Global.BESHStatNG.ExcelDnaSharedApplicationAdapter.SnapshotSelection(selected,
                    Function(reference) Global.BESHStatNG.ExcelDnaSharedApplicationAdapter.SnapshotValues(reference, cells,
                        Function(row, column) "General", Nothing, SpreadsheetDateSystem.Excel1900))
            End Function)
        Dim raw As New DataObj
        raw.LoadCoreDataTable(table, CharCols:=0, SkipRow:=1, cloneTable:=False)
        CollectionAssert.AreEqual(f.Rows, raw.RowIds)
        Return raw
    End Function

    Private Shared Sub AssertSheet(f As MixedModelWorkflowFixture, result As MixedModelResult, sheet As MixedModelObservationSheet, residuals As Boolean)
        Assert.IsTrue(sheet.Available)
        Dim headers = sheet.Headers, values = sheet.Values, fittedColumn = Array.IndexOf(headers, "Fitted marginal"), residualColumn = Array.IndexOf(headers, "Residual")
        Assert.AreEqual(f.Y.Length, values.GetLength(0))
        Assert.AreEqual(headers.Length, values.GetLength(1))
        Assert.AreEqual("Row ID", headers(0))
        Assert.IsTrue(fittedColumn >= 0)
        Assert.AreEqual(residuals, residualColumn >= 0)
        Dim axis = result.ObservationRowIds
        For i = 0 To f.Y.Length - 1
            Assert.IsInstanceOfType(values(i, 0), GetType(Integer))
            Assert.AreEqual(f.Rows(i), CInt(values(i, 0)))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(f.Y(i)), BitConverter.DoubleToInt64Bits(CDbl(values(i, 1))))
            Dim mean As Double = 0
            For j = 0 To result.Beta.Length - 1
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(f.X(i, j)), BitConverter.DoubleToInt64Bits(CDbl(values(i, j + 2))))
                mean += f.X(i, j) * result.Beta(j)
            Next
            Dim jOwner = Array.IndexOf(axis, f.Rows(i)), fitted = CDbl(values(i, fittedColumn))
            Assert.IsTrue(jOwner >= 0)
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(result.FittedMarginal(jOwner)), BitConverter.DoubleToInt64Bits(fitted))
            Assert.AreEqual(mean, fitted, 0.0000000001R + 0.000000000001R * Math.Abs(mean))
            If residuals Then
                Dim residual = CDbl(values(i, residualColumn))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(result.ResidualRaw(jOwner)), BitConverter.DoubleToInt64Bits(residual))
                Assert.AreEqual(f.Y(i) - mean, residual, 0.0000000001R + 0.000000000001R * Math.Abs(f.Y(i) - mean))
                Assert.AreEqual(f.Y(i), fitted + residual, 0.000000000002R + 0.000000000001R * Math.Abs(f.Y(i)))
            End If
        Next
    End Sub

    <DataTestMethod><DataRow(False, False)><DataRow(False, True)><DataRow(True, False)><DataRow(True, True)>
    Public Sub PhysicalHeaderAndRemovedRowsReachTheProductionPreparation(lmm As Boolean, residuals As Boolean)
        Dim saved = CultureInfo.CurrentCulture
        Try
            For Each culture In {"", "sk-SK"}
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                Dim key = If(lmm, "LMM|Random Intercept|Large-sample normal|REML|toy", "MMRM|TOEP|Large-sample normal|REML|toy")
                Dim f = MixedModelWorkflowFixture.Load(key)
                ' Same genuine36 observations; deliberately relocate the physical range
                ' to headerA16/dataA17 with the original three-row spacing.
                f.Rows = Enumerable.Range(0, f.Y.Length).Select(Function(i) 17 + 3 * i).ToArray()
                Dim raw = PhysicalRaw(f), originalRequest = MixedModelWorkflowFixture.LegacyRequest(key, f)
                Dim workflow = MixedModelWorkflowAdapterTests.Capture(key, f, originalRequest.Data, raw)
                Assert.IsNotNull(workflow.Data.Provenance)
                Assert.AreEqual(16, workflow.Data.Provenance.SourceAt(0, 0).WorksheetRow)
                Assert.AreEqual(17, workflow.Data.Provenance.SourceAt(1, 0).WorksheetRow)
                Dim result = MixedModelWorkflowFixture.Fit(key, workflow.CreateCoreRequest())
                Dim beta = DirectCast(result.Beta.Clone(), Double()), covariance = DirectCast(result.VarBeta.Clone(), Double(,))
                Dim fitted = DirectCast(result.FittedMarginal.Clone(), Double()), residual = DirectCast(result.ResidualRaw.Clone(), Double())
                Dim sheet = Global.BESHStatNG.WindowsMixedModelWorkflowAdapter.PrepareDataSheet(workflow, result, residuals)
                AssertSheet(f, result, sheet, residuals)
                CollectionAssert.AreEqual(beta, result.Beta) : CollectionAssert.AreEqual(covariance, result.VarBeta)
                CollectionAssert.AreEqual(fitted, result.FittedMarginal) : CollectionAssert.AreEqual(residual, result.ResidualRaw)
                raw.RowIds(0) = 99999
                CollectionAssert.AreEqual(f.Rows, workflow.Data.InputRowIds, "The async writer uses the captured acquisition, not later raw sidecar mutation.")
                AssertSheet(f, result, Global.BESHStatNG.WindowsMixedModelWorkflowAdapter.PrepareDataSheet(workflow, result, residuals), residuals)
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub InterleavedSubjectsAndDuplicateAdmittedVisitsKeepPhysicalRows(lmm As Boolean)
        Dim f As New MixedModelWorkflowFixture With {
            .Y = {2.1R, 5.6R, 5.0R, 5.2R, 1.8R, 2.3R}, .Visit = {0, 1, 1, 0, 0, 0},
            .Subjects = {"S3", "S1", "S2", "S3", "S1", "S2"}, .Rows = {17, 18, 20, 23, 24, 27},
            .X = New Double(5, 1) {}, .Z = If(lmm, New Double(5, 0) {}, Nothing),
            .RandomNames = If(lmm, New String() {"Intercept"}, Nothing)}
        For i = 0 To 5
            f.X(i, 0) = 1 : f.X(i, 1) = f.Visit(i)
            If lmm Then f.Z(i, 0) = 1
        Next
        Dim key = If(lmm, "LMM|Random Intercept|Large-sample normal|REML|toy", "MMRM|Identity|Large-sample normal|REML|toy")
        Dim raw = PhysicalRaw(f), blocks = MixedModelWorkflowFixture.LegacyRequest(key, f).Data
        Dim workflow = MixedModelWorkflowAdapterTests.Capture(key, f, blocks, raw)
        Dim result = MixedModelWorkflowFixture.Fit(key, workflow.CreateCoreRequest())
        AssertSheet(f, result, Global.BESHStatNG.WindowsMixedModelWorkflowAdapter.PrepareDataSheet(workflow, result, True), True)
        Assert.AreEqual(2, blocks.Blocks.Single(Function(b) b.SubjectKey = "S3").Visit.Count(Function(v) v = 0))
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub CurrentInterruptedRowsAndSuccessfulRetryUseTheCapturedOwner(lmm As Boolean)
        Dim key = If(lmm, "LMM|Random Intercept|Large-sample normal|REML|toy", "MMRM|TOEP|Large-sample normal|REML|toy")
        Dim f = MixedModelWorkflowFixture.Load(key), blocks = MixedModelWorkflowFixture.LegacyRequest(key, f).Data
        Dim workflow = MixedModelWorkflowAdapterTests.Capture(key, f, blocks, PhysicalRaw(f)), core = workflow.CreateCoreRequest()
        Dim armed = False
        core.ProgressReporter = Sub(progress)
                                    ' Average Information uses the existing stage callback rather than per-iteration progress.
                                    ' Interrupt at the admitted covariance-optimization boundary, before its first step.
                                    If progress.Stage = "Starting covariance optimization" Then armed = True
                                End Sub
        core.InterruptionRequested = Function() armed
        Dim engine As New MixedModelEngine(core)
        Try
            Dim current = engine.Fit()
            Assert.IsTrue(armed)
            Assert.IsTrue(current.Interrupted)
            Assert.IsFalse(current.Cancelled)
            Assert.IsFalse(current.Converged)
            AssertSheet(f, current, Global.BESHStatNG.WindowsMixedModelWorkflowAdapter.PrepareDataSheet(workflow, current, True), True)
        Finally
            core.InterruptionRequested = Nothing
            core.ProgressReporter = Nothing
        End Try
        Dim retry = engine.Fit()
        Assert.IsFalse(retry.Interrupted)
        Assert.IsFalse(retry.Cancelled)
        AssertSheet(f, retry, Global.BESHStatNG.WindowsMixedModelWorkflowAdapter.PrepareDataSheet(workflow, retry, True), True)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub BothFormsValidateCapturedOutputBeforeCreatingAnyWorkbook(lmm As Boolean)
        Dim file = Path.Combine(RegressionWorkflowFixture.Root(), "BESHstatNG", "src", "UI", If(lmm, "Ui19LMM.vb", "Ui18MMRM.vb"))
        Dim source = IO.File.ReadAllText(file), kind = If(lmm, "LMM", "MMRM")
        Dim start = source.IndexOf("Private Sub Write" & kind & "Results(", StringComparison.Ordinal)
        Dim finish = source.IndexOf("Private Sub Write" & kind & "ModelSheet(", start, StringComparison.Ordinal)
        Dim body = source.Substring(start, finish - start)
        Dim prepare = body.IndexOf("WindowsMixedModelWorkflowAdapter.PrepareDataSheet(workflow, result, Me.ckResiduals.Checked)", StringComparison.Ordinal)
        Dim verify = body.IndexOf("inputOperation.Verify()", StringComparison.Ordinal), create = body.IndexOf("AppGlobals.app.Workbooks.Add()", StringComparison.Ordinal)
        Assert.IsTrue(prepare >= 0 AndAlso prepare < verify AndAlso verify < create)
        StringAssert.Contains(body, "writeRes.write(dataSheet.Headers)")
        StringAssert.Contains(body, "writeRes.write(dataSheet.Values)")
        Assert.IsFalse(body.Contains("writeRes.write(result.FittedMarginal"))
        Assert.IsFalse(body.Contains("writeRes.write(result.ResidualRaw"))
        StringAssert.Contains(source, If(lmm, "WriteLMMResults(lmmGuiData, result, workflow, inputOperation, workflow.Decision)",
            "WriteMMRMResults(mmrmGuiData, result, workflow, inputOperation, workflow.Decision)"))
        ' This source/callsite guard supplements actual managed preparation above;
        ' it is not an observed private COM writer or native workbook execution.
    End Sub

    <TestMethod>
    Public Sub HostPreparationFailsClosedForAnUnauthenticatedCurrentVector()
        Dim key = "MMRM|TOEP|Large-sample normal|REML|toy", workflow = MixedModelWorkflowRequests.Request(key)
        Dim result = MixedModelWorkflowFixture.Fit(key, workflow.CreateCoreRequest())
        Dim other = MixedModelWorkflowRequests.Request(key)
        Dim ex = Assert.ThrowsException(Of InvalidOperationException)(Sub() Global.BESHStatNG.WindowsMixedModelWorkflowAdapter.PrepareDataSheet(other, result, True))
        StringAssert.Contains(ex.Message, "mixed.output.axis")
        Assert.IsTrue(Global.BESHStatNG.WindowsMixedModelWorkflowAdapter.PrepareDataSheet(workflow, result, True).Available)
    End Sub

    <DataTestMethod><DataRow(False, "")><DataRow(False, "sk-SK")><DataRow(True, "")><DataRow(True, "sk-SK")>
    Public Sub RealUdfFitsKeepRetainedPositionLabelsCopiesAndDrop(lmm As Boolean, culture As String)
        Dim saved = CultureInfo.CurrentCulture, handle As Object = Nothing
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim f = MixedModelWorkflowFixture.Load("MMRM|TOEP|Large-sample normal|REML|toy"), n = f.Y.Length
            Dim y(n - 1, 0) As Object, x(n - 1, 0) As Object, subjects(n - 1, 0) As Object, visits(n - 1, 0) As Object
            For i = 0 To n - 1
                y(i, 0) = f.Y(i) : x(i, 0) = f.Visit(i) : subjects(i, 0) = f.Subjects(i) : visits(i, 0) = f.Visit(i)
            Next
            handle = If(lmm,
                Global.BESHStatNG.WorksheetFunctions.LmmUDFs.LMM_FIT(y, x, subjects, visit:=visits, xVarNames:="visit", residualCovariance:="ID", randomCovariance:="RI", fitMethod:="REML", inference:="Wald", alpha:=0.05R, maxIter:=50),
                Global.BESHStatNG.WorksheetFunctions.MixedModelUDFs.MMRM_FIT(y, x, subjects, visit:=visits, varNames:="visit", covariance:="TOEP", fitMethod:="REML", inference:="Wald", alpha:=0.05R, maxIter:=50))
            Assert.IsInstanceOfType(handle, GetType(String))
            StringAssert.StartsWith(CStr(handle), If(lmm, "LMM:", "MMRM:"))
            Dim moduleType = If(lmm, GetType(Global.BESHStatNG.WorksheetFunctions.LmmUDFs), GetType(Global.BESHStatNG.WorksheetFunctions.MixedModelUDFs))
            Dim cache = DirectCast(moduleType.GetField(If(lmm, "_lmmCache", "_mmrmCache"), BindingFlags.Static Or BindingFlags.NonPublic).GetValue(Nothing), IDictionary)
            Dim entry = cache(handle), result = DirectCast(entry.GetType().GetProperty("Result").GetValue(entry), MixedModelResult)
            CollectionAssert.AreEqual(Enumerable.Range(1, n).ToArray(), result.ObservationRowIds)
            Dim fitted = DirectCast(If(lmm, Global.BESHStatNG.WorksheetFunctions.LmmUDFs.LMM_FITTED(handle), Global.BESHStatNG.WorksheetFunctions.MixedModelUDFs.MMRM_FITTED(handle)), Object(,))
            Dim residual = DirectCast(If(lmm, Global.BESHStatNG.WorksheetFunctions.LmmUDFs.LMM_RESID(handle), Global.BESHStatNG.WorksheetFunctions.MixedModelUDFs.MMRM_RESID(handle)), Object(,))
            For i = 0 To n - 1
                Assert.AreEqual(i + 1, CInt(fitted(i + 1, 0))) : Assert.AreEqual(i + 1, CInt(residual(i + 1, 0)))
                Dim mean = result.Beta(0) + f.Visit(i) * result.Beta(1)
                Assert.AreEqual(mean, CDbl(fitted(i + 1, 1)), 0.0000000001R)
                Assert.AreEqual(f.Y(i), CDbl(residual(i + 1, 1)) + CDbl(residual(i + 1, 2)), 0.0000000001R)
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(result.FittedMarginal(i)), BitConverter.DoubleToInt64Bits(CDbl(fitted(i + 1, 1))))
            Next
            Dim first = CDbl(fitted(1, 1)) : fitted(1, 1) = -98765.0R : y(0, 0) = -99999.0R : x(0, 0) = -1234.0R
            Dim again = DirectCast(If(lmm, Global.BESHStatNG.WorksheetFunctions.LmmUDFs.LMM_FITTED(handle), Global.BESHStatNG.WorksheetFunctions.MixedModelUDFs.MMRM_FITTED(handle)), Object(,))
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(first), BitConverter.DoubleToInt64Bits(CDbl(again(1, 1))))
            Assert.AreEqual(True, If(lmm, Global.BESHStatNG.WorksheetFunctions.LmmUDFs.LMM_DROP(handle), Global.BESHStatNG.WorksheetFunctions.MixedModelUDFs.MMRM_DROP(handle)))
            Assert.AreEqual(ExcelError.ExcelErrorNA, If(lmm, Global.BESHStatNG.WorksheetFunctions.LmmUDFs.LMM_RESID(handle), Global.BESHStatNG.WorksheetFunctions.MixedModelUDFs.MMRM_RESID(handle)))
            handle = Nothing
        Finally
            If handle IsNot Nothing Then
                If lmm Then
                    Global.BESHStatNG.WorksheetFunctions.LmmUDFs.LMM_DROP(handle)
                Else
                    Global.BESHStatNG.WorksheetFunctions.MixedModelUDFs.MMRM_DROP(handle)
                End If
            End If
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
End Class
