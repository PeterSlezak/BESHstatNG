Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Threading
Imports BESHStatNG.Core.Nca
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.Nca
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class NcaWindowsTests
    <TestMethod>
    Public Sub AssignedEmptyOrInvalidGroupingCellsReportTheirPhysicalAddress()
        Dim source = SpreadsheetRangeReference.FromAddress("C12:F16", "PK trial's", "Nca.xlsx")
        Dim options As New NcaWorksheetOptions With {.Dose = 40, .Keyed = True}
        Dim labels = {"Period", "Treatment", "Analyte"}
        Dim slovak = {"Perióda", "Liečba", "Analyt"}
        For index = 0 To labels.Length - 1
            Dim roles As Integer() = {3, 4, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0}
            For Each kind In {"all blank", "partly blank", "whitespace", "error"}
                Dim raw(,) As Object = {
                    {"Subject", labels(index), "Time", "Concentration"},
                    {"A", Nothing, 0.0R, 0.0R},
                    {"A", Nothing, 1.0R, 4.0R},
                    {"A", Nothing, 2.0R, 2.0R},
                    {"A", Nothing, 3.0R, 1.0R}
                }
                Select Case kind
                    Case "partly blank"
                        raw(1, 1) = 1.0R
                        raw(3, 1) = 1.0R
                        raw(4, 1) = 1.0R
                    Case "whitespace"
                        raw(1, 1) = "  "
                    Case "error"
                        raw(1, 1) = New ErrorWrapper(&H800A07FA)
                End Select
                roles(index + 3) = 0
                Assert.IsTrue(NcaWorksheet.Validate(AcquireMock(source, roles, True, raw).Input, options).CanRun)
                roles(index + 3) = 2
                Dim validation = NcaWorksheet.Validate(AcquireMock(source, roles, True, raw).Input, options)
                Dim diagnostic = NcaWorksheet.ValidationReport(validation).Artifacts.OfType(Of OutputDiagnosticArtifact)().SingleOrDefault()
                Console.WriteLine($"{labels(index)} {kind}: CanRun={validation.CanRun}; status={validation.Status}; {diagnostic?.Message}")
                Assert.IsFalse(validation.CanRun)
                Assert.AreEqual("ambiguous-profile-key", validation.Status)
                Assert.IsNotNull(diagnostic)
                Dim address = If(kind = "partly blank", "'PK trial''s'!D14", "'PK trial''s'!D13")
                Assert.AreEqual(address, diagnostic.FieldPath)
                StringAssert.Contains(diagnostic.Message, labels(index))
                StringAssert.Contains(diagnostic.Message, address)
                Dim localized = NcaWorksheet.ValidationReport(validation, slovak:=True)
                Assert.AreEqual(2, DirectCast(localized.Artifacts(0), OutputTableArtifact).RowCount)
                Dim errorInSlovak = localized.Artifacts.OfType(Of OutputDiagnosticArtifact)().Single()
                Assert.AreEqual(address, errorInSlovak.FieldPath)
                StringAssert.Contains(errorInSlovak.Message, slovak(index))
                Assert.ThrowsException(Of InvalidOperationException)(Sub() NcaWorksheet.Run(validation))
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub WindowsNcaHeadingsDefaultAndResetKeepMeasuredBolusOrigin()
        Dim failed As Exception = Nothing
        Dim worker As New Thread(Sub()
                                     Try
                                         Using dialog As New UiNca(0)
                                             Console.WriteLine($"New Windows NCA form headings={dialog.HasHeader.Checked}")
                                             Assert.IsFalse(dialog.HasHeader.Checked)
                                             For Each headings In {False, True}
                                                 If headings Then dialog.HasHeader.Checked = True
                                                 Dim source = SpreadsheetRangeReference.FromAddress(If(headings, "A1:B6", "A1:B5"), "Input", "Nca.xlsx")
                                                 Dim raw(source.RowCount - 1, 1) As Object
                                                 If headings Then
                                                     raw(0, 0) = "Time"
                                                     raw(0, 1) = "Concentration"
                                                 End If
                                                 Dim offset = If(headings, 1, 0)
                                                 For i = 0 To 4
                                                     raw(i + offset, 0) = CDbl(i)
                                                     raw(i + offset, 1) = 16.0R / (1 << i)
                                                 Next
                                                 Dim capture = AcquireMock(source, {1, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0}, dialog.HasHeader.Checked, raw)
                                                 Dim options As New NcaWorksheetOptions With {
                                                     .Dose = 160, .Route = NcaRoute.Bolus, .Integration = NcaIntegration.LogLinear}
                                                 Dim validation = NcaWorksheet.Validate(capture.Input, options)
                                                 Assert.IsTrue(validation.CanRun)
                                                 Dim audit = DirectCast(NcaWorksheet.ValidationReport(validation).Artifacts(1), OutputTableArtifact)
                                                 Assert.AreEqual(headings, audit.ValueAt(2, 1))
                                                 Dim result = NcaWorksheet.Run(validation).Results(0)
                                                 Assert.AreEqual(16.0R, result.OriginPoint.Concentration)
                                                 Assert.AreEqual("measured-time-zero", result.OriginStatus)
                                                 CollectionAssert.AreEqual(Enumerable.Range(1 + offset, 5).ToArray(),
                                                                           capture.Input.Rows.Select(Function(row) row.Row).ToArray())
                                                 Assert.AreEqual(Math.Log(2), result.Terminal.LambdaZ.Value, 1.0E-12)
                                                 Dim metrics = result.Metrics.ToDictionary(Function(metric) metric.Id)
                                                 Assert.AreEqual(16.0R, metrics("cmax").Value.Value)
                                                 Assert.AreEqual(0.0R, metrics("tmax").Value.Value)
                                                 Assert.AreEqual(10.0R, metrics("vz-observed").Value.Value, 1.0E-12)
                                                 Assert.AreEqual(10.0R, metrics("vss-observed").Value.Value, 1.0E-12)
                                             Next
                                             Dim reset = GetType(UiNca).GetMethod("Reset", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic)
                                             reset.Invoke(dialog, Nothing)
                                             Assert.IsFalse(dialog.HasHeader.Checked)
                                             Assert.IsFalse(dialog.RunButton.Enabled)
                                             Assert.IsFalse(dialog.PublishButton.Enabled)
                                         End Using
                                     Catch ex As Exception
                                         failed = ex
                                     End Try
                                 End Sub)
        worker.SetApartmentState(ApartmentState.STA)
        worker.Start()
        Assert.IsTrue(worker.Join(TimeSpan.FromSeconds(10)))
        If failed IsNot Nothing Then Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failed).Throw()
    End Sub

    Private Shared Function AcquireMock(reference As SpreadsheetRangeReference, roles As Integer(), headings As Boolean,
                                        raw As Object(,)) As WindowsNcaSource
        Return WindowsNcaSource.CaptureReference(reference, roles, headings, New WorksheetCellAllowance(Nothing),
            Sub()
            End Sub,
            Function(token) ExcelDnaSharedApplicationAdapter.SnapshotValues(reference, raw, Nothing,
                Function(row, col) "#N/A", SpreadsheetDateSystem.Excel1900), CancellationToken.None)
    End Function

    <TestMethod>
    Public Sub CaptureRetainsInterleavedTypedProfilesAndPhysicalRows()
        Dim selected = SpreadsheetRangeReference.FromAddress("B5:E12", "Input", "Nca.xlsx")
        Dim nativeCode As Integer = &H800A07FA
        Dim raw As Object(,) = {
            {"Time", "Concentration", "Subject", "Dose"},
            {0.0R, 16.0R, 1.0R, 160.0R},
            {0.0R, 0.0R, "1", 0.0R},
            {1.0R, 8.0R, 1.0R, 160.0R},
            {1.0R, New ErrorWrapper(nativeCode), "1", 0.0R},
            {2.0R, 4.0R, 1.0R, 160.0R},
            {3.0R, 2.0R, 1.0R, 160.0R},
            {4.0R, 1.0R, 1.0R, 160.0R}
        }
        Dim captured = WindowsNcaSource.CaptureReference(selected, {1, 2, 3, 0, 0, 0, 0, 0, 4, 0, 0, 0, 0}, True,
            New WorksheetCellAllowance(32), Sub()
                                             End Sub,
            Function(token) ExcelDnaSharedApplicationAdapter.SnapshotValues(selected, raw, Nothing,
                Function(row, col) "#N/A", SpreadsheetDateSystem.Excel1900), CancellationToken.None)

        Assert.IsTrue(captured.Input.Complete)
        Assert.IsTrue(captured.Input.HasHeader)
        CollectionAssert.AreEqual({6, 7, 8, 9, 10, 11, 12}, captured.Input.Rows.Select(Function(row) row.Row).ToArray())
        Dim firstTextSubject = captured.Input.Rows(1)
        Assert.AreEqual("1", DirectCast(firstTextSubject.Subject, String))
        Assert.AreEqual(0.0R, CDbl(firstTextSubject.Concentration))
        StringAssert.Contains(firstTextSubject.Address, "B7:E7")
        Dim cellError = DirectCast(captured.Input.Rows(3).Concentration, SpreadsheetExcelErrorValue)
        Assert.AreEqual("#N/A", cellError.RawText)
        Assert.AreEqual(nativeCode.ToString(CultureInfo.InvariantCulture), cellError.NativeCode)

        Dim validation = NcaWorksheet.Validate(captured.Input, New NcaWorksheetOptions With {
            .Route = NcaRoute.Bolus, .Integration = NcaIntegration.LogLinear, .Keyed = True})
        Assert.IsTrue(validation.CanRun)
        Dim inputs = NcaWorksheet.ValidationReport(validation, slovak:=True)
        Assert.AreEqual("Súhrn profilov", inputs.Artifacts(0).Caption)
        Dim report = NcaWorksheet.AnalysisReport(NcaWorksheet.Run(validation))
        Dim summary = DirectCast(report.Artifacts(0), OutputTableArtifact)
        Assert.AreEqual(4, summary.RowCount)
        Assert.AreEqual(1.0R, CDbl(summary.ValueAt(2, 1)))
        Assert.AreEqual("1", DirectCast(summary.ValueAt(3, 1), String))
        Dim maxColumn = Enumerable.Range(0, summary.ColumnCount).Single(Function(col) CStr(summary.ValueAt(1, col)) = "cmax")
        Dim maxTimeColumn = Enumerable.Range(0, summary.ColumnCount).Single(Function(col) CStr(summary.ValueAt(1, col)) = "tmax")
        Assert.AreEqual(16.0R, CDbl(summary.ValueAt(2, maxColumn)))
        Assert.AreEqual(0.0R, CDbl(summary.ValueAt(2, maxTimeColumn)))
        Assert.IsNull(summary.ValueAt(3, maxColumn))
        Assert.AreEqual("invalid-dose", CStr(summary.ValueAt(3, maxColumn + 1)))
        Dim audit = DirectCast(report.Artifacts.Single(Function(artifact) artifact.Id = "nca-samples"), OutputTableArtifact)
        Dim errorRow = Enumerable.Range(2, audit.RowCount - 2).Single(Function(row) Object.Equals(audit.ValueAt(row, 1), 9))
        Assert.AreEqual("#N/A", CStr(audit.ValueAt(errorRow, 8)))
        Assert.AreEqual(nativeCode.ToString(CultureInfo.InvariantCulture), CStr(audit.ValueAt(errorRow, 9)))
    End Sub

    <TestMethod>
    Public Sub LimitedInputRefusesCaptureBeforeReadingEvenAcrossCompleteRows()
        Dim selected = SpreadsheetRangeReference.FromAddress("A2:B7", "Input", "Nca.xlsx")
        Dim reads = 0
        Dim captured = WindowsNcaSource.CaptureReference(selected, {1, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0}, False,
            New WorksheetCellAllowance(8), Sub()
                                            End Sub,
            Function(token)
                reads += 1
                Return Nothing
            End Function, CancellationToken.None)

        Assert.AreEqual(0, reads)
        Assert.IsFalse(captured.Input.Complete)
        Assert.AreEqual(0, captured.Input.Rows.Length)
        Dim validation = NcaWorksheet.Validate(captured.Input, New NcaWorksheetOptions With {.Dose = 80})
        Assert.IsFalse(validation.CanRun)
        Assert.AreEqual("incomplete-capture", validation.Status)
    End Sub

    <TestMethod>
    Public Sub ShiftedWorksheetReportKeepsObservedRowsAndBlankTerminalOutputs()
        Dim source = SpreadsheetRangeReference.FromAddress("A1:B6", "Input", "Nca.xlsx")
        Dim raw(,) As Object = {
            {"Time", "Concentration"}, {48.0, 0.0}, {48.1, 8.0}, {48.2, 1.0}, {48.3, 3.0}, {48.4, 1.0}
        }
        Dim captured = AcquireMock(source, {1, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0}, True, raw)
        Dim validation = NcaWorksheet.Validate(captured.Input, New NcaWorksheetOptions With {
            .Dose = 40, .DoseTime = 48, .Integration = NcaIntegration.Linear
        })
        Assert.IsTrue(validation.CanRun, validation.Status)
        Dim result = NcaWorksheet.Run(validation)
        Dim english = NcaWorksheet.AnalysisReport(result)
        Dim slovak = NcaWorksheet.AnalysisReport(result, slovak:=True)
        Dim code = "unresolved-terminal-decline"
        Dim warning = english.Artifacts.OfType(Of OutputDiagnosticArtifact)().Single(Function(item) item.Code = code)
        Assert.AreEqual(OutputDiagnosticSeverity.Warning, warning.Severity)
        StringAssert.Contains(warning.Message, "The terminal decline")
        StringAssert.Contains(slovak.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            Single(Function(item) item.Code = code).Message, "Terminálny pokles")

        Dim destination As New SpreadsheetOutputTarget With {
            .Destination = SpreadsheetOutputDestination.CurrentWorksheet, .WorksheetName = "Results", .StartRow = 1, .StartColumn = 1
        }
        Dim writes As New Global.System.Collections.Generic.List(Of ExcelDnaSharedWriteCommand)
        captured.Publish(english, Sub(report, guard)
            guard()
            Dim tables = report.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
            Dim requests = ResultTableWriteRequestFactory.CreateMany(tables.Select(Function(item) item.Model), Nothing, 0.05, destination)
            Dim plan = ExcelDnaSharedOutputPlanAdapter.Prepare(OutputLayoutPlanner.Create(report, destination),
                requests, destination, "Results", tables.Select(Function(item) item.Id).ToArray())
            plan.Execute(destination, "Results", AddressOf writes.Add, Sub(nextRow)
                                                                       End Sub)
        End Sub, CancellationToken.None)

        Dim metrics = writes.Single(Function(item) item.ArtifactId = "nca-metrics").Model.Values
        For Each id In {"lambda-z", "auc-inf-observed", "auc-inf-fitted", "mrt-inf-observed", "mrt-inf-fitted"}
            Dim row = Enumerable.Range(2, metrics.GetLength(0) - 2).
                Single(Function(index) Object.Equals(metrics(index, 1), id))
            Assert.IsNull(metrics(row, 3), id)
            Assert.AreEqual(code, metrics(row, 5), id)
        Next
        Dim areaRow = Enumerable.Range(2, metrics.GetLength(0) - 2).
            Single(Function(index) Object.Equals(metrics(index, 1), "auct"))
        Assert.AreEqual(1.25, CDbl(metrics(areaRow, 3)), 0.000000000002)
        Dim samples = writes.Single(Function(item) item.ArtifactId = "nca-samples").Model.Values
        Assert.AreEqual(0.0, samples(2, 6), "Dose-time zero stays numeric.")
        CollectionAssert.AreEqual(New Integer() {2, 3, 4, 5, 6},
            Enumerable.Range(2, 5).Select(Function(row) CInt(samples(row, 1))).ToArray())
    End Sub

    <TestMethod>
    Public Sub PublicationRetainsTheReportAcrossDenialAndChecksSourceBeforeMutation()
        Dim selected = SpreadsheetRangeReference.FromAddress("A2:B6", "Input", "Nca.xlsx")
        Dim raw As Object(,) = {{0.0R, 16.0R}, {1.0R, 8.0R}, {2.0R, 4.0R}, {3.0R, 2.0R}, {4.0R, 1.0R}}
        Dim token = CancellationToken.None
        Dim workbookReplaced = False
        Dim captured = WindowsNcaSource.CaptureReference(selected, {1, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0}, False,
            New WorksheetCellAllowance(Nothing), Sub()
                                                     If workbookReplaced Then Throw New DocumentLifecycleException(DocumentInvalidationReason.WorkbookClosed)
                                                 End Sub,
            Function(cancellation) ExcelDnaSharedApplicationAdapter.SnapshotValues(selected, raw, Nothing, Nothing,
                SpreadsheetDateSystem.Excel1900), token)
        Dim validation = NcaWorksheet.Validate(captured.Input, New NcaWorksheetOptions With {
            .Route = NcaRoute.Bolus, .Integration = NcaIntegration.LogLinear, .Dose = 160.0R})
        Dim retained = NcaWorksheet.AnalysisReport(NcaWorksheet.Run(validation))
        Dim writes = 0

        captured.Publish(retained, Sub(report, guard)
                                       Assert.AreSame(retained, report)
                                       ' The mock owner denies overwrite.
                                   End Sub, token)
        Assert.AreEqual(0, writes)
        Assert.ThrowsException(Of DocumentLifecycleException)(
            Sub() captured.Publish(retained, Sub(report, guard)
                                                 raw(4, 1) = 2.0R
                                                 guard()
                                                 writes += 1
                                             End Sub, token))
        Assert.AreEqual(0, writes)
        raw(4, 1) = 1.0R
        workbookReplaced = True
        Assert.ThrowsException(Of DocumentLifecycleException)(
            Sub() captured.Publish(retained, Sub(report, guard) writes += 1, token))
        Assert.AreEqual(0, writes)
        workbookReplaced = False
        captured.Publish(retained, Sub(report, guard)
                                       Assert.AreSame(retained, report)
                                       guard()
                                       writes += 1
                                   End Sub, token)
        Assert.AreEqual(1, writes)
    End Sub
End Class
