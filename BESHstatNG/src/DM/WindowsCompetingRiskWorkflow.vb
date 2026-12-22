Option Explicit On
Option Strict On

Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports System.Windows.Forms
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

Friend NotInheritable Class CompetingRiskStatusBinding
    Private sourceKey As String()
    Private numericEncoding As Boolean
    Friend Property SettingEncoding As Boolean

    Private Shared Function Key(source As SpreadsheetRangeData, headers As Boolean, sheetIdentity As String,
                                wholeColumn As Boolean) As String()
        Return {sheetIdentity, source.WorkbookId, source.WorkbookName, source.WorksheetId, source.WorksheetName,
            source.StartRow.ToString(CultureInfo.InvariantCulture), source.StartColumn.ToString(CultureInfo.InvariantCulture),
            If(wholeColumn, String.Empty, source.RowCount.ToString(CultureInfo.InvariantCulture)), headers.ToString()}
    End Function

    Friend Sub Clear(grid As DataGridView)
        sourceKey = Nothing
        grid.Rows.Clear()
    End Sub

    Friend Sub Bind(grid As DataGridView, source As SpreadsheetRangeData, headers As Boolean, sheetIdentity As String,
                    wholeColumn As Boolean, numeric As Boolean)
        Dim identity = Key(source, headers, sheetIdentity, wholeColumn)
        If sourceKey Is Nothing OrElse Not sourceKey.SequenceEqual(identity, StringComparer.Ordinal) OrElse
            numericEncoding <> numeric Then Clear(grid)
        sourceKey = identity
        numericEncoding = numeric
    End Sub

    Friend Sub RequireSource(grid As DataGridView, source As SpreadsheetRangeData, headers As Boolean, sheetIdentity As String,
                             wholeColumn As Boolean, numeric As Boolean)
        If sourceKey Is Nothing OrElse Not sourceKey.SequenceEqual(Key(source, headers, sheetIdentity, wholeColumn), StringComparer.Ordinal) OrElse
            numericEncoding <> numeric OrElse source.Rows.Skip(If(headers, 1, 0)).Any(Function(row)
                Dim kind = row(0).Kind
                Return (kind = SpreadsheetCellKind.Number AndAlso Not numeric) OrElse
                       (kind = SpreadsheetCellKind.Text AndAlso numeric AndAlso Not String.IsNullOrWhiteSpace(row(0).TextValue))
            End Function) Then
            Clear(grid)
            Throw New ArgumentException("Rediscover the current event status and confirm the censor and event roles.")
        End If
    End Sub
End Class

Friend NotInheritable Class CompetingRiskDestination
    Friend Property Target As SpreadsheetOutputTarget
    Friend Property Inspect As Func(Of OutputRectangle, OutputTargetFacts)
    Friend Property SourceBounds As IEnumerable(Of OutputRectangle) = Array.Empty(Of OutputRectangle)()
    Friend Property WriterHost As ExcelDnaSharedOutputHost
End Class

''' <summary>The selected typed cells and the lease checks owned by a single form run.</summary>
Friend NotInheritable Class CompetingRiskCapture
    Friend Property Data As SpreadsheetRangeSetData
    Friend Property SheetIdentity As String
    Friend Property Sheet As InteropExcel.Worksheet
    Friend Property WholeStatusColumn As Boolean
    Friend Property NativeRanges As InteropExcel.Range()
    Friend Property Verify As Action
End Class

''' <summary>Worksheet operations supplied by Excel or a simulated workbook before opening a form.</summary>
Friend NotInheritable Class CompetingRiskWorksheetBridge
    Friend Property ReadRanges As Func(Of IReadOnlyList(Of Excel2007RefEdit), Integer, CancellationToken, CompetingRiskCapture)
    Friend Property ReadColumns As Func(Of Integer(), Integer, CancellationToken, CompetingRiskCapture)
    Friend Property OpenOutput As Func(Of CompetingRiskCapture, CompetingRiskCapture, Integer, String, Func(Of Boolean), CompetingRiskOutputLease)
End Class

Friend NotInheritable Class CompetingRiskOutputLease
    Implements IDisposable

    Private ReadOnly _session As StatisticalOutputSession
    Private ReadOnly _destination As Func(Of CompetingRiskDestination)

    Friend Sub New(session As StatisticalOutputSession, destination As Func(Of CompetingRiskDestination))
        _session = session
        _destination = destination
    End Sub

    Friend Sub EnsureCurrent()
        _session.EnsureCurrent()
    End Sub

    Friend Function Publish(document As OutputDocument) As String
        Return WindowsCompetingRiskWorkflow.Write(document, _session, _destination)
    End Function

    Public Sub Dispose() Implements IDisposable.Dispose
        _session.Dispose()
    End Sub
End Class

Friend NotInheritable Class WindowsCompetingRiskWorkflow
    Friend Shared ReadOnly Limits As InputSizeLimits = InputSizeLimits.NativeWorksheet

    Private Sub New()
    End Sub

    ' Excel can invoke a modeless form with no WinForms context. Install one
    ' only while starting the async handler. Await and Progress capture it on
    ' the UI thread, and the Excel caller immediately gets its context back.
    Friend Shared Sub StartOnFormThread(owner As Control, start As System.Action)
        If owner.IsDisposed OrElse owner.Disposing OrElse Not owner.IsHandleCreated Then Return
        If owner.InvokeRequired Then
            owner.BeginInvoke(New System.Action(Sub() StartOnFormThread(owner, start)))
            Return
        End If
        Dim previous = SynchronizationContext.Current
        If TypeOf previous Is WindowsFormsSynchronizationContext Then
            start.Invoke()
            Return
        End If
        Try
            SynchronizationContext.SetSynchronizationContext(New WindowsFormsSynchronizationContext())
            start.Invoke()
        Finally
            SynchronizationContext.SetSynchronizationContext(previous)
        End Try
    End Sub

    Friend Shared Function Capture(ranges As InteropExcel.Range(), statusArea As Integer, token As CancellationToken,
                                   Optional verifyExtent As Action = Nothing) As CompetingRiskCapture
        If ranges.Any(Function(area) area Is Nothing OrElse area.Areas.Count <> 1) Then
            Throw New ArgumentException("Select one contiguous range for each input.")
        End If
        token.ThrowIfCancellationRequested()
        ' Fine-Gray training columns already have a shared extent. A profile
        ' RefEdit may instead select one full-height multi-column rectangle.
        Dim effective = ranges
        If ranges.Length = 1 AndAlso verifyExtent Is Nothing AndAlso ranges(0).Row = 1 AndAlso
           ranges(0).Rows.Count = ranges(0).Worksheet.Rows.Count Then
            Dim area = ranges(0)
            Dim original = ExcelDnaSharedApplicationAdapter.ToRangeReference(area)
            Dim last = ExcelDnaDataImporter.LastOccupiedRow(area)
            effective = {area.Worksheet.Range(ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(
                1, area.Column, last, area.Columns.Count))}
            verifyExtent = Sub()
                               ExcelDnaSharedApplicationAdapter.VerifyReference(original, ExcelDnaSharedApplicationAdapter.ToRangeReference(area))
                               If ExcelDnaDataImporter.LastOccupiedRow(area) <> last Then Throw New ArgumentException("Profile rows changed. Run again.")
                           End Sub
        End If
        Dim data = ExcelDnaSharedApplicationAdapter.ToRangeSetData(effective, Limits, token)
        Return New CompetingRiskCapture With {
            .Data = data, .Sheet = DirectCast(ranges(0).Worksheet, InteropExcel.Worksheet), .NativeRanges = ranges,
            .SheetIdentity = ExcelDnaOutputTargetAdapter.TargetIdentity(ranges(statusArea).Worksheet),
            .Verify = Sub()
                          token.ThrowIfCancellationRequested()
                          verifyExtent?.Invoke()
                          Dim current = ExcelDnaSharedApplicationAdapter.ToRangeSetData(effective, Limits, token)
                          If Not SameTraining(data, current) Then Throw New ArgumentException("The selected source cells changed. Run again.")
                      End Sub
        }
    End Function

    Friend Shared Function OpenOutput(training As CompetingRiskCapture, profiles As CompetingRiskCapture, kind As Integer,
                                      address As String, book As InteropExcel.Workbook, current As Func(Of Boolean)) As CompetingRiskOutputLease
        Dim ranges = If(profiles Is Nothing, training.NativeRanges, training.NativeRanges.Concat(profiles.NativeRanges).ToArray())
        Dim session = StatisticalOutputSession.Capture(training.Sheet, kind, address, book, current)
        Return New CompetingRiskOutputLease(session, Function()
            Return ResolveDestination(ranges, training.Sheet, kind, address, book,
                Sub()
                    training.Verify.Invoke()
                    If profiles IsNot Nothing Then profiles.Verify.Invoke()
                End Sub)
        End Function)
    End Function

    Friend Shared Sub SetCodeTypes(selector As ComboBox)
        selector.Items.Add("Integer")
        selector.Items.Add("Text")
        selector.SelectedIndex = 0
    End Sub

    Friend Shared Sub Discover(grid As DataGridView, selector As ComboBox, source As SpreadsheetRangeData, column As Integer,
                              hasHeaders As Boolean, binding As CompetingRiskStatusBinding, sheetIdentity As String,
                              Optional wholeColumn As Boolean = False)
        Dim observed As New List(Of String)
        Dim numeric As Boolean? = Nothing
        For Each row In source.Rows.Skip(If(hasHeaders, 1, 0))
            Dim cell = row(column)
            If cell.Kind = SpreadsheetCellKind.Blank OrElse
               (cell.Kind = SpreadsheetCellKind.Text AndAlso String.IsNullOrWhiteSpace(cell.TextValue)) Then Continue For
            Dim code As String
            If cell.Kind = SpreadsheetCellKind.Number Then
                code = cell.NumberValue.ToString("R", CultureInfo.InvariantCulture)
            ElseIf cell.Kind = SpreadsheetCellKind.Text Then
                code = cell.TextValue
            Else
                Throw New ArgumentException("The selected status column contains an invalid cell.")
            End If
            Dim isNumber = cell.Kind = SpreadsheetCellKind.Number
            If numeric.HasValue AndAlso numeric.Value <> isNumber Then Throw New ArgumentException("Status codes mix numbers and text.")
            numeric = isNumber
            Dim validated As New CompetingRiskStatusDefinition(CompetingRiskWorksheetWorkflow.StatusCode(code, isNumber), code)
            If Not observed.Contains(code, StringComparer.Ordinal) Then observed.Add(code)
            If observed.Count > 250 Then Throw New ArgumentException("Too many status codes for the worksheet editor.")
        Next
        Dim isNumericEncoding = numeric.GetValueOrDefault(selector.SelectedIndex = 0)
        binding.Bind(grid, source, hasHeaders, sheetIdentity, wholeColumn, isNumericEncoding)
        binding.SettingEncoding = True
        Try
            selector.SelectedIndex = If(isNumericEncoding, 0, 1)
        Finally
            binding.SettingEncoding = False
        End Try
        ' Do not replace an explicitly declared code, label or role.
        For Each code In observed
            If Not grid.Rows.Cast(Of DataGridViewRow)().Any(Function(row) Not row.IsNewRow AndAlso
                String.Equals(TryCast(row.Cells(0).Value, String), code, StringComparison.Ordinal)) Then
                grid.Rows.Add(code, code, False, False)
            End If
        Next
    End Sub

    Friend Shared Function SameTraining(first As SpreadsheetRangeSetData, second As SpreadsheetRangeSetData) As Boolean
        Return second IsNot Nothing AndAlso first.Ranges.Count = second.Ranges.Count AndAlso
            first.Ranges.Zip(second.Ranges, AddressOf SameArea).All(Function(matches) matches)
    End Function

    Friend Shared Function ValidationMessage(report As SpreadsheetValidationReport) As String
        Dim issue = report.Issues.FirstOrDefault(Function(item) item.Severity = SpreadsheetValidationSeverity.Error)
        If issue Is Nothing Then Return "The selected worksheet input could not be verified."
        Dim location = If(issue.WorksheetRow > 0 AndAlso issue.WorksheetColumn > 0,
            " " & SpreadsheetRangeAddress.ColumnLetters(issue.WorksheetColumn) & issue.WorksheetRow.ToString(CultureInfo.InvariantCulture),
            String.Empty)
        Dim field = issue.FieldPath & location
        Return If(field.Length = 0, issue.Message, field & " — " & issue.Message)
    End Function

    Friend Shared Function SameArea(a As SpreadsheetRangeData, b As SpreadsheetRangeData) As Boolean
        If a.WorkbookId <> b.WorkbookId OrElse a.WorkbookName <> b.WorkbookName OrElse a.WorksheetName <> b.WorksheetName OrElse
            a.WorksheetId <> b.WorksheetId OrElse a.Address <> b.Address OrElse a.StartRow <> b.StartRow OrElse a.StartColumn <> b.StartColumn OrElse
            a.DateSystem <> b.DateSystem OrElse Not Nullable.Equals(a.DateSerialOrigin, b.DateSerialOrigin) OrElse
            a.Rows.Count <> b.Rows.Count OrElse a.ColumnCount <> b.ColumnCount Then Return False
        For row = 0 To a.Rows.Count - 1
            For column = 0 To a.ColumnCount - 1
                Dim x = a.Rows(row)(column), y = b.Rows(row)(column)
                If x.Kind <> y.Kind OrElse BitConverter.DoubleToInt64Bits(x.NumberValue) <> BitConverter.DoubleToInt64Bits(y.NumberValue) OrElse
                    x.BooleanValue <> y.BooleanValue OrElse Not String.Equals(x.TextValue, y.TextValue, StringComparison.Ordinal) OrElse
                    x.NumberFormat <> y.NumberFormat OrElse x.NativeErrorCode <> y.NativeErrorCode Then Return False
            Next
        Next
        Return True
    End Function

    Friend Shared Function ReadMap(grid As DataGridView, numeric As Boolean, fineGray As Boolean,
                                  ByRef selected As SpreadsheetCellValue()) As CompetingRiskStatusMap
        grid.EndEdit()
        Dim censor As CompetingRiskStatusDefinition = Nothing
        Dim causes As New List(Of CompetingRiskStatusDefinition)
        Dim choices As New List(Of SpreadsheetCellValue)
        For Each row As DataGridViewRow In grid.Rows
            If row.IsNewRow Then Continue For
            Dim code = CompetingRiskWorksheetWorkflow.StatusCode(TryCast(row.Cells(0).Value, String), numeric)
            Dim definition As New CompetingRiskStatusDefinition(code, TryCast(row.Cells(1).Value, String))
            Dim isCensor = Object.Equals(row.Cells(2).Value, True)
            If isCensor Then
                If censor IsNot Nothing Then Throw New ArgumentException("Confirm exactly one censor code.")
                censor = definition
            Else
                causes.Add(definition)
            End If
            If Object.Equals(row.Cells(3).Value, True) Then
                If isCensor Then Throw New ArgumentException("Censoring cannot be selected as an event cause.")
                choices.Add(code)
            End If
        Next
        If censor Is Nothing Then Throw New ArgumentException("Confirm exactly one censor code.")
        If If(fineGray, choices.Count <> 1, choices.Count = 0) Then
            Throw New ArgumentException(If(fineGray, "Confirm one target event cause.", "Select one or more cause columns to show."))
        End If
        selected = choices.ToArray()
        Return New CompetingRiskStatusMap(censor, causes)
    End Function

    Friend Shared Function FirstEvent(map As CompetingRiskStatusMap, time As Integer, status As Integer, id As Integer,
                                     group As Integer, headers As Boolean, skip As Boolean, unit As String) As CompetingRiskAnalysisOptions
        Return New CompetingRiskAnalysisOptions(map, time, status, id, group,
            If(headers, SpreadsheetHeaderMode.Required, SpreadsheetHeaderMode.None),
            If(skip, SpreadsheetIncompleteObservationPolicy.Skip, SpreadsheetIncompleteObservationPolicy.Reject), timeUnit:=unit)
    End Function

    Friend Shared Function AalenJohansen(source As SpreadsheetRangeSetData, options As CompetingRiskAnalysisOptions,
                                         display As SpreadsheetCellValue(), token As CancellationToken) As OutputDocument
        Dim prepared = CompetingRiskPreparation.Prepare(source, options, cancellation:=token, limits:=Limits)
        If Not prepared.Success Then Throw New SpreadsheetInputValidationException(prepared.Validation)
        Return CompetingRiskApplicationService.Run(prepared.Data, display, token).Output
    End Function

    Friend Shared Function FitFineGray(source As SpreadsheetRangeSetData, options As FineGrayInputOptions,
                                      token As CancellationToken, Optional progress As IProgressReporter = Nothing) As FineGrayFittedModel
        Dim prepared = FineGrayPreparation.Prepare(source, options, cancellation:=token, limits:=Limits)
        If Not prepared.Success Then Throw New SpreadsheetInputValidationException(prepared.Validation)
        Return FineGrayApplicationService.Fit(prepared.Data, cancellation:=token, progress:=progress)
    End Function

    Friend Shared Function Write(document As OutputDocument, session As StatisticalOutputSession, sources As IEnumerable(Of InteropExcel.Range),
                                 sourceSheet As InteropExcel.Worksheet, kind As Integer, outputAddress As String,
                                 outputBook As InteropExcel.Workbook, Optional revalidate As Action = Nothing) As String
        Return Write(document, session, Function() ResolveDestination(sources, sourceSheet, kind, outputAddress, outputBook, revalidate))
    End Function

    Friend Shared Function Write(document As OutputDocument, session As StatisticalOutputSession,
                                 resolve As Func(Of CompetingRiskDestination)) As String
        Dim fault = document.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            FirstOrDefault(Function(item) item.Severity = OutputDiagnosticSeverity.Fault)
        If fault IsNot Nothing Then Return fault.Message
        If Not document.Artifacts.OfType(Of OutputTableArtifact)().Any() Then Throw New ArgumentException("No completed competing-risk tables.")
        session.EnsureCurrent()
        Dim destination = resolve()
        Dim bounds = ExcelDnaOutputTargetAdapter.Preflight(destination.Target, destination.Inspect(Nothing), document,
            Array.Empty(Of ResultTableOutputModel)())
        If destination.SourceBounds.Any(Function(area) area.Intersects(bounds)) Then
            Throw New ArgumentException("The output overlaps an input range.")
        End If
        TargetPlanner.Create(destination.Target, HostCapabilityProfiles.WindowsExcelDna(),
            destination.Inspect(bounds)).EnsureSupported()
        Return WritePrepared(document, session, destination.WriterHost).Message
    End Function

    Private Shared Function ResolveDestination(sources As IEnumerable(Of InteropExcel.Range), sourceSheet As InteropExcel.Worksheet,
                                               kind As Integer, outputAddress As String, outputBook As InteropExcel.Workbook,
                                               revalidate As Action) As CompetingRiskDestination
        Dim destination = If(kind = 0, SpreadsheetOutputDestination.CurrentWorksheet,
            If(kind = 1, SpreadsheetOutputDestination.NewWorksheet, SpreadsheetOutputDestination.NewWorkbook))
        Dim target As New SpreadsheetOutputTarget With {.Destination = destination, .StartRow = 1, .StartColumn = 1}
        Dim sheet As InteropExcel.Worksheet = Nothing
        Dim book = If(kind = 0, outputBook, DirectCast(sourceSheet.Parent, InteropExcel.Workbook))
        If kind = 0 Then
            sheet = WorksheetFromRefAdress(outputAddress, book)
            Dim anchor = sheet.Range(outputAddress)
            target.WorksheetName = sheet.Name
            target.StartRow = anchor.Row
            target.StartColumn = anchor.Column
        End If
        Dim occupiedByInput As New List(Of OutputRectangle)
        If sheet IsNot Nothing Then
            For Each source In sources
                If ExcelDnaOutputTargetAdapter.TargetIdentity(sheet) = ExcelDnaOutputTargetAdapter.TargetIdentity(source.Worksheet) Then
                    occupiedByInput.Add(New OutputRectangle(source.Row, source.Column, source.Row + source.Rows.Count - 1,
                                                             source.Column + source.Columns.Count - 1))
                End If
            Next
        End If

        Dim host As New ExcelDnaSharedOutputHost With {
            .Revalidate = Sub() revalidate?.Invoke(),
            .Target = Function(writer)
                          target.WorksheetName = writer.ws.Name
                          Return target
                      End Function,
            .Identities = Function(writer) Tuple.Create(ExcelDnaOutputTargetAdapter.TargetIdentity(writer.wb),
                                                        ExcelDnaOutputTargetAdapter.TargetIdentity(writer.ws)),
            .Inspect = Function(writer, intent) ExcelDnaOutputTargetAdapter.InspectWrite(intent, writer.wb, writer.ws),
            .Confirm = Function(observed) MessageBox.Show("The planned output contains cells with data. Overwrite?", "Overwrite",
                MessageBoxButtons.YesNo, MessageBoxIcon.Warning) = DialogResult.Yes
        }
        Return New CompetingRiskDestination With {
            .Target = target, .SourceBounds = occupiedByInput, .WriterHost = host,
            .Inspect = Function(bounds) ExcelDnaOutputTargetAdapter.Inspect(book, sheet, destination, bounds)
        }
    End Function

    ''' <summary>Executes the preflighted document. Host operations supply worksheet facts and cell writes.</summary>
    Friend Shared Function WritePrepared(document As OutputDocument, session As StatisticalOutputSession,
                                         host As ExcelDnaSharedOutputHost) As WriteResult
        session.EnsureCurrent()
        host.Revalidate.Invoke()
        session.FreezeInput()
        Dim writer = session.AcquireWriter()
        Dim target = host.Target(writer)
        Dim identity = host.Identities(writer)
        Dim layout = OutputLayoutPlanner.Create(document, target)
        Dim intent = ExcelDnaSharedOutputPlanAdapter.CreateWriteIntent(layout, Array.Empty(Of ResultTableOutputModel)(),
            Array.Empty(Of String)(), Nothing, identity.Item1, identity.Item2)
        writer.WriteLiteralText = True
        Dim writes As New List(Of Action)
        For Each position In layout.Placements.Where(Function(block) block.Bounds IsNot Nothing)
            Dim captured = position
            Dim model = DirectCast(captured.Artifact, OutputTableArtifact).Model
            writes.Add(Sub()
                           session.EnsureCurrent()
                           writer.WriteOutputBlockCore(New ResultTableOutputBlock(captured.Bounds.StartRow, captured.Bounds.StartColumn, model),
                                                       Nothing, Nothing, False, captured.Bounds)
                       End Sub)
        Next
        Return SafeWrite.Execute(intent, Function()
            session.EnsureCurrent()
            host.Revalidate.Invoke()
            Return host.Inspect(writer, intent)
        End Function, host.Confirm, writes, destinationCreated:=target.Destination <> SpreadsheetOutputDestination.CurrentWorksheet)
    End Function
End Class
