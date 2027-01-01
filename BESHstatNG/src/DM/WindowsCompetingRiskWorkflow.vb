Option Explicit On
Option Strict On

Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports System.Windows.Forms
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.AppInfrastructure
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
    Friend Property DescribeIdentities As Func(Of Tuple(Of String, String))
    Friend Property InspectRetained As Func(Of WriteIntent, WriteInspection)
    Friend Property InspectChartAreas As Action(Of IReadOnlyList(Of OutputRectangle))
    Friend Property InspectWriterChartAreas As Action(Of ExcelDnaResultWriter, IReadOnlyList(Of OutputRectangle))
    Friend Property InspectOwnedChartArea As Action(Of ExcelDnaResultWriter, OutputRectangle, OwnedWorksheetDrawing)
    Friend Property MeasureChartArea As Func(Of OutputRectangle, Tuple(Of Double, Double))
    Friend Property ResolveAnchoredFootprint As Func(Of Integer, Integer, System.Drawing.SizeF, OutputRectangle)
    Friend Property ResolveChartPosition As Func(Of System.Drawing.Rectangle, OutputRectangle)
    Friend Property ResolveWriterChartPosition As Func(Of ExcelDnaResultWriter, System.Drawing.Rectangle, OutputRectangle)
    Friend Property RenderCharts As Action(Of ExcelDnaResultWriter, IReadOnlyList(Of OutputRectangle), IReadOnlyList(Of CumulativeIncidencePlot), Action)
    Friend Property MarkExtract As Func(Of ExcelDnaResultWriter, OutputRectangle, String, Boolean)
End Class

''' <summary>The selected typed cells and the lease checks owned by a single form run.</summary>
Friend NotInheritable Class CompetingRiskCapture
    Friend Property Data As SpreadsheetRangeSetData
    Friend Property SheetIdentity As String
    Friend Property Sheet As InteropExcel.Worksheet
    Friend Property WholeStatusColumn As Boolean
    Friend Property NativeRanges As InteropExcel.Range()
    Friend Property Verify As Action
    Friend Property InputWarning As String
    Friend Property ReadCells As Long
    Friend Property VerifySelection As Action

    Friend Sub CheckCurrent(withSourceEvents As Boolean)
        If withSourceEvents AndAlso VerifySelection IsNot Nothing Then
            VerifySelection.Invoke()
        Else
            Verify.Invoke()
        End If
    End Sub
End Class

''' <summary>Worksheet operations supplied by Excel or a simulated workbook before opening a form.</summary>
Friend NotInheritable Class CompetingRiskWorksheetBridge
    Friend Property ReadRanges As Func(Of IReadOnlyList(Of Excel2007RefEdit), Integer, CancellationToken, CompetingRiskCapture)
    Friend Property ReadColumns As Func(Of Integer(), Integer, CancellationToken, CompetingRiskCapture)
    Friend Property OpenOutput As Func(Of CompetingRiskCapture, CompetingRiskCapture, Integer, String, Func(Of Boolean), CompetingRiskOutputLease)
    Friend Property OpenFineGrayWorkbook As Func(Of DetachedWorkbookHost)
End Class

Friend NotInheritable Class CompetingRiskOutputLease
    Implements IDisposable

    Private ReadOnly _session As StatisticalOutputSession
    Private ReadOnly _destination As Func(Of CompetingRiskDestination)
    Private ReadOnly _outputCells As Long?
    Private ReadOnly _defaultAlpha As Double
    Private ReadOnly _confirmProjection As Func(Of String, Boolean)

    Friend Sub New(session As StatisticalOutputSession, destination As Func(Of CompetingRiskDestination),
                   Optional confirmProjection As Func(Of String, Boolean) = Nothing)
        _session = session
        _destination = destination
        _confirmProjection = confirmProjection
        Dim preferences = AppGlobals.GetCurrentSettings()
        _outputCells = preferences.WorksheetOutputCells
        _defaultAlpha = preferences.DefaultAlpha
    End Sub

    Friend Sub EnsureCurrent()
        _session.EnsureCurrent()
    End Sub

    Friend Function Publish(document As OutputDocument, Optional plots As IReadOnlyList(Of CumulativeIncidencePlot) = Nothing,
                            Optional alpha As Double? = Nothing, Optional inputWarning As String = Nothing) As String
        Return WindowsCompetingRiskWorkflow.Write(document, _session, _destination, plots, If(alpha, _defaultAlpha),
            _outputCells, inputWarning, confirmProjection:=_confirmProjection)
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
                                   Optional verifyExtent As Action = Nothing, Optional maximum As Long? = Nothing,
                                   Optional allowEmpty As Boolean = False, Optional requiredAreas As Integer = Integer.MaxValue,
                                   Optional runInput As WorksheetCellAllowance = Nothing,
                                   Optional metadataVerification As Boolean = False) As CompetingRiskCapture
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
        Dim read As Long = 0
        Dim warnings As New List(Of String)
        Dim input = If(runInput, New WorksheetCellAllowance(If(maximum = 0L, 1L, maximum)))
        If runInput Is Nothing AndAlso maximum = 0L Then input.Consume(1)
        Dim replay = input.BeginAcquisition(), acquisition = input.BeginAcquisition()
        Dim before = acquisition.Remaining
        Dim references = If(metadataVerification, effective.Select(AddressOf ExcelDnaSharedApplicationAdapter.ToRangeReference).ToArray(), Nothing)
        Dim data = CapturePrefix(effective, acquisition, token, allowEmpty, requiredAreas, warnings)
        If before.HasValue Then read = before.Value - acquisition.Remaining.Value
        If runInput IsNot Nothing Then
            If Not Nullable.Equals(runInput.Maximum, AppGlobals.GetCurrentSettings().WorksheetInputCells) Then
                Throw New ArgumentException("The worksheet Input limit changed. Select the original data and run again.")
            End If
            input.CommitAcquisition(acquisition)
        End If
        Dim verifyContext As Action =
            Sub()
                token.ThrowIfCancellationRequested()
                verifyExtent?.Invoke()
                If runInput IsNot Nothing AndAlso Not Nullable.Equals(runInput.Maximum, AppGlobals.GetCurrentSettings().WorksheetInputCells) Then
                    Throw New ArgumentException("The worksheet Input limit changed. Select the original data and run again.")
                End If
            End Sub
        Return New CompetingRiskCapture With {
            .Data = data, .Sheet = DirectCast(ranges(0).Worksheet, InteropExcel.Worksheet), .NativeRanges = ranges,
            .SheetIdentity = ExcelDnaOutputTargetAdapter.TargetIdentity(ranges(statusArea).Worksheet),
            .InputWarning = String.Join(" ", warnings),
            .ReadCells = read,
            .VerifySelection = If(references Is Nothing, Nothing,
                Sub()
                    verifyContext()
                    For i = 0 To effective.Length - 1
                        ExcelDnaSharedApplicationAdapter.VerifyReference(references(i),
                            ExcelDnaSharedApplicationAdapter.ToRangeReference(effective(i)))
                    Next
                End Sub),
            .Verify = Sub()
                          verifyContext()
                          Dim current = CapturePrefix(effective, replay.BeginAcquisition(), token, allowEmpty, requiredAreas, New List(Of String))
                          If Not SameTraining(data, current) Then Throw New ArgumentException("The selected source cells changed. Run again.")
                      End Sub
        }
    End Function

    Private Shared Function CapturePrefix(areas As InteropExcel.Range(), allowance As WorksheetCellAllowance, token As CancellationToken,
                                          allowEmpty As Boolean, requiredAreas As Integer,
                                          warnings As List(Of String)) As SpreadsheetRangeSetData
        If Not allowance.Maximum.HasValue Then Return ExcelDnaSharedApplicationAdapter.ToRangeSetData(areas, Limits, token)
        Dim prefix As IWorksheetInputPrefix = Nothing
        Dim required = areas.Take(requiredAreas).ToArray()
        Dim result = ExcelDnaSharedApplicationAdapter.ReadAlignedAcquisition(required, allowance, token, prefix, allowEmpty)
        If prefix.WasTruncated Then warnings.Add(prefix.Describe("the selected ranges"))
        Dim optionalAreas = areas.Skip(requiredAreas).ToArray()
        If optionalAreas.Length = 0 Then Return result
        Dim optionalResult = ExcelDnaSharedApplicationAdapter.ReadAlignedAcquisition(optionalAreas, allowance, token, prefix, allowEmpty:=True)
        If prefix.WasTruncated Then warnings.Add(prefix.Describe("the comparison column"))
        If optionalResult.Ranges.Count = 0 Then
            For Each area In optionalAreas
                Dim reference = ExcelDnaSharedApplicationAdapter.ToRangeReference(area)
                result.Ranges.Add(New SpreadsheetRangeData With {.WorkbookId = reference.WorkbookId, .WorkbookName = reference.WorkbookName,
                    .WorksheetId = reference.WorksheetId, .WorksheetName = reference.WorksheetName, .StartRow = reference.StartRow,
                    .StartColumn = reference.StartColumn, .ColumnCount = reference.ColumnCount})
            Next
        Else
            result.Ranges.AddRange(optionalResult.Ranges)
        End If
        Return result
    End Function

    Friend Shared Function OpenOutput(training As CompetingRiskCapture, profiles As CompetingRiskCapture, kind As Integer,
                                      address As String, book As InteropExcel.Workbook, current As Func(Of Boolean),
                                      Optional verifySource As Action = Nothing) As CompetingRiskOutputLease
        Dim ranges = If(profiles Is Nothing, training.NativeRanges, training.NativeRanges.Concat(profiles.NativeRanges).ToArray())
        Dim maximum = AppGlobals.GetCurrentSettings().WorksheetOutputCells
        Dim session = StatisticalOutputSession.Capture(training.Sheet, kind, address, book,
            Function() current() AndAlso Nullable.Equals(AppGlobals.GetCurrentSettings().WorksheetOutputCells, maximum))
        Return New CompetingRiskOutputLease(session, Function()
            Return ResolveDestination(ranges, training.Sheet, kind, address, book,
                If(verifySource, Sub()
                                     training.Verify.Invoke()
                                     If profiles IsNot Nothing Then profiles.Verify.Invoke()
                                 End Sub))
        End Function, Function(preview) StatisticalOutputSession.ConfirmWorksheetOutput(Nothing, preview))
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

    Friend Shared Function ProjectAalenJohansen(source As SpreadsheetRangeSetData, options As CompetingRiskAnalysisOptions,
                                                display As IEnumerable(Of SpreadsheetCellValue), gray As Boolean, plot As Boolean,
                                                token As CancellationToken) As CompetingRiskAnalysisResult
        Dim prepared = CompetingRiskPreparation.Prepare(source, options, cancellation:=token, limits:=Limits)
        If Not prepared.Success Then Throw New SpreadsheetInputValidationException(prepared.Validation)
        Return CompetingRiskApplicationService.Run(prepared.Data, display, gray, plot, token)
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
                                 resolve As Func(Of CompetingRiskDestination), Optional plots As IReadOnlyList(Of CumulativeIncidencePlot) = Nothing,
                                 Optional alpha As Double? = Nothing, Optional outputCells As Long? = Nothing,
                                 Optional inputWarning As String = Nothing,
                                 Optional confirmProjection As Func(Of String, Boolean) = Nothing,
                                 Optional box As graphics.BoxPlot = Nothing,
                                 Optional friedman As FriedmanPreparation = Nothing,
                                 Optional blankRowsBetweenTables As Integer = 1,
                                 Optional agreement As AgreementPlotPayload = Nothing,
                                 Optional drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing,
                                 Optional observeWrite As Action(Of WriteResult) = Nothing) As String
        document = WorksheetOutputPrefix.ExcelProbabilities(document)
        Dim fault = document.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            FirstOrDefault(Function(item) item.Severity = OutputDiagnosticSeverity.Fault)
        If fault IsNot Nothing Then Return fault.Message
        Dim writesValues = document.Artifacts.OfType(Of OutputTableArtifact)().Any()
        If Not writesValues AndAlso (drawings Is Nothing OrElse drawings.Count = 0) Then
            Throw New ArgumentException("No completed worksheet results.")
        End If
        Dim remaining = WindowsWorksheetIo.Publication().Remaining
        If remaining.HasValue Then outputCells = If(outputCells.HasValue, Math.Min(outputCells.Value, remaining.Value), remaining.Value)
        session.EnsureCurrent()
        Dim destination = resolve()
        Dim facts = destination.Inspect(Nothing)
        Dim capabilities = HostCapabilityProfiles.WindowsExcelDna()
        TargetPlanner.Create(destination.Target, capabilities, facts).EnsureSupported()
        Dim prefix = WorksheetOutputPrefix.Create(document, destination.Target, If(writesValues, outputCells, Nothing),
            New OutputLayoutOptions(blankRowsBetweenTables, facts.MaxRows, facts.MaxColumns))
        Dim bounds = prefix.Layout.UsedBounds
        For Each placement In prefix.Layout.Placements.Where(Function(block) block.IsPlaced)
            If destination.SourceBounds.Any(Function(area) area.Intersects(placement.Bounds)) Then
                Throw New ArgumentException("The output overlaps an input range.")
            End If
            TargetPlanner.Create(destination.Target, capabilities, destination.Inspect(placement.Bounds)).EnsureSupported()
        Next
        If prefix.Retained > 0 AndAlso (box IsNot Nothing OrElse friedman IsNot Nothing OrElse agreement IsNot Nothing) Then
            Return WriteWithStatisticalCharts(document, session, destination, bounds, facts, prefix, outputCells, inputWarning,
                                             alpha, box, friedman, agreement, confirmProjection, observeWrite)
        End If
        Dim plannedDrawings As New List(Of Tuple(Of NativeWorksheetDrawing, OutputRectangle))
        Dim drawingWarnings As New List(Of String)
        Dim drawingRow = If(bounds Is Nothing, destination.Target.StartRow, bounds.EndRow + 2)
        If drawings Is Nothing AndAlso prefix.Retained = 0 AndAlso (box IsNot Nothing OrElse agreement IsNot Nothing) Then
            If agreement IsNot Nothing AndAlso agreement.Availability = AgreementPlotAvailability.Available Then
                drawings = {New NativeWorksheetDrawing(agreement.Title, Sub(sheet, area, notice) AddPreparedPlot(agreement, sheet, area, notice))}
            ElseIf box IsNot Nothing Then
                drawings = {New NativeWorksheetDrawing("Box plot", AddressOf box.AddBoxPlotAt)}
            End If
        End If
        If drawings IsNot Nothing Then
            For Each original As NativeWorksheetDrawing In drawings
                Dim request = original
                Try
                    If request.ResolveDependencies IsNot Nothing OrElse request.ResolvePreparedDependencies IsNot Nothing Then
                        Dim render = If(request.ResolveDependencies Is Nothing, request.Render, request.ResolveDependencies(prefix.Layout))
                        Dim prepare = If(request.ResolvePreparedDependencies Is Nothing, request.PrepareBeforeTables,
                                         request.ResolvePreparedDependencies(prefix.Layout))
                        request = New NativeWorksheetDrawing(request.Name, render, request.Rows, request.Columns,
                            request.FixedPosition, request.UnavailableReason, request.PointSize, request.BesideReport,
                            request.RowOffset, prepare, measureAnchoredFootprint:=request.MeasureAnchoredFootprint)
                    End If
                    If (request.Render Is Nothing AndAlso request.PrepareBeforeTables Is Nothing) OrElse Not String.IsNullOrEmpty(request.UnavailableReason) Then
                        Throw New ArgumentException(If(request.UnavailableReason, "A fitted chart payload is unavailable."))
                    End If
                    Dim area As OutputRectangle
                    If request.FixedPosition.HasValue Then
                        area = destination.ResolveChartPosition.Invoke(request.FixedPosition.Value)
                    Else
                        Dim firstRow = If(request.RowOffset.HasValue, destination.Target.StartRow + request.RowOffset.Value, drawingRow)
                        Dim firstColumn = If(request.BesideReport AndAlso bounds IsNot Nothing, bounds.EndColumn + 2, destination.Target.StartColumn)
                        area = If(request.MeasureAnchoredFootprint,
                            destination.ResolveAnchoredFootprint?.Invoke(firstRow, firstColumn, request.PointSize.Value), Nothing)
                        If area Is Nothing Then
                            Dim endRow = firstRow + request.Rows - 1
                            Dim endColumn = firstColumn + request.Columns - 1
                            If endRow > facts.MaxRows OrElse endColumn > facts.MaxColumns Then Throw New ArgumentException("Insufficient worksheet space.")
                            area = New OutputRectangle(firstRow, firstColumn, endRow, endColumn)
                        End If
                    End If
                    If request.PointSize.HasValue Then CheckDrawingSize(request, destination.MeasureChartArea?.Invoke(area))
                    If destination.SourceBounds.Any(Function(source) source.Intersects(area)) Then Throw New ArgumentException("The drawing area overlaps an input range.")
                    If request.PrepareBeforeTables IsNot Nothing AndAlso
                        (destination.InspectOwnedChartArea Is Nothing OrElse plannedDrawings.Any(Function(item) item.Item1.PrepareBeforeTables IsNot Nothing) OrElse
                         prefix.Layout.Placements.Any(Function(block) block.IsPlaced AndAlso block.Bounds.Intersects(area))) Then
                        Throw New ArgumentException(If(request.MeasureAnchoredFootprint,
                            request.Name & " needs a separate, inspectable drawing area.",
                            "The histogram needs a separate, inspectable drawing area."))
                    End If
                    destination.InspectChartAreas.Invoke({area})
                    plannedDrawings.Add(Tuple.Create(request, area))
                    If Not request.FixedPosition.HasValue Then drawingRow = area.EndRow + 2
                Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException
                    drawingWarnings.Add(request.Name & " omitted. " & ex.Message.Replace("CIF chart", "chart"))
                End Try
            Next
        End If
        Dim chartAreas As OutputRectangle() = Nothing
        Dim chartWarning As String = Nothing
        If plots IsNot Nothing AndAlso plots.Count > 0 AndAlso bounds IsNot Nothing Then
            Try
                Dim proposed = graphics.CumulativeIncidencePlotExcel.Placement(bounds, plots.Count, facts)
                If proposed.Any(Function(area) destination.SourceBounds.Any(Function(source) source.Intersects(area))) Then
                    Throw New ArgumentException("The CIF chart placement overlaps an input range.")
                End If
                If destination.InspectChartAreas Is Nothing OrElse destination.InspectWriterChartAreas Is Nothing OrElse destination.RenderCharts Is Nothing Then
                    Throw New ArgumentException("The destination does not support native CIF charts.")
                End If
                destination.InspectChartAreas.Invoke(proposed)
                chartAreas = proposed
            Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException
                If prefix.FirstOmittedTable Is Nothing Then Throw
                chartWarning = "CIF charts omitted. " & ex.Message
            End Try
        End If
        Dim outputNotice As String = Nothing
        Dim extractPreview As String = Nothing
        If prefix.FirstOmittedTable IsNot Nothing Then
            Dim firstOmission = prefix.FirstOmittedTable
            If document.Artifacts.Any(Function(artifact) artifact.Id = "table-ancova-model") Then
                Dim table = document.Artifacts.OfType(Of OutputTableArtifact)().FirstOrDefault(Function(item) item.Id = firstOmission)
                If table IsNot Nothing Then firstOmission = table.Caption
            End If
            extractPreview = $"Output will be truncated. The worksheet will receive {prefix.Retained} of {prefix.Requested} cells. " &
                $"The first omission will be {firstOmission}, row {prefix.FirstOmittedRow}, column {prefix.FirstOmittedColumn}. " &
                "Older results beyond the cutoff may remain."
            outputNotice = $"Output truncated. Wrote {prefix.Retained} of {prefix.Requested} cells at the configured limit of {outputCells.Value}. " &
                $"{prefix.Requested - prefix.Retained} cells were omitted. The first omitted position is {firstOmission}, " &
                $"row {prefix.FirstOmittedRow}, column {prefix.FirstOmittedColumn}. Previous output beyond the cutoff may remain. " &
                "Increase Output in Options to write the full report."
        End If
        Dim needsProjectionConsent = prefix.FirstOmittedTable IsNot Nothing OrElse
            chartWarning IsNot Nothing OrElse drawingWarnings.Count > 0
        Dim observed As WriteInspection = Nothing
        If prefix.Retained > 0 AndAlso destination.InspectRetained IsNot Nothing Then
            observed = destination.InspectRetained.Invoke(DescribeIntent(prefix.Layout, destination))
        End If
        If needsProjectionConsent AndAlso observed IsNot Nothing AndAlso observed.ConfirmationRequired Then
            extractPreview = JoinNotices(extractPreview, "The retained output contains cells with data.")
        End If
        If needsProjectionConsent AndAlso confirmProjection IsNot Nothing AndAlso
            Not confirmProjection.Invoke(JoinNotices(inputWarning, extractPreview, chartWarning, JoinNotices(drawingWarnings.ToArray()))) Then
            If observeWrite IsNot Nothing Then
                observeWrite(New WriteResult(OutputWriteState.CancelledByUser, WriteCodes.Cancelled,
                    "Output cancelled. No worksheet changes were made.", DescribeIntent(prefix.Layout, destination), False,
                    confirmationRequired:=True, overwriteApproved:=False))
            End If
            Return JoinNotices(inputWarning, "Output cancelled. No worksheet changes were made.")
        End If
        Dim inspectFootprint As Action(Of ExcelDnaResultWriter) = Nothing, recheckFootprint As Action = Nothing
        If chartAreas IsNot Nothing OrElse plannedDrawings.Count > 0 Then
            Dim inspected = If(chartAreas, Array.Empty(Of OutputRectangle)()).Concat(plannedDrawings.Select(Function(item) item.Item2)).ToArray()
            inspectFootprint = Sub(writer) destination.InspectWriterChartAreas.Invoke(writer, inspected)
            recheckFootprint = Sub() destination.InspectChartAreas.Invoke(inspected)
        End If
        Dim earlyDrawing = plannedDrawings.FirstOrDefault(Function(item) item.Item1.PrepareBeforeTables IsNot Nothing)
        If earlyDrawing IsNot Nothing Then plannedDrawings.Remove(earlyDrawing)
        Dim owned As OwnedWorksheetDrawing = Nothing
        Dim drawingFailure As String = Nothing
        Dim prepareDrawing As Action(Of ExcelDnaResultWriter) =
            Sub(writer)
                If earlyDrawing Is Nothing Then Return
                Try
                    Dim area = earlyDrawing.Item2
                    If earlyDrawing.Item1.MeasureAnchoredFootprint Then
                        area = MeasureOwnedFootprint(destination, writer, earlyDrawing)
                        destination.InspectWriterChartAreas.Invoke(writer, {area})
                        session.EnsureCurrent()
                    End If
                    owned = earlyDrawing.Item1.PrepareBeforeTables(writer.ws, area)
                    If owned Is Nothing Then Throw New InvalidOperationException(earlyDrawing.Item1.Name & " could not be created.")
                Catch ex As Exception When Not TypeOf ex Is OperationCanceledException AndAlso Not TypeOf ex Is DocumentLifecycleException
                    drawingFailure = DrawingFailureMessage(earlyDrawing.Item1, ex)
                End Try
                session.EnsureCurrent()
            End Sub
        Dim outcomeNotice As String
        Try
            outcomeNotice = WriteWithPlannedDrawings(document, session, destination, prefix, plannedDrawings, earlyDrawing,
                prepareDrawing, Function() owned, Function() drawingFailure, Sub() owned = Nothing, inspectFootprint, recheckFootprint,
                alpha, outputCells, inputWarning, outputNotice, chartWarning, drawingWarnings, chartAreas, plots, observeWrite, bounds, observed)
        Catch ex As Exception
            If owned IsNot Nothing Then
                Try
                    owned.Discard()
                Catch cleanup As Exception
                    ex.Data("OwnedChartCleanupFailure") = cleanup
                End Try
            End If
            Throw
        End Try
        If owned IsNot Nothing Then
            Try
                owned.Discard()
            Catch
                outcomeNotice = JoinNotices(outcomeNotice, If(earlyDrawing.Item1.MeasureAnchoredFootprint,
                    earlyDrawing.Item1.Name & " cleanup could not be confirmed.", "Histogram cleanup could not be confirmed."))
            End Try
        End If
        Return outcomeNotice
    End Function

    Private Shared Function WriteWithPlannedDrawings(document As OutputDocument, session As StatisticalOutputSession,
                                                      destination As CompetingRiskDestination, prefix As WorksheetOutputPrefix,
                                                      plannedDrawings As IReadOnlyList(Of Tuple(Of NativeWorksheetDrawing, OutputRectangle)),
                                                      earlyDrawing As Tuple(Of NativeWorksheetDrawing, OutputRectangle),
                                                      prepareDrawing As Action(Of ExcelDnaResultWriter), getOwned As Func(Of OwnedWorksheetDrawing),
                                                      getDrawingFailure As Func(Of String), releaseOwned As Action,
                                                      inspectFootprint As Action(Of ExcelDnaResultWriter), recheckFootprint As Action,
                                                      alpha As Double?, outputCells As Long?, inputWarning As String, outputNotice As String,
                                                      chartWarning As String, drawingWarnings As List(Of String), chartAreas As OutputRectangle(),
                                                      plots As IReadOnlyList(Of CumulativeIncidencePlot), observeWrite As Action(Of WriteResult),
                                                      bounds As OutputRectangle, expectedInspection As WriteInspection) As String
        If prefix.Retained = 0 Then
            If observeWrite IsNot Nothing Then
                observeWrite(New WriteResult(OutputWriteState.Completed, WriteCodes.Completed,
                    "No worksheet values were retained.", DescribeIntent(prefix.Layout, destination), False))
            End If
            If plannedDrawings.Count = 0 AndAlso earlyDrawing Is Nothing Then Return JoinNotices(inputWarning, outputNotice, JoinNotices(drawingWarnings.ToArray()))
            session.EnsureCurrent()
            destination.WriterHost.Revalidate.Invoke()
            recheckFootprint?.Invoke()
            session.FreezeInput()
            Dim drawingWriter = session.AcquireWriter()
            inspectFootprint?.Invoke(drawingWriter)
            prepareDrawing(drawingWriter)
            Dim drawingNotice = JoinNotices(inputWarning, outputNotice, getDrawingFailure(), JoinNotices(drawingWarnings.ToArray()))
            Return RenderAndFinishDrawings(session, destination, plannedDrawings, earlyDrawing, getOwned(), releaseOwned, drawingNotice)
        End If
        Dim checked = WritePrepared(document, session, destination.WriterHost, inspectFootprint, alpha, outputCells,
            destination, prefix.Layout, recheckFootprint, expectedInspection, beforeTables:=prepareDrawing)
        observeWrite?.Invoke(checked)
        If checked.State <> OutputWriteState.Completed Then Return JoinNotices(inputWarning, checked.Message)
        Dim notices = JoinNotices(inputWarning, outputNotice, chartWarning, getDrawingFailure(), JoinNotices(drawingWarnings.ToArray()))
        Try
            notices = RenderAndFinishDrawings(session, destination, plannedDrawings, earlyDrawing, getOwned(), releaseOwned, notices)
        Catch ex As Exception When earlyDrawing IsNot Nothing AndAlso
            (TypeOf ex Is OperationCanceledException OrElse TypeOf ex Is DocumentLifecycleException)
            Dim interrupted = If(earlyDrawing.Item1.MeasureAnchoredFootprint, earlyDrawing.Item1.Name, "The comparative histogram")
            Return JoinNotices("Tables written. " & interrupted & " could not be placed because output was interrupted.", notices)
        End Try
        Dim inputDisclosure = PersistDisclosure(session, destination, bounds, notices)
        If chartAreas Is Nothing Then Return JoinNotices(WithOutputWarnings(checked, document), inputDisclosure)
        Try
            session.EnsureCurrent()
            Dim writer = session.AcquireWriter()
            destination.InspectWriterChartAreas.Invoke(writer, chartAreas)
            destination.RenderCharts.Invoke(writer, chartAreas, plots, AddressOf session.EnsureCurrent)
            Return (WithOutputWarnings(checked, document) & " " & inputDisclosure).Trim()
        Catch ex As Exception
            Return If(ex.Data.Contains("OwnedChartCleanupFailure"),
                "Tables written. CIF chart rendering failed and chart cleanup could not be confirmed.",
                "Tables written. CIF chart rendering did not complete.") & " " & inputDisclosure
        End Try
    End Function

    Private Shared Function RenderAndFinishDrawings(session As StatisticalOutputSession, destination As CompetingRiskDestination,
                                                      drawings As IReadOnlyList(Of Tuple(Of NativeWorksheetDrawing, OutputRectangle)),
                                                      earlyPlan As Tuple(Of NativeWorksheetDrawing, OutputRectangle),
                                                      owned As OwnedWorksheetDrawing, releaseOwned As Action, notices As String) As String
        Dim drawingFailed As Boolean
        notices = RenderDrawings(session, destination, drawings, notices, owned, Sub() drawingFailed = True)
        If owned IsNot Nothing AndAlso drawingFailed Then
            Return JoinNotices(notices, earlyPlan.Item1.Name & " omitted because another requested drawing could not be placed.")
        End If
        Return FinishOwnedDrawing(session, destination, earlyPlan, owned, releaseOwned, notices)
    End Function

    Private Shared Function FinishOwnedDrawing(session As StatisticalOutputSession, destination As CompetingRiskDestination,
                                               plan As Tuple(Of NativeWorksheetDrawing, OutputRectangle), owned As OwnedWorksheetDrawing,
                                               releaseOwned As Action, notices As String) As String
        If owned Is Nothing Then Return notices
        Try
            session.EnsureCurrent()
            destination.WriterHost.Revalidate.Invoke()
            Dim writer = session.AcquireWriter()
            Dim area = If(plan.Item1.MeasureAnchoredFootprint, MeasureOwnedFootprint(destination, writer, plan), plan.Item2)
            destination.InspectOwnedChartArea.Invoke(writer, area, owned)
            session.EnsureCurrent()
            owned.Place(area)
            session.EnsureCurrent()
            releaseOwned()
            owned.OnPublished?.Invoke()
            Return notices
        Catch ex As Exception When Not TypeOf ex Is OperationCanceledException AndAlso Not TypeOf ex Is DocumentLifecycleException
            Return JoinNotices(notices, DrawingFailureMessage(plan.Item1, ex))
        End Try
    End Function

    Private Shared Function MeasureOwnedFootprint(destination As CompetingRiskDestination, writer As ExcelDnaResultWriter,
                                                  plan As Tuple(Of NativeWorksheetDrawing, OutputRectangle)) As OutputRectangle
        Dim area = MeasureAnchoredDrawing(writer.ws, plan.Item2.StartRow, plan.Item2.StartColumn, plan.Item1.PointSize.Value)
        If destination.SourceBounds.Any(Function(source) source.Intersects(area)) Then
            Throw New ArgumentException("The drawing area overlaps an input range.")
        End If
        Dim actual = DirectCast(writer.ws.Range(writer.ws.Cells(area.StartRow, area.StartColumn),
            writer.ws.Cells(area.EndRow, area.EndColumn)), InteropExcel.Range)
        CheckDrawingSize(plan.Item1, Tuple.Create(CDbl(actual.Width), CDbl(actual.Height)))
        Return area
    End Function

    Private Shared Function DrawingFailureMessage(drawing As NativeWorksheetDrawing, ex As Exception) As String
        Dim message = drawing.Name & " could not be created at its planned location."
        Dim aggregate = TryCast(ex, AggregateException)
        If ex.Data.Contains("OwnedChartCleanupFailure") OrElse
            (aggregate IsNot Nothing AndAlso aggregate.Flatten().InnerExceptions.Any(Function(item) item.Data.Contains("OwnedChartCleanupFailure"))) Then
            message &= " Chart cleanup could not be confirmed."
        End If
        Return message
    End Function

    Private Shared Function RenderDrawings(session As StatisticalOutputSession, destination As CompetingRiskDestination,
                                           drawings As IEnumerable(Of Tuple(Of NativeWorksheetDrawing, OutputRectangle)),
                                           notices As String, owned As OwnedWorksheetDrawing, drawingFailed As Action) As String
        Dim plannedDrawings = drawings.ToArray()
        If plannedDrawings.Length = 0 Then Return notices
        session.EnsureCurrent()
        Dim writer = session.AcquireWriter()
        Dim ready As New List(Of Tuple(Of NativeWorksheetDrawing, OutputRectangle))
        Dim nextAnchor As Integer? = Nothing
        'Validate after the tables are formatted, before any owned shape can intersect another drawing's guard.
        For Each planned In plannedDrawings
            Try
                session.EnsureCurrent()
                Dim footprint = If(planned.Item1.FixedPosition.HasValue,
                    destination.ResolveWriterChartPosition.Invoke(writer, planned.Item1.FixedPosition.Value), planned.Item2)
                If planned.Item1.MeasureAnchoredFootprint Then
                    footprint = MeasureAnchoredDrawing(writer.ws, If(nextAnchor, footprint.StartRow),
                        footprint.StartColumn, planned.Item1.PointSize.Value)
                End If
                If destination.SourceBounds.Any(Function(area) area.Intersects(footprint)) Then
                    Throw New ArgumentException("The drawing area overlaps an input range.")
                End If
                If planned.Item1.PointSize.HasValue Then
                    Dim actual = DirectCast(writer.ws.Range(writer.ws.Cells(footprint.StartRow, footprint.StartColumn),
                        writer.ws.Cells(footprint.EndRow, footprint.EndColumn)), InteropExcel.Range)
                    CheckDrawingSize(planned.Item1, Tuple.Create(CDbl(actual.Width), CDbl(actual.Height)))
                End If
                If owned Is Nothing Then
                    destination.InspectWriterChartAreas.Invoke(writer, {footprint})
                Else
                    destination.InspectOwnedChartArea.Invoke(writer, footprint, owned)
                End If
                ready.Add(Tuple.Create(planned.Item1, footprint))
                If planned.Item1.MeasureAnchoredFootprint Then nextAnchor = footprint.EndRow + 2
            Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException
                drawingFailed()
                notices = JoinNotices(notices, planned.Item1.Name & " omitted. " & ex.Message.Replace("CIF chart", "chart"))
            End Try
        Next
        For Each planned In ready
            Try
                session.EnsureCurrent()
                planned.Item1.Render(writer.ws, planned.Item2, notices)
            Catch ex As Exception
                drawingFailed()
                notices = JoinNotices(notices, DrawingFailureMessage(planned.Item1, ex))
            End Try
        Next
        Return notices
    End Function

    Private Shared Sub CheckDrawingSize(drawing As NativeWorksheetDrawing, measured As Tuple(Of Double, Double))
        If measured IsNot Nothing AndAlso
            (measured.Item1 < drawing.PointSize.Value.Width OrElse measured.Item2 < drawing.PointSize.Value.Height) Then
            Throw New ArgumentException("Unhide or widen destination rows and columns to fit the chart.")
        End If
    End Sub

    Private Shared Function JoinNotices(ParamArray values As String()) As String
        Return String.Join(Environment.NewLine, values.Where(Function(message) Not String.IsNullOrWhiteSpace(message)))
    End Function

    Private Shared Function WriteWithStatisticalCharts(document As OutputDocument, session As StatisticalOutputSession,
                                          destination As CompetingRiskDestination, bounds As OutputRectangle, facts As OutputTargetFacts,
                                          prefix As WorksheetOutputPrefix, maximum As Long?, input As String, alpha As Double?,
                                          box As graphics.BoxPlot, friedman As FriedmanPreparation, agreement As AgreementPlotPayload,
                                          confirm As Func(Of String, Boolean), observeWrite As Action(Of WriteResult)) As String
        Dim areas As OutputRectangle() = Nothing
        Dim omission As String = Nothing
        Dim scenes As New List(Of FriedmanPlotScene)
        Dim chartNames As New List(Of String)
        If agreement IsNot Nothing Then
            If agreement.Availability = AgreementPlotAvailability.Available Then
                chartNames.Add(agreement.Title)
            Else
                omission = agreement.Reason
            End If
        End If
        If friedman IsNot Nothing Then
            If friedman.Options.CriticalDifference Then chartNames.Add("critical-difference diagram")
            If friedman.Options.MeanRank Then chartNames.Add("mean-rank plot")
            If friedman.Plots IsNot Nothing AndAlso friedman.Plots.NativeAvailable Then
                If friedman.Options.CriticalDifference Then scenes.Add(FriedmanPlotScene.Build(friedman.Plots, False))
                If friedman.Options.MeanRank Then scenes.Add(FriedmanPlotScene.Build(friedman.Plots, True))
            Else
                omission = String.Join(" and ", chartNames) & " unavailable. " & friedman.Plots?.NativeDiagnostic
                chartNames.Clear()
            End If
        End If
        If box IsNot Nothing Then chartNames.Add("box plot")
        Dim requiredWidth As Double = 0, requiredHeight As Double = 0
        If scenes.Count > 0 Then
            requiredWidth = Math.Ceiling(Math.Max(If(box Is Nothing, 0, 720), scenes.Max(Function(scene) scene.Width)))
            requiredHeight = scenes.Sum(Function(scene) Math.Ceiling(scene.Height) + 24) + If(box Is Nothing, 0, 440)
        End If
        Try
            If chartNames.Count > 0 Then
                Dim proposed = graphics.CumulativeIncidencePlotExcel.Placement(bounds, 1, facts)
                If scenes.Count > 0 Then
                    Dim anchor = proposed(0)
                    Dim lastColumn = anchor.StartColumn + CInt(Math.Ceiling(requiredWidth / 42)) - 1
                    Dim lastRow = anchor.StartRow + CInt(Math.Ceiling(requiredHeight / 14)) - 1
                    If lastColumn > facts.MaxColumns OrElse lastRow > facts.MaxRows Then Throw New ArgumentException("The chart group exceeds the worksheet grid.")
                    proposed(0) = New OutputRectangle(anchor.StartRow, anchor.StartColumn, lastRow, lastColumn)
                End If
                If proposed.Any(Function(area) destination.SourceBounds.Any(Function(source) source.Intersects(area))) Then
                    Throw New ArgumentException("The inspected chart area overlaps a selected source.")
                End If
                destination.InspectChartAreas.Invoke(proposed)
                Dim dimensions = destination.MeasureChartArea?.Invoke(proposed(0))
                If dimensions IsNot Nothing AndAlso (dimensions.Item1 < requiredWidth OrElse dimensions.Item2 < requiredHeight) Then
                    Throw New ArgumentException("Unhide or widen destination rows and columns to fit the chart group.")
                End If
                areas = proposed
            End If
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException
            omission = (omission & " The following drawings will be omitted: " & String.Join(", ", chartNames) &
                ". " & ex.Message.Replace("CIF chart", "chart")).Trim()
        End Try
        Dim needsProjectionConsent = prefix.FirstOmittedTable IsNot Nothing OrElse omission IsNot Nothing
        Dim preview = If(prefix.FirstOmittedTable Is Nothing, Nothing,
            $"Output will be truncated. The worksheet will receive {prefix.Retained} of {prefix.Requested} cells. " &
            $"The first omission will be {prefix.FirstOmittedTable}, row {prefix.FirstOmittedRow}, column {prefix.FirstOmittedColumn}. Older values beyond the cutoff may remain.")
        Dim observed As WriteInspection = Nothing
        If destination.InspectRetained IsNot Nothing Then observed = destination.InspectRetained.Invoke(DescribeIntent(prefix.Layout, destination))
        If preview IsNot Nothing AndAlso observed IsNot Nothing AndAlso observed.ConfirmationRequired Then
            preview = JoinNotices(preview, "The retained output contains cells with data.")
        End If
        If needsProjectionConsent AndAlso confirm IsNot Nothing AndAlso Not confirm(JoinNotices(input, preview, omission)) Then
            If observeWrite IsNot Nothing Then
                observeWrite(New WriteResult(OutputWriteState.CancelledByUser, WriteCodes.Cancelled,
                    "Output cancelled. No worksheet changes were made.", DescribeIntent(prefix.Layout, destination), False,
                    confirmationRequired:=True, overwriteApproved:=False))
            End If
            Return JoinNotices(input, "Output cancelled. No worksheet changes were made.")
        End If
        Dim written = WritePrepared(document, session, destination.WriterHost, alpha:=alpha, outputCells:=maximum,
                                    destination:=destination, plannedLayout:=prefix.Layout,
                                    revalidateChartAreas:=Sub()
                                                              If areas IsNot Nothing Then destination.InspectChartAreas.Invoke(areas)
                                                          End Sub, expectedInspection:=observed)
        observeWrite?.Invoke(written)
        If written.State <> OutputWriteState.Completed Then Return JoinNotices(input, written.Message)
        Dim output = If(prefix.FirstOmittedTable Is Nothing, Nothing,
            $"Output truncated. Wrote {prefix.Retained} of {prefix.Requested} cells. The first omission is {prefix.FirstOmittedTable}, " &
            $"row {prefix.FirstOmittedRow}, column {prefix.FirstOmittedColumn}. Older values beyond the cutoff may remain.")
        Dim disclosure = String.Join(Environment.NewLine, {input, output, omission}.Where(Function(message) Not String.IsNullOrEmpty(message)))
        If areas IsNot Nothing Then
            Try
                session.EnsureCurrent()
                Dim writer = session.AcquireWriter()
                destination.InspectWriterChartAreas.Invoke(writer, areas)
                If agreement IsNot Nothing Then
                    AddPreparedPlot(agreement, writer.ws, areas(0), disclosure)
                ElseIf scenes.Count = 0 Then
                    box.AddBoxPlotAt(writer.ws, areas(0), disclosure)
                Else
                    Dim area = writer.ws.Range(writer.ws.Cells(areas(0).StartRow, areas(0).StartColumn),
                                               writer.ws.Cells(areas(0).EndRow, areas(0).EndColumn))
                    If CDbl(area.Width) < requiredWidth OrElse CDbl(area.Height) < requiredHeight Then
                        Throw New ArgumentException("The worksheet chart area is smaller than the planned drawings.")
                    End If
                    Dim surface As New FriedmanExcelSurface(writer.ws, box, disclosure)
                    FriedmanPlotRenderer.Render(friedman, CDbl(area.Left), CDbl(area.Top), surface, box IsNot Nothing,
                                                Function() Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Regression.IsCancellationRequested())
                End If
            Catch ex As Exception
                disclosure &= Environment.NewLine & If(ex.Data.Contains("OwnedChartCleanupFailure"),
                    "Tables written. Drawing failed and cleanup could not be confirmed.",
                    "Tables written. These drawings could not be created at the inspected location: " & String.Join(", ", chartNames) &
                    ". Choose another destination to retry.")
            End Try
        End If
        Return WithOutputWarnings(written, document) & " " & PersistDisclosure(session, destination, bounds, disclosure.Trim())
    End Function

    Private Shared Function PersistDisclosure(session As StatisticalOutputSession, destination As CompetingRiskDestination,
                                              bounds As OutputRectangle, warning As String) As String
        If String.IsNullOrWhiteSpace(warning) Then Return String.Empty
        If destination.MarkExtract IsNot Nothing Then
            Try
                session.EnsureCurrent()
                If destination.MarkExtract.Invoke(session.AcquireWriter(), bounds, warning) Then Return warning
            Catch ex As Exception
                ' The verified values are already published. A note failure does not invalidate them.
            End Try
        End If
        Return warning & " A worksheet note could not be added. Keep this warning with the result."
    End Function

    Private Shared Function WithOutputWarnings(result As WriteResult, document As OutputDocument) As String
        If result.State <> OutputWriteState.Completed Then Return result.Message
        Dim warnings = document.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            Where(Function(item) item.Id = "fine-gray-observed-plot-unavailable" OrElse
                  item.Id = WorksheetOutputPrefix.UnrepresentableTailDiagnostic).Select(Function(item) item.Message)
        Return String.Join(" ", {result.Message}.Concat(warnings))
    End Function

    Friend Shared Function ResolveDestination(sources As IEnumerable(Of InteropExcel.Range), sourceSheet As InteropExcel.Worksheet,
                                               kind As Integer, outputAddress As String, outputBook As InteropExcel.Workbook,
                                               revalidate As Action,
                                               Optional newWorksheetBook As InteropExcel.Workbook = Nothing) As CompetingRiskDestination
        Dim destination = If(kind = 0, SpreadsheetOutputDestination.CurrentWorksheet,
            If(kind = 1, SpreadsheetOutputDestination.NewWorksheet, SpreadsheetOutputDestination.NewWorkbook))
        Dim target As New SpreadsheetOutputTarget With {.Destination = destination, .WorksheetName = "Output", .StartRow = 1, .StartColumn = 1}
        Dim sheet As InteropExcel.Worksheet = Nothing
        Dim book = If(kind = 0, outputBook,
            If(newWorksheetBook, If(kind = 1 AndAlso sourceSheet IsNot Nothing, DirectCast(sourceSheet.Parent, InteropExcel.Workbook), Nothing)))
        If kind = 0 Then
            sheet = WorksheetFromRefAdress(outputAddress, book)
            Dim anchor = sheet.Range(SpreadsheetRangeAddress.Parse(outputAddress).Address)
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
            .Confirm = Function(observed) StatisticalOutputSession.ConfirmOverwriteOutput()
        }
        Return New CompetingRiskDestination With {
            .Target = target, .SourceBounds = occupiedByInput, .WriterHost = host,
            .Inspect = Function(bounds) ExcelDnaOutputTargetAdapter.Inspect(book, sheet, destination, bounds),
            .DescribeIdentities = Function() Tuple.Create(If(destination = SpreadsheetOutputDestination.NewWorkbook, Nothing,
                ExcelDnaOutputTargetAdapter.TargetIdentity(book)), If(sheet Is Nothing, Nothing, ExcelDnaOutputTargetAdapter.TargetIdentity(sheet))),
            .InspectRetained = Function(intent)
                                   If sheet IsNot Nothing Then Return ExcelDnaOutputTargetAdapter.InspectWrite(intent, book, sheet)
                                   TargetPlanner.Create(target, HostCapabilityProfiles.WindowsExcelDna(),
                                       ExcelDnaOutputTargetAdapter.Inspect(book, Nothing, destination)).EnsureSupported()
                                   Return New WriteInspection(intent, OutputOccupancy.Empty, "proposed-destination", Nothing)
                               End Function,
            .InspectChartAreas = Sub(areas)
                                     If sheet IsNot Nothing Then graphics.CumulativeIncidencePlotExcel.Inspect(sheet, areas)
                                 End Sub,
            .InspectWriterChartAreas = Sub(writer, areas) graphics.CumulativeIncidencePlotExcel.Inspect(writer.ws, areas),
            .InspectOwnedChartArea = Sub(writer, area, owned) graphics.CumulativeIncidencePlotExcel.Inspect(writer.ws, {area}, owned.NativeShape),
            .ResolveChartPosition = Function(points) DrawingRange(sheet, points),
            .ResolveAnchoredFootprint = Function(row, col, size) MeasureAnchoredDrawing(sheet, row, col, size),
            .ResolveWriterChartPosition = Function(writer, points) DrawingRange(writer.ws, points),
            .MeasureChartArea = Function(bounds)
                                    If sheet Is Nothing Then Return Nothing
                                    Dim range = sheet.Range(sheet.Cells(bounds.StartRow, bounds.StartColumn),
                                                            sheet.Cells(bounds.EndRow, bounds.EndColumn))
                                    Return Tuple.Create(CDbl(range.Width), CDbl(range.Height))
                                End Function,
            .RenderCharts = Sub(writer, areas, plots, checkpoint) graphics.CumulativeIncidencePlotExcel.Render(writer.ws, areas, plots, checkpoint),
            .MarkExtract = Function(writer, bounds, warning)
                               Dim cell = DirectCast(writer.ws.Cells(bounds.StartRow, bounds.StartColumn), InteropExcel.Range)
                               If cell.Comment IsNot Nothing Then Return False
                               Return cell.AddComment(warning) IsNot Nothing
                           End Function
        }
    End Function

    Friend Shared Function MeasureAnchoredDrawing(sheet As InteropExcel.Worksheet, firstRow As Integer, firstColumn As Integer,
                                                  size As System.Drawing.SizeF) As OutputRectangle
        If sheet Is Nothing Then Return Nothing
        If firstRow < 1 OrElse firstColumn < 1 OrElse firstRow > sheet.Rows.Count OrElse firstColumn > sheet.Columns.Count Then
            Throw New ArgumentException("Insufficient worksheet space.")
        End If
        Dim anchor = DirectCast(sheet.Cells(firstRow, firstColumn), InteropExcel.Range)
        Dim right = CDbl(anchor.Left) + size.Width
        Dim bottom = CDbl(anchor.Top) + size.Height
        Dim rows As Func(Of Integer, Double) = Function(i) CDbl(DirectCast(sheet.Cells(i, firstColumn), InteropExcel.Range).Top)
        Dim columns As Func(Of Integer, Double) = Function(i) CDbl(DirectCast(sheet.Cells(firstRow, i), InteropExcel.Range).Left)
        Dim lastRow = LocateDrawingCoordinate(rows, sheet.Rows.Count, BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(bottom) - 1))
        Dim lastColumn = LocateDrawingCoordinate(columns, sheet.Columns.Count, BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(right) - 1))
        Return New OutputRectangle(firstRow, firstColumn, lastRow, lastColumn)
    End Function

    Friend Shared Function DrawingRange(sheet As InteropExcel.Worksheet, points As System.Drawing.Rectangle) As OutputRectangle
        If sheet Is Nothing Then
            'Use a conservative grid footprint for proposed worksheet coordinates.
            'The newly owned target supplies its actual row and column sizes before rendering.
            If points.Left < 0 OrElse points.Top < 0 OrElse points.Width < 1 OrElse points.Height < 1 Then
                Throw New ArgumentException("The proposed drawing bounds are invalid.")
            End If
            Dim firstRow = 1 + CInt(Math.Floor(points.Top / 12.0R))
            Dim firstColumn = 1 + CInt(Math.Floor(points.Left / 42.0R))
            Dim lastRow = CInt(Math.Ceiling((CDbl(points.Top) + points.Height) / 12.0R))
            Dim lastColumn = CInt(Math.Ceiling((CDbl(points.Left) + points.Width) / 42.0R))
            If lastRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse lastColumn > SpreadsheetRangeAddress.ExcelMaxColumns Then
                Throw New ArgumentException("The proposed drawing exceeds the worksheet grid.")
            End If
            Return New OutputRectangle(firstRow, firstColumn, lastRow, lastColumn)
        End If
        Dim rows As Func(Of Integer, Double) = Function(index) CDbl(DirectCast(sheet.Cells(index, 1), InteropExcel.Range).Top)
        Dim columns As Func(Of Integer, Double) = Function(index) CDbl(DirectCast(sheet.Cells(1, index), InteropExcel.Range).Left)
        Return New OutputRectangle(LocateDrawingCoordinate(rows, sheet.Rows.Count, points.Top),
            LocateDrawingCoordinate(columns, sheet.Columns.Count, points.Left),
            LocateDrawingCoordinate(rows, sheet.Rows.Count, points.Bottom - 0.001R),
            LocateDrawingCoordinate(columns, sheet.Columns.Count, points.Right - 0.001R))
    End Function

    Private Shared Function LocateDrawingCoordinate(coordinate As Func(Of Integer, Double), maximum As Integer, points As Double) As Integer
        Dim low As Integer = 1, high As Integer = maximum
        While low < high
            Dim middle = low + (high - low + 1) \ 2
            If coordinate(middle) <= points Then
                low = middle
            Else
                high = middle - 1
            End If
        End While
        Return low
    End Function

    ''' <summary>Executes the preflighted document. Host operations supply worksheet facts and cell writes.</summary>
    Private Shared Function DescribeIntent(layout As OutputLayoutPlan, destination As CompetingRiskDestination) As WriteIntent
        Dim identity = destination.DescribeIdentities.Invoke()
        If layout.UsedBounds Is Nothing Then
            Return New WriteIntent("empty-worksheet-value-plan", destination.Target.WorksheetName, destination.Target,
                Array.Empty(Of WriteRegion)(), workbookIdentity:=identity.Item1, worksheetIdentity:=identity.Item2)
        End If
        Return ExcelDnaSharedOutputPlanAdapter.CreateWriteIntent(layout, Array.Empty(Of ResultTableOutputModel)(),
            Array.Empty(Of String)(), Nothing, identity.Item1, identity.Item2)
    End Function

    Friend Shared Function WritePrepared(document As OutputDocument, session As StatisticalOutputSession,
                                         host As ExcelDnaSharedOutputHost, Optional inspectCharts As Action(Of ExcelDnaResultWriter) = Nothing,
                                         Optional alpha As Double? = Nothing, Optional outputCells As Long? = Nothing,
                                         Optional destination As CompetingRiskDestination = Nothing,
                                         Optional plannedLayout As OutputLayoutPlan = Nothing,
                                         Optional revalidateChartAreas As Action = Nothing,
                                         Optional expectedInspection As WriteInspection = Nothing,
                                         Optional beforeTables As Action(Of ExcelDnaResultWriter) = Nothing) As WriteResult
        session.EnsureCurrent()
        host.Revalidate.Invoke()
        Dim deferred = destination?.InspectRetained IsNot Nothing
        Dim writer As ExcelDnaResultWriter = Nothing
        Dim target As SpreadsheetOutputTarget
        Dim identity As Tuple(Of String, String)
        If deferred Then
            target = destination.Target
            identity = destination.DescribeIdentities.Invoke()
        Else
            session.FreezeInput()
            writer = session.AcquireWriter()
            target = host.Target(writer)
            identity = host.Identities(writer)
        End If
        Dim layout = If(deferred, plannedLayout, Nothing)
        If layout Is Nothing Then layout = WorksheetOutputPrefix.Create(document, target, outputCells).Layout
        Dim intent = ExcelDnaSharedOutputPlanAdapter.CreateWriteIntent(layout, Array.Empty(Of ResultTableOutputModel)(),
            Array.Empty(Of String)(), Nothing, identity.Item1, identity.Item2)
        Dim writes As New List(Of Action)
        For Each position In layout.Placements.Where(Function(block) block.Bounds IsNot Nothing)
            Dim captured = position
            Dim model = DirectCast(captured.Artifact, OutputTableArtifact).Model
            writes.Add(Sub()
                           session.EnsureCurrent()
                           If writer Is Nothing Then
                               session.FreezeInput()
                               writer = session.AcquireWriter()
                               inspectCharts?.Invoke(writer)
                           End If
                           If beforeTables IsNot Nothing Then
                               Dim prepare = beforeTables
                               beforeTables = Nothing
                               prepare(writer)
                           End If
                           writer.WriteLiteralText = True
                           writer.WriteAuthorizedOutputBlock(New ResultTableOutputBlock(captured.Bounds.StartRow, captured.Bounds.StartColumn, model),
                                                       Nothing, alpha, False, captured.Bounds)
                       End Sub)
        Next
        Return SafeWrite.Execute(intent, Function()
            session.EnsureCurrent()
            host.Revalidate.Invoke()
            If deferred Then
                revalidateChartAreas?.Invoke()
                Dim current = destination.InspectRetained.Invoke(intent)
                If expectedInspection IsNot Nothing AndAlso
                    (current.State <> expectedInspection.State OrElse
                     Not String.Equals(current.ObservationIdentity, expectedInspection.ObservationIdentity, StringComparison.Ordinal)) Then
                    Return New WriteInspection(intent, OutputOccupancy.Rejected, "output.destination-changed", Nothing,
                        explanation:="The retained destination contents changed. Review the report and confirm again.")
                End If
                Return current
            End If
            inspectCharts?.Invoke(writer)
            Return host.Inspect(writer, intent)
        End Function, host.Confirm, writes, destinationCreated:=Not deferred AndAlso target.Destination <> SpreadsheetOutputDestination.CurrentWorksheet)
    End Function
End Class
