Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.survival
Imports BESHStatNG.Excel.Common

''' <summary>The detached cohort and the existing Fine–Gray report share one workbook publication.</summary>
Friend NotInheritable Class WindowsFineGrayWorkbook
    Friend Const ReportName As String = "Fine-Gray Regression"

    Private Sub New()
    End Sub

    Friend Shared Function Prepare(result As FineGrayAnalysisResult, comparison As FineGrayComparisonColumn,
                                   comparisonName As String, verify As Action) As OutputDocument
        Dim input = result.Model.Input
        Dim roles = input.Options.FirstEvent
        If input.Rows.Count >= SpreadsheetRangeAddress.ExcelMaxRows Then
            Throw New ArgumentException("The fitted rows and their header exceed one Excel Data worksheet. Select fewer training rows.")
        End If
        Dim headers As New List(Of String) From {"Row ID"}
        If roles.IdColumn >= 0 Then headers.Add("Subject ID")
        headers.Add("Follow-up time (" & roles.TimeUnit & ")")
        headers.Add("Event status")
        If roles.GroupColumn >= 0 Then headers.Add("Censoring group")
        If comparison IsNot Nothing Then headers.Add("Gray / observed group (" & comparisonName & ")")
        Dim names As New HashSet(Of String)(headers, StringComparer.OrdinalIgnoreCase)
        For i = 0 To input.Options.Predictors.Count - 1
            headers.Add(UniqueHeading(input.Design.RequiredPredictorNames(i), names))
        Next
        Dim design As Double(,) = Nothing
        If input.Options.Factors.Count > 0 Then
            design = input.Design.DesignMatrix
            For Each heading In input.Design.PredictorNames
                headers.Add(UniqueHeading("Design: " & heading, names))
            Next
        End If
        Dim cells(input.Rows.Count, headers.Count - 1) As Object
        For col = 0 To headers.Count - 1
            cells(0, col) = headers(col)
        Next
        Dim map = roles.StatusMap
        For i = 0 To input.Rows.Count - 1
            If i Mod 1024 = 0 Then verify()
            Dim row = input.Rows(i)
            Dim col As Integer = 0
            SetCell(cells, i + 1, col, row.TimeSource.WorksheetRow)
            If roles.IdColumn >= 0 Then SetCell(cells, i + 1, col, Category(row.Id))
            SetCell(cells, i + 1, col, row.Observation.Time)
            Dim status = If(row.Observation.CauseIndex < 0, map.Censor, map.Causes(row.Observation.CauseIndex))
            SetCell(cells, i + 1, col, Category(status.Code))
            If roles.GroupColumn >= 0 Then SetCell(cells, i + 1, col, Category(row.Group))
            If comparison IsNot Nothing Then
                Dim value As Object = Nothing
                Try
                    value = Category(comparison.Read(row))
                Catch ex As ArgumentException
                    ' The existing report already diagnoses an invalid display-only group.
                End Try
                SetCell(cells, i + 1, col, value)
            End If
            For j = 0 To input.Options.Predictors.Count - 1
                SetCell(cells, i + 1, col, CellValue(input.RetainedPredictorCell(i, j)))
            Next
            If design IsNot Nothing Then
                For j = 0 To design.GetLength(1) - 1
                    SetCell(cells, i + 1, col, design(i, j))
                Next
            End If
        Next
        Return New OutputDocument({New OutputTableArtifact("fine-gray-data",
            New ResultTableOutputModel(cells, headerTopRows:=1), "Analysed Fine–Gray records")})
    End Function

    Private Shared Sub SetCell(cells As Object(,), row As Integer, ByRef column As Integer, value As Object)
        cells(row, column) = value
        column += 1
    End Sub

    Private Shared Function UniqueHeading(heading As String, used As HashSet(Of String)) As String
        Dim result = heading
        Dim counter = 2
        While Not used.Add(result)
            result = heading & " (" & counter.ToString(Globalization.CultureInfo.InvariantCulture) & ")"
            counter += 1
        End While
        Return result
    End Function

    Private Shared Function Category(value As SpreadsheetCategoryValue) As Object
        If value Is Nothing Then Return Nothing
        Select Case value.Kind
            Case SpreadsheetCellKind.Number
                Return value.NumberValue
            Case SpreadsheetCellKind.Bool
                Return value.BooleanValue
            Case Else
                Return value.TextValue
        End Select
    End Function

    Private Shared Function CellValue(value As SpreadsheetCellValue) As Object
        Select Case value.Kind
            Case SpreadsheetCellKind.Number
                Return value.NumberValue
            Case SpreadsheetCellKind.Text
                Return value.TextValue
            Case SpreadsheetCellKind.Bool
                Return value.BooleanValue
            Case Else
                Throw New InvalidOperationException("The fitted cohort contains a value Excel cannot publish.")
        End Select
    End Function
End Class

''' <summary>New-workbook operations. The controlled host records the same plan and typed writes.</summary>
Friend NotInheritable Class DetachedWorkbookHost
    Friend Property Confirm As Func(Of String, Boolean)
    Friend Property Create As Func(Of OwnedReportWorkbook)
End Class

Friend NotInheritable Class OwnedReportWorkbook
    Friend Property AddSheet As Func(Of String, ExcelDnaResultWriter)
    Friend Property ObserveBlock As Action(Of ExcelDnaResultWriter, OutputBlockPlacement)
    Friend Property Draw As Action(Of ExcelDnaResultWriter, OutputRectangle(), IReadOnlyList(Of CumulativeIncidencePlot), Action)
    Friend Property Disclosure As Func(Of ExcelDnaResultWriter, OutputRectangle, String, Boolean)
    Friend Property Activate As Action(Of ExcelDnaResultWriter)
    Friend Property CloseUnsaved As Action
End Class

Partial Friend NotInheritable Class DeferredWorksheetWorkbook
    ''' <summary>Authorize both ordered sheets and all requested drawings before creating an owned workbook.</summary>
    Friend Shared Function PublishDetached(data As OutputDocument, report As OutputDocument, reportName As String,
                                           plots As IReadOnlyList(Of CumulativeIncidencePlot), alpha As Double,
                                           inputNotice As String, verify As Action, host As DetachedWorkbookHost) As String
        verify()
        Dim allowance = WindowsWorksheetIo.Publication(), remaining = allowance.Remaining
        Dim dataTarget As New SpreadsheetOutputTarget With {.WorksheetName = "Data", .StartRow = 1, .StartColumn = 1}
        Dim reportTarget As New SpreadsheetOutputTarget With {.WorksheetName = reportName, .StartRow = 1, .StartColumn = 1}
        Dim cohort = WorksheetOutputPrefix.Create(data, dataTarget, remaining)
        Dim output = WorksheetOutputPrefix.Create(WorksheetOutputPrefix.ExcelProbabilities(report), reportTarget,
            If(remaining.HasValue, remaining - cohort.Retained, Nothing))
        Dim warnings As New List(Of String)
        Dim requested = cohort.Requested + output.Requested
        Dim retained = cohort.Retained + output.Retained
        If retained < requested Then
            Dim first = If(cohort.FirstOmittedTable IsNot Nothing, cohort, output)
            Dim firstTarget = If(first Is cohort, dataTarget, reportTarget)
            warnings.Add($"Output truncated. The workbook extract includes {retained} of {requested} cells. " &
                $"Data retained {cohort.Retained} of {cohort.Requested} cells and {reportName} retained {output.Retained} of {output.Requested}. " &
                "First omission: " & DescribeOmission(first, firstTarget) & ". " &
                "Fitted subject counts describe the complete analysis. Increase Output in Options to write the full workbook.")
        End If
        Dim areas As OutputRectangle() = Array.Empty(Of OutputRectangle)()
        If plots.Count > 0 Then
            If retained < requested Then
                warnings.Add("The CIF charts were omitted because the workbook is an output extract.")
            Else
                areas = graphics.CumulativeIncidencePlotExcel.Placement(output.Layout.UsedBounds, plots.Count, New OutputTargetFacts())
            End If
        End If
        Dim disclosure = String.Join(Environment.NewLine, {inputNotice}.Concat(warnings).
            Concat(output.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().
                Where(Function(item) item.Severity = OutputDiagnosticSeverity.Warning).Select(Function(item) item.Message)).
            Where(Function(message) Not String.IsNullOrWhiteSpace(message)))
        If warnings.Count > 0 AndAlso Not host.Confirm.Invoke(disclosure) Then Return "Output cancelled. No workbook was created."

        Dim expectedRemaining = remaining
        Dim checkpoint As Action =
            Sub()
                verify()
                If Not Nullable.Equals(allowance.Maximum, AppGlobals.GetCurrentSettings().WorksheetOutputCells) OrElse
                   Not Nullable.Equals(expectedRemaining, allowance.Remaining) Then
                    Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
                End If
            End Sub
        checkpoint()
        If retained = 0 Then Return disclosure
        Dim owned As OwnedReportWorkbook = Nothing
        Try
            owned = host.Create.Invoke()
            checkpoint()
            Dim dataWriter = owned.AddSheet.Invoke("Data")
            WriteDetachedSheet(dataWriter, cohort, alpha, checkpoint, owned, expectedRemaining)
            checkpoint()
            Dim reportWriter = owned.AddSheet.Invoke(reportName)
            WriteDetachedSheet(reportWriter, output, alpha, checkpoint, owned, expectedRemaining)
            If areas.Length > 0 Then
                checkpoint()
                owned.Draw.Invoke(reportWriter, areas, plots, checkpoint)
            End If
            checkpoint()
            If disclosure.Length > 0 Then
                Dim marked = True
                If cohort.Layout.UsedBounds IsNot Nothing Then marked = owned.Disclosure.Invoke(dataWriter, cohort.Layout.UsedBounds, disclosure)
                If output.Layout.UsedBounds IsNot Nothing Then
                    marked = owned.Disclosure.Invoke(reportWriter, output.Layout.UsedBounds, disclosure) AndAlso marked
                End If
                If Not marked Then disclosure &= " A worksheet note could not be saved on every populated sheet."
            End If
            checkpoint()
            owned.Activate.Invoke(If(output.Retained > 0, reportWriter, dataWriter))
            checkpoint()
            Return disclosure
        Catch failure As Exception
            If owned IsNot Nothing Then
                Try
                    owned.CloseUnsaved.Invoke()
                Catch cleanup As Exception
                    failure.Data("OwnedWorkbookCleanupFailure") = cleanup
                    Throw New InvalidOperationException("Worksheet output stopped. Excel could not close the new incomplete workbook.", failure)
                End Try
            End If
            If TypeOf failure Is OperationCanceledException OrElse TypeOf failure Is DocumentLifecycleException Then Throw
            Throw New InvalidOperationException("Worksheet output stopped. " &
                If(owned Is Nothing, "No result workbook was opened. ", "The incomplete workbook was closed. ") & failure.Message, failure)
        End Try
    End Function

    Private Shared Function DescribeOmission(prefix As WorksheetOutputPrefix, target As SpreadsheetOutputTarget) As String
        Dim table = prefix.SourceDocument.Artifacts.OfType(Of OutputTableArtifact)().
            Single(Function(item) item.Id = prefix.FirstOmittedTable)
        Try
            Dim full = OutputLayoutPlanner.Create(prefix.SourceDocument, target, prefix.Layout.Options)
            Dim position = full.Placements.Single(Function(item) item.ArtifactId = table.Id).Bounds
            Return $"{target.WorksheetName}, row {position.StartRow + prefix.FirstOmittedRow - 1}, " &
                $"column {position.StartColumn + prefix.FirstOmittedColumn - 1} ({table.Caption})"
        Catch ex As ArgumentException
            Return $"{target.WorksheetName}, {table.Caption}, table row {prefix.FirstOmittedRow}, column {prefix.FirstOmittedColumn}"
        End Try
    End Function

    Private Shared Sub WriteDetachedSheet(writer As ExcelDnaResultWriter, prefix As WorksheetOutputPrefix, alpha As Double,
                                         verify As Action, owned As OwnedReportWorkbook, ByRef expectedRemaining As Long?)
        writer.WriteLiteralText = True
        For Each placement In prefix.Layout.Placements.Where(Function(item) item.IsPlaced)
            verify()
            owned.ObserveBlock?.Invoke(writer, placement)
            Dim bounds = placement.Bounds
            Dim model = DirectCast(placement.Artifact, OutputTableArtifact).Model
            writer.WriteAuthorizedOutputBlock(New ResultTableOutputBlock(bounds.StartRow, bounds.StartColumn, model),
                Nothing, alpha, False, bounds)
            If expectedRemaining.HasValue Then expectedRemaining -= CLng(model.RowCount) * model.ColumnCount
        Next
    End Sub

    Friend Shared Function NativeDetachedHost(owner As System.Windows.Forms.IWin32Window) As DetachedWorkbookHost
        Return New DetachedWorkbookHost With {
            .Confirm = Function(notice) StatisticalOutputSession.ConfirmWorksheetOutput(owner, notice),
            .Create = Function()
                          Dim app = DirectCast(AppGlobals.app, Microsoft.Office.Interop.Excel.Application)
                          Dim priorWindow = app.ActiveWindow
                          Dim book = app.Workbooks.Add(Microsoft.Office.Interop.Excel.XlWBATemplate.xlWBATWorksheet)
                          Dim first = True
                          Return New OwnedReportWorkbook With {
                              .AddSheet = Function(name)
                                              Dim sheet As Microsoft.Office.Interop.Excel.Worksheet
                                              If first Then
                                                  If book.Sheets.Count <> 1 OrElse book.Worksheets.Count <> 1 Then
                                                      Throw New InvalidOperationException("The new workbook did not provide an empty output sheet.")
                                                  End If
                                                  sheet = DirectCast(book.Worksheets.Item(1), Microsoft.Office.Interop.Excel.Worksheet)
                                                  first = False
                                              Else
                                                  sheet = DirectCast(book.Worksheets.Add(After:=book.Worksheets.Item(book.Worksheets.Count)),
                                                      Microsoft.Office.Interop.Excel.Worksheet)
                                              End If
                                              If book.ReadOnly OrElse sheet.ProtectContents Then
                                                  Throw New InvalidOperationException("The new output sheet is protected or read-only.")
                                              End If
                                              sheet.Name = name
                                              Return New ExcelDnaResultWriter With {.wb = book, .ws = sheet}
                                          End Function,
                              .Draw = Sub(writer, areas, plots, verify)
                                          graphics.CumulativeIncidencePlotExcel.Inspect(writer.ws, areas)
                                          graphics.CumulativeIncidencePlotExcel.Render(writer.ws, areas, plots, verify)
                                      End Sub,
                              .Disclosure = Function(writer, bounds, notice)
                                                Try
                                                    Dim cell = DirectCast(writer.ws.Cells(bounds.StartRow, bounds.StartColumn),
                                                        Microsoft.Office.Interop.Excel.Range)
                                                    Return cell.Comment Is Nothing AndAlso cell.AddComment(notice) IsNot Nothing
                                                Catch ex As System.Runtime.InteropServices.COMException
                                                    Return False
                                                End Try
                                            End Function,
                              .Activate = Sub(writer) writer.ws.Activate(),
                              .CloseUnsaved = Sub()
                                                  book.Close(SaveChanges:=False)
                                                  Try
                                                      priorWindow?.Activate()
                                                  Catch ex As System.Runtime.InteropServices.COMException
                                                      ' The original window may have been closed while the report was running.
                                                  End Try
                                              End Sub}
                      End Function}
    End Function
End Class
