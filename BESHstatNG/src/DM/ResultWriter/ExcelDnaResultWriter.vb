Option Explicit On
Imports BESHStatNG.Core

Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports Microsoft.Office.Interop.Excel

''' <summary>
''' Excel-DNA/Excel Interop writer for host-neutral result output blocks.
''' </summary>
''' <remarks>
''' This class contains the Excel-specific worksheet write and formatting code that previously
''' lived inside <c>ResultTable.vb</c>. Keeping it separate allows <c>ResultTable</c> to evolve
''' into a portable result object while preserving the existing Windows Excel-DNA behavior.
''' </remarks>
Public Class ExcelDnaResultWriter
    Inherits ResultTableWriterBase

    Public wb As Workbook
    Public ws As Worksheet
    Friend Property LastSharedWriteResult As Global.BESHStatNG.Excel.Common.WriteResult
    Friend Property PvalueHighlightAlphaOverride As Double?
    Friend Property WriteLiteralText As Boolean
    Private ReadOnly presentations As New Runtime.CompilerServices.ConditionalWeakTable(Of ResultTableOutputBlock, ResultTablePresentationIntent)
    Private ReadOnly allowance As WorksheetCellAllowance
    Private inputDisclosureReported As Boolean

    Public Sub New(Optional row As Integer = 1, Optional col As Integer = 1)
        MyBase.New(row, col)
        allowance = WindowsWorksheetIo.Publication()
    End Sub

    Protected Overrides Sub WriteOutputBlock(block As ResultTableOutputBlock)
        WriteReportBlocks({block}, Nothing, PvalueHighlightAlphaOverride, False)
    End Sub

    Public Overrides Sub WriteReport(tables As IReadOnlyList(Of ResultTable), separators As IReadOnlyList(Of Object(,)),
                                     blankRows As Boolean)
        If Not allowance.Maximum.HasValue Then
            MyBase.WriteReport(tables, separators, blankRows)
            Return
        End If
        Dim blocks As New List(Of ResultTableOutputBlock)
        Dim nextRow = Me.RowID
        For index = 0 To tables.Count - 1
            If index > 0 Then
                If separators IsNot Nothing Then
                    Dim separator = BuildOutputBlock(separators(index - 1)).Model
                    blocks.Add(New ResultTableOutputBlock(nextRow, Me.ColID, separator))
                    nextRow += separator.RowCount
                ElseIf blankRows Then
                    nextRow += 1
                End If
            End If
            Dim table = BuildOutputBlock(tables(index)).Model
            blocks.Add(New ResultTableOutputBlock(nextRow, Me.ColID, table))
            nextRow += table.RowCount
        Next
        WriteReportBlocks(blocks, Nothing, PvalueHighlightAlphaOverride, False)
        Me.setRowPointer(nextRow)
    End Sub

    Private Sub WriteReportBlocks(blocks As IReadOnlyList(Of ResultTableOutputBlock), format As String, alpha As Double?, autoFit As Boolean)
        If Not allowance.Maximum.HasValue Then
            For Each block In blocks
                WriteAuthorizedOutputBlock(block, format, alpha, autoFit)
            Next
            Dim first = blocks.FirstOrDefault(Function(block) block.Model.RowCount > 0 AndAlso block.Model.ColumnCount > 0)
            If first IsNot Nothing Then PublishReportDisclosure(New OutputRectangle(first.StartRow, first.StartColumn, first.EndRow, first.EndColumn), Nothing)
            Return
        End If
        If Not Nullable.Equals(allowance.Maximum, AppGlobals.GetCurrentSettings().WorksheetOutputCells) Then
            Throw New InvalidOperationException("The Output cell limit changed. Preview the report again before writing.")
        End If
        Dim remaining = allowance.Remaining.Value
        Dim requested As Long
        Dim retained As New List(Of OutputBlockPlacement)
        Dim omission As String = Nothing
        For index = 0 To blocks.Count - 1
            Dim block = blocks(index)
            If block.Model.RowCount = 0 OrElse block.Model.ColumnCount = 0 Then Continue For
            Dim cells = CLng(block.Model.RowCount) * block.Model.ColumnCount
            requested += cells
            If remaining = 0 Then
                If omission Is Nothing Then omission = $"table {index + 1}, row 1, column 1"
                Continue For
            End If
            Dim document As New OutputDocument({New OutputTableArtifact("table-" & (index + 1), block.Model)})
            Dim target As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet,
                .WorksheetName = If(Me.ws?.Name, "Output"), .StartRow = block.StartRow, .StartColumn = block.StartColumn}
            Dim prefix = WorksheetOutputPrefix.Create(document, target, remaining)
            remaining -= prefix.Retained
            If prefix.Requested <> prefix.Retained Then
                omission = $"table {index + 1}, row {prefix.FirstOmittedRow}, column {prefix.FirstOmittedColumn}"
            End If
            retained.AddRange(prefix.Layout.Placements)
        Next
        Dim planned = allowance.Remaining.Value - remaining
        If requested = 0 Then Return
        Dim positions = retained.Select(Function(item) item.Bounds).ToArray()
        Dim observed = ObserveReportExtract(positions)
        Dim notice = If(omission Is Nothing, Nothing,
            $"Output truncated. Wrote {planned} of {requested} cells. First omitted position is {omission}. Older values beyond the cutoff may remain.")
        If omission IsNot Nothing OrElse observed.Item1 Then
            Dim preview = If(omission Is Nothing, $"Write {planned} report cells?",
                $"Output will be truncated. Write {planned} of {requested} cells? The first omitted position will be {omission}. Older values beyond the cutoff may remain.")
            If observed.Item1 Then preview &= " The retained ranges contain values or formulas that will be overwritten."
            If Not ConfirmReportExtract(preview) Then Throw New OperationCanceledException("Worksheet output was declined.")
        End If
        If Not Nullable.Equals(allowance.Maximum, AppGlobals.GetCurrentSettings().WorksheetOutputCells) OrElse
           Not observed.Equals(ObserveReportExtract(positions)) Then
            Throw New InvalidOperationException("The worksheet destination or Output cell limit changed. Preview the report again.")
        End If
        Dim confirmed As Long
        WriteLiteralText = True
        Try
            For Each placement In retained
                Dim bounds = placement.Bounds
                Dim model = DirectCast(placement.Artifact, OutputTableArtifact).Model
                Dim count = CLng(model.RowCount) * model.ColumnCount
                WriteAuthorizedOutputBlock(New ResultTableOutputBlock(bounds.StartRow, bounds.StartColumn, model), format, alpha,
                                           autoFit AndAlso omission Is Nothing, bounds)
                confirmed += count
            Next
        Catch ex As Exception
            Throw New InvalidOperationException($"Worksheet output stopped after {confirmed} confirmed positions. A failed transfer may have written additional positions.", ex)
        End Try
        PublishReportDisclosure(positions.FirstOrDefault(), notice)
    End Sub

    Private Function ObserveReportExtract(positions As IReadOnlyList(Of OutputRectangle)) As Tuple(Of Boolean, String)
        If positions.Count = 0 Then Return Tuple.Create(False, "no-retained-positions")
        If ws Is Nothing Then
            ' The controlled writer fixture supplies its worksheet observation.
            Dim count = InspectReportExtract(positions)
            Return Tuple.Create(count > 0, count.ToString(Globalization.CultureInfo.InvariantCulture))
        End If
        Dim target As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet,
            .WorksheetName = ws.Name, .StartRow = RowID, .StartColumn = ColID}
        Dim intent As New WriteIntent("native-report", "native-report-destination", target,
            positions.Select(Function(bounds, index) New WriteRegion("block-" & index, bounds)),
            workbookIdentity:=ExcelDnaOutputTargetAdapter.TargetIdentity(ws.Parent),
            worksheetIdentity:=ExcelDnaOutputTargetAdapter.TargetIdentity(ws))
        Dim observed = ExcelDnaOutputTargetAdapter.InspectWrite(intent, DirectCast(ws.Parent, Workbook), ws)
        If observed.State <> OutputOccupancy.Empty AndAlso observed.State <> OutputOccupancy.Occupied Then
            Throw New InvalidOperationException(observed.Message)
        End If
        Return Tuple.Create(observed.ConfirmationRequired, observed.ObservationIdentity)
    End Function

    Private Sub PublishReportDisclosure(anchor As OutputRectangle, outputNotice As String)
        Dim input = WindowsWorksheetIo.InputDisclosure()
        If outputNotice Is Nothing AndAlso (inputDisclosureReported OrElse String.IsNullOrWhiteSpace(input)) Then Return
        inputDisclosureReported = True
        ReportExtractCompleted(anchor, String.Join(Environment.NewLine, {input, outputNotice}.
            Where(Function(message) Not String.IsNullOrWhiteSpace(message))))
    End Sub

    Friend Overridable Function InspectReportExtract(positions As IReadOnlyList(Of OutputRectangle)) As Long
        EnsureOutputWorksheet()
        Dim occupied As Long
        If Me.ws.ProtectContents Then Throw New ArgumentException("The output worksheet is protected.")
        For Each bounds In positions
            Dim region = Me.ws.Range(Me.ws.Cells(bounds.StartRow, bounds.StartColumn), Me.ws.Cells(bounds.EndRow, bounds.EndColumn))
            If Not Object.Equals(region.MergeCells, False) Then Throw New ArgumentException("The report extract intersects merged worksheet cells.")
            occupied += CLng(Me.ws.Application.WorksheetFunction.CountA(region))
        Next
        Return occupied
    End Function

    Friend Overridable Function ConfirmReportExtract(preview As String) As Boolean
        Return System.Windows.Forms.MessageBox.Show(preview, "Worksheet output", System.Windows.Forms.MessageBoxButtons.OKCancel,
                                                   System.Windows.Forms.MessageBoxIcon.Warning) = System.Windows.Forms.DialogResult.OK
    End Function

    Friend Overridable Sub ReportExtractCompleted(anchor As OutputRectangle, notice As String)
        If anchor IsNot Nothing Then
            Try
                Dim cell = DirectCast(Me.ws.Cells(anchor.StartRow, anchor.StartColumn), Range)
                If cell.Comment Is Nothing Then
                    cell.AddComment(notice)
                Else
                    notice &= " The existing worksheet note was preserved."
                End If
            Catch ex As Exception
                CoreServices.Logger.Warn("Worksheet extract disclosure could not be saved as a note. " & ex.Message)
                notice &= " The worksheet note could not be saved. Keep this warning with the result."
            End Try
        End If
        System.Windows.Forms.MessageBox.Show(notice, "Worksheet output")
    End Sub

    ''' <summary>
    ''' Writes a host-neutral shared-layer request using the already configured Windows
    ''' workbook/worksheet and row/column pointers. This is the Excel-DNA counterpart to
    ''' the Office.js writer used by the WebAssembly host.
    ''' </summary>
    Public Sub WriteSharedRequest(request As Global.BESHStatNG.Excel.Common.ResultTableWriteRequest)
        If request Is Nothing Then Throw New ArgumentNullException(NameOf(request))

        Dim model As ResultTableOutputModel = ToOutputModel(request)
        Dim block As New ResultTableOutputBlock(Me.RowID, Me.ColID, model)

        WriteReportBlocks(
            {block},
            request.PvalueNumberFormat,
            request.PvalueHighlightAlpha,
            request.AutoFit)

        Me.shiftRowPointer(model.RowCount)
    End Sub

    ' The UI prepares all commands and obtains overwrite consent before entering here.
    Friend Sub WritePlannedSharedRequests(prepared As ExcelDnaPreparedSharedOutput)
        If prepared Is Nothing Then Throw New ArgumentNullException(NameOf(prepared))
        If Me.ws Is Nothing Then Throw New InvalidOperationException("ExcelDnaResultWriter.ws must be set before writing.")
        Dim target As New Global.BESHStatNG.Excel.Common.SpreadsheetOutputTarget With {
            .Destination = prepared.Layout.Destination, .WorksheetName = CStr(Me.ws.Name),
            .StartRow = Me.RowID, .StartColumn = Me.ColID}
        prepared.Execute(target, CStr(Me.ws.Name),
            Sub(command) WritePresentedOutputBlock(
                New ResultTableOutputBlock(command.Bounds.StartRow, command.Bounds.StartColumn, command.Model),
                command.Presentation, command.PvalueNumberFormat, command.PvalueHighlightAlpha, command.AutoFit, command.Bounds),
            Sub(row) Me.setRowPointer(row))
    End Sub

    Friend Sub WriteSharedCommand(command As ExcelDnaSharedWriteCommand)
        Me.setRowPointer(command.Bounds.StartRow)
        WritePresentedOutputBlock(New ResultTableOutputBlock(command.Bounds.StartRow, command.Bounds.StartColumn, command.Model),
            command.Presentation, command.PvalueNumberFormat, command.PvalueHighlightAlpha, command.AutoFit, command.Bounds)
        Me.setRowPointer(command.Bounds.EndRow + 1)
    End Sub

    Private Sub WritePresentedOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                         numberFormat As String, alpha As Double?, autoFit As Boolean, bounds As OutputRectangle)
        presentations.Add(block, presentation)
        Try
            WriteAuthorizedOutputBlock(block, numberFormat, alpha, autoFit, bounds)
        Finally
            presentations.Remove(block)
        End Try
    End Sub

    Friend ReadOnly Property AvailableCells As Long?
        Get
            Return allowance.Remaining
        End Get
    End Property

    Friend Sub WriteAuthorizedOutputBlock(block As ResultTableOutputBlock, numberFormat As String, alpha As Double?,
                                          autoFit As Boolean, Optional bounds As OutputRectangle = Nothing)
        If block Is Nothing OrElse block.Model Is Nothing Then Return
        If Not Nullable.Equals(allowance.Maximum, AppGlobals.GetCurrentSettings().WorksheetOutputCells) Then
            Throw New InvalidOperationException("The Output setting changed. Review the report extract and confirm its destination again.")
        End If
        allowance.Consume(CLng(block.Model.RowCount) * block.Model.ColumnCount)
        WriteOutputBlockCore(block, numberFormat, alpha, autoFit, bounds)
    End Sub

    Friend Overridable Sub WriteOutputBlockCore(block As ResultTableOutputBlock,
                                     pvalueNumberFormatOverride As String,
                                     pvalueAlphaOverride As Nullable(Of Double),
                                     autoFit As Boolean,
                                     Optional plannedBounds As Global.BESHStatNG.Excel.Common.OutputRectangle = Nothing)
        If block Is Nothing OrElse block.Model Is Nothing Then Exit Sub
        If block.Model.Values Is Nothing OrElse block.Model.RowCount = 0 OrElse block.Model.ColumnCount = 0 Then Exit Sub

        EnsureOutputWorksheet()
        Dim presentation As ResultTablePresentationIntent = Nothing
        If Not presentations.TryGetValue(block, presentation) Then presentation = ResultTablePresentationIntent.Capture(block)
        WriteNativeOutputBlock(block, presentation, pvalueNumberFormatOverride, pvalueAlphaOverride, autoFit, plannedBounds)
    End Sub

    ' Recording seam only; the production implementation retains the same native guard.
    Friend Overridable Sub EnsureOutputWorksheet()
        If Me.ws Is Nothing Then Throw New InvalidOperationException("ExcelDnaResultWriter.ws must be set before writing.")
    End Sub

    Friend Overridable Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                                pvalueNumberFormatOverride As String, pvalueAlphaOverride As Double?, autoFit As Boolean,
                                                Optional plannedBounds As OutputRectangle = Nothing)
        Dim rng = Me.ws.Range(
            ws.Cells(If(plannedBounds Is Nothing, block.StartRow, plannedBounds.StartRow),
                     If(plannedBounds Is Nothing, block.StartColumn, plannedBounds.StartColumn)),
            ws.Cells(If(plannedBounds Is Nothing, block.EndRow, plannedBounds.EndRow),
                     If(plannedBounds Is Nothing, block.EndColumn, plannedBounds.EndColumn)))

        Const maximumTransferCells As Integer = 10000
        If CLng(block.Model.RowCount) * block.Model.ColumnCount <= maximumTransferCells Then
            AssignWorksheetValues(rng, block.Model.Values)
        Else
            Dim width = Math.Min(block.Model.ColumnCount, maximumTransferCells)
            Dim height = maximumTransferCells \ width
            For row = 0 To block.Model.RowCount - 1 Step height
                Dim rows = Math.Min(height, block.Model.RowCount - row)
                For column = 0 To block.Model.ColumnCount - 1 Step width
                    Dim columns = Math.Min(width, block.Model.ColumnCount - column)
                    Dim values(rows - 1, columns - 1) As Object
                    For y = 0 To rows - 1
                        For x = 0 To columns - 1
                            values(y, x) = block.Model.Values(row + y, column + x)
                        Next
                    Next
                    Dim corner As Range = DirectCast(rng.Cells.Item(row + 1, column + 1), Range)
                    AssignWorksheetValues(corner.Resize(rows, columns), values)
                Next
            Next
        End If

        If block.Model.IsResultTable Then
            Me.format(
                rng,
                presentation.HeaderTopRows,
                presentation.HeaderLeftColumns,
                presentation.FooterRows,
                New List(Of Integer)(presentation.PvalueColumns),
                New List(Of ResultTableCellAddress)(presentation.PvalueCells),
                presentation.TitleRows,
                pvalueNumberFormatOverride,
                pvalueAlphaOverride,
                presentation)
        End If

        If autoFit Then
            Try
                rng.Columns.AutoFit()
            Catch ex As Exception
                CoreServices.Logger.Warn("Failed to autofit a shared result range. " & ex.Message)
            End Try
        End If
    End Sub

    Private Sub AssignWorksheetValues(target As Range, values As Object(,))
        If Not WriteLiteralText Then
            target.Value = values
            Return
        End If
        Dim literal = DirectCast(values.Clone(), Object(,))
        For row = 0 To literal.GetLength(0) - 1
            For column = 0 To literal.GetLength(1) - 1
                Dim text = TryCast(literal(row, column), String)
                If text IsNot Nothing Then literal(row, column) = "'" & text
            Next
        Next
        target.Value2 = literal
    End Sub

    Private Shared Function ToOutputModel(request As Global.BESHStatNG.Excel.Common.ResultTableWriteRequest) As ResultTableOutputModel
        If request.Values Is Nothing OrElse request.Values.Count = 0 Then
            Throw New ArgumentException("The shared result request contains no rows.", NameOf(request))
        End If
        If request.Values(0) Is Nothing OrElse request.Values(0).Count = 0 Then
            Throw New ArgumentException("The shared result request contains no columns.", NameOf(request))
        End If

        Dim rowCount As Integer = request.Values.Count
        Dim columnCount As Integer = request.Values(0).Count
        Dim values(rowCount - 1, columnCount - 1) As Object

        For rowIndex As Integer = 0 To rowCount - 1
            Dim row As List(Of Object) = request.Values(rowIndex)
            If row Is Nothing OrElse row.Count <> columnCount Then
                Throw New ArgumentException("The shared result request is not rectangular.", NameOf(request))
            End If

            For columnIndex As Integer = 0 To columnCount - 1
                values(rowIndex, columnIndex) = row(columnIndex)
            Next
        Next

        Dim pvalueCells As New List(Of ResultTableCellAddress)()
        If request.PvalueCells IsNot Nothing Then
            For Each address As Global.BESHStatNG.Excel.Common.ResultTableBodyCellAddress In request.PvalueCells
                pvalueCells.Add(New ResultTableCellAddress(address.BodyRow, address.BodyColumn))
            Next
        End If

        Return New ResultTableOutputModel(
            values,
            request.HeaderTopRows,
            request.HeaderLeftColumns,
            request.FooterRows,
            request.PvalueColumns,
            request.TitleRows,
            request.IsResultTable,
            pvalueCells)
    End Function


    ''' <summary>
    ''' Applies statistical-table formatting to a written Excel range, including borders,
    ''' header shading, bolding, footer styling, title styling, and p-value highlighting.
    ''' </summary>
    Private Sub format(rng As Range,
                       hTop As Integer,
                       hLeft As Integer,
                       foots As Integer,
                       Pvals As List(Of Integer),
                       PvalueCells As List(Of ResultTableCellAddress),
                       TitlesCount As Integer,
                       Optional pvalueNumberFormatOverride As String = Nothing,
                       Optional pvalueAlphaOverride As Nullable(Of Double) = Nothing,
                       Optional presentation As ResultTablePresentationIntent = Nothing)
        Dim axis = If(presentation, New ResultTablePresentationIntent(hTop, hLeft, foots, TitlesCount))
        With rng
            'remove borders first
            .Borders(XlBordersIndex.xlInsideHorizontal).LineStyle = XlLineStyle.xlLineStyleNone
            .Borders(XlBordersIndex.xlInsideVertical).LineStyle = XlLineStyle.xlLineStyleNone
            .Borders(XlBordersIndex.xlEdgeLeft).LineStyle = XlLineStyle.xlLineStyleNone
            .Borders(XlBordersIndex.xlEdgeRight).LineStyle = XlLineStyle.xlLineStyleNone

            'set them as we want them now
            If axis.HasTopBorder Then .Borders(XlBordersIndex.xlEdgeTop).LineStyle = XlLineStyle.xlContinuous

            'set bottom border line (excluding footers)
            .Rows(axis.LastBodyRow(.Rows.Count)).Borders(XlBordersIndex.xlEdgeBottom).LineStyle = XlLineStyle.xlContinuous

            'HorizontalAlignment is causing error some times. In the help it is stated that:
            'Some of these constants may not be available to you, depending on the language support (U.S. English, for example)
            'that you've selected or installed.
            Try
                .HorizontalAlignment = XlHAlign.xlHAlignLeft
                .Interior.ColorIndex = XlColorIndex.xlColorIndexNone
            Catch
            End Try

            With .Font
                .Name = "Calibri Light"
                .Size = 10
                .Strikethrough = False
                .Superscript = False
                .Subscript = False
                .OutlineFont = False
                .Shadow = False
                .Underline = XlUnderlineStyle.xlUnderlineStyleNone
                .ColorIndex = XlColorIndex.xlColorIndexAutomatic
                .TintAndShade = 0
                .ThemeFont = XlThemeFont.xlThemeFontNone
                .Italic = False
                .Bold = False
            End With
        End With

        'bold Top headers, set background color and borders
        For i As Integer = 1 To hTop
            With rng.Rows(axis.TopHeaderRow(i))
                If i = hTop Then .Borders(XlBordersIndex.xlEdgeBottom).LineStyle = XlLineStyle.xlContinuous
                .Interior.Color = 14540253
                .Font.Bold = True
            End With
        Next

        'bold Left headers
        For i As Integer = 1 To axis.LegacyLastLeftHeaderColumn
            With rng.Columns(i)
                .Font.Bold = True
            End With
        Next

        'footers formatting
        For i As Integer = axis.FirstFooterRow(rng.Rows.Count) To rng.Rows.Count
            With rng.Rows(i)
                .Font.Size = 8
            End With
        Next

        'Titles formatting
        For i As Integer = 1 To TitlesCount
            With rng.Rows(i)
                .Font.Size = 10
                Try
                    .Interior.ColorIndex = XlColorIndex.xlColorIndexNone
                Catch
                End Try
                .Font.Bold = False
                If i = TitlesCount Then .Borders(XlBordersIndex.xlEdgeBottom).LineStyle = XlLineStyle.xlContinuous
            End With
        Next

        ApplyPValueFormatting(
            rng,
            hTop,
            hLeft,
            foots,
            Pvals,
            PvalueCells,
            TitlesCount,
            pvalueNumberFormatOverride,
            pvalueAlphaOverride,
            axis)
    End Sub

    ''' <summary>
    ''' Applies display formatting and significance highlighting to p-value columns and cells.
    ''' Excel custom number formats preserve the underlying numeric values and full precision.
    ''' </summary>
    Private Sub ApplyPValueFormatting(rng As Range,
                                      hTop As Integer,
                                      hLeft As Integer,
                                      foots As Integer,
                                      pvalueColumns As List(Of Integer),
                                      pvalueCells As List(Of ResultTableCellAddress),
                                      titlesCount As Integer,
                                      Optional pvalueNumberFormatOverride As String = Nothing,
                                      Optional pvalueAlphaOverride As Nullable(Of Double) = Nothing,
                                      Optional presentation As ResultTablePresentationIntent = Nothing)
        Dim hasColumns As Boolean = pvalueColumns IsNot Nothing AndAlso pvalueColumns.Count > 0
        Dim hasCells As Boolean = pvalueCells IsNot Nothing AndAlso pvalueCells.Count > 0
        If Not hasColumns AndAlso Not hasCells Then Exit Sub

        Dim axis = If(presentation, New ResultTablePresentationIntent(hTop, hLeft, foots, titlesCount))
        Dim firstBodyRow As Integer = axis.FirstBodyRow
        Dim lastBodyRow As Integer = axis.LastBodyRow(rng.Rows.Count)
        If firstBodyRow > lastBodyRow Then Exit Sub

        Dim numberFormat As String = ResolvePValueNumberFormat(pvalueNumberFormatOverride, AppGlobals.PValuePresentation)
        Dim pHighlightAlpha As Double = ResolvePValueAlpha(pvalueAlphaOverride, AppGlobals.DefaultAlpha)

        If hasColumns Then
            For Each bodyColumn As Integer In pvalueColumns
                Dim rangeColumn As Integer = axis.PvalueColumn(bodyColumn)
                If rangeColumn < 1 OrElse rangeColumn > rng.Columns.Count Then Continue For

                Try
                    Dim firstCell As Range = DirectCast(rng.Cells(firstBodyRow, rangeColumn), Range)
                    Dim lastCell As Range = DirectCast(rng.Cells(lastBodyRow, rangeColumn), Range)
                    Dim pvalueRange As Range = Me.ws.Range(firstCell, lastCell)
                    pvalueRange.NumberFormat = numberFormat
                Catch ex As Exception
                    CoreServices.Logger.Warn("Failed to apply p-value number format to a result column. " & ex.Message)
                End Try

                For rowIndex As Integer = firstBodyRow To lastBodyRow
                    Try
                        ApplyPValueHighlight(DirectCast(rng.Cells(rowIndex, rangeColumn), Range), pHighlightAlpha)
                    Catch
                        'A non-addressable cell in a marked column is intentionally ignored.
                    End Try
                Next
            Next
        End If

        If hasCells Then
            For Each address As ResultTableCellAddress In pvalueCells
                Dim rangeRow As Integer = axis.PvalueRow(address.BodyRow)
                Dim rangeColumn As Integer = axis.PvalueColumn(address.BodyColumn)

                If rangeRow < firstBodyRow OrElse rangeRow > lastBodyRow OrElse
                   rangeColumn < 1 OrElse rangeColumn > rng.Columns.Count Then Continue For

                Try
                    Dim pvalueCell As Range = DirectCast(rng.Cells(rangeRow, rangeColumn), Range)
                    pvalueCell.NumberFormat = numberFormat
                    ApplyPValueHighlight(pvalueCell, pHighlightAlpha)
                Catch ex As Exception
                    CoreServices.Logger.Warn("Failed to apply p-value formatting to a result cell. " & ex.Message)
                End Try
            Next
        End If
    End Sub

    Private Shared Sub ApplyPValueHighlight(cell As Range, alpha As Double)
        If cell Is Nothing Then Exit Sub

        Try
            If LegacyPValueIsHighlighted(cell.Value2, alpha, Globalization.CultureInfo.CurrentCulture) Then
                cell.Font.Color = RGB(50, 255, 50)
            End If
        Catch
            'Text/error cells in a marked column are intentionally left unchanged.
        End Try
    End Sub

    ' Pure seams for the historical Windows rules; intentionally independent of the
    ' canonical numeric-only semantic predicate. Numeric-looking text stays historical.
    Friend Shared Function LegacyPValueIsHighlighted(rawValue As Object, alpha As Double,
                                                     culture As Globalization.CultureInfo) As Boolean
        If rawValue Is Nothing OrElse TypeOf rawValue Is Boolean Then Return False
        Try
            Dim pvalue As Double = Convert.ToDouble(rawValue, culture)
            Return Not Double.IsNaN(pvalue) AndAlso Not Double.IsInfinity(pvalue) AndAlso
                pvalue >= 0.0 AndAlso pvalue <= alpha
        Catch
            Return False
        End Try
    End Function

    Friend Shared Function ResolvePValueAlpha(requested As Double?, defaultAlpha As Double) As Double
        If requested.HasValue AndAlso Not Double.IsNaN(requested.Value) AndAlso Not Double.IsInfinity(requested.Value) AndAlso
           requested.Value > 0.0 AndAlso requested.Value < 1.0 Then Return requested.Value
        Return defaultAlpha
    End Function

    Friend Shared Function ResolvePValueNumberFormat(requested As String, settings As PValuePresentationSettings) As String
        Return If(String.IsNullOrWhiteSpace(requested), PValuePresentation.BuildExcelNumberFormat(settings), requested)
    End Function
End Class

''' <summary>Collects positioned legacy report blocks without owning Excel objects.</summary>
Friend NotInheritable Class WorksheetReportSheet
    Inherits ResultTableWriterBase

    Friend ReadOnly Name As String
    Friend ReadOnly Blocks As New List(Of ResultTableOutputBlock)
    Friend ReadOnly Drawings As New List(Of NativeWorksheetDrawing)
    Friend ReadOnly Formulas As New Dictionary(Of String, OutputRectangle())
    Friend Property AfterValues As Action(Of Worksheet)
    Friend Property BeforeSheet As String
    Friend Property AutoFitRetained As Boolean
    Friend Property AutoFitCompleteReport As Boolean
    Friend Property HighlightAlpha As Double?
    Private projected As IReadOnlyList(Of OutputBlockPlacement)

    Friend Sub New(name As String)
        MyBase.New(1, 1)
        Me.Name = name
    End Sub

    Protected Overrides Sub WriteOutputBlock(block As ResultTableOutputBlock)
        If block.Model.RowCount > 0 AndAlso block.Model.ColumnCount > 0 Then Blocks.Add(block)
    End Sub

    Friend Sub WriteFormulas(values As Object(,), ParamArray dependencies As OutputRectangle())
        If values.Length = 0 Then Return
        Formulas.Add($"report-block-{Blocks.Count + 1}", dependencies)
        write(values)
    End Sub

    Friend Sub Bind(placements As IReadOnlyList(Of OutputBlockPlacement))
        projected = placements
    End Sub

    Friend Function Covers(bounds As OutputRectangle) As Boolean
        Return projected.Any(Function(item) item.Bounds.Contains(bounds))
    End Function
End Class

Friend NotInheritable Class OwnedWorksheetDrawing
    Friend ReadOnly NativeShape As Shape
    Friend ReadOnly Place As Action(Of OutputRectangle)
    Friend ReadOnly Discard As System.Action
    Friend ReadOnly OnPublished As System.Action

    Friend Sub New(nativeShape As Shape, place As Action(Of OutputRectangle), discard As System.Action,
                   Optional onPublished As System.Action = Nothing)
        Me.NativeShape = nativeShape
        Me.Place = place
        Me.Discard = discard
        Me.OnPublished = onPublished
    End Sub
End Class

Friend Delegate Sub RenderWorksheetDrawing(sheet As Worksheet, bounds As OutputRectangle, notice As String)
Friend Delegate Sub BindRegressionChartSeries(index As Integer, chartType As XlChartType, name As String, x As Double(), y As Double())

''' <summary>The recording boundary for planning and publishing a new workbook.</summary>
Friend NotInheritable Class DeferredRegressionPublication
    Friend Property Confirm As Func(Of String, Boolean)
    Friend Property CurrentOutputLimit As Func(Of Long?)
    Friend Property Write As Action(Of String, OutputBlockPlacement)
    Friend Property Draw As Action(Of String, NativeWorksheetDrawing)
End Class
Friend Delegate Function PrepareWorksheetDrawing(sheet As Worksheet, bounds As OutputRectangle) As OwnedWorksheetDrawing

Friend NotInheritable Class NativeWorksheetDrawing
    Friend ReadOnly Name As String
    Friend ReadOnly Render As RenderWorksheetDrawing
    Friend ReadOnly Rows As Integer
    Friend ReadOnly Columns As Integer
    Friend ReadOnly FixedPosition As System.Drawing.Rectangle?
    Friend ReadOnly UnavailableReason As String
    Friend ReadOnly PointSize As System.Drawing.SizeF?
    Friend ReadOnly BesideReport As Boolean
    Friend ReadOnly RowOffset As Integer?
    Friend ReadOnly PrepareBeforeTables As PrepareWorksheetDrawing
    Friend ReadOnly ResolveDependencies As Func(Of OutputLayoutPlan, RenderWorksheetDrawing)
    Friend ReadOnly ResolvePreparedDependencies As Func(Of OutputLayoutPlan, PrepareWorksheetDrawing)
    Friend ReadOnly MeasureAnchoredFootprint As Boolean
    Friend ReadOnly ReplaySeries As Action(Of BindRegressionChartSeries)

    Friend Sub New(name As String, render As RenderWorksheetDrawing,
                   Optional rows As Integer = 21, Optional columns As Integer = 11,
                   Optional fixedPosition As System.Drawing.Rectangle? = Nothing,
                   Optional unavailableReason As String = Nothing,
                   Optional pointSize As System.Drawing.SizeF? = Nothing,
                   Optional besideReport As Boolean = False, Optional rowOffset As Integer? = Nothing,
                   Optional prepareBeforeTables As PrepareWorksheetDrawing = Nothing,
                   Optional resolveDependencies As Func(Of OutputLayoutPlan, RenderWorksheetDrawing) = Nothing,
                   Optional measureAnchoredFootprint As Boolean = False,
                   Optional replaySeries As Action(Of BindRegressionChartSeries) = Nothing,
                   Optional resolvePreparedDependencies As Func(Of OutputLayoutPlan, PrepareWorksheetDrawing) = Nothing)
        Me.Name = name
        Me.Render = render
        Me.Rows = rows
        Me.Columns = columns
        Me.FixedPosition = fixedPosition
        Me.UnavailableReason = unavailableReason
        Me.PointSize = pointSize
        Me.BesideReport = besideReport
        Me.RowOffset = rowOffset
        Me.PrepareBeforeTables = prepareBeforeTables
        Me.ResolveDependencies = resolveDependencies
        Me.ResolvePreparedDependencies = resolvePreparedDependencies
        Me.MeasureAnchoredFootprint = measureAnchoredFootprint
        Me.ReplaySeries = replaySeries
    End Sub

    Friend Shared Function AtAnchor(name As String, width As Double, height As Double,
                                    draw As System.Action(Of Worksheet, Range, String),
                                    Optional besideReport As Boolean = False, Optional rowOffset As Integer? = Nothing,
                                    Optional unavailable As String = Nothing,
                                    Optional replaySeries As Action(Of BindRegressionChartSeries) = Nothing) As NativeWorksheetDrawing
        Return New NativeWorksheetDrawing(name,
            Sub(sheet, bounds, notice)
                draw(sheet, DirectCast(sheet.Cells(bounds.StartRow, bounds.StartColumn), Range), notice)
            End Sub, rows:=CInt(Math.Ceiling(height / 12)), columns:=CInt(Math.Ceiling(width / 42)),
            pointSize:=New System.Drawing.SizeF(CSng(width), CSng(height)), unavailableReason:=unavailable,
            besideReport:=besideReport, rowOffset:=rowOffset, replaySeries:=replaySeries)
    End Function
End Class

''' <summary>Authorizes the value footprint of a complete, ordered new-workbook report.</summary>
Partial Friend NotInheritable Class DeferredWorksheetWorkbook
    Private ReadOnly sheets As New List(Of WorksheetReportSheet)
    Private ReadOnly charts As New List(Of Tuple(Of String, Action(Of Workbook)))
    Friend Property ActivateSheetName As String
    Friend Property TruncatedOutputNotice As String
    Friend Property PublicationRefusal As String

    Friend Function Add(name As String, Optional beforeSheet As String = Nothing) As WorksheetReportSheet
        If sheets.Any(Function(sheet) String.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase)) Then
            Throw New ArgumentException("Report worksheets must have distinct names.")
        End If
        Dim result As New WorksheetReportSheet(name) With {.BeforeSheet = beforeSheet}
        sheets.Add(result)
        Return result
    End Function

    Friend Sub AddTables(name As String, tables As List(Of Global.BESHStatNG.Core.ResultTable), Optional autoFit As Boolean = False)
        If tables Is Nothing OrElse tables.Count = 0 Then Return
        Dim target = Add(name)
        target.AutoFitRetained = autoFit
        Dim report As New ProcessListofResultTables(tables)
        report.writeToSheet(target, True)
    End Sub

    Friend ReadOnly Property ReportSheets As IReadOnlyList(Of WorksheetReportSheet)
        Get
            Return sheets.AsReadOnly()
        End Get
    End Property

    Friend Sub AddChart(name As String, render As Action(Of Workbook))
        charts.Add(Tuple.Create(name, render))
    End Sub

    Friend Shared Function PlanSheetValues(sheet As WorksheetReportSheet, ByRef remaining As Long?,
                                           ByRef requested As Long, ByRef retained As Long,
                                           ByRef firstOmission As String) As List(Of OutputBlockPlacement)
        If remaining.HasValue Then
            Dim throughSelectionDetails As Long = 0
            For Each block In sheet.Blocks
                throughSelectionDetails += CLng(block.Model.RowCount) * block.Model.ColumnCount
                If block.Model.TitleRows = 0 OrElse Not Equals(block.Model.Values(0, 0), RegressionSelectionReport.ContinuationTitle) Then Continue For
                If remaining.Value < throughSelectionDetails Then Throw New RegressionSelectionOutputLimitException()
                Exit For
            Next
        End If
        Dim placements As New List(Of OutputBlockPlacement)
        For index = 0 To sheet.Blocks.Count - 1
            Dim block = sheet.Blocks(index)
            requested += CLng(block.Model.RowCount) * block.Model.ColumnCount
            If remaining = 0L Then
                If firstOmission Is Nothing Then firstOmission = $"{sheet.Name}, row {block.StartRow}, column {block.StartColumn}"
                Continue For
            End If
            Dim target As New SpreadsheetOutputTarget With {.WorksheetName = sheet.Name, .StartRow = block.StartRow, .StartColumn = block.StartColumn}
            Dim document As New OutputDocument({New OutputTableArtifact($"report-block-{index + 1}", block.Model)})
            Dim extract = WorksheetOutputPrefix.Create(document, target, remaining)
            If remaining.HasValue Then remaining -= extract.Retained
            retained += extract.Retained
            placements.AddRange(extract.Layout.Placements.Where(Function(item) item.IsPlaced))
            If firstOmission Is Nothing AndAlso extract.FirstOmittedTable IsNot Nothing Then
                firstOmission = $"{sheet.Name}, row {block.StartRow + extract.FirstOmittedRow - 1}, " &
                    $"column {block.StartColumn + extract.FirstOmittedColumn - 1}"
            End If
        Next
        Return placements
    End Function

    Friend Sub Publish(owner As System.Windows.Forms.IWin32Window, source As WindowsImportOperation)
        Publish(owner, AddressOf source.Verify, source.InputWarning, source.VerifyRetainedValues)
    End Sub

    Friend Sub Publish(owner As System.Windows.Forms.IWin32Window, verify As System.Action, warningFromSource As String,
                       Optional verifyRetained As System.Action = Nothing, Optional recording As DeferredRegressionPublication = Nothing)
        If PublicationRefusal IsNot Nothing Then Throw New ArgumentException(PublicationRefusal)
        verify()
        verifyRetained?.Invoke()
        Dim allowance = WindowsWorksheetIo.Publication()
        Dim maximum = allowance.Maximum, remaining = allowance.Remaining
        Dim requested As Long, retained As Long
        Dim firstOmission As String = Nothing
        Dim plans As New List(Of Tuple(Of WorksheetReportSheet, List(Of OutputBlockPlacement), OutputRectangle(), NativeWorksheetDrawing()))
        Dim omittedDrawings As New List(Of String)
        Dim dependentNotice As String = Nothing
        For Each sheet In sheets
            Dim placements = PlanSheetValues(sheet, remaining, requested, retained, firstOmission)
            sheet.Bind(placements)
            Dim missingDependencies = placements.Where(
                Function(item)
                    Dim required As OutputRectangle() = Nothing
                    Return sheet.Formulas.TryGetValue(item.Artifact.Id, required) AndAlso
                        Not required.All(Function(bounds) sheet.Covers(bounds))
                End Function).ToArray()
            For Each dependency In missingDependencies
                retained -= CLng(dependency.Bounds.EndRow - dependency.Bounds.StartRow + 1) *
                    (dependency.Bounds.EndColumn - dependency.Bounds.StartColumn + 1)
                placements.Remove(dependency)
                firstOmission = $"{sheet.Name}, row {dependency.Bounds.StartRow}, column {dependency.Bounds.StartColumn}"
                dependentNotice = "Adjusted survival formulas and the adjusted chart series require complete baseline and coefficient values."
            Next
            Dim areas As New List(Of OutputRectangle)
            Dim ready As New List(Of NativeWorksheetDrawing)
            Dim firstRow = 1
            Dim usedEnd = If(placements.Count = 0, 0, placements.Max(Function(item) item.Bounds.EndColumn))
            For Each drawing In sheet.Drawings
                If drawing.Render Is Nothing OrElse Not String.IsNullOrEmpty(drawing.UnavailableReason) Then
                    omittedDrawings.Add(drawing.Name & " (" & drawing.UnavailableReason & ")")
                    Continue For
                End If
                Dim area As OutputRectangle
                If drawing.FixedPosition.HasValue Then
                    area = WindowsCompetingRiskWorkflow.DrawingRange(Nothing, drawing.FixedPosition.Value)
                Else
                    Dim firstColumn = If(usedEnd = 0, 1, usedEnd + 2)
                    area = New OutputRectangle(firstRow, firstColumn, firstRow + drawing.Rows - 1, firstColumn + drawing.Columns - 1)
                    firstRow = area.EndRow + 2
                End If
                If area.EndRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse area.EndColumn > SpreadsheetRangeAddress.ExcelMaxColumns Then
                    omittedDrawings.Add(drawing.Name & " (outside the worksheet grid)")
                    Continue For
                End If
                ready.Add(drawing)
                areas.Add(area)
            Next
            If placements.Count > 0 OrElse areas.Count > 0 Then plans.Add(Tuple.Create(sheet, placements, areas.ToArray(), ready.ToArray()))
        Next
        If requested = 0 AndAlso plans.Count = 0 AndAlso charts.Count = 0 Then Return
        Dim input = If(warningFromSource, WindowsWorksheetIo.InputDisclosure())
        Dim warning = If(firstOmission Is Nothing, Nothing,
            $"Output truncated. This report contains {retained} of {requested} cells and omits {requested - retained}. " &
            $"The first omission is {firstOmission}. Increase Output in Options to write the full report." &
            If(String.IsNullOrWhiteSpace(TruncatedOutputNotice), Nothing, Environment.NewLine & TruncatedOutputNotice))
        Dim omittedNotice = If(omittedDrawings.Count = 0, Nothing,
            "Drawings will be omitted because their worksheet or safe placement is unavailable: " & String.Join(", ", omittedDrawings) & ".")
        Dim disclosure = String.Join(Environment.NewLine, {input, warning, omittedNotice, dependentNotice}.Where(Function(line) Not String.IsNullOrWhiteSpace(line)))
        Dim needsProjectionConsent = firstOmission IsNot Nothing OrElse omittedDrawings.Count > 0 OrElse dependentNotice IsNot Nothing
        If needsProjectionConsent Then
            Dim approved = If(recording IsNot Nothing, recording.Confirm.Invoke(disclosure),
                System.Windows.Forms.MessageBox.Show(owner, disclosure, "Confirm worksheet output", System.Windows.Forms.MessageBoxButtons.OKCancel,
                    System.Windows.Forms.MessageBoxIcon.Warning) = System.Windows.Forms.DialogResult.OK)
            If Not approved Then Return
        End If
        verify()
        verifyRetained?.Invoke()
        Dim currentMaximum As Long? = If(recording IsNot Nothing, recording.CurrentOutputLimit.Invoke(), AppGlobals.GetCurrentSettings().WorksheetOutputCells)
        If Not Nullable.Equals(maximum, currentMaximum) OrElse
            (allowance.Remaining.HasValue AndAlso retained > allowance.Remaining.Value) Then
            Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
        End If
        If plans.Count = 0 AndAlso charts.Count = 0 Then Return
        If recording IsNot Nothing Then
            For Each plan In plans
                For Each entry In plan.Item2
                    verify()
                    recording.Write.Invoke(plan.Item1.Name, entry)
                Next
                For Each drawing In plan.Item4
                    verify()
                    recording.Draw?.Invoke(plan.Item1.Name, drawing)
                Next
            Next
            Return
        End If
        Dim app = DirectCast(AppGlobals.app, Application)
        Dim workbook = app.Workbooks.Add(XlWBATemplate.xlWBATWorksheet)
        Dim first = True, noteUnavailable = False
        Dim confirmed As Long = 0
        Try
            Dim created As New Dictionary(Of String, Worksheet)(StringComparer.OrdinalIgnoreCase)
            For Each plan In plans
                verify()
                Dim sheet As Worksheet
                Dim before As Worksheet = Nothing
                If first Then
                    sheet = DirectCast(workbook.Worksheets.Item(1), Worksheet)
                ElseIf plan.Item1.BeforeSheet IsNot Nothing AndAlso created.TryGetValue(plan.Item1.BeforeSheet, before) Then
                    sheet = DirectCast(workbook.Worksheets.Add(Before:=before), Worksheet)
                Else
                    sheet = DirectCast(workbook.Worksheets.Add(After:=workbook.Worksheets.Item(workbook.Worksheets.Count)), Worksheet)
                End If
                first = False
                sheet.Name = plan.Item1.Name
                created.Add(sheet.Name, sheet)
                Dim writer As New ExcelDnaResultWriter With {.wb = workbook, .ws = sheet, .WriteLiteralText = maximum.HasValue}
                For Each entry In plan.Item2
                    verify()
                    Dim model = DirectCast(entry.Artifact, OutputTableArtifact).Model
                    Dim bounds = entry.Bounds
                    writer.WriteLiteralText = Not plan.Item1.Formulas.ContainsKey(entry.Artifact.Id)
                    writer.WriteAuthorizedOutputBlock(New ResultTableOutputBlock(bounds.StartRow, bounds.StartColumn, model),
                        Nothing, plan.Item1.HighlightAlpha,
                        plan.Item1.AutoFitRetained OrElse (plan.Item1.AutoFitCompleteReport AndAlso firstOmission Is Nothing), bounds)
                    confirmed += CLng(model.RowCount) * model.ColumnCount
                Next
                plan.Item1.AfterValues?.Invoke(sheet)
                Dim inspected As New List(Of Tuple(Of NativeWorksheetDrawing, OutputRectangle))
                For index = 0 To plan.Item3.Length - 1
                    Dim drawing = plan.Item4(index), area = plan.Item3(index)
                    Try
                        If drawing.FixedPosition.HasValue Then area = WindowsCompetingRiskWorkflow.DrawingRange(sheet, drawing.FixedPosition.Value)
                        graphics.CumulativeIncidencePlotExcel.Inspect(sheet, {area})
                        inspected.Add(Tuple.Create(drawing, area))
                    Catch ex As Exception
                        disclosure &= Environment.NewLine & drawing.Name & " has no safe drawing area."
                    End Try
                Next
                For Each planDrawing In inspected
                    verify()
                    Try
                        planDrawing.Item1.Render(sheet, planDrawing.Item2, disclosure)
                    Catch ex As Exception
                        disclosure &= Environment.NewLine & planDrawing.Item1.Name & " could not be created at its planned location."
                        If ex.Data.Contains("OwnedChartCleanupFailure") OrElse ex.Data.Contains("OwnedChartCleanupFailures") Then disclosure &= " Chart cleanup could not be confirmed."
                    End Try
                Next
                If disclosure.Length > 0 AndAlso plan.Item2.Count > 0 Then
                    Try
                        Dim bounds = plan.Item2(0).Bounds
                        Dim anchor = DirectCast(sheet.Cells(bounds.StartRow, bounds.StartColumn), Range)
                        If anchor.Comment IsNot Nothing OrElse anchor.AddComment(disclosure) Is Nothing Then noteUnavailable = True
                    Catch ex As System.Runtime.InteropServices.COMException
                        noteUnavailable = True
                    End Try
                End If
            Next
            For Each chart In charts
                verify()
                Try
                    chart.Item2.Invoke(workbook)
                Catch ex As Exception
                    disclosure &= Environment.NewLine & chart.Item1 & " could not be created."
                    If ex.Data.Contains("OwnedChartCleanupFailure") Then disclosure &= " Chart cleanup could not be confirmed."
                End Try
            Next
            Dim activate As Worksheet = Nothing
            If ActivateSheetName IsNot Nothing AndAlso created.TryGetValue(ActivateSheetName, activate) Then
                activate.Activate()
            End If
        Catch ex As Exception
            Throw New InvalidOperationException($"Worksheet output stopped after {confirmed} confirmed positions. A partial workbook may remain.", ex)
        End Try
        If disclosure.Length > 0 Then
            If noteUnavailable Then disclosure &= " A worksheet note could not be saved on every result sheet."
            System.Windows.Forms.MessageBox.Show(owner, disclosure, "Worksheet output")
        End If
    End Sub
End Class
