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

    Public Sub New(Optional row As Integer = 1, Optional col As Integer = 1)
        MyBase.New(row, col)
    End Sub

    Protected Overrides Sub WriteOutputBlock(block As ResultTableOutputBlock)
        WriteOutputBlockCore(block, Nothing, PvalueHighlightAlphaOverride, False)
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

        WriteOutputBlockCore(
            block,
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
            WriteOutputBlockCore(block, numberFormat, alpha, autoFit, bounds)
        Finally
            presentations.Remove(block)
        End Try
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

        If WriteLiteralText Then
            Dim literal = DirectCast(block.Model.Values.Clone(), Object(,))
            For row = 0 To literal.GetLength(0) - 1
                For column = 0 To literal.GetLength(1) - 1
                    Dim text = TryCast(literal(row, column), String)
                    If text IsNot Nothing Then literal(row, column) = "'" & text
                Next
            Next
            rng.Value2 = literal
        Else
            rng.Value = block.Model.Values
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
