Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common

''' <summary>The Windows form's typed input, fit and publication boundary.</summary>
Friend NotInheritable Class WindowsDiscriminantWorkflowAdapter
    Private Sub New()
    End Sub

    Friend Shared Function ActiveFoldCount(value As Decimal) As Integer
        If value <> Decimal.Truncate(value) OrElse value < DiscriminantInputApplicationService.MinimumFolds OrElse
           value > DiscriminantInputApplicationService.MaximumFolds Then
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
                New SpreadsheetValidationIssue("discriminant.folds", SpreadsheetValidationSeverity.Error,
                    "Enter a whole number of folds from 2 to 1000.", "options.folds")}))
        End If
        Return CInt(value)
    End Function

    Friend Shared Sub Run(acquisition As WindowsImportOperation, options As DiscriminantInputAnalysisOptions,
                          priorText As String, bookName As String, bookId As String, sheetId As String,
                          readLabels As Func(Of Integer(), String()),
                          complete As Action(Of DiscriminantAnalysis, MultivariateDiscriminantProjection, Object(,), Object()),
                          Optional confirmInput As Action = Nothing)
        Dim selected = options.Copy()
        EnsureValid(DiscriminantInputApplicationService.ValidateOptions(selected))
        selected.UserPriors = Nothing
        If selected.Model.Priors = DiscriminantPriorMode.UserSpecified Then
            Dim labels() As Object = Nothing, weights() As Double = Nothing
            If Not String.IsNullOrWhiteSpace(priorText) Then
                Try
                    MultivariateLegacyChoices.ParsePriors(priorText, labels, weights)
                Catch ex As ArgumentException
                    'Prior text can contain workbook labels or values. Do not copy it into diagnostic messages.
                    Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
                        New SpreadsheetValidationIssue("discriminant.prior-format", SpreadsheetValidationSeverity.Error,
                            "Enter each class prior as label=weight or label:weight. Separate entries with semicolons or new lines.", "options.priors")}))
                End Try
                selected.UserPriors = MultivariateUserPriorIntent.FromEntries(labels, weights)
            End If
        End If

        Dim captured = acquisition.Acquire(0)
        If confirmInput Is Nothing Then confirmInput = AddressOf acquisition.ConfirmInput
        confirmInput()
        acquisition.Verify()
        Dim hasHeader = selected.Header = SpreadsheetHeaderMode.Required
        Dim frame = CaptureFrame(captured, acquisition.PlannedSelection(0), bookName, bookId, sheetId, hasHeader)
        Dim review = DiscriminantInputApplicationService.PrepareFrame(frame, selected)
        EnsureValid(review.Validation)

        'Use the shared validated class keys for the fit. Keep the form's original
        'cohort and missing markers so existing data rows and casewise ordinals remain meaningful.
        Dim firstRow = If(hasHeader, 1, 0)
        Dim fitRows = Enumerable.Range(firstRow, captured.RowCount - firstRow).
            Where(Function(r) DiscriminantInputApplicationService.CanonicalGroupLabel(frame.Cell(r, 0)).Length > 0 OrElse
                frame.Rows(r).Skip(1).Any(Function(cell) cell.Kind <> SpreadsheetCellKind.Blank)).ToArray()
        Dim sourceRows = fitRows.Select(Function(r) frame.Cell(r, 0).WorksheetRow).ToArray()
        Dim observationLabels = readLabels?.Invoke(sourceRows)
        Dim predictorData(fitRows.Length - 1, captured.ColumnCount - 2) As Double
        Dim reportData(fitRows.Length - 1, captured.ColumnCount - 1) As Object
        Dim groupLabels(fitRows.Length - 1) As Object
        Dim textPredictors(captured.ColumnCount - 1) As Boolean
        For j = 1 To captured.ColumnCount - 1
            Dim column = j
            textPredictors(j) = fitRows.Any(Function(r) TypeOf captured.ObjectMatrix(r, column) Is String AndAlso
                frame.Cell(r, column).Kind = SpreadsheetCellKind.Number)
        Next
        For i = 0 To fitRows.Length - 1
            Dim row = fitRows(i)
            Dim key = DiscriminantInputApplicationService.CanonicalGroupLabel(frame.Cell(row, 0))
            groupLabels(i) = If(key.Length = 0, Nothing, key)
            reportData(i, 0) = groupLabels(i)
            For j = 1 To captured.ColumnCount - 1
                Dim predictor = frame.Cell(row, j)
                If predictor.Kind = SpreadsheetCellKind.Blank Then
                    predictorData(i, j - 1) = Double.NaN
                Else
                    predictorData(i, j - 1) = predictor.NumberValue
                    Dim raw = captured.ObjectMatrix(row, j)
                    'DataObj historically presents numeric-text columns as text on the Data worksheet.
                    reportData(i, j) = If(textPredictors(j), Convert.ToString(raw, CultureInfo.CurrentCulture), raw)
                End If
            Next
        Next

        Dim modelOptions = review.Request.Options
        Dim intent As New MultivariateInputIntent(MultivariateAnalysisKind.Discriminant, fitRows.Length, captured.ColumnCount,
            captured.ColumnNames, sourceRows, observationLabels, groupLabels.Select(Function(value) TryCast(value, String)).ToArray(),
            review.Request.Input.Columns.Select(Function(column) column.SourceKey).ToArray())
        Dim request As New MultivariateDiscriminantRequest(intent, modelOptions, hasHeader)
        Dim model As New DiscriminantAnalysis With {.UseClassOrdinalsInDiagnostics = True}
        model.dataInputs(predictorData, groupLabels, observationLabels, captured.ColumnNames.Skip(1).ToArray())
        request.ConfigureModel(model)
        Dim priors = review.UserPriors
        If priors IsNot Nothing Then
            request.ApplyUserPriors(model, priors.Entries.Select(Function(entry) entry.SourceValue).ToArray(),
                                   priors.Entries.Select(Function(entry) entry.Weight).ToArray())
        End If
        review.ValidationRequest.Configure(model)
        acquisition.Verify()
        model.Fit()
        acquisition.Verify()
        Dim projection = MultivariateDiscriminantProjectionPolicy.Project(request, review.ValidationRequest, priors, model)
        complete(model, projection, reportData, groupLabels)
    End Sub

    Friend Shared Function CaptureFrame(table As CoreDataTable, columnAddresses As String(),
                                          bookName As String, bookId As String, sheetId As String,
                                          hasHeader As Boolean) As SpreadsheetRectangularDataFrameInput
        Dim source = table.SourceInfo
        Dim areas = columnAddresses.Select(Function(address) WindowsInputRanges.Areas(address, source.SheetName).Single()).ToArray()
        If areas.Length <> table.ColumnCount OrElse areas.Any(Function(area) area.ColumnCount <> 1) Then
            Throw New ArgumentException("The selected discriminant-analysis columns no longer match their acquired values.")
        End If
        Dim columns = areas.Select(Function(area, index)
                                       Dim name = table.ColumnNames(index)
                                       If String.IsNullOrWhiteSpace(name) Then name = "Var" & SpreadsheetRangeAddress.ColumnLetters(area.StartColumn)
                                       Return New SpreadsheetFrameColumn(name, index + 1, area.StartColumn)
                                   End Function).ToArray()
        Dim cells As New List(Of IReadOnlyList(Of SpreadsheetFrameCell))(table.RowCount)
        For r = 0 To table.RowCount - 1
            Dim row(columns.Length - 1) As SpreadsheetFrameCell
            Dim offset = table.RowIds(r) - areas(0).StartRow
            For c = 0 To columns.Length - 1
                Dim raw = table.ObjectMatrix(r, c)
                Dim value = ExcelDnaSharedApplicationAdapter.ToSnapshotCell(raw, Nothing, r, c)
                'Keep the Windows form's existing numeric text interpretation in the
                'predictor role. The grouping role keeps the original worksheet kind and spelling.
                If c > 0 AndAlso (r > 0 OrElse Not hasHeader) AndAlso value.Kind = SpreadsheetCellKind.Text Then
                    Dim number As Double
                    If String.IsNullOrWhiteSpace(value.TextValue) Then
                        value = SpreadsheetCellValue.BlankCell()
                    ElseIf CoreDataTable.TryConvertToDouble(raw, number) AndAlso
                        Not (Double.IsNaN(number) OrElse Double.IsInfinity(number)) Then
                        value = SpreadsheetCellValue.NumberCell(number)
                    End If
                End If
                row(c) = New SpreadsheetFrameCell(value, r + 1, c + 1, areas(c).StartRow + offset, areas(c).StartColumn)
            Next
            cells.Add(row)
        Next
        Return New SpreadsheetRectangularDataFrameInput(columns, cells, bookName, source.SheetName, sheetId, bookId, source.Address)
    End Function

    Friend Shared Function DescribeIssue(issue As SpreadsheetValidationIssue) As String
        If issue.WorksheetRow <= 0 OrElse issue.WorksheetColumn <= 0 OrElse issue.Code = "discriminant.class-collision" Then Return issue.Message
        Return issue.Message & " Worksheet cell: " & SpreadsheetRangeAddress.ColumnLetters(issue.WorksheetColumn) &
            issue.WorksheetRow.ToString(CultureInfo.InvariantCulture) & "."
    End Function

    Friend Shared Sub ValidateObservationLabel(value As Object, row As Integer, column As Integer)
        'The optional-label reader keeps its historic display interpretation. Inspect
        'Excel error tokens separately before that conversion can hide them.
        If value Is Nothing OrElse TypeOf value Is DateTime Then Return
        Dim label = ExcelDnaSharedApplicationAdapter.ToSnapshotCell(value, Nothing, row, column)
        If label.Kind <> SpreadsheetCellKind.CellError Then Return
        Dim message = "The observation label contains a worksheet error."
        If Not String.IsNullOrEmpty(label.NativeErrorCode) Then message &= " (" & label.NativeErrorCode & ")"
        Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue("discriminant.cell-error", SpreadsheetValidationSeverity.Error, message, "options.label",
                                           worksheetRow:=row, worksheetColumn:=column)}))
    End Sub

    Private Shared Sub EnsureValid(validation As SpreadsheetValidationReport)
        If Not validation.IsValid Then
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport(
                validation.Issues.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Error)))
        End If
    End Sub
End Class
