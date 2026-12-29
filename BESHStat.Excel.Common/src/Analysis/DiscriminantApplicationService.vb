Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate

Public NotInheritable Class DiscriminantAnalysisResult
    Friend Sub New(fit As DiscriminantAnalysis, input As DiscriminantInputReview,
                   projection As MultivariateDiscriminantProjection, output As OutputDocument)
        Me.Fit = fit
        Me.Input = input
        Me.Projection = projection
        Me.Output = output
    End Sub

    Public ReadOnly Property Fit As DiscriminantAnalysis
    Public ReadOnly Property Input As DiscriminantInputReview
    Public ReadOnly Property Projection As MultivariateDiscriminantProjection
    Public ReadOnly Property Output As OutputDocument
    Public ReadOnly Property Validation As SpreadsheetValidationReport
        Get
            Return Input.Validation
        End Get
    End Property
End Class

Public NotInheritable Class DiscriminantApplicationService
    Public Const MaximumAdmittedPositions As Integer = 250000
    Public Const MaximumReportPositions As Integer = 450000
    Private Const MaximumWorkingBytes As Long = 64L * 1024 * 1024
    Private Const MaximumWorkUnits As Double = 250000000.0

    Private Sub New()
    End Sub

    Public Shared Function Run(input As SpreadsheetRangeData, options As DiscriminantInputAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As DiscriminantAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        Dim selected = options.Copy()
        If input Is Nothing OrElse input.RowCount <= 0 OrElse input.ColumnCount <= 0 OrElse
            input.Rows Is Nothing OrElse input.Rows.Count <> input.RowCount Then
            Throw Refusal("source", "Capture a complete rectangular worksheet selection.", "range")
        End If
        If CLng(input.RowCount) * input.ColumnCount > MaximumAdmittedPositions Then
            Throw Refusal("capacity-input", "The admitted rectangle exceeds the 250,000-position discriminant fitting capacity.", "range")
        End If
        Dim requestedRows = If(selected.RequestedRows = 0, input.RowCount, selected.RequestedRows)
        Dim requestedColumns = If(selected.RequestedColumns = 0, input.ColumnCount, selected.RequestedColumns)
        If requestedRows < input.RowCount OrElse requestedColumns <> input.ColumnCount Then
            Throw Refusal("source", "The admitted cells must form a complete row prefix of the selected rectangle.", "range")
        End If
        Dim review = DiscriminantInputApplicationService.Prepare(input, selected, cancellation)
        If Not review.Validation.IsValid Then Throw New SpreadsheetInputValidationException(review.Validation)
        Dim firstCell = review.Source.Cell(0, 0)
        If firstCell.WorksheetRow <= 0 OrElse firstCell.WorksheetColumn <= 0 OrElse
            (input.AddressDialect = SpreadsheetAddressDialect.ExcelA1 AndAlso
             CLng(firstCell.WorksheetRow) + requestedRows - 1 > SpreadsheetRangeAddress.ExcelMaxRows) Then
            Throw Refusal("source", "Capture a worksheet rectangle with known physical coordinates and a valid complete row prefix.", "range")
        End If
        CheckFitCapacity(review)

        'The retained cohort governs admissibility and priors. Keep the original
        'admitted ordinals, including interior exclusions, when entering Core.
        Dim matrix = review.Matrix
        Dim reviewedRequest = review.Request
        Dim frame = review.Source
        Dim firstRow = If(reviewedRequest.FirstRowSkipped, 1, 0)
        Dim dataRows = review.SelectedRows.Count
        Dim positions = matrix.Columns.Select(Function(column) column.SelectedColumn - 1).ToArray()
        Dim groupPosition = review.GroupingColumn.SelectedColumn - 1
        Dim labelPosition = If(review.LabelColumn Is Nothing, -1, review.LabelColumn.SelectedColumn - 1)
        Dim sourceData(dataRows - 1, positions.Length) As Object
        Dim predictorData(dataRows - 1, positions.Length - 1) As Double
        Dim groups(dataRows - 1) As Object
        Dim groupKeys(dataRows - 1) As String
        Dim rowLabels = If(labelPosition < 0, Nothing, New String(dataRows - 1) {})
        For ordinal = 0 To dataRows - 1
            cancellation.ThrowIfCancellationRequested()
            Dim groupCell = frame.Cell(ordinal + firstRow, groupPosition)
            groups(ordinal) = DiscriminantInputApplicationService.ScalarClass(groupCell)
            groupKeys(ordinal) = DiscriminantInputApplicationService.CanonicalGroupLabel(groupCell)
            If rowLabels IsNot Nothing Then
                rowLabels(ordinal) = CorrespondenceApplicationService.CellText(frame.Cell(ordinal + firstRow, labelPosition))
            End If
            For j = 0 To positions.Length - 1
                Dim predictor = frame.Cell(ordinal + firstRow, positions(j))
                predictorData(ordinal, j) = If(predictor.Kind = SpreadsheetCellKind.Number, predictor.NumberValue, Double.NaN)
                If predictor.Kind = SpreadsheetCellKind.Number Then sourceData(ordinal, j + 1) = predictor.NumberValue
            Next
        Next
        Dim intent As New MultivariateInputIntent(MultivariateAnalysisKind.Discriminant, dataRows, positions.Length + 1,
            reviewedRequest.Input.VariableNames, review.SelectedRows.ToArray(), rowLabels, groupKeys,
            reviewedRequest.Input.Columns.Select(Function(column) column.SourceKey).ToArray())
        Dim request As New MultivariateDiscriminantRequest(intent, reviewedRequest.Options, reviewedRequest.FirstRowSkipped)
        Dim model As New DiscriminantAnalysis With {.UseClassOrdinalsInDiagnostics = True}
        FitModel(model, request, review.ValidationRequest, review.UserPriors, predictorData, groups, cancellation)
        cancellation.ThrowIfCancellationRequested()
        Dim projection = MultivariateDiscriminantProjectionPolicy.Project(request, review.ValidationRequest, review.UserPriors, model, cancellation)
        Dim report = DiscriminantReport.Create(model, review, projection, sourceData, groups, requestedRows, requestedColumns, cancellation)
        Return New DiscriminantAnalysisResult(model, review, projection, report)
    End Function

    Friend Shared Sub FitModel(model As DiscriminantAnalysis, request As MultivariateDiscriminantRequest,
                               validation As MultivariateDiscriminantValidationRequest, priors As MultivariateUserPriorIntent,
                               predictors(,) As Double, groups() As Object, Optional cancellation As CancellationToken = Nothing)
        model.dataInputs(predictors, groups, request.Input.RowLabels, request.Input.VariableNames.Skip(1).ToArray())
        request.ConfigureModel(model)
        If priors IsNot Nothing Then
            request.ApplyUserPriors(model, priors.Entries.Select(Function(entry) entry.SourceValue).ToArray(),
                                   priors.Entries.Select(Function(entry) entry.Weight).ToArray())
        End If
        validation.Configure(model)
        Try
            model.FitPortable(cancellation)
        Catch ex As DiscriminantTrainingSplitException
            Dim message = String.Format(CultureInfo.InvariantCulture,
                "Validation split {0} leaves fewer than two training observations in class {1}. Change the seed or validation settings, or add observations.",
                ex.SplitOrdinal, ex.ClassOrdinal)
            If ex.EffectiveSeed.HasValue Then
                message &= " Effective seed " & ex.EffectiveSeed.Value.ToString(CultureInfo.InvariantCulture) & "."
            End If
            'The numeric detail follows the fallback text for locale-specific
            'formatting without exposing class keys or worksheet contents.
            Dim detail = String.Format(CultureInfo.InvariantCulture, "{0},{1},{2}", ex.SplitOrdinal, ex.ClassOrdinal, ex.EffectiveSeed)
            Throw Refusal("fit-split", message & vbLf & detail, "options.validation")
        Catch ex As DiscriminantNumericalException
            Throw Refusal("fit", "The model could not resolve a finite covariance fit. Check predictor scales and dependence or adjust regularization.", "options.regularization")
        Catch ex As ArgumentException
            Throw Refusal("fit", "The model could not fit these data and validation settings. Check the scale and the training observations in each class.", "options.validation")
        Catch ex As ArithmeticException
            Throw Refusal("fit", "The model could not be represented at the working numerical scale. Check predictor scales and dependence.", "options.standardization")
        Catch ex As ApplicationException
            Throw Refusal("fit", "The discriminant model could not be resolved for these data and settings.", "options.method")
        End Try
    End Sub

    Private Shared Sub CheckFitCapacity(review As DiscriminantInputReview)
        Dim observations = CDbl(review.RetainedRows.Count)
        Dim admitted = CDbl(review.SelectedRows.Count)
        Dim variables = CDbl(review.Matrix.ColumnCount)
        Dim classes = CDbl(review.Classes.Count)
        Dim model = review.Request.Options
        Dim linear = model.Method = DiscriminantAnalysisMethod.Linear
        Dim roots = If(linear, Math.Min(variables, classes - 1), 0)
        Dim splitFits As Double = 0
        Select Case model.Validation
            Case DiscriminantValidationMode.LeaveOneOut : splitFits = observations
            Case DiscriminantValidationMode.KFold : splitFits = model.Folds
            Case DiscriminantValidationMode.Holdout : splitFits = 1
        End Select
        Dim populations = If(splitFits > 0, 2, 1)
        'Conservative full-size allowance for each split. Report positions include
        'Windows tables, per-class score tables, physical mappings and typed Data.
        Dim report = 256 + admitted * (variables + 8) + (variables + 3) * 8 +
            populations * ((observations + 3) * (3 * classes + 10) + (classes + 4) * (classes + 4)) +
            If(linear, 1, classes) * (variables + 2) * (variables + 1) +
            (roots + 1) * (observations + classes + variables + 14) + (classes + 3) * (3 * variables + 13)
        If report > MaximumReportPositions Then
            Throw Refusal("capacity-report", "The complete discriminant report exceeds the 450,000-position preparation capacity. Reduce the selected data or classes.", "range")
        End If
        'Account for concurrent main/submodel numeric arrays, copies made by
        'covariance preparation, and boxed cells in the report. Work includes
        'prediction quadratics, repeated covariance solves, and group scans.
        Dim bytes = report * 64 + 8 * (admitted * variables * 8 + populations * observations * classes * 4 +
            (classes + 2) * variables * variables * 8)
        Dim work = (1 + splitFits) * (observations * (classes + 1) * (variables * variables + 1) +
            8 * (classes + 1) * variables * variables * variables)
        If bytes > MaximumWorkingBytes OrElse work > MaximumWorkUnits Then
            Throw Refusal("capacity-work", "This model or its validation splits exceed discriminant fitting capacity. Select fewer predictors or observations, or change the validation design.", "options.validation")
        End If
    End Sub

    Private Shared Function Refusal(code As String, message As String, field As String) As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue("discriminant." & code, SpreadsheetValidationSeverity.Error, message, field)}))
    End Function
End Class
