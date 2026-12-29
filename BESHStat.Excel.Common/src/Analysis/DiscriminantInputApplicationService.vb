Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate

''' <summary>Source roles plus the existing portable Core model options. Column indices are zero-based.</summary>
Public NotInheritable Class DiscriminantInputAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Property Header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required
    Public Property GroupingColumnIndex As Integer = -1
    Public Property PredictorColumnIndices As Integer()
    Public Property LabelColumnIndex As Integer = -1
    Public Property Model As New MultivariateDiscriminantOptions With {.Stratified = False}
    Public Property UserPriors As MultivariateUserPriorIntent
    Public Property ConfiguredSeed As Integer?
    Public Property RequestedRows As Integer
    Public Property RequestedColumns As Integer

    Public Function Copy() As DiscriminantInputAnalysisOptions
        Dim options = DirectCast(MemberwiseClone(), DiscriminantInputAnalysisOptions)
        options.PredictorColumnIndices = If(PredictorColumnIndices Is Nothing, Nothing, DirectCast(PredictorColumnIndices.Clone(), Integer()))
        options.Model = Model?.Copy()
        Return options
    End Function
End Class

Public NotInheritable Class DiscriminantInputClass
    Friend Sub New(label As String, source As SpreadsheetFrameCell, count As Integer, prior As Double)
        Me.Label = label
        Me.Source = source
        Me.Count = count
        Me.Prior = prior
    End Sub
    Public ReadOnly Property Label As String
    Public ReadOnly Property Source As SpreadsheetFrameCell
    Public ReadOnly Property Count As Integer
    Public ReadOnly Property Prior As Double
End Class

''' <summary>Input-only output. Worksheet row lists and immutable cells identify the retained subset.</summary>
Public NotInheritable Class DiscriminantInputReview
    Friend Sub New(validation As SpreadsheetValidationReport, Optional source As SpreadsheetRectangularDataFrameInput = Nothing,
                   Optional selectedRows As IEnumerable(Of Integer) = Nothing, Optional retainedRows As IEnumerable(Of Integer) = Nothing,
                   Optional excludedRows As IEnumerable(Of Integer) = Nothing, Optional grouping As SpreadsheetFrameColumn = Nothing,
                   Optional label As SpreadsheetFrameColumn = Nothing, Optional matrix As SpreadsheetMatrixInput = Nothing,
                   Optional request As MultivariateDiscriminantRequest = Nothing, Optional validationRequest As MultivariateDiscriminantValidationRequest = Nothing,
                   Optional priors As MultivariateUserPriorIntent = Nothing, Optional classes As IEnumerable(Of DiscriminantInputClass) = Nothing)
        Me.Validation = validation
        Me.Source = source
        Me.SelectedRows = Array.AsReadOnly(If(selectedRows, Enumerable.Empty(Of Integer)()).ToArray())
        Me.RetainedRows = Array.AsReadOnly(If(retainedRows, Enumerable.Empty(Of Integer)()).ToArray())
        Me.ExcludedRows = Array.AsReadOnly(If(excludedRows, Enumerable.Empty(Of Integer)()).ToArray())
        GroupingColumn = grouping
        LabelColumn = label
        Me.Matrix = matrix
        Me.Request = request
        Me.ValidationRequest = validationRequest
        UserPriors = priors
        Me.Classes = Array.AsReadOnly(If(classes, Enumerable.Empty(Of DiscriminantInputClass)()).ToArray())
    End Sub

    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property Source As SpreadsheetRectangularDataFrameInput
    Public ReadOnly Property SelectedRows As IReadOnlyList(Of Integer)
    Public ReadOnly Property RetainedRows As IReadOnlyList(Of Integer)
    Public ReadOnly Property ExcludedRows As IReadOnlyList(Of Integer)
    Public ReadOnly Property GroupingColumn As SpreadsheetFrameColumn
    Public ReadOnly Property LabelColumn As SpreadsheetFrameColumn
    Public ReadOnly Property Matrix As SpreadsheetMatrixInput
    Public ReadOnly Property Request As MultivariateDiscriminantRequest
    Public ReadOnly Property ValidationRequest As MultivariateDiscriminantValidationRequest
    Public ReadOnly Property UserPriors As MultivariateUserPriorIntent
    Public ReadOnly Property Classes As IReadOnlyList(Of DiscriminantInputClass)
End Class

Public NotInheritable Class DiscriminantInputApplicationService
    Private Const Prefix As String = "discriminant."
    Private Const MaximumCellIssues As Integer = 32
    Public Const MinimumFolds As Integer = 2
    Public Const MaximumFolds As Integer = 1000
    Public Const MinimumHoldout As Double = 0.01
    Public Const MaximumHoldout As Double = 0.99

    Private Sub New()
    End Sub

    ''' <summary>Check the actual retained rows and build configured requests without fitting or partitioning.</summary>
    Public Shared Function Prepare(input As SpreadsheetRangeData, options As DiscriminantInputAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing) As DiscriminantInputReview
        cancellation.ThrowIfCancellationRequested()
        Dim chosen = If(options, New DiscriminantInputAnalysisOptions()).Copy()
        Dim optionIssues = ValidateOptions(chosen)
        If Not optionIssues.IsValid Then Return New DiscriminantInputReview(optionIssues)
        If input Is Nothing OrElse Not CorrespondenceApplicationService.TryCaptureCoordinates(input) Then
            Return Refuse("source", "The captured cells do not match a worksheet range.", "range")
        End If
        Dim parsed = RectangularCategoricalParsers.ParseDataFrame(input, New SpreadsheetDataFrameParseOptions With {
            .Header = SpreadsheetHeaderMode.None, .RejectDuplicateNames = False}, cancellation)
        If Not parsed.Success Then Return New DiscriminantInputReview(parsed.Validation)
        Return PrepareFrameCore(parsed.Data, chosen, input.DateSerialOrigin, cancellation)
    End Function

    ''' <summary>Review captured typed cells with their original worksheet coordinates. Include the heading row when enabled.</summary>
    Public Shared Function PrepareFrame(frame As SpreadsheetRectangularDataFrameInput, options As DiscriminantInputAnalysisOptions,
                                        Optional cancellation As CancellationToken = Nothing) As DiscriminantInputReview
        cancellation.ThrowIfCancellationRequested()
        Dim chosen = If(options, New DiscriminantInputAnalysisOptions()).Copy()
        Dim optionIssues = ValidateOptions(chosen)
        If Not optionIssues.IsValid Then Return New DiscriminantInputReview(optionIssues)
        If frame Is Nothing OrElse frame.RowCount = 0 Then
            Return Refuse("source", "The captured cells do not match a worksheet selection.", "range")
        End If
        Return PrepareFrameCore(frame, chosen, Nothing, cancellation)
    End Function

    Private Shared Function PrepareFrameCore(frame As SpreadsheetRectangularDataFrameInput, chosen As DiscriminantInputAnalysisOptions,
                                             dateSerialOrigin As DateTime?, cancellation As CancellationToken) As DiscriminantInputReview
        Dim issues As New List(Of SpreadsheetValidationIssue)
        Dim heading = chosen.Header = SpreadsheetHeaderMode.Required
        Dim firstRow = If(heading, 1, 0)
        Dim label = chosen.LabelColumnIndex
        Dim predictors = chosen.PredictorColumnIndices
        If label >= frame.ColumnCount Then Return Refuse("label-column", "Select an observation label column inside the rectangle.", "options.label", frame)
        If predictors IsNot Nothing AndAlso predictors.Any(Function(index) index >= frame.ColumnCount OrElse index = label) Then
            Return Refuse("predictor-columns", "Select distinct predictors inside the rectangle and exclude the label column.", "options.predictors", frame)
        End If
        Dim group = chosen.GroupingColumnIndex
        If group = -1 Then
            Dim candidates = Enumerable.Range(0, frame.ColumnCount).
                Where(Function(index) index <> label AndAlso (predictors Is Nothing OrElse Not predictors.Contains(index)) AndAlso
                    IsTextGroupingCandidate(frame, index, firstRow, cancellation)).Take(2).ToArray()
            If candidates.Length <> 1 Then
                Return Refuse("group-discovery", "Enter a grouping column position when there is no unique text-only candidate.", "options.group", frame)
            End If
            group = candidates(0)
        End If
        If group >= frame.ColumnCount OrElse group = label Then
            Return Refuse("group-column", "Choose a grouping column inside the rectangle, distinct from the label column.", "options.group", frame)
        End If
        predictors = If(predictors, Enumerable.Range(0, frame.ColumnCount).Where(Function(index) index <> group AndAlso index <> label).ToArray())
        If predictors.Length = 0 OrElse predictors.Contains(group) Then
            Return Refuse("predictor-columns", "Choose one or more predictors distinct from the grouping column.", "options.predictors", frame)
        End If

        Dim groupColumn = ReviewColumn(frame, group, heading, issues)
        Dim labelColumn = If(label < 0, Nothing, ReviewColumn(frame, label, heading, issues))
        Dim columns = predictors.Select(Function(index) ReviewColumn(frame, index, heading, issues)).ToArray()
        Dim classes As New List(Of SpreadsheetFrameCell)
        Dim classKeys As New List(Of String)
        Dim counts As New List(Of Integer)
        Dim indexByClass As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
        Dim selectedRows As New List(Of Integer)
        Dim retainedRows As New List(Of Integer)
        Dim excludedRows As New List(Of Integer)
        Dim rows As New List(Of SpreadsheetAdvancedRow)
        Dim rowLabels As New List(Of String)
        Dim groupLabels As New List(Of String)
        For r = firstRow To frame.RowCount - 1
            cancellation.ThrowIfCancellationRequested()
            Dim groupCell = frame.Cell(r, group)
            Dim labelCell = If(label < 0, Nothing, frame.Cell(r, label))
            Dim worksheetRow = If(groupCell.WorksheetRow > 0, groupCell.WorksheetRow, groupCell.SelectedRow)
            selectedRows.Add(worksheetRow)
            If groupCell.Kind = SpreadsheetCellKind.CellError Then
                AddCellIssue(issues, "cell-error", "The grouping cell contains a worksheet error.", "options.group", groupCell)
            End If
            If labelCell?.Kind = SpreadsheetCellKind.CellError Then
                AddCellIssue(issues, "cell-error", "The observation label contains a worksheet error.", "options.label", labelCell)
            End If
            Dim key = CanonicalGroupLabel(groupCell)
            Dim missing = If(key.Length = 0 AndAlso groupCell.Kind <> SpreadsheetCellKind.CellError, groupCell, Nothing)
            Dim invalid = groupCell.Kind = SpreadsheetCellKind.CellError OrElse
                          (labelCell IsNot Nothing AndAlso labelCell.Kind = SpreadsheetCellKind.CellError)
            Dim values As New List(Of SpreadsheetNumericObservation)
            For Each index In predictors
                Dim cell = frame.Cell(r, index)
                Select Case cell.Kind
                    Case SpreadsheetCellKind.Number
                        values.Add(New SpreadsheetNumericObservation(cell.NumberValue, cell.SelectedRow, cell.SelectedColumn, cell.WorksheetRow, cell.WorksheetColumn))
                    Case SpreadsheetCellKind.Blank
                        If missing Is Nothing Then missing = cell
                    Case SpreadsheetCellKind.CellError
                        AddCellIssue(issues, "cell-error", "A predictor contains a worksheet error.", "options.predictors", cell)
                        invalid = True
                    Case Else
                        AddCellIssue(issues, "predictor-value", "Predictors must contain numeric cells.", "options.predictors", cell)
                        invalid = True
                End Select
            Next
            If missing IsNot Nothing Then
                Dim path = If(missing Is groupCell, "options.group", "options.predictors")
                If chosen.Model.Missing = ClusterMissingValuePolicy.ErrorOnMissing Then
                    AddCellIssue(issues, "missing", "Fill the missing class or predictor, or choose listwise deletion.", path, missing)
                Else
                    AddCellIssue(issues, "row-excluded", "This worksheet row is excluded because its class or predictor is missing.",
                                 path, missing, SpreadsheetValidationSeverity.Warning)
                End If
                excludedRows.Add(worksheetRow)
            End If
            If invalid OrElse missing IsNot Nothing Then Continue For

            Dim indexOfClass As Integer
            If indexByClass.TryGetValue(key, indexOfClass) Then
                Dim representative = classes(indexOfClass)
                If Not Object.Equals(ScalarClass(representative), ScalarClass(groupCell)) Then
                    AddCellIssue(issues, "class-collision", DescribeClassCollision(representative, groupCell), "options.group", groupCell)
                End If
            Else
                indexOfClass = classes.Count
                indexByClass.Add(key, indexOfClass)
                classes.Add(groupCell)
                classKeys.Add(key)
                counts.Add(0)
            End If
            counts(indexOfClass) += 1
            retainedRows.Add(worksheetRow)
            rows.Add(New SpreadsheetAdvancedRow(values, labelCell, groupCell, Nothing, Nothing, Nothing, Nothing, Nothing))
            If labelCell IsNot Nothing Then rowLabels.Add(CorrespondenceApplicationService.CellText(labelCell))
            groupLabels.Add(key)
        Next

        Dim retained = retainedRows.ToArray()
        If Not HasError(issues) Then
            CheckSample(chosen.Model, rows, columns, counts, issues, cancellation)
        End If
        Dim effectivePriors As Double() = Nothing
        If Not HasError(issues) Then
            effectivePriors = ReviewPriors(chosen, indexByClass, classKeys, counts, retained.Length, issues)
        End If
        Dim validation As New SpreadsheetValidationReport(issues)
        If Not validation.IsValid Then Return New DiscriminantInputReview(validation, frame, selectedRows, retained, excludedRows, groupColumn, labelColumn)

        Dim allColumns = {groupColumn}.Concat(columns).ToArray()
        Dim intent As New MultivariateInputIntent(MultivariateAnalysisKind.Discriminant, rows.Count, allColumns.Length,
            allColumns.Select(Function(column) column.Name).ToArray(), retained, If(label < 0, Nothing, rowLabels.ToArray()),
            groupLabels.ToArray(), allColumns.Select(Function(column) SourceKey(frame, column)).ToArray())
        Dim modelOptions = NormalizeOptions(chosen.Model)
        Dim request As New MultivariateDiscriminantRequest(intent, modelOptions, heading)
        Dim validationRequest As New MultivariateDiscriminantValidationRequest(modelOptions, chosen.ConfiguredSeed)
        Dim matrix As New SpreadsheetMatrixInput(frame, columns, rows, dateSerialOrigin)
        Dim classSummary = classKeys.Select(Function(key, index) New DiscriminantInputClass(key, classes(index), counts(index), effectivePriors(index)))
        Return New DiscriminantInputReview(validation, frame, selectedRows, retained, excludedRows, groupColumn, labelColumn, matrix,
            request, validationRequest, If(modelOptions.Priors = DiscriminantPriorMode.UserSpecified, chosen.UserPriors, Nothing), classSummary)
    End Function

    ''' <summary>Stable field diagnostics for active selections before workbook acquisition.</summary>
    Public Shared Function ValidateOptions(options As DiscriminantInputAnalysisOptions) As SpreadsheetValidationReport
        Dim issues As New List(Of SpreadsheetValidationIssue)
        Dim model = options?.Model
        If model Is Nothing Then
            issues.Add(Issue("options", "Choose discriminant options.", "options"))
            Return New SpreadsheetValidationReport(issues)
        End If
        If options.Header <> SpreadsheetHeaderMode.Required AndAlso options.Header <> SpreadsheetHeaderMode.None Then
            issues.Add(Issue("header", "Choose whether the selection has headings.", "header"))
        End If
        If options.GroupingColumnIndex < -1 Then issues.Add(Issue("group-column", "Enter a valid grouping column position.", "options.group"))
        If options.LabelColumnIndex < -1 Then issues.Add(Issue("label-column", "Enter a valid observation label column position.", "options.label"))
        Dim predictors = options.PredictorColumnIndices
        If predictors IsNot Nothing AndAlso (predictors.Length = 0 OrElse predictors.Any(Function(index) index < 0) OrElse
            predictors.Distinct().Count() <> predictors.Length) Then
            issues.Add(Issue("predictor-columns", "Enter distinct predictor column positions.", "options.predictors"))
        End If
        If Not [Enum].IsDefined(GetType(DiscriminantAnalysisMethod), model.Method) Then issues.Add(Issue("method", "Choose linear or quadratic discrimination.", "options.method"))
        If Not [Enum].IsDefined(GetType(ClusterStandardizationMode), model.Standardization) Then issues.Add(Issue("standardization", "Choose a supported scaling mode.", "options.standardization"))
        If Not [Enum].IsDefined(GetType(ClusterMissingValuePolicy), model.Missing) Then issues.Add(Issue("missing-policy", "Choose a supported missing-value policy.", "options.missing"))
        If Not [Enum].IsDefined(GetType(DiscriminantPriorMode), model.Priors) Then issues.Add(Issue("prior-mode", "Choose a supported prior mode.", "options.priors"))
        If Not (model.Regularization >= 0 AndAlso Not Double.IsInfinity(model.Regularization)) Then
            issues.Add(Issue("regularization", "Enter a finite nonnegative covariance regularization.", "options.regularization"))
        End If
        If Not [Enum].IsDefined(GetType(DiscriminantValidationMode), model.Validation) Then issues.Add(Issue("validation", "Choose a supported validation mode.", "options.validation"))
        If model.Validation = DiscriminantValidationMode.KFold AndAlso (model.Folds < MinimumFolds OrElse model.Folds > MaximumFolds) Then
            issues.Add(Issue("folds", "Enter a whole number of folds from 2 to 1000.", "options.folds"))
        End If
        If model.Validation = DiscriminantValidationMode.Holdout AndAlso Not (model.HoldoutFraction >= MinimumHoldout AndAlso model.HoldoutFraction <= MaximumHoldout) Then
            issues.Add(Issue("holdout", "Enter a holdout fraction from 0.01 to 0.99.", "options.holdout"))
        End If
        Return New SpreadsheetValidationReport(issues)
    End Function

    Public Shared Function NormalizeOptions(selected As MultivariateDiscriminantOptions) As MultivariateDiscriminantOptions
        If selected Is Nothing Then Throw New ArgumentNullException(NameOf(selected))
        Dim options = selected.Copy()
        If options.Validation <> DiscriminantValidationMode.KFold Then options.Folds = New MultivariateDiscriminantOptions().Folds
        If options.Validation <> DiscriminantValidationMode.Holdout Then options.HoldoutFraction = New MultivariateDiscriminantOptions().HoldoutFraction
        If options.Validation <> DiscriminantValidationMode.KFold AndAlso options.Validation <> DiscriminantValidationMode.Holdout Then
            options.Seed = Integer.MinValue
            options.Stratified = False
        End If
        Return options
    End Function

    Private Shared Sub CheckSample(options As MultivariateDiscriminantOptions, rows As List(Of SpreadsheetAdvancedRow),
                                   columns() As SpreadsheetFrameColumn, counts As List(Of Integer), issues As List(Of SpreadsheetValidationIssue),
                                   cancellation As CancellationToken)
        If counts.Count < 2 OrElse counts.Any(Function(count) count < 2) Then
            issues.Add(Issue("class-count", "Use at least two classes with at least two complete observations in each.", "rows"))
            Return
        End If
        If options.Standardization <> ClusterStandardizationMode.None Then
            For index = 0 To columns.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim position = index
                Dim values = rows.Select(Function(row) row.Values(position).Value).ToArray()
                Dim scale = If(options.Standardization = ClusterStandardizationMode.RangeZeroToOne,
                    values.Max() - values.Min(), Global.BESHStatNG.Core.StatFunc.stDev(values))
                If Not (scale > 0 AndAlso Not Double.IsInfinity(scale)) Then
                    issues.Add(New SpreadsheetValidationIssue(Prefix & "scaling-constant", SpreadsheetValidationSeverity.Error,
                        "The selected scaling requires a nonconstant predictor with a finite scale.", "options.standardization",
                        selectedColumn:=columns(index).SelectedColumn, worksheetColumn:=columns(index).WorksheetColumn))
                End If
            Next
        End If
        Select Case options.Validation
            Case DiscriminantValidationMode.LeaveOneOut
                If counts.Any(Function(count) count < 3) Then issues.Add(Issue("loo-count", "Leave-one-out requires at least three complete observations per class.", "options.validation"))
            Case DiscriminantValidationMode.KFold
                Dim problem = CheckKFoldCounts(options.Folds, rows.Count, counts, options.Stratified)
                If problem IsNot Nothing Then issues.Add(Issue("fold-count", problem, "options.folds"))
            Case DiscriminantValidationMode.Holdout
                Dim testCount = Math.Max(1, CInt(Math.Round(rows.Count * options.HoldoutFraction)))
                If (options.Stratified AndAlso counts.Any(Function(count) count < 3)) OrElse
                    (Not options.Stratified AndAlso rows.Count - testCount < 2 * counts.Count) Then
                    issues.Add(Issue("holdout-count", "Add observations or adjust holdout so validation can keep at least two training rows per class.", "options.holdout"))
                End If
        End Select
    End Sub

    Private Shared Function CheckKFoldCounts(folds As Integer, observations As Integer, counts As List(Of Integer), stratified As Boolean) As String
        ' ValidateOptions checks the active field bounds before sample feasibility is evaluated.
        If folds > observations Then Return "Choose no more folds than retained observations, or add observations."
        If counts.Any(Function(count) count - MinimumLargestFoldSize(count, folds) < 2) Then
            Return "The largest test fold must leave at least two training observations in every class. Try more folds or add observations to the smaller classes."
        End If
        If observations - MinimumLargestFoldSize(observations, folds) < 2L * counts.Count Then
            Return "The largest test fold leaves fewer training observations in total than two per class. Try more folds or add observations."
        End If
        If stratified AndAlso counts.Any(Function(count) count < folds) Then
            Return "For stratification, use no more folds than observations in the smallest class. Use fewer folds, add observations, or turn off stratification."
        End If
        Return Nothing
    End Function

    Private Shared Function MinimumLargestFoldSize(count As Integer, folds As Integer) As Integer
        Return count \ folds + If(count Mod folds = 0, 0, 1)
    End Function

    Private Shared Function ReviewPriors(chosen As DiscriminantInputAnalysisOptions, byClass As Dictionary(Of String, Integer),
                                         labels As List(Of String), counts As List(Of Integer), retainedCount As Integer,
                                         issues As List(Of SpreadsheetValidationIssue)) As Double()
        Select Case chosen.Model.Priors
            Case DiscriminantPriorMode.Equal
                Return Enumerable.Repeat(1.0 / labels.Count, labels.Count).ToArray()
            Case DiscriminantPriorMode.ProportionalToGroupSizes
                Return counts.Select(Function(count) count / CDbl(retainedCount)).ToArray()
        End Select
        Dim weights(labels.Count - 1) As Double
        Dim assigned As New HashSet(Of Integer)
        If chosen.UserPriors IsNot Nothing Then
            For Each entry In chosen.UserPriors.Entries
                Dim identity = DiscriminantAnalysis.NormalizeGroupLabel(entry.SourceValue)
                Dim index As Integer
                If identity.Length = 0 Then
                    issues.Add(Issue("prior-label", "Enter a retained class label for the prior.", "options.priors"))
                ElseIf Not byClass.TryGetValue(identity, index) Then
                    issues.Add(Issue("prior-unknown", "A prior label does not match any retained class.", "options.priors"))
                ElseIf Not assigned.Add(index) Then
                    issues.Add(Issue("prior-duplicate", "Enter only one prior weight per retained class.", "options.priors"))
                ElseIf Not (entry.Weight > 0 AndAlso Not Double.IsInfinity(entry.Weight)) Then
                    issues.Add(Issue("prior-weight", "Each prior weight must be finite and positive.", "options.priors"))
                Else
                    weights(index) = entry.Weight
                End If
            Next
        End If
        If assigned.Count < labels.Count Then issues.Add(Issue("prior-missing", "Enter a prior weight for every retained class.", "options.priors"))
        If HasError(issues) Then Return Nothing
        Try
            Return DiscriminantAnalysis.NormalizeUserPriorWeights(weights)
        Catch ex As ArgumentException
            issues.Add(Issue("prior-sum", ex.Message, "options.priors"))
            Return Nothing
        End Try
    End Function

    Private Shared Function IsTextGroupingCandidate(frame As SpreadsheetRectangularDataFrameInput, index As Integer, firstRow As Integer,
                                                    cancellation As CancellationToken) As Boolean
        Dim hasText = False
        For r = firstRow To frame.RowCount - 1
            cancellation.ThrowIfCancellationRequested()
            Dim cell = frame.Cell(r, index)
            If cell.Kind = SpreadsheetCellKind.Number OrElse cell.Kind = SpreadsheetCellKind.Bool Then Return False
            If cell.Kind = SpreadsheetCellKind.Text AndAlso Not String.IsNullOrWhiteSpace(cell.TextValue) Then hasText = True
        Next
        Return hasText
    End Function

    Private Shared Function ReviewColumn(frame As SpreadsheetRectangularDataFrameInput, index As Integer, heading As Boolean,
                                         issues As List(Of SpreadsheetValidationIssue)) As SpreadsheetFrameColumn
        Dim column = frame.Columns(index)
        If Not heading Then Return column
        Dim header = frame.Cell(0, index)
        If header.Kind = SpreadsheetCellKind.CellError Then AddCellIssue(issues, "cell-error", "A selected heading contains a worksheet error.", "header", header)
        Dim name = CorrespondenceApplicationService.CellText(header)
        Return New SpreadsheetFrameColumn(If(String.IsNullOrWhiteSpace(name), column.Name, name), column.SelectedColumn, column.WorksheetColumn)
    End Function

    ''' <summary>The class key used by both GUI review and the Core model.</summary>
    Public Shared Function CanonicalGroupLabel(cell As SpreadsheetFrameCell) As String
        Return DiscriminantAnalysis.NormalizeGroupLabel(ScalarClass(cell))
    End Function

    Friend Shared Function ScalarClass(cell As SpreadsheetFrameCell) As Object
        If cell Is Nothing Then Return Nothing
        Select Case cell.Kind
            Case SpreadsheetCellKind.Number : Return cell.NumberValue
            Case SpreadsheetCellKind.Text : Return cell.TextValue
            Case SpreadsheetCellKind.Bool : Return cell.BooleanValue
            Case Else : Return Nothing
        End Select
    End Function

    Private Shared Function DescribeClassCollision(first As SpreadsheetFrameCell, other As SpreadsheetFrameCell) As String
        Const message As String = "Distinct grouping cells would produce the same model label. Make their types or spelling consistent, or assign different labels."
        Dim locations = {first, other}.Where(Function(cell) cell.WorksheetRow > 0).Select(
            Function(cell)
                Dim row = cell.WorksheetRow.ToString(CultureInfo.InvariantCulture)
                Return If(cell.WorksheetColumn > 0 AndAlso cell.WorksheetColumn <= SpreadsheetRangeAddress.ExcelMaxColumns,
                          SpreadsheetRangeAddress.ColumnLetters(cell.WorksheetColumn) & row, row)
            End Function).ToArray()
        Return If(locations.Length = 0, message, message & Convert.ToChar(10) & String.Join(", ", locations))
    End Function

    Private Shared Function SourceKey(frame As SpreadsheetRectangularDataFrameInput, column As SpreadsheetFrameColumn) As String
        Dim workbook = If(frame.WorkbookId, String.Empty)
        Dim sheet = If(String.IsNullOrEmpty(frame.WorksheetId), frame.WorksheetName, frame.WorksheetId)
        If column.WorksheetColumn > 0 Then
            Return String.Format(CultureInfo.InvariantCulture, "{0}:{1}/{2}:{3}/physical:{4}", workbook.Length, workbook,
                                 sheet.Length, sheet, column.WorksheetColumn)
        End If
        Dim address = If(frame.SourceAddress, String.Empty)
        Return String.Format(CultureInfo.InvariantCulture, "{0}:{1}/{2}:{3}/{4}:{5}/selected:{6}", workbook.Length, workbook,
                             sheet.Length, sheet, address.Length, address, column.SelectedColumn)
    End Function

    Private Shared Function HasError(issues As List(Of SpreadsheetValidationIssue)) As Boolean
        Return issues.Any(Function(item) item.Severity = SpreadsheetValidationSeverity.Error)
    End Function

    Private Shared Function Refuse(code As String, message As String, path As String,
                                   Optional frame As SpreadsheetRectangularDataFrameInput = Nothing) As DiscriminantInputReview
        Return New DiscriminantInputReview(New SpreadsheetValidationReport({Issue(code, message, path)}), frame)
    End Function

    Private Shared Function Issue(code As String, message As String, path As String) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(Prefix & code, SpreadsheetValidationSeverity.Error, message, path)
    End Function

    Private Shared Sub AddCellIssue(issues As List(Of SpreadsheetValidationIssue), code As String, message As String,
                                    path As String, cell As SpreadsheetFrameCell,
                                    Optional severity As SpreadsheetValidationSeverity = SpreadsheetValidationSeverity.Error)
        If Enumerable.Count(issues, Function(item) item.Severity = severity) >= MaximumCellIssues Then Return
        If cell.Kind = SpreadsheetCellKind.CellError AndAlso cell.NativeErrorCode.Length > 0 Then message &= " (" & cell.NativeErrorCode & ")"
        issues.Add(New SpreadsheetValidationIssue(Prefix & code, severity, message, path,
                   cell.SelectedRow, cell.SelectedColumn, cell.WorksheetRow, cell.WorksheetColumn))
    End Sub
End Class
