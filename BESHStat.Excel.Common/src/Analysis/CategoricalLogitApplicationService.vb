Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public Enum CategoricalLogitKind
    Multinomial
    Ordinal
End Enum

Public MustInherit Class CategoricalLogitOptions
    Inherits RegressionSpreadsheetAnalysisOptions

    Friend Sub New(kind As CategoricalLogitKind, includeIntercept As Boolean, alpha As Double,
                   maximumIterations As Integer, epsilon As Double, covariance As Boolean,
                   residuals As Boolean, iterationDetails As Boolean, initialValues As IEnumerable(Of Double),
                   weightColumn As Integer, offsetColumn As Integer)
        Me.Kind = kind
        Me.IncludeIntercept = includeIntercept
        Me.Alpha = alpha
        Me.MaximumIterations = maximumIterations
        Me.Epsilon = epsilon
        Me.Covariance = covariance
        Me.Residuals = residuals
        Me.IterationDetails = iterationDetails
        Me.InitialValues = If(initialValues Is Nothing, Nothing, Array.AsReadOnly(initialValues.Take(129).ToArray()))
        Me.WeightColumn = weightColumn
        Me.OffsetColumn = offsetColumn
    End Sub

    Public ReadOnly Property Kind As CategoricalLogitKind
    Public ReadOnly Property IncludeIntercept As Boolean
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property MaximumIterations As Integer
    Public ReadOnly Property Epsilon As Double
    Public ReadOnly Property Covariance As Boolean
    Public ReadOnly Property Residuals As Boolean
    Public ReadOnly Property IterationDetails As Boolean
    Public ReadOnly Property InitialValues As IReadOnlyList(Of Double)
    Public ReadOnly Property WeightColumn As Integer
    Public ReadOnly Property OffsetColumn As Integer

    Friend Function Matches(other As CategoricalLogitOptions) As Boolean
        If other Is Nothing OrElse Kind <> other.Kind OrElse IncludeIntercept <> other.IncludeIntercept OrElse Alpha <> other.Alpha OrElse
            MaximumIterations <> other.MaximumIterations OrElse Epsilon <> other.Epsilon OrElse Covariance <> other.Covariance OrElse
            Residuals <> other.Residuals OrElse IterationDetails <> other.IterationDetails OrElse WeightColumn <> other.WeightColumn OrElse
            OffsetColumn <> other.OffsetColumn OrElse Not Diagnostics.Matches(other.Diagnostics) OrElse Not SequenceMatches(InitialValues, other.InitialValues) Then Return False
        Dim nominal = TryCast(Me, MultinomialLogitOptions)
        If nominal IsNot Nothing Then
            Dim candidate = DirectCast(other, MultinomialLogitOptions)
            Return nominal.Reference = candidate.Reference AndAlso String.Equals(nominal.BaselineKey, candidate.BaselineKey, StringComparison.Ordinal)
        End If
        Dim ordinal = DirectCast(Me, OrdinalLogitOptions), alternate = DirectCast(other, OrdinalLogitOptions)
        Return ordinal.ReverseOrder = alternate.ReverseOrder AndAlso SequenceMatches(ordinal.LevelOrder, alternate.LevelOrder)
    End Function

    Private Shared Function SequenceMatches(Of T)(left As IReadOnlyList(Of T), right As IReadOnlyList(Of T)) As Boolean
        Return If(left Is Nothing, right Is Nothing, right IsNot Nothing AndAlso left.SequenceEqual(right))
    End Function
End Class

Public NotInheritable Class MultinomialLogitOptions
    Inherits CategoricalLogitOptions

    Public Sub New(Optional reference As ReferenceCategory = ReferenceCategory.Last, Optional baselineKey As String = Nothing,
                   Optional includeIntercept As Boolean = True, Optional alpha As Double = 0.05R,
                   Optional maximumIterations As Integer = 50, Optional epsilon As Double = 0.000001R,
                   Optional covariance As Boolean = False, Optional residuals As Boolean = False,
                   Optional iterationDetails As Boolean = False, Optional initialValues As IEnumerable(Of Double) = Nothing,
                   Optional weightColumn As Integer = -1, Optional offsetColumn As Integer = -1)
        MyBase.New(CategoricalLogitKind.Multinomial, includeIntercept, alpha, maximumIterations, epsilon, covariance,
                   residuals, iterationDetails, initialValues, weightColumn, offsetColumn)
        Me.Reference = reference
        Me.BaselineKey = baselineKey
    End Sub

    Public ReadOnly Property Reference As ReferenceCategory
    Public ReadOnly Property BaselineKey As String
End Class

Public NotInheritable Class OrdinalLogitOptions
    Inherits CategoricalLogitOptions

    Public Sub New(Optional levelOrder As IEnumerable(Of String) = Nothing, Optional reverseOrder As Boolean = False,
                   Optional alpha As Double = 0.05R, Optional maximumIterations As Integer = 50,
                   Optional epsilon As Double = 0.000001R, Optional covariance As Boolean = False,
                   Optional residuals As Boolean = False, Optional iterationDetails As Boolean = False,
                   Optional initialValues As IEnumerable(Of Double) = Nothing, Optional weightColumn As Integer = -1,
                   Optional offsetColumn As Integer = -1)
        MyBase.New(CategoricalLogitKind.Ordinal, False, alpha, maximumIterations, epsilon, covariance,
                   residuals, iterationDetails, initialValues, weightColumn, offsetColumn)
        Me.LevelOrder = If(levelOrder Is Nothing, Nothing, Array.AsReadOnly(levelOrder.Take(33).ToArray()))
        Me.ReverseOrder = reverseOrder
    End Sub

    Public ReadOnly Property LevelOrder As IReadOnlyList(Of String)
    Public ReadOnly Property ReverseOrder As Boolean
End Class

Friend NotInheritable Class CategoricalLogitDesign
    Public Sub New(response As IEnumerable(Of SpreadsheetCategoryValue), effects As RegressionEffectModel,
                   offset As RegressionVector, weights As RegressionVector, omissions As IEnumerable(Of LinearModelOmission))
        Me.Response = Array.AsReadOnly(response.ToArray())
        Me.Effects = effects
        Me.Offset = offset
        Me.Weights = weights
        Me.Omissions = Array.AsReadOnly(omissions.ToArray())
    End Sub
    Public ReadOnly Property Response As IReadOnlyList(Of SpreadsheetCategoryValue)
    Public ReadOnly Property Effects As RegressionEffectModel
    Public ReadOnly Property Offset As RegressionVector
    Public ReadOnly Property Weights As RegressionVector
    Public ReadOnly Property Omissions As IReadOnlyList(Of LinearModelOmission)
End Class

Public NotInheritable Class CategoricalLogitLevel
    Friend Sub New(value As SpreadsheetCategoryValue, code As Integer, count As Integer)
        Me.Value = value
        Me.Code = code
        Me.Count = count
    End Sub
    Public ReadOnly Property Value As SpreadsheetCategoryValue
    Public ReadOnly Property Code As Integer
    Public ReadOnly Property Count As Integer
    Public ReadOnly Property Label As String
        Get
            Select Case Value.Kind
                Case SpreadsheetCellKind.Text : Return "Text: " & Value.DisplayText
                Case SpreadsheetCellKind.Bool : Return "Boolean: " & Value.DisplayText
                Case Else : Return "Number: " & Value.DisplayText
            End Select
        End Get
    End Property
End Class

Public NotInheritable Class PreparedCategoricalLogitInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput, options As CategoricalLogitOptions, levels As IEnumerable(Of CategoricalLogitLevel),
                   intent As ExtendedRegressionIntent, baseline As CategoricalLogitLevel)
        Me.Model = model
        Me.Options = options
        Me.Levels = Array.AsReadOnly(levels.ToArray())
        Me.Intent = intent
        Me.Baseline = baseline
    End Sub
    Public ReadOnly Property Model As SpreadsheetModelInput
    Public ReadOnly Property Options As CategoricalLogitOptions
    Public ReadOnly Property Levels As IReadOnlyList(Of CategoricalLogitLevel)
    Public ReadOnly Property Intent As ExtendedRegressionIntent
    Public ReadOnly Property Baseline As CategoricalLogitLevel
    Public Function FactorReferenceCode(column As SpreadsheetModelCategoricalColumn) As Double?
        If column Is Nothing OrElse Not Model.CategoricalColumns.Contains(column) OrElse
            (Options.Kind = CategoricalLogitKind.Multinomial AndAlso Not Model.IncludesIntercept) Then Return Nothing
        Dim term As TermSpec = Nothing
        Dim key = "V" & column.SelectedColumn.ToString(CultureInfo.InvariantCulture)
        Intent.Primary.Effects.ToTermSpecs().TryGetValue(RegressionDesignCore.MakeCategoricalEffectKey(key), term)
        Return If(term?.ReferenceValue, column.Levels.Min(Function(level) level.Code))
    End Function
    Public ReadOnly Property Omissions As IReadOnlyList(Of LinearModelOmission)
        Get
            Return Model.CategoricalLogitDesign.Omissions
        End Get
    End Property
End Class

Public NotInheritable Class CategoricalLogitApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, model As SpreadsheetModelParseOptions, options As CategoricalLogitOptions,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedCategoricalLogitInput)
        cancellation.ThrowIfCancellationRequested()
        Dim optionsIssue = CheckOptions(options)
        If optionsIssue IsNot Nothing Then Return Invalid(optionsIssue)
        If input Is Nothing OrElse model Is Nothing Then Return Invalid(Issue("categorical-logit.input-required", "input", "Select a data range and its model roles."))
        If model.IncludeIntercept <> options.IncludeIntercept Then Return Invalid(Issue("categorical-logit.intercept", "options.intercept", "Use the intercept setting for the selected model. Ordinal models have cutpoints instead."))
        If Not InputSizeLimits.FitsOfficeSnapshot(input, cancellation) Then
            Return Invalid(Issue("categorical-logit.input-budget", "input", "The categorical regression input is not rectangular or exceeds the supported worksheet snapshot size."))
        End If
        If model.FormulaText IsNot Nothing AndAlso model.FormulaText.Length > 2048 Then
            Return Invalid(Issue("categorical-logit.formula-budget", "options.formula", "Use at most 2,048 characters in the model formula."))
        End If
        Dim predictors = If(model.PredictorColumnIndices, Enumerable.Range(0, Math.Max(0, input.ColumnCount)).
            Where(Function(i) i <> model.ResponseColumnIndex AndAlso i <> options.WeightColumn AndAlso i <> options.OffsetColumn).ToArray())
        Dim config As New SpreadsheetModelParseOptions With {
            .Header = model.Header, .ResponseColumnIndex = model.ResponseColumnIndex, .PredictorColumnIndices = predictors,
            .CategoricalColumnIndices = model.CategoricalColumnIndices, .FormulaText = model.FormulaText, .IncludeIntercept = model.IncludeIntercept,
            .Missing = model.Missing, .IgnoreCategoryCase = model.IgnoreCategoryCase, .AllowRelativeColumnLetters = model.AllowRelativeColumnLetters,
            .AllowAbsoluteColumnLetters = model.AllowAbsoluteColumnLetters, .AllowQuotedVariableNames = model.AllowQuotedVariableNames,
            .MaximumExpandedColumns = Math.Min(128, model.MaximumExpandedColumns), .MinimumCompleteRows = Math.Max(2, model.MinimumCompleteRows),
            .RejectRankDeficiency = True, .WeightColumnIndex = options.WeightColumn, .OffsetColumnIndex = options.OffsetColumn,
            .CategoricalLogit = options.Kind, .Cancellation = cancellation,
            .CellPolicy = New SpreadsheetCellPolicyOptions With {.MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText,
                                                                 .NumericText = SpreadsheetNumericTextPolicy.Invariant}}
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        If Not parsed.Success Then Return New SpreadsheetTypedParseResult(Of PreparedCategoricalLogitInput)(Nothing, parsed.Validation)
        Dim data = parsed.Data, design = data.CategoricalLogitDesign
        Dim observed = design.Response.GroupBy(Function(v) v.Key, StringComparer.Ordinal).ToArray()
        If observed.Length < 2 OrElse observed.Length > 32 Then Return Invalid(Issue("categorical-logit.level-count", "response", "The effective response must contain 2 to 32 categories."))
        Dim ordered = observed.Select(Function(g) g.First()).ToArray()
        If ordered.All(Function(v) v.Kind = SpreadsheetCellKind.Number) Then
            ordered = ordered.OrderBy(Function(v) v.NumberValue).ThenBy(Function(v) v.Key, StringComparer.Ordinal).ToArray()
        ElseIf ordered.All(Function(v) v.Kind = SpreadsheetCellKind.Bool) Then
            ordered = ordered.OrderBy(Function(v) v.BooleanValue).ToArray()
        End If
        Dim counts = observed.ToDictionary(Function(group) group.Key, Function(group) group.Count(), StringComparer.Ordinal)
        Dim nativeReference = ReferenceCategory.Last, baselineKey As String = Nothing
        If options.Kind = CategoricalLogitKind.Ordinal Then
            Dim ordinal = DirectCast(options, OrdinalLogitOptions)
            If ordinal.LevelOrder IsNot Nothing Then
                If ordinal.LevelOrder.Count <> ordered.Length OrElse ordinal.LevelOrder.Any(Function(key) String.IsNullOrEmpty(key) OrElse Not counts.ContainsKey(key)) Then
                    Return Invalid(Issue("categorical-logit.order-stale", "options.order", "Set the order again to include every retained response level once."))
                End If
                Dim byKey = ordered.ToDictionary(Function(v) v.Key, StringComparer.Ordinal)
                ordered = ordinal.LevelOrder.Select(Function(key) byKey(key)).ToArray()
            End If
            If ordinal.ReverseOrder Then nativeReference = ReferenceCategory.First
        Else
            Dim nominal = DirectCast(options, MultinomialLogitOptions)
            nativeReference = nominal.Reference
            If nominal.BaselineKey IsNot Nothing Then
                Dim chosen = ordered.SingleOrDefault(Function(v) v.Key = nominal.BaselineKey)
                If chosen Is Nothing Then Return Invalid(Issue("categorical-logit.baseline-stale", "options.baseline", "The selected baseline has no retained observations. Select a retained level."))
                ordered = ordered.Where(Function(v) v.Key <> chosen.Key).Concat({chosen}).ToArray()
            End If
            baselineKey = If(nativeReference = ReferenceCategory.First, ordered(0).Key, ordered(ordered.Length - 1).Key)
        End If
        Dim levels = ordered.Select(Function(v, index) New CategoricalLogitLevel(v, index + 1, counts(v.Key))).ToArray()
        Dim map = levels.ToDictionary(Function(v) v.Value.Key, Function(v) v.Code, StringComparer.Ordinal)
        Dim predictorsCount = data.DesignColumnCount - If(data.IncludesIntercept, 1, 0)
        Dim parameters As Long = If(options.Kind = CategoricalLogitKind.Ordinal, predictorsCount + CLng(levels.Length - 1), CLng(data.DesignColumnCount) * (levels.Length - 1))
        If parameters > 128 OrElse CLng(data.ObservationCount) * parameters * parameters > 50000000L Then
            Return Invalid(Issue("categorical-logit.parameter-budget", "design", "Reduce predictors or response levels to fit within the Office parameter and covariance budget."))
        End If
        If options.InitialValues IsNot Nothing AndAlso options.InitialValues.Count <> parameters Then
            Return Invalid(Issue("categorical-logit.starts-count", "options.starts", "Supply one starting value for each displayed parameter."))
        End If
        If options.Kind = CategoricalLogitKind.Ordinal AndAlso options.InitialValues IsNot Nothing Then
            For index As Integer = predictorsCount + 1 To options.InitialValues.Count - 1
                If options.InitialValues(index) <= options.InitialValues(index - 1) Then
                    Return Invalid(Issue("categorical-logit.starts-cutpoints", "options.starts", "Starting cutpoints must be strictly increasing in fit order."))
                End If
            Next
        End If
        Dim matrix = data.DesignMatrix, x(data.ObservationCount - 1, predictorsCount) As Double
        For row As Integer = 0 To data.ObservationCount - 1
            x(row, 0) = map(design.Response(row).Key)
            For col As Integer = 0 To predictorsCount - 1
                x(row, col + 1) = matrix(row, col + If(data.IncludesIntercept, 1, 0))
            Next
        Next
        Dim ids = data.SourceRows.Select(Function(row) If(row.WorksheetRow > 0, row.WorksheetRow, row.SelectedRow)).ToArray()
        Dim names = {data.ResponseName}.Concat(data.PredictorNames.Skip(If(data.IncludesIntercept, 1, 0))).ToArray()
        Dim keys = design.Effects.Effects.SelectMany(Function(effect) effect.Spec.BaseVarKeys).Distinct(StringComparer.Ordinal).ToArray()
        Dim component As New RegressionComponent(x, names, ids, design.Effects, keys, options.InitialValues?.ToArray())
        Dim controls As New RegressionOptions With {.Alpha = options.Alpha, .MaximumIterations = options.MaximumIterations,
            .Epsilon = options.Epsilon, .Covariance = options.Covariance, .Residuals = options.Residuals OrElse options.Diagnostics.Requested,
            .IterationDetails = options.IterationDetails, .Reference = nativeReference}
        Dim kind = If(options.Kind = CategoricalLogitKind.Ordinal, RegressionAnalysisKind.Ordinal, RegressionAnalysisKind.Multinomial)
        Dim intent = ExtendedRegressionFamilyPolicy.Project(New RegressionRequest(kind, data.ResponseName, component, controls, design.Offset, design.Weights))
        If Not intent.Validation.IsValid Then
            Dim faults = intent.Validation.Diagnostics.Where(Function(item) item.Blocking).Select(Function(item) Issue(item.Code, item.FieldPath, item.Message))
            Return New SpreadsheetTypedParseResult(Of PreparedCategoricalLogitInput)(Nothing, New SpreadsheetValidationReport(parsed.Validation.Issues.Concat(faults)))
        End If
        If options.Kind = CategoricalLogitKind.Ordinal AndAlso nativeReference = ReferenceCategory.First Then Array.Reverse(levels)
        Dim baseline = If(baselineKey Is Nothing, Nothing, levels.Single(Function(level) level.Value.Key = baselineKey))
        Return New SpreadsheetTypedParseResult(Of PreparedCategoricalLogitInput)(New PreparedCategoricalLogitInput(data, options, levels, intent, baseline), parsed.Validation)
    End Function

    Friend Shared Function RunMultinomialRange(input As SpreadsheetRangeData, options As MultinomialLogitOptions, cancellation As CancellationToken) As CategoricalLogitResult
        Return RunRange(input, If(options, New MultinomialLogitOptions()), cancellation)
    End Function

    Friend Shared Function RunOrdinalRange(input As SpreadsheetRangeData, options As OrdinalLogitOptions, cancellation As CancellationToken) As CategoricalLogitResult
        Return RunRange(input, If(options, New OrdinalLogitOptions()), cancellation)
    End Function

    Friend Shared Function RunMultinomial(input As PreparedCategoricalLogitInput, options As MultinomialLogitOptions, cancellation As CancellationToken) As CategoricalLogitResult
        Return Run(input, If(options, New MultinomialLogitOptions()), cancellation)
    End Function

    Friend Shared Function RunOrdinal(input As PreparedCategoricalLogitInput, options As OrdinalLogitOptions, cancellation As CancellationToken) As CategoricalLogitResult
        Return Run(input, If(options, New OrdinalLogitOptions()), cancellation)
    End Function

    Private Shared Function RunRange(input As SpreadsheetRangeData, options As CategoricalLogitOptions, cancellation As CancellationToken) As CategoricalLogitResult
        Dim parsed = Prepare(input, New SpreadsheetModelParseOptions With {
            .IncludeIntercept = options.IncludeIntercept, .Missing = SpreadsheetIncompleteObservationPolicy.Skip}, options, cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedCategoricalLogitInput, options As CategoricalLogitOptions,
                               Optional cancellation As CancellationToken = Nothing) As CategoricalLogitResult
        cancellation.ThrowIfCancellationRequested()
        Dim fault = CheckOptions(options)
        If fault IsNot Nothing Then Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({fault}))
        If input Is Nothing OrElse Not input.Options.Matches(options) Then
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({Issue("categorical-logit.input-stale", "input", "Validate the current model settings and response levels again before fitting.")}))
        End If
        Dim intent = input.Intent, request = intent.Request, component = intent.Primary, controls = intent.Options
        Dim prediction = RegressionPredictionDesign.Prepare(input.Model, options.Prediction, cancellation)
        Dim offset = request.Offset?.Values, weights = request.Weights?.Values, starts = component.InitialValues
        Dim ol As OrdinalLogitModel = Nothing, ml As MultinomialLogitModel = Nothing
        Using scope = CoreServices.Regression.UseRequestCancellation(cancellation)
            Try
                If options.Kind = CategoricalLogitKind.Ordinal Then
                    ol = New OrdinalLogitModel()
                    ExtendedRegressionFamilyPolicy.ConfigureUdfOrdinalFit(ol, controls)
                    ol.bReturnCov = True
                    ol.Data(component.Data, component.Names, component.RowIds, offset, weights)
                    ol.startParams = starts
                    ol.Fit(controls.Reference, starts IsNot Nothing)
                Else
                    ml = New MultinomialLogitModel()
                    ExtendedRegressionFamilyPolicy.ConfigureUdfMultinomialFit(ml, controls)
                    ml.bReturnCov = True
                    ml.data(component.Data, component.Names, component.RowIds, offset, weights)
                    ml.startParams = starts
                    ml.Fit(intent.PrimaryIntercept, controls.Reference, starts IsNot Nothing)
                End If
            Catch ex As OperationCanceledException
                Throw
            Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
                TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is ApplicationException
                Return CategoricalLogitReport.Unavailable(input, "categorical-logit.fit-unavailable",
                    "The fitter could not resolve a usable solution. Review the design, offsets, and response support.")
            End Try
        End Using
        cancellation.ThrowIfCancellationRequested()
        Return CategoricalLogitReport.Compose(input, ol, ml, prediction)
    End Function

    Private Shared Function CheckOptions(o As CategoricalLogitOptions) As SpreadsheetValidationIssue
        If o Is Nothing Then Return Issue("categorical-logit.options-required", "options", "Select the model options first.")
        If Not Finite(o.Alpha) OrElse o.Alpha <= 0 OrElse o.Alpha >= 1 Then Return Issue("categorical-logit.alpha", "options.alpha", "Enter alpha strictly between zero and one.")
        If o.MaximumIterations < 1 OrElse o.MaximumIterations > 10000 Then Return Issue("categorical-logit.iterations", "options.iterations", "Enter an iteration limit from 1 to 10,000.")
        If Not Finite(o.Epsilon) OrElse o.Epsilon <= 0 Then Return Issue("categorical-logit.tolerance", "options.tolerance", "Enter a finite positive convergence tolerance.")
        If o.InitialValues IsNot Nothing AndAlso (o.InitialValues.Count > 128 OrElse o.InitialValues.Any(Function(v) Not Finite(v))) Then
            Return Issue("categorical-logit.starts", "options.starts", "Supply at most 128 finite starting values.")
        End If
        Dim nominal = TryCast(o, MultinomialLogitOptions), ordinal = TryCast(o, OrdinalLogitOptions)
        If nominal IsNot Nothing AndAlso (Not [Enum].IsDefined(GetType(ReferenceCategory), nominal.Reference) OrElse
            (nominal.BaselineKey IsNot Nothing AndAlso (nominal.Reference <> ReferenceCategory.Last OrElse nominal.BaselineKey.Length = 0))) Then
            Return Issue("categorical-logit.baseline", "options.baseline", "Choose a first, last or explicitly selected baseline.")
        End If
        If ordinal?.LevelOrder IsNot Nothing AndAlso (ordinal.LevelOrder.Count > 32 OrElse
            ordinal.LevelOrder.Distinct(StringComparer.Ordinal).Count() <> ordinal.LevelOrder.Count) Then
            Return Issue("categorical-logit.order", "options.order", "List each ordered response level once.")
        End If
        Return Nothing
    End Function

    Private Shared Function Invalid(issue As SpreadsheetValidationIssue) As SpreadsheetTypedParseResult(Of PreparedCategoricalLogitInput)
        Return New SpreadsheetTypedParseResult(Of PreparedCategoricalLogitInput)(Nothing, New SpreadsheetValidationReport({issue}))
    End Function

    Private Shared Function Issue(code As String, path As String, message As String) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.[Error], message, path)
    End Function

    Friend Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class
