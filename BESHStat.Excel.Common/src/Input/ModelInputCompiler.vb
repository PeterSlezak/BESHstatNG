Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq



    ''' <summary>
    ''' Host-neutral spreadsheet-to-Core regression design bridge. No model is fitted and
    ''' no alternate formula grammar or statistical contrast calculation is implemented.
    ''' </summary>
    Public NotInheritable Class SpreadsheetModelInputCompiler
        Private Sub New()
        End Sub

        Public Shared Function Compile(input As SpreadsheetRangeData,
                        Optional options As SpreadsheetModelParseOptions = Nothing) As SpreadsheetTypedParseResult(Of SpreadsheetModelInput)
            Return CompileCore(input, options, Nothing, Nothing)
        End Function

        ' Both ZIP components declare omissions before either component expands factors
        ' or computes rank. Only the intersection is passed back for expansion.
        Friend Shared Function DiscoverZipOmissions(input As SpreadsheetRangeData, options As SpreadsheetModelParseOptions,
                                                   omissions As List(Of LinearModelOmission)) As SpreadsheetValidationReport
            Return CompileCore(input, options, omissions, Nothing).Validation
        End Function

        Friend Shared Function CompileZipComponent(input As SpreadsheetRangeData, options As SpreadsheetModelParseOptions,
                                                   jointlyExcluded As HashSet(Of Integer)) As SpreadsheetTypedParseResult(Of SpreadsheetModelInput)
            Return CompileCore(input, options, Nothing, jointlyExcluded)
        End Function

        Friend Shared Function DiscoverLmmOmissions(input As SpreadsheetRangeData, options As SpreadsheetModelParseOptions,
                                                   omissions As List(Of LinearModelOmission)) As SpreadsheetValidationReport
            Return CompileCore(input, options, omissions, Nothing).Validation
        End Function

        Friend Shared Function CompileLmmDesign(input As SpreadsheetRangeData, options As SpreadsheetModelParseOptions,
                                                jointlyExcluded As HashSet(Of Integer)) As SpreadsheetTypedParseResult(Of SpreadsheetModelInput)
            Return CompileCore(input, options, Nothing, jointlyExcluded)
        End Function

        Friend Shared Function DiscoverFineGrayOmissions(input As SpreadsheetRangeData, options As SpreadsheetModelParseOptions,
                                                        omissions As List(Of LinearModelOmission)) As SpreadsheetValidationReport
            Return CompileCore(input, options, omissions, Nothing).Validation
        End Function

        Friend Shared Function CompileFineGrayDesign(input As SpreadsheetRangeData, options As SpreadsheetModelParseOptions,
                                                     jointlyExcluded As HashSet(Of Integer)) As SpreadsheetTypedParseResult(Of SpreadsheetModelInput)
            Return CompileCore(input, options, Nothing, jointlyExcluded)
        End Function

        Private Shared Function CompileCore(input As SpreadsheetRangeData, options As SpreadsheetModelParseOptions,
                                            admissionOmissions As List(Of LinearModelOmission),
                                            jointlyExcluded As HashSet(Of Integer)) As SpreadsheetTypedParseResult(Of SpreadsheetModelInput)
            Dim config As SpreadsheetModelParseOptions = If(options, New SpreadsheetModelParseOptions())
            Dim issues As New List(Of SpreadsheetValidationIssue)()
            If config.CellPolicy Is Nothing OrElse config.MinimumCompleteRows < 1 OrElse
               config.MaximumExpandedColumns < 1 OrElse
               Not [Enum].IsDefined(GetType(SpreadsheetIncompleteObservationPolicy), config.Missing) OrElse
               Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), config.Header) Then
                Add(issues, Nothing, "model.options", SpreadsheetValidationSeverity.[Error],
                    "Invalid model input options.", "options")
                Return Finish(Nothing, issues)
            End If
            Dim frameResult = RectangularCategoricalParsers.ParseDataFrame(input,
                New SpreadsheetDataFrameParseOptions With {.Header = config.Header, .DisambiguateDuplicateNames = config.UseLinearModelDesign},
                config.Cancellation)
            issues.AddRange(frameResult.Validation.Issues)
            If Not frameResult.Success Then Return Finish(Nothing, issues)
            Dim frame As SpreadsheetRectangularDataFrameInput = frameResult.Data
            Dim responseColumn As Integer = config.ResponseColumnIndex
            If responseColumn < 0 OrElse responseColumn >= frame.ColumnCount Then
                Add(issues, Nothing, "model.response-role", SpreadsheetValidationSeverity.[Error],
                    "Response column is outside the selected range.", "options.response")
                Return Finish(Nothing, issues)
            End If

            Dim gee = config.GeeRoles
            Dim cox = config.CoxRange
            Dim mixed = config.MixedModelRange
            Dim fineGray = config.FineGrayReferences IsNot Nothing
            Dim omitReferenceWithoutIntercept = cox IsNot Nothing OrElse mixed IsNot Nothing OrElse fineGray
            Dim categoryModel = config.CategoricalLogit.HasValue
            Dim thresholds As Boolean = categoryModel AndAlso config.CategoricalLogit.GetValueOrDefault() = CategoricalLogitKind.Ordinal
            Dim emptyCategoricalDesign = categoryModel AndAlso (thresholds OrElse config.IncludeIntercept)
            Dim weightColumn = config.WeightColumnIndex
            Dim weightingPredictors = config.LinearWeightPredictors
            If weightingPredictors.Length > Math.Min(128, config.MaximumExpandedColumns) OrElse
                weightingPredictors.Distinct().Count() <> weightingPredictors.Length OrElse
                weightingPredictors.Any(Function(col) col < 0 OrElse col >= frame.ColumnCount OrElse col = responseColumn) Then
                Add(issues, Nothing, "linear-model.auxiliary-roles", SpreadsheetValidationSeverity.Error,
                    "Choose unique numeric weighting predictors in the selected range, excluding the response.", "options.weightingPredictors")
                Return Finish(Nothing, issues)
            End If
            Dim auxiliaryRows As New List(Of Double())()
            Dim offsetColumn = config.OffsetColumnIndex
            Dim predictors As New List(Of Integer)()
            If config.PredictorColumnIndices Is Nothing Then
                For col As Integer = 0 To frame.ColumnCount - 1
                    If col = responseColumn OrElse
                        ((config.NegativeBinomial2Design OrElse config.ZeroInflatedPoissonDesign) AndAlso
                         (col = weightColumn OrElse col = offsetColumn)) Then Continue For
                    predictors.Add(col)
                Next
            Else
                predictors.AddRange(config.PredictorColumnIndices)
            End If
            If weightColumn < -1 OrElse weightColumn >= frame.ColumnCount OrElse
                (weightColumn >= 0 AndAlso (weightColumn = responseColumn OrElse predictors.Contains(weightColumn))) Then
                Add(issues, Nothing, "model.weight-role", SpreadsheetValidationSeverity.[Error],
                    "Choose a separate in-range column for weights.", "options.weights")
                Return Finish(Nothing, issues)
            End If
            If offsetColumn < -1 OrElse offsetColumn >= frame.ColumnCount OrElse
                (offsetColumn >= 0 AndAlso (offsetColumn = responseColumn OrElse offsetColumn = weightColumn OrElse predictors.Contains(offsetColumn))) Then
                Add(issues, Nothing, "model.offset-role", SpreadsheetValidationSeverity.[Error],
                    If(config.BinomialGlmDesign OrElse config.GammaGlmDesign, "Choose a separate in-range column for the link-scale offset.",
                        If(config.GaussianIdentityDesign, "Choose a separate in-range column for the additive offset.",
                           "Choose a separate in-range column for the log-scale offset.")), "options.offset")
                Return Finish(Nothing, issues)
            End If
            If gee IsNot Nothing AndAlso Not gee.CheckColumns(frame.ColumnCount, responseColumn, predictors, weightColumn, offsetColumn, issues) Then
                Return Finish(Nothing, issues)
            End If
            If cox IsNot Nothing AndAlso Not cox.CheckColumns(frame.ColumnCount, responseColumn, predictors, issues) Then
                Return Finish(Nothing, issues)
            End If
            If mixed IsNot Nothing AndAlso Not mixed.CheckColumns(frame.ColumnCount, responseColumn, predictors, issues) Then
                Return Finish(Nothing, issues)
            End If
            Dim allowsInterceptOnly = config.IncludeIntercept AndAlso (config.SelectionScope OrElse config.AllowsInterceptOnlyGlm OrElse gee IsNot Nothing OrElse mixed IsNot Nothing)
            If (predictors.Count = 0 AndAlso Not emptyCategoricalDesign AndAlso Not allowsInterceptOnly) OrElse predictors.Distinct().Count() <> predictors.Count OrElse
               predictors.Any(Function(col) col < 0 OrElse col >= frame.ColumnCount OrElse col = responseColumn) Then
                Add(issues, Nothing, "model.predictor-role", SpreadsheetValidationSeverity.[Error],
                    "Select unique predictor columns that do not overlap the response.", "options.predictors")
                Return Finish(Nothing, issues)
            End If
            Dim categorical As Integer() = If(config.CategoricalColumnIndices, Array.Empty(Of Integer)())
            Dim categories As New HashSet(Of Integer)(categorical)
            If categories.Count <> categorical.Length OrElse
               categories.Any(Function(col) Not predictors.Contains(col)) Then
                Add(issues, Nothing, "model.category-role", SpreadsheetValidationSeverity.[Error],
                    "Categorical column roles must be unique and selected as predictors.", "options.categorical")
                Return Finish(Nothing, issues)
            End If
            If Not config.UseLinearModelDesign AndAlso If(config.FormulaText, String.Empty).Contains("~") Then
                Add(issues, Nothing, "model.rhs-only", SpreadsheetValidationSeverity.[Error],
                    "The response is selected separately; supply only the formula right-hand side.", "options.formula")
                Return Finish(Nothing, issues)
            End If

            Dim names As New List(Of String)()
            Dim keys As New List(Of String)()
            Dim absoluteLetters As New List(Of String)()
            For Each c As Integer In predictors
                names.Add(frame.Columns(c).Name)
                keys.Add("V" & (c + 1).ToString(CultureInfo.InvariantCulture))
                absoluteLetters.Add(If(frame.Columns(c).WorksheetColumn > 0,
                    Global.BESHStatNG.Core.RegressionVariableCatalog.NumberToLetters(frame.Columns(c).WorksheetColumn), String.Empty))
            Next
            Dim spec As Global.BESHStatNG.Core.RegressionFormulaDesignSpec = Nothing
            Dim formulaError As String = Nothing
            Dim candidateScope As RegressionCandidateScope = Nothing
            Dim candidateStart As String() = Nothing
            Try
                If (gee IsNot Nothing OrElse categoryModel OrElse config.SelectionScope OrElse config.AllowsInterceptOnlyGlm OrElse mixed IsNot Nothing) AndAlso predictors.Count = 0 AndAlso
                    (String.IsNullOrWhiteSpace(config.FormulaText) OrElse config.FormulaText = "1") Then
                    spec = New RegressionFormulaDesignSpec With {.NormalizedFormulaText = "1"}
                Else
                Dim catalog = Global.BESHStatNG.Core.RegressionVariableCatalog.Build(names, keys, absoluteLetters,
                    config.AllowRelativeColumnLetters, config.AllowAbsoluteColumnLetters, config.AllowQuotedVariableNames)
                Dim accepted = If(Not omitReferenceWithoutIntercept,
                    RegressionFormulaParser.TryParseFormulaToDesignSpec(config.FormulaText, catalog, spec, formulaError),
                    RegressionFormulaParser.TryParseFormulaWithUniqueEffects(config.FormulaText, catalog, spec, formulaError))
                If Not accepted Then
                    Add(issues, Nothing, "model.formula", SpreadsheetValidationSeverity.[Error],
                        If(formulaError, "Invalid regression formula."), "options.formula")
                    Return Finish(Nothing, issues)
                End If
                End If
                Dim selection = config.SelectionPreparation
                If selection.Options IsNot Nothing AndAlso (selection.Options.BlockEntry OrElse
                    (selection.Generation IsNot Nothing AndAlso selection.Generation.Active)) Then
                    candidateScope = RegressionCandidateScope.Create(
                        RegressionEffectModel.FromProjection(spec.EffectItems, spec.TermSpecs, config.IncludeIntercept),
                        selection.Generation, config.Cancellation)
                    candidateStart = RegressionSelectionPolicy.InitialTerms(candidateScope.Model, selection.Options)
                    spec.EffectItems = candidateScope.Model.Effects.Select(Function(effect) effect.Key).ToList()
                    spec.TermSpecs = candidateScope.Model.ToTermSpecs()
                    spec.RequiredRawVarKeys = RegressionDesignCore.GetRequiredRawVarKeys(spec.EffectItems, spec.TermSpecs)
                End If
            Catch ex As ArgumentException
                Add(issues, Nothing, "model.formula", SpreadsheetValidationSeverity.[Error], ex.Message, "options.formula")
                Return Finish(Nothing, issues)
            End Try

            Dim required As New HashSet(Of String)(spec.RequiredRawVarKeys, StringComparer.Ordinal)
            Dim factorKeys As New HashSet(Of String)(StringComparer.Ordinal)
            For Each term As Global.BESHStatNG.Core.TermSpec In spec.TermSpecs.Values
                If term.Scale = Global.BESHStatNG.Core.PredictorScale.Categorical AndAlso term.BaseVarKeys IsNot Nothing Then
                    For Each key As String In term.BaseVarKeys
                        ' Interaction term specs may be mixed-type; Core adds categorical
                        ' helper terms to TermSpecs for each actual factor base variable.
                        If spec.TermSpecs.ContainsKey(Global.BESHStatNG.Core.RegressionDesignCore.MakeCategoricalEffectKey(key)) Then
                            factorKeys.Add(key)
                        End If
                    Next
                End If
            Next
            For p As Integer = 0 To predictors.Count - 1
                If (config.UseLinearModelDesign OrElse config.UsesGlmDesign OrElse gee IsNot Nothing OrElse categoryModel OrElse omitReferenceWithoutIntercept) AndAlso factorKeys.Contains(keys(p)) Then categories.Add(predictors(p))
                If required.Contains(keys(p)) AndAlso categories.Contains(predictors(p)) AndAlso Not factorKeys.Contains(keys(p)) Then
                    Add(issues, Nothing, "model.factor-required", SpreadsheetValidationSeverity.[Error],
                        "Categorical predictor '" & names(p) & "' must use factor(...) in the formula.", "options.formula")
                End If
            Next
            If HasErrors(issues) Then Return Finish(Nothing, issues)

            ' Validate the response and *required* predictors first. Excluded/unreferenced
            ' columns never discard a case or change factor levels.
            Dim complete As New List(Of Integer)()
            Dim numericRows As New List(Of Double())()
            Dim typedRows As New List(Of SpreadsheetCategoryValue())()
            Dim responses As New List(Of Double)()
            Dim responseCategories As New List(Of SpreadsheetCategoryValue)()
            Dim responseCodes As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
            Dim weights As New List(Of Double)()
            Dim offsets As New List(Of Double)()
            Dim omissions As New List(Of LinearModelOmission)()
            Dim clusters As New List(Of Object)()
            Dim visits As New List(Of Double)()
            Dim eventCodes As New List(Of Double)()
            Dim strata As New List(Of SpreadsheetCategoryValue)()
            Dim sourceFactorLevels As Dictionary(Of Integer, List(Of SpreadsheetCategoryValue)) = Nothing
            Dim seenSourceLevels As Dictionary(Of Integer, HashSet(Of String)) = Nothing
            If omitReferenceWithoutIntercept Then
                sourceFactorLevels = categories.ToDictionary(Function(column) column, Function(column) New List(Of SpreadsheetCategoryValue)())
                seenSourceLevels = categories.ToDictionary(Function(column) column, Function(column) New HashSet(Of String)(StringComparer.Ordinal))
            End If
            Dim excludedZero As New List(Of Integer)()
            Dim nb2CountTotal As Integer = 0
            Dim nb2WeightTotal As Double = 0
            For r As Integer = 0 To frame.RowCount - 1
                config.Cancellation.ThrowIfCancellationRequested()
                Dim responseCell As SpreadsheetFrameCell = frame.Cell(r, responseColumn)
                Dim excludedByJointAdmission = jointlyExcluded IsNot Nothing AndAlso jointlyExcluded.Contains(responseCell.SelectedRow)
                If excludedByJointAdmission AndAlso mixed Is Nothing Then Continue For
                Dim responseValue As Double = 0.0R
                Dim rowMissing As Boolean = False
                Dim rowInvalid As Boolean = False
                Dim responseCategory As SpreadsheetCategoryValue = Nothing
                If categoryModel Then
                    responseCategory = ReadCategory(responseCell, config.CellPolicy, False, issues, rowMissing, rowInvalid, "response")
                Else
                    ReadNumeric(responseCell, config.CellPolicy, issues, "response", responseValue, rowMissing, rowInvalid)
                End If
                Dim missingFields As New List(Of String)()
                If rowMissing Then missingFields.Add(MissingField(responseCell, frame.Columns(responseColumn).Name, mixed))
                If config.PoissonLogDesign AndAlso Not rowMissing AndAlso Not rowInvalid AndAlso
                    Not GlmFamilyRegistry.ValidOfficeCount(responseValue) Then
                    Add(issues, responseCell, "poisson-log.count", SpreadsheetValidationSeverity.[Error],
                        "A count must be a nonnegative whole number below 2^53.", "response")
                    rowInvalid = True
                End If
                If config.BinomialGlmDesign AndAlso Not rowMissing AndAlso Not rowInvalid AndAlso
                    responseValue <> 0.0R AndAlso responseValue <> 1.0R Then
                    Add(issues, responseCell, "binomial-glm.response", SpreadsheetValidationSeverity.[Error],
                        "Enter 0 for a non-event or 1 for the modeled event.", "response")
                    rowInvalid = True
                End If
                If config.GammaGlmDesign AndAlso Not rowMissing AndAlso Not rowInvalid AndAlso responseValue <= 0.0R Then
                    Dim fault As New RegressionDiagnostic("regression.value.domain", "primary.response",
                        GlmFamilyRegistry.GammaResponseDomainMessage(), responseCell.WorksheetRow, frame.Columns(responseColumn).Name)
                    Add(issues, responseCell, fault.Code, SpreadsheetValidationSeverity.[Error],
                        fault.Message, fault.FieldPath)
                    rowInvalid = True
                End If
                Dim weight As Double = 1.0R
                If weightColumn >= 0 Then
                    Dim missingWeight = False, invalidWeight = False
                    Dim weightCell = frame.Cell(r, weightColumn)
                    ReadNumeric(weightCell, config.CellPolicy, issues, "weights", weight, missingWeight, invalidWeight)
                    If missingWeight Then missingFields.Add(frame.Columns(weightColumn).Name)
                    If Not missingWeight AndAlso Not invalidWeight AndAlso
                        (weight < 0.0R OrElse (Not config.UsesGlmDesign AndAlso gee Is Nothing AndAlso Not categoryModel AndAlso weight = 0.0R)) Then
                        Add(issues, weightCell, If(config.UsesGlmDesign OrElse gee IsNot Nothing OrElse categoryModel, "model.weight-nonnegative", "model.weight-positive"),
                            SpreadsheetValidationSeverity.[Error],
                            If(config.UsesGlmDesign OrElse gee IsNot Nothing OrElse categoryModel, "Enter a nonnegative weight.", "Enter a strictly positive weight."), "weights")
                        invalidWeight = True
                    End If
                    rowMissing = rowMissing OrElse missingWeight
                    rowInvalid = rowInvalid OrElse invalidWeight
                End If
                Dim offset As Double = 0.0R
                If offsetColumn >= 0 Then
                    Dim missingOffset As Boolean = False, invalidOffset As Boolean = False
                    ReadNumeric(frame.Cell(r, offsetColumn), config.CellPolicy, issues, "offset", offset, missingOffset, invalidOffset)
                    If missingOffset Then missingFields.Add(frame.Columns(offsetColumn).Name)
                    rowMissing = rowMissing OrElse missingOffset
                    rowInvalid = rowInvalid OrElse invalidOffset
                End If
                Dim cluster As Object = Nothing, visit As Double = 0.0R
                If gee IsNot Nothing Then
                    Dim subjectMissing As Boolean, label As SpreadsheetCategoryValue = Nothing
                    Dim subject = frame.Cell(r, gee.Cluster)
                    If Not LongitudinalParsers.TryCategory(subject, config.CellPolicy, False, issues, "cluster", label, subjectMissing) Then rowInvalid = True
                    If label IsNot Nothing Then cluster = GeeRangeRoles.ClusterValue(label)
                    If subjectMissing Then missingFields.Add(frame.Columns(gee.Cluster).Name)
                    rowMissing = rowMissing OrElse subjectMissing
                    If gee.Visit >= 0 Then
                        Dim visitMissing As Boolean, visitInvalid As Boolean
                        ReadNumeric(frame.Cell(r, gee.Visit), config.CellPolicy, issues, "visit", visit, visitMissing, visitInvalid)
                        If visitMissing Then missingFields.Add(frame.Columns(gee.Visit).Name)
                        rowMissing = rowMissing OrElse visitMissing
                        rowInvalid = rowInvalid OrElse visitInvalid
                    End If
                End If
                Dim mixedVisitMissing As Boolean = False, mixedVisitInvalid As Boolean = False
                If mixed IsNot Nothing Then
                    Dim subjectMissing As Boolean = False, subjectInvalid As Boolean = False
                    Dim label = ReadCategory(frame.Cell(r, mixed.Subject), config.CellPolicy, False, issues, subjectMissing, subjectInvalid, "subject")
                    If label IsNot Nothing Then cluster = GeeRangeRoles.ClusterValue(label)
                    If mixed.Visit >= 0 Then
                        ReadNumeric(frame.Cell(r, mixed.Visit), config.CellPolicy, issues, "visit", visit, mixedVisitMissing, mixedVisitInvalid)
                    End If
                    If subjectMissing Then missingFields.Add(MissingField(frame.Cell(r, mixed.Subject), frame.Columns(mixed.Subject).Name, mixed))
                    If mixedVisitMissing Then missingFields.Add(MissingField(frame.Cell(r, mixed.Visit), frame.Columns(mixed.Visit).Name, mixed))
                    rowMissing = rowMissing OrElse subjectMissing OrElse mixedVisitMissing
                    rowInvalid = rowInvalid OrElse subjectInvalid OrElse mixedVisitInvalid
                End If
                Dim eventCode As Double = 0
                Dim stratum As SpreadsheetCategoryValue = Nothing
                If cox IsNot Nothing Then
                    If Not rowMissing AndAlso Not rowInvalid AndAlso responseValue < 0 Then
                        Add(issues, responseCell, "cox.time", SpreadsheetValidationSeverity.Error, "Time must be finite and nonnegative.", "time")
                        rowInvalid = True
                    End If
                    Dim eventCell = frame.Cell(r, cox.Status), statusMissing As Boolean = False, statusInvalid As Boolean = False
                    ReadNumeric(eventCell, config.CellPolicy, issues, "status", eventCode, statusMissing, statusInvalid)
                    If Not statusMissing AndAlso Not statusInvalid AndAlso eventCode <> 0 AndAlso eventCode <> 1 Then
                        Add(issues, eventCell, "cox.status", SpreadsheetValidationSeverity.Error, "Status must be exactly 0 (censored) or 1 (event).", "status")
                        statusInvalid = True
                    End If
                    If statusMissing Then missingFields.Add(frame.Columns(cox.Status).Name)
                    rowMissing = rowMissing OrElse statusMissing
                    rowInvalid = rowInvalid OrElse statusInvalid
                    If cox.Stratum >= 0 Then
                        Dim stratumMissing As Boolean = False, stratumInvalid As Boolean = False
                        stratum = ReadCategory(frame.Cell(r, cox.Stratum), config.CellPolicy, False, issues, stratumMissing, stratumInvalid, "stratum")
                        If stratumMissing Then missingFields.Add(frame.Columns(cox.Stratum).Name)
                        rowMissing = rowMissing OrElse stratumMissing
                        rowInvalid = rowInvalid OrElse stratumInvalid
                    End If
                End If
                Dim numeric(predictors.Count - 1) As Double
                Dim typed(predictors.Count - 1) As SpreadsheetCategoryValue
                For p As Integer = 0 To predictors.Count - 1
                    If Not required.Contains(keys(p)) Then Continue For
                    Dim cell As SpreadsheetFrameCell = frame.Cell(r, predictors(p))
                    Dim reusedVisit = mixed IsNot Nothing AndAlso predictors(p) = mixed.Visit
                    If reusedVisit AndAlso (mixedVisitMissing OrElse mixedVisitInvalid) Then Continue For
                    If categories.Contains(predictors(p)) Then
                        Dim missing As Boolean = False
                        Dim invalid As Boolean = False
                        typed(p) = If(reusedVisit, New SpreadsheetCategoryValue(SpreadsheetCellValue.NumberCell(visit)),
                            ReadCategory(cell, config.CellPolicy, config.IgnoreCategoryCase, issues, missing, invalid))
                        If omitReferenceWithoutIntercept AndAlso typed(p) IsNot Nothing AndAlso seenSourceLevels(predictors(p)).Add(typed(p).Key) Then
                            sourceFactorLevels(predictors(p)).Add(typed(p))
                        End If
                        If missing Then missingFields.Add(MissingField(cell, names(p), mixed))
                        rowMissing = rowMissing OrElse missing
                        rowInvalid = rowInvalid OrElse invalid
                    Else
                        Dim missing As Boolean = False
                        Dim invalid As Boolean = False
                        If reusedVisit Then
                            numeric(p) = visit
                        Else
                            ReadNumeric(cell, config.CellPolicy, issues, "predictors", numeric(p), missing, invalid)
                        End If
                        If missing Then missingFields.Add(MissingField(cell, names(p), mixed))
                        rowMissing = rowMissing OrElse missing
                        rowInvalid = rowInvalid OrElse invalid
                    End If
                Next
                Dim auxiliary As Double() = Nothing
                If weightingPredictors.Length > 0 Then
                    ReDim auxiliary(weightingPredictors.Length - 1)
                    For j = 0 To weightingPredictors.Length - 1
                        Dim col = weightingPredictors(j)
                        Dim missing As Boolean = False, invalid As Boolean = False
                        ReadNumeric(frame.Cell(r, col), config.CellPolicy, issues, "weightingPredictors", auxiliary(j), missing, invalid)
                        If missing Then missingFields.Add(frame.Columns(col).Name & " (weighting predictor)")
                        rowMissing = rowMissing OrElse missing
                        rowInvalid = rowInvalid OrElse invalid
                    Next
                End If
                ' Factors in either LMM design retain the source coding used
                ' by the single-design compiler, even on jointly omitted rows.
                If excludedByJointAdmission OrElse rowInvalid Then Continue For
                If rowMissing Then
                    Dim severity As SpreadsheetValidationSeverity = If(config.Missing = SpreadsheetIncompleteObservationPolicy.Skip,
                        SpreadsheetValidationSeverity.Warning, SpreadsheetValidationSeverity.[Error])
                    Add(issues, responseCell, If(config.Missing = SpreadsheetIncompleteObservationPolicy.Skip,
                        "model.incomplete-skipped", "model.incomplete"), severity,
                        "Incomplete model observation " & If(severity = SpreadsheetValidationSeverity.Warning, "skipped.", "is not permitted."), "rows")
                    If config.UseLinearModelDesign OrElse config.UsesGlmDesign OrElse gee IsNot Nothing OrElse categoryModel OrElse omitReferenceWithoutIntercept Then omissions.Add(New LinearModelOmission(
                        New SpreadsheetModelSourceRow(responseCell.SelectedRow, responseCell.WorksheetRow),
                        "Missing: " & String.Join(", ", missingFields)))
                    Continue For
                End If
                If config.ZeroInflatedPoissonDesign AndAlso
                   (responseValue < 0 OrElse responseValue > Integer.MaxValue OrElse responseValue <> Math.Truncate(responseValue)) Then
                    Add(issues, responseCell, "zero-inflated-poisson.count", SpreadsheetValidationSeverity.[Error],
                        "Enter a whole count from 0 to 2,147,483,647.", "response")
                    Continue For
                End If
                If admissionOmissions IsNot Nothing Then Continue For
                If config.NegativeBinomial2Design Then
                    If responseValue < 0 OrElse responseValue > 4096 OrElse responseValue <> Math.Truncate(responseValue) Then
                        Add(issues, responseCell, "negative-binomial-2.count", SpreadsheetValidationSeverity.[Error],
                            "Enter a whole count from 0 to 4,096.", "response")
                        Continue For
                    End If
                    Dim count = CInt(responseValue)
                    If count > 65536 - nb2CountTotal Then
                        Add(issues, responseCell, "negative-binomial-2.count-total", SpreadsheetValidationSeverity.[Error],
                            "Complete counts must total at most 65,536.", "response")
                        Return Finish(Nothing, issues)
                    End If
                    nb2CountTotal += count
                    nb2WeightTotal += weight
                    If complete.Count = 1024 Then
                        Add(issues, responseCell, "negative-binomial-2.row-limit", SpreadsheetValidationSeverity.[Error],
                            "NB2 accepts at most 1,024 complete observations.", "rows")
                        Return Finish(Nothing, issues)
                    End If
                End If
                If categoryModel Then
                    If weight = 0 Then
                        omissions.Add(New LinearModelOmission(New SpreadsheetModelSourceRow(responseCell.SelectedRow, responseCell.WorksheetRow), "Zero case weight"))
                        Continue For
                    End If
                    Dim code As Integer
                    If Not responseCodes.TryGetValue(responseCategory.Key, code) Then
                        code = responseCodes.Count + 1
                        responseCodes.Add(responseCategory.Key, code)
                    End If
                    responseValue = code
                    responseCategories.Add(responseCategory)
                End If
                complete.Add(r)
                If auxiliary IsNot Nothing Then auxiliaryRows.Add(auxiliary)
                If cox IsNot Nothing Then
                    eventCodes.Add(eventCode)
                    If cox.Stratum >= 0 Then strata.Add(stratum)
                End If
                If gee IsNot Nothing OrElse mixed IsNot Nothing Then
                    clusters.Add(cluster)
                    visits.Add(visit)
                End If
                numericRows.Add(numeric)
                typedRows.Add(typed)
                responses.Add(responseValue)
                If weightColumn >= 0 Then weights.Add(weight)
                If offsetColumn >= 0 Then offsets.Add(offset)
            Next
            If admissionOmissions IsNot Nothing Then
                admissionOmissions.AddRange(omissions)
                Return Finish(Nothing, issues)
            End If
            Dim originalAdmitted = complete.Count
            If gee IsNot Nothing AndAlso Not HasErrors(issues) Then
                Dim sourceIds = complete.Select(Function(r) GeeRangeRoles.SourceId(frame.Cell(r, responseColumn))).ToArray()
                Dim order As Integer()
                Try
                    order = GeeWorkflowPolicy.ImportSortPermutation(clusters.ToArray(), sourceIds, If(gee.Visit >= 0, visits.ToArray(), Nothing))
                Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is InvalidCastException OrElse TypeOf ex Is FormatException
                    Add(issues, Nothing, "gee.cluster.order", SpreadsheetValidationSeverity.[Error], "Use one consistently sortable cluster ID type.", "cluster")
                    Return Finish(Nothing, issues)
                End Try
                If weightColumn >= 0 Then
                    For Each i In order.Where(Function(j) weights(j) = 0)
                        excludedZero.Add(sourceIds(i))
                        Dim cell = frame.Cell(complete(i), responseColumn)
                        omissions.Add(New LinearModelOmission(New SpreadsheetModelSourceRow(cell.SelectedRow, cell.WorksheetRow), "Zero prior weight"))
                    Next
                    order = order.Where(Function(i) weights(i) > 0).ToArray()
                    weights = Reorder(weights, order)
                End If
                If offsetColumn >= 0 Then offsets = Reorder(offsets, order)
                complete = Reorder(complete, order)
                numericRows = Reorder(numericRows, order)
                typedRows = Reorder(typedRows, order)
                responses = Reorder(responses, order)
                clusters = Reorder(clusters, order)
                visits = Reorder(visits, order)
            End If
            If complete.Count < config.MinimumCompleteRows Then
                Add(issues, Nothing, "model.too-few", SpreadsheetValidationSeverity.[Error],
                    "Not enough complete model observations.", "rows")
            End If
            If config.NegativeBinomial2Design AndAlso complete.Count >= config.MinimumCompleteRows AndAlso
                (Double.IsInfinity(nb2WeightTotal) OrElse nb2WeightTotal <= 0) Then
                Add(issues, Nothing, "negative-binomial-2.weight-total", SpreadsheetValidationSeverity.[Error],
                    "Use a finite positive total prior weight across complete observations.", "weights")
            End If
            If HasErrors(issues) Then Return Finish(Nothing, issues)

            Dim raw(complete.Count - 1, predictors.Count - 1) As Double
            Dim levels As New List(Of SpreadsheetModelCategoricalColumn)()
            For p As Integer = 0 To predictors.Count - 1
                If categories.Contains(predictors(p)) AndAlso required.Contains(keys(p)) Then
                    Dim observed As New List(Of SpreadsheetCategoryValue)()
                    Dim seenKeys As New HashSet(Of String)(StringComparer.Ordinal)
                    For i As Integer = 0 To complete.Count - 1
                        Dim category As SpreadsheetCategoryValue = typedRows(i)(p)
                        If seenKeys.Add(category.Key) Then observed.Add(category)
                    Next
                    ' Preserve original numeric/Boolean levels for Core factor(reference)
                    ' compatibility. Text or mixed-type categories need collision-free codes.
                    Dim codeLevels = If(Not omitReferenceWithoutIntercept OrElse fineGray, observed, sourceFactorLevels(predictors(p)))
                    Dim allNumeric As Boolean = codeLevels.All(Function(v) v.Kind = SpreadsheetCellKind.Number)
                    Dim allBoolean As Boolean = codeLevels.All(Function(v) v.Kind = SpreadsheetCellKind.Bool)
                    Dim codes As New Dictionary(Of String, Double)(StringComparer.Ordinal)
                    For ix As Integer = 0 To codeLevels.Count - 1
                        Dim category As SpreadsheetCategoryValue = codeLevels(ix)
                        Dim code As Double = If(allNumeric, category.NumberValue,
                            If(allBoolean, If(category.BooleanValue, 1.0R, 0.0R), CDbl(ix + 1)))
                        codes.Add(category.Key, code)
                    Next
                    For i As Integer = 0 To complete.Count - 1
                        raw(i, p) = codes(typedRows(i)(p).Key)
                    Next
                    levels.Add(New SpreadsheetModelCategoricalColumn(names(p), predictors(p) + 1,
                        observed.Select(Function(category) New SpreadsheetModelCategoryLevel(category, codes(category.Key)))))
                Else
                    For i As Integer = 0 To complete.Count - 1
                        raw(i, p) = numericRows(i)(p)
                    Next
                End If
            Next

            Dim fineGrayLevels As New Dictionary(Of String, SpreadsheetModelCategoryLevel)(StringComparer.Ordinal)
            Dim built As Global.BESHStatNG.Core.RegressionFormulaMatrixBuildResult = Nothing
            Dim linear As LinearModelDesign = Nothing
            Dim countDesign As GlmModelDesign = Nothing
            Try
                If candidateStart IsNot Nothing Then
                    spec.EffectItems = candidateStart.ToList()
                    spec.RequiredRawVarKeys = RegressionDesignCore.GetRequiredRawVarKeys(spec.EffectItems, spec.TermSpecs)
                    Dim startWidth = RegressionDesignCore.CountGlmParameters(raw, keys, spec.EffectItems, spec.TermSpecs,
                        config.IncludeIntercept, config.MaximumExpandedColumns)
                    RegressionSelectionPolicy.CheckExpandedCandidateSize(complete.Count, startWidth)
                End If
                If config.UseLinearModelDesign Then
                    linear = LinearModelDesign.Expand(raw, keys, names, responses, frame.Columns(responseColumn).Name,
                        spec, config, levels, weights, omissions)
                    built = linear.Expanded
                ElseIf config.UsesGlmDesign Then
                    countDesign = GlmModelDesign.Expand(raw, keys, names, spec, config.IncludeIntercept, levels,
                        config,
                        If(weightColumn < 0, Nothing, frame.Columns(weightColumn).Name), weights,
                        If(offsetColumn < 0, Nothing, frame.Columns(offsetColumn).Name), offsets, omissions)
                    built = countDesign.Expanded
                ElseIf gee IsNot Nothing OrElse categoryModel OrElse omitReferenceWithoutIntercept Then
                    Dim factors = levels.ToDictionary(Function(level) "V" & level.SelectedColumn.ToString(CultureInfo.InvariantCulture), StringComparer.Ordinal)
                    If omitReferenceWithoutIntercept Then
                        For Each factor In factors
                            Dim term = spec.TermSpecs(RegressionDesignCore.MakeCategoricalEffectKey(factor.Key))
                            If fineGray Then
                                Dim explicitKey As String = Nothing
                                Dim reference = If(config.FineGrayReferences.TryGetValue(factor.Value.SelectedColumn - 1, explicitKey),
                                    factor.Value.Levels.FirstOrDefault(Function(level) level.Value.Key = explicitKey),
                                    factor.Value.Levels.OrderBy(Function(level) level.Code).FirstOrDefault())
                                If reference Is Nothing OrElse factor.Value.Levels.Count < 2 OrElse
                                   factor.Value.Levels.Select(Function(level) level.Value.Kind).Distinct().Count() <> 1 Then
                                    Add(issues, Nothing, "fine-gray.factor-levels", SpreadsheetValidationSeverity.Error,
                                        "Each factor needs at least two retained levels of one type and an observed reference.", "predictors")
                                Else
                                    term.ReferenceValue = reference.Code
                                    fineGrayLevels.Add(factor.Value.ColumnName, reference)
                                End If
                            ElseIf term.ReferenceValue.HasValue AndAlso Not factor.Value.Levels.Any(Function(level) level.Code = term.ReferenceValue.Value) Then
                                Add(issues, Nothing, If(cox IsNot Nothing, "cox.reference-unavailable", mixed.CodePrefix & ".reference-unavailable"), SpreadsheetValidationSeverity.Error,
                                    "The selected factor reference is absent among retained observations.", "options.formula")
                            End If
                        Next
                        If HasErrors(issues) Then Return Finish(Nothing, issues)
                    End If
                    LinearModelDesign.CheckExpansion(spec, config, factors,
                        omitExtraCategoricalReference:=omitReferenceWithoutIntercept)
                    Dim matrix(,) As Double = Nothing, labels() As String = Nothing
                    Dim columnEffects As List(Of String) = If(cox Is Nothing, Nothing, New List(Of String)())
                    If predictors.Count = 0 Then
                        ReDim matrix(complete.Count - 1, -1)
                        labels = Array.Empty(Of String)()
                    Else
                        RegressionDesignCore.BuildExpandedPredictorMatrix(raw, keys, spec.EffectItems, spec.TermSpecs,
                            If(omitReferenceWithoutIntercept, True,
                                If(categoryModel, thresholds OrElse config.IncludeIntercept, GeeWorkflowPolicy.OmitCategoricalReference)), matrix, labels, Nothing, columnEffects)
                    End If
                    If cox IsNot Nothing Then cox.ColumnEffects = columnEffects.ToArray()
                    built = New RegressionFormulaMatrixBuildResult With {
                        .ExpandedPredictorMatrix = matrix, .ExpandedPredictorNames = labels,
                        .RequiredRawPredictorNames = spec.RequiredRawVarKeys.Select(Function(key) names(keys.IndexOf(key))).ToArray()
                    }
                ElseIf Not Global.BESHStatNG.Core.RegressionFormulaDesignService.TryBuildExpandedPredictorMatrixFromFormula(
                    rawX:=raw, result:=built, errorMessage:=formulaError,
                    predictorNames:=names, formulaText:=config.FormulaText,
                    baseKeys:=keys, absoluteColumnLetters:=absoluteLetters,
                    allowRelativeColumnLetters:=config.AllowRelativeColumnLetters,
                    allowAbsoluteColumnLetters:=config.AllowAbsoluteColumnLetters,
                    allowQuotedVariableNames:=config.AllowQuotedVariableNames,
                    omitCategoricalReference:=config.IncludeIntercept) Then
                    Add(issues, Nothing, "model.design", SpreadsheetValidationSeverity.[Error],
                        If(formulaError, "Unable to expand formula."), "options.formula")
                    Return Finish(Nothing, issues)
                End If
            Catch ex As ArgumentException
                Add(issues, Nothing, "model.design", SpreadsheetValidationSeverity.[Error], ex.Message, "options.formula")
                Return Finish(Nothing, issues)
            End Try
            If built Is Nothing OrElse built.ExpandedPredictorMatrix Is Nothing OrElse
               built.ExpandedPredictorNames Is Nothing OrElse
               built.ExpandedPredictorMatrix.GetLength(0) <> complete.Count OrElse
               built.ExpandedPredictorNames.Length <> built.ExpandedPredictorMatrix.GetLength(1) Then
                Add(issues, Nothing, "model.design", SpreadsheetValidationSeverity.[Error],
                    "Core returned an incomplete design matrix or column schema.", "design")
                Return Finish(Nothing, issues)
            End If
            Dim expanded As Double(,) = built.ExpandedPredictorMatrix
            Dim n As Integer = complete.Count
            Dim width As Integer = expanded.GetLength(1) + If(config.IncludeIntercept, 1, 0)
            If (width < 1 AndAlso Not thresholds) OrElse width > config.MaximumExpandedColumns Then
                Add(issues, Nothing, "model.design-width", SpreadsheetValidationSeverity.[Error],
                    "Expanded design contains zero or too many columns.", "options.max-columns")
                Return Finish(Nothing, issues)
            End If
            Dim design(n - 1, width - 1) As Double
            Dim outputNames As New List(Of String)()
            If config.IncludeIntercept Then outputNames.Add("(Intercept)")
            outputNames.AddRange(built.ExpandedPredictorNames)
            For i As Integer = 0 To n - 1
                If config.IncludeIntercept Then design(i, 0) = 1.0R
                For j As Integer = 0 To expanded.GetLength(1) - 1
                    Dim value As Double = expanded(i, j)
                    If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then
                        Add(issues, Nothing, "model.nonfinite-design", SpreadsheetValidationSeverity.[Error],
                            "Expanded design contains non-finite values.", "design")
                        Return Finish(Nothing, issues)
                    End If
                    design(i, j + If(config.IncludeIntercept, 1, 0)) = value
                Next
            Next
            Dim rankDesign = design
            If config.UsesGlmDesign AndAlso weightColumn >= 0 Then
                rankDesign = DirectCast(design.Clone(), Double(,))
                For i As Integer = 0 To n - 1
                    If weights(i) <> 0.0R Then Continue For
                    For j As Integer = 0 To width - 1
                        rankDesign(i, j) = 0.0R
                    Next
                Next
            End If
            Dim rank As Integer
            Dim rankBasis As List(Of Double()) = Nothing
            If thresholds Then
                Dim locationDesign(n - 1, width) As Double
                For i As Integer = 0 To n - 1
                    locationDesign(i, 0) = 1.0R
                    For j As Integer = 0 To width - 1
                        locationDesign(i, j + 1) = design(i, j)
                    Next
                Next
                rank = EstimateRank(locationDesign, True) - 1
            Else
                rank = EstimateRank(rankDesign, config.UseLinearModelDesign OrElse config.UsesGlmDesign OrElse categoryModel OrElse omitReferenceWithoutIntercept, rankBasis)
            End If
            If rank < width Then
                Add(issues, Nothing, "model.rank-deficient", If(config.RejectRankDeficiency,
                    SpreadsheetValidationSeverity.[Error], SpreadsheetValidationSeverity.Warning),
                    "Design matrix has rank " & rank.ToString(CultureInfo.InvariantCulture) &
                    " of " & width.ToString(CultureInfo.InvariantCulture) & ".", "design")
                If HasErrors(issues) Then Return Finish(Nothing, issues)
            End If
            If config.BinomialGlmDesign AndAlso Not config.SelectionScope AndAlso n > width + If(config.IncludeIntercept, 0, 1) AndAlso
               (weightColumn < 0 OrElse Enumerable.Count(weights, Function(weight) weight > 0) > width) Then
                Dim separation = BinomialSeparation.Classify(design, responses.ToArray(), If(weightColumn >= 0, weights.ToArray(), Nothing), config.Cancellation)
                If separation = BinomialSeparationKind.Complete OrElse separation = BinomialSeparationKind.QuasiComplete Then
                    Dim isolated = FindIsolatedDesignRow(rankDesign, rankBasis, config.Cancellation)
                    Dim cell = If(isolated >= 0, frame.Cell(complete(isolated), responseColumn), Nothing)
                    Dim diagnosis = If(separation = BinomialSeparationKind.Complete, "Complete separation", "Quasi-complete separation")
                    Add(issues, cell, "binomial-glm.separation", SpreadsheetValidationSeverity.[Error],
                        diagnosis & ": a finite binomial maximum-likelihood estimate does not exist.", "design")
                    Return Finish(Nothing, issues)
                End If
            End If
            Dim rows As New List(Of SpreadsheetModelSourceRow)()
            For Each r As Integer In complete
                Dim cell As SpreadsheetFrameCell = frame.Cell(r, responseColumn)
                rows.Add(New SpreadsheetModelSourceRow(cell.SelectedRow, cell.WorksheetRow))
            Next
            Dim model As New SpreadsheetModelInput(frame.Columns(responseColumn).Name, responses.ToArray(), raw,
                design, outputNames, names, built.RequiredRawPredictorNames, rows, levels,
                config.FormulaText, spec.NormalizedFormulaText, config.IncludeIntercept, rank,
                frame.WorkbookId, frame.WorksheetId, frame.SelectionRevision)
            model.StepwiseKeys = keys.ToArray()
            model.CandidateScope = candidateScope
            If candidateScope IsNot Nothing Then model.SelectionColumnLimit = config.MaximumExpandedColumns
            model.LinearDesign = linear
            If weightingPredictors.Length > 0 Then
                Dim auxiliary(complete.Count - 1, weightingPredictors.Length - 1) As Double
                For r = 0 To complete.Count - 1
                    For j = 0 To weightingPredictors.Length - 1
                        auxiliary(r, j) = auxiliaryRows(r)(j)
                    Next
                Next
                model.LinearAuxiliary = auxiliary
                model.LinearAuxiliaryNames = weightingPredictors.Select(
                    Function(j) frame.Columns(j).Name & " [column " & frame.Cell(complete(0), j).WorksheetColumn & "]").ToArray()
            End If
            model.CountDesign = countDesign
            If fineGray Then
                model.FineGrayReferenceLevels = New Collections.ObjectModel.ReadOnlyDictionary(Of String, SpreadsheetModelCategoryLevel)(fineGrayLevels)
                model.PredictionDesign = New RegressionPredictionDesign(
                    RegressionEffectModel.FromProjection(spec.EffectItems, spec.TermSpecs, includeIntercept:=False),
                    keys, Nothing, True, config.IgnoreCategoryCase, False, spec.TermSpecs, requireNumericCells:=True)
            End If
            If config.UseLinearModelDesign OrElse config.UsesGlmDesign OrElse categoryModel OrElse gee IsNot Nothing Then
                model.PredictionDesign = New RegressionPredictionDesign(
                    RegressionEffectModel.FromProjection(spec.EffectItems, spec.TermSpecs, config.IncludeIntercept),
                    keys, If(offsetColumn < 0, Nothing, frame.Columns(offsetColumn).Name),
                    config.UseLinearModelDesign OrElse thresholds OrElse config.IncludeIntercept OrElse
                        (gee IsNot Nothing AndAlso GeeWorkflowPolicy.OmitCategoricalReference),
                    config.IgnoreCategoryCase, config.UseLinearModelDesign,
                    If(config.BinomialGlmDesign, countDesign.BinomialTermSpecs, Nothing))
            End If
            If categoryModel Then
                Dim ids = rows.Select(Function(row) If(row.WorksheetRow > 0, row.WorksheetRow, row.SelectedRow)).ToArray()
                model.CategoricalLogitDesign = New CategoricalLogitDesign(responseCategories,
                    RegressionEffectModel.FromProjection(spec.EffectItems, spec.TermSpecs, config.IncludeIntercept),
                    If(offsetColumn < 0, Nothing, New RegressionVector(frame.Columns(offsetColumn).Name, offsets.ToArray(), ids)),
                    If(weightColumn < 0, Nothing, New RegressionVector(frame.Columns(weightColumn).Name, weights.ToArray(), ids)), omissions)
            End If
            If gee IsNot Nothing Then
                Dim ids = rows.Select(Function(row) If(row.WorksheetRow > 0, row.WorksheetRow, row.SelectedRow)).ToArray()
                model.GeeDesign = New GeeRangeDesign(
                    RegressionEffectModel.FromProjection(spec.EffectItems, spec.TermSpecs, config.IncludeIntercept),
                    New GeeClusterVector(frame.Columns(gee.Cluster).Name, clusters.ToArray(), ids),
                    If(gee.Visit < 0, Nothing, New RegressionVector(frame.Columns(gee.Visit).Name, visits.ToArray(), ids)),
                    If(offsetColumn < 0, Nothing, New RegressionVector(frame.Columns(offsetColumn).Name, offsets.ToArray(), ids)),
                    If(weightColumn < 0, Nothing, New RegressionVector(frame.Columns(weightColumn).Name, weights.ToArray(), ids)),
                    originalAdmitted, excludedZero.ToArray(), omissions.AsReadOnly())
            End If
            If cox IsNot Nothing Then
                cox.Capture(model, frame.Columns(cox.Status).Name,
                    If(cox.Stratum < 0, Nothing, frame.Columns(cox.Stratum).Name),
                    eventCodes, strata, omissions, spec, keys)
            End If
            If mixed IsNot Nothing Then
                mixed.Capture(frame.Columns(mixed.Subject).Name, If(mixed.Visit < 0, Nothing, frame.Columns(mixed.Visit).Name),
                    clusters, visits, omissions, spec, keys, predictors)
            End If
            Return Finish(model, issues)
        End Function

        Private Shared Function Reorder(Of T)(values As List(Of T), order As Integer()) As List(Of T)
            Return order.Select(Function(i) values(i)).ToList()
        End Function

        Private Shared Function MissingField(cell As SpreadsheetFrameCell, name As String, mixed As MixedModelRangeRoles) As String
            If mixed IsNot Nothing AndAlso mixed.IsLmm AndAlso cell.Kind = SpreadsheetCellKind.CellError Then
                Return name & " (" & If(String.IsNullOrEmpty(cell.NativeErrorCode), "worksheet error", cell.NativeErrorCode) & ")"
            End If
            Return name
        End Function

        Private Shared Sub ReadNumeric(cell As SpreadsheetFrameCell, policy As SpreadsheetCellPolicyOptions,
                                      issues As List(Of SpreadsheetValidationIssue), path As String,
                                      ByRef value As Double, ByRef missing As Boolean, ByRef invalid As Boolean)
            Dim eval As SpreadsheetCellEvaluation
            Try
                eval = SpreadsheetCellValuePolicy.Evaluate(cell.ToCellValue(), policy)
            Catch ex As ArgumentException
                Add(issues, cell, "model.invalid-value", SpreadsheetValidationSeverity.[Error], ex.Message, path)
                invalid = True
                Return
            End Try
            If eval.IsError AndAlso policy.Errors = SpreadsheetErrorPolicy.Reject Then
                Add(issues, cell, "model.cell-error", SpreadsheetValidationSeverity.[Error], "Error cell cannot be a model value.", path)
                invalid = True
            ElseIf eval.IsMissing Then
                missing = True
            ElseIf Not eval.HasNumericValue Then
                Add(issues, cell, "model.not-numeric", SpreadsheetValidationSeverity.[Error], "A numeric cell is required.", path)
                invalid = True
            Else
                value = eval.NumericValue
            End If
        End Sub

        Private Shared Function ReadCategory(cell As SpreadsheetFrameCell, policy As SpreadsheetCellPolicyOptions,
                                             ignoreCase As Boolean, issues As List(Of SpreadsheetValidationIssue),
                                             ByRef missing As Boolean, ByRef invalid As Boolean,
                                             Optional path As String = "predictors") As SpreadsheetCategoryValue
            Dim eval As SpreadsheetCellEvaluation
            Try
                eval = SpreadsheetCellValuePolicy.Evaluate(cell.ToCellValue(), policy)
            Catch ex As ArgumentException
                Add(issues, cell, "model.invalid-value", SpreadsheetValidationSeverity.[Error], ex.Message, path)
                invalid = True
                Return Nothing
            End Try
            If eval.IsError AndAlso policy.Errors = SpreadsheetErrorPolicy.Reject Then
                Add(issues, cell, "model.cell-error", SpreadsheetValidationSeverity.[Error], "Error cell cannot be a category.", path)
                invalid = True
                Return Nothing
            End If
            If eval.IsMissing Then
                missing = True
                Return Nothing
            End If
            Try
                Return New SpreadsheetCategoryValue(cell.ToCellValue(), ignoreCase)
            Catch ex As ArgumentException
                Add(issues, cell, "model.category-invalid", SpreadsheetValidationSeverity.[Error], ex.Message, path)
                invalid = True
                Return Nothing
            End Try
        End Function

        ''' <summary>Reorthogonalized MGS for preflight rank diagnostics, not a model fit.</summary>
        Friend Shared Function EstimateRank(design As Double(,), scaleColumns As Boolean,
                                             Optional ByRef basis As List(Of Double()) = Nothing) As Integer
            Dim n As Integer = design.GetLength(0)
            Dim p As Integer = design.GetLength(1)
            If scaleColumns Then
                design = DirectCast(design.Clone(), Double(,))
                For c As Integer = 0 To p - 1
                    Dim scale As Double = 0
                    For r As Integer = 0 To n - 1
                        scale = Math.Max(scale, Math.Abs(design(r, c)))
                    Next
                    If scale = 0 Then Continue For
                    For r As Integer = 0 To n - 1
                        design(r, c) /= scale
                    Next
                Next
            End If
            Dim maxNorm As Double = 0.0R
            For c As Integer = 0 To p - 1
                Dim ss As Double = 0.0R
                For r As Integer = 0 To n - 1
                    ss += design(r, c) * design(r, c)
                Next
                maxNorm = Math.Max(maxNorm, Math.Sqrt(ss))
            Next
            Dim tolerance As Double = maxNorm * If(scaleColumns, 0.0000000000001R, 0.0000000001R)
            Dim vectors As New List(Of Double())()
            For c As Integer = 0 To p - 1
                Dim v(n - 1) As Double
                For r As Integer = 0 To n - 1
                    v(r) = design(r, c)
                Next
                For pass As Integer = 1 To 2
                    For Each q As Double() In vectors
                        Dim dot As Double = 0.0R
                        For r As Integer = 0 To n - 1
                            dot += v(r) * q(r)
                        Next
                        For r As Integer = 0 To n - 1
                            v(r) -= dot * q(r)
                        Next
                    Next
                Next
                Dim sum As Double = 0.0R
                For Each number As Double In v
                    sum += number * number
                Next
                Dim norm As Double = Math.Sqrt(sum)
                If norm > tolerance Then
                    For r As Integer = 0 To n - 1
                        v(r) /= norm
                    Next
                    vectors.Add(v)
                End If
            Next
            basis = vectors
            Return vectors.Count
        End Function

        ' If deleting a positive-weight row destroys design rank, some linear predictor
        ' direction changes only its binary outcome's likelihood. Check the strongest
        ' candidates identified by the existing rank basis without an unbounded deletion scan.
        Private Shared Function FindIsolatedDesignRow(design As Double(,), basis As List(Of Double()),
                                                      token As Threading.CancellationToken) As Integer
            Const maximumChecks As Integer = 8
            Const nearUnitLeverage As Double = 0.9999999999R
            Dim candidates As New List(Of (Row As Integer, Leverage As Double))
            For row As Integer = 0 To design.GetLength(0) - 1
                token.ThrowIfCancellationRequested()
                Dim leverage = 0.0R
                For Each column In basis
                    leverage += column(row) * column(row)
                Next
                If leverage >= nearUnitLeverage Then candidates.Add((row, leverage))
            Next
            If candidates.Count = 0 Then Return -1

            Dim deletion = DirectCast(design.Clone(), Double(,))
            For Each candidate In candidates.OrderByDescending(Function(item) item.Leverage).Take(maximumChecks)
                token.ThrowIfCancellationRequested()
                For col As Integer = 0 To design.GetLength(1) - 1
                    deletion(candidate.Row, col) = 0.0R
                Next
                If EstimateRank(deletion, True) < basis.Count Then Return candidate.Row
                For col As Integer = 0 To design.GetLength(1) - 1
                    deletion(candidate.Row, col) = design(candidate.Row, col)
                Next
            Next
            Return -1
        End Function

        Private Shared Sub Add(issues As List(Of SpreadsheetValidationIssue), cell As SpreadsheetFrameCell,
                               code As String, severity As SpreadsheetValidationSeverity,
                               message As String, path As String)
            issues.Add(New SpreadsheetValidationIssue(code, severity, message, path,
                If(cell Is Nothing, 0, cell.SelectedRow), If(cell Is Nothing, 0, cell.SelectedColumn),
                If(cell Is Nothing, 0, cell.WorksheetRow), If(cell Is Nothing, 0, cell.WorksheetColumn)))
        End Sub
        Private Shared Function HasErrors(issues As List(Of SpreadsheetValidationIssue)) As Boolean
            Return issues.Any(Function(issue) issue.Severity = SpreadsheetValidationSeverity.[Error])
        End Function
        Private Shared Function Finish(data As SpreadsheetModelInput, issues As List(Of SpreadsheetValidationIssue)) As SpreadsheetTypedParseResult(Of SpreadsheetModelInput)
            Return New SpreadsheetTypedParseResult(Of SpreadsheetModelInput)(data, New SpreadsheetValidationReport(issues))
        End Function
    End Class
