Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.CausalInference

''' <summary>Worksheet roles use zero-based column offsets. An unused optional role is -1.</summary>
Public NotInheritable Class PsmAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Property Header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required
    Public Property TreatmentColumn As Integer
    Public Property TreatedText As String = ""
    Public Property ReverseTreatment As Boolean
    Public Property Covariates As Integer()
    Public Property CategoricalCovariates As Integer() = Array.Empty(Of Integer)()
    Public Property OutcomeColumn As Integer = -1
    Public Property ScoreColumn As Integer = -1
    Public Property IdColumn As Integer = -1
    Public Property ExactColumns As Integer() = Array.Empty(Of Integer)()
    Public Property ScoreMethod As PsmScoreMethod = PsmScoreMethod.LogisticRegression
    Public Property SuppliedProbabilityArm As PsmSuppliedProbabilityArm
    Public Property CategoryReferences As PsmCategoryReference()
    Public Property AdditionalTerms As PsmModelTerm()
    Public Property IncludeDesignMatrix As Boolean
    Public Property RefitAfterTrimming As Boolean
    Public Property Method As PsmBackendRunMethod = PsmBackendRunMethod.StandardNearestNeighbor
    Public Property Estimand As PsmEstimand = PsmEstimand.ATT
    Public Property Distance As PsmDistanceMetric = PsmDistanceMetric.PropensityScore
    Public Property Order As PsmMatchingOrder = PsmMatchingOrder.PropensityDescending
    Public Property Ratio As Integer = PsmSelectionDefaults.MatchingRatio
    Public Property Replacement As Boolean
    Public Property Seed As Integer = 12345
    Public Property CaliperScale As PsmCaliperScale = PsmCaliperScale.None
    Public Property Caliper As Double?
    Public Property CommonSupport As PsmCommonSupportMode = PsmCommonSupportMode.None
    Public Property LowerTrim As Double = PsmSelectionDefaults.LowerTrim
    Public Property UpperTrim As Double = PsmSelectionDefaults.UpperTrim
    Public Property Strata As Integer = PsmSelectionDefaults.Strata
    Public Property CemBins As Integer = PsmSelectionDefaults.CemBins
    Public Property Normalize As Boolean = True
    Public Property IncludeOverlap As Boolean = True
    Public Property OverlapBins As Integer = PsmSelectionDefaults.OverlapBins
    Public Property IncludeBalance As Boolean = True
    Public Property IncludeLovePlot As Boolean = True
    Public Property IncludeWeightDiagnostics As Boolean = True
    Public Property IncludeAipw As Boolean = True
    Public Property IncludeSensitivity As Boolean
    Public Property MaxGamma As Double = 3.0R
    Public Property GammaStep As Double = 0.1R
    Public Property SensitivityAlternative As PsmSensitivityAlternative = PsmSensitivityAlternative.TwoSided
    Public Property BootstrapReplicates As Integer
    Public Property BootstrapSeed As Integer = 12345
    Public Property SmdThreshold As Double = PsmSelectionDefaults.SmdThreshold
    Public Property ExtremeWeightCutoff As Double = PsmSelectionDefaults.ExtremeWeightCutoff
    Public Property Intercept As Boolean = True
    Public Property Standardize As Boolean = True
    Public Property MaxIterations As Integer = PsmSelectionDefaults.MaximumIterations
    Public Property Tolerance As Double = PsmSelectionDefaults.LogisticTolerance
    Public Property Ridge As Double = PsmSelectionDefaults.LogisticRidgePenalty
    Public Property Culture As String = "en"

    Friend Function Text(english As String, slovak As String) As String
        Return If(String.Equals(Culture, "sk", StringComparison.OrdinalIgnoreCase), slovak, english)
    End Function

    Friend Function FitOptions() As PsmComprehensiveFitOptions
        Dim selected As New PsmOptions With {.ScoreMethod = ScoreMethod, .Estimand = Estimand,
            .DistanceMetric = Distance, .MatchingOrder = Order, .MatchingRatio = Ratio, .WithReplacement = Replacement,
            .RandomSeed = Seed, .IncludeIntercept = Intercept, .StandardizeCovariates = Standardize,
            .RequireFullScoreRank = True, .RefitAfterTrimming = RefitAfterTrimming,
            .LogisticMaxIterations = MaxIterations, .LogisticTolerance = Tolerance, .LogisticRidgePenalty = Ridge,
            .CaliperScale = CaliperScale, .Caliper = Caliper.GetValueOrDefault(Double.NaN),
            .CommonSupport = CommonSupport, .TrimPropensityLower = LowerTrim, .TrimPropensityUpper = UpperTrim,
            .SubclassificationStrata = Strata, .NormalizeWeightsToSampleSize = Normalize, .BalanceSmdThreshold = SmdThreshold}
        Return New PsmRequestSelection(New PsmComprehensiveFitOptions With {
            .RunMethod = Method, .StandardOptions = selected,
            .CoarseningSpec = If(Method = PsmBackendRunMethod.CoarsenedExactMatching, PsmRequestSelection.CreateCemSpec(CemBins, selected), Nothing),
            .IncludeDoublyRobustEstimate = IncludeAipw, .IncludeOverlapDiagnostics = False, .OverlapBinCount = OverlapBins,
            .IncludeWeightDiagnostics = False, .IncludeLovePlotRows = False}).CreateEffectiveOptions()
    End Function
End Class

Public NotInheritable Partial Class PsmApplicationService
    Private Const MaxCellIssues As Integer = 32

    Private Sub New()
    End Sub

    Private NotInheritable Class Prepared
        Public ReadOnly Issues As New List(Of SpreadsheetValidationIssue)
        Public ReadOnly Rows As New List(Of Integer)
        Public ReadOnly Omitted As New List(Of (Row As Integer, Column As Integer, Reason As String))
        Public ReadOnly References As New List(Of (Variable As String, Reference As Object))
        Public ReadOnly Roles As New List(Of (Role As String, Column As Integer, Header As Object))
        Public ReadOnly ExactLabels As New List(Of String)
        Public ReadOnly ExactKeys As New List(Of String)
        Public Property Data As PsmInputData
        Public Property OriginalTreatment As Double()
        Public Property SuppliedProbabilities As Double()
        Public Property Fit As PsmComprehensiveFitOptions
        Public Property Axis As PsmAlignedInputAxis
    End Class

    Public Shared Function Validate(input As SpreadsheetRangeData, options As PsmAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        Return New SpreadsheetValidationReport(Prepare(input, If(options, New PsmAnalysisOptions()), cancellation).Issues)
    End Function

    Public Shared Function Run(input As SpreadsheetRangeData, options As PsmAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing,
                               Optional fitProgress As Action(Of Integer) = Nothing) As OutputDocument
        Dim selected = If(options, New PsmAnalysisOptions())
        Dim request = Prepare(input, selected, cancellation)
        RefuseIssues(request.Issues)
        cancellation.ThrowIfCancellationRequested()
        Dim fit As PsmComprehensiveResult
        Try
            fit = PsmComprehensiveBackend.Fit(request.Data, request.Fit, cancellation)
        Catch ex As PsmEligibilityException
            Throw Refusal(ex.Code, EligibilityMessage(selected, ex), "options.matching")
        Catch ex As PsmScoreDesignException
            Throw Refusal("model-rank", selected.Text(ex.Message, "Model skóre obsahuje závislé členy alebo nemá dostatok údajov. Odstráňte nadbytočné členy alebo upravte výber."), "options.terms")
        Catch ex As ArgumentException
            Throw Refusal("fit", selected.Text(ex.Message, "Výpočet nie je možný. Skontrolujte rozsah, obe skupiny a obmedzenia párovania."), "options")
        Catch ex As InvalidOperationException
            Throw Refusal("fit", selected.Text(ex.Message, "Výpočet zlyhal. Skontrolujte rozsah a premenné modelu."), "options")
        End Try
        cancellation.ThrowIfCancellationRequested()
        Dim score = fit.Result.ScoreModel
        If Not score.Converged OrElse score.SeparationDetected Then
            Throw Refusal("model-qualification", selected.Text("The propensity model did not converge or detected separation. Revise the covariates or supply independently fitted scores.",
                "Model skóre nekonvergoval alebo zistil separáciu. Upravte kovariáty alebo zadajte skóre vypočítané nezávisle."), "options.score")
        End If
        If PsmMethodCapabilities.UsesMatchingControls(fit.RunMethod) AndAlso fit.Result.Matches.Count = 0 Then
            Throw Refusal("no-matches", selected.Text("No eligible pairs remain. Check treatment groups, exact restrictions and matching settings.",
                "Nezostali žiadne prípustné páry. Skontrolujte skupiny, obmedzenia presnej zhody a nastavenia párovania."), "options.matching")
        End If
        If fit.RunMethod = PsmBackendRunMethod.StandardSubclassification AndAlso
            Not fit.Result.Subclasses.Any(Function(s) s.TreatedN > 0 AndAlso s.ControlN > 0) Then
            Throw Refusal("no-strata", selected.Text("No subclass contains both treatment groups. Review the subclass count or score distribution.",
                "Žiadna podtrieda neobsahuje obe skupiny. Skontrolujte počet podtried alebo rozdelenie skóre."), "options.strata")
        End If
        If fit.RunMethod = PsmBackendRunMethod.WeightingOnly OrElse fit.RunMethod = PsmBackendRunMethod.CoarsenedExactMatching Then
            Dim presentArms = fit.Result.Observations.Where(Function(row) fit.Result.BalancingWeights(row.RowIndex) > 0).Select(Function(row) row.Treated).Distinct().Count()
            If presentArms <> 2 Then
                Throw Refusal("no-weighted-arms", selected.Text("Positive design weights are required in both treatment groups.",
                    "Kladné váhy dizajnu sú potrebné v oboch skupinách."), "options.matching")
            End If
        End If
        Return Report(input, selected, request, fit, fit.FinalDesign, cancellation, fitProgress)
    End Function

    Private Shared Function Prepare(input As SpreadsheetRangeData, options As PsmAnalysisOptions, token As CancellationToken) As Prepared
        token.ThrowIfCancellationRequested()
        Dim result As New Prepared
        If input Is Nothing OrElse Not CorrespondenceApplicationService.TryCaptureCoordinates(input) OrElse
            input.StartRow < 1 OrElse input.StartColumn < 1 Then
            Issue(result, "source", options.Text("Select one complete worksheet rectangle.", "Vyberte jeden úplný rozsah buniek."), "range")
            Return result
        End If
        If options.Header <> SpreadsheetHeaderMode.Required AndAlso options.Header <> SpreadsheetHeaderMode.None Then
            Issue(result, "heading", options.Text("Choose whether the range has headings.", "Vyberte, či rozsah obsahuje záhlavia."), "options.header")
            Return result
        End If
        Dim supplied = options.ScoreMethod = PsmScoreMethod.Supplied
        Dim categorical = If(options.CategoricalCovariates, Array.Empty(Of Integer)())
        Dim exact = If(options.ExactColumns, Array.Empty(Of Integer)())
        Dim score = If(supplied, options.ScoreColumn, -1)
        Dim fixedRoles = {options.TreatmentColumn, options.OutcomeColumn, options.IdColumn, score}.Where(Function(i) i >= 0).ToArray()
        Dim covariates = If(options.Covariates, Enumerable.Range(0, input.ColumnCount).Except(fixedRoles.Concat(exact)).ToArray())
        Dim roles = fixedRoles.Concat(covariates).Concat(exact).Distinct().ToArray()
        If options.TreatmentColumn < 0 OrElse (supplied AndAlso score < 0) OrElse
            options.OutcomeColumn < -1 OrElse options.IdColumn < -1 OrElse
            covariates.Length = 0 OrElse roles.Any(Function(i) i < 0 OrElse i >= input.ColumnCount) OrElse
            fixedRoles.Length <> fixedRoles.Distinct().Count() OrElse fixedRoles.Intersect(covariates.Concat(exact)).Any() OrElse
            covariates.Distinct().Count() <> covariates.Length OrElse exact.Distinct().Count() <> exact.Length OrElse
            categorical.Except(covariates).Any() OrElse categorical.Distinct().Count() <> categorical.Length Then
            Issue(result, "columns", options.Text("Check role positions and duplicates. Categorical columns must also be covariates.",
                "Skontrolujte pozície a opakovania stĺpcov rolí. Kategorické stĺpce musia byť aj kovariátmi."), "options.columns")
            Return result
        End If
        If Not [Enum].IsDefined(GetType(PsmScoreMethod), options.ScoreMethod) OrElse
            Not [Enum].IsDefined(GetType(PsmSuppliedProbabilityArm), options.SuppliedProbabilityArm) OrElse
            Not [Enum].IsDefined(GetType(PsmDistanceMetric), options.Distance) OrElse
            Not [Enum].IsDefined(GetType(PsmMatchingOrder), options.Order) OrElse
            Not [Enum].IsDefined(GetType(PsmBackendRunMethod), options.Method) OrElse
            Not [Enum].IsDefined(GetType(PsmCaliperScale), options.CaliperScale) OrElse
            Not [Enum].IsDefined(GetType(PsmCommonSupportMode), options.CommonSupport) OrElse
            Not Finite(options.Tolerance) OrElse Not Finite(options.Ridge) OrElse Not Finite(options.LowerTrim) OrElse
            Not Finite(options.UpperTrim) OrElse (options.Caliper.HasValue AndAlso Not Finite(options.Caliper.Value)) Then
            Issue(result, "settings", options.Text("Review the matching and model settings.", "Skontrolujte nastavenia párovania a modelu."), "options")
            Return result
        End If
        Dim intent As New PsmControlIntent(options.Method, options.Estimand, options.ScoreMethod)
        If Not PsmMethodCapabilities.SupportsEstimand(options.Method, options.Estimand) OrElse
            (intent.OptimalPair AndAlso (options.Ratio <> 1 OrElse options.Replacement)) OrElse
            (Not intent.Matching AndAlso options.CaliperScale <> PsmCaliperScale.None) OrElse
            (exact.Length > 0 AndAlso options.Method = PsmBackendRunMethod.WeightingOnly) Then
            Issue(result, "design-restriction", options.Text(
                "Check the selected estimand, caliper and exact groups. Exact groups require pair matching, subclassification or CEM.",
                "Skontrolujte cieľový efekt, toleranciu a presné skupiny. Presné skupiny vyžadujú párovanie, podtriedy alebo CEM."), "options.method")
            Return result
        End If
        If options.RefitAfterTrimming AndAlso (supplied OrElse (options.LowerTrim = 0.0R AndAlso options.UpperTrim = 1.0R)) Then
            Issue(result, "refit-settings", options.Text("Refitting requires estimated scores and non-default trimming limits.",
                "Opätovný odhad vyžaduje odhadované skóre a zmenené hranice orezania."), "options.refit")
            Return result
        End If
        If (options.IncludeOverlap AndAlso (options.OverlapBins < 2 OrElse options.OverlapBins > 1000)) OrElse
            (intent.Subclassification AndAlso options.Strata > 1000) OrElse (intent.Cem AndAlso options.CemBins > 1000) Then
            Issue(result, "bin-count", options.Text("Choose between 2 and 1,000 bins or subclasses.", "Zvoľte 2 až 1 000 intervalov alebo podtried."), "options.bins")
            Return result
        End If
        If Not ValidateInference(options, result, intent) Then Return result
        Try
            result.Fit = options.FitOptions()
            PsmMethodCapabilities.ValidateFitOptions(result.Fit)
        Catch ex As ArgumentException
            Issue(result, "settings", options.Text(ex.Message, "Skontrolujte metódu, cieľový efekt a číselné nastavenia."), "options")
            Return result
        End Try

        Dim parsed = RectangularCategoricalParsers.ParseDataFrame(input, New SpreadsheetDataFrameParseOptions With {
            .Header = options.Header, .RejectDuplicateNames = False}, token)
        If Not parsed.Success Then
            result.Issues.AddRange(parsed.Validation.Issues)
            Return result
        End If
        Dim frame = parsed.Data
        AddRole(result, frame, options, options.TreatmentColumn, "Treatment", "Liečba")
        For Each column In covariates
            AddRole(result, frame, options, column, If(categorical.Contains(column), "Categorical covariate", "Covariate"),
                If(categorical.Contains(column), "Kategorická kovariáta", "Kovariáta"))
        Next
        AddRole(result, frame, options, options.OutcomeColumn, "Outcome", "Výsledok")
        AddRole(result, frame, options, score, "Supplied score", "Zadané skóre")
        AddRole(result, frame, options, options.IdColumn, "Subject label", "Označenie subjektu")
        For Each column In exact
            AddRole(result, frame, options, column, "Exact restriction", "Presné obmedzenie")
        Next
        Dim numeric = New HashSet(Of Integer)(covariates.Except(categorical))
        If score >= 0 Then numeric.Add(score)
        If options.OutcomeColumn >= 0 Then numeric.Add(options.OutcomeColumn)
        Dim inputTreatment As New List(Of SpreadsheetFrameCell)
        Dim retained As New List(Of IReadOnlyList(Of SpreadsheetFrameCell))
        For Each row In frame.Rows
            token.ThrowIfCancellationRequested()
            Dim missing As SpreadsheetFrameCell = Nothing
            For Each c In roles
                Dim cell = row(c)
                If cell.Kind = SpreadsheetCellKind.Blank OrElse
                    (cell.Kind = SpreadsheetCellKind.Text AndAlso cell.TextValue.Length = 0) Then
                    If missing Is Nothing Then missing = cell
                ElseIf cell.Kind = SpreadsheetCellKind.CellError Then
                    Issue(result, "native-error", options.Text("Correct the worksheet error.", "Opravte chybu v bunke.") & " " & cell.NativeErrorCode, "range", cell)
                ElseIf numeric.Contains(c) AndAlso cell.Kind <> SpreadsheetCellKind.Number Then
                    Issue(result, "numeric", options.Text("Enter a finite numeric value in this column.", "Do tohto stĺpca zadajte konečné číslo."), "range", cell)
                ElseIf c = score AndAlso (cell.NumberValue <= 0.0R OrElse cell.NumberValue >= 1.0R) Then
                    Issue(result, "score-range", options.Text("Supplied scores must be strictly between 0 and 1.", "Zadané skóre musí byť striktne medzi 0 a 1."), "options.score", cell)
                End If
            Next
            If result.Issues.Count >= MaxCellIssues Then Exit For
            If missing IsNot Nothing Then
                result.Omitted.Add((missing.WorksheetRow, missing.WorksheetColumn, options.Text("Missing selected value", "Chýbajúca vybraná hodnota")))
                Continue For
            End If
            Dim t = row(options.TreatmentColumn)
            retained.Add(row)
            inputTreatment.Add(t)
            result.Rows.Add(t.WorksheetRow)
            If exact.Length > 0 AndAlso result.Issues.Count = 0 Then
                Dim group = PsmExactGroup.FromCells(exact.Select(Function(column) ExactCellValue(row(column))).ToArray())
                result.ExactLabels.Add(group.Label)
                result.ExactKeys.Add(group.Key)
            End If
        Next
        If result.Issues.Count > 0 Then Return result
        Dim treatment = CodeTreatment(inputTreatment, options, result)
        If result.Issues.Count > 0 Then Return result
        result.OriginalTreatment = If(options.ReverseTreatment, treatment.Select(Function(value) 1.0R - value).ToArray(), treatment)
        If score >= 0 Then result.SuppliedProbabilities = retained.Select(Function(row) row(score).NumberValue).ToArray()
        Dim treated = treatment.Count(Function(value) value = 1.0R)
        Dim controls = treatment.Length - treated
        If CLng(options.BootstrapReplicates) * treatment.Length > PsmBootstrapRunner.MaximumRowDraws Then
            Issue(result, "bootstrap-work", options.Text("Reduce the bootstrap count or select a smaller complete cohort.",
                "Znížte počet bootstrap opakovaní alebo vyberte menšiu úplnú skupinu."), "options.bootstrap")
            Return result
        End If
        Const MaximumPairSearch As Long = 10000000L
        Const MaximumOptimalCost As Long = 1000000L
        If (intent.NearestNeighbor AndAlso CLng(treated) * controls > MaximumPairSearch) OrElse
            (intent.OptimalPair AndAlso CLng(treated) * controls > MaximumOptimalCost) Then
            Issue(result, "work-limit", options.Text("The potential pair search exceeds the pane's work limit. Select a smaller complete cohort.",
                "Počet možných dvojíc prekračuje limit výpočtu panela. Vyberte menšiu úplnú skupinu."), "range")
            Return result
        End If
        Dim names = covariates.Select(Function(c) frame.Columns(c).Name).ToArray()
        If CLng(retained.Count) * covariates.Length > MaximumDesignPositions Then
            ExpandedLimit(options, result)
            Return result
        End If
        If intent.Subclassification AndAlso (CLng(options.Strata) * retained.Count > 10000000L OrElse
            CLng(options.Strata) * result.ExactKeys.Distinct(StringComparer.Ordinal).Count() > 100000L) Then
            Issue(result, "work-limit", options.Text("Choose fewer subclasses or exact groups.",
                "Vyberte menej podtried alebo skupín presného párovania."), "options.strata")
            Return result
        End If
        Dim raw(retained.Count - 1, covariates.Length - 1) As Double
        Dim expandedNames As String() = Nothing
        Dim expanded As Double(,) = Nothing
        BuildCovariates(options, retained, covariates, categorical, names, raw, expanded, expandedNames, result, token)
        If result.Issues.Count > 0 Then Return result
        If intent.Matching AndAlso (options.Distance = PsmDistanceMetric.Mahalanobis OrElse
            options.Distance = PsmDistanceMetric.MahalanobisWithinPropensityCaliper) Then
            Dim dimension = expandedNames.LongLength
            If dimension * dimension * dimension > 100000000L OrElse CLng(treated) * controls * dimension * dimension > 50000000L Then
                Issue(result, "distance-work", options.Text("Reduce the expanded predictor count or cohort size for Mahalanobis matching.",
                    "Pre Mahalanobisovo párovanie znížte počet rozšírených prediktorov alebo veľkosť skupiny."), "options.distance")
                Return result
            End If
        End If
        result.Data = New PsmInputData With {
            .Treatment = treatment, .Covariates = expanded, .CovariateNames = expandedNames,
            .Outcome = If(options.OutcomeColumn < 0, Nothing, retained.Select(Function(row) row(options.OutcomeColumn).NumberValue).ToArray()),
            .SuppliedPropensityScores = If(result.SuppliedProbabilities IsNot Nothing AndAlso options.ReverseTreatment AndAlso
                options.SuppliedProbabilityArm = PsmSuppliedProbabilityArm.OriginalTreated,
                result.SuppliedProbabilities.Select(Function(value) 1.0R - value).ToArray(), result.SuppliedProbabilities),
            .Ids = If(options.IdColumn < 0, result.Rows.Select(Function(r) r.ToString(CultureInfo.InvariantCulture)).ToArray(),
                retained.Select(Function(row) CellLabel(row(options.IdColumn))).ToArray()),
            .ExactGroupLabels = If(exact.Length = 0, Nothing, result.ExactLabels.ToArray()),
            .ExactGroupKeys = If(exact.Length = 0, Nothing, result.ExactKeys.ToArray())}
        result.Axis = New PsmAlignedInputAxis(result.Data, result.Rows.ToArray(), names, names, result.Omitted.Count)
        Return result
    End Function

    Private Shared Function EligibilityMessage(selected As PsmAnalysisOptions, failure As PsmEligibilityException) As String
        Dim slovak As String
        Select Case failure.Code
            Case "refit-no-arms"
                slovak = "Pred opätovným odhadom musia po orezaní a spoločnej podpore zostať obe skupiny."
            Case "refit-design"
                slovak = "Po orezaní chýba úroveň alebo sú členy modelu závislé. Upravte orezanie alebo model."
            Case "refit-failed"
                slovak = "Opätovný odhad nekonvergoval alebo zistil separáciu. Upravte orezanie alebo model."
            Case "initial-score"
                slovak = "Počiatočný odhad skóre nespĺňa podmienky na orezanie a opätovný odhad."
            Case Else
                slovak = "Váženie nepodporuje presné skupiny. Zvoľte podtriedy alebo CEM."
        End Select
        Return selected.Text(failure.Message, slovak)
    End Function

    Private Shared Sub AddRole(result As Prepared, frame As SpreadsheetRectangularDataFrameInput, options As PsmAnalysisOptions,
                               column As Integer, english As String, slovak As String)
        If column < 0 Then Return
        result.Roles.Add((options.Text(english, slovak), frame.Columns(column).WorksheetColumn, frame.Columns(column).Name))
    End Sub

    Private Shared Function CodeTreatment(cells As List(Of SpreadsheetFrameCell), options As PsmAnalysisOptions,
                                          result As Prepared) As Double()
        Dim values(cells.Count - 1) As Double
        Dim textMode = Not String.IsNullOrEmpty(options.TreatedText)
        Dim kind = If(cells.Count = 0, SpreadsheetCellKind.Blank, cells(0).Kind)
        For i = 0 To cells.Count - 1
            Dim cell = cells(i)
            If textMode AndAlso cell.Kind = SpreadsheetCellKind.Text Then
                values(i) = If(String.Equals(cell.TextValue, options.TreatedText, StringComparison.Ordinal), 1.0R, 0.0R)
            ElseIf Not textMode AndAlso kind = SpreadsheetCellKind.Number AndAlso cell.Kind = kind AndAlso
                (cell.NumberValue = 0.0R OrElse cell.NumberValue = 1.0R) Then
                values(i) = cell.NumberValue
            ElseIf Not textMode AndAlso kind = SpreadsheetCellKind.Bool AndAlso cell.Kind = kind Then
                values(i) = If(cell.BooleanValue, 1.0R, 0.0R)
            Else
                Issue(result, "treatment", options.Text("Use one treatment type: 0/1, TRUE/FALSE, or text with an exact treated label.",
                    "Použite jeden typ liečby: 0/1, logické hodnoty alebo text s presným označením liečenej skupiny."), "options.treatment", cell)
            End If
            If options.ReverseTreatment Then values(i) = 1.0R - values(i)
        Next
        If result.Issues.Count = 0 AndAlso (Not values.Contains(0.0R) OrElse Not values.Contains(1.0R) OrElse
            (textMode AndAlso cells.Select(Function(c) c.TextValue).Distinct(StringComparer.Ordinal).Count() <> 2)) Then
            Issue(result, "two-arms", options.Text("Exactly two treatment groups with complete records are required.",
                "Vyžadujú sa presne dve skupiny s úplnými záznamami."), "options.treatment")
        End If
        Return values
    End Function

    Private Shared Function ExactCellValue(cell As SpreadsheetFrameCell) As Object
        Select Case cell.Kind
            Case SpreadsheetCellKind.Number : Return cell.NumberValue
            Case SpreadsheetCellKind.Bool : Return cell.BooleanValue
            Case Else : Return cell.TextValue
        End Select
    End Function

    Private Shared Function CellLabel(cell As SpreadsheetFrameCell) As String
        Select Case cell.Kind
            Case SpreadsheetCellKind.Number : Return cell.NumberValue.ToString("R", CultureInfo.InvariantCulture)
            Case SpreadsheetCellKind.Bool : Return If(cell.BooleanValue, "TRUE", "FALSE")
            Case Else : Return cell.TextValue
        End Select
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared Sub Issue(result As Prepared, code As String, message As String, field As String,
                             Optional cell As SpreadsheetFrameCell = Nothing)
        If result.Issues.Count >= MaxCellIssues Then Return
        result.Issues.Add(New SpreadsheetValidationIssue("psm." & code, SpreadsheetValidationSeverity.Error, message, field,
            If(cell?.SelectedRow, 0), If(cell?.SelectedColumn, 0), If(cell?.WorksheetRow, 0), If(cell?.WorksheetColumn, 0)))
    End Sub

    Private Shared Function Refusal(code As String, message As String, field As String) As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue("psm." & code, SpreadsheetValidationSeverity.Error, message, field)}))
    End Function

    Private Shared Sub RefuseIssues(issues As List(Of SpreadsheetValidationIssue))
        If issues.Count > 0 Then Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport(issues))
    End Sub

    Private Shared Function Report(source As SpreadsheetRangeData, selected As PsmAnalysisOptions, prepared As Prepared,
                                   fit As PsmComprehensiveResult, design As PsmFinalDesign, cancellation As CancellationToken,
                                   fitProgress As Action(Of Integer)) As OutputDocument
        Dim artifacts As New List(Of OutputArtifact)
        Dim result = fit.Result
        artifacts.Add(NewTable("psm-settings", selected.Text("Matching settings and source", "Nastavenia párovania a zdroj"), {
            {selected.Text("Setting", "Nastavenie"), selected.Text("Value", "Hodnota")},
            {selected.Text("Workbook", "Zošit"), source.WorkbookName},
            {selected.Text("Worksheet", "Hárok"), source.WorksheetName},
            {selected.Text("Range", "Rozsah"), source.QualifiedAddress},
            {selected.Text("Complete rows", "Úplné riadky"), prepared.Axis.Rows.Count},
            {selected.Text("Excluded incomplete rows", "Vylúčené neúplné riadky"), prepared.Omitted.Count},
            {selected.Text("Treated worksheet label", "Označenie liečenej skupiny v hárku"), If(String.IsNullOrEmpty(selected.TreatedText), Nothing, selected.TreatedText)},
            {selected.Text("Reversed treatment coding", "Obrátené kódovanie liečby"), selected.ReverseTreatment},
            {selected.Text("Score method", "Metóda skóre"), result.Options.ScoreMethod.ToString()},
            {selected.Text("Design", "Dizajn"), fit.RunMethod.ToString()},
            {selected.Text("Logistic intercept", "Konštanta logistického modelu"), If(result.Options.ScoreMethod = PsmScoreMethod.Supplied, Nothing, CObj(result.Options.IncludeIntercept))},
            {selected.Text("Standardized predictors", "Štandardizované prediktory"), If(result.Options.ScoreMethod = PsmScoreMethod.Supplied, Nothing, CObj(result.Options.StandardizeCovariates))},
            {selected.Text("Fit iterations", "Iterácie modelu"), result.ScoreModel.Iterations},
            {selected.Text("Model log likelihood", "Logaritmus vierohodnosti modelu"), result.ScoreModel.LogLikelihood},
            {selected.Text("Estimand", "Cieľový efekt"), result.Options.Estimand.ToString()},
            {selected.Text("Distance", "Vzdialenosť"), result.Options.DistanceMetric.ToString()},
            {selected.Text("Traversal", "Poradie párovania"), result.Options.MatchingOrder.ToString()},
            {selected.Text("Matching ratio", "Pomer párovania"), result.Options.MatchingRatio},
            {selected.Text("Replacement", "S opakovaním"), result.Options.WithReplacement},
            {selected.Text("Effective seed", "Použité počiatočné číslo"), result.Options.RandomSeed},
            {selected.Text("Common support", "Spoločná podpora"), result.Options.CommonSupport.ToString()},
            {selected.Text("Lower score trim", "Dolná hranica orezania"), result.Options.TrimPropensityLower},
            {selected.Text("Upper score trim", "Horná hranica orezania"), result.Options.TrimPropensityUpper},
            {selected.Text("Caliper scale", "Mierka tolerancie vzdialenosti"), result.Options.CaliperScale.ToString()},
            {selected.Text("Caliper width (inclusive)", "Tolerancia vzdialenosti (vrátane hranice)"), result.Options.Caliper},
            {selected.Text("Standardization divisor", "Menovateľ štandardizácie"), result.StandardizedCaliperDivisor},
            {selected.Text("SD population", "Populácia pre výpočet SD"), CaliperPopulation(fit, selected)},
            {selected.Text("Normalized balancing weights", "Normalizované vyvažovacie váhy"), result.Options.NormalizeWeightsToSampleSize},
            {selected.Text("Supplied probability arm", "Skupina zadanej pravdepodobnosti"), If(selected.ScoreMethod = PsmScoreMethod.Supplied,
                If(selected.SuppliedProbabilityArm = PsmSuppliedProbabilityArm.OriginalTreated,
                    selected.Text("Original treated arm", "Pôvodná liečená skupina"), selected.Text("Final treated arm", "Konečná liečená skupina")), Nothing)},
            {selected.Text("Refit requested", "Vyžiadaný opätovný odhad"), selected.RefitAfterTrimming},
            {selected.Text("Refit performed", "Vykonaný opätovný odhad"), result.RefittedScoreModel IsNot Nothing}
        }))
        Dim roleData(prepared.Roles.Count, 2) As Object
        roleData(0, 0) = selected.Text("Role", "Rola")
        roleData(0, 1) = selected.Text("Worksheet column", "Stĺpec hárka")
        roleData(0, 2) = selected.Text("Source variable", "Zdrojová premenná")
        For i = 0 To prepared.Roles.Count - 1
            roleData(i + 1, 0) = prepared.Roles(i).Role
            roleData(i + 1, 1) = prepared.Roles(i).Column
            roleData(i + 1, 2) = prepared.Roles(i).Header
        Next
        artifacts.Add(NewTable("psm-roles", selected.Text("Worksheet roles", "Roly stĺpcov hárka"), roleData))
        Dim scoreModel = PsmBackendTables.ScoreModelTable(result)
        SlovakHeadings(selected, scoreModel, {"Člen", "Odhad", "Štandardná chyba", "Metóda"})
        artifacts.Add(NewTable("psm-score-model", selected.Text("Propensity score model", "Model skóre náchylnosti"), scoreModel))
        AddPropensityDesign(artifacts, selected, prepared, result, cancellation)
        If prepared.References.Count > 0 Then
            Dim references(prepared.References.Count, 1) As Object
            references(0, 0) = selected.Text("Covariate", "Kovariáta") : references(0, 1) = selected.Text("Reference level", "Referenčná úroveň")
            For i = 0 To prepared.References.Count - 1
                references(i + 1, 0) = prepared.References(i).Variable : references(i + 1, 1) = prepared.References(i).Reference
            Next
            artifacts.Add(NewTable("psm-reference-levels", selected.Text("Categorical coding", "Kódovanie kategórií"), references))
        End If
        If result.Matches.Count > 0 Then artifacts.Add(Matches(selected, prepared.Axis, result, cancellation))
        artifacts.Add(Audit(selected, prepared, fit, design, cancellation))
        artifacts.Add(Retention(selected, fit.Result, design.Weights))
        If selected.IncludeOverlap Then
            Dim overlap = PsmAdvancedDiagnostics.ComputeOverlapDiagnostics(prepared.Data, result.ScoreModel.Scores, design.Weights, selected.OverlapBins)
            AddOverlap(artifacts, selected, overlap, cancellation)
        End If
        If fit.RunMethod = PsmBackendRunMethod.StandardSubclassification Then
            artifacts.Add(Subclasses(selected, result.Subclasses, prepared.Data, design))
        End If
        If fit.CoarsenedExactResult IsNot Nothing Then
            Dim cells = PsmAdvancedMatchingTables.CoarsenedExactStrataTable(fit.CoarsenedExactResult)
            SlovakHeadings(selected, cells, {"Podtrieda", "Kľúč", "N liečených", "N kontrol", "N spolu", "Zachované", "Váha liečených", "Váha kontrol"})
            artifacts.Add(NewTable("psm-cem", selected.Text("Coarsened exact strata", "Podtriedy presného párovania po zoskupení"), cells))
        End If
        AddInference(artifacts, selected, prepared, fit, design, cancellation, fitProgress)
        For i = 0 To fit.Warnings.Count - 1
            artifacts.Add(New OutputDiagnosticArtifact("psm-warning-" & i.ToString(CultureInfo.InvariantCulture),
                OutputDiagnosticSeverity.Warning, "psm.model-warning",
                PsmWorksheetDiagnosticText.ForCulture(fit.Warnings(i), selected.Culture)))
        Next
        Return New OutputDocument(artifacts)
    End Function

    Private Shared Function CaliperPopulation(fit As PsmComprehensiveResult, options As PsmAnalysisOptions) As String
        Dim scale = fit.Result.Options.CaliperScale
        If scale <> PsmCaliperScale.StandardizedPropensityScore AndAlso scale <> PsmCaliperScale.StandardizedLogitPropensityScore Then Return Nothing
        Return If(fit.RunMethod = PsmBackendRunMethod.OptimalPairMatching,
            options.Text("Scored rows retained after trimming and support", "Riadky so skóre po orezaní a spoločnej podpore"),
            options.Text("All scored complete rows", "Všetky úplné riadky so skóre"))
    End Function

    Private Shared Function Retention(selected As PsmAnalysisOptions, result As PsmResult, weights As Double()) As OutputTableArtifact
        Dim observations = result.Observations
        Dim treated = observations.Where(Function(row) row.Treated).ToArray()
        Dim control = observations.Where(Function(row) Not row.Treated).ToArray()
        Dim stage = Function(rows As PsmObservation(), useSupport As Boolean) rows.Count(
            Function(row) row.IncludedByTrimming AndAlso (Not useSupport OrElse row.IncludedByCommonSupport))
        Dim originalScores = If(result.OriginalScoreModel.UnclippedScores, result.OriginalScoreModel.Scores)
        Dim tTrimmed = treated.Where(Function(row) row.IncludedByTrimming).Select(Function(row) originalScores(row.RowIndex)).ToArray()
        Dim cTrimmed = control.Where(Function(row) row.IncludedByTrimming).Select(Function(row) originalScores(row.RowIndex)).ToArray()
        Return NewTable("psm-retention", selected.Text("Cohort retention", "Zachovanie skupín"), {
            {selected.Text("Stage", "Fáza"), selected.Text("Treated", "Liečení"), selected.Text("Control", "Kontroly")},
            {selected.Text("Scored complete records", "Úplné záznamy so skóre"), treated.Length, control.Length},
            {selected.Text("After score trimming", "Po orezaní skóre"), stage(treated, False), stage(control, False)},
            {selected.Text("After common support", "Po obmedzení spoločnej podpory"), stage(treated, True), stage(control, True)},
            {selected.Text("Positive final design weight", "Kladná váha konečného dizajnu"),
                treated.Count(Function(row) weights(row.RowIndex) > 0), control.Count(Function(row) weights(row.RowIndex) > 0)},
            {selected.Text("Trimmed score minimum", "Minimálne skóre po orezaní"),
                If(tTrimmed.Length = 0, Nothing, CObj(tTrimmed.Min())), If(cTrimmed.Length = 0, Nothing, CObj(cTrimmed.Min()))},
            {selected.Text("Trimmed score maximum", "Maximálne skóre po orezaní"),
                If(tTrimmed.Length = 0, Nothing, CObj(tTrimmed.Max())), If(cTrimmed.Length = 0, Nothing, CObj(cTrimmed.Max()))},
            {selected.Text("Eligible after exact restriction", "Prípustní po presnom obmedzení"),
                treated.Count(Function(row) row.IsEligible), control.Count(Function(row) row.IsEligible)}
        })
    End Function

    Private Shared Function Matches(selected As PsmAnalysisOptions, axis As PsmAlignedInputAxis, result As PsmResult,
                                     cancellation As CancellationToken) As OutputTableArtifact
        Dim values(result.Matches.Count, 8) As Object
        Dim headings = {selected.Text("Set", "Skupina páru"), selected.Text("Treated row", "Riadok liečeného"),
            selected.Text("Control row", "Riadok kontroly"), selected.Text("Treated ID", "ID liečeného"), selected.Text("Control ID", "ID kontroly"),
            selected.Text("Distance", "Vzdialenosť"), selected.Text("Score distance", "Vzdialenosť skóre"),
            selected.Text("Partner contribution", "Váha dvojice"), selected.Text("Partner row", "Riadok partnera")}
        For c = 0 To headings.Length - 1
            values(0, c) = headings(c)
        Next
        For i = 0 To result.Matches.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim link = result.Matches(i)
            values(i + 1, 0) = link.SetId
            values(i + 1, 1) = axis.Rows(link.TreatedRowIndex).SourceRow
            values(i + 1, 2) = axis.Rows(link.ControlRowIndex).SourceRow
            values(i + 1, 3) = axis.Rows(link.TreatedRowIndex).EffectiveId
            values(i + 1, 4) = axis.Rows(link.ControlRowIndex).EffectiveId
            values(i + 1, 5) = link.Distance : values(i + 1, 6) = link.PropensityDistance
            values(i + 1, 7) = link.MatchedWeight
            values(i + 1, 8) = axis.Rows(link.MatchedRowIndex).SourceRow
        Next
        Return NewTable("psm-pairs", selected.Text("Matched pairs", "Spárované dvojice"), values)
    End Function

    Private Shared Function Audit(selected As PsmAnalysisOptions, prepared As Prepared, fit As PsmComprehensiveResult,
                                    design As PsmFinalDesign, cancellation As CancellationToken) As OutputTableArtifact
        Dim result = fit.Result
        Dim values(prepared.Axis.Rows.Count + prepared.Omitted.Count, 16) As Object
        Dim headings = {selected.Text("Worksheet row", "Riadok hárka"), "ID", selected.Text("Treatment (coded)", "Liečba (kód)"),
            selected.Text("Score", "Skóre"), selected.Text("Logit", "Logit"), selected.Text("Matching weight", "Váha párovania"),
            selected.Text("Partner use count", "Počet použití partnera"), selected.Text("Status", "Stav"), selected.Text("Missing column", "Chýbajúci stĺpec"),
            selected.Text("Effective matching score", "Skóre použité pri párovaní"), selected.Text("Supplied probability", "Zadaná pravdepodobnosť"),
            selected.Text("Final design weight", "Váha konečného dizajnu"), selected.Text("Design stratum", "Strata dizajnu"),
            selected.Text("Exact restriction labels", "Označenia presného obmedzenia"),
            selected.Text("Original treatment", "Pôvodná liečba"), selected.Text("Original propensity", "Pôvodná pravdepodobnosť liečby"),
            selected.Text("Refitted propensity", "Pravdepodobnosť liečby po opätovnom odhade")}
        For c = 0 To headings.Length - 1
            values(0, c) = headings(c)
        Next
        Dim reused = result.Matches.GroupBy(Function(m) m.MatchedRowIndex).ToDictionary(Function(g) g.Key, Function(g) g.Count())
        Dim originalScores = If(result.OriginalScoreModel.UnclippedScores, result.OriginalScoreModel.Scores)
        Dim byRow = prepared.Axis.Rows.ToDictionary(Function(row) row.SourceRow.Value)
        Dim omitted = prepared.Omitted.ToDictionary(Function(row) row.Row)
        Dim allRows = byRow.Keys.Concat(omitted.Keys).OrderBy(Function(r) r).ToArray()
        For i = 0 To allRows.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim sourceRow = allRows(i)
            values(i + 1, 0) = sourceRow
            Dim entry As PsmAlignedRow = Nothing
            If byRow.TryGetValue(sourceRow, entry) Then
                Dim ordinal = entry.Ordinal
                Dim weight = result.MatchingWeights(ordinal)
                Dim count As Integer
                reused.TryGetValue(ordinal, count)
                values(i + 1, 1) = If(entry.Id, entry.EffectiveId) : values(i + 1, 2) = entry.Treatment
                values(i + 1, 3) = result.ScoreModel.Scores(ordinal) : values(i + 1, 4) = result.ScoreModel.LinearPredictor(ordinal)
                values(i + 1, 5) = weight : values(i + 1, 6) = count
                Dim observation = result.Observations(ordinal)
                Dim designWeight = design.Weights(ordinal)
                values(i + 1, 9) = observation.PropensityScore
                If prepared.SuppliedProbabilities IsNot Nothing Then values(i + 1, 10) = prepared.SuppliedProbabilities(ordinal)
                values(i + 1, 11) = designWeight
                values(i + 1, 12) = If(design.Strata Is Nothing, Nothing, CObj(design.Strata(ordinal)))
                If prepared.ExactLabels.Count > 0 Then values(i + 1, 13) = prepared.ExactLabels(ordinal)
                values(i + 1, 14) = prepared.OriginalTreatment(ordinal)
                values(i + 1, 15) = originalScores(ordinal)
                If result.RefittedScoreModel IsNot Nothing AndAlso observation.IsEligible Then values(i + 1, 16) = observation.PropensityScore
                If Not observation.IncludedByTrimming Then
                    values(i + 1, 7) = selected.Text("Excluded by trimming", "Vylúčený orezaním")
                ElseIf Not observation.IncludedByCommonSupport Then
                    values(i + 1, 7) = selected.Text("Outside common support", "Mimo spoločnej podpory")
                ElseIf Not observation.IncludedByExactRestriction Then
                    values(i + 1, 7) = selected.Text("No eligible opposite group", "Bez prípustnej opačnej skupiny")
                ElseIf PsmMethodCapabilities.UsesMatchingControls(fit.RunMethod) Then
                    values(i + 1, 7) = If(weight > 0.0R, selected.Text("Matched", "Spárovaný"), selected.Text("No selected match", "Bez vybraného páru"))
                Else
                    values(i + 1, 7) = If(designWeight > 0, selected.Text("Weighted", "Vážený"), selected.Text("Zero design weight", "Nulová váha dizajnu"))
                End If
            Else
                values(i + 1, 7) = omitted(sourceRow).Reason
                values(i + 1, 8) = omitted(sourceRow).Column
            End If
        Next
        Return NewTable("psm-audit", selected.Text("Full worksheet row audit", "Prehľad všetkých riadkov hárka"), values)
    End Function

    Private Shared Function NewTable(id As String, title As String, data As Object(,)) As OutputTableArtifact
        Dim width = data.GetLength(1)
        Dim values(data.GetLength(0), width - 1) As Object
        values(0, 0) = title
        For i = 0 To data.GetUpperBound(0)
            For j = 0 To data.GetUpperBound(1)
                Dim value = data(i, j)
                values(i + 1, j) = If(TypeOf value Is Double AndAlso Not Finite(CDbl(value)), Nothing, value)
            Next
        Next
        Return New OutputTableArtifact(id, New ResultTableOutputModel(values, titleRows:=1, headerTopRows:=1, headerLeftColumns:=1), title)
    End Function

    Private Shared Sub SlovakHeadings(options As PsmAnalysisOptions, values As Object(,), headings As String())
        If options.Text("en", "sk") <> "sk" OrElse values.GetLength(1) <> headings.Length Then Return
        For i = 0 To headings.Length - 1
            values(0, i) = headings(i)
        Next
    End Sub
End Class
