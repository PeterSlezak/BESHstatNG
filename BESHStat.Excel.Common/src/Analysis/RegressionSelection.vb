Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public Enum RegressionSelectionHost
    Windows
    Office
End Enum

Public NotInheritable Class RegressionSelection
    Public Const InferenceWarning As String = "Stepwise selection is exploratory. The chosen model can change with the sample or starting model. Ordinary p-values and intervals ignore the selection process. Validate predictions on independent data and retain scientifically required variables."

    Friend Sub New(upper As RegressionEffectModel, options As StepwiseOptions, result As StepwiseResult,
                   fixedComponent As RegressionEffectModel, settings As RegressionOptions, candidateScope As RegressionCandidateScope)
        Me.Upper = upper
        Me.Options = options
        Me.Result = result
        Me.FixedComponent = fixedComponent
        Me.CandidateScope = candidateScope
        If fixedComponent Is Nothing AndAlso settings?.Family = RegressionFamily.NegativeBinomial AndAlso
            settings.Dispersion.HasValue Then FixedDispersion = settings.Dispersion
        If settings?.Link = RegressionLink.Power Then FixedPower = settings.Power
    End Sub
    Public ReadOnly Property FixedComponent As RegressionEffectModel
    Public ReadOnly Property CandidateScope As RegressionCandidateScope
    Public ReadOnly Property FixedDispersion As Double?
    Public ReadOnly Property FixedPower As Double?
    Public ReadOnly Property Upper As RegressionEffectModel
    Public ReadOnly Property Options As StepwiseOptions
    Public ReadOnly Property Result As StepwiseResult
    Public ReadOnly Property Selected As RegressionEffectModel
        Get
            If Not Result.Complete Then Throw New InvalidOperationException("The selection did not complete.")
            Dim selectedKeys = New HashSet(Of String)(Result.Path.Last().Terms, StringComparer.Ordinal)
            Dim orderedEffects = Upper.Effects.Where(Function(term) selectedKeys.Contains(term.Key)).Select(
                Function(term, index)
                    Dim spec = term.Spec
                    spec.Order = index
                    Return New RegressionAuthoredEffect(term.Key, spec)
                End Function)
            Return New RegressionEffectModel(orderedEffects, Upper.IncludeIntercept)
        End Get
    End Property
End Class

Public NotInheritable Class RegressionSelectionPolicy
    Private Sub New()
    End Sub

    Public Shared Function Eligibility(host As RegressionSelectionHost, kind As RegressionAnalysisKind, settings As RegressionOptions,
                                       role As GlmResponseRole, includeIntercept As Boolean, options As StepwiseOptions,
                                       fixedPrecision As Boolean, nonunitWeights As Boolean,
                                       Optional generatedWeights As Boolean = False,
                                       Optional covariance As LinearModelCovariance = LinearModelCovariance.ModelBased) As String
        If options Is Nothing Then Return Nothing
        If kind <> RegressionAnalysisKind.LinearModel AndAlso kind <> RegressionAnalysisKind.GeneralizedLinearModel AndAlso
            kind <> RegressionAnalysisKind.NegativeBinomial2 AndAlso kind <> RegressionAnalysisKind.ZeroInflatedPoisson Then
            Return "Stepwise selection is unavailable for this regression procedure."
        End If
        If generatedWeights Then Return "Export the feasible WLS weights, then select them as supplied fixed precision weights. Comparisons are conditional on those weights and ignore their estimation uncertainty."
        If nonunitWeights AndAlso Not fixedPrecision Then Return "Remove nonunit prior weights. This workflow has no qualified likelihood interpretation for them."
        If kind = RegressionAnalysisKind.GeneralizedLinearModel AndAlso settings.Family = RegressionFamily.Binomial AndAlso
            role <> GlmResponseRole.BinaryEvent Then Return "Use individual binary outcomes. Proportions and grouped trials are unavailable for selection."
        If kind <> RegressionAnalysisKind.LinearModel Then
            Dim controls = FitSettingsFault(kind, settings)
            If controls IsNot Nothing Then Return controls
            Dim id = FamilyId(kind, settings.Family)
            Dim spec = GlmFamilyRegistry.Find(id)
            If spec Is Nothing Then Return "Select an available GLM family."
            If host = RegressionSelectionHost.Office Then
                Dim fault = GlmFamilyRegistry.OfficeFault(id, settings.Link)
                If fault IsNot Nothing Then Return GlmFamilyRegistry.FaultMessage(fault)
            ElseIf kind <> RegressionAnalysisKind.ZeroInflatedPoisson AndAlso
                (Not settings.Link.HasValue OrElse Not spec.SupportedLinks.Contains(settings.Link.Value) OrElse
                 (kind = RegressionAnalysisKind.NegativeBinomial2 AndAlso settings.Link.Value <> RegressionLink.Log)) Then
                Return "Select an executable link for this family."
            End If
        End If
        If options.Criterion = StepwiseCriterion.Aicc AndAlso kind <> RegressionAnalysisKind.LinearModel Then
            Return "AICc is available for OLS and supplied precision WLS."
        End If
        If options.Criterion = StepwiseCriterion.AdjustedRSquared AndAlso
            (kind <> RegressionAnalysisKind.LinearModel OrElse Not includeIntercept) Then Return "Adjusted R-squared requires a linear model with an intercept."
        If options.Criterion = StepwiseCriterion.Threshold Then
            If kind = RegressionAnalysisKind.LinearModel Then
                If covariance <> LinearModelCovariance.ModelBased Then Return "Classical partial F thresholds require model-based covariance."
            ElseIf kind <> RegressionAnalysisKind.GeneralizedLinearModel OrElse
                (settings.Family <> RegressionFamily.Binomial AndAlso settings.Family <> RegressionFamily.Poisson AndAlso
                 settings.Family <> RegressionFamily.NegativeBinomial) Then
                Return "Thresholds require classical partial F or a regular discrete likelihood-ratio test."
            End If
        End If
        Return Nothing
    End Function

    Public Shared Function FixedLinkSettingsFault(kind As RegressionAnalysisKind, settings As RegressionOptions) As String
        If kind = RegressionAnalysisKind.GeneralizedLinearModel AndAlso settings.Family = RegressionFamily.NegativeBinomial AndAlso
            settings.Dispersion.HasValue AndAlso
            (Not RegressionRequestPolicy.Finite(settings.Dispersion.Value) OrElse settings.Dispersion.Value <= 0.0R) Then
            Return "Enter a finite positive fixed dispersion. Leave it blank to use 1."
        End If
        If settings.Link = RegressionLink.Power AndAlso
            (Not settings.Power.HasValue OrElse Not RegressionRequestPolicy.Finite(settings.Power.Value) OrElse settings.Power.Value = 0.0R) Then
            Return "Enter a finite nonzero Power exponent. Choose Log for a logarithmic link."
        End If
        Return Nothing
    End Function

    Private Shared Function FitSettingsFault(kind As RegressionAnalysisKind, settings As RegressionOptions) As String
        If settings Is Nothing Then Return "Specify the regression family, link and numerical options."
        Dim fixedFault = FixedLinkSettingsFault(kind, settings)
        If fixedFault IsNot Nothing Then Return fixedFault
        If settings.MaximumIterations < 1 OrElse settings.MaximumIterations > 10000 Then Return "Enter an iteration limit from 1 to 10,000."
        If kind = RegressionAnalysisKind.ZeroInflatedPoisson AndAlso
            (settings.EmIterations < 1 OrElse settings.EmIterations > 10000) Then Return "Enter an EM iteration limit from 1 to 10,000."
        If Not RegressionRequestPolicy.Finite(settings.Epsilon) OrElse settings.Epsilon <= 0.0R Then Return "Enter a finite positive convergence tolerance."
        If Not (settings.Alpha > 0.0R AndAlso settings.Alpha < 1.0R AndAlso 1.0R - settings.Alpha / 2.0R < 1.0R) Then
            Return "Enter a significance level strictly between 0 and 1 that gives finite confidence limits."
        End If
        Return Nothing
    End Function

    Private Shared Function FamilyId(kind As RegressionAnalysisKind, family As RegressionFamily?) As String
        If kind = RegressionAnalysisKind.NegativeBinomial2 Then Return GlmFamilyRegistry.NegativeBinomial2Id
        If kind = RegressionAnalysisKind.ZeroInflatedPoisson Then Return GlmFamilyRegistry.ZeroInflatedPoissonId
        Select Case family
            Case RegressionFamily.Gaussian : Return GlmFamilyRegistry.GaussianId
            Case RegressionFamily.Binomial : Return GlmFamilyRegistry.BinomialId
            Case RegressionFamily.Poisson : Return GlmFamilyRegistry.PoissonId
            Case RegressionFamily.Gamma : Return GlmFamilyRegistry.GammaId
            Case RegressionFamily.NegativeBinomial : Return GlmFamilyRegistry.FixedNegativeBinomialId
            Case Else : Return Nothing
        End Select
    End Function

    Public Shared Function Run(upper As RegressionEffectModel, options As StepwiseOptions,
                               evaluate As Func(Of IReadOnlyList(Of String), RegressionFitEvaluation),
                               Optional cancellation As CancellationToken = Nothing, Optional progress As Action(Of Integer) = Nothing,
                               Optional fixedComponent As RegressionEffectModel = Nothing,
                               Optional settings As RegressionOptions = Nothing) As RegressionSelection
        Return Run(upper, options, evaluate, cancellation, progress, fixedComponent, settings, Nothing)
    End Function

    Public Shared Function Run(upper As RegressionEffectModel, options As StepwiseOptions,
                               evaluate As Func(Of IReadOnlyList(Of String), RegressionFitEvaluation),
                               cancellation As CancellationToken, progress As Action(Of Integer),
                               fixedComponent As RegressionEffectModel, settings As RegressionOptions,
                               candidateScope As RegressionCandidateScope) As RegressionSelection
        Dim result = StepwiseSearch.Run(SelectionTerms(upper), upper.IncludeIntercept, options, evaluate, cancellation, progress)
        If Not result.Complete Then
            Dim moves = result.Path.Concat(result.Trace).Where(Function(move) move.Reason IsNot Nothing AndAlso move.Fit IsNot Nothing).
                GroupBy(Function(move) New With {Key .Term = move.Term, Key .Reason = move.Reason}).
                Select(Function(group) group.First()).Take(8).ToArray()
            Dim reasons = moves.Select(Function(move) If(move.Term, "Start") & " - " & move.Reason)
            Dim report = RegressionPredictionDesign.Report("regression.selection.incomplete",
                "Stepwise comparison incomplete (" & result.StopReason.ToString() & "). " & String.Join(" ", reasons), "options.selection")
            Dim termLabels = upper.Effects.ToDictionary(Function(effect) effect.Key, Function(effect) effect.Spec.DisplayNameForCoef,
                                                         StringComparer.Ordinal)
            Dim stopParameter = If(result.StopReason = StepwiseStop.FitBudget, options.FitBudget,
                                   If(result.StopReason = StepwiseStop.StepLimit, options.MaximumSteps, 0))
            Dim detail As New List(Of AnalysisFault) From {
                New AnalysisFault("regression.selection.stop." & result.StopReason.ToString(),
                                  stopParameter.ToString(Globalization.CultureInfo.InvariantCulture), "options.selection")}
            For Each move In moves
                Dim label As String = Nothing
                If move.Term IsNot Nothing Then termLabels.TryGetValue(move.Term, label)
                detail.Add(New AnalysisFault("regression.selection.reason." & FailureReasonCode(move),
                                             If(label, If(move.Term, "Start")),
                                             If(move.Term Is Nothing, "options.selection.start", "options.selection.term." & move.Term)))
            Next
            report.RelatedFaults = detail.AsReadOnly()
            Throw New SpreadsheetInputValidationException(report)
        End If
        Return New RegressionSelection(upper, options, result, fixedComponent, settings, candidateScope)
    End Function

    Private Shared Function FailureReasonCode(move As StepwiseMove) As String
        If move.Fit.FailureCode IsNot Nothing Then Return move.Fit.FailureCode
        Select Case move.Reason
            Case "AICc requires n > K + 1." : Return "aicc.dimensions"
            Case "The criterion is undefined, including zero RSS or unavailable likelihood." : Return "criterion.unavailable"
            Case "A regular finite fit is required for a nested test." : Return "comparison.finite"
            Case "The estimation cohort changed." : Return "comparison.cohort"
            Case "The move did not change rank in the expected direction." : Return "comparison.rank"
            Case "The larger fit is worse than its nested reduced fit." : Return "comparison.reversal"
            Case "The nested test is undefined." : Return "comparison.unavailable"
            Case Else : Return "fit.unavailable"
        End Select
    End Function

    Friend Shared Function InitialTerms(upper As RegressionEffectModel, options As StepwiseOptions) As String()
        Return StepwiseSearch.InitialTerms(SelectionTerms(upper), upper.IncludeIntercept, options)
    End Function

    Private Shared Function SelectionTerms(upper As RegressionEffectModel) As IEnumerable(Of StepwiseTerm)
        Dim byIdentity = upper.Effects.ToLookup(Function(effect) RegressionCandidateScope.Identity(effect.Spec), StringComparer.Ordinal)
        Return upper.Effects.Select(Function(effect) New StepwiseTerm(effect.Key, Parents(effect, byIdentity)))
    End Function

    Private Shared Function Parents(effect As RegressionAuthoredEffect, upper As ILookup(Of String, RegressionAuthoredEffect)) As IEnumerable(Of String)
        Dim spec = effect.Spec
        If spec Is Nothing OrElse spec.BaseVarKeys Is Nothing OrElse spec.BaseVarKeys.Count = 0 Then
            Throw New ArgumentException("The authored effect has no valid definition.")
        End If
        Dim keys = spec.BaseVarKeys
        If spec.Kind = "Polynomial" Then
            If spec.Degree = 2 Then Return {FindParent(upper, keys, "MainEffect", 1)}
            Return {FindParent(upper, keys, "Polynomial", spec.Degree - 1)}
        End If
        If spec.Kind <> "Interaction" Then Return Array.Empty(Of String)()
        Dim result As New List(Of String)
        For i As Integer = 0 To keys.Count - 1
            Dim removed = i
            Dim parentKeys = keys.Where(Function(key, index) index <> removed).ToArray()
            result.Add(FindParent(upper, parentKeys, If(keys.Count = 2, "MainEffect", "Interaction"), 1))
        Next
        Return result
    End Function

    Private Shared Function FindParent(upper As ILookup(Of String, RegressionAuthoredEffect), keys As IEnumerable(Of String),
                                       kind As String, degree As Integer) As String
        Dim bases = keys.ToArray()
        Dim matches = upper(RegressionCandidateScope.Identity(kind, bases, degree)).ToArray()
        If matches.Length = 1 Then Return matches(0).Key
        If matches.Length > 1 Then Throw New ArgumentException("A hierarchy parent has ambiguous coding. Use one authored definition for " & String.Join(":", keys) & ".")
        If kind = "Polynomial" Then Return RegressionDesignCore.MakePolynomialEffectKey(bases.First(), degree)
        If kind = "Interaction" Then Return RegressionDesignCore.MakeInteractionEffectKey(bases.OrderBy(Function(key) key, StringComparer.Ordinal))
        Return bases.First()
    End Function

    Public Shared Function EvaluateLinear(data As Double(,), names As String(), rows As Integer(), intercept As Boolean,
                                          weights As Double(), powers As IEnumerable(Of LinearModelPolynomialColumn)) As RegressionFitEvaluation
        Return TryFit(rows.Length, Function()
            Dim fit As New LinearModel()
            fit.Data(data, names, rows, weights, powers)
            Return fit.FitForEvaluation(intercept)
        End Function)
    End Function

    Public Shared Function EvaluateCandidate(raw As Double(,), rawKeys As IEnumerable(Of String), ids As IEnumerable(Of String),
                                             specs As Dictionary(Of String, TermSpec), intercept As Boolean,
                                             kind As RegressionAnalysisKind, settings As RegressionOptions, fixedWidth As Integer,
                                             evaluate As Func(Of RegressionFitEvaluation)) As RegressionFitEvaluation
        Dim n = raw.GetLength(0)
        Return TryFit(n, Function()
            Dim width = RegressionDesignCore.CountGlmParameters(raw, rawKeys, ids, specs, intercept, 2048)
            CheckExpandedCandidateSize(n, width)
            If kind = RegressionAnalysisKind.NegativeBinomial2 Then
                NegativeBinomial2ApplicationService.RequireDimensions(n, width, settings.MaximumIterations)
            ElseIf kind = RegressionAnalysisKind.ZeroInflatedPoisson Then
                ZeroInflatedPoissonApplicationService.RequireWorkspace(n, width, fixedWidth, settings.MaximumIterations, settings.EmIterations)
            End If
            Return evaluate()
        End Function)
    End Function

    Friend Shared Sub CheckExpandedCandidateSize(n As Integer, width As Integer)
        If width < 1 OrElse width >= n OrElse CLng(n) * width > 4000000L Then
            Throw New ArgumentException("Use more observations than coefficients and at most 4,000,000 expanded design cells.")
        End If
    End Sub

    Public Shared Function EvaluateGlm(data As Double(,), names As String(), rows As Integer(), intercept As Boolean,
                                       offsets As Double(), weights As Double(), settings As RegressionOptions,
                                       Optional kind As RegressionAnalysisKind = RegressionAnalysisKind.GeneralizedLinearModel) As RegressionFitEvaluation
        Return TryFit(rows.Length, Function()
            Dim fault = FitSettingsFault(kind, settings)
            If fault IsNot Nothing Then Return RegressionFitEvaluation.Unavailable(rows.Length, fault)
            Dim family = FamilyUtils.createFamily(settings.Family.GetValueOrDefault().ToString().ToLowerInvariant())
            If TypeOf family Is NegativeBinomial Then DirectCast(family, NegativeBinomial).pdAlpha = settings.Dispersion.GetValueOrDefault(1.0R)
            Dim link = If(settings.Link = RegressionLink.Power, createLink("Power", settings.Power.GetValueOrDefault()), createLink(settings.Link.ToString()))
            Dim fit As GLM = If(kind = RegressionAnalysisKind.NegativeBinomial2, CType(New GLM_NB(link), GLM), New GLM(family, link))
            fit.bHosmerLemeshow = False
            fit.data(data, rows, offsets, weights)
            fit.setVarNames(names)
            fit.settingInputs(settings.Alpha, settings.MaximumIterations, settings.Epsilon)
            If kind = RegressionAnalysisKind.NegativeBinomial2 Then
                Return DirectCast(fit, GLM_NB).FitForEvaluation(intercept)
            End If
            Dim evaluation = fit.FitForEvaluation(intercept)
            If fit.bSeparation Then Return evaluation.WithFailureCode("binomial.separation")
            If fit.bQuasiSeparation Then Return evaluation.WithFailureCode("binomial.quasi-separation")
            If fit.CountLikelihoodStatus = LogCountFitStatus.Boundary Then Return evaluation.WithFailureCode("count.boundary")
            Return evaluation
        End Function)
    End Function

    Public Shared Function EvaluateZip(data As Double(,), names As String(), intercept As Boolean,
                                       zero As Double(,), zeroNames As String(), zeroIntercept As Boolean,
                                       rows As Integer(), offsets As Double(), offsetName As String,
                                       settings As RegressionOptions) As RegressionFitEvaluation
        If Not intercept OrElse Not zeroIntercept Then
            Return RegressionFitEvaluation.Unavailable(rows.Length, "ZIP selection requires intercepts in both components.").WithFailureCode("zip.intercepts")
        End If
        Return TryFit(rows.Length, Function()
            Dim fit As New ZeroInflatedPoisson()
            fit.dataInputs(data, zero, names, zeroNames, rows, offsets, offsetName)
            fit.settingInputs(settings.Alpha, settings.MaximumIterations, settings.EmIterations, settings.Epsilon)
            Dim evaluation = fit.FitForEvaluation()
            If fit.FitStatus = ZipFitStatus.Boundary Then Return evaluation.WithFailureCode("zip.boundary")
            Return evaluation.WithFailureCode("zip.unresolved")
        End Function)
    End Function

    Friend Shared Function TryFit(rows As Integer, evaluate As Func(Of RegressionFitEvaluation)) As RegressionFitEvaluation
        Try
            Return evaluate()
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
            TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is SpreadsheetInputValidationException OrElse
            ex.GetType() Is GetType(ApplicationException)
            CoreServices.Regression.ThrowIfCancellationRequested()
            Dim validation = TryCast(ex, SpreadsheetInputValidationException)
            If validation Is Nothing Then Return RegressionFitEvaluation.Unavailable(rows, ex.Message)
            Return RegressionFitEvaluation.Unavailable(rows, String.Join(" ", validation.Report.Issues.Select(Function(issue) issue.Message))).
                WithFailureCode(validation.Report.Issues.FirstOrDefault()?.Code)
        End Try
    End Function

    Public Shared Sub RejectStartingCoefficients(supplied As Boolean)
        If supplied Then Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report(
            "regression.selection.starts", "Clear the starting coefficients before selecting terms. The parameter identities change during the search.",
            "options.initialValues"))
    End Sub

    Public Shared Sub VerifyFinal(selection As RegressionSelection, evaluation As RegressionFitEvaluation)
        If selection Is Nothing Then Return
        Dim selected = selection.Result.Path.Last().Fit
        If evaluation Is Nothing OrElse evaluation.Failure IsNot Nothing OrElse evaluation.Rank <> selected.Rank OrElse
            evaluation.Observations <> selected.Observations OrElse evaluation.ParameterCount <> selected.ParameterCount OrElse
            (Not evaluation.LogLikelihood.Equals(selected.LogLikelihood) AndAlso
             Not (Math.Abs(evaluation.LogLikelihood - selected.LogLikelihood) <= 1.0E-8R)) Then
            Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report("regression.selection.final-fit",
                "The final fit could not reproduce the selected model. Review the model design and fitting controls.", "options.selection"))
        End If
    End Sub
End Class
