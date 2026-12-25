Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Core.regression

Public NotInheritable Class BinomialGlmResult
    Implements IRegressionDiagnosticResult
    Friend Const UnsafeWriteCode As String = "binomial-glm.unsafe-write"

    Friend Sub New(input As PreparedBinomialGlmInput, options As BinomialGlmAnalysisOptions,
                   status As RegressionConvergence, coefficients As Double(), fitted As Double(), df As Integer,
                   tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning), hold As String,
                   Optional plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing)
        Me.Input = input
        Me.Options = options
        Me.Status = status
        Me.Coefficients = Array.AsReadOnly(If(coefficients, Array.Empty(Of Double)()))
        Me.Fitted = Array.AsReadOnly(If(fitted, Array.Empty(Of Double)()))
        ResidualDegreesOfFreedom = df
        Me.Tables = tables.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
        WriteBlockReason = hold
        DiagnosticPlots = If(plots, Array.Empty(Of OutputPlotArtifact)())
    End Sub

    Public ReadOnly Property Input As PreparedBinomialGlmInput
    Public ReadOnly Property Options As BinomialGlmAnalysisOptions
    Public ReadOnly Property Status As RegressionConvergence
    Public ReadOnly Property Coefficients As IReadOnlyList(Of Double)
    Public ReadOnly Property Fitted As IReadOnlyList(Of Double)
    Public ReadOnly Property ResidualDegreesOfFreedom As Integer
    Public ReadOnly Property Tables As IReadOnlyList(Of OutputTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
    Friend ReadOnly Property DiagnosticPlots As IReadOnlyList(Of OutputPlotArtifact) Implements IRegressionDiagnosticResult.DiagnosticPlots
End Class

Friend NotInheritable Class BinomialGlmReport
    Private Const Prefix As String = "table-binomial-glm-"
    Private Const MinimumFittedProbability As Double = 0.00000001R

    Private Sub New()
    End Sub

    Friend Shared Function Unavailable(input As PreparedBinomialGlmInput, options As BinomialGlmAnalysisOptions,
                                       reason As String) As BinomialGlmResult
        Dim table As New ResultTableOutputModel(New Object(,) {
            {"Binomial / " & options.Link.ToString(), "Fit unavailable"}, {"Modeled event", "1 (0 = non-event)"},
            {"Retained observations", input.Model.ObservationCount}, {"Excluded observations", input.Omissions.Count},
            {"Details", reason}
        })
        Return New BinomialGlmResult(input, options, RegressionConvergence.NotConverged, Nothing, Nothing,
            input.Model.ObservationCount - input.Model.DesignColumnCount,
            New List(Of OutputTableArtifact) From {New OutputTableArtifact(Prefix & "status", table)},
            New List(Of AnalysisWarning) From {New AnalysisWarning("binomial-glm.fit-unavailable", reason)}, reason)
    End Function

    Friend Shared Function Prepare(input As PreparedBinomialGlmInput, options As BinomialGlmAnalysisOptions, fit As GLM,
                                   link As Link, ids As Integer(), prediction As RegressionPredictionRows,
                                   classificationOptions As RegressionOptions) As BinomialGlmResult
        If Not fit.HasReportData OrElse Not fit.Converged Then
            Dim reason = If(String.IsNullOrWhiteSpace(fit.strError),
                            "The Binomial IRLS fit did not establish convergence. Check the design and iteration settings.", fit.strError.Trim())
            Return Unavailable(input, options, reason)
        End If

        Dim probit = TypeOf link Is Probit
        Dim beta = fit.results.Coeffs_est, means = fit.PredictedResponses, eta = fit.LinPred
        Dim p = input.Model.DesignColumnCount, n = input.Model.ObservationCount
        Dim weights = input.Weights, y = input.Model.Response
        Dim nonunit = weights IsNot Nothing AndAlso weights.Any(Function(w) w <> 1.0R)
        If beta.Length <> p OrElse means.Length <> n OrElse eta.Length <> n OrElse Not beta.All(AddressOf Finite) OrElse
           Not eta.All(AddressOf Finite) OrElse means.Any(Function(mu) Not Finite(mu) OrElse mu < 0.0R OrElse mu > 1.0R) Then
            Return Unavailable(input, options, "The Binomial fit did not yield finite link predictors and valid fitted probabilities.")
        End If
        For i As Integer = 0 To n - 1
            Dim actual = link.inverse(eta(i))
            If Not Finite(actual) Then Return Unavailable(input, options, "The Binomial inverse link is unavailable at a fitted predictor.")
            If Not probit AndAlso (weights Is Nothing OrElse weights(i) > 0) AndAlso
               (actual < MinimumFittedProbability OrElse actual > 1.0R - MinimumFittedProbability) Then
                Return Unavailable(input, options, "At least one positive-weight fitted probability reached the fitter's clipping boundary. Check for separation or extreme offsets.")
            End If
        Next
        If Not probit AndAlso Not Stationary(input.Model.DesignMatrix, y, means, weights, link, options.Epsilon) Then
            Return Unavailable(input, options, "The Binomial score remains unresolved. Check for separation or use a tighter convergence tolerance.")
        End If

        Dim variance = fit.VarCovar
        Dim inference = fit.DFresid > 0 AndAlso variance IsNot Nothing AndAlso variance.GetLength(0) = p AndAlso
            variance.GetLength(1) = p AndAlso fit.results.Coeffs_SEs.All(Function(se) Finite(se) AndAlso se > 0.0R)
        If inference Then
            For Each element As Double In variance
                If Not Finite(element) Then inference = False
            Next
        End If
        Dim hold = If(inference, Nothing, "The Binomial fit did not yield a finite, positive coefficient covariance.")
        Dim warnings As New List(Of AnalysisWarning)
        If probit AndAlso means.Any(Function(value) value = 0.0R OrElse value = 1.0R) Then
            warnings.Add(New AnalysisWarning("binomial-glm.fitted-endpoint",
                "Some fitted event probabilities round to 1 or underflow to 0. The probit fit uses both tails at the finite linear predictor."))
        End If
        If hold IsNot Nothing Then warnings.Add(New AnalysisWarning("binomial-glm.inference-unavailable", hold, "output"))
        If nonunit Then warnings.Add(New AnalysisWarning("binomial-glm.prior-weight-summary",
            "Prior weights enter the fit and model-based covariance. Deviances are unweighted row sums. Likelihood tests, information criteria and Cook distance are withheld."))
        If Not String.IsNullOrWhiteSpace(fit.strError) Then
            warnings.Add(New AnalysisWarning("binomial-glm.fit-warning", fit.strError.Trim()))
        End If

        Dim nullVerified = NullFitChecked(input, fit, y, nonunit, probit)
        If Not nonunit AndAlso Not nullVerified Then warnings.Add(New AnalysisWarning("binomial-glm.null-fit-unverified",
            "The native null deviance is descriptive. The likelihood-ratio test and deviance-ratio summary require a verified null fit."))
        Dim tables As New List(Of OutputTableArtifact) From {
            Coefficients(input, options, fit, inference), Summary(input, options, fit, y, weights, nonunit, nullVerified),
            DesignTable(input)
        }
        If inference Then
            AppendEffects(input, options, beta, variance, tables, warnings)
        End If
        If options.Covariance Then tables.Add(CovarianceTable(input, variance, inference))
        If options.IterationDetails Then tables.Add(Iterations(input, fit))
        If input.Omissions.Count > 0 Then tables.Add(OmissionsTable(input))
        If options.Classification Then AddClassification(tables, warnings, y, means, weights, options, classificationOptions)
        If options.HosmerLemeshow Then AddHosmerLemeshow(tables, warnings, fit)

        Dim plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing
        If options.Residuals OrElse options.Diagnostics.Requested Then
            Dim aligned As New RegressionDiagnosticOutput(input.Model, ids)
            aligned.AddNumbers(RegressionDiagnosticOutput.ObservedHeader, y)
            aligned.AddNumbers(RegressionDiagnosticOutput.FittedHeader, means)
            aligned.AddNumbers("Linear predictor", eta)
            aligned.AddNumbers("Link-scale offset", input.Offsets)
            aligned.AddNumbers("Prior weight", weights)
            AddDiagnostics(aligned, fit.AllResiduals, means, p, nonunit, warnings)
            aligned.AddTo(tables, warnings, options.Diagnostics, "Binomial / " & options.Link.ToString(), False, plots, hold)
        End If
        If prediction IsNot Nothing Then
            Dim values = prediction.Means(beta, input.Model.IncludesIntercept, link)
            values(0, 0) = "Predicted probability of event 1"
            Dim endpoints = 0
            For row As Integer = 1 To values.GetLength(0) - 1
                Dim probability = CDbl(values(row, 0))
                If probability <= 0.0R OrElse probability >= 1.0R Then
                    values(row, 0) = Nothing
                    endpoints += 1
                End If
            Next
            If endpoints > 0 Then warnings.Add(New AnalysisWarning("binomial-glm.prediction-endpoint",
                "Some new probabilities round to 0 or 1. Those probabilities are blank and their finite linear predictors remain available.", "prediction"))
            prediction.Append(tables, warnings, values, hold)
        End If
        If hold Is Nothing AndAlso tables.Sum(Function(table) CLng(table.RowCount) * table.ColumnCount) > 10000L Then
            hold = "The complete Binomial report exceeds the worksheet output budget. Clear optional report sections or reduce the design."
            warnings.Add(New AnalysisWarning("binomial-glm.output-budget", hold, "output"))
        End If
        Return New BinomialGlmResult(input, options, RegressionConvergence.Converged, beta, means, fit.DFresid,
            tables, warnings, hold, plots)
    End Function

    Private Shared Function Stationary(x As Double(,), y As Double(), mu As Double(), weights As Double(), link As Link,
                                       epsilon As Double) As Boolean
        Dim tolerance = Math.Max(0.000001R, Math.Min(0.003R, 2.0R * Math.Sqrt(epsilon)))
        For col As Integer = 0 To x.GetLength(1) - 1
            Dim positive = 0.0R, negative = 0.0R
            For row As Integer = 0 To y.Length - 1
                Dim weight = If(weights Is Nothing, 1.0R, weights(row))
                If weight = 0.0R Then Continue For
                Dim contribution = (weight * x(row, col)) * (y(row) - mu(row)) /
                    (mu(row) * (1.0R - mu(row)) * link.deriv(mu(row)))
                If contribution >= 0.0R Then
                    positive += contribution
                Else
                    negative -= contribution
                End If
            Next
            If Not Finite(positive) OrElse Not Finite(negative) OrElse
               Math.Abs(positive - negative) > tolerance * (positive + negative) Then Return False
        Next
        Return True
    End Function

    Private Shared Function Coefficients(input As PreparedBinomialGlmInput, options As BinomialGlmAnalysisOptions,
                                         fit As GLM, inference As Boolean) As OutputTableArtifact
        Dim names = input.Model.PredictorNames, stats = fit.results.CoeffsZ_vals
        Dim values(names.Count, 6) As Object
        Dim headers As Object() = {"Coefficient", "Estimate (" & options.Link.ToString() & " scale)", "Model-based SE",
            "Wald z", "Two-sided P-value", Level(options) & " CI lower", Level(options) & " CI upper"}
        For c As Integer = 0 To headers.Length - 1
            values(0, c) = headers(c)
        Next
        For i As Integer = 0 To names.Count - 1
            values(i + 1, 0) = names(i)
            values(i + 1, 1) = Safe(stats(i, 0))
            If Not inference Then Continue For
            For c As Integer = 1 To stats.GetLength(1) - 1
                values(i + 1, c + 1) = Safe(stats(i, c))
            Next
        Next
        Return Table("coefficients", values, leftHeaders:=1, pvalueColumns:={4})
    End Function

    Private Shared Function Summary(input As PreparedBinomialGlmInput, options As BinomialGlmAnalysisOptions, fit As GLM,
                                    y As Double(), weights As Double(), nonunit As Boolean, nullFitChecked As Boolean) As OutputTableArtifact
        Dim native = fit.results.ModelTableVals
        Dim nullDev = CDbl(native(2, 0)), residualDev = CDbl(native(3, 0))
        Dim lr = fit.DevianceG2chisq, lrDf = fit.DevianceG2df
        Dim lrAvailable = nullFitChecked AndAlso lrDf > 0 AndAlso Finite(lr) AndAlso lr >= 0
        Dim rows As Object(,) = {
            {"Binomial GLM", "Value", "df", "P-value"},
            {"Response", input.Model.ResponseName, Nothing, Nothing},
            {"Modeled event", "1 (0 = non-event)", Nothing, Nothing},
            {"Link", options.Link.ToString(), Nothing, Nothing},
            {"Significance alpha", options.Alpha, Nothing, Nothing},
            {"Model-based dispersion", 1.0R, Nothing, Nothing},
            {"Retained observations", y.Length, Nothing, Nothing},
            {"Event observations", y.Count(Function(v) v = 1.0R), Nothing, Nothing},
            {"Non-event observations", y.Count(Function(v) v = 0.0R), Nothing, Nothing},
            {"Positive-weight observations", If(weights Is Nothing, y.Length, weights.Count(Function(w) w > 0.0R)), Nothing, Nothing},
            {"Excluded observations", input.Omissions.Count, Nothing, Nothing},
            {"Prior weight total", If(weights Is Nothing, CDbl(y.Length), weights.Sum()), Nothing, Nothing},
            {"Residual degrees of freedom (physical rows minus coefficients)", fit.DFresid, Nothing, Nothing},
            {"Null deviance (unweighted row sum)", Safe(nullDev), Nothing, Nothing},
            {"Residual deviance (unweighted row sum)", Safe(residualDev), Nothing, Nothing},
            {"Pearson statistic (unweighted row sum)", Safe(fit.PearsonGOFchisq), Nothing, Nothing},
            {"Deviance reduction (likelihood ratio)", If(lrAvailable, Safe(lr), Nothing),
                If(lrAvailable, CObj(lrDf), Nothing), If(lrAvailable, Safe(BlockedChiSquareTail.Survival(lr, lrDf)), Nothing)},
            {"Pseudo R² (deviance ratio)", If(Not nullFitChecked OrElse nullDev <= 0.0R, Nothing, Safe(fit.PseudoR2)), Nothing, Nothing},
            {"Bernoulli log likelihood", If(nonunit, Nothing, Safe(fit.LogLikelihood)), Nothing, Nothing},
            {"AIC", If(nonunit, Nothing, Safe(fit.AIC)), Nothing, Nothing},
            {"AICc", If(nonunit, Nothing, Safe(fit.AICc)), Nothing, Nothing},
            {"BIC", If(nonunit, Nothing, Safe(fit.BIC)), Nothing, Nothing},
            {"IRLS iterations", native(14, 0), Nothing, Nothing},
            {"Absolute objective deviance change", Safe(CDbl(native(15, 0))), Nothing, Nothing},
            {"Converged", fit.Converged, Nothing, Nothing}
        }
        Return Table("fit", rows, leftHeaders:=1, pvalueCells:={New ResultTableCellAddress(16, 3)})
    End Function

    Private Shared Function NullFitChecked(input As PreparedBinomialGlmInput, fit As GLM, y As Double(), nonunit As Boolean, probit As Boolean) As Boolean
        If nonunit Then Return False
        Dim reported = CDbl(fit.results.ModelTableVals(2, 0))
        If Not Finite(reported) Then Return False
        If probit Then Return True
        If Not input.Model.IncludesIntercept Then Return True
        Dim offset = input.Offsets
        If offset IsNot Nothing AndAlso offset.Any(Function(value) value <> offset(0)) Then Return False
        ' With an intercept and a constant offset, the null mean is the sample event rate.
        ' The native varying-offset null fit exposes no convergence status.
        Dim family As New Binomial()
        Dim expected = family.Deviance(y, Enumerable.Repeat(y.Average(), y.Length).ToArray())
        Return Finite(expected) AndAlso Math.Abs(expected - reported) <= 0.000001R * Math.Max(1.0R, expected)
    End Function

    Private Shared Function CovarianceTable(input As PreparedBinomialGlmInput, variance As Double(,),
                                            inference As Boolean) As OutputTableArtifact
        Dim names = input.Model.PredictorNames
        Dim values(names.Count, names.Count) As Object
        values(0, 0) = "Model-based covariance (unit dispersion)"
        For i As Integer = 0 To names.Count - 1
            values(0, i + 1) = names(i)
            values(i + 1, 0) = names(i)
            If Not inference Then Continue For
            For j As Integer = 0 To names.Count - 1
                values(i + 1, j + 1) = Safe(variance(i, j))
            Next
        Next
        Return Table("covariance", values, leftHeaders:=1)
    End Function

    Private Shared Sub AppendEffects(input As PreparedBinomialGlmInput, options As BinomialGlmAnalysisOptions,
                                     beta As Double(), variance As Double(,), tables As List(Of OutputTableArtifact),
                                     warnings As List(Of AnalysisWarning))
        Dim design = input.Model.CountDesign, intercept = input.Model.IncludesIntercept
        Dim effects = design.Effects.Effects, keys = design.BinomialRawKeys
        Dim logit = options.Link = RegressionLink.Logit
        Dim pureFactor = Not intercept AndAlso input.Factors.Count = 1 AndAlso effects.Count = 1 AndAlso
            effects(0).Spec.Kind = "MainEffect" AndAlso effects(0).Spec.Scale = PredictorScale.Categorical
        Dim simpleContinuous = input.Factors.Count = 0 AndAlso effects.Count = 1 AndAlso effects(0).Spec.Kind = "MainEffect"
        If Not intercept AndAlso Not pureFactor AndAlso Not simpleContinuous Then Return
        Dim conditioning As New List(Of String)
        Dim referenceNames = input.Factors.ToDictionary(Function(factor) factor.ColumnName, StringComparer.Ordinal)
        For Each rawName In input.Model.RequiredPredictorNames
            Dim factor As BinomialGlmFactor = Nothing
            If Not referenceNames.TryGetValue(rawName, factor) Then
                conditioning.Add(rawName & " = 0")
            ElseIf factor.Reference IsNot Nothing Then
                conditioning.Add(rawName & " = " & factor.Reference.Value.DisplayText)
            End If
        Next
        If input.Offsets IsNot Nothing Then conditioning.Add(design.OffsetName & " = 0")
        Dim setting = If(conditioning.Count > 0, String.Join(", ", conditioning), "Fixed baseline")
        If intercept Then
            ' Treatment coding at the other factors' references and continuous zeros
            ' leaves the intercept as the baseline's whole link predictor.
            Dim baseline(beta.Length - 1) As Double
            baseline(0) = 1.0R
            If logit Then AppendOdds(tables, warnings, options, {("Baseline odds", setting, baseline)}, beta, variance)
        End If

        If input.Factors.Count = 0 AndAlso Not simpleContinuous Then Return
        Dim profiles As New List(Of (Label As String, Conditioning As String, Column As Integer, Code As Double))
        For Each factor In input.Factors
            Dim col = Array.IndexOf(keys, "V" & factor.SelectedColumn.ToString(CultureInfo.InvariantCulture))
            Dim otherSettings = conditioning.Where(Function(item) Not item.StartsWith(factor.ColumnName & " = ", StringComparison.Ordinal)).ToArray()
            Dim fixed = If(otherSettings.Length > 0, String.Join(", ", otherSettings), "Same offset")
            For Each item In factor.Levels
                If item Is factor.Reference Then Continue For
                Dim label = factor.ColumnName & " = " & item.Value.DisplayText
                If factor.Reference IsNot Nothing Then label &= " versus " & factor.Reference.Value.DisplayText
                profiles.Add((label, fixed, col, item.Code))
            Next
        Next
        If simpleContinuous Then
            Dim col = Array.IndexOf(keys, effects(0).Spec.BaseVarKeys(0))
            Dim name = input.Model.RawPredictorNames(col)
            profiles.Add((name & " = 1 versus 0", If(design.OffsetName Is Nothing, "Same offset", design.OffsetName & " = 0"), col, 1.0R))
        End If
        If profiles.Count = 0 Then Return
        Dim raw(profiles.Count, keys.Length - 1) As Double
        For Each factor In input.Factors
            Dim col = Array.IndexOf(keys, "V" & factor.SelectedColumn.ToString(CultureInfo.InvariantCulture))
            Dim reference = If(factor.Reference, factor.Levels(0)).Code
            For row As Integer = 0 To profiles.Count
                raw(row, col) = reference
            Next
        Next
        For i As Integer = 0 To profiles.Count - 1
            raw(i + 1, profiles(i).Column) = profiles(i).Code
        Next
        Dim x As Double(,) = Nothing, labels As String() = Nothing
        Dim terms = design.BinomialTermSpecs.ToDictionary(Function(entry) entry.Key,
            Function(entry) RegressionAuthoredEffect.CopySpec(entry.Value), StringComparer.Ordinal)
        RegressionDesignCore.BuildExpandedPredictorMatrix(raw, keys, effects.Select(Function(effect) effect.Key),
            terms, intercept, x, labels)
        Dim contrasts As New List(Of (Label As String, Conditioning As String, Vector As Double()))
        For i As Integer = 0 To profiles.Count - 1
            Dim vector(beta.Length - 1) As Double
            For col As Integer = If(intercept, 1, 0) To beta.Length - 1
                Dim j = col - If(intercept, 1, 0)
                vector(col) = x(i + 1, j) - If(pureFactor, 0.0R, x(0, j))
            Next
            contrasts.Add((profiles(i).Label, profiles(i).Conditioning, vector))
        Next
        Dim results(contrasts.Count, If(logit AndAlso Not pureFactor, 10, 7)) As Object
        Dim interval = Level(options)
        Dim headers As String() = {"Comparison", "Held fixed", "Link-scale estimate", "Model-based SE", "Wald z",
            "Two-sided P-value", interval & " link CI lower", interval & " link CI upper"}
        For i As Integer = 0 To headers.Length - 1
            results(0, i) = headers(i)
        Next
        If logit AndAlso Not pureFactor Then
            results(0, 8) = "Conditional odds ratio"
            results(0, 9) = interval & " OR CI lower"
            results(0, 10) = interval & " OR CI upper"
        End If
        Dim exponentiationUnavailable As Boolean = False, contrastUnavailable As Boolean = False
        For row As Integer = 0 To contrasts.Count - 1
            Dim contrast = contrasts(row)
            Dim wald = WaldContrast(contrast.Vector, beta, variance, options.Alpha)
            results(row + 1, 0) = contrast.Label
            results(row + 1, 1) = contrast.Conditioning
            If wald Is Nothing Then
                contrastUnavailable = True
                Continue For
            End If
            For i As Integer = 0 To wald.Length - 1
                results(row + 1, i + 2) = Safe(wald(i))
            Next
            If logit AndAlso Not pureFactor Then
                results(row + 1, 8) = Odds(wald(0))
                results(row + 1, 9) = Odds(wald(4))
                results(row + 1, 10) = Odds(wald(5))
                exponentiationUnavailable = exponentiationUnavailable OrElse
                    results(row + 1, 8) Is Nothing OrElse results(row + 1, 9) Is Nothing OrElse results(row + 1, 10) Is Nothing
            End If
        Next
        If pureFactor Then
            If logit Then AppendOdds(tables, warnings, options, contrasts, beta, variance)
        Else
            tables.Add(Table("contrasts", results, leftHeaders:=1, pvalueColumns:={5}))
        End If
        If contrastUnavailable Then warnings.Add(New AnalysisWarning("binomial-glm.contrast-unavailable",
            "A contrast has no resolved, positive model-based variance. Its test and confidence limits are blank."))
        If exponentiationUnavailable Then WarnOdds(warnings)
    End Sub

    Private Shared Function WaldContrast(vector As Double(), beta As Double(), covariance As Double(,),
                                         alpha As Double) As Double()
        Dim estimate = 0.0R, variance = 0.0R
        For i As Integer = 0 To vector.Length - 1
            estimate += vector(i) * beta(i)
            For j As Integer = 0 To vector.Length - 1
                variance += vector(i) * covariance(i, j) * vector(j)
            Next
        Next
        If Not Finite(estimate) OrElse Not Finite(variance) OrElse variance <= 0.0R Then Return Nothing
        Dim se = Math.Sqrt(variance), z = estimate / se
        Dim margin = Global.BESHStatNG.Core.distributions.NormSInv(1.0R - alpha / 2.0R) * se
        Dim p = If(Finite(z), Global.BESHStatNG.Core.distributions.Erfc(Math.Abs(z) / Math.Sqrt(2.0R)), Double.NaN)
        Return {estimate, se, z, p, estimate - margin, estimate + margin}
    End Function

    Private Shared Sub AppendOdds(tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning),
                                  options As BinomialGlmAnalysisOptions,
                                  contrasts As IEnumerable(Of (Label As String, Conditioning As String, Vector As Double())),
                                  beta As Double(), variance As Double(,))
        Dim items = contrasts.ToArray(), unavailable = False
        Dim values(items.Length, 7) As Object
        values(0, 0) = "Odds profile" : values(0, 1) = "Held fixed" : values(0, 2) = "Log odds"
        values(0, 3) = Level(options) & " link CI lower" : values(0, 4) = Level(options) & " link CI upper"
        values(0, 5) = "Odds of event 1" : values(0, 6) = Level(options) & " odds CI lower" : values(0, 7) = Level(options) & " odds CI upper"
        For i As Integer = 0 To items.Length - 1
            Dim item = items(i), statistics = WaldContrast(item.Vector, beta, variance, options.Alpha)
            values(i + 1, 0) = item.Label
            values(i + 1, 1) = item.Conditioning
            If statistics Is Nothing Then
                unavailable = True
                Continue For
            End If
            values(i + 1, 2) = Safe(statistics(0))
            values(i + 1, 3) = Safe(statistics(4))
            values(i + 1, 4) = Safe(statistics(5))
            values(i + 1, 5) = Odds(statistics(0))
            values(i + 1, 6) = Odds(statistics(4))
            values(i + 1, 7) = Odds(statistics(5))
            unavailable = unavailable OrElse values(i + 1, 5) Is Nothing OrElse values(i + 1, 6) Is Nothing OrElse values(i + 1, 7) Is Nothing
        Next
        tables.Add(Table("odds", values, leftHeaders:=1))
        If unavailable Then WarnOdds(warnings)
    End Sub

    Private Shared Function Odds(value As Double) As Object
        Dim exponentiated = Math.Exp(value)
        Return If(Finite(value) AndAlso Finite(exponentiated) AndAlso exponentiated > 0.0R, CObj(exponentiated), Nothing)
    End Function

    Private Shared Sub WarnOdds(warnings As List(Of AnalysisWarning))
        warnings.Add(New AnalysisWarning("binomial-glm.odds-unavailable",
            "Some odds or odds limits are not representable. Available link-scale estimates and limits are retained."))
    End Sub

    Private Shared Function Iterations(input As PreparedBinomialGlmInput, fit As GLM) As OutputTableArtifact
        Dim iterationsData = fit.pItInfo, names = input.Model.PredictorNames
        Dim displayed = Math.Min(iterationsData.GetLength(1), Math.Max(1, 4000 \ (names.Count + 3)))
        Dim values(displayed, names.Count + 2) As Object
        values(0, 0) = "IRLS iteration"
        For i As Integer = 0 To names.Count - 1
            values(0, i + 1) = names(i)
        Next
        values(0, names.Count + 1) = "Unweighted deviance"
        values(0, names.Count + 2) = "Absolute objective deviance change"
        ' If bounded, show the most recent iterations, including the final one.
        For i As Integer = 0 To displayed - 1
            Dim source = iterationsData.GetLength(1) - displayed + i
            values(i + 1, 0) = source + 1
            For j As Integer = 0 To names.Count
                values(i + 1, j + 1) = Safe(iterationsData(j, source))
            Next
            If source > 0 Then values(i + 1, names.Count + 2) = Safe(iterationsData(names.Count + 1, source))
        Next
        Return Table("iterations", values, leftHeaders:=1)
    End Function

    Private Shared Sub AddDiagnostics(output As RegressionDiagnosticOutput, residuals As Object(,), means As Double(),
                                      rank As Integer, nonunit As Boolean, warnings As List(Of AnalysisWarning))
        If residuals Is Nothing Then
            warnings.Add(New AnalysisWarning("binomial-glm.diagnostics-unavailable", "The fitter did not return residuals."))
            Return
        End If
        output.AddMatrixColumn(RegressionDiagnosticOutput.ResidualHeader, residuals, 0, 1)
        Dim trace As Double = 0.0R, validProjection = True, unavailable = False
        For i As Integer = 1 To means.Length
            Dim leverage = CDbl(residuals(i, 3))
            validProjection = validProjection AndAlso Finite(leverage) AndAlso leverage >= 0.0R AndAlso leverage <= 1.000000000001R
            trace += leverage
        Next
        validProjection = validProjection AndAlso Math.Abs(trace - rank) <= 0.000001R * rank
        For i As Integer = 1 To means.Length
            Dim leverage = CDbl(residuals(i, 3))
            Dim atBoundary = means(i - 1) <= MinimumFittedProbability OrElse means(i - 1) >= 1.0R - MinimumFittedProbability
            If atBoundary Then
                residuals(i, 1) = Nothing
                residuals(i, 2) = Nothing
            End If
            If Not validProjection Then residuals(i, 3) = Nothing
            If Not validProjection OrElse 1.0R - leverage <= 0.000000000001R OrElse atBoundary Then
                residuals(i, 4) = Nothing
                residuals(i, 5) = Nothing
                residuals(i, 6) = Nothing
                unavailable = True
            End If
            If nonunit Then residuals(i, 6) = Nothing
        Next
        output.AddMatrixColumn("Signed deviance residual (unweighted)", residuals, 1, 1)
        output.AddMatrixColumn("Pearson residual (unweighted)", residuals, 2, 1)
        output.AddMatrixColumn(RegressionDiagnosticOutput.LeverageHeader, residuals, 3, 1)
        output.AddMatrixColumn("Deviance residual / sqrt(1 - leverage)", residuals, 4, 1)
        output.AddMatrixColumn("Pearson residual / sqrt(1 - leverage)", residuals, 5, 1)
        If Not nonunit Then output.AddMatrixColumn(RegressionDiagnosticOutput.InfluenceHeader, residuals, 6, 1)
        If unavailable Then warnings.Add(New AnalysisWarning("binomial-glm.diagnostics-unavailable",
            "Some diagnostics are blank because the leverage complement or fitted probability is unresolved."))
    End Sub

    Private Shared Sub AddClassification(tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning),
                                         y As Double(), means As Double(), weights As Double(), options As BinomialGlmAnalysisOptions,
                                         configured As RegressionOptions)
        Dim weightTotal = If(weights Is Nothing, CDbl(y.Length), weights.Sum())
        If weightTotal > Double.MaxValue / 4.0R Then
            warnings.Add(New AnalysisWarning("binomial-glm.classification-weight-scale",
                "The classification totals are unavailable at this prior-weight scale."))
            Return
        End If
        Dim eventWeight = If(weights Is Nothing, y.Sum(), Enumerable.Range(0, y.Length).Sum(Function(i) weights(i) * y(i)))
        Dim otherWeight = If(weights Is Nothing, y.Length - eventWeight,
            Enumerable.Range(0, y.Length).Sum(Function(i) weights(i) * (1.0R - y(i))))
        Dim rate = eventWeight / weightTotal
        Dim nonunit = weights IsNot Nothing AndAlso weights.Any(Function(w) w <> 1.0R)
        Dim report = RegressionClassificationPolicy.Compose(y, means, weights, configured, rate,
            If(nonunit, "In-sample prior-weighted classification", "In-sample classification"))
        Dim suffixes As New List(Of String) From {"confusion", "summary"}
        If options.Calibration Then suffixes.Add("calibration")
        If options.Brier Then suffixes.Add("brier")
        If options.ThresholdTable Then suffixes.Add("thresholds")
        For i As Integer = 0 To report.Document.Tables.Count - 1
            Dim model = report.Document.Tables(i).Model, suffix = suffixes(i)
            Dim values = model.Values
            If eventWeight = 0.0R OrElse otherWeight = 0.0R Then
                If suffix = "summary" Then
                    For row As Integer = model.TitleRows To model.RowCount - model.FooterRows - 1
                        Dim label = TryCast(values(row, 0), String)
                        If label = "Balanced accuracy %" OrElse label = "Youden J %" Then values(row, 1) = Nothing
                    Next
                ElseIf suffix = "thresholds" Then
                    For row As Integer = model.TitleRows + model.HeaderTopRows To model.RowCount - model.FooterRows - 1
                        values(row, 11) = Nothing
                        values(row, 12) = Nothing
                    Next
                End If
            End If
            If suffix = "calibration" AndAlso (nonunit OrElse options.Alpha <> 0.05R) Then
                For row As Integer = model.TitleRows + model.HeaderTopRows To model.RowCount - model.FooterRows - 1
                    values(row, 4) = Nothing
                    values(row, 5) = Nothing
                Next
                warnings.Add(New AnalysisWarning("binomial-glm.calibration-interval",
                    "Calibration is descriptive. The native fixed 95% Wilson intervals are withheld with nonunit weights or a different alpha."))
            End If
            tables.Add(New OutputTableArtifact(Prefix & "classification-" & suffix,
                New ResultTableOutputModel(values, model.HeaderTopRows, model.HeaderLeftColumns, model.FooterRows,
                    model.PvalueColumns, model.TitleRows, model.IsResultTable, model.PvalueCells)))
        Next
    End Sub

    Private Shared Sub AddHosmerLemeshow(tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning), fit As GLM)
        If Not fit.bHosmerLemeshow Then
            warnings.Add(New AnalysisWarning("binomial-glm.hosmer-lemeshow-unavailable",
                "The Hosmer–Lemeshow test is available for unit-weight logit fits."))
            Return
        End If
        Dim groups As Double(,) = Nothing, statistic As Double, df As Integer, probability As Double
        If Not fit.TryGetHosmerLemeshowReport(groups, statistic, df, probability) Then
            warnings.Add(New AnalysisWarning("binomial-glm.hosmer-lemeshow-unavailable",
                "The native fit did not produce Hosmer–Lemeshow groups."))
            Return
        End If
        Dim count = groups.GetLength(0)
        Dim adequate = df > 0 AndAlso Finite(statistic) AndAlso Finite(probability)
        Dim values(count, 6) As Object
        Dim labels = {"Group", "Upper probability cut", "Observed events", "Expected events",
            "Observed non-events", "Expected non-events", "Total observations"}
        For col As Integer = 0 To labels.Length - 1
            values(0, col) = labels(col)
        Next
        For row As Integer = 0 To count - 1
            adequate = adequate AndAlso groups(row, 3) >= 5.0R AndAlso groups(row, 5) >= 5.0R
            For col As Integer = 0 To labels.Length - 1
                values(row + 1, col) = Safe(groups(row, col))
            Next
        Next
        tables.Add(Table("hosmer-lemeshow", values))
        tables.Add(Table("hosmer-lemeshow-test", New Object(,) {
            {"In-sample Hosmer–Lemeshow test", "Chi-square", "df", "P-value"},
            {If(adequate, "Available", "Unavailable"), If(adequate, Safe(statistic), Nothing), If(adequate, CObj(df), Nothing),
                If(adequate, Safe(probability), Nothing)}
        }, leftHeaders:=1, pvalueCells:={New ResultTableCellAddress(1, 3)}))
        If Not adequate Then
            warnings.Add(New AnalysisWarning("binomial-glm.hosmer-lemeshow-sparse",
                "Hosmer–Lemeshow needs at least three groups with expected event and non-event counts of at least five per group."))
        End If
    End Sub

    Private Shared Function DesignTable(input As PreparedBinomialGlmInput) As OutputTableArtifact
        Dim design = input.Model.CountDesign
        Dim tableResult As New ResultTable
        tableResult.AddTitle("Binomial GLM design")
        tableResult.AddHeaderTopRow({"Term", "Coefficient"})
        Dim data(input.Model.DesignColumnCount - 1, 1) As Object
        For i As Integer = 0 To input.Model.DesignColumnCount - 1
            data(i, 0) = input.ColumnEffects(i)
            data(i, 1) = input.Model.PredictorNames(i)
        Next
        tableResult.SetBody(data)
        tableResult.AddFootnote(If(input.Model.IncludesIntercept, "Intercept included.", "No intercept. Factor indicators keep every fitted level."))
        If design.OffsetName IsNot Nothing Then tableResult.AddFootnote("Offset on the linear-predictor scale: " & design.OffsetName)
        If design.WeightName IsNot Nothing Then tableResult.AddFootnote("Prior weight: " & design.WeightName)
        For Each factor In input.Factors
            tableResult.AddFootnote(factor.ColumnName & " fitted level order: " & String.Join(", ", factor.Levels.Select(
                Function(item) item.Code.ToString("R", CultureInfo.InvariantCulture) & " = " & item.Value.DisplayText)))
            If factor.Reference IsNot Nothing Then tableResult.AddFootnote(factor.ColumnName & " treatment reference: " & factor.Reference.Value.DisplayText)
        Next
        Return OutputTableArtifact.FromTable(Prefix & "design", tableResult)
    End Function

    Private Shared Function OmissionsTable(input As PreparedBinomialGlmInput) As OutputTableArtifact
        Dim values(input.Omissions.Count, 2) As Object
        values(0, 0) = "Omitted worksheet row" : values(0, 1) = "Selected row" : values(0, 2) = "Reason"
        For i As Integer = 0 To input.Omissions.Count - 1
            Dim row = input.Omissions(i).Row
            values(i + 1, 0) = If(row.WorksheetRow > 0, CObj(row.WorksheetRow), Nothing)
            values(i + 1, 1) = row.SelectedRow
            values(i + 1, 2) = input.Omissions(i).Reason
        Next
        Return Table("omissions", values)
    End Function

    Private Shared Function Table(suffix As String, values As Object(,), Optional leftHeaders As Integer = 0,
                                  Optional pvalueColumns As IEnumerable(Of Integer) = Nothing,
                                  Optional pvalueCells As IEnumerable(Of ResultTableCellAddress) = Nothing) As OutputTableArtifact
        Return New OutputTableArtifact(Prefix & suffix, New ResultTableOutputModel(values, headerTopRows:=1,
            headerLeftColumns:=leftHeaders, pvalueColumns:=pvalueColumns, pvalueCells:=pvalueCells))
    End Function

    Private Shared Function Level(options As BinomialGlmAnalysisOptions) As String
        Return (100.0R * (1.0R - options.Alpha)).ToString("0.##", CultureInfo.InvariantCulture) & "%"
    End Function

    Private Shared Function Safe(value As Double) As Object
        Return If(Finite(value), CObj(value), Nothing)
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return RegressionRequestPolicy.Finite(value)
    End Function
End Class
