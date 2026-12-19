Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Public NotInheritable Class ZeroInflatedPoissonResult
    Implements IRegressionDiagnosticResult
    Public Const ConvergenceLimitationCode As String = "zero-inflated-poisson.convergence-limitation"
    Public Const UnsafeWriteCode As String = "zero-inflated-poisson.output.unsafe"

    Friend Sub New(input As PreparedZeroInflatedPoissonInput, options As ZeroInflatedPoissonAnalysisOptions,
                   status As RegressionConvergence, availability As String, iterations As Integer, likelihood As Double?,
                   count As Double(), zero As Double(), fitted As Double(), tables As List(Of OutputTableArtifact),
                   warnings As List(Of AnalysisWarning), hold As String, plots As IReadOnlyList(Of OutputPlotArtifact))
        Me.Input = input
        Me.Options = options
        Me.Status = status
        Me.FitAvailability = availability
        Me.EMIterations = iterations
        Me.LogLikelihood = likelihood
        Me.CountCoefficients = ReadOnlyNumbers(count)
        Me.ZeroCoefficients = ReadOnlyNumbers(zero)
        Me.Fitted = ReadOnlyNumbers(fitted)
        Me.Tables = tables.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
        Me.WriteBlockReason = hold
        Me.DiagnosticPlots = If(plots, Array.Empty(Of OutputPlotArtifact)())
    End Sub

    Private Shared Function ReadOnlyNumbers(values As Double()) As IReadOnlyList(Of Double)
        Return Array.AsReadOnly(If(values Is Nothing, Array.Empty(Of Double)(), DirectCast(values.Clone(), Double())))
    End Function

    Public ReadOnly Property Input As PreparedZeroInflatedPoissonInput
    Public ReadOnly Property Options As ZeroInflatedPoissonAnalysisOptions
    Public ReadOnly Property Status As RegressionConvergence
    Public ReadOnly Property FitAvailability As String
    Public ReadOnly Property EMIterations As Integer
    Public ReadOnly Property LogLikelihood As Double?
    Public ReadOnly Property CountCoefficients As IReadOnlyList(Of Double)
    Public ReadOnly Property ZeroCoefficients As IReadOnlyList(Of Double)
    Public ReadOnly Property Fitted As IReadOnlyList(Of Double)
    Public ReadOnly Property Tables As IReadOnlyList(Of OutputTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
    Friend ReadOnly Property DiagnosticPlots As IReadOnlyList(Of OutputPlotArtifact) Implements IRegressionDiagnosticResult.DiagnosticPlots
End Class

Friend NotInheritable Class ZeroInflatedPoissonReport
    Private Const Prefix As String = "zip."

    Private Sub New()
    End Sub

    Friend Shared Function Prepare(input As PreparedZeroInflatedPoissonInput, options As ZeroInflatedPoissonAnalysisOptions,
                                   fit As ZeroInflatedPoisson, prediction As ZipPredictionDesign,
                                   failure As Exception) As ZeroInflatedPoissonResult
        Dim tables As New List(Of OutputTableArtifact)
        Dim warnings As New List(Of AnalysisWarning) From {
            New AnalysisWarning(ZeroInflatedPoissonResult.ConvergenceLimitationCode,
                "With ill-conditioned data, the fit may fail to converge or may report convergence even when estimates are unstable. Check model warnings and the sensitivity of estimates before relying on inference.",
                "output")
        }
        Dim plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing
        Dim count = AvailableCoefficients(fit.resultsPoisson?.Coeffs_est, input.CountModel.DesignColumnCount)
        Dim zero = AvailableCoefficients(fit.resultsLogistic?.Coeffs_est, input.ZeroModel.DesignColumnCount)
        Dim likelihood As Double? = Nothing
        If fit.HasObservedLikelihood AndAlso Finite(fit.LogLikelihood) Then likelihood = fit.LogLikelihood
        Dim componentWarnings = fit.CopyComponentWarnings()
        For Each message In componentWarnings
            warnings.Add(New AnalysisWarning("zero-inflated-poisson.native-warning", message, "output"))
        Next
        Dim status As String = "converged", hold As String = Nothing
        If failure IsNot Nothing Then
            status = If(fit.HasObservedLikelihood, "finalization-failed", If(fit.EMiterations = 0, "initialization-or-first-step-failed", "em-step-failed"))
            hold = "The native ZIP calculation ended with a component or numerical failure. Review the data, starts and iteration controls."
            warnings.Add(New AnalysisWarning("zero-inflated-poisson.native-error", failure.Message, "output"))
        ElseIf Not likelihood.HasValue OrElse count Is Nothing OrElse zero Is Nothing Then
            status = "nonfinite"
            hold = "The native ZIP calculation did not return finite coefficients and an observed log likelihood."
        ElseIf componentWarnings.Length > 0 Then
            status = "component-warning"
            hold = "An inner component fit reported a warning. The ZIP estimate and inference are unqualified."
        ElseIf Not fit.Converged Then
            status = If(fit.EMiterations > options.EmIterations, "em-limit", "em-stopped")
            hold = If(status = "em-limit", "The native ZIP fit reached its outer EM iteration limit.",
                "The native ZIP fit stopped before satisfying its strict observed log-likelihood tolerance.")
        End If
        If hold Is Nothing AndAlso InterceptOnlyPoissonBoundary(input) Then
            status = "poisson-boundary"
            hold = "For this intercept-only design the observed likelihood is maximized at zero structural-zero probability. The zero logit has no finite estimate."
        End If
        If hold Is Nothing Then
            Dim countDirection = ZeroOnlyDirection(input.CountModel), zeroDirection = ZeroOnlyDirection(input.ZeroModel)
            If countDirection IsNot Nothing OrElse zeroDirection IsNot Nothing Then
                status = If(countDirection IsNot Nothing, "count-separation", "zero-separation")
                hold = If(countDirection IsNot Nothing,
                    $"A direction through count term '{countDirection}' decreases the count-state means only on observed zeros.",
                    $"A direction through zero term '{zeroDirection}' increases structural-zero probabilities only on observed zeros.")
                hold &= " The likelihood increases along that direction without a finite optimum."
            End If
        End If
        Dim fittedValues As List(Of Object()) = Nothing
        Dim fitted As Double() = Nothing
        If count IsNot Nothing AndAlso zero IsNot Nothing AndAlso fit.HasObservedLikelihood Then
            fittedValues = PredictionRows(WithoutIntercept(input.CountModel), WithoutIntercept(input.ZeroModel),
                input.Offsets, input, count, zero)
            If fittedValues.Any(Function(row) Not ValidTrainingPrediction(row)) Then
                If hold Is Nothing Then status = "predictor-boundary"
                hold = If(hold, "A fitted linear predictor reaches a native numerical boundary. Its mixture quantities are unresolved.")
                warnings.Add(New AnalysisWarning("zero-inflated-poisson.predictor-boundary",
                    "Training rows with count predictors beyond the native exponential range or saturated structural-zero probabilities have unavailable fitted values.", "output"))
            End If
            fitted = fit.Predicted
        End If
        Dim covariance = fit.CopyCovariance()
        Dim requiresIntercepts = Not input.CountModel.IncludesIntercept OrElse Not input.ZeroModel.IncludesIntercept
        Dim covarianceValid = Not requiresIntercepts AndAlso fit.ObservedInformationStatus = 0 AndAlso
            ValidCovariance(covariance, input.CountModel.DesignColumnCount + input.ZeroModel.DesignColumnCount)
        If requiresIntercepts Then
            If hold Is Nothing Then status = "covariance-unavailable"
            hold = If(hold, "Native observed-information inference requires intercepts in both components.")
            warnings.Add(New AnalysisWarning("zero-inflated-poisson.no-intercept-inference",
                "The native ZIP covariance uses an intercept column in each component. Coefficient inference is unavailable when either fitted intercept is omitted.", "output"))
        ElseIf hold Is Nothing AndAlso Not covarianceValid Then
            status = "curvature-unavailable"
            hold = "The native joint observed information did not provide positive-definite coefficient uncertainty."
        End If
        If fit.ObservedInformationStatus <> 0 Then warnings.Add(New AnalysisWarning("zero-inflated-poisson.native-curvature",
            "The native Cholesky factorization rejected the joint observed information. Its generalized inverse is withheld.", "output"))
        Dim inferenceAvailable = hold Is Nothing AndAlso covarianceValid
        tables.Add(FitTable(input, options, fit, status, likelihood, inferenceAvailable))
        tables.Add(CoefficientTable(input.CountModel, count, If(inferenceAvailable, fit.resultsPoisson?.Coeffs_SEs, Nothing), options.Alpha, False))
        tables.Add(CoefficientTable(input.ZeroModel, zero, If(inferenceAvailable, fit.resultsLogistic?.Coeffs_SEs, Nothing), options.Alpha, True))
        If options.Covariance AndAlso inferenceAvailable Then
            Dim countNames = input.CountModel.PredictorNames, zeroNames = input.ZeroModel.PredictorNames
            tables.Add(CovarianceTable("count.covariance", "Count joint covariance block", covariance, countNames, countNames, 0, 0))
            tables.Add(CovarianceTable("zero.covariance", "Structural-zero joint covariance block", covariance, zeroNames, zeroNames, countNames.Count, countNames.Count))
            tables.Add(CovarianceTable("covariance.cross", "Count × structural-zero joint covariance block", covariance, countNames, zeroNames, 0, countNames.Count))
        ElseIf options.Covariance Then
            warnings.Add(New AnalysisWarning("zero-inflated-poisson.covariance-unavailable", "Joint covariance output is unavailable for this fit.", "output.covariance"))
        End If
        AddHistory(tables, warnings, input, fit, options)
        AddOmissions(tables, input)
        If fittedValues IsNot Nothing AndAlso (options.Residuals OrElse options.Diagnostics.Requested) Then
            AddFitted(tables, warnings, input, fit, fittedValues, options, plots, hold)
        End If
        If prediction IsNot Nothing AndAlso hold Is Nothing Then
            AddPredictions(tables, warnings, input, prediction, count, zero, hold)
        ElseIf prediction IsNot Nothing Then
            warnings.Add(New AnalysisWarning("zero-inflated-poisson.predictions-unavailable",
                "New-row predictions are withheld because the fit could not be qualified.", "prediction"))
        End If
        If hold IsNot Nothing Then warnings.Add(New AnalysisWarning(ZeroInflatedPoissonResult.UnsafeWriteCode, hold, "output"))
        tables.Add(WarningTable(warnings))
        Return New ZeroInflatedPoissonResult(input, options, If(inferenceAvailable, RegressionConvergence.Converged, RegressionConvergence.NotConverged),
            status, fit.EMiterations, likelihood, count, zero, fitted, tables, warnings, hold, plots)
    End Function

    Private Shared Function WarningTable(warnings As IReadOnlyList(Of AnalysisWarning)) As OutputTableArtifact
        Dim values(warnings.Count, 2) As Object
        values(0, 0) = "Warning code"
        values(0, 1) = "Message"
        values(0, 2) = "Field"
        For i As Integer = 0 To warnings.Count - 1
            values(i + 1, 0) = warnings(i).Code
            values(i + 1, 1) = warnings(i).Message
            values(i + 1, 2) = warnings(i).FieldPath
        Next
        Return Table("warnings", "ZIP warnings", values)
    End Function

    Private Shared Function FitTable(input As PreparedZeroInflatedPoissonInput, options As ZeroInflatedPoissonAnalysisOptions,
                                     fit As ZeroInflatedPoisson, status As String, likelihood As Double?,
                                     qualified As Boolean) As OutputTableArtifact
        Dim n = input.CountModel.ObservationCount, k = input.CountModel.DesignColumnCount + input.ZeroModel.DesignColumnCount
        Return Table("fit", "Zero-inflated Poisson fit", New Object(,) {
            {"Statistic", "Value", "Interpretation or availability"},
            {"Fit status", status, Nothing},
            {"Native EM convergence flag", fit.Converged, "Native flag for the strict likelihood-change check."},
            {"Retained observations", n, Nothing},
            {"Excluded observations", input.Omissions.Count, Nothing},
            {"Observations with zero counts", input.CountModel.Response.Count(Function(value) value = 0.0R), Nothing},
            {"Count parameters", input.CountModel.DesignColumnCount, Nothing},
            {"Structural-zero parameters", input.ZeroModel.DesignColumnCount, Nothing},
            {"Total parameters", k, Nothing},
            {"Count formula", input.CountModel.NormalizedFormula, "Log link. Intercept " & If(input.CountModel.IncludesIntercept, "included.", "omitted.")},
            {"Structural-zero formula", input.ZeroModel.NormalizedFormula, "Logit of structural-zero probability. Intercept " & If(input.ZeroModel.IncludesIntercept, "included.", "omitted.")},
            {"Count offset", input.OffsetName, "Additive on the log scale."},
            {"Observed log likelihood", likelihood, "Full mixture likelihood including count factorial terms."},
            {"−2 × observed log likelihood", If(likelihood.HasValue, Safe(fit.ResidualDeviance), Nothing), "Native quantity labeled residual deviance."},
            {"AIC", If(qualified, Safe(fit.AIC), Nothing), If(qualified, Nothing, "Requires a qualified fit.")},
            {"AICc", If(qualified AndAlso n > k + 1, Safe(fit.AICc), Nothing), If(n <= k + 1, "Requires n > parameter count + 1.", If(qualified, Nothing, "Requires a qualified fit."))},
            {"BIC", If(qualified, Safe(fit.BIC), Nothing), If(qualified, Nothing, "Requires a qualified fit.")},
            {"Accepted EM iterations", fit.EMiterations, Nothing},
            {"Absolute observed log-likelihood change", If(likelihood.HasValue, Safe(fit.LastRelativeLogLikelihoodChange), Nothing), Nothing},
            {"Inner IRLS limit", options.MaximumIterations, Nothing},
            {"Outer EM limit control", options.EmIterations, "The native loop permits one additional accepted step."},
            {"Convergence tolerance", options.Epsilon, "The EM convergence flag requires an absolute change strictly below this value."},
            {"Null comparison", Nothing, "No regular likelihood-ratio comparison is supplied."},
            {"Covariance convention", "Inverse joint observed information", "Both components require an intercept for the native covariance."},
            {"Confidence level", 1.0R - options.Alpha, Nothing}})
    End Function

    Private Shared Function CoefficientTable(model As SpreadsheetModelInput, beta As Double(), se As Double(),
                                             alpha As Double, isZero As Boolean) As OutputTableArtifact
        Dim names = model.PredictorNames
        Dim values(names.Count, 10) As Object
        Dim headers = {"Term", "Estimate", If(isZero, "Structural-zero odds ratio", "Conditional count-rate ratio"),
                       "Joint SE", "Z", "P-value", "CI lower", "CI upper", "Ratio CI lower", "Ratio CI upper", "Availability"}
        For j As Integer = 0 To headers.Length - 1
            values(0, j) = headers(j)
        Next
        Dim pCells As New List(Of ResultTableCellAddress)
        Dim inference As LMresult = Nothing
        If beta IsNot Nothing AndAlso se IsNot Nothing Then inference = New LMresult With {.alpha = alpha, .Coeffs_est = beta, .Coeffs_SEs = se}
        Dim z = inference?.Coeffs_Zstat, p = inference?.Coeffs_PvaluesZ
        Dim lo = inference?.Coeffs_CIlowZ, hi = inference?.Coeffs_CIhighZ
        For i As Integer = 0 To names.Count - 1
            Dim row = i + 1
            values(row, 0) = names(i)
            If beta Is Nothing Then
                values(row, 10) = "Coefficient estimate unavailable."
                Continue For
            End If
            values(row, 1) = beta(i)
            values(row, 2) = Positive(Math.Exp(beta(i)))
            If inference Is Nothing OrElse i >= se.Length OrElse Positive(se(i)) Is Nothing Then
                values(row, 10) = "Joint coefficient inference unavailable."
                Continue For
            End If
            values(row, 3) = se(i)
            values(row, 4) = Safe(z(i))
            values(row, 5) = Positive(p(i))
            values(row, 6) = Safe(lo(i))
            values(row, 7) = Safe(hi(i))
            values(row, 8) = Positive(Math.Exp(lo(i)))
            values(row, 9) = Positive(Math.Exp(hi(i)))
            If values(row, 5) IsNot Nothing Then pCells.Add(New ResultTableCellAddress(row, 5))
            If Enumerable.Range(1, 9).Any(Function(j) values(row, j) Is Nothing) Then
                values(row, 10) = "At least one numeric transformation is outside the representable range."
            ElseIf model.IncludesIntercept AndAlso i = 0 Then
                values(row, 10) = If(isZero, "Baseline structural-zero odds.", "Baseline conditional count mean at zero offset.")
            End If
        Next
        Dim part = If(isZero, "zero", "count"), title = If(isZero, "Structural-zero coefficients", "Count coefficients")
        Return New OutputTableArtifact(Prefix & part & ".coefficients",
            New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1, pvalueCells:=pCells), title)
    End Function

    Private Shared Function CovarianceTable(id As String, label As String, covariance As Double(,),
                                            rows As IReadOnlyList(Of String), columns As IReadOnlyList(Of String),
                                            startRow As Integer, startColumn As Integer) As OutputTableArtifact
        Dim values(rows.Count, columns.Count) As Object
        values(0, 0) = label
        For j As Integer = 0 To columns.Count - 1
            values(0, j + 1) = columns(j)
        Next
        For i As Integer = 0 To rows.Count - 1
            values(i + 1, 0) = rows(i)
            For j As Integer = 0 To columns.Count - 1
                values(i + 1, j + 1) = covariance(startRow + i, startColumn + j)
            Next
        Next
        Return Table(id, label, values)
    End Function

    Private Shared Sub AddHistory(tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning),
                                  input As PreparedZeroInflatedPoissonInput, fit As ZeroInflatedPoisson,
                                  options As ZeroInflatedPoissonAnalysisOptions)
        If Not options.IterationDetails Then Return
        Dim native = fit.CopyIterationHistory()
        If native Is Nothing Then Return
        Dim names = input.ZeroModel.PredictorNames.Select(Function(n) "Structural zero: " & n).
            Concat(input.CountModel.PredictorNames.Select(Function(n) "Count: " & n)).
            Concat({"Observed log likelihood", "Absolute observed log-likelihood change"}).ToArray()
        If CLng(native.GetLength(1) + 1) * (names.Length + 1) > 8000L Then
            warnings.Add(New AnalysisWarning("zero-inflated-poisson.history-budget",
                "The EM trace exceeds the Office table budget. The fit summary retains the actual iteration count.", "output"))
            Return
        End If
        Dim values(native.GetLength(1), names.Length) As Object
        values(0, 0) = "Accepted EM iteration"
        For j As Integer = 0 To names.Length - 1
            values(0, j + 1) = names(j)
        Next
        For i As Integer = 0 To native.GetLength(1) - 1
            values(i + 1, 0) = i + 1
            For j As Integer = 0 To names.Length - 1
                values(i + 1, j + 1) = Safe(native(j, i))
            Next
        Next
        tables.Add(Table("iterations", "Accepted EM iteration trace", values))
    End Sub

    Private Shared Sub AddOmissions(tables As List(Of OutputTableArtifact), input As PreparedZeroInflatedPoissonInput)
        If input.Omissions.Count = 0 Then Return
        Dim values(input.Omissions.Count, 2) As Object
        values(0, 0) = "Source row"
        values(0, 1) = "Selected row"
        values(0, 2) = "Exclusion reason"
        For i As Integer = 0 To input.Omissions.Count - 1
            Dim omission = input.Omissions(i)
            values(i + 1, 0) = RegressionDiagnosticOutput.SourceRow(omission.Row)
            values(i + 1, 1) = omission.Row.SelectedRow
            values(i + 1, 2) = omission.Reason
        Next
        tables.Add(Table("omissions", "Joint observation exclusions", values))
    End Sub

    Private Shared Sub AddFitted(tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning),
                                 input As PreparedZeroInflatedPoissonInput, fit As ZeroInflatedPoisson,
                                 values As List(Of Object()), options As ZeroInflatedPoissonAnalysisOptions,
                                 ByRef plots As IReadOnlyList(Of OutputPlotArtifact), ByRef hold As String)
        Dim model = input.CountModel, y = model.Response
        Dim valid = values.Select(AddressOf ValidTrainingPrediction).ToArray()
        Dim diagnostic As New RegressionDiagnosticOutput(model, model.SourceRows.Select(AddressOf RegressionDiagnosticOutput.SourceRow).ToArray())
        diagnostic.AddNumbers(RegressionDiagnosticOutput.ObservedHeader, y)
        Dim means = fit.Predicted, raw = fit.RawResiduals, pearson = fit.PearsonResiduals
        If means IsNot Nothing Then diagnostic.AddValues(RegressionDiagnosticOutput.FittedHeader,
            means.Select(Function(value, i) If(valid(i), Safe(value), Nothing)).ToArray())
        If raw IsNot Nothing Then diagnostic.AddValues(RegressionDiagnosticOutput.ResidualHeader,
            raw.Select(Function(value, i) If(valid(i), Safe(value), Nothing)).ToArray())
        If pearson IsNot Nothing Then diagnostic.AddValues("ZIP Pearson residual",
            pearson.Select(Function(value, i) If(valid(i), Safe(value), Nothing)).ToArray())
        For column As Integer = 1 To 5
            Dim j = column
            diagnostic.AddValues(PredictionHeaders(j), values.Select(Function(row, i) If(valid(i) OrElse j = 3 OrElse j = 4, row(j), Nothing)).ToArray())
        Next
        Dim posterior = values.Select(Function(row, i)
                                          If y(i) > 0.0R Then Return CObj(0.0R)
                                          If valid(i) AndAlso row(5) IsNot Nothing AndAlso CDbl(row(5)) > 0.0R Then
                                              Return Safe(CDbl(row(2)) / CDbl(row(5)))
                                          End If
                                          Return Nothing
                                      End Function).ToArray()
        diagnostic.AddValues("Posterior structural-zero responsibility", posterior)
        diagnostic.AddTo(tables, warnings, options.Diagnostics, "ZIP marginal mean", False, plots, hold)
    End Sub

    Private Shared ReadOnly PredictionHeaders As String() = {
        "Marginal mean", "Count-state mean", "Structural-zero probability", "Count linear predictor",
        "Structural-zero linear predictor", "Overall zero probability"}

    Private Shared Sub AddPredictions(tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning),
                                      input As PreparedZeroInflatedPoissonInput, prediction As ZipPredictionDesign,
                                      count As Double(), zero As Double(), ByRef hold As String)
        Dim rows = PredictionRows(prediction.Count.Expanded, prediction.Zero.Expanded, prediction.Count.Offsets, input, count, zero)
        Dim values(rows.Count, PredictionHeaders.Length - 1) As Object
        For j As Integer = 0 To PredictionHeaders.Length - 1
            values(0, j) = PredictionHeaders(j)
        Next
        For i As Integer = 0 To rows.Count - 1
            For j As Integer = 0 To PredictionHeaders.Length - 1
                values(i + 1, j) = If(rows(i)(j), Double.NaN)
            Next
        Next
        Dim before = tables.Count
        prediction.Count.Append(tables, warnings, values, hold)
        If tables.Count > before Then tables(before) = New OutputTableArtifact(Prefix & "predictions", tables(before).Model, "ZIP predictions for new observations")
    End Sub

    Private Shared Function PredictionRows(countX As Double(,), zeroX As Double(,), offset As Double(),
                                           input As PreparedZeroInflatedPoissonInput, count As Double(),
                                           zero As Double()) As List(Of Object())
        Dim native = UdfExtendedModelReports.BuildZipPredictionRows(countX, zeroX, count, zero,
            input.CountModel.IncludesIntercept, input.ZeroModel.IncludesIntercept, offset, countX.GetLength(0), AddressOf Safe)
        Dim result As New List(Of Object())(native.Count)
        For Each row In native
            Dim lambda = row(1), pi = row(2), etaZero = row(4)
            Dim marginal As Object = Nothing, probability As Object = Nothing
            If lambda IsNot Nothing AndAlso CDbl(lambda) > 0.0R AndAlso etaZero IsNot Nothing Then
                ' Evaluate the count-state complement from its own logit, avoiding cancellation when pi rounds to one.
                Dim countProbability = Logit.LogisticStable(-CDbl(etaZero))
                marginal = Positive(countProbability * CDbl(lambda))
                probability = Safe(CDbl(pi) + countProbability * Math.Exp(-CDbl(lambda)))
            End If
            result.Add({marginal, If(lambda IsNot Nothing AndAlso CDbl(lambda) > 0.0R, lambda, Nothing), pi, row(3), etaZero, probability})
        Next
        Return result
    End Function

    Private Shared Function WithoutIntercept(model As SpreadsheetModelInput) As Double(,)
        Return model.CountDesign.Expanded.ExpandedPredictorMatrix
    End Function

    Private Shared Function ValidTrainingPrediction(row As Object()) As Boolean
        Return row.All(Function(value) value IsNot Nothing) AndAlso Math.Abs(CDbl(row(3))) <= 700.0R AndAlso
            CDbl(row(2)) > 0.0R AndAlso CDbl(row(2)) < 1.0R
    End Function

    Private Shared Function InterceptOnlyPoissonBoundary(input As PreparedZeroInflatedPoissonInput) As Boolean
        If input.CountModel.DesignColumnCount <> 1 OrElse input.ZeroModel.DesignColumnCount <> 1 OrElse
           Not input.CountModel.IncludesIntercept OrElse Not input.ZeroModel.IncludesIntercept Then Return False
        Dim offsets = input.Offsets
        If offsets IsNot Nothing AndAlso offsets.Any(Function(value) value <> offsets(0)) Then Return False
        Dim y = input.CountModel.Response
        ' If the observed zero fraction is below the zero probability at the
        ' ordinary Poisson intercept MLE, the ZIP profile maximizes on pi=0.
        Return CDbl(y.Count(Function(value) value = 0.0R)) / y.Length <= Math.Exp(-y.Average())
    End Function

    Private Shared Function ZeroOnlyDirection(model As SpreadsheetModelInput) As String
        Dim y = model.Response, x = model.DesignMatrix
        Dim firstPositive = Array.FindIndex(y, Function(value) value > 0.0R)
        For column As Integer = If(model.IncludesIntercept, 1, 0) To model.DesignColumnCount - 1
            Dim baseline = If(model.IncludesIntercept, x(firstPositive, column), 0.0R)
            Dim lower = False, upper = False, touchesPositive = False
            For row As Integer = 0 To y.Length - 1
                If x(row, column) = baseline Then Continue For
                If y(row) > 0.0R Then
                    touchesPositive = True
                    Exit For
                End If
                lower = lower OrElse x(row, column) < baseline
                upper = upper OrElse x(row, column) > baseline
            Next
            ' With an intercept, change it in the opposite direction so positive rows
            ' are fixed. All changed rows are zeros and move in the same direction.
            If Not touchesPositive AndAlso (lower Xor upper) Then Return model.PredictorNames(column)
        Next
        Return Nothing
    End Function

    Private Shared Function AvailableCoefficients(values As Double(), expected As Integer) As Double()
        Return If(values IsNot Nothing AndAlso values.Length = expected AndAlso values.All(AddressOf Finite), values, Nothing)
    End Function

    Private Shared Function ValidCovariance(matrix As Double(,), count As Integer) As Boolean
        If matrix Is Nothing OrElse matrix.GetLength(0) <> count OrElse matrix.GetLength(1) <> count Then Return False
        For i As Integer = 0 To count - 1
            If Positive(matrix(i, i)) Is Nothing Then Return False
            For j As Integer = 0 To count - 1
                If Not Finite(matrix(i, j)) Then Return False
            Next
        Next
        Return True
    End Function

    Private Shared Function Table(id As String, title As String, values As Object(,)) As OutputTableArtifact
        Return New OutputTableArtifact(Prefix & id, New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1), title)
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return RegressionRequestPolicy.Finite(value)
    End Function

    Private Shared Function Safe(value As Double) As Object
        Return If(Finite(value), CObj(value), Nothing)
    End Function

    Private Shared Function Positive(value As Double) As Object
        Return If(Finite(value) AndAlso value > 0.0R, CObj(value), Nothing)
    End Function
End Class
