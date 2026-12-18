Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Core.WorksheetCompatibility

Public NotInheritable Class NegativeBinomial2Result
    Implements IRegressionDiagnosticResult
    Friend Const UnsafeWriteCode As String = "negative-binomial-2.unsafe-write"

    Friend Sub New(input As PreparedNegativeBinomial2Input, options As NegativeBinomial2AnalysisOptions,
                   status As RegressionConvergence, availability As String, dispersion As Double?, likelihood As Double?,
                   coefficients As Double(), fitted As Double(), linearPredictor As Double(), df As Integer,
                   tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning), hold As String,
                   Optional plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing)
        Me.Input = input
        Me.Options = options
        Me.Status = status
        Me.FitAvailability = availability
        Me.EstimatedDispersion = dispersion
        Me.LogLikelihood = likelihood
        Me.Coefficients = Array.AsReadOnly(If(coefficients, Array.Empty(Of Double)()))
        Me.Fitted = Array.AsReadOnly(If(fitted, Array.Empty(Of Double)()))
        Me.LinearPredictor = Array.AsReadOnly(If(linearPredictor, Array.Empty(Of Double)()))
        Me.ResidualDegreesOfFreedom = df
        Me.Tables = tables.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
        Me.WriteBlockReason = hold
        DiagnosticPlots = If(plots, Array.Empty(Of OutputPlotArtifact)())
    End Sub

    Public ReadOnly Property Input As PreparedNegativeBinomial2Input
    Public ReadOnly Property Options As NegativeBinomial2AnalysisOptions
    Public ReadOnly Property Status As RegressionConvergence
    Public ReadOnly Property FitAvailability As String
    Public ReadOnly Property EstimatedDispersion As Double?
    Public ReadOnly Property LogLikelihood As Double?
    Public ReadOnly Property Coefficients As IReadOnlyList(Of Double)
    Public ReadOnly Property Fitted As IReadOnlyList(Of Double)
    Public ReadOnly Property LinearPredictor As IReadOnlyList(Of Double)
    Public ReadOnly Property ResidualDegreesOfFreedom As Integer
    Public ReadOnly Property Tables As IReadOnlyList(Of OutputTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
    Friend ReadOnly Property DiagnosticPlots As IReadOnlyList(Of OutputPlotArtifact) Implements IRegressionDiagnosticResult.DiagnosticPlots
End Class

Friend NotInheritable Class NegativeBinomial2Report
    Private Const Prefix As String = "table-negative-binomial-2-"
    Private Const Boundary As String = "DEMONSTRATED_POISSON_BOUNDARY_NO_FINITE_POSITIVE_ESTIMATE"
    Private Const Interior As String = "FINITE_POSITIVE_LOCAL_ESTIMATE_AVAILABLE"

    Private Sub New()
    End Sub

    Friend Shared Function Unavailable(input As PreparedNegativeBinomial2Input, options As NegativeBinomial2AnalysisOptions,
                                       availability As String, evaluations As Integer) As NegativeBinomial2Result
        Dim code = If(availability = Boundary, "poisson-boundary", "fit-unavailable")
        Dim reason = If(availability = Boundary,
            "The native estimator certified a Poisson boundary for this intercept-only design. A finite positive NB2 dispersion is unavailable.",
            "The native estimator could not qualify a finite positive local NB2 fit. Review the data, model, starts and iteration settings.")
        Dim table As New ResultTableOutputModel(New Object(,) {
            {"Negative binomial regression (NB2)", "Fit status"},
            {"Converged", False},
            {"Dispersion estimate", Nothing},
            {"Completed profile evaluations", evaluations},
            {"Details", reason}
        }, headerTopRows:=1, headerLeftColumns:=1)
        Return New NegativeBinomial2Result(input, options, RegressionConvergence.NotConverged, availability, Nothing, Nothing,
            Nothing, Nothing, Nothing, input.Model.ObservationCount - input.Model.DesignColumnCount,
            New List(Of OutputTableArtifact) From {New OutputTableArtifact(Prefix & "status", table)},
            New List(Of AnalysisWarning) From {New AnalysisWarning("negative-binomial-2." & code, reason, "output")}, reason)
    End Function

    Friend Shared Function Prepare(input As PreparedNegativeBinomial2Input, options As NegativeBinomial2AnalysisOptions,
                                   fit As GLM_NB, ids As Integer(), prediction As RegressionPredictionRows) As NegativeBinomial2Result
        If Not fit.Converged OrElse fit.FitAvailabilityCandidate <> Interior Then
            Return Unavailable(input, options, fit.FitAvailabilityCandidate, 0)
        End If
        Dim completed = fit.GetCompletedConsumerCandidate()
        Dim joint = completed.CreateJointInferenceReport()
        Dim beta = completed.Coefficients, eta = fit.LinPred, means = fit.PredictedResponses
        Dim p = input.Model.DesignColumnCount, n = input.Model.ObservationCount, alpha = completed.Alpha
        Dim native = completed.ModelValues
        Dim warnings As New List(Of AnalysisWarning)
        Dim hold As String = Nothing
        If Not joint.UnitWeights Then warnings.Add(New AnalysisWarning("negative-binomial-2.prior-weight-summary",
            "Nonunit prior weights act as likelihood powers. Sampling standard errors, intervals, p-values, AIC and BIC are unavailable. The weighted objective and estimates are retained."))
        If joint.PositiveRows <> n Then warnings.Add(New AnalysisWarning("negative-binomial-2.zero-weight",
            "Zero-weight rows remain in the physical row count and fitted observation map but contribute zero to the likelihood."))
        If Not String.IsNullOrWhiteSpace(completed.Warnings) Then
            warnings.Add(New AnalysisWarning("negative-binomial-2.native-warning", completed.Warnings))
        End If
        If p <> beta.Length OrElse n <> means.Length OrElse n <> eta.Length OrElse
           Not beta.All(AddressOf Finite) OrElse Not eta.All(AddressOf Finite) OrElse
           Not means.All(AddressOf PositiveFinite) OrElse Not PositiveFinite(alpha) OrElse
           alpha <> joint.Alpha OrElse Not Finite(joint.LogLikelihood) OrElse
           Not PositiveFinite(joint.AlphaStandardError) OrElse Not PositiveFinite(joint.LogAlphaStandardError) Then
            hold = "The native NB2 fit returned inconsistent or unusable estimates or curvature. Writing this result is unavailable."
        End If
        Dim summaries = Coefficients(input, options, completed, joint, warnings, hold)
        If hold IsNot Nothing Then warnings.Add(New AnalysisWarning("negative-binomial-2.inference-unavailable", hold, "output"))
        Dim tables As New List(Of OutputTableArtifact) From {
            Summary(input, options, fit, joint, native),
            summaries,
            DesignTable(input)
        }
        If options.IterationDetails Then tables.Add(Iterations(input, options, beta, joint, native))
        If options.Covariance Then
            tables.Add(Covariance("conditional-covariance", "Mean covariance with NB2 dispersion held fixed",
                input.Model.PredictorNames.ToArray(), fit.VarCovar, joint.UnitWeights AndAlso hold Is Nothing))
            tables.Add(Covariance("covariance", "Joint observed covariance of mean coefficients and NB2 dispersion",
                input.Model.PredictorNames.Concat({"NB2 dispersion α"}).ToArray(), joint.JointCovariance, joint.UnitWeights AndAlso hold Is Nothing))
        End If
        If input.Omissions.Count > 0 Then tables.Add(OmissionsTable(input))
        Dim plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing
        If (options.Residuals OrElse options.Diagnostics.Requested) AndAlso means.Length = n AndAlso eta.Length = n Then
            Dim captured As New RegressionDiagnosticOutput(input.Model, ids)
            captured.AddNumbers(RegressionDiagnosticOutput.ObservedHeader, input.Model.Response)
            captured.AddNumbers(RegressionDiagnosticOutput.FittedHeader, means)
            captured.AddNumbers("Linear predictor (log mean)", eta)
            captured.AddNumbers("Log-scale offset", input.Offsets)
            captured.AddNumbers("Prior weight", input.Weights)
            AddDiagnostics(captured, completed.ResidualValues, input.Model.Response, means, p, input.Weights, warnings)
            captured.AddTo(tables, warnings, New RegressionDiagnosticOptions(True, options.Diagnostics.Plots),
                           "Negative binomial regression", False, plots, hold)
        End If
        If prediction IsNot Nothing AndAlso hold Is Nothing Then
            prediction.Append(tables, warnings, Predictions(prediction, completed, beta), hold)
        End If
        If hold Is Nothing AndAlso tables.Sum(Function(table) CLng(table.RowCount) * table.ColumnCount) > 10000L Then
            hold = "The complete NB2 report exceeds the Office table budget. Reduce the input or clear optional output."
            warnings.Add(New AnalysisWarning("regression.diagnostics.table-budget", hold, "output"))
        End If
        Return New NegativeBinomial2Result(input, options, RegressionConvergence.Converged, fit.FitAvailabilityCandidate,
            If(PositiveFinite(alpha), CType(alpha, Double?), Nothing),
            If(Finite(joint.LogLikelihood), CType(joint.LogLikelihood, Double?), Nothing),
            beta, means, eta, fit.DFresid, tables, warnings, hold, plots)
    End Function

    Private Shared Function Summary(input As PreparedNegativeBinomial2Input, options As NegativeBinomial2AnalysisOptions,
                                    fit As GLM_NB, joint As Nb2InferenceCandidate, native As Object(,)) As OutputTableArtifact
        Dim sampling = If(joint.UnitWeights, Nothing, "Sampling interpretation unavailable for nonunit prior weights.")
        Dim values As Object(,) = {
            {"Negative binomial regression (NB2)", "Value", "Interpretation or availability"},
            {"Link", "Log", "The mean is exp(linear predictor), including any selected log-scale offset."},
            {"Converged", fit.Converged, "Qualified finite positive local profile estimate."},
            {"Estimated NB2 dispersion α (inverse size)", Positive(joint.Alpha), "Var(Y | X) = μ + α μ²."},
            {"NB2 size θ", Positive(1.0R / joint.Alpha), "Reciprocal of estimated NB2 dispersion."},
            {"NB2 dispersion SE (joint observed)", If(joint.UnitWeights, Positive(joint.AlphaStandardError), Nothing), sampling},
            {"Log NB2 dispersion SE (delta method)", If(joint.UnitWeights, Positive(joint.LogAlphaStandardError), Nothing), sampling},
            {"GLM scale", 1.0R, "Fixed at one. NB2 dispersion is estimated separately."},
            {"Significance level", options.Alpha, "Controls coefficient confidence limits."},
            {"Retained observations", input.Model.ObservationCount, Nothing},
            {"Positive-weight observations", joint.PositiveRows, Nothing},
            {"Excluded observations", input.Omissions.Count, Nothing},
            {"Total prior weight", Safe(joint.TotalWeight), "Likelihood objective scale."},
            {"Residual degrees of freedom (physical rows minus mean parameters)", fit.DFresid, Nothing},
            {"Mean and dispersion parameter count", joint.ParameterCount, "Includes one estimated dispersion parameter."},
            {"Weighted log likelihood (full NB2 mass)", Safe(joint.LogLikelihood), "Includes factorial constants."},
            {"Residual deviance (unweighted row sum)", Deviance(CDbl(native(3, 0))), DevianceStatus(CDbl(native(3, 0)))},
            {"Null deviance (unweighted row sum)", Deviance(CDbl(native(2, 0))), DevianceStatus(CDbl(native(2, 0)))},
            {"AIC", Safe(joint.AIC), sampling},
            {"BIC", Safe(joint.BIC), If(joint.UnitWeights, "Sample size is the number of positive unit-weight observations.", sampling)},
            {"AICc", Nothing, "An NB2 small-sample correction is unestablished."},
            {"Likelihood-ratio p-value", Nothing, "The null model has no re-estimated dispersion. No Poisson boundary p-value is supplied."},
            {"Profile evaluations", native(16, 0), "Number of conditional mean/profile evaluations within this fit."},
            {"Maximum normalized joint score", Safe(CDbl(native(17, 0))), "Native selected-profile convergence measure."},
            {"Maximum iterations setting", options.MaximumIterations, Nothing},
            {"Convergence tolerance setting", options.Epsilon, Nothing}
        }
        Return New OutputTableArtifact(Prefix & "fit", New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1))
    End Function

    Private Shared Function Coefficients(input As PreparedNegativeBinomial2Input, options As NegativeBinomial2AnalysisOptions,
                                         completed As NbConsumerStateCandidate, joint As Nb2InferenceCandidate,
                                         warnings As List(Of AnalysisWarning), ByRef hold As String) As OutputTableArtifact
        Dim names = input.Model.PredictorNames, beta = completed.Coefficients, se = completed.StandardErrors
        Dim values(names.Count, 14) As Object
        Dim headers = {"Coefficient", "Estimate", "exp(estimate)", "Conditional SE", "Joint SE", "Joint CI lower", "Joint CI upper",
                       "Joint P-value", "exp(joint CI lower)", "exp(joint CI upper)", "Interpretation or availability",
                       "Conditional Z", "Conditional P-value", "Conditional CI lower", "Conditional CI upper"}
        For i As Integer = 0 To headers.Length - 1
            values(0, i) = headers(i)
        Next
        Dim conditionalP As Double() = Nothing, conditionalZ As Double() = Nothing
        Dim conditionalLower As Double() = Nothing, conditionalUpper As Double() = Nothing
        If joint.UnitWeights AndAlso beta.Length = se.Length Then
            Dim conditional As New LMresult With {.alpha = options.Alpha, .Coeffs_est = beta, .Coeffs_SEs = se}
            conditionalP = conditional.Coeffs_PvaluesZ
            conditionalZ = conditional.Coeffs_Zstat
            If 1.0R - options.Alpha / 2.0R < 1.0R Then
                conditionalLower = conditional.Coeffs_CIlowZ
                conditionalUpper = conditional.Coeffs_CIhighZ
            End If
        End If
        Dim missingEffect = False, missingTail = False, missingConditionalLimit = False
        For j As Integer = 0 To names.Count - 1
            Dim row = j + 1
            values(row, 0) = names(j)
            If j >= beta.Length Then Continue For
            values(row, 1) = Safe(beta(j))
            values(row, 2) = Positive(Math.Exp(beta(j)))
            missingEffect = missingEffect OrElse values(row, 2) Is Nothing
            Dim explanation = If(input.Model.IncludesIntercept AndAlso j = 0,
                "Mean when all non-intercept design columns and the offset are zero.",
                "Mean multiplier for a one-unit change in this design column, holding the others and offset fixed.")
            If Not joint.UnitWeights Then
                values(row, 10) = explanation & " Sampling inference is unavailable for nonunit prior weights."
                Continue For
            End If
            values(row, 3) = If(j < se.Length, Positive(se(j)), Nothing)
            If values(row, 3) IsNot Nothing AndAlso conditionalP IsNot Nothing Then
                values(row, 11) = Safe(conditionalZ(j))
                values(row, 12) = Positive(conditionalP(j))
                If conditionalLower IsNot Nothing Then
                    values(row, 13) = Safe(conditionalLower(j))
                    values(row, 14) = Safe(conditionalUpper(j))
                End If
                missingConditionalLimit = missingConditionalLimit OrElse values(row, 13) Is Nothing OrElse values(row, 14) Is Nothing
            End If
            Dim contrast(names.Count - 1) As Double
            contrast(j) = 1.0R
            Try
                Dim inference = joint.CoefficientContrast(contrast, options.Alpha)
                If Not inference.SamplingIntervalAvailable OrElse values(row, 3) Is Nothing Then
                    Throw New InvalidOperationException("Native conditional or joint uncertainty is unavailable.")
                End If
                values(row, 4) = inference.CurvatureStandardError
                values(row, 5) = inference.Lower
                values(row, 6) = inference.Upper
                values(row, 7) = Positive(inference.TwoSidedP)
                values(row, 8) = Positive(Math.Exp(inference.Lower))
                values(row, 9) = Positive(Math.Exp(inference.Upper))
                missingEffect = missingEffect OrElse values(row, 8) Is Nothing OrElse values(row, 9) Is Nothing
                missingTail = missingTail OrElse values(row, 7) Is Nothing OrElse values(row, 12) Is Nothing
                values(row, 10) = explanation
            Catch ex As InvalidOperationException
                values(row, 10) = explanation & " Some coefficient uncertainty is unavailable at the requested confidence level."
                hold = If(hold, "The native NB2 coefficient inference could not be represented. Writing this result is unavailable.")
            End Try
        Next
        If missingEffect Then warnings.Add(New AnalysisWarning("negative-binomial-2.exponentiation-unavailable",
            "Some exponentiated values are blank because the corresponding finite positive mean multiplier cannot be represented."))
        If missingTail Then warnings.Add(New AnalysisWarning("negative-binomial-2.pvalue-unavailable",
            "Some p-values are blank because the native probability underflowed at the fitted statistic."))
        If missingConditionalLimit Then warnings.Add(New AnalysisWarning("negative-binomial-2.conditional-limit-unavailable",
            "Some conditional intervals are blank because the native fixed-dispersion interval cannot be represented at the requested confidence level."))
        Return New OutputTableArtifact(Prefix & "coefficients", New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1,
            pvalueCells:=Enumerable.Range(1, names.Count).SelectMany(Function(row) {
                New ResultTableCellAddress(row, 7), New ResultTableCellAddress(row, 12)}).ToArray()))
    End Function

    Private Shared Function Iterations(input As PreparedNegativeBinomial2Input, options As NegativeBinomial2AnalysisOptions, beta As Double(),
                                       joint As Nb2InferenceCandidate, native As Object(,)) As OutputTableArtifact
        Dim values(beta.Length + 4, If(options.InitialValues Is Nothing, 1, 2)) As Object
        values(0, 0) = "Profile details" : values(0, 1) = "Selected profile"
        If options.InitialValues IsNot Nothing Then values(0, 2) = "Supplied initial mean coefficient"
        For i As Integer = 0 To beta.Length - 1
            values(i + 1, 0) = input.Model.PredictorNames(i)
            values(i + 1, 1) = Safe(beta(i))
            If options.InitialValues IsNot Nothing Then values(i + 1, 2) = Safe(options.InitialValues(i))
        Next
        values(beta.Length + 1, 0) = "Estimated NB2 dispersion α" : values(beta.Length + 1, 1) = Positive(joint.Alpha)
        values(beta.Length + 2, 0) = "Weighted log likelihood" : values(beta.Length + 2, 1) = Safe(joint.LogLikelihood)
        values(beta.Length + 3, 0) = "Maximum normalized joint score" : values(beta.Length + 3, 1) = Safe(CDbl(native(17, 0)))
        values(beta.Length + 4, 0) = "Completed profile evaluations" : values(beta.Length + 4, 1) = native(16, 0)
        Return New OutputTableArtifact(Prefix & "iterations", New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1))
    End Function

    Private Shared Function Covariance(suffix As String, label As String, names As String(),
                                       covarianceValues As Double(,), available As Boolean) As OutputTableArtifact
        Dim values(names.Length, names.Length) As Object
        values(0, 0) = If(available, label, label & " (sampling covariance unavailable)")
        For i As Integer = 0 To names.Length - 1
            values(i + 1, 0) = names(i)
            values(0, i + 1) = names(i)
            For j As Integer = 0 To names.Length - 1
                If available Then values(i + 1, j + 1) = Safe(covarianceValues(i, j))
            Next
        Next
        Return New OutputTableArtifact(Prefix & suffix, New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1))
    End Function

    Private Shared Sub AddDiagnostics(output As RegressionDiagnosticOutput, residuals As Object(,),
                                      y As Double(), means As Double(), rank As Integer,
                                      weights As Double(), warnings As List(Of AnalysisWarning))
        Const roundoff As Double = 0.000000000000003552713678800501R
        Dim n = residuals.GetLength(0) - 1, trace As Double = 0.0R
        Dim projection = True, unavailable = False
        For row As Integer = 1 To n
            Dim h = CDbl(residuals(row, 3))
            trace += h
            projection = projection AndAlso Finite(h) AndAlso h >= 0.0R AndAlso h <= 1.000000000001R
        Next
        projection = projection AndAlso Math.Abs(trace - rank) <= 0.000001R * rank
        For row As Integer = 1 To n
            Dim h = CDbl(residuals(row, 3))
            If Not projection Then residuals(row, 3) = Nothing
            If Not projection OrElse 1.0R - h <= roundoff OrElse (weights IsNot Nothing AndAlso weights(row - 1) = 0.0R) Then
                residuals(row, 4) = Nothing
                residuals(row, 5) = Nothing
                unavailable = True
            End If
            Dim response = y(row - 1), devianceResidual = CDbl(residuals(row, 1))
            Dim errorBound = roundoff * Math.Max(response, means(row - 1))
            ' A positive integer response at roundoff distance from its fitted mean
            ' has an NB2 deviance residual of at most the same local order.
            If Not Finite(devianceResidual) OrElse
               (response > 0.0R AndAlso Math.Abs(CDbl(residuals(row, 0))) <= errorBound AndAlso Math.Abs(devianceResidual) > errorBound) Then
                residuals(row, 1) = Nothing
                residuals(row, 4) = Nothing
                unavailable = True
            End If
            unavailable = unavailable OrElse Not Finite(CDbl(residuals(row, 2)))
        Next
        output.AddMatrixColumn(RegressionDiagnosticOutput.ResidualHeader, residuals, 0, 1)
        output.AddMatrixColumn("NB2 deviance residual (unweighted)", residuals, 1, 1)
        output.AddMatrixColumn("NB2 Pearson residual (unweighted)", residuals, 2, 1)
        output.AddMatrixColumn("Leverage (conditional on fitted dispersion)", residuals, 3, 1)
        output.AddMatrixColumn("Deviance residual / sqrt(1 - leverage)", residuals, 4, 1)
        output.AddMatrixColumn("Pearson residual / sqrt(1 - leverage)", residuals, 5, 1)
        If unavailable Then warnings.Add(New AnalysisWarning("negative-binomial-2.diagnostics-unavailable",
            "Some diagnostics are blank because a residual is numerically unresolved, a leverage or its complement is undefined, or the row has zero prior weight."))
    End Sub

    Private Shared Function Predictions(prediction As RegressionPredictionRows, completed As NbConsumerStateCandidate,
                                        beta As Double()) As Object(,)
        Dim values(prediction.Source.RowCount, 1) As Object
        values(0, 0) = "Predicted response"
        values(0, 1) = "Linear predictor"
        For row As Integer = 0 To prediction.Source.RowCount - 1
            Dim eta = UdfNumericPreparation.ComputeLinearPredictor(prediction.Expanded, row, beta, completed.IncludeIntercept, prediction.Offsets)
            Dim mean = If(Finite(eta), completed.InverseLink(eta), Double.NaN)
            values(row + 1, 0) = If(PositiveFinite(mean), mean, Double.NaN)
            values(row + 1, 1) = eta
        Next
        Return values
    End Function

    Private Shared Function DesignTable(input As PreparedNegativeBinomial2Input) As OutputTableArtifact
        Dim design = input.Model.CountDesign
        Dim table As New ResultTable
        table.AddTitle("NB2 model specification")
        table.AddHeaderTopRow({"Term", "Coefficient"})
        Dim data(input.Model.DesignColumnCount - 1, 1) As Object
        For i As Integer = 0 To input.Model.DesignColumnCount - 1
            data(i, 0) = input.ColumnEffects(i)
            data(i, 1) = input.Model.PredictorNames(i)
        Next
        table.SetBody(data)
        If design.OffsetName IsNot Nothing Then table.AddFootnote("Offset on the log scale: " & design.OffsetName)
        If design.WeightName IsNot Nothing Then table.AddFootnote("Prior weight: " & design.WeightName)
        For Each factor In input.Model.CategoricalColumns
            table.AddFootnote(factor.ColumnName & " coding: " & String.Join(", ", factor.Levels.Select(
                Function(level) level.Code.ToString("R", CultureInfo.InvariantCulture) & " = " & level.Value.DisplayText)))
        Next
        Return OutputTableArtifact.FromTable(Prefix & "design", table)
    End Function

    Private Shared Function OmissionsTable(input As PreparedNegativeBinomial2Input) As OutputTableArtifact
        Dim values(input.Omissions.Count, 2) As Object
        values(0, 0) = "Omitted worksheet row" : values(0, 1) = "Selected row" : values(0, 2) = "Reason"
        For i As Integer = 0 To input.Omissions.Count - 1
            Dim row = input.Omissions(i).Row
            values(i + 1, 0) = If(row.WorksheetRow > 0, CType(row.WorksheetRow, Object), Nothing)
            values(i + 1, 1) = row.SelectedRow
            values(i + 1, 2) = input.Omissions(i).Reason
        Next
        Return New OutputTableArtifact(Prefix & "omissions", New ResultTableOutputModel(values, headerTopRows:=1))
    End Function

    Private Shared Function Safe(value As Double) As Object
        Return If(Finite(value), CType(value, Object), Nothing)
    End Function

    Private Shared Function Deviance(value As Double) As Object
        Return If(Finite(value) AndAlso value >= 0.0R, CType(value, Object), Nothing)
    End Function

    Private Shared Function DevianceStatus(value As Double) As String
        Return If(Deviance(value) Is Nothing, "The native deviance is numerically unresolved.",
            "Descriptive deviance at the fitted dispersion.")
    End Function

    Private Shared Function Positive(value As Double) As Object
        Return If(PositiveFinite(value), CType(value, Object), Nothing)
    End Function

    Private Shared Function PositiveFinite(value As Double) As Boolean
        Return Finite(value) AndAlso value > 0.0R
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return RegressionRequestPolicy.Finite(value)
    End Function
End Class
