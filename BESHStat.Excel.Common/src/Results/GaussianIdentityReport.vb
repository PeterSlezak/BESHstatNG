Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Public NotInheritable Class GaussianIdentityResult
    Implements IRegressionDiagnosticResult
    Friend Const UnsafeWriteCode As String = "gaussian-identity.unsafe-write"

    Friend Sub New(input As PreparedGaussianIdentityInput, options As GaussianIdentityAnalysisOptions,
                   status As RegressionConvergence, coefficients As Double(), fitted As Double(), df As Integer,
                   inferenceScale As Double?, tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning),
                   hold As String, Optional plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing)
        Me.Input = input
        Me.Options = options
        Me.Status = status
        Me.Coefficients = Array.AsReadOnly(If(coefficients, Array.Empty(Of Double)()))
        Me.Fitted = Array.AsReadOnly(If(fitted, Array.Empty(Of Double)()))
        Me.ResidualDegreesOfFreedom = df
        Me.InferenceScale = inferenceScale
        Me.Tables = tables.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
        Me.WriteBlockReason = hold
        DiagnosticPlots = If(plots, Array.Empty(Of OutputPlotArtifact)())
    End Sub

    Public ReadOnly Property Input As PreparedGaussianIdentityInput
    Public ReadOnly Property Options As GaussianIdentityAnalysisOptions
    Public ReadOnly Property Status As RegressionConvergence
    Public ReadOnly Property Coefficients As IReadOnlyList(Of Double)
    Public ReadOnly Property Fitted As IReadOnlyList(Of Double)
    Public ReadOnly Property ResidualDegreesOfFreedom As Integer
    Public ReadOnly Property InferenceScale As Double?
    Public ReadOnly Property Tables As IReadOnlyList(Of OutputTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
    Friend ReadOnly Property DiagnosticPlots As IReadOnlyList(Of OutputPlotArtifact) Implements IRegressionDiagnosticResult.DiagnosticPlots
End Class

Friend NotInheritable Class GaussianIdentityReport
    Private Const Prefix As String = "table-gaussian-identity-"

    Private Sub New()
    End Sub

    Friend Shared Function Unavailable(input As PreparedGaussianIdentityInput, options As GaussianIdentityAnalysisOptions,
                                       reason As String) As GaussianIdentityResult
        Dim table As New ResultTableOutputModel(New Object(,) {{"Gaussian / identity", "Fit or inference unavailable"}, {"Details", reason}})
        Return New GaussianIdentityResult(input, options, RegressionConvergence.NotConverged, Nothing, Nothing,
            input.Model.ObservationCount - input.Model.DesignColumnCount, Nothing,
            New List(Of OutputTableArtifact) From {New OutputTableArtifact(Prefix & "status", table)},
            New List(Of AnalysisWarning) From {New AnalysisWarning("gaussian-identity.fit-unavailable", reason)}, reason)
    End Function

    Friend Shared Function Prepare(input As PreparedGaussianIdentityInput, options As GaussianIdentityAnalysisOptions,
                                   fit As GLM, ids As Integer(), prediction As RegressionPredictionRows) As GaussianIdentityResult
        If Not fit.HasReportData OrElse Not fit.Converged Then
            Return Unavailable(input, options, "The Gaussian IRLS fit did not establish convergence. Check the scale or iteration settings.")
        End If
        Dim beta = fit.results.Coeffs_est, means = fit.PredictedResponses, eta = fit.LinPred
        Dim phi = fit.CoefficientInferenceScale(), n = input.Model.ObservationCount
        If beta.Length <> input.Model.DesignColumnCount OrElse means.Length <> n OrElse eta.Length <> n OrElse
           Not beta.All(AddressOf Finite) OrElse Not means.All(AddressOf Finite) OrElse Not means.SequenceEqual(eta) OrElse
           Not Stationary(input, means) Then
            Return Unavailable(input, options, "The fitted Gaussian means or score fail the identity-link consistency check. Review the numeric scale.")
        End If

        Dim inferenceAvailable = Finite(phi) AndAlso phi > 0.0R AndAlso fit.DFresid > 0 AndAlso
            fit.results.Coeffs_SEs.All(Function(se) Finite(se) AndAlso se > 0.0R)
        Dim hold = If(inferenceAvailable, Nothing,
            "Gaussian coefficient inference is unavailable because the residual scale or standard errors are unresolved.")
        Dim native = fit.wrapResults()
        Dim coefficient = native(0).ToOutputModel()
        If inferenceAvailable Then
            For r As Integer = coefficient.TitleRows + coefficient.HeaderTopRows To coefficient.RowCount - coefficient.FooterRows - 1
                For c As Integer = 2 To coefficient.ColumnCount - 1
                    inferenceAvailable = inferenceAvailable AndAlso TypeOf coefficient.Values(r, c) Is Double AndAlso
                        Finite(CDbl(coefficient.Values(r, c)))
                Next
            Next
            If Not inferenceAvailable Then hold = "Gaussian coefficient inference exceeds the available numeric scale."
        End If
        If Not inferenceAvailable Then
            For r As Integer = coefficient.TitleRows + coefficient.HeaderTopRows To coefficient.RowCount - coefficient.FooterRows - 1
                For c As Integer = 2 To coefficient.ColumnCount - 1
                    coefficient.Values(r, c) = Nothing
                Next
            Next
        End If
        Dim weights = input.Weights
        Dim nonunit = weights IsNot Nothing AndAlso weights.Any(Function(w) w <> 1.0R)
        Dim warnings As New List(Of AnalysisWarning)
        If nonunit Then warnings.Add(New AnalysisWarning("gaussian-identity.prior-weight-summary",
            "Prior weights affect the fit and coefficient scale. Deviances are descriptive unweighted row sums. Likelihood criteria, deviance tests, and Cook distance are unavailable for this weighted fit."))
        If hold IsNot Nothing Then warnings.Add(New AnalysisWarning("gaussian-identity.inference-unavailable", hold, "output"))
        Dim tables As New List(Of OutputTableArtifact) From {
            New OutputTableArtifact(Prefix & "coefficients", coefficient),
            Summary(input, fit, phi, nonunit, inferenceAvailable),
            DesignTable(input)
        }
        If options.IterationDetails Then tables.Add(New OutputTableArtifact(Prefix & "iterations", native(2).ToOutputModel()))
        If options.Covariance Then tables.Add(CovarianceTable(input, fit, phi, inferenceAvailable))
        If input.Omissions.Count > 0 Then tables.Add(OmissionsTable(input))

        Dim plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing
        If options.Residuals OrElse options.Diagnostics.Requested Then
            Dim captured As New RegressionDiagnosticOutput(input.Model, ids)
            captured.AddNumbers(RegressionDiagnosticOutput.ObservedHeader, input.Model.Response)
            captured.AddNumbers(RegressionDiagnosticOutput.FittedHeader, means)
            captured.AddNumbers("Linear predictor (identity)", eta)
            captured.AddNumbers("Additive offset (response units)", input.Offsets)
            captured.AddNumbers("Prior weight", weights)
            AddDiagnostics(captured, fit.AllResiduals, input.Model.DesignColumnCount, nonunit, inferenceAvailable, warnings)
            Dim presentation = New RegressionDiagnosticOptions(True, options.Diagnostics.Plots)
            captured.AddTo(tables, warnings, presentation, "Gaussian / identity", False, plots, hold)
        End If
        If prediction IsNot Nothing AndAlso hold Is Nothing Then
            prediction.Append(tables, warnings, prediction.Means(beta, input.Model.IncludesIntercept, New Identity()), hold)
        End If
        If hold Is Nothing AndAlso tables.Sum(Function(table) CLng(table.Model.RowCount) * table.Model.ColumnCount) > 10000L Then
            hold = "The complete Gaussian GLM report exceeds the Office table budget. Reduce the input or clear optional output."
            warnings.Add(New AnalysisWarning("regression.diagnostics.table-budget", hold, "output"))
        End If
        Return New GaussianIdentityResult(input, options, RegressionConvergence.Converged, beta, means, fit.DFresid,
            If(inferenceAvailable, CType(phi, Double?), Nothing), tables, warnings, hold, plots)
    End Function

    Private Shared Function Stationary(input As PreparedGaussianIdentityInput, means As Double()) As Boolean
        Dim x = input.Model.DesignMatrix, y = input.Model.Response, offsets = input.Offsets, weights = input.Weights
        For j As Integer = 0 To x.GetLength(1) - 1
            Dim score As Double = 0.0R, magnitude As Double = 0.0R
            For i As Integer = 0 To y.Length - 1
                Dim weight = If(weights Is Nothing, 1.0R, weights(i))
                If weight = 0.0R Then Continue For
                Dim wx = weight * x(i, j), offset = If(offsets Is Nothing, 0.0R, offsets(i))
                score += wx * (y(i) - means(i))
                magnitude += Math.Abs(wx) * (Math.Abs(y(i) - offset) + Math.Abs(means(i) - offset))
            Next
            If Not Finite(score) OrElse Not Finite(magnitude) OrElse Math.Abs(score) > 0.00001R * magnitude Then Return False
        Next
        Return True
    End Function

    Private Shared Function Summary(input As PreparedGaussianIdentityInput, fit As GLM, phi As Double,
                                    nonunit As Boolean, inference As Boolean) As OutputTableArtifact
        Dim weights = input.Weights
        Dim native = fit.results.ModelTableVals
        Dim rows As New List(Of Object()) From {
            New Object() {"Family", "Gaussian", Nothing, Nothing},
            New Object() {"Link", "Identity", Nothing, Nothing},
            New Object() {"Retained observations", input.Model.ObservationCount, Nothing, Nothing},
            New Object() {"Positive-weight observations", If(weights Is Nothing, input.Model.ObservationCount, weights.Count(Function(w) w > 0.0R)), Nothing, Nothing},
            New Object() {"Excluded observations", input.Omissions.Count, Nothing, Nothing},
            New Object() {"Residual degrees of freedom (physical rows minus rank)", fit.DFresid, Nothing, Nothing},
            New Object() {"Coefficient Pearson dispersion (prior-weighted)", If(inference, Safe(phi), Nothing), fit.DFresid, Nothing},
            New Object() {"Pearson residual sum of squares (prior-weighted)", Safe(phi * fit.DFresid), Nothing, Nothing},
            New Object() {"Null deviance (unweighted row sum)", Safe(CDbl(native(2, 0))), Nothing, Nothing},
            New Object() {"Residual deviance (unweighted row sum)", Safe(CDbl(native(3, 0))), Nothing, Nothing},
            New Object() {"Native reporting scale (unweighted Pearson)", Safe(fit.ScaleSECoef), Nothing, Nothing},
            New Object() {"Native log likelihood (Pearson scale)", If(nonunit OrElse Not inference, Nothing, Safe(fit.LogLikelihood)), Nothing, Nothing},
            New Object() {"Deviance reduction (chi-square reference)", Nothing, fit.DevianceG2df, Nothing},
            New Object() {"Native AIC (unit-scale likelihood)", If(nonunit OrElse Not inference, Nothing, Safe(fit.AIC)), Nothing, Nothing},
            New Object() {"Native AICc (unit-scale likelihood)", If(nonunit OrElse Not inference, Nothing, Safe(fit.AICc)), Nothing, Nothing},
            New Object() {"Native BIC (unit-scale likelihood)", If(nonunit OrElse Not inference, Nothing, Safe(fit.BIC)), Nothing, Nothing},
            New Object() {"IRLS iterations", native(14, 0), Nothing, Nothing},
            New Object() {"Absolute objective deviance change", Safe(CDbl(native(15, 0))), Nothing, Nothing},
            New Object() {"Converged", fit.Converged, Nothing, Nothing}
        }
        Dim testIndex = 12
        If Not nonunit AndAlso inference AndAlso fit.DevianceG2df > 0 AndAlso
           Finite(fit.DevianceG2chisq) AndAlso fit.DevianceG2chisq >= 0.0R Then
            rows(testIndex)(1) = fit.DevianceG2chisq
            rows(testIndex)(3) = Safe(Global.BESHStatNG.Core.nonparametric.BlockedChiSquareTail.Survival(fit.DevianceG2chisq, fit.DevianceG2df))
        End If
        Dim values(rows.Count, 3) As Object
        values(0, 0) = "Gaussian / identity GLM"
        values(0, 1) = "Value" : values(0, 2) = "df" : values(0, 3) = "P-value"
        For i As Integer = 0 To rows.Count - 1
            For j As Integer = 0 To 3
                values(i + 1, j) = rows(i)(j)
            Next
        Next
        Return New OutputTableArtifact(Prefix & "fit", New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1,
            pvalueCells:={New ResultTableCellAddress(testIndex + 1, 3)}))
    End Function

    Private Shared Function CovarianceTable(input As PreparedGaussianIdentityInput, fit As GLM, phi As Double,
                                            available As Boolean) As OutputTableArtifact
        Dim names = input.Model.PredictorNames, raw = fit.VarCovar
        Dim values(names.Count, names.Count) As Object
        values(0, 0) = "Coefficient covariance (Pearson-scaled)"
        For i As Integer = 0 To names.Count - 1
            values(0, i + 1) = names(i)
            values(i + 1, 0) = names(i)
            For j As Integer = 0 To names.Count - 1
                If available Then values(i + 1, j + 1) = Safe(raw(i, j) * phi)
            Next
        Next
        Return New OutputTableArtifact(Prefix & "covariance", New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1))
    End Function

    Private Shared Sub AddDiagnostics(output As RegressionDiagnosticOutput, residuals As Object(,), rank As Integer,
                                      nonunit As Boolean, inference As Boolean, warnings As List(Of AnalysisWarning))
        output.AddMatrixColumn(RegressionDiagnosticOutput.ResidualHeader, residuals, 0, 1)
        output.AddMatrixColumn("Deviance residual (unweighted)", residuals, 1, 1)
        output.AddMatrixColumn("Pearson residual (unweighted)", residuals, 2, 1)
        Dim n = residuals.GetLength(0) - 1, trace As Double = 0.0R
        Dim projection = True, unavailable = False
        For i As Integer = 1 To n
            Dim h = CDbl(residuals(i, 3))
            projection = projection AndAlso Finite(h) AndAlso h >= 0.0R AndAlso h <= 1.000000000001R
            trace += h
        Next
        projection = projection AndAlso Math.Abs(trace - rank) <= 0.000001R * rank
        For i As Integer = 1 To n
            Dim h = CDbl(residuals(i, 3))
            If Not projection Then residuals(i, 3) = Nothing
            If Not projection OrElse 1.0R - h <= 0.000000000001R Then
                residuals(i, 4) = Nothing
                residuals(i, 5) = Nothing
                residuals(i, 6) = Nothing
                unavailable = True
            End If
            If nonunit OrElse Not inference Then residuals(i, 6) = Nothing
        Next
        output.AddMatrixColumn(RegressionDiagnosticOutput.LeverageHeader, residuals, 3, 1)
        output.AddMatrixColumn("Deviance residual / sqrt(1 - leverage)", residuals, 4, 1)
        output.AddMatrixColumn("Pearson residual / sqrt(1 - leverage)", residuals, 5, 1)
        output.AddMatrixColumn(RegressionDiagnosticOutput.InfluenceHeader, residuals, 6, 1)
        If unavailable Then warnings.Add(New AnalysisWarning("gaussian-identity.influence-unavailable",
            "Standardized residuals and influence are unavailable where the projection or its leverage complement is unresolved."))
    End Sub

    Private Shared Function DesignTable(input As PreparedGaussianIdentityInput) As OutputTableArtifact
        Dim design = input.Model.CountDesign
        Dim table As New ResultTable
        table.AddTitle("Model specification")
        table.AddHeaderTopRow({"Term", "Coefficient"})
        Dim data(input.Model.DesignColumnCount - 1, 1) As Object
        For i As Integer = 0 To input.Model.DesignColumnCount - 1
            data(i, 0) = input.ColumnEffects(i)
            data(i, 1) = input.Model.PredictorNames(i)
        Next
        table.SetBody(data)
        If Not String.IsNullOrEmpty(design.OffsetName) Then table.AddFootnote("Offset on the response scale: " & design.OffsetName)
        If Not String.IsNullOrEmpty(design.WeightName) Then table.AddFootnote("Prior weight: " & design.WeightName)
        For Each factor In input.Model.CategoricalColumns
            table.AddFootnote(factor.ColumnName & " coding: " & String.Join(", ", factor.Levels.Select(
                Function(level) level.Code.ToString("R", CultureInfo.InvariantCulture) & " = " & level.Value.DisplayText)))
        Next
        Return OutputTableArtifact.FromTable(Prefix & "design", table)
    End Function

    Private Shared Function OmissionsTable(input As PreparedGaussianIdentityInput) As OutputTableArtifact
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

    Private Shared Function Finite(value As Double) As Boolean
        Return RegressionRequestPolicy.Finite(value)
    End Function
End Class
