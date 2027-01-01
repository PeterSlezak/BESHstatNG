Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Friend NotInheritable Class PoissonLogReport
    Private Sub New()
    End Sub

    Friend Shared Function Unavailable(input As PreparedPoissonLogInput, options As PoissonLogAnalysisOptions,
                                       reason As String) As GeneralizedLinearModelResult
        Dim table = New ResultTableOutputModel(New Object(,) {{"Poisson / log", "Fit unavailable"}, {"Details", reason}})
        Return New GeneralizedLinearModelResult(input, options, RegressionConvergence.NotConverged, Nothing, Nothing, Nothing,
            New Dictionary(Of String, Double),
            New List(Of OutputTableArtifact) From {New OutputTableArtifact("table-poisson-log-status", table)},
            New List(Of AnalysisWarning) From {New AnalysisWarning("poisson-log.fit-unavailable", reason)}, reason)
    End Function

    Friend Shared Function Prepare(input As PreparedPoissonLogInput, options As PoissonLogAnalysisOptions,
                                   request As RegressionRequest, fit As GLM,
                                   Optional prediction As RegressionPredictionRows = Nothing) As GeneralizedLinearModelResult
        If Not fit.HasReportData Then Return Unavailable(input, options,
            If(fit.strError, "The shared Poisson fit did not produce inference. Check observation count, scale and estimability."))
        Dim design = input.Model.CountDesign
        Dim offsetName = If(design.OffsetName, Nothing)
        Dim weightsName = If(design.WeightName, Nothing)
        Dim native = fit.wrapResults(offsetName, weightsName)
        Dim residuals = If(options.Residuals OrElse options.Diagnostics.Plots, fit.AllResiduals, Nothing)
        Dim fitted = fit.PredictedResponses
        Dim eta = fit.LinPred
        Dim report = RegressionReportPolicy.Compose(request, native,
            New RegressionRowOutput(request.Primary.RowIds, Column(fitted), residuals), fit.Converged)
        Dim warnings = report.Document.Warnings.ToList()
        Dim tables As New List(Of OutputTableArtifact)
        Dim issues As New List(Of String)
        Dim status = report.Convergence
        If Not fit.Converged OrElse fit.bSeparation OrElse fit.bQuasiSeparation Then
            status = RegressionConvergence.NotConverged
            issues.Add("The native optimizer did not establish a finite converged fit. Review the design or iteration settings.")
        End If
        If fit.results.Coeffs_est.Any(Function(v) Not Finite(v)) OrElse
            fit.results.Coeffs_SEs.Any(Function(v) Not Finite(v) OrElse v <= 0.0R) OrElse
            fitted.Any(Function(v) Not Finite(v) OrElse v <= 0.0R) OrElse eta.Any(Function(v) Not Finite(v)) Then
            status = RegressionConvergence.NotConverged
            issues.Add("At least one fitted mean, coefficient or standard error is unavailable at the input scale.")
        End If
        If status = RegressionConvergence.Converged AndAlso Not Stationary(input, fitted) Then
            status = RegressionConvergence.NotConverged
            issues.Add("The returned iterate does not satisfy the Poisson score check. Try a tighter tolerance or review the design.")
        End If

        Dim keys As New List(Of String) From {"coefficients", "fit"}
        If options.IterationDetails Then keys.Add("iterations")
        If options.Covariance Then keys.Add("covariance")
        Dim measures As New Dictionary(Of String, Double)(StringComparer.Ordinal)
        For i As Integer = 0 To report.Document.Tables.Count - 1
            Dim table = report.Document.Tables(i).Model
            If i = 1 Then AuditFit(table, fit, input, status, warnings, issues, measures)
            If keys(i) = "covariance" AndAlso ClearNonfinite(table.Values) Then
                issues.Add("Some covariance cells are unavailable at the input scale.")
            End If
            ClearNonfinite(table.Values)
            tables.Add(New OutputTableArtifact("table-poisson-log-" & keys(i), table))
        Next
        tables.Add(RowOutput(input, fitted, eta, If(options.Residuals, residuals, Nothing), fit, warnings, issues))
        If options.Diagnostics.Plots AndAlso Not options.Residuals Then ValidateProjection(fit, warnings, issues)
        tables.Add(EffectsOutput(input))
        If input.Omissions.Count > 0 Then tables.Add(OmissionsOutput(input))
        If issues.Count > 0 Then
            warnings.Add(New AnalysisWarning("poisson-log.review", String.Join(" ", issues), "output"))
        End If
        Dim reason = If(issues.Count = 0, Nothing, issues(0))
        Dim plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing
        If options.Diagnostics.Requested Then
            Dim captured As New RegressionDiagnosticOutput(input.Model, report.Rows.RowIds)
            captured.AddNumbers(RegressionDiagnosticOutput.ObservedHeader, input.Model.Response)
            captured.AddNumbers(RegressionDiagnosticOutput.FittedHeader, fitted)
            captured.AddNumbers("Linear predictor (log count)", eta)
            captured.AddNumbers("Additive log offset", input.Offsets)
            captured.AddNumbers("Prior weight", input.Weights)
            captured.AddMatrixColumn(RegressionDiagnosticOutput.ResidualHeader, residuals, 0, 1)
            captured.AddMatrixColumn("Deviance residual", residuals, 1, 1)
            captured.AddMatrixColumn("Pearson residual", residuals, 2, 1)
            captured.AddMatrixColumn(RegressionDiagnosticOutput.LeverageHeader, residuals, 3, 1)
            captured.AddMatrixColumn(RegressionDiagnosticOutput.InfluenceHeader, residuals, 6, 1)
            captured.AddTo(tables, warnings, options.Diagnostics, "Poisson / log", False, plots, reason)
        End If
        If prediction IsNot Nothing AndAlso reason Is Nothing Then prediction.Append(tables, warnings,
            prediction.Means(fit.results.Coeffs_est, input.Model.IncludesIntercept, New Log()), reason)
        Return New GeneralizedLinearModelResult(input, options, status, SafeNumbers(fit.results.Coeffs_est),
            SafeNumbers(fitted), SafeNumbers(eta), measures, tables, warnings, reason, plots)
    End Function

    Private Shared Sub AuditFit(table As ResultTableOutputModel, fit As GLM, input As PreparedPoissonLogInput,
                                status As RegressionConvergence, warnings As List(Of AnalysisWarning), issues As List(Of String),
                                measures As Dictionary(Of String, Double))
        Dim start = table.TitleRows + table.HeaderTopRows
        If status <> RegressionConvergence.Converged Then table.Values(start + 16, 1) = Boolean.FalseString
        Dim weighted = fit.HasNonunitPoissonPriors
        For index As Integer = 6 To 8
            Dim row = start + index
            If weighted OrElse status <> RegressionConvergence.Converged OrElse CInt(table.Values(row, 2)) <= 0 Then
                table.Values(row, 3) = Nothing
            ElseIf table.Values(row, 3) Is Nothing OrElse Not Finite(CDbl(table.Values(row, 3))) OrElse
                CDbl(table.Values(row, 3)) < 0.0R OrElse CDbl(table.Values(row, 3)) > 1.0R Then
                table.Values(row, 3) = Nothing
                issues.Add("A Poisson chi-square comparison could not be verified.")
            End If
        Next
        If weighted Then warnings.Add(New AnalysisWarning("poisson-log.prior-weight-report", GLM.PoissonPriorWarning))
        If Not weighted AndAlso input.Model.ObservationCount - input.Model.DesignColumnCount <= 1 Then
            table.Values(start + 11, 1) = Nothing
            warnings.Add(New AnalysisWarning("poisson-log.aicc-unavailable",
                "AICc requires at least two residual degrees of freedom."))
        End If
        For Each index In {2, 3, 4, 6, 7, 8, 9, 10, 11, 12, 13}
            If table.Values(start + index, 1) Is Nothing Then Continue For
            Dim value = CDbl(table.Values(start + index, 1))
            If Finite(value) Then measures.Add(CStr(table.Values(start + index, 0)), value)
        Next
        If fit.ScaleSECoef <> 1.0R OrElse table.Values(start + 3, 1) Is Nothing OrElse table.Values(start + 4, 1) Is Nothing OrElse
            Not Finite(CDbl(table.Values(start + 3, 1))) OrElse Not Finite(CDbl(table.Values(start + 4, 1))) Then
            issues.Add("Native likelihood, deviance or unit dispersion could not be verified.")
        End If
    End Sub

    Private Shared Function Stationary(input As PreparedPoissonLogInput, fitted As Double()) As Boolean
        Dim x = input.Model.DesignMatrix, y = input.Model.Response
        Dim w = If(input.Weights, Enumerable.Repeat(1.0R, y.Length).ToArray())
        For j As Integer = 0 To x.GetLength(1) - 1
            Dim score As Double = 0, scale As Double = 0
            For i As Integer = 0 To y.Length - 1
                Dim wx = w(i) * x(i, j)
                score += wx * (y(i) - fitted(i))
                scale += Math.Abs(wx) * (y(i) + fitted(i))
            Next
            If Not Finite(score) OrElse Not Finite(scale) OrElse scale <= 0 OrElse Math.Abs(score) / scale > 0.00001R Then Return False
        Next
        Return True
    End Function

    Private Shared Function RowOutput(input As PreparedPoissonLogInput, fitted As Double(), eta As Double(), residuals(,) As Object,
                                      fit As GLM, warnings As List(Of AnalysisWarning), issues As List(Of String)) As OutputTableArtifact
        Dim n = input.Model.ObservationCount, response = input.Model.Response
        Dim offsets = input.Offsets, weights = input.Weights
        Dim firstResidual = 4 + If(offsets Is Nothing, 0, 1) + If(weights Is Nothing, 0, 1)
        Dim count = If(residuals Is Nothing, 0, residuals.GetLength(1))
        Dim values(n, firstResidual + count - 1) As Object
        values(0, 0) = "Worksheet row"
        values(0, 1) = "Observed " & input.Model.ResponseName
        values(0, 2) = "Linear predictor"
        values(0, 3) = "Prediction"
        Dim col = 4
        If offsets IsNot Nothing Then
            values(0, col) = "Offset: " & input.Model.CountDesign.OffsetName
            For row As Integer = 0 To n - 1 : values(row + 1, col) = offsets(row) : Next
            col += 1
        End If
        If weights IsNot Nothing Then
            values(0, col) = "Weight: " & input.Model.CountDesign.WeightName
            For row As Integer = 0 To n - 1 : values(row + 1, col) = weights(row) : Next
        End If
        For row As Integer = 0 To n - 1
            values(row + 1, 0) = RowId(input.Model.SourceRows(row))
            values(row + 1, 1) = response(row)
            values(row + 1, 2) = eta(row)
            values(row + 1, 3) = fitted(row)
        Next
        If residuals IsNot Nothing Then
            For row As Integer = 0 To n
                For j As Integer = 0 To count - 1
                    values(row, firstResidual + j) = residuals(row, j)
                Next
            Next
            ValidateProjection(fit, warnings, issues)
        End If
        If ClearNonfinite(values) Then
            warnings.Add(New AnalysisWarning("poisson-log.row-diagnostic-unavailable",
                "Some row quantities are unavailable at the input scale."))
        End If
        Return New OutputTableArtifact("table-poisson-log-rows", New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1))
    End Function

    Private Shared Sub ValidateProjection(fit As GLM, warnings As List(Of AnalysisWarning), issues As List(Of String))
        If fit.PoissonProjectionFault Then
            issues.Add("The native leverage values fail projection bounds, rank or trace checks.")
        ElseIf fit.PoissonUnitLeverage Then
            warnings.Add(New AnalysisWarning("poisson-log.unit-leverage",
                "Standardized residuals and Cook distances are unavailable where the leverage complement is zero or numerically unresolved."))
        End If
    End Sub

    Private Shared Function EffectsOutput(input As PreparedPoissonLogInput) As OutputTableArtifact
        Dim table As New ResultTable
        table.AddTitle("Model specification")
        table.AddHeaderTopRow({"Term", "Coefficient"})
        Dim data(input.Model.DesignColumnCount - 1, 1) As Object
        For i As Integer = 0 To input.Model.DesignColumnCount - 1
            data(i, 0) = input.ColumnEffects(i)
            data(i, 1) = input.Model.PredictorNames(i)
        Next
        table.SetBody(data)
        For Each factor In input.Model.CategoricalColumns
            table.AddFootnote(factor.ColumnName & " coding: " & String.Join(", ", factor.Levels.Select(
                Function(level) level.Code.ToString("R", CultureInfo.InvariantCulture) & " = " & level.Value.DisplayText)))
        Next
        Return OutputTableArtifact.FromTable("table-poisson-log-design", table)
    End Function

    Private Shared Function OmissionsOutput(input As PreparedPoissonLogInput) As OutputTableArtifact
        Dim values(input.Omissions.Count, 1) As Object
        values(0, 0) = "Omitted worksheet row"
        values(0, 1) = "Reason"
        For i As Integer = 0 To input.Omissions.Count - 1
            values(i + 1, 0) = RowId(input.Omissions(i).Row)
            values(i + 1, 1) = input.Omissions(i).Reason
        Next
        Return New OutputTableArtifact("table-poisson-log-omissions", New ResultTableOutputModel(values, headerTopRows:=1))
    End Function

    Private Shared Function Column(values As Double()) As Double(,)
        Dim result(values.Length - 1, 0) As Double
        For i As Integer = 0 To values.Length - 1 : result(i, 0) = values(i) : Next
        Return result
    End Function

    Private Shared Function RowId(row As SpreadsheetModelSourceRow) As Integer
        Return If(row.WorksheetRow > 0, row.WorksheetRow, row.SelectedRow)
    End Function

    Private Shared Function ClearNonfinite(values As Object(,)) As Boolean
        Dim found As Boolean = False
        For row As Integer = 0 To values.GetLength(0) - 1
            For col As Integer = 0 To values.GetLength(1) - 1
                If TypeOf values(row, col) Is Double AndAlso Not Finite(CDbl(values(row, col))) Then
                    values(row, col) = Nothing
                    found = True
                End If
            Next
        Next
        Return found
    End Function

    Private Shared Function SafeNumbers(values As Double()) As Double()
        Return If(values.All(AddressOf Finite), DirectCast(values.Clone(), Double()), Nothing)
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return LinearModelApplicationService.Finite(value)
    End Function
End Class
