Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core

Friend NotInheritable Class GeeOfficeReport
    Private Sub New()
    End Sub

    Friend Shared Function Prepare(input As PreparedGeeInput, fit As GEE,
                                   Optional prediction As RegressionPredictionRows = Nothing) As GeeAnalysisResult
        Dim slots = If(fit.WorkingCorrelationUsesObservationPositions, input.Intent.Order.WithinClusterPositions.Max() + 1,
                       input.Intent.Order.DistinctVisitLabels.Length)
        Dim dense = CLng(slots + 1) * (slots + 1) <= New InputSizeLimits().MaxTotalCells
        Dim report = GeeReportPolicy.ComposeFromCore(input.Intent, fit, dense)
        Dim tables As New List(Of OutputTableArtifact) From {Specification(input, fit)}
        Dim key As String() = {"coefficients", "model", "working-correlation", "covariance-model", "covariance-robust"}
        Dim warnings As New List(Of AnalysisWarning)(report.Document.Warnings)
        Dim withheld As Boolean = False
        If Not dense Then warnings.Add(New AnalysisWarning("gee.output.working-matrix-budget",
            "The dense working-correlation output is unavailable under the Office report budget.", "output.workingCorrelation"))
        For Each table In report.Document.Tables
            Dim id As String
            If table.Index < key.Length Then
                id = key(table.Index)
            ElseIf table.Index = key.Length AndAlso input.Options.StandardError = GeeStandardError.BiasReduced Then
                id = "covariance-bias-reduced"
            Else
                Dim details = input.Options.IterationDetails AndAlso table.Index = key.Length +
                    If(input.Options.StandardError = GeeStandardError.BiasReduced, 1, 0)
                id = If(details, "iterations", "diagnostics")
            End If
            Dim model = table.Model
            If id = "coefficients" AndAlso model.Values.Cast(Of Object)().Any(Function(value) TypeOf value Is Double AndAlso Not RegressionRequestPolicy.Finite(CDbl(value))) Then
                withheld = True
            End If
            tables.Add(SafeTable(id, model))
        Next
        If input.Model.CategoricalColumns.Count > 0 Then tables.Add(FactorCoding(input))
        If input.Options.Residuals Then tables.Add(RowOutput(input, report))
        If input.Omissions.Count > 0 Then tables.Add(Omissions(input))
        Dim reason As String = Nothing
        If Not fit.Converged Then
            reason = "The GEE fit did not converge. Review the diagnostics before changing the fit controls."
            warnings.Add(New AnalysisWarning("gee.fit.nonconverged", reason, "fit"))
        ElseIf withheld Then
            reason = "Coefficient inference is unavailable for this fit. Check the model and covariance selection."
            warnings.Add(New AnalysisWarning("gee.output.inference-unavailable", reason, "output.coefficients"))
        ElseIf tables.Sum(Function(table) CLng(table.RowCount) * table.ColumnCount) > New InputSizeLimits().MaxTotalCells Then
            reason = "The complete report exceeds the Office table-write budget. Reduce the selected diagnostics or design size."
            warnings.Add(New AnalysisWarning("gee.output.write-budget", reason, "output"))
        End If
        Dim plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing
        If input.Options.Diagnostics.Requested AndAlso fit.Converged Then
            Dim intent = input.Intent
            Dim captured As New RegressionDiagnosticOutput(input.Model, report.Rows.RowIds, intent.Order.ClusteredToInputIndices)
            captured.AddNumbers(RegressionDiagnosticOutput.ObservedHeader, report.Observed)
            captured.AddFitted(report.Rows.Fitted)
            captured.AddValues("Cluster", intent.Cluster.Values.Select(Function(v) CObj(v)).ToArray())
            captured.AddNumbers("Visit label", intent.Time?.Values)
            captured.AddValues("Within-cluster position", intent.Order.WithinClusterPositions.Select(Function(i) CObj(i + 1)).ToArray())
            captured.AddNumbers("Offset", intent.MeanRequest.Offset?.Values)
            captured.AddNumbers("Case weight", report.ObservationWeights)
            Dim residual = report.Rows.Residuals
            captured.AddMatrixColumn(RegressionDiagnosticOutput.ResidualHeader, residual, 0, 1)
            captured.AddMatrixColumn("Deviance residual", residual, 1, 1)
            captured.AddMatrixColumn("Pearson residual", residual, 2, 1)
            captured.AddTo(tables, warnings, input.Options.Diagnostics, "GEE marginal response", False, plots, reason)
        End If
        If prediction IsNot Nothing AndAlso reason Is Nothing Then prediction.Append(tables, warnings,
            prediction.Means(fit.results.Coeffs_est, input.Model.IncludesIntercept, input.Intent.CreateLink()), reason)
        Return New GeeAnalysisResult(input, report, tables, warnings, reason, fit.Converged, plots)
    End Function

    Friend Shared Function Unavailable(input As PreparedGeeInput, boundary As Boolean) As GeeAnalysisResult
        Dim reason = If(boundary,
            "Automatic initialization did not establish an interior stationary Independence reference for weighted Binomial Identity. This result does not determine whether the selected correlated model has a solution. Review the design or supply valid starts.",
            "The selected GEE fit or covariance could not be established. Check the design, offsets, starts and covariance choice.")
        Dim warnings = {New AnalysisWarning(If(boundary, "gee.fit.reference-unavailable", "gee.fit.unavailable"), reason, "fit")}
        Return New GeeAnalysisResult(input, Nothing, {Specification(input, Nothing)}, warnings, reason, False)
    End Function

    Private Shared Function Specification(input As PreparedGeeInput, fit As GEE) As OutputTableArtifact
        Dim intent = input.Intent, summary = intent.AdmissionSummary, o = input.Options
        Dim output As New ResultTable
        output.AddTitle("GEE specification and observations")
        output.AddHeaderTopRow({"Setting", "Value"})
        output.SetBody(New Object(,) {
            {"Family", o.Family.ToString()}, {"Link", intent.MeanRequest.Options.Link.Value.ToString()},
            {"Working correlation", o.Correlation.ToString()}, {"Covariance estimator", intent.CoreStandardErrorName},
            {"Intercept", o.IncludeIntercept}, {"Formula", If(String.IsNullOrWhiteSpace(input.Model.NormalizedFormula), "1", input.Model.NormalizedFormula)},
            {"Cluster column", intent.Cluster.Key}, {"Visit column", If(intent.Time?.Key, "Source row order within cluster")},
            {"Offset enters linear predictor", If(intent.MeanRequest.Offset?.Key, "Omitted")},
            {"Case weight", If(intent.MeanRequest.Weights?.Key, "Omitted")}, {"Alpha", o.Alpha},
            {"Covariance scaling factor", o.ScalingFactor}, {"Use n-p correction (UseP)", o.UseP},
            {"Iteration limit", o.MaximumIterations}, {"Tolerance", o.Epsilon},
            {"Initialization", If(o.InitialValues Is Nothing, "Automatic Independence reference", "Supplied coefficients")},
            {"Fixed NB dispersion", If(o.Family = RegressionFamily.NegativeBinomial, CObj(o.Dispersion.GetValueOrDefault(1.0R)), Nothing)},
            {"Power exponent", If(o.Power.HasValue, CObj(o.Power.Value), Nothing)},
            {"Complete observations before weight exclusions", summary.OriginalAdmittedObservationCount},
            {"Effective observations", summary.EffectiveObservationCount}, {"Effective clusters", summary.EffectiveClusterCount},
            {"Sum of effective case weights", summary.SumOfCaseWeights}, {"Excluded rows", input.Omissions.Count},
            {"Converged", If(fit Is Nothing, Nothing, CObj(fit.Converged))}
        })
        Return OutputTableArtifact.FromTable("table-gee-specification", output)
    End Function

    Private Shared Function FactorCoding(input As PreparedGeeInput) As OutputTableArtifact
        Dim specs = input.Intent.MeanRequest.Primary.Effects.ToTermSpecs()
        Dim rows As New List(Of Object())()
        For Each factor In input.Model.CategoricalColumns
            Dim specification As TermSpec = Nothing
            Dim key = "V" & factor.SelectedColumn.ToString(Globalization.CultureInfo.InvariantCulture)
            specs.TryGetValue(RegressionDesignCore.MakeCategoricalEffectKey(key), specification)
            Dim reference = If(specification?.ReferenceValue, factor.Levels.Min(Function(level) level.Code))
            For Each level In factor.Levels.OrderBy(Function(item) item.Code)
                rows.Add({factor.ColumnName, level.Value.DisplayText, level.Code, level.Code = reference})
            Next
        Next
        Dim output As New ResultTable, values(rows.Count - 1, 3) As Object
        For row As Integer = 0 To rows.Count - 1
            For col As Integer = 0 To 3
                values(row, col) = rows(row)(col)
            Next
        Next
        output.AddTitle("GEE factor coding and reference levels")
        output.AddHeaderTopRow({"Predictor", "Level", "Code", "Reference"})
        output.SetBody(values)
        Return OutputTableArtifact.FromTable("table-gee-factor-coding", output)
    End Function

    Private Shared Function RowOutput(input As PreparedGeeInput, report As GeeReport) As OutputTableArtifact
        Dim ids = report.Rows.RowIds, predictions = report.Rows.Fitted, residuals = report.Rows.Residuals
        Dim intent = input.Intent, labels = intent.Cluster.Values, positions = intent.Order.WithinClusterPositions
        Dim times = intent.Time?.Values, offsets = intent.MeanRequest.Offset?.Values, weights = report.ObservationWeights
        Dim observed = report.Observed
        Dim order = Enumerable.Range(0, ids.Length).OrderBy(Function(i) input.Model.SourceRows(i).SelectedRow).ToArray()
        Dim headers As New List(Of String) From {"Source row", "Cluster", "Visit label", "Within-cluster position", "Response", "Fitted mean", "Offset", "Case weight"}
        If residuals IsNot Nothing Then
            For c As Integer = 0 To residuals.GetLength(1) - 1
                headers.Add(CStr(residuals(0, c)))
            Next
        End If
        Dim values(ids.Length - 1, headers.Count - 1) As Object
        For row As Integer = 0 To order.Length - 1
            Dim i = order(row)
            values(row, 0) = ids(i)
            values(row, 1) = labels(i)
            If times IsNot Nothing Then values(row, 2) = times(i)
            values(row, 3) = positions(i) + 1
            values(row, 4) = observed(i)
            If predictions IsNot Nothing Then values(row, 5) = predictions(i, 0)
            If offsets IsNot Nothing Then values(row, 6) = offsets(i)
            If weights IsNot Nothing Then values(row, 7) = weights(i)
            If residuals Is Nothing Then Continue For
            For c As Integer = 0 To residuals.GetLength(1) - 1
                values(row, c + 8) = residuals(i + 1, c)
            Next
        Next
        Dim output As New ResultTable
        output.AddTitle("GEE fitted means and residuals")
        output.AddHeaderTopRow(headers.ToArray())
        output.SetBody(values)
        Return SafeTable("rows", output.ToOutputModel())
    End Function

    Private Shared Function Omissions(input As PreparedGeeInput) As OutputTableArtifact
        Dim rows = input.Omissions.OrderBy(Function(o) o.Row.SelectedRow).ToArray()
        Dim values(rows.Length - 1, 1) As Object
        For i As Integer = 0 To rows.Length - 1
            values(i, 0) = If(rows(i).Row.WorksheetRow > 0, rows(i).Row.WorksheetRow, rows(i).Row.SelectedRow)
            values(i, 1) = rows(i).Reason
        Next
        Dim output As New ResultTable
        output.AddTitle("Excluded GEE observations")
        output.AddHeaderTopRow({"Source row", "Reason"})
        output.SetBody(values)
        Return OutputTableArtifact.FromTable("table-gee-omissions", output)
    End Function

    Private Shared Function SafeTable(id As String, source As ResultTableOutputModel) As OutputTableArtifact
        Dim values = DirectCast(source.Values.Clone(), Object(,))
        For row As Integer = 0 To values.GetLength(0) - 1
            For col As Integer = 0 To values.GetLength(1) - 1
                If TypeOf values(row, col) Is Double AndAlso Not RegressionRequestPolicy.Finite(CDbl(values(row, col))) Then values(row, col) = Nothing
            Next
        Next
        Return New OutputTableArtifact("table-gee-" & id, New ResultTableOutputModel(values,
            source.HeaderTopRows, source.HeaderLeftColumns, source.FooterRows, source.PvalueColumns,
            source.TitleRows, source.IsResultTable, source.PvalueCells))
    End Function
End Class
