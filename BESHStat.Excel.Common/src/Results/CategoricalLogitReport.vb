Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Public NotInheritable Class CategoricalLogitResult
    Implements IRegressionDiagnosticResult
    Friend Const UnsafeWriteCode As String = "categorical-logit.unsafe-write"

    Friend Sub New(input As PreparedCategoricalLogitInput, tables As IEnumerable(Of OutputTableArtifact),
                   warnings As IEnumerable(Of AnalysisWarning), writeBlockReason As String, converged As Boolean,
                   Optional plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing)
        Me.Input = input
        Me.Tables = Array.AsReadOnly(tables.ToArray())
        Me.Warnings = Array.AsReadOnly(warnings.ToArray())
        Me.WriteBlockReason = writeBlockReason
        DiagnosticPlots = If(plots, Array.Empty(Of OutputPlotArtifact)())
        Me.Converged = converged
    End Sub
    Public ReadOnly Property Input As PreparedCategoricalLogitInput
    Public ReadOnly Property Tables As IReadOnlyList(Of OutputTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
    Friend ReadOnly Property DiagnosticPlots As IReadOnlyList(Of OutputPlotArtifact) Implements IRegressionDiagnosticResult.DiagnosticPlots
    Public ReadOnly Property Converged As Boolean
End Class

Friend NotInheritable Class CategoricalLogitReport
    Private Const Prefix As String = "table-categorical-logit-"

    Private Sub New()
    End Sub

    Public Shared Function Compose(input As PreparedCategoricalLogitInput, ordinal As OrdinalLogitModel,
                                   nominal As MultinomialLogitModel, Optional prediction As RegressionPredictionRows = Nothing) As CategoricalLogitResult
        Dim r = If(ordinal Is Nothing, nominal.results, ordinal.results)
        Dim values = r.ModelTableVals, labels = r.ModelTableLabels
        Dim index = Array.IndexOf(labels, "Converged?")
        Dim converged As Boolean = False
        If index >= 0 Then Boolean.TryParse(Convert.ToString(values(index, 0), CultureInfo.InvariantCulture), converged)
        Dim warnings As New List(Of AnalysisWarning)()
        Dim withheld As Boolean = False
        Dim fit = Sanitize(r.getModelDiagnasticTable_toPrint().ToOutputModel(), withheld)
        Dim tables = MappingTables(input)
        If Not converged Then
            tables.Add(New OutputTableArtifact(Prefix & "fit", fit))
            Dim reason = "The fitter did not converge. Coefficient inference and worksheet output are unavailable."
            warnings.Add(New AnalysisWarning("categorical-logit.nonconverged", reason, "fit"))
            Return New CategoricalLogitResult(input, tables, warnings, reason, False)
        End If

        Dim names = ParameterLabels(input)
        Dim estimates = r.Coeffs_est, standardErrors = r.Coeffs_SEs
        If estimates.Length <> names.Length OrElse standardErrors.Length <> names.Length OrElse
            estimates.Any(Function(v) Not CategoricalLogitApplicationService.Finite(v)) OrElse
            standardErrors.Any(Function(v) Not CategoricalLogitApplicationService.Finite(v) OrElse v <= 0) OrElse
            r.Coeffs_Zstat.Any(Function(v) Not CategoricalLogitApplicationService.Finite(v)) OrElse
            r.Coeffs_PvaluesZ.Any(Function(v) Not CategoricalLogitApplicationService.Finite(v) OrElse v < 0 OrElse v > 1) Then
            tables.Add(New OutputTableArtifact(Prefix & "fit", fit))
            Dim reason = "Coefficient inference is unavailable. The fitter did not supply a finite, positive standard error for every parameter."
            warnings.Add(New AnalysisWarning("categorical-logit.inference-unavailable", reason, "output.coefficients"))
            Return New CategoricalLogitResult(input, tables, warnings, reason, True)
        End If

        Dim native = If(ordinal Is Nothing, nominal.wrapResults(input.Intent.Request.Offset?.Key, input.Intent.Request.Weights?.Key),
                        ordinal.wrapResults(input.Intent.Request.Offset?.Key, input.Intent.Request.Weights?.Key))
        Dim hasOdds = input.Model.DesignColumnCount > If(input.Model.IncludesIntercept, 1, 0)
        Dim coefficient = r.CoeffsZ_toPrint()
        coefficient.AddPvalueToFormat(4)
        tables.Add(New OutputTableArtifact(Prefix & "coefficients", RelabelParameters(coefficient.ToOutputModel(), names, withheld)))
        If hasOdds Then tables.Add(Odds(input, r, names, withheld))
        tables.Add(New OutputTableArtifact(Prefix & "fit", fit))
        Dim classIndex = If(hasOdds, 3, 2)
        tables.Add(New OutputTableArtifact(Prefix & "classification", RelabelClassification(native(classIndex).ToOutputModel(), input.Levels, withheld)))
        If input.Options.IterationDetails Then
            Dim iterationNames = names.Concat({"LogLikelihood", "LogLikelihood Change"}).ToArray()
            tables.Add(New OutputTableArtifact(Prefix & "iterations", RelabelParameters(native(classIndex + 1).ToOutputModel(), iterationNames, withheld)))
        End If
        If input.Options.Covariance Then
            tables.Add(New OutputTableArtifact(Prefix & "covariance", RelabelParameters(native.Last().ToOutputModel(), names, withheld, True)))
        End If
        If input.Options.Residuals Then
            Dim residual = If(ordinal Is Nothing, nominal.wrapResiduals(), ordinal.wrapResiduals())
            Dim axes = If(ordinal Is Nothing, nominal.ResidualDiagnostics.Categories, ordinal.Residuals.Categories)
            tables.Add(ResidualTable(input, residual, axes, withheld))
        End If
        Dim writeHold As String = Nothing
        If withheld Then warnings.Add(New AnalysisWarning("categorical-logit.fields-unavailable",
            "Blank numeric cells are unavailable in the fitted model or diagnostic table.", "output"))
        If tables.Sum(Function(t) CLng(t.RowCount) * t.ColumnCount) > New InputSizeLimits().MaxTotalCells Then
            writeHold = "The complete report exceeds the Office table-write budget. Reduce the selected optional output."
            warnings.Add(New AnalysisWarning("categorical-logit.output-budget", writeHold, "output"))
        End If
        Dim plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing
        If input.Options.Diagnostics.Requested Then
            Dim residual = If(ordinal Is Nothing, nominal.ResidualDiagnostics, ordinal.Residuals)
            Dim request = input.Intent.Request
            Dim captured As New RegressionDiagnosticOutput(input.Model, request.Primary.RowIds)
            Dim levels = input.Levels
            Dim category = input.Model.CategoricalLogitDesign.Response.Select(Function(v) CObj(v.DisplayText)).ToArray()
            captured.AddValues("Observed category", category)
            captured.AddValues("Observed category key", input.Model.CategoricalLogitDesign.Response.Select(Function(v) CObj(v.Key)).ToArray())
            Dim axis = residual.Categories
            If axis.Length <> levels.Count OrElse axis.Distinct().Count() <> levels.Count OrElse
               residual.Probabilities.GetLength(0) <> input.Model.ObservationCount OrElse residual.Probabilities.GetLength(1) <> axis.Length Then
                Throw New ArgumentException("The fitted class probabilities do not match the retained level and observation axes.")
            End If
            Dim n = input.Model.ObservationCount
            Dim running(n - 1) As Double
            For j As Integer = 0 To levels.Count - 1
                Dim level = levels(j), position = Array.IndexOf(axis, level.Code)
                If position < 0 Then Throw New ArgumentException("The fitter returned an unexpected response level.")
                Dim probability = Enumerable.Range(0, n).Select(Function(i) residual.Probabilities(i, position)).ToArray()
                If probability.Any(Function(p) Not CategoricalLogitApplicationService.Finite(p) OrElse p < 0 OrElse p > 1) Then
                    writeHold = If(writeHold, "At least one fitted category probability is unavailable.")
                End If
                captured.AddNumbers(RegressionDiagnosticOutput.ProbabilityPrefix & level.Label, probability)
                If ordinal IsNot Nothing AndAlso j < levels.Count - 1 Then
                    For i As Integer = 0 To n - 1 : running(i) += probability(i) : Next
                    captured.AddNumbers("Cumulative probability through " & level.Label, running)
                End If
            Next
            captured.AddNumbers("Offset", request.Offset?.Values)
            captured.AddNumbers("Case weight", request.Weights?.Values)
            Dim levelMap(levels.Count, 3) As Object
            levelMap(0, 0) = "Typed category key" : levelMap(0, 1) = "Probability column"
            levelMap(0, 2) = "Effective order" : levelMap(0, 3) = "Baseline"
            For j As Integer = 0 To levels.Count - 1
                levelMap(j + 1, 0) = levels(j).Value.Key
                levelMap(j + 1, 1) = RegressionDiagnosticOutput.ProbabilityPrefix & levels(j).Label
                levelMap(j + 1, 2) = j + 1
                levelMap(j + 1, 3) = input.Baseline IsNot Nothing AndAlso input.Baseline.Code = levels(j).Code
            Next
            tables.Add(New OutputTableArtifact("table-regression-diagnostic-levels",
                New ResultTableOutputModel(levelMap, headerTopRows:=1, headerLeftColumns:=1), "Class probability keys"))
            captured.AddTo(tables, warnings, input.Options.Diagnostics,
                If(ordinal Is Nothing, "Multinomial logistic", "Ordinal logistic"), True, plots, writeHold)
        End If
        If prediction IsNot Nothing AndAlso writeHold Is Nothing Then prediction.Append(tables, warnings,
            prediction.Categorical(input, estimates), writeHold)
        Return New CategoricalLogitResult(input, tables, warnings, writeHold, True, plots)
    End Function

    Public Shared Function Unavailable(input As PreparedCategoricalLogitInput, code As String, reason As String) As CategoricalLogitResult
        Return New CategoricalLogitResult(input, MappingTables(input), {New AnalysisWarning(code, reason, "fit")}, reason, False)
    End Function

    Private Shared Function MappingTables(input As PreparedCategoricalLogitInput) As List(Of OutputTableArtifact)
        Dim kind = input.Options.Kind, intent = input.Intent
        Dim rows As Object(,) = {{"Response", input.Model.ResponseName},
            {"Link", If(kind = CategoricalLogitKind.Ordinal, "Cumulative logit", "Baseline-category logit")},
            {"Baseline", If(input.Baseline?.Label, Nothing)},
            {"Probability direction", If(kind = CategoricalLogitKind.Ordinal,
                If(intent.Reference = ReferenceCategory.First, "At or above the boundary in the original order", "At or below the boundary in the selected order"),
                "Each nonreference category relative to the baseline")},
            {"Model intercept", If(kind = CategoricalLogitKind.Ordinal, CObj("Cutpoints"), input.Options.IncludeIntercept)},
            {"Formula", If(String.IsNullOrEmpty(input.Model.NormalizedFormula), "1", input.Model.NormalizedFormula)},
            {"Effective observations", input.Model.ObservationCount}, {"Excluded rows", input.Omissions.Count},
            {"Additive offset", intent.Request.Offset?.Key}, {"Case weight", intent.Request.Weights?.Key},
            {"Alpha", input.Options.Alpha}, {"Iteration limit", input.Options.MaximumIterations}, {"Tolerance", input.Options.Epsilon}}
        Dim tables As New List(Of OutputTableArtifact) From {Table("specification", "Model specification", {"Setting", "Value"}, rows)}
        Dim coding(input.Levels.Count - 1, 3) As Object
        For i As Integer = 0 To input.Levels.Count - 1
            Dim level = input.Levels(i)
            coding(i, 0) = i + 1 : coding(i, 1) = level.Label : coding(i, 2) = level.Count
            coding(i, 3) = If(input.Baseline Is Nothing, CObj(Nothing), level.Code = input.Baseline.Code)
        Next
        tables.Add(Table("levels", "Effective outcome levels", {"Fit order", "Typed response level", "Observations", "Baseline"}, coding))
        If input.Model.CategoricalColumns.Count > 0 Then
            Dim factors As New List(Of Object())()
            For Each factor In input.Model.CategoricalColumns
                Dim reference = input.FactorReferenceCode(factor)
                For Each level In factor.Levels
                    factors.Add({factor.ColumnName, New CategoricalLogitLevel(level.Value, 0, 0).Label, level.Code,
                        reference.HasValue AndAlso level.Code = reference.Value})
                Next
            Next
            Dim factorRows(factors.Count - 1, 3) As Object
            For i As Integer = 0 To factors.Count - 1
                For j As Integer = 0 To 3 : factorRows(i, j) = factors(i)(j) : Next
            Next
            tables.Add(Table("factors", "Predictor level coding", {"Predictor", "Typed level", "Design code", "Omitted reference"}, factorRows))
        End If
        If input.Omissions.Count > 0 Then
            Dim omitted(input.Omissions.Count - 1, 1) As Object
            For i As Integer = 0 To input.Omissions.Count - 1
                Dim item = input.Omissions(i)
                omitted(i, 0) = If(item.Row.WorksheetRow > 0, item.Row.WorksheetRow, item.Row.SelectedRow)
                omitted(i, 1) = item.Reason
            Next
            tables.Add(Table("excluded", "Excluded observations", {"Source row", "Reason"}, omitted))
        End If
        Return tables
    End Function

    Private Shared Function ParameterLabels(input As PreparedCategoricalLogitInput) As String()
        Dim predictors = input.Model.PredictorNames.ToArray()
        If input.Options.Kind = CategoricalLogitKind.Multinomial Then
            Return input.Levels.Where(Function(level) level.Code <> input.Baseline.Code).
                SelectMany(Function(level) predictors.Select(Function(name) level.Label & " vs " & input.Baseline.Label & " | " & name)).ToArray()
        End If
        Dim direction = If(input.Intent.Reference = ReferenceCategory.First, "≥", "≤")
        Return predictors.Select(Function(name) "β: " & name).Concat(input.Levels.Take(input.Levels.Count - 1).
            Select(Function(level, i) $"α{i + 1}: cutpoint for P(Y {direction} {level.Label})")).ToArray()
    End Function

    Private Shared Function Odds(input As PreparedCategoricalLogitInput, r As LMresult, names As String(),
                                 ByRef withheld As Boolean) As OutputTableArtifact
        Dim raw = r.ParameterOdds, selected As IEnumerable(Of Integer)
        If input.Options.Kind = CategoricalLogitKind.Ordinal Then
            selected = Enumerable.Range(0, input.Model.DesignColumnCount)
        Else
            selected = Enumerable.Range(0, names.Length).Where(Function(i) Not input.Model.IncludesIntercept OrElse i Mod input.Model.DesignColumnCount <> 0)
        End If
        Dim indices = selected.ToArray(), body(indices.Length - 1, 4) As Object
        For i As Integer = 0 To indices.Length - 1
            For j As Integer = 0 To 4 : body(i, j) = raw(indices(i), j) : Next
        Next
        Dim table As New ResultTable()
        table.SetBody(body)
        table.AddHeaderTopRow({"Odds ratio", "Wald χ²", "P-value", "CI lower", "CI upper"})
        table.AddHeaderLeftRow(indices.Select(Function(i) names(i)).ToArray())
        table.AddPvalueToFormat(3)
        Return New OutputTableArtifact(Prefix & "odds", Sanitize(table.ToOutputModel(), withheld))
    End Function

    Private Shared Function RelabelParameters(table As ResultTableOutputModel, names As String(), ByRef withheld As Boolean,
                                              Optional square As Boolean = False) As ResultTableOutputModel
        Dim copy = Sanitize(table, withheld)
        Dim top = copy.TitleRows + copy.HeaderTopRows
        For i As Integer = 0 To names.Length - 1
            copy.Values(top + i, 0) = names(i)
            If square Then copy.Values(top - 1, copy.HeaderLeftColumns + i) = names(i)
        Next
        Return copy
    End Function

    Private Shared Function RelabelClassification(table As ResultTableOutputModel, levels As IReadOnlyList(Of CategoricalLogitLevel),
                                                  ByRef withheld As Boolean) As ResultTableOutputModel
        Dim copy = Sanitize(table, withheld), top = copy.TitleRows + copy.HeaderTopRows
        For i As Integer = 0 To levels.Count - 1
            copy.Values(top - 1, i + 1) = levels(i).Label
            copy.Values(top + i, 0) = levels(i).Label
        Next
        Return copy
    End Function

    Private Shared Function ResidualTable(input As PreparedCategoricalLogitInput, residual As Object(,), axes As Integer(),
                                          ByRef withheld As Boolean) As OutputTableArtifact
        Dim levels = input.Levels.ToDictionary(Function(level) level.Code)
        Dim rows = residual.GetLength(0) - 1, cols = residual.GetLength(1)
        Dim headers(cols) As String, body(rows - 1, cols) As Object
        headers(0) = "Source row"
        Dim groups = {"Fitted mean", "Probability", "Response residual", "Pearson residual", "Standardized Pearson residual"}
        For j As Integer = 0 To cols - 1
            headers(j + 1) = If(j < groups.Length * axes.Length,
                groups(j \ axes.Length) & " | " & levels(axes(j Mod axes.Length)).Label, CStr(residual(0, j)))
        Next
        For i As Integer = 0 To rows - 1
            Dim source = input.Model.SourceRows(i)
            body(i, 0) = If(source.WorksheetRow > 0, source.WorksheetRow, source.SelectedRow)
            For j As Integer = 0 To cols - 1 : body(i, j + 1) = residual(i + 1, j) : Next
        Next
        Dim table As New ResultTable()
        table.AddHeaderTopRow(headers)
        table.SetBody(body)
        Return New OutputTableArtifact(Prefix & "rows", Sanitize(table.ToOutputModel(), withheld))
    End Function

    Private Shared Function Table(id As String, title As String, headers As String(), body As Object(,)) As OutputTableArtifact
        Dim result As New ResultTable()
        result.AddTitle(title)
        result.AddHeaderTopRow(headers)
        result.SetBody(body)
        Return OutputTableArtifact.FromTable(Prefix & id, result)
    End Function

    Private Shared Function Sanitize(table As ResultTableOutputModel, ByRef withheld As Boolean) As ResultTableOutputModel
        Dim values = DirectCast(table.Values.Clone(), Object(,))
        For i As Integer = 0 To values.GetLength(0) - 1
            For j As Integer = 0 To values.GetLength(1) - 1
                If TypeOf values(i, j) Is Double AndAlso Not CategoricalLogitApplicationService.Finite(CDbl(values(i, j))) Then
                    values(i, j) = Nothing
                    withheld = True
                End If
            Next
        Next
        Return New ResultTableOutputModel(values, table.HeaderTopRows, table.HeaderLeftColumns, table.FooterRows,
            table.PvalueColumns, table.TitleRows, table.IsResultTable, table.PvalueCells)
    End Function
End Class
