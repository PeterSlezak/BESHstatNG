Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Public NotInheritable Class RegressionSelectionReport
    Private Sub New()
    End Sub

    Public Shared Function Formula(model As RegressionEffectModel) As String
        Return String.Join(" + ", {If(model.IncludeIntercept, "1", "0")}.Concat(
            model.Effects.Select(Function(effect) If(effect.Spec.DisplayNameForCoef, effect.Key))))
    End Function

    Public Shared Function Tables(selection As RegressionSelection, excluded As Integer) As IReadOnlyList(Of ResultTable)
        Dim run = selection.Result, options = selection.Options
        Dim final = run.Path.Last(), initial = run.Path(0)
        Dim display = selection.Upper.Effects.ToDictionary(Function(effect) effect.Key, Function(effect) If(effect.Spec.DisplayNameForCoef, effect.Key), StringComparer.Ordinal)
        Dim summary As New ResultTable()
        summary.AddTitle("Model selection")
        summary.AddHeaderLeftRow({"Direction", "Criterion", "Convention", "Observations", "Excluded rows", "Final parameters",
            "Upper terms", "Protected terms", "Initial terms", "Final formula", "Fit attempts", "Cache hits", "Accepted moves", "Stopped",
            "Working sample", "Fixed inflation formula", "Fixed NB dispersion", "Fixed Power exponent", "Omitted trace entries"})
        summary.SetBody(New Object(,) {{options.Direction.ToString()}, {Criterion(options)}, {Convention(options.Criterion)},
            {final.Fit.Observations}, {excluded}, {final.Fit.ParameterCount},
            {Terms(display, display.Keys)}, {Terms(display, options.Forced)}, {Terms(display, initial.Terms)},
            {Formula(selection.Selected)}, {run.FitAttempts}, {run.CacheHits}, {run.Path.Count - 1}, {run.StopReason.ToString()},
            {"Every compared model uses the same ordered rows and roles."},
            {If(selection.FixedComponent Is Nothing, Nothing, Formula(selection.FixedComponent))},
            {selection.FixedDispersion}, {selection.FixedPower}, {run.OmittedTraceEntries}})
        summary.AddFootnote(RegressionSelection.InferenceWarning)
        If run.OmittedTraceEntries <> 0 Then summary.AddFootnote(
            run.OmittedTraceEntries.ToString(CultureInfo.InvariantCulture) & " further trace entries exceeded the 5,000-entry retained trace limit. Search completion is reported separately.")
        Dim result As New List(Of ResultTable) From {summary, Trace("Accepted selection path", run.Path, display)}
        If run.Trace.Count > 0 Then result.Add(Trace("Considered moves", run.Trace, display))
        Return result.AsReadOnly()
    End Function

    Friend Shared Sub AppendOutput(items As List(Of OutputArtifact), model As SpreadsheetModelInput, Optional jointExcluded As Integer? = Nothing)
        If model?.Selection Is Nothing Then Return
        Dim excluded = jointExcluded.GetValueOrDefault(If(model.LinearDesign?.Omissions.Count, If(model.CountDesign?.Omissions.Count, 0)))
        Dim ids = {"table-regression-selection", "table-regression-selection-path", "table-regression-selection-trace"}
        Dim headings = {"Model selection", "Accepted selection path", "Considered moves"}
        Dim tables = RegressionSelectionReport.Tables(model.Selection, excluded)
        Dim diagnostics As New List(Of OutputArtifact) From {
            New OutputDiagnosticArtifact("regression-selection-warning", OutputDiagnosticSeverity.Warning,
                "regression.selection.exploratory", RegressionSelection.InferenceWarning, "options.selection")}
        For i As Integer = 0 To tables.Count - 1
            diagnostics.Add(New OutputTableArtifact(ids(i), tables(i).ToOutputModel(), headings(i)))
        Next
        items.InsertRange(0, diagnostics)
    End Sub

    Private Shared Function Trace(title As String, moves As IReadOnlyList(Of StepwiseMove), labels As Dictionary(Of String, String)) As ResultTable
        Dim table As New ResultTable()
        table.AddTitle(title)
        table.AddHeaderTopRow({"Step", "Action", "Term", "Term IDs", "Model", "n", "K", "df change", "Score", "Score change", "Statistic", "p", "Status"})
        Dim body(moves.Count - 1, 12) As Object
        For i As Integer = 0 To moves.Count - 1
            Dim move = moves(i)
            body(i, 0) = move.StepNumber
            body(i, 1) = If(move.Term Is Nothing, If(move.StepNumber = 0, "Start", "Stay"), If(move.Adding, "Add", "Drop"))
            body(i, 2) = If(move.Term Is Nothing, Nothing, labels(move.Term))
            body(i, 3) = String.Join(" | ", move.Terms)
            body(i, 4) = Terms(labels, move.Terms)
            body(i, 5) = move.Fit?.Observations
            body(i, 6) = move.Fit?.ParameterCount
            body(i, 7) = move.Degrees
            body(i, 8) = FiniteCell(move.Score)
            body(i, 9) = FiniteCell(move.Difference)
            body(i, 10) = FiniteCell(move.Statistic)
            body(i, 11) = FiniteCell(move.Probability)
            body(i, 12) = If(move.Reason, "Available")
        Next
        table.SetBody(body)
        Return table
    End Function

    Private Shared Function Terms(labels As Dictionary(Of String, String), ids As IEnumerable(Of String)) As String
        Return String.Join(" + ", ids.Select(Function(id) labels(id)))
    End Function

    Private Shared Function FiniteCell(value As Double) As Object
        Return If(RegressionRequestPolicy.Finite(value), CObj(value), Nothing)
    End Function

    Private Shared Function Criterion(options As StepwiseOptions) As String
        Select Case options.Criterion
            Case StepwiseCriterion.Aic : Return "AIC"
            Case StepwiseCriterion.Bic : Return "BIC"
            Case StepwiseCriterion.Aicc : Return "AICc"
            Case StepwiseCriterion.CustomPenalty : Return "Custom k = " & options.Penalty.ToString("R", CultureInfo.InvariantCulture)
            Case StepwiseCriterion.AdjustedRSquared : Return "Adjusted R-squared"
            Case Else : Return "Entry " & options.Entry.ToString("R", CultureInfo.InvariantCulture) & ", removal " &
                options.Removal.ToString("R", CultureInfo.InvariantCulture)
        End Select
    End Function

    Private Shared Function Convention(criterion As StepwiseCriterion) As String
        If criterion = StepwiseCriterion.Threshold Then Return "Whole-term partial F or likelihood-ratio test"
        If criterion = StepwiseCriterion.AdjustedRSquared Then Return "Maximize adjusted R-squared"
        Return "Minimize negative twice the fitted log likelihood plus penalty. Count all estimable free parameters. NB2 and ZIP comparisons are local."
    End Function
End Class
