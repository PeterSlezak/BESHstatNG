Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Text
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Public NotInheritable Class RegressionSelectionOutputLimitException
    Inherits ArgumentException

    Public Sub New()
        MyBase.New(RegressionSelectionReport.ContinuationLimitMessage)
    End Sub
End Class

Public NotInheritable Class RegressionSelectionReport
    Public Const BlockWarning As String = "Block entry can retain required parents with weak individual effects. The search is greedy and compares only the eligible neighboring models."
    Public Const ContinuationId As String = "table-regression-selection-text"
    Public Const ContinuationTitle As String = "Selection text details"
    Public Const ContinuationNotice As String = "Selection text details continues long cells. Match the table, row and column, then join the original cell and its numbered parts without inserting separators."
    Public Const ContinuationLimitMessage As String = "Increase the worksheet output limit to include the selection text details."
    Private Const CellTextLimit As Integer = 32767
    Private Sub New()
    End Sub

    Public Shared Function Formula(model As RegressionEffectModel) As String
        Return String.Join(" + ", FormulaItems(model))
    End Function

    Private Shared Function FormulaItems(model As RegressionEffectModel) As IEnumerable(Of String)
        Return {If(model.IncludeIntercept, "1", "0")}.Concat(model.Effects.Select(Function(effect) If(effect.Spec.DisplayNameForCoef, effect.Key)))
    End Function

    Public Shared Function Tables(selection As RegressionSelection, excluded As Integer) As IReadOnlyList(Of ResultTable)
        Dim run = selection.Result, options = selection.Options
        Dim final = run.Path.Last(), initial = run.Path(0)
        Dim display = selection.Upper.Effects.ToDictionary(Function(effect) effect.Key, Function(effect) If(effect.Spec.DisplayNameForCoef, effect.Key), StringComparer.Ordinal)
        Dim summary As New ResultTable()
        summary.AddTitle("Model selection")
        Dim headers As New List(Of String) From {"Direction", "Criterion", "Convention", "Observations", "Excluded rows", "Final parameters",
            "Upper terms", "Protected terms", "Initial terms", "Final formula", "Fit attempts", "Cache hits", "Accepted moves", "Stopped",
            "Working sample", "Fixed inflation formula", "Fixed NB dispersion", "Fixed Power exponent", "Omitted trace entries"}
        Dim values As New List(Of Object) From {options.Direction.ToString(), Criterion(options), Convention(options.Criterion),
            final.Fit.Observations, excluded, final.Fit.ParameterCount,
            Terms(display, display.Keys), Terms(display, options.Forced), Terms(display, initial.Terms),
            New JoinedText(FormulaItems(selection.Selected), " + "), run.FitAttempts, run.CacheHits, run.Path.Count - 1, run.StopReason.ToString(),
            "Every compared model uses the same ordered rows and roles.",
            If(selection.FixedComponent Is Nothing, Nothing, New JoinedText(FormulaItems(selection.FixedComponent), " + ")),
            selection.FixedDispersion, selection.FixedPower, run.OmittedTraceEntries}
        Dim scope = selection.CandidateScope
        If scope?.Generation IsNot Nothing Then
            Dim generation = scope.Generation
            headers.AddRange({"Two-way interactions", "Three-way interactions", "Polynomial terms", "Maximum degree",
                "Generation pool", "Generated candidate count", "Generated candidates"})
            values.AddRange(New Object() {If(generation.Pairs, "On", "Off"), If(generation.Triples, "On", "Off"), If(generation.Powers, "On", "Off"),
                If(generation.Powers, CObj(generation.Degree), Nothing), Terms(display, scope.Pool.Select(Function(effect) effect.Key)),
                scope.Generated.Count, Terms(display, scope.Generated.Select(Function(effect) effect.Key))})
        End If
        If options.BlockEntry OrElse scope?.Generation IsNot Nothing Then
            headers.Add("Hierarchical block entry")
            values.Add(If(options.BlockEntry, "On", "Off"))
            headers.Add("Upper effect count")
            values.Add(selection.Upper.Effects.Count)
        End If
        Dim body(values.Count - 1, 0) As Object
        For row = 0 To values.Count - 1
            body(row, 0) = values(row)
        Next
        summary.AddHeaderLeftRow(headers.ToArray())
        Dim continuations As New List(Of Object())
        ContinueLongCells(body, "Model selection", 1, 1, continuations)
        summary.SetBody(body)
        summary.AddFootnote(RegressionSelection.InferenceWarning)
        If options.BlockEntry Then summary.AddFootnote(BlockWarning)
        If run.OmittedTraceEntries <> 0 Then summary.AddFootnote(
            run.OmittedTraceEntries.ToString(CultureInfo.InvariantCulture) & " further trace entries exceeded the 5,000-entry retained trace limit. Search completion is reported separately.")
        Dim result As New List(Of ResultTable) From {summary, Trace("Accepted selection path", run.Path, display, options.BlockEntry, continuations)}
        If run.Trace.Count > 0 Then result.Add(Trace("Considered moves", run.Trace, display, options.BlockEntry, continuations))
        If continuations.Count > 0 Then
            summary.AddFootnote(ContinuationNotice)
            Dim details As New ResultTable()
            details.AddTitle(ContinuationTitle)
            details.AddHeaderTopRow({"Report table", "Table row", "Table column", "Text part", "Continued text"})
            Dim cells(continuations.Count - 1, 4) As Object
            For row = 0 To continuations.Count - 1
                For column = 0 To 4
                    cells(row, column) = continuations(row)(column)
                Next
            Next
            details.SetBody(cells)
            result.Add(details)
        End If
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
        Dim regularCount = If(model.Selection.Result.Trace.Count > 0, 3, 2)
        For i As Integer = 0 To regularCount - 1
            diagnostics.Add(New OutputTableArtifact(ids(i), tables(i).ToOutputModel(), headings(i)))
        Next
        If tables.Count > regularCount Then
            diagnostics.Add(New OutputTableArtifact(ContinuationId, tables(regularCount).ToOutputModel(), ContinuationTitle))
        End If
        items.InsertRange(0, diagnostics)
    End Sub

    Private Shared Function Trace(title As String, moves As IReadOnlyList(Of StepwiseMove), labels As Dictionary(Of String, String),
                                  blockEntry As Boolean, continuations As List(Of Object())) As ResultTable
        Dim table As New ResultTable()
        table.AddTitle(title)
        Dim headings = {"Step", "Action", "Term", "Term IDs", "Model", "n", "K", "df change", "Score", "Score change", "Statistic", "p", "Status"}
        If blockEntry Then headings = headings.Concat({"Added terms", "Added term IDs", "Proposal"}).ToArray()
        table.AddHeaderTopRow(headings)
        Dim body(moves.Count - 1, headings.Length - 1) As Object
        For i As Integer = 0 To moves.Count - 1
            Dim move = moves(i)
            body(i, 0) = move.StepNumber
            body(i, 1) = If(move.Term Is Nothing, If(move.StepNumber = 0, "Start", "Stay"), If(move.Adding, "Add", "Drop"))
            body(i, 2) = If(move.Term Is Nothing, Nothing, labels(move.Term))
            body(i, 3) = New JoinedText(move.Terms, " | ")
            body(i, 4) = Terms(labels, move.Terms)
            body(i, 5) = move.Fit?.Observations
            body(i, 6) = move.Fit?.ParameterCount
            body(i, 7) = move.Degrees
            body(i, 8) = FiniteCell(move.Score)
            body(i, 9) = FiniteCell(move.Difference)
            body(i, 10) = FiniteCell(move.Statistic)
            body(i, 11) = FiniteCell(move.Probability)
            body(i, 12) = If(move.Reason, "Available")
            If blockEntry Then
                If move.AddedTerms.Count > 1 Then body(i, 1) = "Add block"
                body(i, 13) = Terms(labels, move.AddedTerms)
                body(i, 14) = New JoinedText(move.AddedTerms, " | ")
                body(i, 15) = If(move.Fit Is Nothing, "Blocked", If(move.Reason Is Nothing, "Evaluated", "Unavailable"))
            End If
        Next
        ContinueLongCells(body, title, 2, 0, continuations)
        table.SetBody(body)
        Return table
    End Function

    Private Shared Function Terms(labels As Dictionary(Of String, String), ids As IEnumerable(Of String)) As JoinedText
        Return New JoinedText(ids.Select(Function(id) labels(id)), " + ")
    End Function

    Private NotInheritable Class JoinedText
        Friend Sub New(items As IEnumerable(Of String), separator As String)
            Me.Items = items
            Me.Separator = separator
        End Sub
        Friend ReadOnly Items As IEnumerable(Of String)
        Friend ReadOnly Separator As String
    End Class

    Private Shared Sub ContinueLongCells(cells As Object(,), title As String, precedingRows As Integer, precedingColumns As Integer,
                                         continuations As List(Of Object()))
        For row = 0 To cells.GetLength(0) - 1
            For column = 0 To cells.GetLength(1) - 1
                Dim text = TryCast(cells(row, column), String)
                Dim joined = TryCast(cells(row, column), JoinedText)
                If joined Is Nothing AndAlso (text Is Nothing OrElse text.Length <= CellTextLimit AndAlso
                    Not (text.Length > CellTextLimit - 64 AndAlso text.StartsWith("Requires ", StringComparison.Ordinal))) Then Continue For
                ' Leave space for the localized prefix on long hierarchy diagnostics.
                Dim limit = If(text IsNot Nothing AndAlso text.StartsWith("Requires ", StringComparison.Ordinal), CellTextLimit - 64, CellTextLimit)
                Dim parts = If(joined Is Nothing, SplitText({text}, "", limit), SplitText(joined.Items, joined.Separator))
                cells(row, column) = parts(0)
                For i = 1 To parts.Count - 1
                    continuations.Add({title, CObj(precedingRows + row + 1), CObj(precedingColumns + column + 1), CObj(i + 1), parts(i)})
                Next
            Next
        Next
    End Sub

    Friend Shared Function SplitText(items As IEnumerable(Of String), separator As String,
                                     Optional limit As Integer = CellTextLimit) As IReadOnlyList(Of String)
        Dim parts As New List(Of String)
        Dim current As New StringBuilder()
        Dim first = True
        For Each item In items
            Dim token = If(first, item, separator & item)
            first = False
            If current.Length > 0 AndAlso token.Length > limit - current.Length Then
                parts.Add(current.ToString())
                current.Clear()
            End If
            Dim offset = 0
            While token.Length - offset > limit
                Dim length = limit
                If Char.IsHighSurrogate(token(offset + length - 1)) AndAlso Char.IsLowSurrogate(token(offset + length)) Then length -= 1
                parts.Add(token.Substring(offset, length))
                offset += length
            End While
            current.Append(token, offset, token.Length - offset)
        Next
        parts.Add(current.ToString())
        Return parts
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
