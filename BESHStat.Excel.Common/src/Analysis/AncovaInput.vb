Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading

Friend NotInheritable Class AncovaObservation
    Friend Sub New(row As Integer, label As String, a As Integer, b As Integer, y As Double, x As Double())
        Me.Row = row
        Me.Label = label
        Me.A = a
        Me.B = b
        Me.Y = y
        Me.X = x
    End Sub
    Friend ReadOnly Row As Integer
    Friend ReadOnly Label As String
    Friend ReadOnly A As Integer
    Friend ReadOnly B As Integer
    Friend ReadOnly Y As Double
    Friend ReadOnly X As Double()
End Class

Friend NotInheritable Class AncovaInput
    Friend ReadOnly Language As AncovaLanguage
    Friend ReadOnly Issues As New List(Of SpreadsheetValidationIssue)
    Friend ReadOnly Omissions As New List(Of Object())
    Friend ReadOnly Rows As New List(Of AncovaObservation)
    Friend ReadOnly A As New List(Of String)
    Friend ReadOnly B As New List(Of String)
    Friend Property ColumnNames As String()
    Friend Property Reference As Double()
    Friend Property PooledReference As Double()
    Friend Property Cells As ILookup(Of (A As Integer, B As Integer), AncovaObservation)
    Friend Property SourceCount As Integer
    Friend Property Source As String

    Private Sub New(reportCulture As String)
        Language = New AncovaLanguage(reportCulture)
    End Sub

    Friend Shared Function Read(range As SpreadsheetRangeData, options As AncovaOptions, token As CancellationToken) As AncovaInput
        Dim input As New AncovaInput(options.ReportCulture)
        Dim language = input.Language
        If range Is Nothing OrElse Not CorrespondenceApplicationService.TryCaptureCoordinates(range) OrElse
            range.RowCount < 1 OrElse range.ColumnCount < 1 OrElse range.Rows Is Nothing OrElse range.Rows.Count <> range.RowCount OrElse
            range.Rows.Any(Function(row) row Is Nothing OrElse row.Count <> range.ColumnCount) Then
            input.AddIssue("range", language.Text("Select one rectangular worksheet range."))
            Return input
        End If
        Dim factors = If(options.Design = AncovaDesign.OneWay, {options.FactorA}, {options.FactorA, options.FactorB})
        Dim modelColumns = {options.Response}.Concat(factors).Concat(options.Covariates).ToArray()
        Dim roles = modelColumns.Concat(If(options.RowLabel = -1, Array.Empty(Of Integer)(), {options.RowLabel})).ToArray()
        If roles.Any(Function(role) role < 0 OrElse role >= range.ColumnCount) OrElse roles.Distinct().Count() <> roles.Length OrElse
            options.Covariates.Count = 0 Then
            input.AddIssue("roles", language.Text("Choose distinct worksheet columns for the response, factors, covariates and optional row label."))
            Return input
        End If
        If Not [Enum].IsDefined(GetType(AncovaDesign), options.Design) OrElse
            Not [Enum].IsDefined(GetType(LinearModelSumOfSquares), options.SS) OrElse
            Not [Enum].IsDefined(GetType(AncovaAdjustment), options.Adjustment) OrElse
            (options.Output And Not CType(1023, AncovaOutput)) <> AncovaOutput.None OrElse
            Not Finite(options.Alpha) OrElse options.Alpha <= 0 OrElse options.Alpha >= 1 OrElse
            options.Reference.Count <> options.Covariates.Count OrElse
            options.Reference.Any(Function(value) value.HasValue AndAlso Not Finite(value.Value)) OrElse
            (options.Output.HasFlag(AncovaOutput.FitChart) AndAlso
                (options.PlotCovariate < 0 OrElse options.PlotCovariate >= options.Covariates.Count)) Then
            input.AddIssue("options", language.Text("Check the confidence level, model choices and finite covariate reference values."))
            Return input
        End If
        Dim policy As New SpreadsheetCellPolicyOptions With {
            .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText,
            .NumericText = SpreadsheetNumericTextPolicy.Reject}
        Try
            CultureInfo.GetCultureInfo(options.NumericCulture)
        Catch ex As ArgumentException
            input.AddIssue("culture", language.Text("Choose a recognized numeric locale."))
            Return input
        End Try
        input.ColumnNames = Enumerable.Range(0, range.ColumnCount).Select(Function(i) ColumnName(range, i, options.HasHeadings)).ToArray()
        input.Source = range.QualifiedAddress
        input.SourceCount = Math.Max(0, range.RowCount - If(options.HasHeadings, 1, 0))
        Dim aKeys As New Dictionary(Of String, (Index As Integer, Kind As SpreadsheetCellKind, Raw As String))(StringComparer.Ordinal)
        Dim bKeys As New Dictionary(Of String, (Index As Integer, Kind As SpreadsheetCellKind, Raw As String))(StringComparer.Ordinal)
        Dim retainedA As New HashSet(Of Integer), retainedB As New HashSet(Of Integer)
        For rowIndex = If(options.HasHeadings, 1, 0) To range.RowCount - 1
            token.ThrowIfCancellationRequested()
            Dim row = range.Rows(rowIndex)
            Dim sheetRow = If(range.StartRow > 0, range.StartRow + rowIndex, 0)
            Dim identity = If(sheetRow > 0, sheetRow, rowIndex + 1)
            Dim missing As New List(Of String)
            Dim numeric As New Dictionary(Of Integer, Double)
            Dim a = -1, b = 0
            Dim invalid = False
            For Each col In modelColumns
                Dim cell = row(col)
                Dim message As String = Nothing
                Dim code = "numeric"
                If cell?.Kind = SpreadsheetCellKind.Number AndAlso Not Finite(cell.NumberValue) Then
                    message = language.Text("A model value is not finite.")
                Else
                    Dim value = SpreadsheetCellValuePolicy.Evaluate(cell, policy)
                    If value.IsError Then
                        code = "cell-error"
                        message = language.Text("Worksheet error ") & value.Error.RawText &
                            If(value.Error.NativeCode.Length > 0, " (" & value.Error.NativeCode & ").", ".")
                    ElseIf value.IsMissing Then
                        missing.Add(input.ColumnNames(col))
                    ElseIf col = options.FactorA OrElse col = options.FactorB Then
                        If cell.Kind <> SpreadsheetCellKind.Text AndAlso cell.Kind <> SpreadsheetCellKind.Number Then
                            code = "factor-value"
                            message = language.Text("Factor levels must be text or numeric labels.")
                        Else
                            Dim first = col = options.FactorA
                            Dim level = CaptureLevel(cell, If(first, aKeys, bKeys), If(first, input.A, input.B))
                            If first Then a = level Else b = level
                            If level < 0 Then
                                code = "ambiguous-level"
                                message = language.Text("Distinct factor levels have the same displayed label. Give the levels distinct labels.")
                            End If
                        End If
                    ElseIf value.HasNumericValue Then
                        numeric.Add(col, value.NumericValue)
                    Else
                        Dim parsed = If(cell.Kind = SpreadsheetCellKind.Text,
                            AncovaOptions.ParseNumber(cell.TextValue, options.NumericCulture), Nothing)
                        If parsed.HasValue Then
                            numeric.Add(col, parsed.Value)
                        Else
                            message = language.Text("A response or covariate requires a finite number in the selected locale.")
                        End If
                    End If
                End If
                If message IsNot Nothing Then
                    invalid = True
                    input.Issues.Add(New SpreadsheetValidationIssue("ancova." & code, SpreadsheetValidationSeverity.Error,
                        message & " " & input.ColumnNames(col), "input", rowIndex + 1, col + 1, sheetRow,
                        If(range.StartColumn > 0, range.StartColumn + col, 0)))
                End If
            Next
            Dim label = If(options.RowLabel < 0, "", Display(row(options.RowLabel)))
            If missing.Count > 0 Then
                Dim reason = language.Text("Missing ") & String.Join(", ", missing)
                input.Omissions.Add({identity, label, reason})
                If Not options.SkipIncomplete Then input.Issues.Add(New SpreadsheetValidationIssue("ancova.incomplete",
                    SpreadsheetValidationSeverity.Error, reason, "input", rowIndex + 1, worksheetRow:=sheetRow))
            ElseIf Not invalid Then
                retainedA.Add(a)
                retainedB.Add(b)
                input.Rows.Add(New AncovaObservation(identity, label, a, b, numeric(options.Response),
                    options.Covariates.Select(Function(col) numeric(col)).ToArray()))
            End If
        Next
        If input.Issues.Count > 0 Then Return input
        If input.Omissions.Count > 0 Then input.AddIssue("omitted", language.Text("{0} incomplete rows were excluded.", input.Omissions.Count), True)
        If options.Design = AncovaDesign.OneWay Then input.B.Add("")
        Dim lostA = Enumerable.Range(0, input.A.Count).Where(Function(i) Not retainedA.Contains(i)).Select(Function(i) input.A(i)).ToArray()
        Dim lostB = Enumerable.Range(0, input.B.Count).Where(Function(i) Not retainedB.Contains(i)).Select(Function(i) input.B(i)).ToArray()
        If lostA.Length > 0 Then input.AddIssue("lost-level-a", language.Text("No complete rows for A levels: ") & String.Join(", ", lostA), True)
        If options.Design <> AncovaDesign.OneWay AndAlso lostB.Length > 0 Then
            input.AddIssue("lost-level-b", language.Text("No complete rows for B levels: ") & String.Join(", ", lostB), True)
        End If
        If retainedA.Count < 2 OrElse (options.Design <> AncovaDesign.OneWay AndAlso retainedB.Count < 2) Then
            input.AddIssue("levels", language.Text("Each selected factor requires at least two retained levels."))
            Return input
        End If
        ' Compact levels in first source appearance order after disclosing excluded levels.
        Dim mapA = Compact(input.A, retainedA), mapB = Compact(input.B, retainedB)
        For i = 0 To input.Rows.Count - 1
            Dim row = input.Rows(i)
            input.Rows(i) = New AncovaObservation(row.Row, row.Label, mapA(row.A), mapB(row.B), row.Y, row.X)
        Next
        input.Cells = input.Rows.ToLookup(Function(row) (row.A, row.B))
        input.PooledReference = options.Covariates.Select(Function(col, i) Mean(input.Rows.Select(Function(r) r.X(i)))).ToArray()
        input.Reference = options.Reference.Select(Function(value, i) If(value, input.PooledReference(i))).ToArray()
        For x = 0 To input.Reference.Length - 1
            Dim k = x
            Dim limits = input.Cells.Select(Function(cell) (Low:=cell.Min(Function(r) r.X(k)), High:=cell.Max(Function(r) r.X(k)))).ToArray()
            Dim name = input.ColumnNames(options.Covariates(k))
            If limits.Min(Function(l) l.Low) = limits.Max(Function(l) l.High) Then input.AddIssue("constant", language.Text("Covariate {0} is constant.", name))
            If limits.Any(Function(l) input.Reference(k) < l.Low OrElse input.Reference(k) > l.High) Then
                input.AddIssue("extrapolation", language.Text("The reference for {0} lies outside one or more observed group ranges.", name), True)
            End If
            If limits.Max(Function(l) l.Low) > limits.Min(Function(l) l.High) Then
                input.AddIssue("nonoverlap", language.Text("The observed groups have no common range for {0}.", name), True)
            End If
        Next
        If input.Reference.Length > 1 Then input.AddIssue("joint-support", language.Text("Individual covariate ranges do not establish joint support."), True)
        If input.Cells.Any(Function(c) c.Count() <= input.Reference.Length + 1) Then
            input.AddIssue("sparse", language.Text("Some groups have few observations relative to the number of covariates."), True)
        End If
        If CLng(input.A.Count) * input.B.Count > input.Cells.Count Then
            input.AddIssue("empty-cell", If(options.Design = AncovaDesign.Crossed,
                language.Text("The crossed model requires observations in every factor combination."),
                language.Text("Some factor combinations are empty. Their adjusted means are additive-model predictions.")),
                options.Design = AncovaDesign.Additive)
        End If
        Return input
    End Function

    Private Shared Function Compact(levels As List(Of String), retained As HashSet(Of Integer)) As Dictionary(Of Integer, Integer)
        Dim indices = Enumerable.Range(0, levels.Count).Where(Function(i) retained.Contains(i)).ToArray()
        Dim labels = indices.Select(Function(i) levels(i)).ToArray()
        levels.Clear()
        levels.AddRange(labels)
        Return indices.Select(Function(i, index) (i, index)).ToDictionary(Function(p) p.i, Function(p) p.index)
    End Function

    Private Shared Function CaptureLevel(cell As SpreadsheetCellValue,
        keys As Dictionary(Of String, (Index As Integer, Kind As SpreadsheetCellKind, Raw As String)), levels As List(Of String)) As Integer
        Dim raw = Display(cell)
        Dim shown = raw.Trim().Normalize()
        Dim existing As (Index As Integer, Kind As SpreadsheetCellKind, Raw As String) = Nothing
        If keys.TryGetValue(shown, existing) Then
            Return If(existing.Kind = cell.Kind AndAlso existing.Raw = raw, existing.Index, -1)
        End If
        keys.Add(shown, (levels.Count, cell.Kind, raw))
        levels.Add(shown)
        Return levels.Count - 1
    End Function

    Friend Shared Function Display(cell As SpreadsheetCellValue) As String
        If cell Is Nothing Then Return ""
        Return If(cell.Kind = SpreadsheetCellKind.Number,
            If(cell.NumberValue = 0, "0", cell.NumberValue.ToString("R", CultureInfo.InvariantCulture)), If(cell.TextValue, ""))
    End Function

    Private Shared Function ColumnName(range As SpreadsheetRangeData, index As Integer, headings As Boolean) As String
        Dim position = If(range.StartColumn > 0, range.StartColumn + index, index + 1)
        Dim letters As String = ""
        While position > 0
            position -= 1
            letters = Convert.ToChar(65 + position Mod 26) & letters
            position \= 26
        End While
        Dim caption = If(headings, Display(range.Rows(0)(index)).Trim(), "")
        Return If(caption.Length = 0, letters, $"{caption} [{letters}]")
    End Function

    Friend Sub AddIssue(code As String, message As String, Optional warning As Boolean = False)
        Issues.Add(New SpreadsheetValidationIssue("ancova." & code,
            If(warning, SpreadsheetValidationSeverity.Warning, SpreadsheetValidationSeverity.Error), message, "input"))
    End Sub

    Friend Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Friend Shared Function Mean(values As IEnumerable(Of Double)) As Double
        Dim sample = values.ToArray()
        Dim scale = sample.Max(Function(v) Math.Abs(v))
        If scale = 0 Then Return 0
        Dim sum = 0.0, correction = 0.0
        For Each value In sample
            Dim adjusted = value / scale - correction
            Dim nextSum = sum + adjusted
            correction = (nextSum - sum) - adjusted
            sum = nextSum
        Next
        Return (sum / sample.Length) * scale
    End Function
End Class
