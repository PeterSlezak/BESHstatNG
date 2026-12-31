Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

<Flags>
Public Enum ManovaOutput
    None = 0
    ResponseTests = 1
    DefaultPairs = 2
    MarginalPairs = 4
    CellPairs = 8
    Covariance = 16
    SourceRows = 32
    Diagnostics = 64
    MeanCharts = 128
    IntervalCharts = 256
    ObservedMargins = 512
    SwapAxes = 1024
    Tukey = 2048
    CanonicalChart = 4096
    HypothesisErrorChart = 8192
    DiagnosticCharts = 16384
End Enum

Public NotInheritable Class ManovaOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional factorA As Integer = -1, Optional responses As IEnumerable(Of Integer) = Nothing,
                   Optional factorB As Integer = -1, Optional design As ManovaDesign = ManovaDesign.OneWay,
                   Optional repeated As Boolean = False, Optional hasHeadings As Boolean = True,
                   Optional skipIncomplete As Boolean = True, Optional rowLabel As Integer = -1,
                   Optional ss As ManovaSumsOfSquares = ManovaSumsOfSquares.TypeIII,
                   Optional alpha As Double = 0.05, Optional primary As ManovaCriterion = ManovaCriterion.Pillai,
                   Optional adjustment As ManovaAdjustment = ManovaAdjustment.Holm,
                   Optional output As ManovaOutput = ManovaOutput.ResponseTests Or ManovaOutput.DefaultPairs,
                   Optional contrastText As String = "", Optional culture As String = "en-US",
                   Optional plotEffect As String = "A", Optional plotX As Integer = 0, Optional plotY As Integer = 1,
                   Optional diagnosticX As Integer = 0, Optional diagnosticY As Integer = 1)
        Me.FactorA = factorA
        Me.Responses = Array.AsReadOnly(If(responses, Enumerable.Empty(Of Integer)()).ToArray())
        Me.FactorB = If(design = ManovaDesign.OneWay, -1, factorB)
        Me.Design = design
        Me.Repeated = repeated
        Me.HasHeadings = hasHeadings
        Me.SkipIncomplete = skipIncomplete
        Me.RowLabel = rowLabel
        Me.SS = ss
        Me.Alpha = alpha
        Me.Primary = primary
        Me.Adjustment = adjustment
        Me.Output = EffectiveOutput(output, design, repeated)
        Me.ContrastText = If(repeated, "", If(contrastText, ""))
        Me.Culture = If(culture, "en-US")
        Me.PlotEffect = EffectiveEffect(plotEffect, design, repeated)
        Dim he = EffectiveCoordinates(plotX, plotY, Me.Responses.Count - If(repeated, 1, 0))
        Me.PlotX = he.X
        Me.PlotY = he.Y
        Dim diagnostic = EffectiveCoordinates(diagnosticX, diagnosticY, Me.Responses.Count)
        Me.DiagnosticX = diagnostic.X
        Me.DiagnosticY = diagnostic.Y
    End Sub

    Public Shared Function EffectiveOutput(output As ManovaOutput, design As ManovaDesign, repeated As Boolean) As ManovaOutput
        If design = ManovaDesign.OneWay Then
            output = output And Not (ManovaOutput.MarginalPairs Or ManovaOutput.CellPairs Or ManovaOutput.ObservedMargins Or ManovaOutput.SwapAxes)
        End If
        If design = ManovaDesign.Additive Then output = output And Not (ManovaOutput.Tukey Or ManovaOutput.CellPairs)
        If repeated Then
            output = output And Not (ManovaOutput.MarginalPairs Or ManovaOutput.CellPairs Or ManovaOutput.Tukey Or ManovaOutput.IntervalCharts Or ManovaOutput.SwapAxes)
        End If
        Return output
    End Function

    Public Shared Function EffectiveEffect(effect As String, design As ManovaDesign, repeated As Boolean) As String
        Dim existing = If(effect, "A")
        If repeated AndAlso existing = "Occasion" Then Return existing
        Dim prefix = If(repeated, "Occasion:", "")
        If existing = prefix & "A" OrElse
            (design <> ManovaDesign.OneWay AndAlso existing = prefix & "B") OrElse
            (design = ManovaDesign.Crossed AndAlso existing = prefix & "A:B") Then Return existing
        Return If(repeated, "Occasion", "A")
    End Function

    Private Shared Function EffectiveCoordinates(x As Integer, y As Integer, width As Integer) As (X As Integer, Y As Integer)
        If x >= 0 AndAlso x < width AndAlso y >= 0 AndAlso y < width AndAlso x <> y Then Return (x, y)
        Return (0, 1)
    End Function

    Public ReadOnly Property FactorA As Integer
    Public ReadOnly Property FactorB As Integer
    Public ReadOnly Property Responses As IReadOnlyList(Of Integer)
    Public ReadOnly Property Design As ManovaDesign
    Public ReadOnly Property Repeated As Boolean
    Public ReadOnly Property HasHeadings As Boolean
    Public ReadOnly Property SkipIncomplete As Boolean
    Public ReadOnly Property RowLabel As Integer
    Public ReadOnly Property SS As ManovaSumsOfSquares
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Primary As ManovaCriterion
    Public ReadOnly Property Adjustment As ManovaAdjustment
    Public ReadOnly Property Output As ManovaOutput
    Public ReadOnly Property ContrastText As String
    Public ReadOnly Property Culture As String
    Public ReadOnly Property PlotEffect As String
    Public ReadOnly Property PlotX As Integer
    Public ReadOnly Property PlotY As Integer
    Public ReadOnly Property DiagnosticX As Integer
    Public ReadOnly Property DiagnosticY As Integer
End Class

Public NotInheritable Class ManovaResult
    Friend Sub New(output As OutputDocument, validation As SpreadsheetValidationReport, fit As ManovaFit, input As ManovaInput)
        Me.Output = output
        Me.Validation = validation
        Me.Fit = fit
        Me.Input = input
    End Sub
    Public ReadOnly Property Output As OutputDocument
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property Fit As ManovaFit
    Friend ReadOnly Property Input As ManovaInput
End Class

Public NotInheritable Class ManovaApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Evaluate(source As SpreadsheetRangeData, options As ManovaOptions, validateOnly As Boolean,
                                    Optional token As CancellationToken = Nothing) As ManovaResult
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        Dim input = ManovaInput.Read(source, options, token)
        Dim validation As New SpreadsheetValidationReport(input.Issues)
        If validation.HasErrors Then Return New ManovaResult(Nothing, validation, Nothing, input)
        Dim planned = ParseContrasts(input.FactorKeys, options, token, validation)
        If validation.HasErrors Then Return New ManovaResult(Nothing, validation, Nothing, input)
        Dim fit As ManovaFit = Nothing
        If Not validateOnly Then
            Dim y(input.Rows.Count - 1, options.Responses.Count - 1) As Double
            For i = 0 To input.Rows.Count - 1
                token.ThrowIfCancellationRequested()
                For j = 0 To y.GetUpperBound(1)
                    y(i, j) = input.Rows(i).Values(j)
                Next
            Next
            Try
                fit = ManovaFit.Fit(y, input.Rows.Select(Function(row) row.A).ToArray(), input.A.Count,
                                    input.Rows.Select(Function(row) row.B).ToArray(), input.B.Count, options.Design, token)
            Catch ex As ArgumentException
                input.Issue("fit", ex.Message)
                Return New ManovaResult(Nothing, New SpreadsheetValidationReport(input.Issues), Nothing, input)
            End Try
        End If
        Return New ManovaResult(New ManovaReport(input, fit, options, planned, token).Build(), validation, fit, input)
    End Function

    Public Shared Function Run(source As SpreadsheetRangeData, options As ManovaOptions,
                               Optional token As CancellationToken = Nothing) As ManovaResult
        Dim result = Evaluate(source, options, False, token)
        If result.Validation.HasErrors Then Throw New SpreadsheetInputValidationException(result.Validation)
        Return result
    End Function

    Public Shared Function Project(retained As ManovaResult, options As ManovaOptions,
                                   Optional token As CancellationToken = Nothing) As OutputDocument
        If retained Is Nothing OrElse retained.Fit Is Nothing Then Throw New ArgumentException("Run the model first.")
        Dim input = retained.Input
        Dim original = input.Options
        If options Is Nothing OrElse options.Design <> original.Design OrElse options.Repeated <> original.Repeated OrElse
            options.FactorA <> original.FactorA OrElse options.FactorB <> original.FactorB OrElse
            options.HasHeadings <> original.HasHeadings OrElse options.SkipIncomplete <> original.SkipIncomplete OrElse
            options.RowLabel <> original.RowLabel OrElse Not options.Responses.SequenceEqual(original.Responses) Then
            Throw New ArgumentException("The selected source roles or design changed. Run the model again.")
        End If
        ManovaInput.ValidateOptions(options)
        Dim validation As SpreadsheetValidationReport = Nothing
        Dim planned = ParseContrasts(input.FactorKeys, options, token, validation)
        If validation IsNot Nothing AndAlso validation.HasErrors Then Throw New SpreadsheetInputValidationException(validation)
        Return New ManovaReport(input, retained.Fit, options, planned, token).Build()
    End Function

    Private Shared Function ParseContrasts(keys As String(), options As ManovaOptions, token As CancellationToken,
                                           ByRef validation As SpreadsheetValidationReport) As ManovaContrast()
        If String.IsNullOrWhiteSpace(options.ContrastText) Then Return Array.Empty(Of ManovaContrast)()
        Dim sk = options.Culture.StartsWith("sk", StringComparison.OrdinalIgnoreCase)
        Dim lf = Convert.ToChar(10), cr = Convert.ToChar(13), tab = Convert.ToChar(9)
        Dim lines = options.ContrastText.Replace(cr & lf, lf).Replace(cr, lf).Split(lf)
        Dim last = lines.Length - 1
        While last > 0 AndAlso lines(last).Length = 0
            last -= 1
        End While
        Dim headings = lines(0).Split(tab)
        Dim mapping = keys.Select(Function(key) Array.IndexOf(headings, key, 1)).ToArray()
        Dim issue As SpreadsheetValidationIssue = Nothing
        Dim contrasts As New List(Of ManovaContrast)
        Dim labels As New HashSet(Of String)(StringComparer.Ordinal)
        If last < 1 OrElse headings.Length <> keys.Length + 1 OrElse mapping.Any(Function(index) index < 1) OrElse
            Not {"Contrast", "Kontrast"}.Contains(headings(0), StringComparer.OrdinalIgnoreCase) Then
            issue = ContrastIssue(If(sk, "Použite šablónu koeficientov s každou hlavičkou kombinácie práve raz.",
                                     "Use the coefficient template with each cell header exactly once."), 1, 1)
        Else
            For i = 1 To last
                token.ThrowIfCancellationRequested()
                Dim row = lines(i).Split(tab)
                If row.Length <> headings.Length OrElse String.IsNullOrWhiteSpace(row(0)) OrElse Not labels.Add(row(0)) Then
                    issue = ContrastIssue(If(sk, "Zadajte jedinečný názov a všetky koeficienty.",
                                             "Supply a unique label and all coefficients."), i + 1, 1)
                    Exit For
                End If
                Dim weights(keys.Length - 1) As Double
                For j = 0 To keys.Length - 1
                    Dim parsed = AncovaOptions.ParseNumber(row(mapping(j)), options.Culture)
                    ' The downloadable CSV and pasted worksheet decimals may use
                    ' different separators. Neither parser accepts group separators.
                    If Not parsed.HasValue Then parsed = AncovaOptions.ParseNumber(row(mapping(j)), "en-US")
                    If Not parsed.HasValue Then
                        issue = ContrastIssue(If(sk, "Koeficient musí byť konečné číslo.", "Enter a finite coefficient."), i + 1, mapping(j) + 1)
                        Exit For
                    End If
                    weights(j) = parsed.Value
                Next
                If issue IsNot Nothing Then Exit For
                Dim largest = weights.Max(Function(value) Math.Abs(value))
                If largest = 0 OrElse Math.Abs(weights.Sum(Function(value) value / largest)) >
                    1.4210854715202004E-14 * weights.Sum(Function(value) Math.Abs(value / largest)) Then
                    issue = ContrastIssue(If(sk, "Váhy musia mať súčet nula a aspoň jeden nenulový koeficient.",
                                             "Weights must sum to zero and include a nonzero coefficient."), i + 1, 1)
                    Exit For
                End If
                contrasts.Add(New ManovaContrast(row(0), weights))
            Next
        End If
        If issue Is Nothing Then Return contrasts.ToArray()
        validation = New SpreadsheetValidationReport(If(validation?.Issues, Array.Empty(Of SpreadsheetValidationIssue)()).Concat({issue}))
        Return Array.Empty(Of ManovaContrast)()
    End Function

    Private Shared Function ContrastIssue(message As String, row As Integer, column As Integer) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue("manova.planned", SpreadsheetValidationSeverity.Error,
            $"[{row}, {column}] {message}", "contrast", row, column)
    End Function
End Class

Friend NotInheritable Class ManovaInput
    Friend NotInheritable Class Observation
        Friend Sub New(row As Integer, label As String, a As Integer, b As Integer, values As Double())
            Me.Row = row
            Me.Label = label
            Me.A = a
            Me.B = b
            Me.Values = values
        End Sub
        Friend ReadOnly Row As Integer
        Friend ReadOnly Label As String
        Friend ReadOnly A As Integer
        Friend ReadOnly B As Integer
        Friend ReadOnly Values As Double()
    End Class

    Friend ReadOnly Options As ManovaOptions
    Friend ReadOnly Rows As New List(Of Observation)
    Friend ReadOnly Omissions As New List(Of Object())
    Friend ReadOnly Issues As New List(Of SpreadsheetValidationIssue)
    Friend ReadOnly A As New List(Of String)
    Friend ReadOnly B As New List(Of String)
    Friend Property ColumnNames As String()
    Friend Property Source As String
    Friend Property SourceCount As Integer
    Friend Property ResidualDf As Integer
    Friend Property Counts As Integer()
    Friend Property FactorKeys As String()

    Private Sub New(options As ManovaOptions)
        Me.Options = options
    End Sub

    Friend Sub Issue(code As String, message As String, Optional warning As Boolean = False, Optional row As Integer = 0,
                     Optional column As Integer = 0, Optional sheetRow As Integer = 0, Optional sheetColumn As Integer = 0)
        Issues.Add(New SpreadsheetValidationIssue("manova." & code,
                   If(warning, SpreadsheetValidationSeverity.Warning, SpreadsheetValidationSeverity.Error),
                   message, "input", row, column, sheetRow, sheetColumn))
    End Sub

    Friend Shared Sub ValidateOptions(options As ManovaOptions)
        If Not (options.Alpha > 0 AndAlso options.Alpha < 1) OrElse
            Not [Enum].IsDefined(GetType(ManovaDesign), options.Design) OrElse
            Not [Enum].IsDefined(GetType(ManovaSumsOfSquares), options.SS) OrElse
            Not [Enum].IsDefined(GetType(ManovaCriterion), options.Primary) OrElse
            Not [Enum].IsDefined(GetType(ManovaAdjustment), options.Adjustment) OrElse
            (CInt(options.Output) And Not (CInt(ManovaOutput.DiagnosticCharts) * 2 - 1)) <> 0 Then Throw New ArgumentException("Check the design, inference and confidence options.")
    End Sub

    Friend Shared Function Read(range As SpreadsheetRangeData, options As ManovaOptions, token As CancellationToken) As ManovaInput
        Dim input As New ManovaInput(options)
        Try
            ValidateOptions(options)
            CultureInfo.GetCultureInfo(options.Culture)
        Catch ex As ArgumentException
            input.Issue("options", ex.Message)
            Return input
        End Try
        token.ThrowIfCancellationRequested()
        If range Is Nothing OrElse Not CorrespondenceApplicationService.TryCaptureCoordinates(range) OrElse
            range.RowCount < 1 OrElse range.ColumnCount < 1 OrElse range.Rows Is Nothing OrElse range.Rows.Count <> range.RowCount OrElse
            range.Rows.Any(Function(row) row Is Nothing OrElse row.Count <> range.ColumnCount) Then
            input.Issue("range", input.T("Select the worksheet data.", "Vyberte údaje hárka."))
            Return input
        End If
        Dim two = options.Design <> ManovaDesign.OneWay
        Dim factors = If(two, {options.FactorA, options.FactorB}, {options.FactorA})
        Dim roles = factors.Concat(options.Responses).Concat(
            If(options.RowLabel = -1, Array.Empty(Of Integer)(), {options.RowLabel})).ToArray()
        If options.Responses.Count < 2 OrElse roles.Distinct().Count() <> roles.Length OrElse
            roles.Any(Function(role) role < 0 OrElse role >= range.ColumnCount) Then
            input.Issue("roles", input.T("Choose distinct columns and at least two responses or occasions. For one ordinary response use ANOVA.",
                                         "Vyberte odlišné stĺpce a aspoň dve odozvy alebo merania. Pri jednej odozve použite ANOVA."))
            Return input
        End If
        Dim policy As New SpreadsheetCellPolicyOptions With {.MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText}
        Dim first = If(options.HasHeadings, 1, 0)
        input.SourceCount = range.RowCount - first
        input.Source = range.QualifiedAddress
        Dim physical = range.LinearModelPhysicalColumns
        Dim columns = Enumerable.Range(0, range.ColumnCount).Select(Function(i) If(physical IsNot Nothing AndAlso
            physical.Length = range.ColumnCount, physical(i), Math.Max(1, range.StartColumn) + i)).ToArray()
        input.ColumnNames = columns.Select(Function(col, i) ColumnCaption(col, If(first = 1, range.Rows(0)(i), Nothing))).ToArray()
        Dim aKeys As New Dictionary(Of String, (Index As Integer, Kind As SpreadsheetCellKind, Raw As String))(StringComparer.Ordinal)
        Dim bKeys As New Dictionary(Of String, (Index As Integer, Kind As SpreadsheetCellKind, Raw As String))(StringComparer.Ordinal)
        Dim ids As New HashSet(Of (Kind As SpreadsheetCellKind, Label As String))
        If Not two Then input.B.Add("")
        For i = first To range.RowCount - 1
            token.ThrowIfCancellationRequested()
            Dim row = range.Rows(i)
            Dim sheetRow = Math.Max(1, range.StartRow) + i
            Dim label = If(options.RowLabel < 0, "", AncovaInput.Display(row(options.RowLabel)))
            Dim missing As New List(Of String)
            Dim invalid = False
            Dim y(options.Responses.Count - 1) As Double
            For Each col In roles
                Dim isLabel = col = options.RowLabel
                Dim cell = row(col)
                Dim value = SpreadsheetCellValuePolicy.Evaluate(cell, policy)
                Dim message As String = Nothing
                If value.IsError Then
                    message = input.T("Worksheet error", "Chyba hárka") & " " & value.Error.RawText & " " & value.Error.NativeCode
                ElseIf value.IsMissing Then
                    If Not isLabel OrElse options.Repeated Then missing.Add(input.ColumnNames(col))
                ElseIf factors.Contains(col) OrElse isLabel Then
                    If cell.Kind <> SpreadsheetCellKind.Text AndAlso
                        (cell.Kind <> SpreadsheetCellKind.Number OrElse Not AncovaInput.Finite(cell.NumberValue)) Then
                        message = input.T("Use text or a finite number as the label.", "Použite text alebo konečné číslo ako označenie.")
                    End If
                Else
                    Dim parsed As Double? = Nothing
                    If value.HasNumericValue AndAlso AncovaInput.Finite(value.NumericValue) Then
                        parsed = value.NumericValue
                    ElseIf cell?.Kind = SpreadsheetCellKind.Text Then
                        parsed = AncovaOptions.ParseNumber(cell.TextValue, options.Culture)
                    End If
                    If parsed.HasValue Then
                        Dim index = Array.IndexOf(roles, col) - factors.Length
                        y(index) = parsed.Value
                    Else
                        message = input.T("A response requires a finite number.", "Odozva musí byť konečné číslo.")
                    End If
                End If
                If message IsNot Nothing Then
                    input.Issue("value", message & " " & input.ColumnNames(col), False, i + 1, col + 1, sheetRow, columns(col))
                    invalid = True
                End If
            Next
            If missing.Count > 0 Then
                Dim reason = input.T("Missing", "Chýba") & " " & String.Join(", ", missing)
                input.Omissions.Add({sheetRow, label, reason})
                If Not options.SkipIncomplete Then input.Issue("incomplete", reason, False, i + 1, sheetRow:=sheetRow)
            End If
            If invalid OrElse missing.Count > 0 Then Continue For
            Dim ai = CaptureLevel(row(options.FactorA), aKeys, input.A)
            Dim bi = If(two, CaptureLevel(row(options.FactorB), bKeys, input.B), 0)
            If ai < 0 OrElse bi < 0 Then
                input.Issue("ambiguous-level", input.T("Distinct factor values have the same displayed label.",
                    "Rôzne hodnoty faktora majú rovnaké zobrazené označenie."), False, i + 1, sheetRow:=sheetRow)
                Continue For
            End If
            If options.Repeated AndAlso options.RowLabel >= 0 AndAlso Not ids.Add((row(options.RowLabel).Kind, label)) Then
                input.Issue("subject-key", input.T("Subject keys must be unique.", "Identifikátory subjektov musia byť jedinečné."),
                    False, i + 1, options.RowLabel + 1, sheetRow, columns(options.RowLabel))
                Continue For
            End If
            input.Rows.Add(New Observation(sheetRow, label, ai, bi, y))
        Next
        If input.Issues.Count > 0 Then Return input
        If input.A.Count < 2 OrElse (two AndAlso input.B.Count < 2) Then
            input.Issue("levels", input.T("Each selected factor needs at least two retained levels.",
                "Každý vybratý faktor potrebuje aspoň dve zahrnuté úrovne."))
            Return input
        End If
        If ManovaFit.WorkspaceBytes(input.Rows.Count, options.Responses.Count, input.A.Count, input.B.Count, options.Design) >
            ManovaFit.MaximumWorkspaceBytes Then
            input.Issue("workspace", input.T("The selected design exceeds the MANOVA numerical workspace.",
                "Vybraté usporiadanie presahuje numerickú kapacitu MANOVA."))
            Return input
        End If
        Dim k = input.A.Count * input.B.Count
        input.Counts = New Integer(k - 1) {}
        input.FactorKeys = New String(k - 1) {}
        For Each row In input.Rows
            input.Counts(row.A * input.B.Count + row.B) += 1
        Next
        For cell = 0 To k - 1
            input.FactorKeys(cell) = If(two, $"{input.A(cell \ input.B.Count)} / {input.B(cell Mod input.B.Count)}", input.A(cell))
            If input.Counts(cell) = 0 AndAlso options.Design = ManovaDesign.Crossed Then
                input.Issue("empty-cell", input.T("Empty crossed cell", "Prázdna kombinácia faktorov") & " " & input.FactorKeys(cell))
            End If
        Next
        If options.Design = ManovaDesign.Additive AndAlso Not Connected(input.Counts, input.A.Count, input.B.Count) Then
            input.Issue("rank", input.T("The observed cells do not connect all factor levels.", "Pozorované kombinácie nespájajú všetky úrovne faktorov."))
        End If
        Dim duplicateKeys = input.FactorKeys.GroupBy(Function(label) label, StringComparer.Ordinal).
            Where(Function(group) group.Count() > 1).Select(Function(group) group.Key).ToArray()
        If duplicateKeys.Length > 0 Then
            For cell = 0 To k - 1
                input.FactorKeys(cell) = $"{input.FactorKeys(cell)} [A{cell \ input.B.Count + 1}, B{cell Mod input.B.Count + 1}]"
            Next
        End If
        If physical IsNot Nothing AndAlso physical.Length = range.ColumnCount Then
            input.Source = range.WorksheetName & " · " & String.Join(", ", columns.Select(Function(col) SpreadsheetRangeAddress.ColumnLetters(col))) &
                $" · {Math.Max(1, range.StartRow)}–{Math.Max(1, range.StartRow) + range.RowCount - 1}"
        End If
        input.ResidualDf = input.Rows.Count - If(options.Design = ManovaDesign.Crossed, k, input.A.Count + input.B.Count - 1)
        If input.ResidualDf <= 0 Then input.Issue("error-df", input.T("The model has no residual degrees of freedom.", "Model nemá reziduálne stupne voľnosti."))
        If input.Omissions.Count > 0 Then input.Issue("omitted", input.Omissions.Count.ToString(CultureInfo.InvariantCulture) & " " &
            input.T("incomplete rows excluded.", "neúplných riadkov bolo vynechaných."), True)
        Return input
    End Function

    Friend Function T(en As String, sk As String) As String
        Return If(Options.Culture.StartsWith("sk", StringComparison.OrdinalIgnoreCase), sk, en)
    End Function

    Private Shared Function Connected(counts As Integer(), a As Integer, b As Integer) As Boolean
        Dim parents = Enumerable.Range(0, a + b).ToArray()
        For cell = 0 To counts.Length - 1
            If counts(cell) > 0 Then parents(Root(parents, a + cell Mod b)) = Root(parents, cell \ b)
        Next
        Return Enumerable.Range(0, parents.Length).All(Function(i) Root(parents, i) = Root(parents, 0))
    End Function

    Private Shared Function Root(parents As Integer(), node As Integer) As Integer
        While parents(node) <> node
            node = parents(node)
        End While
        Return node
    End Function

    Private Shared Function ColumnCaption(column As Integer, cell As SpreadsheetCellValue) As String
        Dim letter = SpreadsheetRangeAddress.ColumnLetters(column)
        Dim caption = AncovaInput.Display(cell).Trim()
        Return If(caption.Length = 0, letter, $"{caption} [{letter}]")
    End Function

    Private Shared Function CaptureLevel(cell As SpreadsheetCellValue,
        keys As Dictionary(Of String, (Index As Integer, Kind As SpreadsheetCellKind, Raw As String)), levels As List(Of String)) As Integer
        Dim raw = AncovaInput.Display(cell)
        Dim shown = raw.Trim().Normalize()
        Dim entry As (Index As Integer, Kind As SpreadsheetCellKind, Raw As String) = Nothing
        If keys.TryGetValue(shown, entry) Then Return If(entry.Kind = cell.Kind AndAlso entry.Raw = raw, entry.Index, -1)
        keys.Add(shown, (levels.Count, cell.Kind, raw))
        levels.Add(shown)
        Return levels.Count - 1
    End Function
End Class
