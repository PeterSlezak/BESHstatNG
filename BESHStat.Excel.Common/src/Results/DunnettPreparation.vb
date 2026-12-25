Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Security.Cryptography
Imports System.Text
Imports System.Threading
Imports BESHStatNG.Core.parametric


    ''' <summary>Explicit admitted ordinal bound to one immutable data/source snapshot.
    ''' Capturing a choice never guesses from a display label or group position.</summary>
    Public NotInheritable Class DunnettControlSelection
        Private Sub New(snapshot As String, ordinal As Integer, label As String)
            Me.Snapshot = snapshot : Me.Ordinal = ordinal : Me.Label = label
        End Sub
        Public ReadOnly Property Snapshot As String
        Public ReadOnly Property Ordinal As Integer
        Public ReadOnly Property Label As String
        Public ReadOnly Property GroupId As String
            Get
                Return "admitted:" & Ordinal.ToString(CultureInfo.InvariantCulture)
            End Get
        End Property
        Public Overrides Function ToString() As String
            Return If(Label, "") & " [admitted group " & (Ordinal + 1).ToString(CultureInfo.InvariantCulture) & "]"
        End Function
        Public Shared Function Choices(input As AssumptionReportInput) As IReadOnlyList(Of DunnettControlSelection)
            If input Is Nothing OrElse input.Groups Is Nothing OrElse input.Names Is Nothing OrElse input.Groups.Length <> input.Names.Length OrElse input.Groups.Length < 2 OrElse
                input.Groups.Any(Function(g) g Is Nothing OrElse g.Length = 0 OrElse g.Any(Function(v) Not Dunnett.Finite(v))) Then Throw New ArgumentException("At least two admitted nonempty finite groups are required.")
            Dim snapshot = Identity(input)
            Return Array.AsReadOnly(input.Names.Select(Function(name, i) New DunnettControlSelection(snapshot, i, name)).ToArray())
        End Function
        Public Sub Validate(input As AssumptionReportInput)
            If input Is Nothing OrElse Ordinal < 0 OrElse Ordinal >= input.Groups.Length OrElse Not String.Equals(Snapshot, Identity(input), StringComparison.Ordinal) Then
                Throw New ArgumentException("DUNNETT_STALE_CONTROL: admitted groups, values or source selection changed; reload choices and explicitly select the control again.")
            End If
        End Sub
        ''' <summary>Text matching is only against exact admitted display labels. Ambiguous
        ''' text is rejected; callers needing typed importer equality select an admitted identity.</summary>
        Public Shared Function FromExactLabel(input As AssumptionReportInput, label As String) As DunnettControlSelection
            Dim matching = Choices(input).Where(Function(c) String.Equals(c.Label, label, StringComparison.Ordinal)).ToArray()
            If matching.Length <> 1 Then Throw New ArgumentException("DUNNETT_CONTROL_LABEL: label is absent or ambiguous; explicitly select one admitted identity.")
            Return matching(0)
        End Function
        Private Shared Function Identity(input As AssumptionReportInput) As String
            Dim text As New StringBuilder, inv = CultureInfo.InvariantCulture
            For i = 0 To input.Groups.Length - 1
                Dim label = If(input.Names(i), "")
                text.Append(If(input.Names(i) Is Nothing, "-1", label.Length.ToString(inv))).Append(":"c).Append(label).Append(";"c)
                Dim values = input.Groups(i)
                text.Append(values.Length.ToString(inv)).Append(":"c)
                For Each value In values
                    text.Append(BitConverter.DoubleToInt64Bits(value).ToString("X16", inv)).Append(","c)
                Next
            Next
            For Each source In input.Sources
                For Each value In {source.WorkbookId, source.WorksheetId, source.WorksheetName, source.Address}
                    text.Append(value.Length.ToString(inv)).Append(":"c).Append(value)
                Next
                For Each value In {source.GroupIndex, source.ObservationIndex, source.SelectedRow, source.SelectedColumn, source.WorksheetRow, source.WorksheetColumn}
                    text.Append(";"c).Append(value.ToString(inv))
                Next
            Next
            Using hash = SHA256.Create()
                Return BitConverter.ToString(hash.ComputeHash(Encoding.UTF8.GetBytes(text.ToString()))).Replace("-", "")
            End Using
        End Function
    End Class

    Public NotInheritable Class DunnettOptions
        Public Sub New(control As DunnettControlSelection, Optional simultaneousCiPlot As Boolean = False)
            Me.Control = control : Me.SimultaneousCiPlot = simultaneousCiPlot
        End Sub
        Public ReadOnly Property Control As DunnettControlSelection
        Public ReadOnly Property SimultaneousCiPlot As Boolean
        Public Sub Validate(input As AssumptionReportInput, alpha As Double)
            If Control Is Nothing Then Throw New ArgumentException("DUNNETT_CONTROL: select one admitted control; no default control is inferred.")
            If Not Dunnett.Finite(alpha) OrElse alpha < 0.000001 OrElse alpha > 0.5 Then Throw New ArgumentException("DUNNETT_ALPHA: alpha must be 0.000001..0.5.")
            Control.Validate(input)
        End Sub
    End Class

    Public NotInheritable Class DunnettPrepared
        Friend Sub New(result As DunnettResult, plot As Boolean)
            Me.Result = result
            If plot Then Scene = DunnettPlotScene.Build(result)
            Dim output = BuildTables(result)
            If plot Then
                Dim availability = If(Scene.Available, "chart data prepared. Display depends on the supported output options and available space.",
                    If(result.Available, Scene.Diagnostic, "unavailable because the full set of comparisons could not be calculated."))
                output(0).AddFootnote("Dunnett simultaneous CI plot: " & availability)
            End If
            Tables = Array.AsReadOnly(output.Select(Function(t, i) New AnovaReportTable(i, t)).ToArray())
        End Sub
        Public ReadOnly Property Result As DunnettResult
        Public ReadOnly Property Scene As DunnettPlotScene
        Public ReadOnly Property Tables As IReadOnlyList(Of AnovaReportTable)
        Private Shared Function ReportDiagnostic(result As DunnettResult) As String
            If result.Available Then Return ""
            If result.Diagnostic.StartsWith("DUNNETT_PROBABILITY:", StringComparison.Ordinal) OrElse
                result.Diagnostic.StartsWith("DUNNETT_TAIL_UNDERFLOW:", StringComparison.Ordinal) Then
                Return "An adjusted p-value could not be calculated accurately for the full set of comparisons."
            End If
            If result.Diagnostic.StartsWith("DUNNETT_WORK_LIMIT:", StringComparison.Ordinal) OrElse
                result.Diagnostic.StartsWith("DUNNETT_CRITICAL:", StringComparison.Ordinal) Then
                Return "The simultaneous comparisons could not be completed to the required accuracy."
            End If
            Return result.Diagnostic
        End Function

        Friend Shared Function Display(group As DunnettGroup) As String
            Return If(group.Label, "") & " [" & group.Id & "]"
        End Function
        Private Shared Function BuildTables(result As DunnettResult) As List(Of ResultTable)
            Dim output As New List(Of ResultTable), summary As New ResultTable
            summary.AddHeaderTopRow({"Dunnett multiple comparisons versus control", "Value"})
            summary.SetBody(New Object(,) {
                {"Method", result.Method}, {"Control", Display(result.Control)}, {"Control n", result.Control.Count}, {"Control mean", result.Control.Mean},
                {"Family size", result.Groups.Count - 1}, {"Alpha", result.Alpha}, {"Simultaneous confidence", 1 - result.Alpha},
                {"Pooled error df", result.DegreesOfFreedom}, {"Pooled MSE", result.MeanSquareError},
                {"Common critical d", If(result.Available, CObj(result.Critical), Nothing)},
                {"Critical bracket lower", If(result.Available, CObj(result.CriticalLower), Nothing)},
                {"Critical bracket upper", If(result.Available, CObj(result.CriticalUpper), Nothing)},
                {"Availability", If(result.Available, "Available", "Unavailable")}, {"Diagnostic", ReportDiagnostic(result)},
                {"Decision", "Strict |t| > unrounded d; equality does not reject"}})
            summary.AddFootnote("Independent normal errors; common positive variance; prespecified control; all admitted non-control groups; no omnibus F rejection prerequisite.")
            output.Add(summary)
            If Not result.Available Then Return output
            Dim rows = result.Comparisons, body(rows.Length - 1, 12) As Object
            For i = 0 To rows.Length - 1
                Dim row = rows(i)
                body(i, 0) = Display(row.Group) : body(i, 1) = Display(result.Control)
                body(i, 2) = row.Group.Count : body(i, 3) = result.Control.Count : body(i, 4) = row.Difference
                body(i, 5) = row.StandardError : body(i, 6) = row.Statistic : body(i, 7) = row.AdjustedProbability.Value
                body(i, 8) = row.Lower : body(i, 9) = row.Upper : body(i, 10) = If(row.Reject, "Reject", "Do not reject")
                body(i, 11) = row.AdjustedProbability.ErrorBound : body(i, 12) = row.Diagnostic
            Next
            Dim comparison As New ResultTable
            comparison.AddHeaderTopRow({"Dunnett treatment [identity]", "Control [identity]", "Treatment n", "Control n", "Treatment minus control", "SE", "Signed t", "Adjusted p (single-step)", "Simultaneous lower", "Simultaneous upper", "Stored decision", "Estimated p error", "Boundary diagnostic"})
            comparison.SetBody(body) : comparison.AddPvalueToFormat(8)
            comparison.AddFootnote("Two-sided Dunnett simultaneous intervals use one common d and the entire family. Non-rejection is not equivalence. Display rounding never determines significance.")
            output.Add(comparison)
            Return output
        End Function
        Public Shared Function Prepare(input As AssumptionReportInput, options As DunnettOptions, alpha As Double,
                                       anova As OneWayAnovaApplicationResult, Optional cancellation As CancellationToken = Nothing) As DunnettPrepared
            options.Validate(input, alpha)
            Dim groups = input.Groups, names = input.Names
            Dim summaries = groups.Select(Function(values, i) Dunnett.Summarize("admitted:" & i.ToString(CultureInfo.InvariantCulture), names(i), values)).ToArray()
            'Read the actual already-computed one-way table. No second ANOVA model or host calculation.
            Dim table = anova.Table, valuesTable = table.Values
            Dim residualRow = table.TitleRows + table.HeaderTopRows + 1
            Dim residualDf = Convert.ToDouble(valuesTable(residualRow, table.HeaderLeftColumns + 1), CultureInfo.InvariantCulture)
            Dim mse = Convert.ToDouble(valuesTable(residualRow, table.HeaderLeftColumns + 2), CultureInfo.InvariantCulture)
            If residualDf <> summaries.Sum(Function(g) CDbl(g.Count) - 1) Then Throw New InvalidOperationException("DUNNETT_DF: admitted ANOVA residual df disagrees with the group family.")
            Return New DunnettPrepared(Dunnett.Analyze(summaries, options.Control.GroupId, alpha, cancellation, admittedAnovaMse:=mse), options.SimultaneousCiPlot)
        End Function
    End Class
