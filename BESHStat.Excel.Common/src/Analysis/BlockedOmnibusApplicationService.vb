Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric

Public NotInheritable Class CochranQAnalysisOptions
    Inherits SpreadsheetAnalysisOptions
End Class

Public NotInheritable Class SkillingsMackAnalysisOptions
    Inherits SpreadsheetAnalysisOptions
End Class

Public NotInheritable Class BlockedOmnibusResult
    Friend Sub New(prepared As BlockedSubjectPreparation, method As String, admitted As Integer(),
                   statistic As Double?, probability As Double?, status As String,
                   tables As AnalysisTableArtifact(), warnings As AnalysisWarning(), writeBlockReason As String)
        Me.Input = prepared
        Me.Method = method
        Me.Admitted = Array.AsReadOnly(admitted)
        Me.Statistic = statistic
        Me.Probability = probability
        Me.Status = status
        Me.Tables = Array.AsReadOnly(tables)
        Me.Warnings = Array.AsReadOnly(warnings)
        Me.WriteBlockReason = writeBlockReason
    End Sub

    Public ReadOnly Property Input As BlockedSubjectPreparation
    Public ReadOnly Property Method As String
    Public ReadOnly Property Admitted As IReadOnlyList(Of Integer)
    Public ReadOnly Property Statistic As Double?
    Public ReadOnly Property Probability As Double?
    Public ReadOnly Property Status As String
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
End Class

Public NotInheritable Class BlockedOmnibusApplicationService
    Friend Const MaximumTreatments As Integer = 64
    Friend Const CochranTitle As String = "Cochran's Q Test"
    Friend Const SkillingsTitle As String = "Skillings-Mack"
    Friend Const ProbabilityLabel As String = "Asymptotic p-value"

    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, header As SpreadsheetHeaderMode, binary As Boolean,
                                   Optional unexpected As UnexpectedNumericCellPolicy = UnexpectedNumericCellPolicy.Error,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of BlockedSubjectPreparation)
        Dim cellPolicy As New SpreadsheetCellPolicyOptions With {
            .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText,
            .NumericText = SpreadsheetNumericTextPolicy.ExplicitCulture,
            .NumericCultureName = CultureInfo.CurrentCulture.Name}
        Dim options As New SpreadsheetBlockParseOptions With {.Header = header, .MinimumTreatments = 2,
            .RequireUniqueNames = False, .CellPolicy = cellPolicy}
        Dim policy As New BlockedSubjectOptions(If(binary, BlockedSubjectMissingPolicy.SkipIncompleteBlocks,
                                                   BlockedSubjectMissingPolicy.PreserveIncomplete), 1, 2)
        Dim parsed = BlockedSubjectInputAdapter.PrepareWide(input, options, policy, unexpected, cancellation)
        If Not parsed.Success Then Return parsed
        Dim issues = parsed.Validation.Issues.ToList()
        If parsed.Data.TreatmentNames.Count > MaximumTreatments Then
            issues.Add(New SpreadsheetValidationIssue("blocked.omnibus-limit", SpreadsheetValidationSeverity.Error,
                "Select at most 64 treatment columns for the blocked test.", "treatments"))
        End If
        If binary Then
            For Each item In parsed.Data.Cells
                cancellation.ThrowIfCancellationRequested()
                If item.Response IsNot Nothing AndAlso item.Response.Value <> 0.0R AndAlso item.Response.Value <> 1.0R Then
                    Dim cell = item.ResponseSource
                    issues.Add(New SpreadsheetValidationIssue("blocked.binary-required", SpreadsheetValidationSeverity.Error,
                        "Enter numeric zero or one in this treatment cell.", "responses",
                        cell.SelectedRow, cell.SelectedColumn, cell.WorksheetRow, cell.WorksheetColumn))
                End If
            Next
        End If
        Dim report As New SpreadsheetValidationReport(issues)
        Return New SpreadsheetTypedParseResult(Of BlockedSubjectPreparation)(If(report.HasErrors, Nothing, parsed.Data), report)
    End Function

    Friend Shared Function PrepareRegistered(input As SpreadsheetRangeData, binary As Boolean,
                                             cancellation As CancellationToken) As BlockedSubjectPreparation
        Dim first = input.Rows?.FirstOrDefault()
        Dim header = If(first IsNot Nothing AndAlso first.Count > 0 AndAlso
            first.All(Function(cell) cell IsNot Nothing AndAlso cell.Kind = SpreadsheetCellKind.Text AndAlso
                Not String.IsNullOrWhiteSpace(cell.TextValue) AndAlso
                Not Double.TryParse(cell.TextValue, NumberStyles.Float, CultureInfo.CurrentCulture, Nothing)),
            SpreadsheetHeaderMode.Required, SpreadsheetHeaderMode.None)
        Dim parsed = Prepare(input, header, binary, cancellation:=cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return parsed.Data
    End Function

    Public Shared Function RunCochran(input As BlockedSubjectPreparation, options As CochranQAnalysisOptions,
                                      Optional cancellation As CancellationToken = Nothing) As BlockedOmnibusResult
        Return Run(input, True, cancellation)
    End Function

    Public Shared Function RunSkillings(input As BlockedSubjectPreparation, options As SkillingsMackAnalysisOptions,
                                        Optional cancellation As CancellationToken = Nothing) As BlockedOmnibusResult
        Return Run(input, False, cancellation)
    End Function

    Public Shared Function EligibleBlocks(input As BlockedSubjectPreparation, binary As Boolean) As Integer()
        Dim counts(input.Subjects.Count - 1) As Integer
        For Each cell In input.Cells
            If cell.Response IsNot Nothing Then counts(cell.SubjectIndex) += 1
        Next
        Dim minimum = If(binary, input.TreatmentNames.Count, 2)
        Return Enumerable.Range(0, counts.Length).Where(Function(row) counts(row) >= minimum).ToArray()
    End Function

    Private Shared Function Run(input As BlockedSubjectPreparation, binary As Boolean,
                                cancellation As CancellationToken) As BlockedOmnibusResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        cancellation.ThrowIfCancellationRequested()
        Dim n = input.Subjects.Count, k = input.TreatmentNames.Count
        If input.Validation.HasErrors OrElse Not input.DenseProjectionAvailable OrElse k < 2 OrElse
            k > MaximumTreatments OrElse CLng(n) * k > 10000L Then Throw New ArgumentException("Select a bounded, validated block range with at least two treatment columns.")
        If binary AndAlso input.Cells.Any(Function(cell) cell.Response IsNot Nothing AndAlso
            cell.Response.Value <> 0.0R AndAlso cell.Response.Value <> 1.0R) Then
            Throw New ArgumentException("Cochran's Q requires numeric zero or one.")
        End If

        Dim admitted = EligibleBlocks(input, binary)
        Dim totals(k - 1) As Integer
        Dim status = "available"
        Dim reason As String = Nothing
        Dim statistic As Double? = Nothing, probability As Double? = Nothing
        If binary Then
            Dim data(admitted.Length - 1, k - 1) As Double
            Dim discordant As Boolean
            For i = 0 To admitted.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim rowTotal = 0
                For j = 0 To k - 1
                    Dim value = CInt(input.Cell(admitted(i), j).Response.Value)
                    data(i, j) = value
                    rowTotal += value
                    totals(j) += value
                Next
                discordant = discordant OrElse (rowTotal > 0 AndAlso rowTotal < k)
            Next
            If admitted.Length = 0 Then
                status = "no-blocks"
                reason = "Select complete blocks containing numeric zero or one in every treatment column."
            ElseIf Not discordant Then
                status = "no-discordance"
                reason = "Cochran's Q is undefined because no complete block contains both zero and one."
            Else
                Dim native = New Friedman(data, input.TreatmentNames.ToArray()).ComputeCochranQ()
                cancellation.ThrowIfCancellationRequested()
                If Not Double.IsNaN(native.TestStatistics1) AndAlso Not Double.IsInfinity(native.TestStatistics1) AndAlso
                    native.TestStatistics1 >= 0.0R AndAlso native.Pvalue >= 0.0R AndAlso native.Pvalue <= 1.0R Then
                    statistic = native.TestStatistics1
                    probability = native.Pvalue
                Else
                    status = "numerical-failure"
                    reason = "Cochran's Q could not be calculated at the available precision. Check the selected range and rerun."
                End If
            End If
        Else
            Dim data(n - 1, k - 1) As Double
            For r = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                For j = 0 To k - 1
                    Dim response = input.Cell(r, j).Response
                    data(r, j) = If(response Is Nothing, Double.NaN, response.Value)
                Next
            Next
            Dim native = SkillingsMackAnalysis.Compute(data, cancellation)
            status = native.Status
            If status = "available" Then
                statistic = native.Test.TestStatistics1
                probability = native.Test.Pvalue
            Else
                Dim columns = Enumerable.Range(0, k).Select(
                    Function(j) If(n > 0, If(input.Cell(0, j).ResponseSource?.WorksheetColumn, 0), 0)).ToArray()
                reason = native.Explain(input.TreatmentNames, columns)
            End If
        End If

        Dim title = If(binary, CochranTitle, SkillingsTitle)
        Dim primary As Object(,) = {{title, Nothing}, {If(binary, "Q", "Test Statistic"), statistic},
            {ProbabilityLabel, probability}, {"Degrees of freedom", If(statistic.HasValue, CObj(k - 1), Nothing)},
            {"Analyzed blocks", admitted.Length}, {"Omitted blocks", n - admitted.Length}}
        Dim roles = If(probability.HasValue, {New ResultTableCellAddress(2, 2)}, Array.Empty(Of ResultTableCellAddress)())
        Dim table = New ResultTableOutputModel(primary, headerTopRows:=1, pvalueCells:=roles)
        Dim secondary = If(binary, Percents(input, totals, admitted.Length), Analyzed(input))
        Dim warnings As New List(Of AnalysisWarning)
        If n > admitted.Length Then warnings.Add(New AnalysisWarning("blocked.omnibus-omitted",
            "Some worksheet blocks were omitted. The report records the analyzed and omitted counts."))
        If status <> "available" Then warnings.Add(New AnalysisWarning("blocked.omnibus-" & status, reason))
        Dim method = If(binary, AnalysisIds.CochranQ, AnalysisIds.SkillingsMack)
        Return New BlockedOmnibusResult(input, method, admitted, statistic, probability, status,
            {New AnalysisTableArtifact(0, table), New AnalysisTableArtifact(1, secondary)}, warnings.ToArray(), reason)
    End Function

    Friend Shared Function Percents(input As BlockedSubjectPreparation, totals As Integer(), count As Integer) As ResultTableOutputModel
        Dim values(totals.Length, 2) As Object
        values(0, 0) = "Sample"
        values(0, 1) = "Percent of 1's"
        values(0, 2) = "Count of 1's"
        For j = 0 To totals.Length - 1
            values(j + 1, 0) = input.TreatmentNames(j)
            values(j + 1, 1) = If(count = 0, Nothing, CObj(100.0R * totals(j) / count))
            values(j + 1, 2) = totals(j)
        Next
        Return New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1)
    End Function

    Friend Shared Function Analyzed(input As BlockedSubjectPreparation) As ResultTableOutputModel
        Dim values(input.Subjects.Count, input.TreatmentNames.Count) As Object
        values(0, 0) = "Analyzed table"
        For c = 0 To input.TreatmentNames.Count - 1
            values(0, c + 1) = input.TreatmentNames(c)
        Next
        For r = 0 To input.Subjects.Count - 1
            Dim first = input.Cell(r, 0)
            values(r + 1, 0) = If(first.ResponseSource?.WorksheetRow, r + 1)
            For c = 0 To input.TreatmentNames.Count - 1
                Dim observation = input.Cell(r, c).Response
                If observation IsNot Nothing Then values(r + 1, c + 1) = observation.Value
            Next
        Next
        Return New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1)
    End Function

End Class
