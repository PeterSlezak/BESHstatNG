Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Threading

''' <summary>Two separate vector parses: missing observations are independent, never paired-deleted.</summary>
Public NotInheritable Class IndependentSampleAdmission
    Private Sub New()
    End Sub
    Public Shared Function Parse(first As SpreadsheetRangeData, second As SpreadsheetRangeData, header As SpreadsheetHeaderMode,
                                 Optional cancellation As CancellationToken = Nothing) As SourcedGroupedNumericData
        Return Parse(first, second, header, 2, cancellation)
    End Function
    Public Shared Function Parse(first As SpreadsheetRangeData, second As SpreadsheetRangeData, header As SpreadsheetHeaderMode,
                                 minimumObservations As Integer, Optional cancellation As CancellationToken = Nothing) As SourcedGroupedNumericData
        Return ParseCore(first, second, header, minimumObservations, Nothing, Nothing, Nothing, cancellation).Data
    End Function

    Public Shared Function ParseWithDiagnostics(first As SpreadsheetRangeData, second As SpreadsheetRangeData,
                                 header As SpreadsheetHeaderMode, minimumObservations As Integer,
                                 policy As UnexpectedNumericCellPolicy,
                                 ByRef skippedObservations As IReadOnlyList(Of SpreadsheetValidationIssue)) As SpreadsheetTypedParseResult(Of SourcedGroupedNumericData)
        Dim issues As New List(Of SpreadsheetValidationIssue)
        Dim skipped As New List(Of SpreadsheetValidationIssue)
        Dim result = ParseCore(first, second, header, minimumObservations, policy, issues, skipped, CancellationToken.None)
        skippedObservations = skipped.AsReadOnly()
        Return result
    End Function

    Private Shared Function ParseCore(first As SpreadsheetRangeData, second As SpreadsheetRangeData, header As SpreadsheetHeaderMode,
                                 minimumObservations As Integer, policy As UnexpectedNumericCellPolicy?,
                                 issues As List(Of SpreadsheetValidationIssue), skipped As List(Of SpreadsheetValidationIssue),
                                 cancellation As CancellationToken) As SpreadsheetTypedParseResult(Of SourcedGroupedNumericData)
        If minimumObservations < 1 Then Throw New ArgumentOutOfRangeException(NameOf(minimumObservations))
        Dim ranges = {first, second}, groups(1)() As Double, names(1) As String
        Dim sources As New List(Of UnivariateObservationSource)
        For g = 0 To 1
            cancellation.ThrowIfCancellationRequested()
            Dim range = ranges(g)
            If range Is Nothing OrElse (range.RowCount <> 1 AndAlso range.ColumnCount <> 1) Then Throw New ArgumentException("Each independent input must be a single row or column.")
            Dim admission = If(policy.HasValue, New UnexpectedNumericObservationAdmission(policy.GetValueOrDefault()), Nothing)
            Dim parsed = TypedNumericRangeParsers.ParseVector(range, New SpreadsheetVectorParseOptions With {
                .Header = header, .MinimumObservations = minimumObservations, .Missing = SpreadsheetIncompleteObservationPolicy.Skip}, admission)
            If issues IsNot Nothing Then
                For Each issue In parsed.Validation.Issues
                    issues.Add(ForSample(issue, g))
                Next
                For Each issue In admission.SkippedObservations
                    skipped.Add(ForSample(issue, g))
                Next
            End If
            If Not parsed.Success Then
                If issues Is Nothing Then Throw New SpreadsheetInputValidationException(parsed.Validation)
                Continue For
            End If
            names(g) = parsed.Data.Name : groups(g) = parsed.Data.Values
            For i = 0 To parsed.Data.Count - 1
                Dim o = parsed.Data.Observations(i)
                sources.Add(New UnivariateObservationSource(g, i, o.SelectedRow, o.SelectedColumn, o.WorksheetRow, o.WorksheetColumn,
                    range.WorkbookId, range.WorksheetId, range.WorksheetName, range.Address))
            Next
        Next
        Dim report As New SpreadsheetValidationReport(If(issues, New List(Of SpreadsheetValidationIssue)))
        Return New SpreadsheetTypedParseResult(Of SourcedGroupedNumericData)(
            If(report.HasErrors, Nothing, New SourcedGroupedNumericData(names, groups, sources)), report)
    End Function

    Private Shared Function ForSample(issue As SpreadsheetValidationIssue, sample As Integer) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message, "samples[" & sample.ToString(Globalization.CultureInfo.InvariantCulture) & "]." & issue.FieldPath,
            issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn)
    End Function
End Class
