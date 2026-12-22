Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.survival

Public NotInheritable Class CompetingRiskPreparation
    Private Const MaximumDiagnostics As Integer = 128
    Private Shared Function MaximumInputCells(limits As InputSizeLimits) As Long
        Return If(limits Is InputSizeLimits.NativeWorksheet, Long.MaxValue, 100000L)
    End Function
    Private Shared ReadOnly RoleNames As String() = {"time", "status", "id", "group"}

    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, options As CompetingRiskAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing,
                                   Optional limits As InputSizeLimits = Nothing) As SpreadsheetTypedParseResult(Of PreparedCompetingRiskInput)
        cancellation.ThrowIfCancellationRequested()
        If input IsNot Nothing AndAlso Not FitsInput(input.RowCount, input.ColumnCount, limits, singleRange:=True) Then
            Return Invalid("input-budget", "The captured range exceeds the competing-risk input budget.", "input")
        End If
        Return PrepareCaptured(SpreadsheetSelectionTransport.Capture(input), options, cancellation, limits)
    End Function

    Public Shared Function Prepare(input As SpreadsheetRangeSetData, options As CompetingRiskAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing,
                                   Optional limits As InputSizeLimits = Nothing) As SpreadsheetTypedParseResult(Of PreparedCompetingRiskInput)
        cancellation.ThrowIfCancellationRequested()
        If input?.Ranges IsNot Nothing Then
            If input.Ranges.Count = 1 Then Return Prepare(input.Ranges(0), options, cancellation, limits)
            Dim cells As Long = 0
            For Each area In input.Ranges
                If area Is Nothing Then Continue For
                Dim areaCells = CLng(Math.Max(0, area.RowCount)) * Math.Max(0, area.ColumnCount)
                If areaCells > MaximumInputCells(limits) - cells Then Return Invalid("input-budget", "The selected areas exceed the competing-risk input budget.", "input")
                cells += areaCells
            Next
        End If
        Return PrepareCaptured(SpreadsheetSelectionTransport.JoinColumns(input, SpreadsheetAreaAlignment.RequireIdenticalRows, limits),
                               options, cancellation, limits)
    End Function

    Private Shared Function PrepareCaptured(captured As SpreadsheetTypedParseResult(Of SpreadsheetTransportFrame),
                                            options As CompetingRiskAnalysisOptions, cancellation As CancellationToken,
                                            limits As InputSizeLimits) As SpreadsheetTypedParseResult(Of PreparedCompetingRiskInput)
        If Not captured.Success Then Return New SpreadsheetTypedParseResult(Of PreparedCompetingRiskInput)(Nothing, captured.Validation)
        Return Prepare(captured.Data, options, cancellation, limits)
    End Function

    Public Shared Function Prepare(frame As SpreadsheetTransportFrame, options As CompetingRiskAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing,
                                   Optional limits As InputSizeLimits = Nothing) As SpreadsheetTypedParseResult(Of PreparedCompetingRiskInput)
        cancellation.ThrowIfCancellationRequested()
        If frame Is Nothing Then Return Invalid("source", "Supply a captured time and status source.", "input")
        If options Is Nothing OrElse options.StatusMap Is Nothing Then
            Return Invalid("status-map", "Declare a censor code and at least one cause.", "status")
        End If
        If options.Design <> CompetingRiskObservationDesign.FirstEventRightCensored Then
            Return Invalid("design", "Use one independent first-event record per subject with right censoring.", "design")
        End If
        If (options.Header <> SpreadsheetHeaderMode.Required AndAlso options.Header <> SpreadsheetHeaderMode.None) OrElse
           Not [Enum].IsDefined(GetType(SpreadsheetIncompleteObservationPolicy), options.Missing) OrElse
           String.IsNullOrWhiteSpace(options.TimeUnit) OrElse options.TimeUnit.Length > 128 Then
            Return Invalid("options", "Specify a header, missing-row policy and time unit.", "options")
        End If

        Dim data = frame.Data
        If Not FitsInput(data.RowCount, data.ColumnCount, limits) Then
            Return Invalid("input-budget", "The captured frame exceeds the competing-risk input budget.", "input")
        End If
        Dim columns = {options.TimeColumn, options.StatusColumn, options.IdColumn, options.GroupColumn}
        Dim selected = columns.Where(Function(column) column >= 0).ToArray()
        If columns(0) < 0 OrElse columns(1) < 0 OrElse columns.Any(Function(column) column < -1 OrElse column >= data.ColumnCount) OrElse
           selected.Distinct().Count() <> selected.Length Then
            Return Invalid("roles", "Choose distinct columns for time, status and any ID and group roles.", "roles")
        End If
        If frame.RowIds.Any(Function(id) id <= 0) Then
            Return Invalid("row-alignment", "Known worksheet row identities are required.", "input")
        End If
        Dim sourceAreas As New HashSet(Of Integer)
        For Each column In selected
            Dim source = frame.SourceAt(0, column)
            If source Is Nothing OrElse (sourceAreas.Add(source.AreaIndex) AndAlso
                                          Not frame.AreaSourceRows(source.AreaIndex).SequenceEqual(frame.RowIds)) Then
                Return Invalid("row-alignment", "Selected role columns must cover the same original physical rows.", "input")
            End If
        Next
        Dim issues As New List(Of SpreadsheetValidationIssue)
        Dim firstRow = If(options.Header = SpreadsheetHeaderMode.Required, 1, 0)
        If firstRow = 1 Then
            For role = 0 To columns.Length - 1
                Dim column = columns(role)
                If column < 0 Then Continue For
                Dim source = frame.SourceAt(0, column)
                Dim heading = data.Rows(0)(column)
                If source.SelectedRow <> 1 OrElse heading Is Nothing OrElse heading.Kind <> SpreadsheetCellKind.Text OrElse
                   String.IsNullOrWhiteSpace(heading.TextValue) Then
                    issues.Add(Issue("header", "Enter an aligned, nonblank text heading.", RoleNames(role), source))
                End If
            Next
            If issues.Count > 0 Then Return Finish(Nothing, issues)
        End If

        Dim rows As New List(Of CompetingRiskSourceRow)
        Dim excluded As New List(Of CompetingRiskExcludedRow)
        Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
        Dim policy As New SpreadsheetCellPolicyOptions With {.MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText}
        For row = firstRow To data.RowCount - 1
            cancellation.ThrowIfCancellationRequested()
            Dim problemsBefore = issues.Count
            Dim missing As New List(Of SpreadsheetValidationIssue)
            Dim sources(3) As SpreadsheetTransportCoordinate
            Dim time As Double = 0
            Dim cause As Integer = -1
            Dim subject As SpreadsheetCategoryValue = Nothing, group As SpreadsheetCategoryValue = Nothing
            For role = 0 To columns.Length - 1
                Dim column = columns(role)
                If column < 0 Then Continue For
                Dim cell = data.Rows(row)(column)
                Dim source = frame.SourceAt(row, column)
                sources(role) = source
                If source Is Nothing Then Return Invalid("row-alignment", "A selected role has no original source cell.", RoleNames(role))
                Try
                    Dim evaluated = SpreadsheetCellValuePolicy.Evaluate(cell, policy)
                    If evaluated.IsError Then
                        Throw New ArgumentException("Source error " & evaluated.Error.RawText & " " & evaluated.Error.NativeCode)
                    End If
                    If evaluated.IsMissing Then
                        Dim severity = If(options.Missing = SpreadsheetIncompleteObservationPolicy.Reject,
                                          SpreadsheetValidationSeverity.Error, SpreadsheetValidationSeverity.Information)
                        missing.Add(Issue("missing", "This selected role is blank.", RoleNames(role), source, severity))
                        Continue For
                    End If
                    Select Case role
                        Case 0
                            If Not evaluated.HasNumericValue OrElse evaluated.NumericValue < 0 Then
                                Throw New ArgumentException("Time must be a finite nonnegative number.")
                            End If
                            time = evaluated.NumericValue
                        Case 1
                            cause = options.StatusMap.IndexOf(cell)
                        Case 2
                            subject = ReadLabel(cell)
                            If Not ids.Add(subject.Key) Then Throw New ArgumentException("A subject ID occurs more than once.")
                        Case 3
                            group = ReadLabel(cell)
                    End Select
                Catch ex As ArgumentException
                    issues.Add(Issue("invalid-" & RoleNames(role), ex.Message, RoleNames(role), source))
                End Try
            Next
            If options.Missing = SpreadsheetIncompleteObservationPolicy.Reject Then issues.AddRange(missing)
            If issues.Count >= MaximumDiagnostics Then Return Finish(Nothing, issues)
            If issues.Count > problemsBefore Then Continue For
            If missing.Count > 0 Then
                excluded.Add(New CompetingRiskExcludedRow(sources(0), missing))
            Else
                rows.Add(New CompetingRiskSourceRow(New CompetingRiskObservation(time, cause, rows.Count), subject, group, sources))
            End If
        Next
        cancellation.ThrowIfCancellationRequested()
        If issues.Count > 0 Then Return Finish(Nothing, issues)
        If rows.Count = 0 Then
            issues.Add(Issue("empty", "No complete competing-risk records were retained.", "input", Nothing))
        End If
        If excluded.Count > 0 Then
            issues.Add(Issue("rows-excluded", "Rows with blank selected roles were excluded.", "input", Nothing, SpreadsheetValidationSeverity.Warning))
            For Each row In excluded
                issues.AddRange(row.MissingFields)
            Next
        End If
        Dim report As New SpreadsheetValidationReport(issues)
        Return New SpreadsheetTypedParseResult(Of PreparedCompetingRiskInput)(
            If(report.IsValid, New PreparedCompetingRiskInput(options, rows, excluded, report), Nothing), report)
    End Function

    Private Shared Function ReadLabel(cell As SpreadsheetCellValue) As SpreadsheetCategoryValue
        If cell.Kind = SpreadsheetCellKind.Text AndAlso cell.TextValue.Length > 128 Then
            Throw New ArgumentException("ID and group text may contain at most 128 characters.")
        End If
        If cell.Kind = SpreadsheetCellKind.Number AndAlso cell.NumberValue = 0.0 Then cell = SpreadsheetCellValue.NumberCell(0)
        Return New SpreadsheetCategoryValue(cell)
    End Function

    Private Shared Function FitsInput(rows As Integer, columns As Integer, limits As InputSizeLimits,
                                     Optional singleRange As Boolean = False) As Boolean
        Dim policy = If(limits, New InputSizeLimits())
        Dim cells = CLng(rows) * columns
        Return cells <= Math.Min(MaximumInputCells(limits), policy.MaxTotalCells) AndAlso
            (Not singleRange OrElse cells <= policy.MaxRangeCells) AndAlso
            cells * policy.EstimatedBytesPerCell <= policy.MaxEstimatedBytes
    End Function

    Private Shared Function Invalid(code As String, message As String, field As String) As SpreadsheetTypedParseResult(Of PreparedCompetingRiskInput)
        Return Finish(Nothing, {Issue(code, message, field, Nothing)})
    End Function

    Private Shared Function Finish(data As PreparedCompetingRiskInput, issues As IEnumerable(Of SpreadsheetValidationIssue)) As SpreadsheetTypedParseResult(Of PreparedCompetingRiskInput)
        Return New SpreadsheetTypedParseResult(Of PreparedCompetingRiskInput)(data, New SpreadsheetValidationReport(issues))
    End Function

    Private Shared Function Issue(code As String, message As String, field As String, source As SpreadsheetTransportCoordinate,
                                  Optional severity As SpreadsheetValidationSeverity = SpreadsheetValidationSeverity.Error) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue("competing-risk." & code, severity, message, field,
            If(source?.SelectedRow, 0), If(source?.SelectedColumn, 0), If(source?.WorksheetRow, 0), If(source?.WorksheetColumn, 0))
    End Function
End Class
