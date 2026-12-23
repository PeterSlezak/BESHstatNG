Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.survival

Public NotInheritable Class SurvivalAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Private ReadOnly _options As SurvivalOptions

    Public Sub New(mode As SurvivalAnalysisMode, roles As SurvivalRoleColumns, header As SpreadsheetHeaderMode,
                   missing As SpreadsheetIncompleteObservationPolicy, options As SurvivalOptions)
        Me.Mode = mode
        Me.Roles = roles
        Me.Header = header
        Me.Missing = missing
        _options = If(options, New SurvivalOptions()).Copy()
    End Sub

    Public Shared Function Defaults(mode As SurvivalAnalysisMode) As SurvivalAnalysisOptions
        Return New SurvivalAnalysisOptions(mode, New SurvivalRoleColumns(0, 1, If(mode = SurvivalAnalysisMode.LogRank, 2, -1)),
            SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip, New SurvivalOptions With {.DisplayTitle = False})
    End Function

    Public ReadOnly Property Mode As SurvivalAnalysisMode
    Public ReadOnly Property Roles As SurvivalRoleColumns
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property Missing As SpreadsheetIncompleteObservationPolicy
    Public ReadOnly Property Options As SurvivalOptions
        Get
            Return _options.Copy()
        End Get
    End Property
End Class

Public NotInheritable Class PreparedSurvivalInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(options As SurvivalAnalysisOptions, input As SurvivalInput, validation As SpreadsheetValidationReport,
                   excluded As IEnumerable(Of Integer))
        Me.Mode = options.Mode
        Me.Input = input
        Me.Validation = validation
        Me.Header = options.Header
        Me.Missing = options.Missing
        Me.ExcludedRowIds = Array.AsReadOnly(excluded.Distinct().OrderBy(Function(row) row).ToArray())
    End Sub

    Public ReadOnly Property Mode As SurvivalAnalysisMode
    Public ReadOnly Property Input As SurvivalInput
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property ExcludedRowIds As IReadOnlyList(Of Integer)
    Friend ReadOnly Property Header As SpreadsheetHeaderMode
    Friend ReadOnly Property Missing As SpreadsheetIncompleteObservationPolicy
End Class

Public NotInheritable Class SurvivalApplicationService
    Private Shared ReadOnly CellPolicy As New SpreadsheetCellPolicyOptions With {
        .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText
    }
    Private Shared ReadOnly RoleNames As String() = {"time", "status", "group", "stratum"}

    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeSetData, options As SurvivalAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedSurvivalInput)
        cancellation.ThrowIfCancellationRequested()
        If input?.Ranges IsNot Nothing AndAlso input.Ranges.Count = 1 Then Return Prepare(input.Ranges(0), options, cancellation)
        Dim joined = SpreadsheetSelectionTransport.JoinColumns(input, SpreadsheetAreaAlignment.PhysicalIntersection)
        If Not joined.Success Then Return New SpreadsheetTypedParseResult(Of PreparedSurvivalInput)(Nothing, joined.Validation)
        Return PrepareFrame(joined.Data, options, joined.Validation.Issues, cancellation)
    End Function

    Public Shared Function Prepare(input As SpreadsheetRangeData, options As SurvivalAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedSurvivalInput)
        cancellation.ThrowIfCancellationRequested()
        If input IsNot Nothing AndAlso Not InputSizeLimits.FitsOfficeSnapshot(input, cancellation) Then
            Return Invalid("selection", "The selected rectangle exceeds the worksheet snapshot resource limit.")
        End If
        Dim captured = SpreadsheetSelectionTransport.Capture(input)
        If Not captured.Success Then Return New SpreadsheetTypedParseResult(Of PreparedSurvivalInput)(Nothing, captured.Validation)
        Return PrepareFrame(captured.Data, options, captured.Validation.Issues, cancellation)
    End Function

    Public Shared Function Prepare(input As SpreadsheetTransportFrame, options As SurvivalAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedSurvivalInput)
        If input Is Nothing Then Return Invalid("selection", "Select a time and status source.")
        Return PrepareFrame(input, options, Array.Empty(Of SpreadsheetValidationIssue)(), cancellation)
    End Function

    Private Shared Function PrepareFrame(frame As SpreadsheetTransportFrame, options As SurvivalAnalysisOptions,
                                        transportIssues As IEnumerable(Of SpreadsheetValidationIssue),
                                        cancellation As CancellationToken) As SpreadsheetTypedParseResult(Of PreparedSurvivalInput)
        cancellation.ThrowIfCancellationRequested()
        Dim data = frame.Data
        If options?.Roles Is Nothing OrElse Not SupportedMode(options.Mode) OrElse
           Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), options.Header) OrElse
           Not [Enum].IsDefined(GetType(SpreadsheetIncompleteObservationPolicy), options.Missing) Then
            Return Invalid("options", "Specify a survival mode, role columns, header and missing-row policy.")
        End If
        Dim roles = options.Roles
        Dim columns = {roles.Time, roles.Status, roles.Group, roles.Stratum}
        Dim selected = columns.Where(Function(column) column >= 0).ToArray()
        If roles.Time < 0 OrElse roles.Status < 0 OrElse columns.Any(Function(column) column < -1 OrElse column >= data.ColumnCount) OrElse
           selected.Distinct().Count() <> selected.Length Then
            Return Invalid("roles", "Choose distinct columns for time, status and any selected labels.")
        End If
        If options.Mode = SurvivalAnalysisMode.LogRank AndAlso roles.Group < 0 Then Return Invalid("group.required", "Log-rank requires a group column.")
        If options.Mode = SurvivalAnalysisMode.KaplanMeier AndAlso roles.Stratum >= 0 Then Return Invalid("strata.mode", "Select Log-rank to use a stratum column.")
        If frame.RowIds.Any(Function(rowId) rowId <= 0) Then Return Invalid("source.rows", "Select ranges with known worksheet row coordinates.")

        Dim hasHeader = options.Header = SpreadsheetHeaderMode.Required OrElse
            (options.Header = SpreadsheetHeaderMode.Auto AndAlso
             New Integer() {roles.Time, roles.Status}.All(Function(column)
                                                              Dim cell = data.Rows(0)(column)
                                                              Return cell IsNot Nothing AndAlso cell.Kind = SpreadsheetCellKind.Text AndAlso
                                                                  Not String.IsNullOrWhiteSpace(cell.TextValue)
                                                          End Function))
        Dim names = DirectCast(RoleNames.Clone(), String())
        Dim issues As New List(Of SpreadsheetValidationIssue)(transportIssues)
        If hasHeader Then
            For role = 0 To columns.Length - 1
                Dim column = columns(role)
                If column < 0 Then Continue For
                Dim origin = frame.SourceAt(0, column)
                Dim heading = data.Rows(0)(column)
                If origin Is Nothing OrElse origin.SelectedRow <> 1 Then
                    issues.Add(CellIssue("header.alignment", "Headers must occupy the same first worksheet row in each selected range.",
                        RoleNames(role), origin))
                ElseIf heading Is Nothing OrElse heading.Kind <> SpreadsheetCellKind.Text OrElse String.IsNullOrWhiteSpace(heading.TextValue) Then
                    issues.Add(CellIssue("header", "Enter a nonblank text heading for this role.", RoleNames(role), origin))
                Else
                    names(role) = heading.TextValue
                End If
            Next
        End If
        If issues.Any(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Error) Then Return Parsed(Nothing, issues)

        Dim rowIds As New List(Of Integer)
        Dim excluded As New List(Of Integer)
        Dim times, statuses As New List(Of Double)
        Dim groups, strata As New List(Of SpreadsheetCategoryValue)
        Dim firstRow = If(hasHeader, 1, 0)
        Dim joinedRows As New HashSet(Of Integer)(frame.RowIds)
        For area = 0 To frame.Areas.Count - 1
            excluded.AddRange(frame.AreaSourceRows(area).Skip(firstRow).Where(Function(rowId) Not joinedRows.Contains(rowId)))
        Next
        If excluded.Count > 0 AndAlso Not issues.Any(Function(issue) issue.Code = "transport.rows-excluded") Then
            issues.Add(New SpreadsheetValidationIssue("transport.rows-excluded", SpreadsheetValidationSeverity.Warning,
                "Only common physical worksheet rows are used.", "ranges"))
        End If

        For row = firstRow To data.RowCount - 1
            cancellation.ThrowIfCancellationRequested()
            Dim missingRoles As New List(Of Integer)
            Dim values(3) As Double
            Dim labels(3) As SpreadsheetCategoryValue
            Dim errorsBefore = issues.Count
            For role = 0 To columns.Length - 1
                Dim column = columns(role)
                If column < 0 Then Continue For
                Dim cell = data.Rows(row)(column)
                Dim reason As String = Nothing
                Try
                    Dim evaluated = SpreadsheetCellValuePolicy.Evaluate(cell, CellPolicy)
                    If evaluated.IsError Then
                        reason = "The source contains a spreadsheet error (" & evaluated.Error.RawText & ")."
                    ElseIf evaluated.IsMissing Then
                        missingRoles.Add(role)
                    ElseIf role = 0 AndAlso (Not evaluated.HasNumericValue OrElse evaluated.NumericValue < 0) Then
                        reason = "Time must be a finite nonnegative number."
                    ElseIf role = 1 AndAlso (Not evaluated.HasNumericValue OrElse (evaluated.NumericValue <> 0 AndAlso evaluated.NumericValue <> 1)) Then
                        reason = "Status must be exactly 0 (censored) or 1 (event)."
                    ElseIf role < 2 Then
                        values(role) = evaluated.NumericValue
                    Else
                        labels(role) = New SpreadsheetCategoryValue(cell)
                    End If
                Catch ex As ArgumentException
                    reason = If(role = 0, "Time must be a finite nonnegative number.",
                        If(role = 1, "Status must be exactly 0 (censored) or 1 (event).", "Use a finite number, Boolean or nonblank text label."))
                End Try
                If reason IsNot Nothing Then issues.Add(CellIssue(RoleNames(role), reason, RoleNames(role), frame.SourceAt(row, column)))
            Next
            If issues.Count > errorsBefore Then
                If issues.Count >= SurvivalWorkflowPolicy.MaximumDiagnostics Then Return Parsed(Nothing, issues)
                Continue For
            End If
            If missingRoles.Count > 0 Then
                If options.Missing = SpreadsheetIncompleteObservationPolicy.Reject Then
                    For Each role In missingRoles
                        issues.Add(CellIssue("missing", "This selected survival role is blank.", RoleNames(role), frame.SourceAt(row, columns(role))))
                    Next
                    If issues.Count >= SurvivalWorkflowPolicy.MaximumDiagnostics Then Return Parsed(Nothing, issues)
                End If
                excluded.Add(frame.RowIds(row))
                Continue For
            End If
            rowIds.Add(frame.RowIds(row))
            times.Add(values(0))
            statuses.Add(values(1))
            If roles.Group >= 0 Then groups.Add(labels(2))
            If roles.Stratum >= 0 Then strata.Add(labels(3))
        Next
        If issues.Any(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Error) Then Return Parsed(Nothing, issues)
        If rowIds.Count = 0 Then Return Invalid("empty", "No complete survival observations were selected.")
        If excluded.Count > 0 Then
            issues.Add(New SpreadsheetValidationIssue("survival.rows.excluded", SpreadsheetValidationSeverity.Warning,
                "Rows outside the common worksheet selection or with blank selected roles were excluded.", "input"))
        End If
        Dim ids = rowIds.ToArray()
        Dim input As New SurvivalInput(New RegressionVector(names(0), times.ToArray(), ids),
            New RegressionVector(names(1), statuses.ToArray(), ids),
            If(roles.Group < 0, Nothing, New SurvivalLabels(names(2), CategoryLabels(groups), ids)),
            If(roles.Stratum < 0, Nothing, New SurvivalLabels(names(3), CategoryLabels(strata), ids)), frame, roles)
        issues.AddRange(ValidateInput(input, options))
        If issues.Any(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Error) Then Return Parsed(Nothing, issues)
        Dim validation As New SpreadsheetValidationReport(issues)
        Return New SpreadsheetTypedParseResult(Of PreparedSurvivalInput)(New PreparedSurvivalInput(options, input, validation, excluded), validation)
    End Function

    Public Shared Function Validate(input As PreparedSurvivalInput, options As SurvivalAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing OrElse options?.Roles Is Nothing OrElse input.Mode <> options.Mode Then
            Return Invalid("mode", "Validate the worksheet inputs for the selected survival mode.").Validation
        End If
        Dim selected = input.Input.RoleColumns
        Dim requested = options.Roles
        If input.Header <> options.Header OrElse input.Missing <> options.Missing OrElse
            selected.Time <> requested.Time OrElse selected.Status <> requested.Status OrElse
            selected.Group <> requested.Group OrElse selected.Stratum <> requested.Stratum Then
            Return Invalid("roles.changed", "Validate the current role columns, header and missing-row policy before running.").Validation
        End If
        Return New SpreadsheetValidationReport(input.Validation.Issues.Concat(ValidateInput(input.Input, options)).
            GroupBy(Function(issue) issue.Code & "/" & issue.FieldPath).Select(Function(group) group.First()))
    End Function

    Public Shared Function RunRangeSet(input As SpreadsheetRangeSetData, options As SurvivalAnalysisOptions,
                                       Optional cancellation As CancellationToken = Nothing) As SurvivalAnalysisResult
        Return ExecutePrepared(Prepare(input, options, cancellation), options, cancellation)
    End Function

    Public Shared Function RunRange(input As SpreadsheetRangeData, options As SurvivalAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SurvivalAnalysisResult
        Return ExecutePrepared(Prepare(input, options, cancellation), options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedSurvivalInput, options As SurvivalAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As SurvivalAnalysisResult
        Dim validation = Validate(input, options, cancellation)
        If Not validation.IsValid Then Throw New SpreadsheetInputValidationException(validation)
        Dim intent As New SurvivalWorkflowIntent(options.Mode, input.Input, options.Options)
        Return SurvivalAnalysisResult.Create(input, intent, validation, cancellation)
    End Function

    Private Shared Function ExecutePrepared(parsed As SpreadsheetTypedParseResult(Of PreparedSurvivalInput),
                                            options As SurvivalAnalysisOptions, cancellation As CancellationToken) As SurvivalAnalysisResult
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function ProjectCurve(data As KaplanMeierPlotData, options As SurvivalOptions) As IReadOnlyList(Of SurvivalCurveSeries)
        Return SurvivalCurveSeries.Project(data, options)
    End Function

    Private Shared Function ValidateInput(input As SurvivalInput, options As SurvivalAnalysisOptions) As IEnumerable(Of SpreadsheetValidationIssue)
        Dim report = SurvivalWorkflowPolicy.Validate(options.Mode, input, options.Options)
        Dim issues = report.Diagnostics.Select(Function(diagnostic) New SpreadsheetValidationIssue(diagnostic.Code,
            If(diagnostic.Blocking, SpreadsheetValidationSeverity.Error, SpreadsheetValidationSeverity.Warning),
            diagnostic.Message, diagnostic.FieldPath)).ToList()
        If options.Mode = SurvivalAnalysisMode.LogRank AndAlso input.GroupLabels.Length < 2 Then
            issues.Add(CellIssue("group.count", "Log-rank requires at least two observed groups.", "group", Nothing))
        End If
        Dim groups = CLng(input.GroupLabels.Length)
        If groups * (CLng(input.Time.RowIds.Length) + groups) > 500000L Then
            issues.Add(CellIssue("workspace", "Select fewer groups or observations for the survival calculation.", "group", Nothing))
        End If
        Return issues
    End Function

    Friend Shared Function CategoryLabels(values As List(Of SpreadsheetCategoryValue)) As String()
        Dim distinct = values.GroupBy(Function(value) value.Key, StringComparer.Ordinal).Select(Function(group) group.First()).ToArray()
        Dim displayCounts = distinct.GroupBy(Function(value) value.DisplayText, StringComparer.Ordinal).
            ToDictionary(Function(group) group.Key, Function(group) group.Count(), StringComparer.Ordinal)
        Dim occupied As New HashSet(Of String)(displayCounts.Keys, StringComparer.Ordinal)
        Dim output As New Dictionary(Of String, String)(StringComparer.Ordinal)
        For Each category In distinct
            Dim label = category.DisplayText
            If displayCounts(label) > 1 Then
                Dim kind = If(category.Kind = SpreadsheetCellKind.Text, "text",
                    If(category.Kind = SpreadsheetCellKind.Number, "number", "Boolean"))
                Dim qualified = label & " [" & kind & "]"
                label = qualified
                Dim ordinal = 2
                While Not occupied.Add(label)
                    label = qualified & " " & ordinal.ToString(CultureInfo.InvariantCulture)
                    ordinal += 1
                End While
            End If
            output.Add(category.Key, label)
        Next
        Return values.Select(Function(value) output(value.Key)).ToArray()
    End Function

    Private Shared Function SupportedMode(mode As SurvivalAnalysisMode) As Boolean
        Return mode = SurvivalAnalysisMode.KaplanMeier OrElse mode = SurvivalAnalysisMode.LogRank
    End Function

    Private Shared Function Invalid(code As String, message As String) As SpreadsheetTypedParseResult(Of PreparedSurvivalInput)
        Return Parsed(Nothing, {CellIssue(code, message, code, Nothing)})
    End Function

    Private Shared Function Parsed(input As PreparedSurvivalInput, issues As IEnumerable(Of SpreadsheetValidationIssue)) As SpreadsheetTypedParseResult(Of PreparedSurvivalInput)
        Return New SpreadsheetTypedParseResult(Of PreparedSurvivalInput)(input, New SpreadsheetValidationReport(issues))
    End Function

    Private Shared Function CellIssue(code As String, message As String, field As String,
                                     source As SpreadsheetTransportCoordinate) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue("survival." & code, SpreadsheetValidationSeverity.Error, message, field,
            If(source?.SelectedRow, 0), If(source?.SelectedColumn, 0), If(source?.WorksheetRow, 0), If(source?.WorksheetColumn, 0))
    End Function
End Class
