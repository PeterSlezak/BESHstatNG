Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading

''' <summary>Two immutable, explicitly ordered worksheet measurement captures.</summary>
Public NotInheritable Class SpreadsheetPairedRangeInput
    Inherits SpreadsheetAnalysisInput

    Private ReadOnly firstCapture As SpreadsheetRangeData
    Private ReadOnly secondCapture As SpreadsheetRangeData

    Public Sub New(first As SpreadsheetRangeData, second As SpreadsheetRangeData)
        If first Is Nothing Then Throw New ArgumentNullException(NameOf(first))
        If second Is Nothing Then Throw New ArgumentNullException(NameOf(second))
        Dim budget As New InputAcquisitionBudget()
        For Each source In {first, second}
            budget.AddRange(source.RowCount, source.ColumnCount)
            If source.ColumnCount <> 1 OrElse source.Rows Is Nothing OrElse source.Rows.Count <> source.RowCount OrElse
                source.Rows.Any(Function(row) row Is Nothing OrElse row.Count <> 1) Then
                Throw New ArgumentException("Each paired measurement must be a captured single-column rectangle.")
            End If
        Next
        firstCapture = SpreadsheetSelectionTransport.Copy(first)
        secondCapture = SpreadsheetSelectionTransport.Copy(second)
    End Sub

    Public ReadOnly Property First As SpreadsheetRangeData
        Get
            Return SpreadsheetSelectionTransport.Copy(firstCapture)
        End Get
    End Property

    Public ReadOnly Property Second As SpreadsheetRangeData
        Get
            Return SpreadsheetSelectionTransport.Copy(secondCapture)
        End Get
    End Property
End Class

''' <summary>Verified owner, physical bounds and header decision for one captured role.</summary>
Public NotInheritable Class SpreadsheetPairedSelection
    Friend Sub New(source As SpreadsheetRangeData, hasHeader As Boolean)
        Address = If(source.Address, String.Empty)
        AddressDialect = source.AddressDialect
        WorkbookId = source.WorkbookId
        WorkbookName = If(source.WorkbookName, String.Empty)
        WorksheetId = source.WorksheetId
        WorksheetName = If(source.WorksheetName, String.Empty)
        SelectionRevision = If(source.SelectionRevision, String.Empty)
        SelectionId = If(source.SelectionId, String.Empty)
        StartRow = source.StartRow
        Column = source.StartColumn
        RowCount = source.RowCount
        Me.HasHeader = hasHeader
    End Sub

    Public ReadOnly Property Address As String
    Public ReadOnly Property AddressDialect As SpreadsheetAddressDialect
    Public ReadOnly Property WorkbookId As String
    Public ReadOnly Property WorkbookName As String
    Public ReadOnly Property WorksheetId As String
    Public ReadOnly Property WorksheetName As String
    Public ReadOnly Property SelectionRevision As String
    Public ReadOnly Property SelectionId As String
    Public ReadOnly Property StartRow As Integer
    Public ReadOnly Property Column As Integer
    Public ReadOnly Property RowCount As Integer
    Public ReadOnly Property HasHeader As Boolean
End Class

Public NotInheritable Class SpreadsheetExcludedPair
    Friend Sub New(ordinal As Integer, firstSource As SpreadsheetTransportCoordinate,
                   secondSource As SpreadsheetTransportCoordinate, reason As String)
        Me.Ordinal = ordinal
        Me.FirstSource = firstSource
        Me.SecondSource = secondSource
        Me.Reason = reason
    End Sub

    Public ReadOnly Property Ordinal As Integer
    Public ReadOnly Property FirstSource As SpreadsheetTransportCoordinate
    Public ReadOnly Property SecondSource As SpreadsheetTransportCoordinate
    Public ReadOnly Property Reason As String
End Class

''' <summary>Candidate pair ordinals are one based after removing both headers, before numeric exclusion.</summary>
Public NotInheritable Class SpreadsheetPairedProvenance
    Friend Sub New(first As SpreadsheetPairedSelection, second As SpreadsheetPairedSelection,
                   pairOrdinals As IEnumerable(Of Integer), exclusions As IEnumerable(Of SpreadsheetExcludedPair),
                   diagnostics As IEnumerable(Of SpreadsheetValidationIssue))
        Me.First = first
        Me.Second = second
        Me.PairOrdinals = Array.AsReadOnly(pairOrdinals.ToArray())
        Me.ExcludedPairs = Array.AsReadOnly(exclusions.ToArray())
        Me.Diagnostics = Array.AsReadOnly(diagnostics.ToArray())
    End Sub

    Public ReadOnly Property First As SpreadsheetPairedSelection
    Public ReadOnly Property Second As SpreadsheetPairedSelection
    Public ReadOnly Property PairOrdinals As IReadOnlyList(Of Integer)
    Public ReadOnly Property ExcludedPairs As IReadOnlyList(Of SpreadsheetExcludedPair)
    Friend ReadOnly Property Diagnostics As IReadOnlyList(Of SpreadsheetValidationIssue)
    Public ReadOnly Property CandidateRowCount As Integer
        Get
            Return PairOrdinals.Count + ExcludedPairs.Count
        End Get
    End Property
    Public ReadOnly Property ExcludedPairCount As Integer
        Get
            Return ExcludedPairs.Count
        End Get
    End Property
End Class

Friend NotInheritable Class PairedRangeAdmission
    Private Sub New()
    End Sub

    Friend Shared Function Admit(input As SpreadsheetPairedRangeInput, header As SpreadsheetHeaderMode,
                                 unexpectedCells As UnexpectedNumericCellPolicy, ByRef skipped As IReadOnlyList(Of SpreadsheetValidationIssue),
                                 cancellation As CancellationToken,
                                 Optional cellPolicy As SpreadsheetCellPolicyOptions = Nothing,
                                 Optional defaultLabels As String() = Nothing) As SpreadsheetTypedParseResult(Of SpreadsheetPairedNumericInput)
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        cancellation.ThrowIfCancellationRequested()
        skipped = Array.Empty(Of SpreadsheetValidationIssue)()
        Dim first = input.First, second = input.Second
        Dim issues As New List(Of SpreadsheetValidationIssue)()
        Dim sources = {first, second}
        For role = 0 To 1
            VerifyOrigin(sources(role), role, issues)
        Next
        If String.IsNullOrWhiteSpace(first.WorkbookId) OrElse String.IsNullOrWhiteSpace(first.WorksheetId) OrElse
            Not String.Equals(first.WorkbookId, second.WorkbookId, StringComparison.Ordinal) OrElse
            Not String.Equals(first.WorksheetId, second.WorksheetId, StringComparison.Ordinal) OrElse
            Not String.Equals(first.WorkbookName, second.WorkbookName, StringComparison.OrdinalIgnoreCase) OrElse
            Not String.Equals(first.WorksheetName, second.WorksheetName, StringComparison.OrdinalIgnoreCase) OrElse
            Not String.Equals(If(first.SelectionRevision, String.Empty), If(second.SelectionRevision, String.Empty), StringComparison.Ordinal) Then
            issues.Add(New SpreadsheetValidationIssue("alignment.identity", SpreadsheetValidationSeverity.Error,
                "Both paired ranges must belong to the same captured workbook and worksheet.", "ranges"))
        End If
        If first.AddressDialect <> second.AddressDialect Then
            issues.Add(New SpreadsheetValidationIssue("alignment.dialect", SpreadsheetValidationSeverity.Error,
                "Both paired roles must use the same verified address dialect.", "ranges"))
        End If
        If HasErrors(issues) Then Return Finish(Nothing, issues)

        Dim policy = If(cellPolicy, New SpreadsheetCellPolicyOptions())
        Dim defaultNames = If(defaultLabels, {"Series 1", "Series 2"})
        Dim headerIssues As New List(Of SpreadsheetValidationIssue)()
        Dim hasHeader = TypedNumericRangeParsers.ResolveHeader(New SpreadsheetRangeData(), first.Rows(0)(0), second.Rows(0)(0),
            header, policy, 0, 0, 0, 1, headerIssues)
        For Each issue In headerIssues
            If issue.SelectedRow > 0 Then
                Dim role = issue.SelectedColumn - 1
                issues.Add(Remap(issue, role, 1, sources(role).StartRow, sources(role).StartColumn))
            Else
                issues.Add(issue)
            End If
        Next
        Dim firstName = If(hasHeader, TypedNumericRangeParsers.LabelText(first.Rows(0)(0)), defaultNames(0))
        Dim secondName = If(hasHeader, TypedNumericRangeParsers.LabelText(second.Rows(0)(0)), defaultNames(1))
        For role = 0 To 1
            If {firstName, secondName}(role).Length = 0 Then
                issues.Add(Remap(New SpreadsheetValidationIssue("paired.header", SpreadsheetValidationSeverity.Error,
                    "A usable paired measurement header is required.", "header"), role, 1, sources(role).StartRow, sources(role).StartColumn))
            End If
        Next
        If HasErrors(issues) Then Return Finish(Nothing, issues)

        Dim joined = SpreadsheetSelectionTransport.JoinPairColumns(first, Enumerable.Range(first.StartRow, first.RowCount).ToArray(),
            second, Enumerable.Range(second.StartRow, second.RowCount).ToArray())
        For Each issue In joined.Validation.Issues
            If issue.Code = "alignment.unmatched-first" OrElse issue.Code = "alignment.unmatched-second" Then
                If Not hasHeader OrElse issue.SelectedRow > 1 Then
                    Dim role = If(issue.Code = "alignment.unmatched-first", 0, 1)
                    issues.Add(Remap(issue, role, issue.SelectedRow, issue.WorksheetRow, sources(role).StartColumn))
                End If
            Else
                issues.Add(issue)
            End If
        Next
        If Not joined.Success Then Return Finish(Nothing, issues)
        Dim frame = joined.Data, raw = frame.Data
        Dim candidateIndexes = Enumerable.Range(0, raw.RowCount).
            Where(Function(index) Not hasHeader OrElse (frame.RowIds(index) <> first.StartRow AndAlso frame.RowIds(index) <> second.StartRow)).ToArray()
        If candidateIndexes.Length = 0 Then
            issues.Add(New SpreadsheetValidationIssue("paired.too-few", SpreadsheetValidationSeverity.Error,
                "No common measurement rows remain after removing the selected headers.", "pairs"))
            Return Finish(Nothing, issues)
        End If
        raw.Rows = candidateIndexes.Select(Function(index) raw.Rows(index)).ToList()
        raw.RowCount = raw.Rows.Count
        Dim admission As New UnexpectedNumericObservationAdmission(unexpectedCells)
        Dim parsed = TypedNumericRangeParsers.ParsePaired(raw, New SpreadsheetPairedParseOptions With {
            .Header = SpreadsheetHeaderMode.None, .Missing = SpreadsheetIncompleteObservationPolicy.Skip,
            .MinimumPairs = 1, .CellPolicy = policy}, admission, False, cancellation)
        issues.AddRange(parsed.Validation.Issues.Select(Function(issue) MapIssue(issue, frame, candidateIndexes)))
        skipped = Array.AsReadOnly(admission.SkippedObservations.Select(Function(issue) MapIssue(issue, frame, candidateIndexes)).ToArray())
        If Not parsed.Success Then Return Finish(Nothing, issues)

        Dim pairs As New List(Of SpreadsheetNumericPair)()
        Dim pairOrdinals As New List(Of Integer)()
        For Each pair In parsed.Data.Pairs
            Dim ordinal = pair.First.SelectedRow, originalIndex = candidateIndexes(ordinal - 1)
            pairOrdinals.Add(ordinal)
            pairs.Add(New SpreadsheetNumericPair(Observation(pair.First.Value, frame.SourceAt(originalIndex, 0)),
                                                 Observation(pair.Second.Value, frame.SourceAt(originalIndex, 1))))
        Next
        Dim excluded As New List(Of SpreadsheetExcludedPair)()
        Dim allowed = New HashSet(Of Integer)(pairOrdinals)
        Dim unexpected = New HashSet(Of Integer)(admission.SkippedObservations.Select(Function(issue) issue.SelectedRow))
        For ordinal = 1 To candidateIndexes.Length
            If allowed.Contains(ordinal) Then Continue For
            Dim original = candidateIndexes(ordinal - 1)
            excluded.Add(New SpreadsheetExcludedPair(ordinal, frame.SourceAt(original, 0), frame.SourceAt(original, 1),
                If(unexpected.Contains(ordinal), "unexpected-observation", "incomplete-pair")))
        Next
        Dim provenance As New SpreadsheetPairedProvenance(New SpreadsheetPairedSelection(first, hasHeader),
            New SpreadsheetPairedSelection(second, hasHeader), pairOrdinals, excluded, issues.Concat(skipped))
        Return Finish(New SpreadsheetPairedNumericInput(firstName, secondName, pairs, hasHeader, provenance), issues)
    End Function

    Private Shared Sub VerifyOrigin(source As SpreadsheetRangeData, role As Integer, issues As List(Of SpreadsheetValidationIssue))
        Dim valid = (source.AddressDialect = SpreadsheetAddressDialect.ExcelA1 OrElse source.AddressDialect = SpreadsheetAddressDialect.HostNative) AndAlso
            Not String.IsNullOrWhiteSpace(source.Address) AndAlso source.StartRow > 0 AndAlso source.StartColumn > 0 AndAlso
            CLng(source.StartRow) + source.RowCount - 1 <= SpreadsheetRangeAddress.ExcelMaxRows AndAlso
            source.StartColumn <= SpreadsheetRangeAddress.ExcelMaxColumns
        If valid AndAlso source.AddressDialect = SpreadsheetAddressDialect.ExcelA1 Then
            Try
                Dim address = SpreadsheetRangeAddress.Parse(source.Address, source.WorksheetName)
                valid = address.StartRow = source.StartRow AndAlso address.StartColumn = source.StartColumn AndAlso
                    address.RowCount = source.RowCount AndAlso address.ColumnCount = 1 AndAlso
                    (address.WorkbookName.Length = 0 OrElse String.Equals(address.WorkbookName, source.WorkbookName, StringComparison.OrdinalIgnoreCase))
            Catch ex As ArgumentException
                valid = False
            End Try
        End If
        If Not valid Then issues.Add(Remap(New SpreadsheetValidationIssue("transport.row-map", SpreadsheetValidationSeverity.Error,
            "Paired input bounds must agree with the captured worksheet coordinates.", "origin"), role, 0, 0, 0))
    End Sub

    Private Shared Function Observation(value As Double, source As SpreadsheetTransportCoordinate) As SpreadsheetNumericObservation
        Return New SpreadsheetNumericObservation(value, source.SelectedRow, source.SelectedColumn, source.WorksheetRow, source.WorksheetColumn)
    End Function

    Private Shared Function MapIssue(issue As SpreadsheetValidationIssue, frame As SpreadsheetTransportFrame,
                                     indexes As Integer()) As SpreadsheetValidationIssue
        If issue.SelectedRow = 0 OrElse issue.SelectedColumn = 0 Then Return issue
        Dim source = frame.SourceAt(indexes(issue.SelectedRow - 1), issue.SelectedColumn - 1)
        Return Remap(issue, source.AreaIndex, source.SelectedRow, source.WorksheetRow, source.WorksheetColumn)
    End Function

    Private Shared Function Remap(issue As SpreadsheetValidationIssue, role As Integer, selected As Integer,
                                  worksheetRow As Integer, worksheetColumn As Integer) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message,
            "ranges[" & role.ToString(CultureInfo.InvariantCulture) & "]." & issue.FieldPath,
            selected, If(selected > 0, 1, 0), worksheetRow, worksheetColumn)
    End Function

    Private Shared Function HasErrors(issues As IEnumerable(Of SpreadsheetValidationIssue)) As Boolean
        Return issues.Any(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Error)
    End Function

    Private Shared Function Finish(data As SpreadsheetPairedNumericInput, issues As IEnumerable(Of SpreadsheetValidationIssue)) As SpreadsheetTypedParseResult(Of SpreadsheetPairedNumericInput)
        Return New SpreadsheetTypedParseResult(Of SpreadsheetPairedNumericInput)(data, New SpreadsheetValidationReport(issues))
    End Function
End Class
