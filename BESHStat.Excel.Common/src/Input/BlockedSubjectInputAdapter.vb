Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

''' <summary>One owning blocked projection. Existing complete-wide and typed-cell policies remain authoritative.</summary>
Public NotInheritable Class BlockedSubjectInputAdapter
    Private Sub New()
    End Sub
    Private Shared Sub Issue(issues As List(Of SpreadsheetValidationIssue), code As String, message As String,
                             Optional warning As Boolean = False, Optional cell As SpreadsheetFrameCell = Nothing)
        issues.Add(New SpreadsheetValidationIssue(code, If(warning, SpreadsheetValidationSeverity.Warning, SpreadsheetValidationSeverity.Error), message, "blocked",
            If(cell Is Nothing, 0, cell.SelectedRow), If(cell Is Nothing, 0, cell.SelectedColumn), If(cell Is Nothing, 0, cell.WorksheetRow), If(cell Is Nothing, 0, cell.WorksheetColumn)))
    End Sub
    Private Shared Function Finish(data As BlockedSubjectPreparation, issues As List(Of SpreadsheetValidationIssue)) As SpreadsheetTypedParseResult(Of BlockedSubjectPreparation)
        Dim report As New SpreadsheetValidationReport(issues)
        Return New SpreadsheetTypedParseResult(Of BlockedSubjectPreparation)(If(report.HasErrors, Nothing, data), report)
    End Function
    ' Map only located compact-parser coordinates, after validating each supplied axis.
    ' Global/unknown coordinates are never promoted to a guessed source address.
    Private Shared Function MapDiagnostic(diagnostic As SpreadsheetValidationIssue,
                                          rowIds As IReadOnlyList(Of Integer), columnMap As IReadOnlyList(Of SpreadsheetFrameColumn),
                                          Optional rowsValid As Boolean = True, Optional columnsValid As Boolean = True) As SpreadsheetValidationIssue
        Dim selectedColumn = diagnostic.SelectedColumn, physicalRow = diagnostic.WorksheetRow, physicalColumn = diagnostic.WorksheetColumn
        If rowIds IsNot Nothing AndAlso diagnostic.SelectedRow > 0 Then
            physicalRow = If(rowsValid AndAlso diagnostic.SelectedRow <= rowIds.Count, rowIds(diagnostic.SelectedRow - 1), 0)
        End If
        If columnMap IsNot Nothing AndAlso diagnostic.SelectedColumn > 0 Then
            If columnsValid AndAlso diagnostic.SelectedColumn <= columnMap.Count Then
                Dim sourceColumn = columnMap(diagnostic.SelectedColumn - 1)
                selectedColumn = sourceColumn.SelectedColumn : physicalColumn = sourceColumn.WorksheetColumn
            Else
                selectedColumn = 0 : physicalColumn = 0
            End If
        End If
        Return New SpreadsheetValidationIssue(diagnostic.Code, diagnostic.Severity, diagnostic.Message, diagnostic.FieldPath,
            diagnostic.SelectedRow, selectedColumn, physicalRow, physicalColumn)
    End Function

    Private Shared Function Frame(input As SpreadsheetRangeData, header As SpreadsheetHeaderMode, rowIds As IReadOnlyList(Of Integer),
                                  issues As List(Of SpreadsheetValidationIssue),
                                  Optional columnMap As IReadOnlyList(Of SpreadsheetFrameColumn) = Nothing) As SpreadsheetRectangularDataFrameInput
        If header <> SpreadsheetHeaderMode.None AndAlso header <> SpreadsheetHeaderMode.Required Then Throw New ArgumentException("Blocked roles require explicit None/Required headers.")
        If input IsNot Nothing AndAlso (CLng(input.StartRow) + CLng(input.RowCount) - 1 > Integer.MaxValue OrElse
            CLng(input.StartColumn) + CLng(input.ColumnCount) - 1 > Integer.MaxValue) Then Throw New ArgumentException("Source coordinate bounds are inconsistent.")
        Dim rowsValid = rowIds Is Nothing OrElse (input IsNot Nothing AndAlso rowIds.Count = input.RowCount AndAlso
            rowIds.All(Function(r) r > 0) AndAlso rowIds.Distinct().Count() = rowIds.Count)
        Dim columnsValid = columnMap Is Nothing OrElse (input IsNot Nothing AndAlso columnMap.Count = input.ColumnCount AndAlso
            columnMap.All(Function(c) c IsNot Nothing AndAlso c.SelectedColumn > 0 AndAlso c.WorksheetColumn >= 0))
        If columnsValid AndAlso columnMap IsNot Nothing Then
            columnsValid = columnMap.Select(Function(c) c.SelectedColumn).Distinct().Count() = columnMap.Count AndAlso
                columnMap.Where(Function(c) c.WorksheetColumn > 0).Select(Function(c) c.WorksheetColumn).Distinct().Count() = columnMap.Where(Function(c) c.WorksheetColumn > 0).Count()
        End If
        If Not rowsValid Then Issue(issues, "blocked.row-map", "Physical row IDs must be positive, unique and cover the entire capture, including any header.")
        If Not columnsValid Then Issue(issues, "blocked.column-map", "The captured column map must cover distinct valid selected and known physical columns.")
        Dim parsed = RectangularCategoricalParsers.ParseDataFrame(input, New SpreadsheetDataFrameParseOptions With {.Header = header, .RejectDuplicateNames = False})
        For Each diagnostic As SpreadsheetValidationIssue In parsed.Validation.Issues
            issues.Add(MapDiagnostic(diagnostic, rowIds, columnMap, rowsValid, columnsValid))
        Next
        If Not parsed.Success OrElse Not rowsValid OrElse Not columnsValid Then Return Nothing
        Dim f = parsed.Data
        If rowIds Is Nothing AndAlso columnMap Is Nothing Then Return f
        Dim rows As New List(Of IReadOnlyList(Of SpreadsheetFrameCell))
        For Each row In f.Rows
            rows.Add(Array.AsReadOnly(row.Select(Function(c, i) New SpreadsheetFrameCell(c.ToCellValue(), c.SelectedRow,
                If(columnMap Is Nothing, c.SelectedColumn, columnMap(i).SelectedColumn),
                If(rowIds Is Nothing, c.WorksheetRow, rowIds(c.SelectedRow - 1)),
                If(columnMap Is Nothing, c.WorksheetColumn, columnMap(i).WorksheetColumn))).ToArray()))
        Next
        Return New SpreadsheetRectangularDataFrameInput(If(columnMap, f.Columns), rows, f.WorkbookName, f.WorksheetName, f.WorksheetId,
            f.WorkbookId, f.SourceAddress, f.SelectionId, f.SelectionRevision, f.DateSystem)
    End Function
    Private Shared Function Headers(input As SpreadsheetRangeData, header As SpreadsheetHeaderMode,
                                    rows As IReadOnlyList(Of Integer), columns As IReadOnlyList(Of SpreadsheetFrameColumn)) As IEnumerable(Of SpreadsheetFrameCell)
        If header = SpreadsheetHeaderMode.None Then Return Array.Empty(Of SpreadsheetFrameCell)()
        Return Enumerable.Range(0, input.ColumnCount).Select(Function(c) New SpreadsheetFrameCell(input.Rows(0)(c), 1,
            If(columns Is Nothing, c + 1, columns(c).SelectedColumn), If(rows IsNot Nothing, rows(0), input.StartRow),
            If(columns IsNot Nothing, columns(c).WorksheetColumn, If(input.StartColumn > 0, input.StartColumn + c, 0)))).ToArray()
    End Function
    Private Shared Sub ValidatePolicy(policy As SpreadsheetCellPolicyOptions)
        If policy Is Nothing OrElse Not [Enum].IsDefined(GetType(SpreadsheetMissingTextPolicy), policy.MissingText) OrElse
            Not [Enum].IsDefined(GetType(SpreadsheetErrorPolicy), policy.Errors) OrElse Not [Enum].IsDefined(GetType(SpreadsheetNumericTextPolicy), policy.NumericText) Then Throw New ArgumentException("Invalid explicit typed-cell policy.")
        policy.GetNumericCulture()
    End Sub
    Private Shared Function Numeric(cell As SpreadsheetFrameCell, policy As SpreadsheetCellPolicyOptions) As SpreadsheetNumericObservation
        ' Errors/nonfinite are never missing in this domain, even if a legacy importer permits that conversion.
        If cell.Kind = SpreadsheetCellKind.CellError Then Throw New ArgumentException("An error cell is not a missing blocked response.")
        Dim value = SpreadsheetCellValuePolicy.Evaluate(cell.ToCellValue(), policy)
        If value.IsMissing Then Return Nothing
        If value.IsError OrElse Not value.HasNumericValue Then Throw New ArgumentException("A finite numeric blocked response is required.")
        Return New SpreadsheetNumericObservation(value.NumericValue, cell.SelectedRow, cell.SelectedColumn, cell.WorksheetRow, cell.WorksheetColumn)
    End Function
    Private Shared Function Category(cell As SpreadsheetFrameCell, policy As SpreadsheetCellPolicyOptions, ignoreCase As Boolean) As SpreadsheetCategoryValue
        If cell.Kind = SpreadsheetCellKind.CellError OrElse SpreadsheetCellValuePolicy.Evaluate(cell.ToCellValue(), policy).IsMissing Then Throw New ArgumentException("Subject, visit and supplied group roles must be nonmissing typed categories.")
        Return New SpreadsheetCategoryValue(cell.ToCellValue(), ignoreCase)
    End Function
    Private Shared Function Complete(subjects As IList(Of SpreadsheetCategoryValue), visits As IList(Of SpreadsheetCategoryValue), names As IList(Of String),
                                     cells As List(Of BlockedSubjectCell), options As BlockedSubjectOptions, frame As SpreadsheetRectangularDataFrameInput,
                                     issues As List(Of SpreadsheetValidationIssue), boundedLong As Boolean, cancellation As CancellationToken, Optional headers As IEnumerable(Of SpreadsheetFrameCell) = Nothing, Optional wideSources As SpreadsheetNumericBlocks = Nothing) As BlockedSubjectPreparation
        Dim counts(subjects.Count - 1) As Integer
        For Each c In cells
            cancellation.ThrowIfCancellationRequested()
            If c.Presence = BlockedResponsePresence.Present Then counts(c.SubjectIndex) += 1
        Next
        Dim included As New List(Of Integer)
        For s = 0 To subjects.Count - 1
            If counts(s) = names.Count OrElse options.Missing = BlockedSubjectMissingPolicy.PreserveIncomplete Then
                included.Add(s)
            Else
                Issue(issues, If(options.Missing = BlockedSubjectMissingPolicy.Reject, "blocked.incomplete", "blocked.incomplete-skipped"), "The entire incomplete logical block is excluded: ordinal " & (s + 1).ToString(Globalization.CultureInfo.InvariantCulture), options.Missing = BlockedSubjectMissingPolicy.SkipIncompleteBlocks)
            End If
        Next
        If names.Count < options.MinimumTreatments OrElse included.Count < options.MinimumBlocks Then Issue(issues, "blocked.too-few", "Too few admitted subjects or treatments after whole-block exclusion.")
        Dim dense = Not boundedLong OrElse CLng(subjects.Count) * CLng(names.Count) <= 10000L
        If Not dense Then Issue(issues, "blocked.dense-unavailable", "The long subject-by-visit cross product exceeds the existing 10000-cell projection budget. Sparse observations remain available; no dense report is prepared.", True)
        Return New BlockedSubjectPreparation(subjects, names, visits, cells, included, options, frame, issues, dense, headers, wideSources)
    End Function
    Public Shared Function PrepareWide(input As SpreadsheetRangeData, parseOptions As SpreadsheetBlockParseOptions,
                                       options As BlockedSubjectOptions, Optional rowIds As IReadOnlyList(Of Integer) = Nothing,
                                       Optional names As IReadOnlyList(Of String) = Nothing, Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of BlockedSubjectPreparation)
        Return PrepareWide(input, parseOptions, options, rowIds, names, cancellation, Nothing)
    End Function

    ''' <summary>Prepare wide complete blocks, with an explicit disposition for unexpected typed numeric cells.</summary>
    Public Shared Function PrepareWide(input As SpreadsheetRangeData, parseOptions As SpreadsheetBlockParseOptions,
                                       options As BlockedSubjectOptions, unexpectedCells As UnexpectedNumericCellPolicy,
                                       Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of BlockedSubjectPreparation)
        Return PrepareWide(input, parseOptions, options, Nothing, Nothing, cancellation, New UnexpectedNumericObservationAdmission(unexpectedCells))
    End Function

    Private Shared Function PrepareWide(input As SpreadsheetRangeData, parseOptions As SpreadsheetBlockParseOptions,
                                        options As BlockedSubjectOptions, rowIds As IReadOnlyList(Of Integer),
                                        names As IReadOnlyList(Of String), cancellation As CancellationToken,
                                        admission As UnexpectedNumericObservationAdmission) As SpreadsheetTypedParseResult(Of BlockedSubjectPreparation)
        Dim issues As New List(Of SpreadsheetValidationIssue)
        Try
            cancellation.ThrowIfCancellationRequested()
            If options Is Nothing OrElse parseOptions Is Nothing OrElse parseOptions.CellPolicy Is Nothing Then Throw New ArgumentException("Explicit parsing and blocked policies are required.")
            ValidatePolicy(parseOptions.CellPolicy)
            If Not [Enum].IsDefined(GetType(SpreadsheetIncompleteObservationPolicy), parseOptions.Missing) OrElse parseOptions.MinimumBlocks < 1 OrElse parseOptions.MinimumTreatments < 1 Then Throw New ArgumentException("Invalid explicit wide parsing options.")
            Dim f = Frame(input, parseOptions.Header, rowIds, issues)
            If f Is Nothing Then Return Finish(Nothing, issues)
            Dim rejectedCells As New HashSet(Of Tuple(Of Integer, Integer))
            ' Reuse the complete-block owner, including its legacy label/header checks and whole-row exclusion.
            If options.Missing <> BlockedSubjectMissingPolicy.PreserveIncomplete Then
                Dim old = PairedBlockInputPolicy.ParseBlocks(input, New SpreadsheetBlockParseOptions With {.Header = parseOptions.Header,
                    .Missing = If(options.Missing = BlockedSubjectMissingPolicy.Reject, SpreadsheetIncompleteObservationPolicy.Reject, SpreadsheetIncompleteObservationPolicy.Skip),
                    .MinimumBlocks = options.MinimumBlocks, .MinimumTreatments = options.MinimumTreatments, .RequireUniqueNames = parseOptions.RequireUniqueNames, .CellPolicy = parseOptions.CellPolicy}, rowIds, names, admission, cancellation)
                issues.AddRange(old.Validation.Issues)
                If admission IsNot Nothing Then
                    issues.AddRange(admission.SkippedObservations)
                    rejectedCells.UnionWith(admission.SkippedObservations.Select(Function(cell) Tuple.Create(cell.SelectedRow, cell.SelectedColumn)))
                End If
                If Not old.Success Then Return Finish(Nothing, issues)
            End If
            If names IsNot Nothing AndAlso names.Count <> f.ColumnCount Then Throw New ArgumentException("Treatment names must cover every selected column.")
            Dim labels As New List(Of String)
            For c = 0 To f.ColumnCount - 1
                labels.Add(If(parseOptions.Header = SpreadsheetHeaderMode.Required, input.Rows(0)(c).TextValue,
                    If(names Is Nothing, "Series" & (c + 1).ToString(Globalization.CultureInfo.InvariantCulture), names(c))))
            Next
            If parseOptions.RequireUniqueNames AndAlso labels.Distinct(StringComparer.Ordinal).Count() <> labels.Count Then Throw New ArgumentException("Treatment names must be unique.")
            Dim cells As New List(Of BlockedSubjectCell)
            For r = 0 To f.RowCount - 1
                cancellation.ThrowIfCancellationRequested()
                For c = 0 To f.ColumnCount - 1
                    Dim source = f.Cell(r, c)
                    Try
                        Dim response = If(rejectedCells.Count > 0 AndAlso rejectedCells.Contains(Tuple.Create(source.SelectedRow, source.SelectedColumn)),
                            Nothing, Numeric(source, parseOptions.CellPolicy))
                        cells.Add(New BlockedSubjectCell(r, c, cells.Count, If(response Is Nothing, BlockedResponsePresence.ObservedMissing, BlockedResponsePresence.Present), response, source, Nothing, Nothing, Nothing))
                    Catch ex As ArgumentException
                        Issue(issues, "blocked.observation", ex.Message, cell:=source)
                    End Try
                Next
            Next
            Return Finish(Complete(Enumerable.Repeat(Of SpreadsheetCategoryValue)(Nothing, f.RowCount).ToList(), Enumerable.Repeat(Of SpreadsheetCategoryValue)(Nothing, labels.Count).ToList(), labels, cells, options, f, issues, False, cancellation, Headers(input, parseOptions.Header, rowIds, Nothing)), issues)
        Catch ex As ArgumentException
            Issue(issues, "blocked.invalid", ex.Message) : Return Finish(Nothing, issues)
        End Try
    End Function
    Private Shared Function Ordered(encountered As List(Of SpreadsheetCategoryValue), requested As IReadOnlyList(Of SpreadsheetCategoryValue)) As List(Of SpreadsheetCategoryValue)
        If requested Is Nothing Then Return encountered
        If requested.Any(Function(c) c Is Nothing) OrElse requested.Count <> encountered.Count OrElse requested.Select(Function(c) c.Key).Distinct(StringComparer.Ordinal).Count() <> requested.Count OrElse Not New HashSet(Of String)(requested.Select(Function(c) c.Key), StringComparer.Ordinal).SetEquals(encountered.Select(Function(c) c.Key)) Then Throw New ArgumentException("Explicit axis order must cover each known typed level exactly once.")
        Return requested.ToList()
    End Function
    Public Shared Function PrepareLong(input As SpreadsheetRangeData, roles As SpreadsheetRepeatedParseOptions,
                                       options As BlockedSubjectOptions, Optional subjectOrder As IReadOnlyList(Of SpreadsheetCategoryValue) = Nothing,
                                       Optional visitOrder As IReadOnlyList(Of SpreadsheetCategoryValue) = Nothing,
                                       Optional rowIds As IReadOnlyList(Of Integer) = Nothing,
                                       Optional cancellation As CancellationToken = Nothing,
                                       Optional columnMap As IReadOnlyList(Of SpreadsheetFrameColumn) = Nothing) As SpreadsheetTypedParseResult(Of BlockedSubjectPreparation)
        Dim issues As New List(Of SpreadsheetValidationIssue)
        Try
            cancellation.ThrowIfCancellationRequested()
            If roles Is Nothing OrElse options Is Nothing OrElse roles.CellPolicy Is Nothing Then Throw New ArgumentException("Explicit roles and blocked policy are required.")
            Dim modelRoles = TryCast(roles, SpreadsheetMixedModelParseOptions)
            If modelRoles IsNot Nothing AndAlso (modelRoles.FixedEffectColumnIndices Is Nothing OrElse modelRoles.RandomGroupColumnIndices Is Nothing OrElse
                modelRoles.FixedEffectColumnIndices.Length <> 0 OrElse modelRoles.RandomGroupColumnIndices.Length <> 0) Then Throw New ArgumentException("Mixed-model fixed/random roles are not a blocked projection policy.")
            ValidatePolicy(roles.CellPolicy)
            If Not [Enum].IsDefined(GetType(SpreadsheetIncompleteObservationPolicy), roles.Missing) OrElse roles.MinimumObservations < 1 OrElse roles.MinimumSubjects < 1 OrElse Not roles.RejectDuplicateSubjectVisits Then Throw New ArgumentException("Invalid or unsupported blocked role options; duplicates must be rejected.")
            Dim f = Frame(input, roles.Header, rowIds, issues, columnMap)
            If f Is Nothing Then Return Finish(Nothing, issues)
            Dim columns = New Integer() {roles.SubjectColumnIndex, roles.VisitColumnIndex, roles.ResponseColumnIndex}.ToList()
            If roles.GroupColumnIndex <> -1 Then columns.Add(roles.GroupColumnIndex)
            If columns.Any(Function(c) c < 0 OrElse c >= f.ColumnCount) OrElse columns.Distinct().Count() <> columns.Count Then Throw New ArgumentException("Subject, visit, response and optional group roles must be distinct valid columns.")
            Dim subjects As New List(Of SpreadsheetCategoryValue), visits As New List(Of SpreadsheetCategoryValue)
            Dim si As New Dictionary(Of String, Integer)(StringComparer.Ordinal), vi As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
            Dim groups As New Dictionary(Of String, String)(StringComparer.Ordinal)
            Dim seen As New HashSet(Of Tuple(Of String, String))
            Dim cells As New List(Of BlockedSubjectCell)
            For r = 0 To f.RowCount - 1
                cancellation.ThrowIfCancellationRequested()
                Dim ss = f.Cell(r, roles.SubjectColumnIndex), vs = f.Cell(r, roles.VisitColumnIndex), rs = f.Cell(r, roles.ResponseColumnIndex)
                Dim diagnosticSource = ss
                Try
                Dim subject = Category(ss, roles.CellPolicy, roles.IgnoreCategoryCase)
                diagnosticSource = vs
                Dim visit = Category(vs, roles.CellPolicy, roles.IgnoreCategoryCase)
                If Not seen.Add(Tuple.Create(subject.Key, visit.Key)) Then Throw New ArgumentException("Duplicate subject/visit records are ambiguous, including records with blank responses.")
                If Not si.ContainsKey(subject.Key) Then
                    si.Add(subject.Key, subjects.Count) : subjects.Add(subject)
                End If
                If Not vi.ContainsKey(visit.Key) Then
                    vi.Add(visit.Key, visits.Count) : visits.Add(visit)
                End If
                Dim gs As SpreadsheetFrameCell = Nothing
                If roles.GroupColumnIndex >= 0 Then
                    gs = f.Cell(r, roles.GroupColumnIndex)
                    diagnosticSource = gs
                    Dim group = Category(gs, roles.CellPolicy, roles.IgnoreCategoryCase), previous As String = Nothing
                    If groups.TryGetValue(subject.Key, previous) AndAlso previous <> group.Key Then Throw New ArgumentException("A subject cannot be silently merged across treatment groups.")
                    groups(subject.Key) = group.Key
                End If
                diagnosticSource = vs
                If roles.RequireAscendingVisits OrElse roles.InterpretVisitAsDate Then
                    If visit.Kind <> SpreadsheetCellKind.Number Then Throw New ArgumentException("Explicit time/calendar visits must be numeric.")
                    If roles.InterpretVisitAsDate AndAlso Not SpreadsheetCellValuePolicy.Evaluate(vs.ToCellValue(), roles.CellPolicy, input.DateSystem, True, input.DateSerialOrigin).HasDateValue Then Throw New ArgumentException("A verified date system is required.")
                End If
                diagnosticSource = rs
                Dim response = Numeric(rs, roles.CellPolicy)
                cells.Add(New BlockedSubjectCell(si(subject.Key), vi(visit.Key), r, If(response Is Nothing, BlockedResponsePresence.ObservedMissing, BlockedResponsePresence.Present), response, rs, ss, vs, gs))
                Catch ex As ArgumentException
                    Issue(issues, "blocked.observation", ex.Message, cell:=diagnosticSource)
                End Try
            Next
            ' Existing longitudinal owner remains responsible for explicitly requested numeric/calendar visit policy.
            If roles.RequireAscendingVisits OrElse roles.InterpretVisitAsDate Then
                Dim parsed = LongitudinalParsers.ParseRepeatedSubjects(input, New SpreadsheetRepeatedParseOptions With {.Header = roles.Header, .SubjectColumnIndex = roles.SubjectColumnIndex,
                    .VisitColumnIndex = roles.VisitColumnIndex, .ResponseColumnIndex = roles.ResponseColumnIndex, .GroupColumnIndex = roles.GroupColumnIndex,
                    .Missing = SpreadsheetIncompleteObservationPolicy.Skip, .CellPolicy = roles.CellPolicy, .IgnoreCategoryCase = roles.IgnoreCategoryCase,
                    .RequireAscendingVisits = roles.RequireAscendingVisits, .InterpretVisitAsDate = roles.InterpretVisitAsDate})
                For Each diagnostic As SpreadsheetValidationIssue In parsed.Validation.Issues
                    issues.Add(MapDiagnostic(diagnostic, rowIds, columnMap))
                Next
                If Not parsed.Success Then Return Finish(Nothing, issues)
            End If
            Dim orderedSubjects = Ordered(subjects, subjectOrder), orderedVisits = Ordered(visits, visitOrder)
            Dim sOrder = orderedSubjects.Select(Function(c, i) New With {.Key = c.Key, .Index = i}).ToDictionary(Function(c) c.Key, Function(c) c.Index)
            Dim vOrder = orderedVisits.Select(Function(c, i) New With {.Key = c.Key, .Index = i}).ToDictionary(Function(c) c.Key, Function(c) c.Index)
            Dim mapped = cells.Select(Function(c) New BlockedSubjectCell(sOrder(subjects(c.SubjectIndex).Key), vOrder(visits(c.TreatmentIndex).Key), c.ObservationOrdinal, c.Presence, c.Response, c.ResponseSource, c.SubjectSource, c.VisitSource, c.GroupSource)).ToList()
            Return Finish(Complete(orderedSubjects, orderedVisits, orderedVisits.Select(Function(c) c.DisplayText).ToList(), mapped, options, f, issues, True, cancellation, Headers(input, roles.Header, rowIds, columnMap)), issues)
        Catch ex As ArgumentException
            Issue(issues, "blocked.invalid", ex.Message) : Return Finish(Nothing, issues)
        End Try
    End Function
    ''' <summary>Honest legacy complete input bridge; verifies attached evidence before consuming any value.</summary>
    Public Shared Function FromComplete(matrix As Double(,), names As String(), Optional evidence As SpreadsheetNumericBlocks = Nothing) As BlockedSubjectPreparation
        If matrix Is Nothing OrElse names Is Nothing OrElse matrix.GetLength(0) < 1 OrElse matrix.GetLength(1) < 2 OrElse matrix.GetLength(1) <> names.Length Then Throw New ArgumentException("Complete rows and at least two named treatments are required.")
        If evidence IsNot Nothing AndAlso (evidence.Blocks.Count <> matrix.GetLength(0) OrElse Not evidence.Names.SequenceEqual(names, StringComparer.Ordinal)) Then Throw New ArgumentException("The legacy DTO no longer matches its captured block evidence.")
        If evidence IsNot Nothing Then
            Dim selectedRows As New HashSet(Of Integer)
            Dim selectedColumns = evidence.Blocks(0).Select(Function(c) c.SelectedColumn).ToArray()
            Dim knownColumns(names.Length - 1) As Integer
            Dim physicalOwners As New Dictionary(Of Integer, Integer)
            For Each block In evidence.Blocks
                If Not selectedRows.Add(block(0).SelectedRow) OrElse block.Any(Function(c) c.SelectedRow <> block(0).SelectedRow) OrElse
                    block.Select(Function(c) c.SelectedColumn).Distinct().Count() <> block.Count OrElse
                    block.Where(Function(c) c.WorksheetColumn > 0).Select(Function(c) c.WorksheetColumn).Distinct().Count() <> block.Where(Function(c) c.WorksheetColumn > 0).Count() Then Throw New ArgumentException("Duplicate or inconsistent complete-wide source coordinates.")
                For c = 0 To block.Count - 1
                    Dim source = block(c)
                    If source.SelectedColumn <> selectedColumns(c) Then Throw New ArgumentException("Selected treatment-column identity changes between complete blocks.")
                    If source.WorksheetColumn > 0 Then
                        Dim owner As Integer
                        If (knownColumns(c) > 0 AndAlso knownColumns(c) <> source.WorksheetColumn) OrElse
                            (physicalOwners.TryGetValue(source.WorksheetColumn, owner) AndAlso owner <> c) Then Throw New ArgumentException("Known physical treatment-column identity conflicts between complete blocks.")
                        knownColumns(c) = source.WorksheetColumn : physicalOwners(source.WorksheetColumn) = c
                    End If
                Next
            Next
        End If
        Dim cells As New List(Of BlockedSubjectCell), physicalRows As New HashSet(Of Integer)
        For r = 0 To matrix.GetLength(0) - 1
            Dim physical = If(evidence Is Nothing, 0, evidence.Blocks(r)(0).WorksheetRow)
            If physical > 0 AndAlso Not physicalRows.Add(physical) Then Throw New ArgumentException("Duplicate physical block row.")
            For c = 0 To matrix.GetLength(1) - 1
                Dim response = If(evidence Is Nothing, New SpreadsheetNumericObservation(matrix(r, c), r + 1, c + 1, 0, 0), evidence.Blocks(r)(c))
                If response.WorksheetRow <> physical OrElse BitConverter.DoubleToInt64Bits(response.Value) <> BitConverter.DoubleToInt64Bits(matrix(r, c)) Then Throw New ArgumentException("Source values/physical rows disagree with the complete wide matrix.")
                cells.Add(New BlockedSubjectCell(r, c, cells.Count, BlockedResponsePresence.Present, response, Nothing, Nothing, Nothing, Nothing))
            Next
        Next
        Dim issues As New List(Of SpreadsheetValidationIssue)
        Return Complete(Enumerable.Repeat(Of SpreadsheetCategoryValue)(Nothing, matrix.GetLength(0)).ToList(), Enumerable.Repeat(Of SpreadsheetCategoryValue)(Nothing, names.Length).ToList(), names.ToList(), cells, New BlockedSubjectOptions(), Nothing, issues, False, Nothing, wideSources:=evidence)
    End Function
End Class
