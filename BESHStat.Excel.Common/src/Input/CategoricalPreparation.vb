Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Public Enum CategoricalOriginKind
    CountCells
    IndividualPairs
End Enum

''' <summary>Original explicit parsing choices, including typed-cell policy, copied before admission.</summary>
Public NotInheritable Class CategoricalParsingSnapshot
    Friend Sub New(counts As SpreadsheetContingencyCountParseOptions, pairs As SpreadsheetContingencyPairsParseOptions)
        IsPairs = pairs IsNot Nothing
        If IsPairs Then
            Header = pairs.Header : Missing = pairs.Missing : FirstColumnIndex = pairs.FirstColumnIndex : SecondColumnIndex = pairs.SecondColumnIndex
            MinimumRows = pairs.MinimumRows : MinimumColumns = pairs.MinimumColumns : IgnoreTextCase = pairs.IgnoreTextCase
            SavePolicy(pairs.CellPolicy)
        Else
            HasColumnHeaders = counts.HasColumnHeaders : HasRowLabels = counts.HasRowLabels : TreatMissingAsZero = counts.TreatMissingAsZero
            AllowZeroTotal = counts.AllowZeroTotal
            MinimumRows = counts.MinimumRows : MinimumColumns = counts.MinimumColumns : IgnoreTextCase = counts.IgnoreTextCase
            SavePolicy(counts.CellPolicy)
        End If
    End Sub
    Private Sub SavePolicy(policy As SpreadsheetCellPolicyOptions)
        hasPolicy = policy IsNot Nothing
        If policy Is Nothing Then Return
        missingTextValue = policy.MissingText : errorsValue = policy.Errors : numericTextValue = policy.NumericText
        cultureValue = policy.NumericCultureName : booleanValue = policy.AllowBooleanNumbers : dateValue = policy.AllowDateSerialNumbers
    End Sub
    Public ReadOnly Property IsPairs As Boolean
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property Missing As SpreadsheetIncompleteObservationPolicy
    Public ReadOnly Property FirstColumnIndex As Integer
    Public ReadOnly Property SecondColumnIndex As Integer
    Public ReadOnly Property HasColumnHeaders As Boolean
    Public ReadOnly Property HasRowLabels As Boolean
    Public ReadOnly Property TreatMissingAsZero As Boolean
    Friend ReadOnly Property AllowZeroTotal As Boolean
    Public ReadOnly Property MinimumRows As Integer
    Public ReadOnly Property MinimumColumns As Integer
    Public ReadOnly Property IgnoreTextCase As Boolean
    Public ReadOnly Property HasCellPolicy As Boolean
        Get
            Return hasPolicy
        End Get
    End Property
    Private hasPolicy As Boolean
    Private missingTextValue As SpreadsheetMissingTextPolicy
    Private errorsValue As SpreadsheetErrorPolicy
    Private numericTextValue As SpreadsheetNumericTextPolicy
    Private cultureValue As String
    Private booleanValue As Boolean
    Private dateValue As Boolean
    Public ReadOnly Property MissingText As SpreadsheetMissingTextPolicy
        Get
            Return missingTextValue
        End Get
    End Property
    Public ReadOnly Property Errors As SpreadsheetErrorPolicy
        Get
            Return errorsValue
        End Get
    End Property
    Public ReadOnly Property NumericText As SpreadsheetNumericTextPolicy
        Get
            Return numericTextValue
        End Get
    End Property
    Public ReadOnly Property NumericCultureName As String
        Get
            Return cultureValue
        End Get
    End Property
    Public ReadOnly Property AllowBooleanNumbers As Boolean
        Get
            Return booleanValue
        End Get
    End Property
    Public ReadOnly Property AllowDateSerialNumbers As Boolean
        Get
            Return dateValue
        End Get
    End Property
    Private Function Policy() As SpreadsheetCellPolicyOptions
        If Not HasCellPolicy Then Return Nothing
        Return New SpreadsheetCellPolicyOptions With {.MissingText = MissingText, .Errors = Errors, .NumericText = NumericText,
            .NumericCultureName = NumericCultureName, .AllowBooleanNumbers = AllowBooleanNumbers, .AllowDateSerialNumbers = AllowDateSerialNumbers}
    End Function
    Friend Function CountOptions() As SpreadsheetContingencyCountParseOptions
        Return New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = HasColumnHeaders, .HasRowLabels = HasRowLabels,
            .TreatMissingAsZero = TreatMissingAsZero, .AllowZeroTotal = AllowZeroTotal, .MinimumRows = MinimumRows,
            .MinimumColumns = MinimumColumns, .IgnoreTextCase = IgnoreTextCase, .CellPolicy = Policy()}
    End Function
    Friend Function PairOptions() As SpreadsheetContingencyPairsParseOptions
        Return New SpreadsheetContingencyPairsParseOptions With {.Header = Header, .Missing = Missing, .FirstColumnIndex = FirstColumnIndex,
            .SecondColumnIndex = SecondColumnIndex, .MinimumRows = MinimumRows, .MinimumColumns = MinimumColumns, .IgnoreTextCase = IgnoreTextCase, .CellPolicy = Policy()}
    End Function
End Class

''' <summary>Compact capture positions are separate from selected and physical identities. Zero is unknown physical identity.</summary>
Public NotInheritable Class CategoricalSourceMap
    Public Sub New(selectedRows As IEnumerable(Of Integer), physicalRows As IEnumerable(Of Integer), columns As IEnumerable(Of SpreadsheetFrameColumn))
        Me.SelectedRows = If(selectedRows Is Nothing, Nothing, Array.AsReadOnly(selectedRows.ToArray()))
        Me.PhysicalRows = If(physicalRows Is Nothing, Nothing, Array.AsReadOnly(physicalRows.ToArray()))
        Me.Columns = If(columns Is Nothing, Nothing, Array.AsReadOnly(columns.ToArray()))
    End Sub
    Public ReadOnly Property SelectedRows As IReadOnlyList(Of Integer)
    Public ReadOnly Property PhysicalRows As IReadOnlyList(Of Integer)
    Public ReadOnly Property Columns As IReadOnlyList(Of SpreadsheetFrameColumn)
End Class

Public NotInheritable Class CategoricalAxisLevel
    Friend Sub New(value As SpreadsheetCategoryValue, synthetic As Boolean?, source As SpreadsheetFrameCell)
        Me.Value = value : IsSynthetic = synthetic : Me.Source = source
    End Sub
    Public ReadOnly Property Value As SpreadsheetCategoryValue
    ''' <summary>Nothing when an older validated selection did not capture its header choices.</summary>
    Public ReadOnly Property IsSynthetic As Boolean?
    ''' <summary>Actual selected axis-label cell or first admitted level occurrence; Nothing for synthetic axes.</summary>
    Public ReadOnly Property Source As SpreadsheetFrameCell
End Class

Public NotInheritable Class CategoricalPairRecord
    Friend Sub New(first As SpreadsheetFrameCell, second As SpreadsheetFrameCell, rowIndex As Integer, columnIndex As Integer)
        Me.First = first : Me.Second = second : Me.RowIndex = rowIndex : Me.ColumnIndex = columnIndex
    End Sub
    Public ReadOnly Property First As SpreadsheetFrameCell
    Public ReadOnly Property Second As SpreadsheetFrameCell
    Public ReadOnly Property RowIndex As Integer
    Public ReadOnly Property ColumnIndex As Integer
End Class

Public NotInheritable Class CategoricalExcludedPair
    Friend Sub New(first As SpreadsheetFrameCell, second As SpreadsheetFrameCell, reason As String)
        Me.First = first : Me.Second = second : Me.Reason = reason
    End Sub
    Public ReadOnly Property First As SpreadsheetFrameCell
    Public ReadOnly Property Second As SpreadsheetFrameCell
    Public ReadOnly Property Reason As String
End Class

Public NotInheritable Class CategoricalCountCell
    Friend Sub New(row As Integer, column As Integer, count As Long, source As SpreadsheetFrameCell, contributors As IEnumerable(Of CategoricalPairRecord))
        RowIndex = row : ColumnIndex = column : Me.Count = count : Me.Source = source
        Me.Contributors = Array.AsReadOnly(contributors.ToArray())
    End Sub
    Public ReadOnly Property RowIndex As Integer
    Public ReadOnly Property ColumnIndex As Integer
    Public ReadOnly Property Count As Long
    ''' <summary>One actual count source; Nothing for an aggregate of individual pairs.</summary>
    Public ReadOnly Property Source As SpreadsheetFrameCell
    Public ReadOnly Property Contributors As IReadOnlyList(Of CategoricalPairRecord)
End Class

''' <summary>Immutable admitted categorical identity. Constructors are internal; count tables never expand into subjects.</summary>
Public NotInheritable Class PreparedContingencyInput
    Inherits SpreadsheetAnalysisInput
    Friend Sub New(selection As ContingencyCountSelection, kind As CategoricalOriginKind,
                   rows As IEnumerable(Of CategoricalAxisLevel), columns As IEnumerable(Of CategoricalAxisLevel),
                   cells As IEnumerable(Of CategoricalCountCell), pairs As IEnumerable(Of CategoricalPairRecord),
                   excluded As IEnumerable(Of CategoricalExcludedPair), headers As IEnumerable(Of SpreadsheetFrameCell),
                   validation As SpreadsheetValidationReport, Optional selectionId As String = "", Optional revision As String = "", Optional parsing As CategoricalParsingSnapshot = Nothing, Optional transport As SpreadsheetTransportFrame = Nothing)
        Me.Selection = selection : OriginKind = kind
        RowLevels = Array.AsReadOnly(rows.ToArray()) : ColumnLevels = Array.AsReadOnly(columns.ToArray())
        Me.Cells = Array.AsReadOnly(cells.ToArray()) : Me.Pairs = Array.AsReadOnly(pairs.ToArray())
        ExcludedPairs = Array.AsReadOnly(excluded.ToArray()) : Me.Headers = Array.AsReadOnly(headers.ToArray())
        Me.Validation = validation : Me.SelectionId = selectionId : SelectionRevision = revision
        Me.Parsing = parsing
        Me.Transport = transport
    End Sub
    Public ReadOnly Property Selection As ContingencyCountSelection
    Public ReadOnly Property OriginKind As CategoricalOriginKind
    Public ReadOnly Property RowLevels As IReadOnlyList(Of CategoricalAxisLevel)
    Public ReadOnly Property ColumnLevels As IReadOnlyList(Of CategoricalAxisLevel)
    Public ReadOnly Property Cells As IReadOnlyList(Of CategoricalCountCell)
    Public ReadOnly Property Pairs As IReadOnlyList(Of CategoricalPairRecord)
    Public ReadOnly Property ExcludedPairs As IReadOnlyList(Of CategoricalExcludedPair)
    Public ReadOnly Property Headers As IReadOnlyList(Of SpreadsheetFrameCell)
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property SelectionId As String
    Public ReadOnly Property SelectionRevision As String
    Public ReadOnly Property Parsing As CategoricalParsingSnapshot
    Public ReadOnly Property Transport As SpreadsheetTransportFrame
    Public ReadOnly Property Table As SpreadsheetContingencyTableInput
        Get
            Return Selection.Table
        End Get
    End Property
End Class

Public NotInheritable Class CategoricalInputPreparation
    Private Sub New()
    End Sub
    ''' <summary>Local acquisition/dense projection budget; independent of counts' grand total and legacy parser limits.</summary>
    Public Const MaximumCells As Integer = 10000
    Private Shared Function Problem(code As String, message As String) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, "categorical.source")
    End Function
    Private Shared Function Finish(data As PreparedContingencyInput, issues As IEnumerable(Of SpreadsheetValidationIssue)) As SpreadsheetTypedParseResult(Of PreparedContingencyInput)
        Dim validation As New SpreadsheetValidationReport(issues)
        Return New SpreadsheetTypedParseResult(Of PreparedContingencyInput)(If(validation.HasErrors, Nothing, data), validation)
    End Function
    Private Shared Function Snapshot(input As SpreadsheetRangeData, issues As List(Of SpreadsheetValidationIssue)) As SpreadsheetRangeData
        If input Is Nothing OrElse input.RowCount < 1 OrElse input.ColumnCount < 1 OrElse input.Rows Is Nothing OrElse
            input.Rows.Count <> input.RowCount OrElse input.Rows.Any(Function(r) r Is Nothing OrElse r.Count <> input.ColumnCount) OrElse
            input.StartRow < 0 OrElse input.StartColumn < 0 OrElse
            CLng(input.StartRow) + input.RowCount > CLng(Integer.MaxValue) + 1 OrElse CLng(input.StartColumn) + input.ColumnCount > CLng(Integer.MaxValue) + 1 Then
            issues.Add(Problem("categorical.range", "A valid bounded rectangular capture is required.")) : Return Nothing
        End If
        If CLng(input.RowCount) * input.ColumnCount > MaximumCells Then
            issues.Add(Problem("categorical.cell-budget", "The categorical capture exceeds 10000 cells.")) : Return Nothing
        End If
        Return New SpreadsheetRangeData With {.RowCount = input.RowCount, .ColumnCount = input.ColumnCount,
            .StartRow = input.StartRow, .StartColumn = input.StartColumn, .WorkbookId = input.WorkbookId,
            .WorkbookName = input.WorkbookName, .WorksheetId = input.WorksheetId, .WorksheetName = input.WorksheetName,
            .Address = input.Address, .SelectionId = input.SelectionId, .SelectionRevision = input.SelectionRevision,
            .DateSystem = input.DateSystem, .DateSerialOrigin = input.DateSerialOrigin,
            .Rows = input.Rows.Select(Function(r) r.Select(Function(c) If(c Is Nothing, Nothing, New SpreadsheetCellValue With {
                .Kind = c.Kind, .NumberValue = c.NumberValue, .TextValue = c.TextValue, .BooleanValue = c.BooleanValue,
                .NumberFormat = c.NumberFormat, .NativeErrorCode = c.NativeErrorCode})).ToList()).ToList()}
    End Function
    Private Shared Function RowsValid(map As CategoricalSourceMap, n As Integer, Optional input As SpreadsheetRangeData = Nothing) As Boolean
        If map Is Nothing Then Return True
        If map.SelectedRows IsNot Nothing AndAlso (map.SelectedRows.Count <> n OrElse map.SelectedRows.Any(Function(r) r < 1) OrElse map.SelectedRows.Distinct().Count() <> n) Then Return False
        If map.PhysicalRows IsNot Nothing AndAlso (map.PhysicalRows.Count <> n OrElse map.PhysicalRows.Any(Function(r) r < 0) OrElse
            map.PhysicalRows.Where(Function(r) r > 0).Distinct().Count() <> map.PhysicalRows.Where(Function(r) r > 0).Count()) Then Return False
        If input IsNot Nothing AndAlso input.StartRow > 0 AndAlso map.PhysicalRows IsNot Nothing AndAlso map.PhysicalRows(0) > 0 AndAlso map.PhysicalRows(0) <> input.StartRow Then Return False
        Return True
    End Function
    Private Shared Function ColumnsValid(map As CategoricalSourceMap, n As Integer, Optional input As SpreadsheetRangeData = Nothing) As Boolean
        If map Is Nothing OrElse map.Columns Is Nothing Then Return True
        Dim valid = map.Columns.Count = n AndAlso map.Columns.All(Function(c) c IsNot Nothing) AndAlso
            map.Columns.Select(Function(c) c.SelectedColumn).Distinct().Count() = n AndAlso
            map.Columns.Where(Function(c) c.WorksheetColumn > 0).Select(Function(c) c.WorksheetColumn).Distinct().Count() = map.Columns.Where(Function(c) c.WorksheetColumn > 0).Count()
        If valid AndAlso input IsNot Nothing AndAlso input.StartColumn > 0 Then
            valid = map.Columns.Select(Function(c, i) c.WorksheetColumn = 0 OrElse c.WorksheetColumn = input.StartColumn + i).All(Function(matches) matches)
        End If
        Return valid
    End Function
    Private Shared Function Located(issue As SpreadsheetValidationIssue, input As SpreadsheetRangeData, map As CategoricalSourceMap) As SpreadsheetValidationIssue
        If map Is Nothing Then Return issue
        Dim sr = issue.SelectedRow, sc = issue.SelectedColumn, wr = issue.WorksheetRow, wc = issue.WorksheetColumn
        If sr > 0 Then
            If Not RowsValid(map, input.RowCount, input) OrElse sr > input.RowCount Then
                sr = 0 : wr = 0
            Else
                If map.PhysicalRows IsNot Nothing Then wr = map.PhysicalRows(sr - 1)
                If map.SelectedRows IsNot Nothing Then sr = map.SelectedRows(sr - 1)
            End If
        End If
        If sc > 0 AndAlso map.Columns IsNot Nothing Then
            If Not ColumnsValid(map, input.ColumnCount, input) OrElse sc > input.ColumnCount Then
                sc = 0 : wc = 0
            Else
                wc = map.Columns(sc - 1).WorksheetColumn : sc = map.Columns(sc - 1).SelectedColumn
            End If
        End If
        Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message, issue.FieldPath, sr, sc, wr, wc)
    End Function
    Private Shared Function Cell(input As SpreadsheetRangeData, r As Integer, c As Integer, map As CategoricalSourceMap) As SpreadsheetFrameCell
        Dim issue As New SpreadsheetValidationIssue("categorical.origin", SpreadsheetValidationSeverity.Warning, "", "", r + 1, c + 1,
            If(input.StartRow > 0, input.StartRow + r, 0), If(input.StartColumn > 0, input.StartColumn + c, 0))
        Dim origin = Located(issue, input, map)
        Return New SpreadsheetFrameCell(input.Rows(r)(c), origin.SelectedRow, origin.SelectedColumn, origin.WorksheetRow, origin.WorksheetColumn)
    End Function
    Private Shared Sub MapChecks(input As SpreadsheetRangeData, map As CategoricalSourceMap, issues As List(Of SpreadsheetValidationIssue))
        If Not RowsValid(map, input.RowCount, input) Then issues.Add(Problem("categorical.row-map", "Selected rows must be positive and unique; known physical rows must be unique; maps must cover the capture and agree with its known first row."))
        If Not ColumnsValid(map, input.ColumnCount, input) Then issues.Add(Problem("categorical.column-map", "The column map must cover distinct selected and known physical columns and agree with any known contiguous source columns."))
    End Sub
    Private Shared Function ValidPolicy(policy As SpreadsheetCellPolicyOptions, issues As List(Of SpreadsheetValidationIssue)) As Boolean
        Try
            If policy Is Nothing OrElse Not [Enum].IsDefined(GetType(SpreadsheetMissingTextPolicy), policy.MissingText) OrElse
                Not [Enum].IsDefined(GetType(SpreadsheetErrorPolicy), policy.Errors) OrElse Not [Enum].IsDefined(GetType(SpreadsheetNumericTextPolicy), policy.NumericText) Then
                Throw New ArgumentException("An explicit valid typed-cell policy is required.")
            End If
            policy.GetNumericCulture()
            Return True
        Catch ex As ArgumentException
            issues.Add(New SpreadsheetValidationIssue("categorical.cell-policy", SpreadsheetValidationSeverity.Error, ex.Message, "options.cellPolicy"))
            Return False
        End Try
    End Function

    Public Shared Function PrepareCounts(input As SpreadsheetRangeData, options As SpreadsheetContingencyCountParseOptions,
                                         Optional map As CategoricalSourceMap = Nothing, Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedContingencyInput)
        cancellation.ThrowIfCancellationRequested()
        Dim issues As New List(Of SpreadsheetValidationIssue), capture = Snapshot(input, issues)
        If capture Is Nothing Then Return Finish(Nothing, issues)
        MapChecks(capture, map, issues)
        Dim parsing As New CategoricalParsingSnapshot(If(options, New SpreadsheetContingencyCountParseOptions()), Nothing)
        Dim config = parsing.CountOptions()
        If Not ValidPolicy(config.CellPolicy, issues) Then Return Finish(Nothing, issues)
        Dim parsed = ContingencyInputPolicy.Parse(capture, config)
        issues.AddRange(parsed.Validation.Issues.Select(Function(i) Located(i, capture, map)))
        If Not parsed.Success OrElse New SpreadsheetValidationReport(issues).HasErrors Then Return Finish(Nothing, issues)
        Dim fr = If(config.HasColumnHeaders, 1, 0), fc = If(config.HasRowLabels, 1, 0)
        Dim table = parsed.Data.Table, cells As New List(Of CategoricalCountCell), sources As New List(Of SpreadsheetFrameCell)
        For r = 0 To table.RowCount - 1
            For c = 0 To table.ColumnCount - 1
                Dim origin = Cell(capture, r + fr, c + fc, map)
                sources.Add(origin) : cells.Add(New CategoricalCountCell(r, c, table.Count(r, c), origin, Array.Empty(Of CategoricalPairRecord)()))
            Next
        Next
        Dim headers As New List(Of SpreadsheetFrameCell)
        If config.HasColumnHeaders Then
            For c = 0 To capture.ColumnCount - 1 : headers.Add(Cell(capture, 0, c, map)) : Next
        End If
        If config.HasRowLabels Then
            For r = fr To capture.RowCount - 1 : headers.Add(Cell(capture, r, 0, map)) : Next
        End If
        Dim selection As New ContingencyCountSelection(table, parsed.Data.CoreCounts, sources, capture)
        Dim prepared As New PreparedContingencyInput(selection, CategoricalOriginKind.CountCells,
            table.RowLevels.Select(Function(v, r) New CategoricalAxisLevel(v, Not config.HasRowLabels, If(config.HasRowLabels, Cell(capture, r + fr, 0, map), Nothing))),
            table.ColumnLevels.Select(Function(v, c) New CategoricalAxisLevel(v, Not config.HasColumnHeaders, If(config.HasColumnHeaders, Cell(capture, 0, c + fc, map), Nothing))),
            cells, Array.Empty(Of CategoricalPairRecord)(), Array.Empty(Of CategoricalExcludedPair)(), headers, New SpreadsheetValidationReport(issues), capture.SelectionId, capture.SelectionRevision, parsing)
        cancellation.ThrowIfCancellationRequested() : Return Finish(prepared, issues)
    End Function

    ''' <summary>Native already-validated no-header count selection. This cannot recover headers/importer-discarded identity.</summary>
    Public Shared Function FromCountSelection(selection As ContingencyCountSelection, Optional validation As SpreadsheetValidationReport = Nothing, Optional options As SpreadsheetContingencyCountParseOptions = Nothing) As PreparedContingencyInput
        If selection Is Nothing Then Throw New ArgumentNullException(NameOf(selection))
        If validation IsNot Nothing AndAlso validation.HasErrors Then Throw New ArgumentException("An error-bearing selection cannot be published as prepared input.", NameOf(validation))
        Dim t = selection.Table, sources = selection.Sources, cells As New List(Of CategoricalCountCell)
        Dim parsing = If(options Is Nothing, Nothing, New CategoricalParsingSnapshot(options, Nothing))
        If sources.Count <> t.RowCount * t.ColumnCount Then Throw New ArgumentException("A count-cell selection is required; individual pair origins cannot be reinterpreted as count cells.", NameOf(selection))
        For r = 0 To t.RowCount - 1
            For c = 0 To t.ColumnCount - 1
                cells.Add(New CategoricalCountCell(r, c, t.Count(r, c), sources(r * t.ColumnCount + c), Array.Empty(Of CategoricalPairRecord)()))
            Next
        Next
        Return New PreparedContingencyInput(selection, CategoricalOriginKind.CountCells,
            t.RowLevels.Select(Function(v) New CategoricalAxisLevel(v, If(parsing Is Nothing, Nothing, CType(Not parsing.HasRowLabels, Boolean?)), Nothing)), t.ColumnLevels.Select(Function(v) New CategoricalAxisLevel(v, If(parsing Is Nothing, Nothing, CType(Not parsing.HasColumnHeaders, Boolean?)), Nothing)),
            cells, Array.Empty(Of CategoricalPairRecord)(), Array.Empty(Of CategoricalExcludedPair)(), Array.Empty(Of SpreadsheetFrameCell)(), If(validation, New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())), parsing:=parsing)
    End Function

    Public Shared Function PreparePairs(input As SpreadsheetRangeData, options As SpreadsheetContingencyPairsParseOptions,
                                        Optional map As CategoricalSourceMap = Nothing, Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedContingencyInput)
        cancellation.ThrowIfCancellationRequested()
        Dim issues As New List(Of SpreadsheetValidationIssue), capture = Snapshot(input, issues)
        If capture Is Nothing Then Return Finish(Nothing, issues)
        MapChecks(capture, map, issues)
        Dim admitted As New List(Of Tuple(Of Integer, Integer, Integer))
        Dim parsing As New CategoricalParsingSnapshot(Nothing, If(options, New SpreadsheetContingencyPairsParseOptions()))
        Dim config = parsing.PairOptions()
        If Not ValidPolicy(config.CellPolicy, issues) Then Return Finish(Nothing, issues)
        Dim parsed = RectangularCategoricalParsers.CaptureContingencyPairs(capture, config, MaximumCells, admitted)
        issues.AddRange(parsed.Validation.Issues.Select(Function(i) Located(i, capture, map)))
        If Not parsed.Success OrElse New SpreadsheetValidationReport(issues).HasErrors Then Return Finish(Nothing, issues)
        Dim table = parsed.Data
        Dim pairs = admitted.Select(Function(p) New CategoricalPairRecord(Cell(capture, p.Item1, config.FirstColumnIndex, map), Cell(capture, p.Item1, config.SecondColumnIndex, map), p.Item2, p.Item3)).ToArray()
        Dim excluded = parsed.Validation.Issues.Where(Function(i) i.Code = "contingency.incomplete-skipped").Select(Function(i) New CategoricalExcludedPair(
            Cell(capture, i.SelectedRow - 1, config.FirstColumnIndex, map), Cell(capture, i.SelectedRow - 1, config.SecondColumnIndex, map), i.Code)).ToArray()
        Dim cells As New List(Of CategoricalCountCell), core(table.RowCount - 1, table.ColumnCount - 1) As Integer
        Dim groups = pairs.GroupBy(Function(p) Tuple.Create(p.RowIndex, p.ColumnIndex)).ToDictionary(Function(g) g.Key, Function(g) g.ToArray())
        For r = 0 To table.RowCount - 1
            For c = 0 To table.ColumnCount - 1
                core(r, c) = CInt(table.Count(r, c))
                Dim contributors As CategoricalPairRecord() = Nothing
                If Not groups.TryGetValue(Tuple.Create(r, c), contributors) Then contributors = Array.Empty(Of CategoricalPairRecord)()
                cells.Add(New CategoricalCountCell(r, c, table.Count(r, c), Nothing, contributors))
            Next
        Next
        ' A pair-derived aggregate has no count-cell origins. Its actual original pair cells are retained separately.
        Dim selection As New ContingencyCountSelection(table, core, Array.Empty(Of SpreadsheetFrameCell)(), capture)
        Dim headers As New List(Of SpreadsheetFrameCell)
        If config.Header = SpreadsheetHeaderMode.Required Then
            headers.Add(Cell(capture, 0, config.FirstColumnIndex, map)) : headers.Add(Cell(capture, 0, config.SecondColumnIndex, map))
        End If
        Dim prepared As New PreparedContingencyInput(selection, CategoricalOriginKind.IndividualPairs,
            table.RowLevels.Select(Function(v, r) New CategoricalAxisLevel(v, False, pairs.First(Function(p) p.RowIndex = r).First)),
            table.ColumnLevels.Select(Function(v, c) New CategoricalAxisLevel(v, False, pairs.First(Function(p) p.ColumnIndex = c).Second)),
            cells, pairs, excluded, headers, New SpreadsheetValidationReport(issues), capture.SelectionId, capture.SelectionRevision, parsing)
        cancellation.ThrowIfCancellationRequested() : Return Finish(prepared, issues)
    End Function

    Private Shared Function TransportDiagnostic(issue As SpreadsheetValidationIssue, raw As SpreadsheetRangeData, frame As SpreadsheetTransportFrame) As SpreadsheetValidationIssue
        Dim r = issue.SelectedRow, c = issue.SelectedColumn
        If r > 0 AndAlso r <= raw.RowCount AndAlso c > 0 AndAlso c <= raw.ColumnCount Then
            Dim origin = frame.SourceAt(r - 1, c - 1)
            Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message, issue.FieldPath,
                origin.SelectedRow, origin.SelectedColumn, origin.WorksheetRow, origin.WorksheetColumn)
        End If
        If r > 0 AndAlso r <= raw.RowCount AndAlso c = 0 Then
            Dim selected = Enumerable.Range(0, raw.ColumnCount).Select(Function(i) frame.SourceAt(r - 1, i).SelectedRow).Distinct().ToArray()
            Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message, issue.FieldPath,
                If(selected.Length = 1, selected(0), 0), 0, frame.RowIds(r - 1), 0)
        End If
        If r = 0 AndAlso c > 0 AndAlso c <= raw.ColumnCount Then
            Dim origin = frame.SourceAt(0, c - 1)
            Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message, issue.FieldPath, 0, origin.SelectedColumn, 0, origin.WorksheetColumn)
        End If
        Return issue
    End Function
    Private Shared Function TransportCell(raw As SpreadsheetRangeData, frame As SpreadsheetTransportFrame, r As Integer, c As Integer) As SpreadsheetFrameCell
        Dim origin = frame.SourceAt(r, c)
        Return New SpreadsheetFrameCell(raw.Rows(r)(c), origin.SelectedRow, origin.SelectedColumn, origin.WorksheetRow, origin.WorksheetColumn)
    End Function
    ''' <summary>One count admission over an existing bounded immutable transport; original area/selected/physical identity is retained.</summary>
    Public Shared Function PrepareTransportCounts(frame As SpreadsheetTransportFrame, options As SpreadsheetContingencyCountParseOptions,
                                                  Optional sourceAddress As String = Nothing,
                                                  Optional acquisitionIssues As IEnumerable(Of SpreadsheetValidationIssue) = Nothing,
                                                  Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedContingencyInput)
        cancellation.ThrowIfCancellationRequested()
        Dim issues As New List(Of SpreadsheetValidationIssue)(If(acquisitionIssues, Array.Empty(Of SpreadsheetValidationIssue)()))
        If frame Is Nothing Then
            issues.Add(Problem("categorical.transport", "An immutable captured transport is required.")) : Return Finish(Nothing, issues)
        End If
        Dim raw = frame.Data
        If sourceAddress IsNot Nothing Then raw.Address = sourceAddress
        Dim parsed = PrepareCounts(raw, options, New CategoricalSourceMap(Nothing, frame.RowIds, Nothing), cancellation)
        issues.AddRange(parsed.Validation.Issues.Select(Function(i) TransportDiagnostic(i, raw, frame)))
        If Not parsed.Success OrElse New SpreadsheetValidationReport(issues).HasErrors Then Return Finish(Nothing, issues)
        Dim input = parsed.Data, config = input.Parsing.CountOptions(), table = input.Table
        Dim fr = If(config.HasColumnHeaders, 1, 0), fc = If(config.HasRowLabels, 1, 0)
        Dim cells As New List(Of CategoricalCountCell), sources As New List(Of SpreadsheetFrameCell), headers As New List(Of SpreadsheetFrameCell)
        For r = 0 To table.RowCount - 1
            For c = 0 To table.ColumnCount - 1
                Dim source = TransportCell(raw, frame, r + fr, c + fc)
                sources.Add(source) : cells.Add(New CategoricalCountCell(r, c, table.Count(r, c), source, Array.Empty(Of CategoricalPairRecord)()))
            Next
        Next
        If config.HasColumnHeaders Then
            For c = 0 To raw.ColumnCount - 1 : headers.Add(TransportCell(raw, frame, 0, c)) : Next
        End If
        If config.HasRowLabels Then
            For r = fr To raw.RowCount - 1 : headers.Add(TransportCell(raw, frame, r, 0)) : Next
        End If
        Dim selection As New ContingencyCountSelection(table, input.Selection.CoreCounts, sources, raw)
        Dim prepared As New PreparedContingencyInput(selection, CategoricalOriginKind.CountCells,
            table.RowLevels.Select(Function(v, r) New CategoricalAxisLevel(v, Not config.HasRowLabels, If(config.HasRowLabels, TransportCell(raw, frame, r + fr, 0), Nothing))),
            table.ColumnLevels.Select(Function(v, c) New CategoricalAxisLevel(v, Not config.HasColumnHeaders, If(config.HasColumnHeaders, TransportCell(raw, frame, 0, c + fc), Nothing))),
            cells, Array.Empty(Of CategoricalPairRecord)(), Array.Empty(Of CategoricalExcludedPair)(), headers, New SpreadsheetValidationReport(issues), raw.SelectionId, raw.SelectionRevision, input.Parsing, frame)
        cancellation.ThrowIfCancellationRequested() : Return Finish(prepared, issues)
    End Function

End Class
