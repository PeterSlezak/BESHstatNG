Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Collections.ObjectModel
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.survival

Public Enum FineGrayExtension
    None
    TimeDependentCovariates
    CaseWeights
    ClusteredSubjects
    StratifiedBaseline
    AutomaticModelSelection
End Enum

''' <summary>Zero-based source roles. The first-event group role denotes a censoring group.</summary>
Public NotInheritable Class FineGrayInputOptions
    Public Sub New(firstEvent As CompetingRiskAnalysisOptions, target As SpreadsheetCellValue,
                   predictors As IEnumerable(Of Integer), Optional factors As IEnumerable(Of Integer) = Nothing,
                   Optional references As IReadOnlyDictionary(Of Integer, SpreadsheetCellValue) = Nothing,
                   Optional extension As FineGrayExtension = FineGrayExtension.None)
        Me.FirstEvent = firstEvent
        _target = SpreadsheetSelectionTransport.CloneCell(target)
        Me.Predictors = Array.AsReadOnly(If(predictors, Array.Empty(Of Integer)()).Take(FineGrayModel.MaximumColumns + 1).ToArray())
        Me.Factors = Array.AsReadOnly(If(factors, Array.Empty(Of Integer)()).Take(FineGrayModel.MaximumColumns + 1).ToArray())
        _references = New ReadOnlyDictionary(Of Integer, SpreadsheetCellValue)(If(references Is Nothing,
            New Dictionary(Of Integer, SpreadsheetCellValue), references.Take(FineGrayModel.MaximumColumns + 1).ToDictionary(Function(p) p.Key, Function(p) SpreadsheetSelectionTransport.CloneCell(p.Value))))
        Me.Extension = extension
    End Sub

    Public ReadOnly Property FirstEvent As CompetingRiskAnalysisOptions
    Private ReadOnly _target As SpreadsheetCellValue
    Public ReadOnly Property Target As SpreadsheetCellValue
        Get
            Return SpreadsheetSelectionTransport.CloneCell(_target)
        End Get
    End Property
    Public ReadOnly Property Predictors As IReadOnlyList(Of Integer)
    Public ReadOnly Property Factors As IReadOnlyList(Of Integer)
    Private ReadOnly _references As IReadOnlyDictionary(Of Integer, SpreadsheetCellValue)
    Public ReadOnly Property References As IReadOnlyDictionary(Of Integer, SpreadsheetCellValue)
        Get
            Return New ReadOnlyDictionary(Of Integer, SpreadsheetCellValue)(_references.ToDictionary(Function(pair) pair.Key,
                Function(pair) SpreadsheetSelectionTransport.CloneCell(pair.Value)))
        End Get
    End Property
    Public ReadOnly Property Extension As FineGrayExtension
End Class

Public NotInheritable Class FineGrayInputExclusion
    Friend Sub New(source As SpreadsheetTransportCoordinate, eventReasons As IEnumerable(Of SpreadsheetValidationIssue), designReason As String)
        Me.Source = source
        Me.EventReasons = Array.AsReadOnly(eventReasons.ToArray())
        Me.DesignReason = designReason
    End Sub

    Public ReadOnly Property Source As SpreadsheetTransportCoordinate
    Public ReadOnly Property EventReasons As IReadOnlyList(Of SpreadsheetValidationIssue)
    Public ReadOnly Property DesignReason As String
End Class

Public NotInheritable Class PreparedFineGrayInput
    Inherits SpreadsheetAnalysisInput
    Friend Sub New(options As FineGrayInputOptions, targetIndex As Integer, design As SpreadsheetModelInput,
                   rows As CompetingRiskSourceRow(), exclusions As FineGrayInputExclusion(), frame As SpreadsheetTransportFrame,
                   validation As SpreadsheetValidationReport)
        Me.Options = options
        Me.TargetIndex = targetIndex
        Me.Design = design
        Me.Rows = Array.AsReadOnly(rows)
        Me.Exclusions = Array.AsReadOnly(exclusions)
        Me.Validation = validation
        _frame = frame
        _rowOffsets = frame.RowIds.Select(Function(row, index) New With {.Row = row, .Index = index}).ToDictionary(Function(r) r.Row, Function(r) r.Index)
    End Sub

    Private ReadOnly _frame As SpreadsheetTransportFrame
    Private ReadOnly _rowOffsets As Dictionary(Of Integer, Integer)
    Public ReadOnly Property Options As FineGrayInputOptions
    Public ReadOnly Property TargetIndex As Integer
    Public ReadOnly Property Design As SpreadsheetModelInput
    Public ReadOnly Property Rows As IReadOnlyList(Of CompetingRiskSourceRow)
    Public ReadOnly Property Exclusions As IReadOnlyList(Of FineGrayInputExclusion)
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property References As IReadOnlyDictionary(Of String, SpreadsheetModelCategoryLevel)
        Get
            Return Design.FineGrayReferenceLevels
        End Get
    End Property

    Friend Function RetainedPredictorCell(retainedIndex As Integer, predictorIndex As Integer) As SpreadsheetCellValue
        Return _frame.DetachedCellAt(_rowOffsets(Rows(retainedIndex).TimeSource.WorksheetRow), Options.Predictors(predictorIndex))
    End Function

    Public Function PredictorSource(retainedIndex As Integer, predictorIndex As Integer) As SpreadsheetTransportCoordinate
        Return _frame.SourceAt(_rowOffsets(Rows(retainedIndex).TimeSource.WorksheetRow), Options.Predictors(predictorIndex))
    End Function
End Class

Public NotInheritable Class FineGrayPreparation
    Private Shared Function MaximumInputCells(limits As InputSizeLimits) As Long
        Return If(limits Is InputSizeLimits.NativeWorksheet, Long.MaxValue, 100000L)
    End Function

    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, options As FineGrayInputOptions,
                                   Optional cancellation As CancellationToken = Nothing, Optional limits As InputSizeLimits = Nothing,
                                   Optional progress As IProgressReporter = Nothing) As SpreadsheetTypedParseResult(Of PreparedFineGrayInput)
        cancellation.ThrowIfCancellationRequested()
        Dim policy = If(limits, New InputSizeLimits())
        If input IsNot Nothing AndAlso input.RowCount > 0 AndAlso input.ColumnCount > 0 Then
            Dim cells = CLng(input.RowCount) * input.ColumnCount
            If cells > Math.Min(MaximumInputCells(limits), Math.Min(policy.MaxTotalCells, policy.MaxRangeCells)) OrElse
               cells * policy.EstimatedBytesPerCell > policy.MaxEstimatedBytes Then Return Invalid("input-budget", "The captured range is too large.")
        End If
        Return Prepare(SpreadsheetSelectionTransport.Capture(input), options, cancellation, limits, progress)
    End Function

    Public Shared Function Prepare(input As SpreadsheetRangeSetData, options As FineGrayInputOptions,
                                   Optional cancellation As CancellationToken = Nothing, Optional limits As InputSizeLimits = Nothing,
                                   Optional progress As IProgressReporter = Nothing) As SpreadsheetTypedParseResult(Of PreparedFineGrayInput)
        cancellation.ThrowIfCancellationRequested()
        If input?.Ranges IsNot Nothing Then
            Dim cells As Long = 0
            For Each area In input.Ranges
                If area Is Nothing OrElse area.RowCount <= 0 OrElse area.ColumnCount <= 0 Then Continue For
                Dim areaCells = CLng(area.RowCount) * area.ColumnCount
                If areaCells > MaximumInputCells(limits) - cells Then Return Invalid("input-budget", "The selected areas are too large.")
                cells += areaCells
            Next
        End If
        Dim captured = SpreadsheetSelectionTransport.JoinColumns(input, SpreadsheetAreaAlignment.RequireIdenticalRows, limits)
        Return Prepare(captured, options, cancellation, limits, progress)
    End Function

    Private Shared Function Prepare(captured As SpreadsheetTypedParseResult(Of SpreadsheetTransportFrame), options As FineGrayInputOptions,
                                    cancellation As CancellationToken, limits As InputSizeLimits,
                                    progress As IProgressReporter) As SpreadsheetTypedParseResult(Of PreparedFineGrayInput)
        progress?.Report(0, "Validating first-event rows and fixed covariates")
        cancellation.ThrowIfCancellationRequested()
        If Not captured.Success Then Return New SpreadsheetTypedParseResult(Of PreparedFineGrayInput)(Nothing, captured.Validation)
        Dim spec = options?.FirstEvent
        If spec Is Nothing OrElse spec.StatusMap Is Nothing OrElse options.Extension <> FineGrayExtension.None Then
            Return Invalid("options", "Supply first-event roles and use fixed covariates, independent subjects and one common baseline.")
        End If
        Dim target As Integer
        Try
            target = spec.StatusMap.IndexOf(options.Target)
            If target < 0 Then Return Invalid("target", "The target must be a declared noncensor code.")
        Catch ex As ArgumentException
            Return Invalid("target", ex.Message)
        End Try
        Dim frame = captured.Data, data = frame.Data
        Dim eventColumns = {spec.TimeColumn, spec.StatusColumn, spec.IdColumn, spec.GroupColumn}
        If eventColumns.Any(Function(c) c < -1 OrElse c >= data.ColumnCount) OrElse spec.TimeColumn < 0 OrElse spec.StatusColumn < 0 OrElse
           options.Predictors.Count = 0 OrElse options.Predictors.Count > FineGrayModel.MaximumColumns OrElse
           options.Predictors.Distinct().Count() <> options.Predictors.Count OrElse
           options.Predictors.Any(Function(c) c < 0 OrElse c >= data.ColumnCount OrElse eventColumns.Contains(c)) OrElse
           options.Factors.Distinct().Count() <> options.Factors.Count OrElse options.Factors.Any(Function(c) Not options.Predictors.Contains(c)) OrElse
           options.References.Keys.Any(Function(c) Not options.Factors.Contains(c)) Then
            Return Invalid("roles", "Select distinct event roles and one to 32 fixed predictor columns. References apply only to selected factors.")
        End If
        Dim references As New Dictionary(Of Integer, String)
        Try
            For Each pair In options.References
                references.Add(pair.Key, New SpreadsheetCategoryValue(pair.Value).Key)
            Next
        Catch ex As ArgumentException
            Return Invalid("reference", ex.Message)
        End Try
        Dim firstRow = If(spec.Header = SpreadsheetHeaderMode.Required, 1, 0)
        For Each c In options.Predictors
            Dim origin = frame.SourceAt(0, c)
            If origin Is Nothing OrElse Not frame.AreaSourceRows(origin.AreaIndex).SequenceEqual(frame.RowIds) Then
                Return Invalid("alignment", "All predictor and event roles must cover the same original physical rows.")
            End If
            If firstRow = 1 Then
                Dim cell = data.Rows(0)(c)
                If cell Is Nothing OrElse cell.Kind <> SpreadsheetCellKind.Text OrElse String.IsNullOrWhiteSpace(cell.TextValue) OrElse cell.TextValue.Length > 128 Then
                    Return Invalid("header", "Use nonblank text predictor headings of at most 128 characters.")
                End If
            End If
        Next
        Dim eventPreparation = CompetingRiskPreparation.Prepare(frame, spec, cancellation, limits)
        data.StartRow = frame.RowIds(0)
        data.SelectionRevision = frame.SourceAt(0, spec.TimeColumn)?.SelectionRevision
        Dim terms = options.Predictors.Select(Function(c, i) If(options.Factors.Contains(c),
            "factor(" & RegressionVariableCatalog.NumberToLetters(i + 1) & ")", RegressionVariableCatalog.NumberToLetters(i + 1)))
        Dim modelOptions As New SpreadsheetModelParseOptions With {.ResponseColumnIndex = spec.TimeColumn,
            .PredictorColumnIndices = options.Predictors.ToArray(), .CategoricalColumnIndices = options.Factors.ToArray(),
            .FormulaText = String.Join("+", terms), .Header = spec.Header, .IncludeIntercept = False, .Missing = spec.Missing,
            .MinimumCompleteRows = 1, .MaximumExpandedColumns = FineGrayModel.MaximumColumns, .FineGrayReferences = references,
            .Cancellation = cancellation, .CellPolicy = New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText}}
        Dim modelOmissions As New List(Of LinearModelOmission)
        Dim modelReport = SpreadsheetModelInputCompiler.DiscoverFineGrayOmissions(data, modelOptions, modelOmissions)
        Dim issues = eventPreparation.Validation.Issues.Concat(Remap(modelReport.Issues, frame)).ToList()
        If Not eventPreparation.Success OrElse Not modelReport.IsValid Then
            Return New SpreadsheetTypedParseResult(Of PreparedFineGrayInput)(Nothing, New SpreadsheetValidationReport(issues))
        End If
        Dim eventExcluded = eventPreparation.Data.ExcludedRows.ToDictionary(Function(row) row.Source.WorksheetRow)
        Dim designExcluded = modelOmissions.ToDictionary(Function(row) row.Row.WorksheetRow)
        Dim excluded As New HashSet(Of Integer)(eventExcluded.Keys.Union(designExcluded.Keys))
        Dim selectedExcluded As New HashSet(Of Integer)
        Dim exclusions As New List(Of FineGrayInputExclusion)
        For i = firstRow To frame.RowIds.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim physical = frame.RowIds(i)
            If Not excluded.Contains(physical) Then Continue For
            selectedExcluded.Add(i + 1)
            Dim eventExclusion As CompetingRiskExcludedRow = Nothing, modelExclusion As LinearModelOmission = Nothing
            eventExcluded.TryGetValue(physical, eventExclusion)
            designExcluded.TryGetValue(physical, modelExclusion)
            exclusions.Add(New FineGrayInputExclusion(frame.SourceAt(i, spec.TimeColumn),
                If(eventExclusion?.MissingFields, Array.Empty(Of SpreadsheetValidationIssue)()), modelExclusion?.Reason))
        Next
        progress?.Report(8, "Compiling the jointly admitted covariate design")
        cancellation.ThrowIfCancellationRequested()
        Dim compiled = SpreadsheetModelInputCompiler.CompileFineGrayDesign(data, modelOptions, selectedExcluded)
        issues.AddRange(Remap(compiled.Validation.Issues, frame))
        If Not compiled.Success Then Return New SpreadsheetTypedParseResult(Of PreparedFineGrayInput)(Nothing, New SpreadsheetValidationReport(issues))
        Dim rows = eventPreparation.Data.Rows.Where(Function(row) Not excluded.Contains(row.TimeSource.WorksheetRow)).ToArray()
        If Not rows.Select(Function(row) row.TimeSource.WorksheetRow).SequenceEqual(compiled.Data.SourceRows.Select(Function(row) row.WorksheetRow)) Then
            Return Invalid("alignment", "The event process and fitted design contain different physical rows.")
        End If
        For Each factor In compiled.Data.CategoricalColumns
            If factor.Levels.Any(Function(level) If(level.Value.TextValue?.Length, 0) > 128) Then
                Return Invalid("factor-level", "Text factor levels may contain at most 128 characters.")
            End If
        Next
        If compiled.Data.PredictorNames.Any(Function(name) name.Length > 256) OrElse
           compiled.Data.PredictorNames.Distinct(StringComparer.Ordinal).Count() <> compiled.Data.DesignColumnCount OrElse
           compiled.Data.RequiredPredictorNames.Distinct(StringComparer.Ordinal).Count() <> options.Predictors.Count Then
            Return Invalid("predictor-name", "Predictor names must be distinct and fit the output text budget.")
        End If
        cancellation.ThrowIfCancellationRequested()
        Dim report As New SpreadsheetValidationReport(issues.Distinct())
        Return New SpreadsheetTypedParseResult(Of PreparedFineGrayInput)(
            New PreparedFineGrayInput(options, target, compiled.Data, rows, exclusions.ToArray(), frame, report), report)
    End Function

    Private Shared Iterator Function Remap(issues As IEnumerable(Of SpreadsheetValidationIssue),
                                           frame As SpreadsheetTransportFrame) As IEnumerable(Of SpreadsheetValidationIssue)
        For Each issue In issues
            If issue.SelectedRow <= 0 OrElse issue.SelectedColumn <= 0 Then
                Yield issue
                Continue For
            End If
            Dim source = frame.SourceAt(issue.SelectedRow - 1, issue.SelectedColumn - 1)
            Yield New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message, issue.FieldPath,
                source.SelectedRow, source.SelectedColumn, source.WorksheetRow, source.WorksheetColumn)
        Next
    End Function

    Private Shared Function Invalid(code As String, message As String) As SpreadsheetTypedParseResult(Of PreparedFineGrayInput)
        Return New SpreadsheetTypedParseResult(Of PreparedFineGrayInput)(Nothing, New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue("fine-gray." & code, SpreadsheetValidationSeverity.Error, message, "input")}))
    End Function
End Class
