Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

''' <summary>A worksheet extract derived from a complete, validated report and its normal layout.</summary>
Public NotInheritable Class WorksheetOutputPrefix
    Public Const MinimumExcelProbability As Double = 2.2250738585072014E-308
    Public Const UnrepresentableTailDiagnostic As String = "worksheet-probability-below-excel-range"

    Private Sub New(sourceDocument As OutputDocument, document As OutputDocument, layout As OutputLayoutPlan, requested As Long, retained As Long,
                    omittedTable As String, omittedRow As Integer, omittedColumn As Integer,
                    Optional startPosition As Long = 0, Optional stagingLimited As Boolean = False,
                    Optional correspondenceWindow As Boolean = False, Optional retainedChartBacking As Boolean = False)
        Me.SourceDocument = sourceDocument
        Me.Document = document
        Me.Layout = layout
        Me.Requested = requested
        Me.Retained = retained
        Me.FirstOmittedTable = omittedTable
        Me.FirstOmittedRow = omittedRow
        Me.FirstOmittedColumn = omittedColumn
        Me.StartPosition = startPosition
        Me.StagingLimited = stagingLimited
        Me.IsCorrespondenceWindow = correspondenceWindow
        Me.retainedChartBacking = retainedChartBacking
    End Sub

    Public ReadOnly Property Document As OutputDocument
    Public ReadOnly Property SourceDocument As OutputDocument
    Public ReadOnly Property Layout As OutputLayoutPlan
    Public ReadOnly Property Requested As Long
    Public ReadOnly Property Retained As Long
    Public ReadOnly Property FirstOmittedTable As String
    Public ReadOnly Property FirstOmittedRow As Integer
    Public ReadOnly Property FirstOmittedColumn As Integer
    Public ReadOnly Property StartPosition As Long
    Public ReadOnly Property StagingLimited As Boolean
    Public ReadOnly Property IsCorrespondenceWindow As Boolean
    Private ReadOnly retainedChartBacking As Boolean

    Public ReadOnly Property NextPosition As Long
        Get
            Return StartPosition + Retained
        End Get
    End Property

    Friend Function Covers(dependency As ChartTableDependency) As Boolean
        Dim staged = If(retainedChartBacking, SourceDocument, Document)
        Dim table = staged.Artifacts.OfType(Of OutputTableArtifact)().
            FirstOrDefault(Function(item) String.Equals(item.Id, dependency.TableId, StringComparison.Ordinal))
        Return table IsNot Nothing AndAlso dependency.LastRow <= table.RowCount AndAlso dependency.LastColumn <= table.ColumnCount
    End Function

    ''' <summary>Project only probabilities the worksheet can store. The portable
    ''' report retains the original positive binary64 tails and their roles.</summary>
    Public Shared Function ExcelProbabilities(document As OutputDocument) As OutputDocument
        Dim result As New List(Of OutputArtifact)
        Dim changed As Boolean = False
        For Each artifact In document.Artifacts
            Dim table = TryCast(artifact, OutputTableArtifact)
            Dim availabilityColumn As Integer
            If artifact.Id = "fine-gray-coefficients" AndAlso table IsNot Nothing AndAlso table.ColumnCount = 11 Then
                availabilityColumn = 10
            ElseIf artifact.Id = "competing-risk-gray-tests" AndAlso table IsNot Nothing AndAlso table.ColumnCount = 6 Then
                availabilityColumn = 5
            Else
                result.Add(artifact)
                Continue For
            End If
            Dim model = table.Model
            Dim removed = model.PvalueCells.RemoveAll(
                Function(address)
                    Dim row = model.TitleRows + model.HeaderTopRows + address.BodyRow - 1
                    Dim column = model.HeaderLeftColumns + address.BodyColumn - 1
                    If row < 0 OrElse row >= model.RowCount OrElse column <> If(availabilityColumn = 10, 5, 4) Then Return False
                    If Not TypeOf model.Values(row, column) Is Double Then Return False
                    Dim p = DirectCast(model.Values(row, column), Double)
                    If p <= 0 OrElse p >= MinimumExcelProbability Then Return False
                    model.Values(row, column) = Nothing
                    model.Values(row, availabilityColumn) = "Probability is below the Excel numeric range."
                    Return True
                End Function)
            changed = changed OrElse removed > 0
            result.Add(If(removed = 0, table, New OutputTableArtifact(table.Id, model, table.Caption)))
        Next
        If Not changed Then Return document
        result.Add(New OutputDiagnosticArtifact(UnrepresentableTailDiagnostic, OutputDiagnosticSeverity.Warning,
            UnrepresentableTailDiagnostic, "One or more positive p-values were omitted from the worksheet because they are below the Excel numeric range.", "output"))
        Return New OutputDocument(result)
    End Function

    Public Shared Function Create(document As OutputDocument, target As SpreadsheetOutputTarget,
                                  maximum As Long?, Optional options As OutputLayoutOptions = Nothing) As WorksheetOutputPrefix
        If document Is Nothing Then Throw New ArgumentNullException(NameOf(document))
        If maximum.HasValue AndAlso maximum.Value < 0 Then Throw New ArgumentOutOfRangeException(NameOf(maximum))
        Dim requested = document.Artifacts.OfType(Of OutputTableArtifact)().
            Sum(Function(table) CLng(table.RowCount) * table.ColumnCount)
        If Not maximum.HasValue OrElse requested <= maximum.Value Then
            Return New WorksheetOutputPrefix(document, document, OutputLayoutPlanner.Create(document, target, options),
                                             requested, requested, Nothing, 0, 0)
        End If
        If document.Artifacts.Any(Function(artifact) artifact.Id = PcoaReport.SummaryId) Then
            Throw New ArgumentException("The selected worksheet allowance cannot hold the complete PCoA report and linked data. Increase the allowance or deselect optional outputs.")
        End If
        Dim throughSelectionDetails As Long = 0
        For Each table In document.Artifacts.OfType(Of OutputTableArtifact)()
            throughSelectionDetails += CLng(table.RowCount) * table.ColumnCount
            If table.Id <> RegressionSelectionReport.ContinuationId Then Continue For
            If maximum.Value < throughSelectionDetails Then Throw New RegressionSelectionOutputLimitException()
            Exit For
        Next
        If document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(item) item.Severity = OutputDiagnosticSeverity.Fault) Then
            Throw New ArgumentException("A report with a fault cannot be projected as a worksheet extract.")
        End If
        Dim left = maximum.Value
        Dim retained As New List(Of OutputArtifact)
        Dim lastRow As OutputTableArtifact = Nothing
        Dim omittedId As String = Nothing
        Dim omittedRow As Integer = 0, omittedColumn As Integer = 0
        For Each artifact In document.Artifacts
            Dim table = TryCast(artifact, OutputTableArtifact)
            If table Is Nothing OrElse table.RowCount = 0 OrElse table.ColumnCount = 0 Then
                If omittedId Is Nothing Then retained.Add(artifact)
                Continue For
            End If
            Dim cells = CLng(table.RowCount) * table.ColumnCount
            If cells <= left Then
                retained.Add(table)
                left -= cells
                Continue For
            End If
            Dim fullRows = CInt(left \ table.ColumnCount)
            Dim partialColumns = CInt(left Mod table.ColumnCount)
            omittedId = table.Id
            omittedRow = fullRows + 1
            omittedColumn = partialColumns + 1
            If fullRows > 0 Then retained.Add(Slice(table, table.Id, 0, fullRows, table.ColumnCount))
            If partialColumns > 0 Then
                Dim id = If(fullRows = 0, table.Id, table.Id & "-partial-row")
                If fullRows > 0 AndAlso document.Artifacts.Any(Function(item) item.Id = id) Then
                    Throw New ArgumentException("Output artifact ID conflicts with the continuation row.")
                End If
                lastRow = Slice(table, id, fullRows, 1, partialColumns)
                If fullRows = 0 Then
                    retained.Add(lastRow)
                    lastRow = Nothing
                End If
            End If
            Exit For
        Next
        Dim projection As New OutputDocument(retained)
        Dim layout = OutputLayoutPlanner.Create(projection, target, options)
        If lastRow IsNot Nothing Then
            Dim prior = layout.Placements.Last()
            If prior.Bounds.EndRow >= layout.Options.MaxRows Then Throw New ArgumentException("Output exceeds the worksheet row limit.")
            Dim row = prior.Bounds.EndRow + 1
            Dim bounds As New OutputRectangle(row, prior.Bounds.StartColumn, row, prior.Bounds.StartColumn + lastRow.ColumnCount - 1)
            Dim placement As New OutputBlockPlacement(lastRow, retained.Count, 1, lastRow.ColumnCount, bounds,
                                                     layout.StartRow, layout.StartColumn, 0)
            Dim used As New OutputRectangle(layout.UsedBounds.StartRow, layout.UsedBounds.StartColumn, row, layout.UsedBounds.EndColumn)
            Dim resolved As New SpreadsheetOutputTarget With {.Destination = layout.Destination, .WorksheetName = layout.WorksheetName,
                .StartRow = layout.StartRow, .StartColumn = layout.StartColumn}
            layout = New OutputLayoutPlan(resolved, layout.Options, layout.Placements.Concat({placement}), used, layout.Reservations)
            retained.Add(lastRow)
            projection = New OutputDocument(retained)
        End If
        Return New WorksheetOutputPrefix(document, projection, layout, requested, maximum.Value, omittedId, omittedRow, omittedColumn)
    End Function

    ' The explicit continuation stages only a bounded window. The full logical document stays
    ' in compact report storage and the ordinary staging and worksheet conformance checks still run.
    Private Const WindowStagingBytes As Long = 64L * 1024L * 1024L
    Private Const WindowTableLimit As Integer = 60

    Public Shared Function CreateCorrespondenceWindow(document As OutputDocument, target As SpreadsheetOutputTarget,
                                                       maximum As Long?, startPosition As Long,
                                                       Optional options As OutputLayoutOptions = Nothing,
                                                       Optional cancellation As CancellationToken = Nothing) As WorksheetOutputPrefix
        If document Is Nothing Then Throw New ArgumentNullException(NameOf(document))
        If maximum.HasValue AndAlso maximum.Value < 0L Then Throw New ArgumentOutOfRangeException(NameOf(maximum))
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        If tables.Length = 0 OrElse tables.Any(Function(table) Not table.IsCompact) OrElse
            document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(item) item.Severity = OutputDiagnosticSeverity.Fault) Then
            Throw New ArgumentException("Expected a complete retained correspondence report.", NameOf(document))
        End If
        Dim total = tables.Sum(Function(table) CLng(table.RowCount) * table.ColumnCount)
        If startPosition < 0L OrElse startPosition >= total Then Throw New ArgumentOutOfRangeException(NameOf(startPosition))

        Dim limits = If(options, New OutputLayoutOptions())
        Dim logical = OutputLayoutPlanner.Create(document, target,
            New OutputLayoutOptions(limits.BlankRowsBetweenTables, Integer.MaxValue, Integer.MaxValue))
        If logical.StartRow > limits.MaxRows OrElse logical.StartColumn > limits.MaxColumns Then
            Throw New ArgumentException("Correspondence output origin exceeds the worksheet grid.", NameOf(target))
        End If

        Dim retained As New List(Of OutputArtifact)
        Dim placements As New List(Of OutputBlockPlacement)
        Dim eligible = Math.Min(If(maximum, total), total - startPosition)
        Dim bytes = WindowStagingBytes
        Dim written As Long = 0L
        Dim sourceStart As Long = 0L
        Dim firstEndTable As String = Nothing
        Dim firstEndRow As Integer = 0, firstEndColumn As Integer = 0
        For Each placement In logical.Placements
            Dim table = TryCast(placement.Artifact, OutputTableArtifact)
            If table Is Nothing Then Continue For
            Dim sourceEnd = sourceStart + CLng(table.RowCount) * table.ColumnCount
            If startPosition >= sourceEnd Then
                sourceStart = sourceEnd
                Continue For
            End If
            Dim offset = CInt(Math.Max(0L, startPosition - sourceStart))
            Dim width = table.ColumnCount
            While sourceStart + offset < sourceEnd
                cancellation.ThrowIfCancellationRequested()
                Dim row = offset \ width, column = offset Mod width
                Dim allowed = CInt(Math.Min(eligible - written, sourceEnd - sourceStart - offset))
                If allowed <= 0 OrElse bytes <= 0 OrElse placements.Count >= WindowTableLimit Then
                    firstEndTable = table.Id
                    firstEndRow = row + 1
                    firstEndColumn = column + 1
                    Exit While
                End If
                Dim admitted = CountStagePositions(table, offset, allowed, bytes, cancellation)
                If admitted = 0 Then
                    bytes = 0
                    Continue While
                End If
                Dim selectedRows = If(column = 0, Math.Max(1, admitted \ width), 1)
                Dim selectedColumns = If(column = 0 AndAlso admitted >= width, width, Math.Min(admitted, width - column))
                Dim count = selectedRows * selectedColumns
                Dim startRow = placement.Bounds.StartRow + row
                Dim startColumn = placement.Bounds.StartColumn + column
                Dim endRow = startRow + selectedRows - 1
                Dim endColumn = startColumn + selectedColumns - 1
                If endRow > limits.MaxRows OrElse endColumn > limits.MaxColumns Then
                    Throw New ArgumentException("Correspondence output window exceeds the worksheet grid.", NameOf(target))
                End If
                Dim id = If(offset = 0, table.Id, table.Id & "-from-" & NumberPosition(offset + 1))
                If offset > 0 AndAlso column = 0 AndAlso written > 0L AndAlso selectedColumns < width AndAlso
                    retained.LastOrDefault()?.Id = table.Id Then
                    id = table.Id & "-partial-row"
                End If
                Dim part = CorrespondenceSlice(table, id, row, column, selectedRows, selectedColumns, cancellation)
                Dim bounds As New OutputRectangle(startRow, startColumn, endRow, endColumn)
                placements.Add(New OutputBlockPlacement(part, retained.Count, selectedRows, selectedColumns,
                    bounds, logical.StartRow, logical.StartColumn, 0))
                retained.Add(part)
                written += count
                bytes -= StageBytes(table, offset, count, cancellation)
                offset += count
            End While
            If firstEndTable IsNot Nothing Then Exit For
            sourceStart = sourceEnd
        Next

        Dim result As New OutputDocument(retained)
        Dim used As OutputRectangle = Nothing
        If placements.Count > 0 Then
            used = New OutputRectangle(placements.Min(Function(item) item.Bounds.StartRow), placements.Min(Function(item) item.Bounds.StartColumn),
                                       placements.Max(Function(item) item.Bounds.EndRow), placements.Max(Function(item) item.Bounds.EndColumn))
        End If
        Dim resolved As New SpreadsheetOutputTarget With {.Destination = logical.Destination, .WorksheetName = logical.WorksheetName,
            .StartRow = logical.StartRow, .StartColumn = logical.StartColumn}
        Dim layout As New OutputLayoutPlan(resolved, limits, placements, used, logical.Reservations)
        Return New WorksheetOutputPrefix(document, result, layout, total, written, firstEndTable, firstEndRow, firstEndColumn,
                                         startPosition, written < eligible, correspondenceWindow:=True)
    End Function

    Public Shared Function CreateCorrespondenceChartWindow(document As OutputDocument, target As SpreadsheetOutputTarget,
                                                            maximum As Long?, plotId As String,
                                                            Optional options As OutputLayoutOptions = Nothing,
                                                            Optional cancellation As CancellationToken = Nothing) As WorksheetOutputPrefix
        If document Is Nothing Then Throw New ArgumentNullException(NameOf(document))
        Dim plot = document.Artifacts.OfType(Of OutputPlotArtifact)().
            SingleOrDefault(Function(item) String.Equals(item.Id, plotId, StringComparison.Ordinal))
        ChartSnapshot.Require(plot?.Data IsNot Nothing AndAlso plot.Data.Available, "chart.scientific-unavailable", "correspondence.plot")
        Dim chart = If(plot.Data.Kind = OutputPlotData.PreparedXYKind, plot.Data.PreparedXY, plot.Data.PreparedCategorical)
        ChartSnapshot.Require(chart IsNot Nothing AndAlso chart.Dependencies.Count > 0, "chart.invalid-binding", "correspondence.dependencies")
        Dim ids As New HashSet(Of String)(chart.Dependencies.Select(Function(item) item.TableId), StringComparer.Ordinal)
        Dim sources = document.Artifacts.OfType(Of OutputTableArtifact)().Where(Function(item) ids.Contains(item.Id)).ToList()
        ChartSnapshot.Require(sources.Count = ids.Count, "chart.invalid-binding", "correspondence.dependencies")
        Dim byId = sources.ToDictionary(Function(item) item.Id, StringComparer.Ordinal)
        For Each dependency In chart.Dependencies
            Dim table = byId(dependency.TableId)
            ChartSnapshot.Require(table.IsCompact AndAlso dependency.LastRow <= table.RowCount AndAlso dependency.LastColumn <= table.ColumnCount,
                                  "chart.invalid-binding", dependency.TableId)
        Next

        ' Native chart data is written and verified as its own linked helper block. Only
        ' the existing section titles anchor that block, while the full retained tables
        ' still witness every dependency used to prepare the chart.
        Dim anchors As New List(Of OutputArtifact)
        For Each table In sources
            cancellation.ThrowIfCancellationRequested()
            Dim title = CorrespondenceSlice(table, table.Id, 0, 0, 1, 1, cancellation)
            anchors.Add(If(title.IsCompact, title, CorrespondenceCellBuffer.Pack(title.Id, title.Caption, title.Model, cancellation)))
        Next
        Dim window = CreateCorrespondenceWindow(New OutputDocument(anchors), target, maximum, 0, options, cancellation)
        Dim bundle As New OutputDocument(sources.Cast(Of OutputArtifact)().Append(plot))
        Return New WorksheetOutputPrefix(bundle, window.Document, window.Layout, window.Requested, window.Retained,
                                         window.FirstOmittedTable, window.FirstOmittedRow, window.FirstOmittedColumn,
                                         stagingLimited:=window.StagingLimited, correspondenceWindow:=True,
                                         retainedChartBacking:=window.FirstOmittedTable Is Nothing)
    End Function

    Private Shared Function CountStagePositions(table As OutputTableArtifact, offset As Integer, maximum As Integer,
                                                available As Long, cancellation As CancellationToken) As Integer
        Dim count As Integer = 0
        For position = offset To offset + maximum - 1
            If (position And 2047) = 0 Then cancellation.ThrowIfCancellationRequested()
            available -= CellStageBytes(table.CompactCells, position)
            If available < 0L Then Exit For
            count += 1
        Next
        Return count
    End Function

    Private Shared Function StageBytes(table As OutputTableArtifact, offset As Integer, count As Integer,
                                       cancellation As CancellationToken) As Long
        Dim bytes As Long = 0L
        For position = offset To offset + count - 1
            If (position And 2047) = 0 Then cancellation.ThrowIfCancellationRequested()
            bytes += CellStageBytes(table.CompactCells, position)
        Next
        Return bytes
    End Function

    Private Shared Function CellStageBytes(table As CorrespondenceCellBuffer, position As Integer) As Long
        Return OfficeOutputPlanAdapter.PreparedCellEstimate + 14L +
            If(table.Tag(position) = CorrespondenceCellBuffer.TextValue, 2L * (table.Text(position).Length + 1), 0L)
    End Function

    Private Shared Function NumberPosition(value As Integer) As String
        Return value.ToString(Globalization.CultureInfo.InvariantCulture)
    End Function

    Private Shared Function CorrespondenceSlice(table As OutputTableArtifact, id As String, startRow As Integer, startColumn As Integer,
                                                rows As Integer, columns As Integer, cancellation As CancellationToken) As OutputTableArtifact
        If startRow = 0 AndAlso startColumn = 0 AndAlso rows = table.RowCount AndAlso columns = table.ColumnCount Then Return table
        Dim values(rows - 1, columns - 1) As Object
        For row = 0 To rows - 1
            cancellation.ThrowIfCancellationRequested()
            For column = 0 To columns - 1
                values(row, column) = table.ValueAt(startRow + row, startColumn + column)
            Next
        Next
        Dim titles = Math.Max(0, Math.Min(rows, table.TitleRows - startRow))
        Dim headers = Math.Max(0, Math.Min(rows - titles, table.TitleRows + table.HeaderTopRows - startRow - titles))
        Dim leftHeaders = Math.Max(0, Math.Min(columns, table.HeaderLeftColumns - startColumn))
        Dim footers = Math.Min(rows, Math.Max(0, startRow + rows - (table.RowCount - table.FooterRows)))
        Return New OutputTableArtifact(id, New ResultTableOutputModel(values, headers, leftHeaders, footers,
                                                                     titleRows:=titles, isResultTable:=table.IsResultTable), table.Caption)
    End Function

    Private Shared Function Slice(table As OutputTableArtifact, id As String, startRow As Integer, rows As Integer,
                                  columns As Integer) As OutputTableArtifact
        Dim original = table.Model
        Dim values(rows - 1, columns - 1) As Object
        For row = 0 To rows - 1
            For column = 0 To columns - 1
                values(row, column) = original.Values(startRow + row, column)
            Next
        Next
        Dim sourceBody = original.TitleRows + original.HeaderTopRows
        Dim titles = Math.Max(0, Math.Min(rows, original.TitleRows - startRow))
        Dim headers = Math.Max(0, Math.Min(rows - titles, sourceBody - startRow - titles))
        Dim leftHeaders = Math.Min(columns, original.HeaderLeftColumns)
        Dim footers = Math.Min(rows, Math.Max(0, startRow + rows - (original.RowCount - original.FooterRows)))
        Dim pColumns = original.PvalueColumns.Where(Function(column) column + original.HeaderLeftColumns <= columns)
        Dim pCells As New List(Of ResultTableCellAddress)
        For Each cell In original.PvalueCells
            Dim row = sourceBody + cell.BodyRow - 1 - startRow
            If row >= titles + headers AndAlso row < rows - footers AndAlso cell.BodyColumn + original.HeaderLeftColumns <= columns Then
                pCells.Add(New ResultTableCellAddress(row - titles - headers + 1, cell.BodyColumn))
            End If
        Next
        If titles + headers + footers = rows OrElse leftHeaders = columns Then pColumns = Array.Empty(Of Integer)()
        Return New OutputTableArtifact(id, New ResultTableOutputModel(values, headers, leftHeaders, footers, pColumns,
                                                                    titles, original.IsResultTable, pCells), table.Caption)
    End Function
End Class
