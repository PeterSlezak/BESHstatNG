Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core

''' <summary>A worksheet extract derived from a complete, validated report and its normal layout.</summary>
Public NotInheritable Class WorksheetOutputPrefix
    Public Const MinimumExcelProbability As Double = 2.2250738585072014E-308
    Public Const UnrepresentableTailDiagnostic As String = "worksheet-probability-below-excel-range"

    Private Sub New(sourceDocument As OutputDocument, document As OutputDocument, layout As OutputLayoutPlan, requested As Long, retained As Long,
                    omittedTable As String, omittedRow As Integer, omittedColumn As Integer)
        Me.SourceDocument = sourceDocument
        Me.Document = document
        Me.Layout = layout
        Me.Requested = requested
        Me.Retained = retained
        Me.FirstOmittedTable = omittedTable
        Me.FirstOmittedRow = omittedRow
        Me.FirstOmittedColumn = omittedColumn
    End Sub

    Public ReadOnly Property Document As OutputDocument
    Public ReadOnly Property SourceDocument As OutputDocument
    Public ReadOnly Property Layout As OutputLayoutPlan
    Public ReadOnly Property Requested As Long
    Public ReadOnly Property Retained As Long
    Public ReadOnly Property FirstOmittedTable As String
    Public ReadOnly Property FirstOmittedRow As Integer
    Public ReadOnly Property FirstOmittedColumn As Integer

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
