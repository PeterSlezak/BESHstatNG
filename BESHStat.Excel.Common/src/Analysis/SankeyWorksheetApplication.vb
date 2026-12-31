Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public NotInheritable Class SankeyWorksheetOptions
    Inherits SpreadsheetAnalysisOptions

    Public Property Headings As Boolean = True
    Public Property BridgeGaps As Boolean
    Public Property Culture As String = "en"
End Class

''' <summary>Aligned physical snapshots and the worksheet column of each active role.</summary>
Public NotInheritable Class SankeyWorksheetInput
    Inherits SpreadsheetAnalysisInput

    Public Sub New(ranges As SpreadsheetRangeData(), firstColumn As Integer, stageWidth As Integer,
                   targetColumn As Integer, weightColumn As Integer, sourceStageColumn As Integer, targetStageColumn As Integer)
        Me.Ranges = DirectCast(ranges.Clone(), SpreadsheetRangeData())
        Me.FirstColumn = firstColumn
        Me.StageWidth = stageWidth
        Me.TargetColumn = targetColumn
        Me.WeightColumn = weightColumn
        Me.SourceStageColumn = sourceStageColumn
        Me.TargetStageColumn = targetStageColumn
    End Sub

    Public ReadOnly Property Ranges As SpreadsheetRangeData()
    Public ReadOnly Property FirstColumn As Integer
    ''' <summary>Zero selects Source / Target, otherwise the width of the contiguous staged input.</summary>
    Public ReadOnly Property StageWidth As Integer
    Public ReadOnly Property TargetColumn As Integer
    Public ReadOnly Property WeightColumn As Integer
    Public ReadOnly Property SourceStageColumn As Integer
    Public ReadOnly Property TargetStageColumn As Integer
End Class

Public NotInheritable Class SankeyWorksheetResult
    Friend Sub New(flow As SankeyPlotResult, tables As ResultTableOutputModel(), plot As OutputPlotArtifact,
                   issues As List(Of AnalysisWarning))
        Me.Flow = flow
        Me.Tables = Array.AsReadOnly(tables)
        Me.Plot = plot
        Me.Warnings = issues.AsReadOnly()
    End Sub

    Public ReadOnly Property Flow As SankeyPlotResult
    Public ReadOnly Property Tables As IReadOnlyList(Of ResultTableOutputModel)
    Public ReadOnly Property Plot As OutputPlotArtifact
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

Public NotInheritable Class SankeyWorksheetApplication
    Private Sub New()
    End Sub

    Public Const PlotKey As String = "sankey-flow"
    Private Const MaximumStageSpan As Integer = 16384

    Public Shared Function Run(input As SankeyWorksheetInput, options As SankeyWorksheetOptions,
                        cancellation As CancellationToken) As SankeyWorksheetResult
        Dim slovak = options.Culture = "sk"
        Dim culture = CultureInfo.GetCultureInfo(If(slovak, "sk-SK", "en-US"))
        Dim columns As New Dictionary(Of Integer, SpreadsheetRangeData)
        If input.Ranges.Length = 0 OrElse input.Ranges(0) Is Nothing Then Throw New ArgumentException("Missing Sankey input.")
        Dim first = input.Ranges(0)
        For Each part In input.Ranges
            If part Is Nothing OrElse part.WorkbookId <> first.WorkbookId OrElse part.WorksheetId <> first.WorksheetId OrElse
                part.WorksheetName <> first.WorksheetName OrElse part.StartRow <> first.StartRow OrElse
                part.RowCount <> first.RowCount OrElse part.Rows.Count <> part.RowCount OrElse
                part.StartColumn < 1 OrElse part.ColumnCount < 1 OrElse part.StartColumn + CLng(part.ColumnCount) - 1 > 16384 Then
                Throw New ArgumentException("Sankey ranges must use the same worksheet rows.")
            End If
            For c = part.StartColumn To part.StartColumn + part.ColumnCount - 1
                columns.Add(c, part)
            Next
        Next
        Dim explicitStages = input.SourceStageColumn <> 0 OrElse input.TargetStageColumn <> 0
        If explicitStages AndAlso (input.SourceStageColumn = 0 OrElse input.TargetStageColumn = 0) Then
            Throw Issue("sankey.stage-pair", Local(slovak, "Select both stage columns or leave both empty.", "Vyberte oba stĺpce etáp alebo oba nechajte prázdne."))
        End If
        Dim staged = input.StageWidth <> 0
        If staged AndAlso (input.StageWidth < 2 OrElse input.StageWidth > columns.Count OrElse explicitStages) Then
            Throw New ArgumentException("Select at least two contiguous stage columns.")
        End If
        If Not staged AndAlso input.TargetColumn = 0 Then Throw New ArgumentException("Select the target column.")
        Dim skip = If(options.Headings, 1, 0)
        Dim count = first.RowCount - skip
        If count <= 0 Then Throw Issue("sankey.no-data", Local(slovak, "Select at least one data row.", "Vyberte aspoň jeden riadok údajov."))

        Dim names As String() = Nothing
        Dim matrix As Object(,) = Nothing
        Dim sources As Object() = Nothing, targets As Object() = Nothing
        Dim sourceStages As Integer() = Nothing, targetStages As Integer() = Nothing
        If staged Then
            ReDim matrix(count - 1, input.StageWidth - 1)
            ReDim names(input.StageWidth - 1)
            For j = 0 To names.Length - 1
                Dim name As String = Nothing
                If options.Headings Then name = Convert.ToString(Category(Cell(columns, 0, input.FirstColumn + j)), culture)
                names(j) = If(String.IsNullOrWhiteSpace(name), StageName(j + 1, slovak), name.Trim())
            Next
        Else
            ReDim sources(count - 1)
            ReDim targets(count - 1)
            If explicitStages Then
                ReDim sourceStages(count - 1)
                ReDim targetStages(count - 1)
            End If
        End If

        Dim weights(count - 1) As Double
        Dim excluded(count - 1) As String
        Dim errors(count - 1) As Integer
        Dim minimumStage = Integer.MaxValue, maximumStage = 0
        For i = 0 To count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim offset = i + skip
            Dim worksheetRow = first.StartRow + offset
            weights(i) = 1.0R
            If input.WeightColumn <> 0 Then
                Dim value = Cell(columns, offset, input.WeightColumn)
                If value?.Kind = SpreadsheetCellKind.CellError Then errors(i) += 1
                weights(i) = SankeyWorksheetConversion.ReadWeight(Category(value), worksheetRow, input.WeightColumn, slovak)
                If Double.IsNaN(weights(i)) Then
                    excluded(i) = Local(slovak, "Missing weight", "Chýbajúca váha")
                ElseIf weights(i) = 0 Then
                    excluded(i) = Local(slovak, "Zero weight", "Nulová váha")
                End If
            End If
            If staged Then
                For stage = 0 To input.StageWidth - 1
                    matrix(i, stage) = ReadCategory(columns, offset, input.FirstColumn + stage, SankeyWorksheetRole.StagedCategory, worksheetRow, slovak, errors(i))
                Next
            Else
                sources(i) = ReadCategory(columns, offset, input.FirstColumn, SankeyWorksheetRole.Source, worksheetRow, slovak, errors(i))
                targets(i) = ReadCategory(columns, offset, input.TargetColumn, SankeyWorksheetRole.Target, worksheetRow, slovak, errors(i))
                If sources(i) Is Nothing OrElse targets(i) Is Nothing Then
                    excluded(i) = If(excluded(i), Local(slovak, "Missing endpoint", "Chýbajúci koncový bod"))
                ElseIf explicitStages AndAlso excluded(i) Is Nothing Then
                    sourceStages(i) = SankeyWorksheetConversion.ReadStage(Category(Cell(columns, offset, input.SourceStageColumn)),
                        SankeyWorksheetRole.SourceStage, worksheetRow, input.SourceStageColumn, slovak)
                    targetStages(i) = SankeyWorksheetConversion.ReadStage(Category(Cell(columns, offset, input.TargetStageColumn)),
                        SankeyWorksheetRole.TargetStage, worksheetRow, input.TargetStageColumn, slovak)
                    SankeyWorksheetConversion.RequireForward(sourceStages(i), targetStages(i), worksheetRow, input.TargetStageColumn, slovak)
                    minimumStage = Math.Min(minimumStage, sourceStages(i))
                    maximumStage = Math.Max(maximumStage, targetStages(i))
                End If
            End If
        Next
        If explicitStages AndAlso minimumStage <> Integer.MaxValue Then
            Dim span = CLng(maximumStage) - minimumStage + 1
            If span > MaximumStageSpan Then Throw Issue("sankey.stage-span", Local(slovak, "The explicit stage span exceeds 16,384 positions.", "Rozsah etáp prekračuje 16 384 pozícií."))
            names = Enumerable.Range(minimumStage, CInt(span)).Select(Function(number) StageName(number, slovak)).ToArray()
        End If

        Dim flow As SankeyPlotResult
        Dim layout As New SankeyPlotOptions With {.NodeGapFraction = 0, .NodeOrder = SankeyNodeOrderMode.FirstAppearance,
            .ConnectAcrossMissingStages = options.BridgeGaps, .CaptureSourceRows = True, .AllowUnscaledResult = True,
            .DeferTransitLayout = True, .LabelCulture = culture, .Cancellation = cancellation}
        Try
            flow = If(staged, SankeyPlotCore.ComputeStaged(matrix, weights, names, layout),
                SankeyPlotCore.Compute(sources, targets, weights, sourceStages, targetStages, names, layout))
        Catch ex As ArgumentException When ex.Message.Contains("directed cycle") OrElse ex.Message.Contains("connect a node to itself")
            Throw Issue("sankey.cycle", Local(slovak, "The links contain a cycle. Correct the links or supply forward stages.", "Prepojenia obsahujú cyklus. Opravte prepojenia alebo zadajte rastúce etapy."))
        Catch ex As ArgumentException When ex.Message.StartsWith("No usable", StringComparison.Ordinal)
            Throw Issue("sankey.no-flow", Local(slovak, "No positive-weight transitions were found in the selected rows.", "Vo vybraných riadkoch sa nenašli prechody s kladnou váhou."))
        Catch ex As InvalidOperationException
            Throw Issue("sankey.total", Local(slovak, "The flow totals or scale exceed the finite numeric range.", "Súčty alebo mierka toku prekračujú konečný číselný rozsah."))
        End Try
        Return Present(flow, input, options, weights, excluded, errors, first.StartRow + skip, cancellation)
    End Function

    Private Shared Function Present(flow As SankeyPlotResult, input As SankeyWorksheetInput, options As SankeyWorksheetOptions,
                             weights As Double(), excluded As String(), errors As Integer(), firstRow As Integer,
                             cancellation As CancellationToken) As SankeyWorksheetResult
        Dim sk = options.Culture = "sk"
        Dim positions = 10L * (flow.NodeCount + 2) + 8L * (flow.LinkCount + 2) + 5L * (weights.Length + 2) +
            2L * (flow.RawLinkCount + input.Ranges.Length + 10)
        If positions > OfficeOutputPlanAdapter.MaximumPreparedCells Then
            Throw Issue("sankey.report-limit", Local(sk, "The complete flow report exceeds the available result capacity. Select fewer input rows.",
                "Úplný výkaz toku prekračuje kapacitu výsledkov. Vyberte menej vstupných riadkov."))
        End If
        Dim nodes = flow.Nodes, links = flow.Links, names = flow.StageNames, totals = flow.StageTotals
        If input.StageWidth = 0 AndAlso input.SourceStageColumn = 0 Then
            For i = 0 To names.Length - 1 : names(i) = StageName(i + 1, sk) : Next
            flow = New SankeyPlotResult(nodes, links, names, totals, flow.SourceObservationCount,
                flow.UsableObservationCount, flow.ExcludedObservationCount, flow.RawLinkCount, flow.WeightScale)
        End If
        Dim tableRows(nodes.Length - 1, 9) As Object
        Dim byId = nodes.ToDictionary(Function(node) node.Id, StringComparer.Ordinal)
        For i = 0 To nodes.Length - 1
            Dim n = nodes(i)
            Fill(tableRows, i, {n.Id, n.StageIndex + 1, names(n.StageIndex), n.Label, n.IncomingWeight, n.OutgoingWeight, n.Value,
                totals(n.StageIndex), n.Value / totals(n.StageIndex), n.Value / flow.ReferenceTotal})
        Next
        Dim linkRows(links.Length - 1, 7) As Object, contributors(weights.Length - 1) As Integer
        Dim transitions(flow.RawLinkCount - 1, 1) As Object
        Dim transitionIndex = 0
        For i = 0 To links.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim link = links(i), fromNode = byId(link.SourceNodeId), toNode = byId(link.TargetNodeId)
            Dim linkId = "L" & (i + 1).ToString(CultureInfo.InvariantCulture)
            Fill(linkRows, i, {linkId, fromNode.Id, names(fromNode.StageIndex), fromNode.Label,
                toNode.Id, names(toNode.StageIndex), toNode.Label, link.Value})
            For Each sourceRow In link.SourceRows
                contributors(sourceRow) += 1
                transitions(transitionIndex, 0) = firstRow + sourceRow
                transitions(transitionIndex, 1) = linkId
                transitionIndex += 1
            Next
        Next
        Dim rowAudit(weights.Length - 1, 4) As Object
        For i = 0 To weights.Length - 1
            Dim caption = If(contributors(i) = 0, If(excluded(i), Local(sk, "No transition", "Bez prechodu")), "")
            Fill(rowAudit, i, {firstRow + i, If(Double.IsNaN(weights(i)), Nothing, CObj(weights(i))),
                contributors(i), caption, errors(i)})
        Next
        Dim bindings(input.Ranges.Length - 1, 1) As Object
        For i = 0 To input.Ranges.Length - 1
            Fill(bindings, i, {input.Ranges(i).WorksheetName, input.Ranges(i).Address})
        Next
        Dim summary As Object(,) = {{Local(sk, "Reference total", "Referenčný súčet"), flow.ReferenceTotal},
            {Local(sk, "Rows used", "Použité riadky"), flow.UsableObservationCount},
            {Local(sk, "Rows excluded", "Vynechané riadky"), flow.ExcludedObservationCount},
            {Local(sk, "Transitions before aggregation", "Prechody pred agregáciou"), flow.RawLinkCount}}
        Dim tables = {
            Table(Local(sk, "Flow summary", "Súhrn toku"), {Local(sk, "Measure", "Ukazovateľ"), Local(sk, "Value", "Hodnota")}, summary),
            Table(Local(sk, "Nodes", "Uzly"), If(sk, {"ID", "Pozícia", "Etapa", "Uzol", "Prítok", "Odtok", "Hodnota", "Súčet etapy", "Podiel v etape", "Celkový podiel"},
                {"ID", "Position", "Stage", "Node", "Incoming", "Outgoing", "Value", "Stage total", "Stage share", "Reference share"}), tableRows),
            Table(Local(sk, "Links", "Prepojenia"), If(sk, {"ID", "ID zdroja", "Etapa zdroja", "Zdroj", "ID cieľa", "Etapa cieľa", "Cieľ", "Váha"},
                {"ID", "Source ID", "Source stage", "Source", "Target ID", "Target stage", "Target", "Weight"}), linkRows),
            Table(Local(sk, "Worksheet rows", "Riadky hárka"), If(sk, {"Riadok", "Váha", "Prechody", "Vynechanie", "Chybové bunky"},
                {"Row", "Weight", "Transitions", "Exclusion", "Error cells"}), rowAudit),
            Table(Local(sk, "Row contributions", "Príspevky riadkov"), If(sk, {"Riadok hárka", "ID prepojenia"},
                {"Worksheet row", "Link ID"}), transitions),
            Table(Local(sk, "Captured ranges", "Načítané rozsahy"), If(sk, {"Hárok", "Rozsah"}, {"Worksheet", "Range"}), bindings)}
        Dim warnings As New List(Of AnalysisWarning)
        If flow.ExcludedObservationCount > 0 Then warnings.Add(New AnalysisWarning("sankey.exclusions",
            Local(sk, "See Worksheet rows for exclusions.", "Vynechania sú uvedené v tabuľke Riadky hárka."), "input"))
        Dim title = Local(sk, "Sankey chart", "Sankeyov diagram")
        Dim description = Local(sk, "Weighted flow between stages", "Vážený tok medzi etapami")
        Dim plot = New OutputPlotArtifact("plot-sankey", PlotKey, description, OutputPlotData.FromSankey(flow), title, description)
        Return New SankeyWorksheetResult(flow, tables, plot, warnings)
    End Function

    Private Shared Function Cell(columns As Dictionary(Of Integer, SpreadsheetRangeData), row As Integer, column As Integer) As SpreadsheetCellValue
        Dim part As SpreadsheetRangeData = Nothing
        If Not columns.TryGetValue(column, part) OrElse part.Rows(row).Count <> part.ColumnCount Then Throw New ArgumentException("Missing Sankey role cells.")
        Return part.Rows(row)(column - part.StartColumn)
    End Function

    Private Shared Function Missing(cell As SpreadsheetCellValue) As Boolean
        Return cell Is Nothing OrElse cell.Kind = SpreadsheetCellKind.Blank OrElse
            cell.Kind = SpreadsheetCellKind.CellError OrElse (cell.Kind = SpreadsheetCellKind.Text AndAlso String.IsNullOrWhiteSpace(cell.TextValue))
    End Function

    Private Shared Function Category(cell As SpreadsheetCellValue) As Object
        If Missing(cell) Then Return Nothing
        Select Case cell.Kind
            Case SpreadsheetCellKind.Number : Return cell.NumberValue
            Case SpreadsheetCellKind.Text : Return cell.TextValue
            Case SpreadsheetCellKind.Bool : Return cell.BooleanValue
            Case Else : Return Nothing
        End Select
    End Function

    Private Shared Function ReadCategory(columns As Dictionary(Of Integer, SpreadsheetRangeData), offset As Integer, column As Integer,
                                  role As SankeyWorksheetRole, row As Integer, sk As Boolean, ByRef errors As Integer) As Object
        Dim cellValue = Cell(columns, offset, column)
        If cellValue?.Kind = SpreadsheetCellKind.CellError Then errors += 1
        Return SankeyWorksheetConversion.ReadCategory(Category(cellValue), role, row, column, sk)
    End Function

    Private Shared Function Issue(code As String, message As String, Optional row As Integer = 0,
                           Optional column As Integer = 0, Optional sk As Boolean = False) As SpreadsheetInputValidationException
        If row > 0 Then message &= " " & Local(sk, "Worksheet row ", "Riadok hárka ") & row.ToString(CultureInfo.InvariantCulture) & "."
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, "input", worksheetRow:=row, worksheetColumn:=column)}))
    End Function

    Private Shared Function StageName(stage As Integer, sk As Boolean) As String
        Return Local(sk, "Stage ", "Etapa ") & stage.ToString(CultureInfo.InvariantCulture)
    End Function

    Private Shared Function Local(sk As Boolean, english As String, slovak As String) As String
        Return If(sk, slovak, english)
    End Function

    Private Shared Sub Fill(target As Object(,), row As Integer, values As Object())
        For i = 0 To values.Length - 1 : target(row, i) = values(i) : Next
    End Sub

    Private Shared Function Table(title As String, labels As String(), body As Object(,)) As ResultTableOutputModel
        Dim report As New ResultTable
        report.AddTitle(title)
        report.AddHeaderTopRow(labels)
        report.SetBody(body)
        Return report.ToOutputModel()
    End Function
End Class
