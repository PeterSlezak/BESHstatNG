Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.nonparametric

Public NotInheritable Class FriedmanAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional includeDescriptive As Boolean = True,
                   Optional includeBoxPlot As Boolean = True, Optional criticalDifference As Boolean = False,
                   Optional meanRank As Boolean = False)
        Me.New(alpha, includeDescriptive, includeBoxPlot, criticalDifference, meanRank, True)
    End Sub

    Public Sub New(alpha As Double, includeDescriptive As Boolean, includeBoxPlot As Boolean,
                   criticalDifference As Boolean, meanRank As Boolean, includeNemenyi As Boolean)
        If Not (alpha > 0.0R AndAlso alpha < 1.0R) Then
            Throw New ArgumentOutOfRangeException(NameOf(alpha), "Alpha must be finite and between zero and one.")
        End If
        Me.Alpha = alpha
        Me.IncludeDescriptive = includeDescriptive
        Me.IncludeBoxPlot = includeBoxPlot
        Me.CriticalDifference = criticalDifference
        Me.MeanRank = meanRank
        Me.IncludeNemenyi = includeNemenyi
    End Sub

    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property IncludeBoxPlot As Boolean
    Public ReadOnly Property CriticalDifference As Boolean
    Public ReadOnly Property MeanRank As Boolean
    Public ReadOnly Property IncludeNemenyi As Boolean
End Class

Public NotInheritable Class FriedmanAnalysisResult
    Friend Sub New(input As BlockedSubjectPreparation, options As FriedmanAnalysisOptions,
                   report As FriedmanPreparation,
                   tables As List(Of AnalysisTableArtifact), boxPlot As OutputPlotArtifact,
                   rankScenes As List(Of FriedmanPlotScene), warnings As List(Of AnalysisWarning))
        Me.Input = input
        Me.Options = options
        Me.ChiSquare = report.ChiSquare
        Me.ChiSquareUpperTailProbability = report.ChiSquareUpperTailProbability
        Me.FApproximation = report.FApproximation
        Me.Nemenyi = report.Inference
        Me.Tables = tables.AsReadOnly()
        Me.BoxPlot = boxPlot
        Me.RankScenes = rankScenes.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
    End Sub

    Public ReadOnly Property Input As BlockedSubjectPreparation
    Public ReadOnly Property Options As FriedmanAnalysisOptions
    Public ReadOnly Property ChiSquare As Double?
    Public ReadOnly Property ChiSquareUpperTailProbability As Double?
    Public ReadOnly Property FApproximation As Friedman.FApproximationResult
    Public ReadOnly Property Nemenyi As FriedmanNemenyiResult
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property BoxPlot As OutputPlotArtifact
    Public ReadOnly Property RankScenes As IReadOnlyList(Of FriedmanPlotScene)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

''' <summary>Prepares a Friedman report and selected plots from the same complete blocks.</summary>
Public NotInheritable Class FriedmanApplicationService
    Private Const Unavailable As String = "Unavailable"
    Private Const ConoverTableIndex As Integer = 2
    Private Const DunnTableIndex As Integer = 3

    Private Sub New()
    End Sub

    Public Shared Function Run(input As BlockedSubjectPreparation, options As FriedmanAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As FriedmanAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        options = If(options, New FriedmanAnalysisOptions())
        Dim rankOptions As New FriedmanPlotOptions(options.CriticalDifference, options.MeanRank)
        Dim report = BlockedSubjectReportPolicy.Friedman(input, options.Alpha, rankOptions, cancellation, options.IncludeNemenyi).Report
        Dim warnings = input.Validation.Issues.
            Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()
        Dim models = report.Tables.Select(Function(table) table.ToOutputModel()).ToList()
        models(0).Values(4, 0) = "Upper-tail p-value (chi-square)"
        models(ConoverTableIndex).Values(0, 1) = "Rank sum difference"
        models(DunnTableIndex).Values(0, 1) = "Rank sum difference"
        If Not report.ChiSquareUpperTailProbability.HasValue Then
            warnings.Add(New AnalysisWarning("friedman.chi-square-unavailable",
                If(report.FApproximation.UnavailableReason, "The chi-square approximation did not return finite inference."), "chiSquare"))
        End If
        QualifyConover(models(ConoverTableIndex), warnings)
        If report.FApproximation.Status = Friedman.FApproximationStatus.Unavailable Then
            warnings.Add(New AnalysisWarning("friedman.f-unavailable", report.FApproximation.UnavailableReason, "f"))
        End If

        If options.IncludeDescriptive Then
            Dim matrix = input.CompleteMatrix()
            Dim names = input.TreatmentNames.ToArray()
            Dim groups = Enumerable.Range(0, names.Length).
                Select(Function(column) ArrayUtilities.GetColumn(matrix, column)).ToArray()
            Dim descriptive = AssumptionReportPolicy.Build(New AssumptionReportInput(groups, names),
                New AssumptionReportOptions(AssumptionReportKind.Descriptive), cancellation)
            descriptive.ThrowIfFailed()
            warnings.AddRange(descriptive.Validation.Issues.
                Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)))
            models.AddRange(descriptive.Tables.Select(Function(table) table.ToLegacyTable().ToOutputModel()))
        End If

        Dim boxPlot As OutputPlotArtifact = Nothing
        If options.IncludeBoxPlot Then
            Dim box = BlockedSubjectBoxReport.Prepare(input, cancellation)
            models.Add(box.Table.ToLegacyTable().ToOutputModel())
            boxPlot = box.Plot
        End If
        Dim rankScenes As New List(Of FriedmanPlotScene)
        If report.Plots IsNot Nothing AndAlso report.Plots.NativeAvailable Then
            If rankOptions.CriticalDifference Then rankScenes.Add(FriedmanPlotScene.Build(report.Plots, False))
            If rankOptions.MeanRank Then rankScenes.Add(FriedmanPlotScene.Build(report.Plots, True))
        End If

        Dim tables = models.Select(Function(table, index) New AnalysisTableArtifact(index, WithAvailableCells(table))).ToList()
        cancellation.ThrowIfCancellationRequested()
        Return New FriedmanAnalysisResult(input, options, report, tables, boxPlot, rankScenes, warnings)
    End Function

    Private Shared Sub QualifyConover(table As ResultTableOutputModel, warnings As List(Of AnalysisWarning))
        Dim conoverUnavailable As Boolean = False
        For row = 1 To table.RowCount - 1
            Dim statistic = Number(table.Values(row, 2))
            Dim probability = Number(table.Values(row, 3))
            If Not statistic.HasValue OrElse Not IsProbability(probability) Then
                If Not statistic.HasValue Then table.Values(row, 2) = Unavailable
                table.Values(row, 3) = Unavailable
                conoverUnavailable = True
            End If
        Next
        If conoverUnavailable Then
            warnings.Add(New AnalysisWarning("friedman.conover-unavailable",
                "Conover inference is unavailable for one or more contrasts.", "conover"))
        End If
    End Sub

    Private Shared Function WithAvailableCells(table As ResultTableOutputModel) As ResultTableOutputModel
        For row = 0 To table.RowCount - 1
            For column = 0 To table.ColumnCount - 1
                Dim value = table.Values(row, column)
                If TypeOf value Is Double AndAlso Not Number(value).HasValue Then table.Values(row, column) = Unavailable
            Next
        Next
        Dim offset = table.TitleRows + table.HeaderTopRows
        Dim bodyRows = table.RowCount - offset - table.FooterRows
        Dim pCells = table.PvalueCells.Where(Function(cell) BodyHasProbability(table, cell.BodyRow, cell.BodyColumn)).ToList()
        For Each column In table.PvalueColumns
            For row = 1 To bodyRows
                If BodyHasProbability(table, row, column) Then pCells.Add(New ResultTableCellAddress(row, column))
            Next
        Next
        Return New ResultTableOutputModel(table.Values, table.HeaderTopRows, table.HeaderLeftColumns, table.FooterRows,
            Nothing, table.TitleRows, table.IsResultTable, pCells)
    End Function

    Private Shared Function BodyHasProbability(table As ResultTableOutputModel, row As Integer, column As Integer) As Boolean
        Return IsProbability(Number(table.Values(table.TitleRows + table.HeaderTopRows + row - 1,
            table.HeaderLeftColumns + column - 1)))
    End Function

    Private Shared Function IsProbability(value As Double?) As Boolean
        Return value.HasValue AndAlso value.Value >= 0.0R AndAlso value.Value <= 1.0R
    End Function

    Private Shared Function Number(value As Object) As Double?
        If Not TypeOf value Is Double Then Return Nothing
        Dim numberValue = CDbl(value)
        If Double.IsNaN(numberValue) OrElse Double.IsInfinity(numberValue) Then Return Nothing
        Return numberValue
    End Function
End Class
