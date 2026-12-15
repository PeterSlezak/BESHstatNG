Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public NotInheritable Class RepeatedMeasuresAnovaAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional mauchly As Boolean = True,
                   Optional greenhouseGeisser As Boolean = True, Optional huynhFeldt As Boolean = True,
                   Optional tukey As Boolean = True, Optional includeDescriptive As Boolean = True,
                   Optional includeBoxPlot As Boolean = True)
        If Not (alpha > 0.0R AndAlso alpha < 1.0R) Then
            Throw New ArgumentOutOfRangeException(NameOf(alpha), "Alpha must be finite and between zero and one.")
        End If
        Me.Alpha = alpha
        Me.Mauchly = mauchly
        Me.GreenhouseGeisser = greenhouseGeisser
        Me.HuynhFeldt = huynhFeldt
        Me.Tukey = tukey
        Me.IncludeDescriptive = includeDescriptive
        Me.IncludeBoxPlot = includeBoxPlot
    End Sub

    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Mauchly As Boolean
    Public ReadOnly Property GreenhouseGeisser As Boolean
    Public ReadOnly Property HuynhFeldt As Boolean
    Public ReadOnly Property Tukey As Boolean
    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property IncludeBoxPlot As Boolean

    Friend Function ToWorkflowOptions() As RepeatedAnovaWorkflowOptions
        Return New RepeatedAnovaWorkflowOptions(Alpha, GreenhouseGeisser, HuynhFeldt, Tukey, Mauchly,
            IncludeDescriptive, IncludeBoxPlot)
    End Function
End Class

''' <summary>Availability of the existing inference for this prepared result.
''' A missing Boolean represents an unrequested supplement.</summary>
Public NotInheritable Class RepeatedMeasuresAnovaAvailability
    Friend Sub New(omnibus As Boolean, gg As Boolean?, hf As Boolean?, mauchly As Boolean?)
        Me.Omnibus = omnibus
        GreenhouseGeisser = gg
        HuynhFeldt = hf
        Me.Mauchly = mauchly
    End Sub

    Public ReadOnly Property Omnibus As Boolean
    Public ReadOnly Property GreenhouseGeisser As Boolean?
    Public ReadOnly Property HuynhFeldt As Boolean?
    Public ReadOnly Property Mauchly As Boolean?
End Class

Public NotInheritable Class RepeatedMeasuresAnovaAnalysisResult
    Friend Sub New(input As BlockedSubjectPreparation, options As RepeatedMeasuresAnovaAnalysisOptions,
                   availability As RepeatedMeasuresAnovaAvailability, tables As List(Of AnalysisTableArtifact),
                   plots As List(Of OutputPlotArtifact), warnings As List(Of AnalysisWarning))
        Me.Input = input
        Me.Options = options
        Me.Availability = availability
        Me.Tables = tables.AsReadOnly()
        Me.Plots = plots.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
    End Sub

    Public ReadOnly Property Input As BlockedSubjectPreparation
    Public ReadOnly Property Options As RepeatedMeasuresAnovaAnalysisOptions
    Public ReadOnly Property Availability As RepeatedMeasuresAnovaAvailability
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Plots As IReadOnlyList(Of OutputPlotArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

''' <summary>Produces a prepared repeated-measures report from one admitted subject snapshot.</summary>
Public NotInheritable Class RepeatedMeasuresAnovaApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Run(input As BlockedSubjectPreparation, options As RepeatedMeasuresAnovaAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As RepeatedMeasuresAnovaAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        options = If(options, New RepeatedMeasuresAnovaAnalysisOptions())
        Dim prepared = BlockedSubjectReportPolicy.PrepareRepeatedReport(input, options.ToWorkflowOptions(), cancellation,
            typedProbabilities:=True)
        Dim tables = prepared.Report.Tables.Select(Function(table) table.Artifact).ToList()
        Dim warnings = input.Validation.Issues.Concat(prepared.Report.Validation.Issues).
            Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()
        Dim availability = ReadAvailability(tables, options)
        Dim plots As New List(Of OutputPlotArtifact)
        If options.IncludeBoxPlot Then
            Dim box = BlockedSubjectBoxReport.Prepare(input, cancellation)
            tables.Add(New AnalysisTableArtifact(tables.Count, box.Table.ToLegacyTable().ToOutputModel()))
            plots.Add(box.Plot)
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New RepeatedMeasuresAnovaAnalysisResult(input, options, availability, tables, plots, warnings)
    End Function

    Private Shared Function ReadAvailability(tables As IReadOnlyList(Of AnalysisTableArtifact),
                                             options As RepeatedMeasuresAnovaAnalysisOptions) As RepeatedMeasuresAnovaAvailability
        Dim roles = tables(0).Model.PvalueCells
        Dim omnibus = roles.Any(Function(cell) cell.BodyRow = 1 AndAlso cell.BodyColumn = 5)
        Dim gg As Boolean? = Nothing, hf As Boolean? = Nothing, mauchly As Boolean? = Nothing
        If options.GreenhouseGeisser Then gg = roles.Any(Function(cell) cell.BodyRow = 1 AndAlso cell.BodyColumn = 7)
        If options.HuynhFeldt Then
            Dim column = If(options.GreenhouseGeisser, 9, 7)
            hf = roles.Any(Function(cell) cell.BodyRow = 1 AndAlso cell.BodyColumn = column)
        End If
        If options.Mauchly Then mauchly = tables(If(options.Tukey, 3, 1)).Model.PvalueCells.Count > 0
        Return New RepeatedMeasuresAnovaAvailability(omnibus, gg, hf, mauchly)
    End Function
End Class
