Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

''' <summary>Existing descriptive boxes for the admitted visits of a complete-block analysis.</summary>
Friend NotInheritable Class BlockedSubjectBoxReport
    Private Sub New(table As AssumptionTableSpecification, plot As OutputPlotArtifact)
        Me.Table = table
        Me.Plot = plot
    End Sub

    Public ReadOnly Property Table As AssumptionTableSpecification
    Public ReadOnly Property Plot As OutputPlotArtifact

    Public Shared Function Prepare(input As BlockedSubjectPreparation,
                                   Optional cancellation As CancellationToken = Nothing) As BlockedSubjectBoxReport
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        cancellation.ThrowIfCancellationRequested()
        Dim names = input.TreatmentNames.ToArray()
        Dim box = BoxPlotDataCore.Compute(input.CompleteMatrix(), names)
        cancellation.ThrowIfCancellationRequested()
        Dim groups = box.Groups
        Dim table = AssumptionReportPolicy.BoxSummary(names,
            groups.Select(Function(group) group.Aggregate.LQuartile).ToArray(),
            groups.Select(Function(group) group.Aggregate.Median).ToArray(),
            groups.Select(Function(group) group.Aggregate.UQuartile).ToArray(),
            groups.Select(Function(group) CLng(group.Aggregate.SmallOutliers.Length)).ToArray(),
            groups.Select(Function(group) CLng(group.Aggregate.LargeOutliers.Length)).ToArray())
        Dim data = OutputPlotData.FromBox(box).WithSources(Sources(input, cancellation))
        Const title As String = "Box plot by treatment"
        Dim plot As New OutputPlotArtifact("plot-blocked-box", "blocked-box", "Complete-subject box plot", data, title,
            ChartSemanticDescription.Create(title, "Admitted treatment order", "Original measurement units",
                "Each box displays the median, quartiles, whiskers and outliers of the admitted measurements.",
                data.Diagnostic, names))
        cancellation.ThrowIfCancellationRequested()
        Return New BlockedSubjectBoxReport(table, plot)
    End Function

    Private Shared Iterator Function Sources(input As BlockedSubjectPreparation,
                                             cancellation As CancellationToken) As IEnumerable(Of UnivariateObservationSource)
        Dim frame = input.SourceFrame
        For visit = 0 To input.TreatmentNames.Count - 1
            For ordinal = 0 To input.IncludedSubjects.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim response = input.Cell(input.IncludedSubjects(ordinal), visit).Response
                Yield New UnivariateObservationSource(visit, ordinal, response.SelectedRow, response.SelectedColumn,
                    response.WorksheetRow, response.WorksheetColumn, frame?.WorkbookId, frame?.WorksheetId,
                    frame?.WorksheetName, frame?.SourceAddress)
            Next
        Next
    End Function
End Class
