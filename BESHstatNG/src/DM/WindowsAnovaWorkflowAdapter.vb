Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Excel.Common

''' <summary>Host-free data/result adaptation. Native acquisition, controls, charts and writes
''' are outside this bridge. Existing Core sorting effects are replayed only for legacy callers.</summary>
Public NotInheritable Class WindowsAnovaWorkflowAdapter
    Private Sub New()
    End Sub
    Public Shared Function AnalyzeGrouped(data As MultiGroupsUnpairedData, options As AnovaGroupedWorkflowOptions,
                                          Optional cancellation As CancellationToken = Nothing) As AnovaGroupedWorkflowResult
        Return AnalyzeCapturedGrouped(CaptureDunnettInput(data), options, cancellation)
    End Function

    ''' <summary>Immutable host-free capture may be analyzed on the execution worker.
    ''' Acquisition and all subsequent report/chart writes remain on the owning UI thread.</summary>
    Public Shared Function AnalyzeCapturedGrouped(input As AssumptionReportInput, options As AnovaGroupedWorkflowOptions,
                                                   Optional cancellation As CancellationToken = Nothing) As AnovaGroupedWorkflowResult
        Dim result = AnovaWorkflowPolicy.RunGrouped(input, options, cancellation)
        result.ThrowIfFailed()
        'The existing primary adapter already used cloned groups: DO NOT replay primary scratch into data.
        Return result
    End Function

    Public Shared Function CaptureDunnettInput(data As MultiGroupsUnpairedData) As AssumptionReportInput
        Dim captured = ExcelDnaSharedApplicationAdapter.ToGroupedNumericData(data)
        Dim original = WindowsUnivariateInputAdapter.GetOriginalSelection(data)
        Dim sources As IEnumerable(Of UnivariateObservationSource) = Nothing
        If original IsNot Nothing AndAlso original.Names.SequenceEqual(captured.GroupNames) Then
            Dim values = original.Groups
            If values.Length = captured.Groups.Length AndAlso Enumerable.Range(0, values.Length).All(Function(g) values(g).SequenceEqual(captured.Groups(g))) Then sources = original.Sources
        End If
        Return New AssumptionReportInput(captured.Groups, captured.GroupNames, sources)
    End Function

    Public Shared Function PrepareSupplements(data As MultiGroupsUnpairedData, options As AnovaGroupedWorkflowOptions,
                                             Optional cancellation As CancellationToken = Nothing) As WindowsPreparedAssumptionReport
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim prepared = GroupedAnalysisSupplementaryResult.Prepare(New AssumptionReportInput(data.X, data.varNames), options, cancellation)
        Dim report = prepared.Report
        Dim working = report.LegacyWorkingGroups
        If working IsNot Nothing Then
            For g = 0 To working.Length - 1
                Array.Copy(working(g), data.X(g), working(g).Length)
            Next
        End If
        report.ThrowIfFailed()
        Return AdaptSupplements(prepared, cancellation)
    End Function

    ''' <summary>Consume the exact shared preparation already used by the typed handler.
    ''' No input recapture, supplementary computation or provenance substitution occurs.</summary>
    Public Shared Function PrepareSupplements(workflow As AnovaGroupedWorkflowResult,
                                             Optional cancellation As CancellationToken = Nothing) As WindowsPreparedAssumptionReport
        If workflow Is Nothing Then Throw New ArgumentNullException(NameOf(workflow))
        workflow.ThrowIfFailed()
        Return AdaptSupplements(workflow.Supplements, cancellation)
    End Function

    Private Shared Function AdaptSupplements(prepared As GroupedAnalysisSupplementaryResult,
                                            cancellation As CancellationToken) As WindowsPreparedAssumptionReport
        If prepared Is Nothing Then Throw New InvalidOperationException("Shared grouped supplements were not prepared.")
        cancellation.ThrowIfCancellationRequested()
        prepared.Report.ThrowIfFailed()
        Dim tables = prepared.Tables.Select(Function(t) t.ToLegacyTable()).ToList()
        Dim box As graphics.BoxPlot = Nothing
        If prepared.BoxPlot IsNot Nothing Then
            'Calculate/CalcForPlotting hydrate native series arrays from cached Core
            'aggregates, outlier flags, segments and whiskers on this constructor path.
            box = New graphics.BoxPlot(prepared.BoxPlot, "")
            box.Calculate() : box.CalcForPlotting()
            box.AxisOverride = prepared.BoxPlot.Axis
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New WindowsPreparedAssumptionReport(tables, box, prepared.Report)
    End Function

    Public Shared Function Repeated(data As MultiGroupsPairedData, options As RepeatedAnovaWorkflowOptions,
                                    Optional cancellation As CancellationToken = Nothing) As WindowsPreparedAnovaReport
        cancellation.ThrowIfCancellationRequested()
        Dim evidence = WindowsPairedInputAdapter.GetBlockEvidence(data)
        Dim input As BlockedSubjectPreparation
        Try
            input = BlockedSubjectInputAdapter.FromComplete(If(data Is Nothing, Nothing, data.X), If(data Is Nothing, Nothing, data.varNames), evidence)
        Catch ex As ArgumentException When evidence IsNot Nothing
            ' Preserve the existing native validation exception boundary for stale acquired data.
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({New SpreadsheetValidationIssue("ANOVA_SOURCE_MAP", SpreadsheetValidationSeverity.Error, ex.Message, "sources")}))
        End Try
        Dim result = BlockedSubjectReportPolicy.Repeated(input, options, cancellation).Report
        If data IsNot Nothing AndAlso result.LegacyWorkingMatrix IsNot Nothing Then Array.Copy(result.LegacyWorkingMatrix, data.X, data.X.Length)
        result.ThrowIfFailed()
        Dim tables = result.ToLegacyTables(), box As graphics.BoxPlot = Nothing
        If result.BoxSummary Then
            cancellation.ThrowIfCancellationRequested()
            box = New graphics.BoxPlot(data.X, data.varNames)
            box.Calculate() : box.CalcForPlotting()
            tables.Add(AssumptionReportPolicy.BoxSummary(data.varNames, box.Q1, box.Medians, box.Q3, box.SmallOutliers, box.BigOutliers).ToLegacyTable())
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New WindowsPreparedAnovaReport(tables, box, result)
    End Function

    Public Shared Function Nested(data As MultiGroupsPairedDataObj, Optional cancellation As CancellationToken = Nothing) As AnovaModelReportResult
        Dim result = AnovaWorkflowPolicy.RunNested(If(data Is Nothing, Nothing, data.X), If(data Is Nothing, Nothing, data.varNames),
            WindowsPairedInputAdapter.GetNestedCoreInput(data), cancellation, WindowsPairedInputAdapter.GetNestedEvidence(data))
        If data IsNot Nothing AndAlso result.LegacyWorkingObjects IsNot Nothing Then Array.Copy(result.LegacyWorkingObjects, data.X, data.X.Length)
        result.ThrowIfFailed()
        Return result
    End Function
End Class

Public NotInheritable Class WindowsPreparedAnovaReport
    Friend Sub New(tables As List(Of ResultTable), box As graphics.BoxPlot, report As AnovaModelReportResult)
        Me.Tables = tables : Me.Box = box : Me.Report = report
    End Sub
    Public ReadOnly Property Tables As List(Of ResultTable)
    Public ReadOnly Property Box As graphics.BoxPlot
    Public ReadOnly Property Report As AnovaModelReportResult
End Class
