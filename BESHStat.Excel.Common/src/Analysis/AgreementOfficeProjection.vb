Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core

''' <summary>Projects stored agreement results to finite worksheet cells and scatter geometry.</summary>
Friend NotInheritable Class AgreementOfficeProjection
    Private Sub New()
    End Sub

    Friend Shared Function Warnings(fit As AgreementPreparedReport) As List(Of AnalysisWarning)
        Return fit.Validation.Issues.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning).
            Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()
    End Function

    Friend Shared Sub IntervalHeaders(body As Object(,), label As String)
        body(1, 0) = label
        body(1, 1) = "Estimate"
        body(1, 2) = "CI lower"
        body(1, 3) = "CI upper"
        body(1, 4) = "Std. error"
        body(1, 5) = "Meaning"
        body(1, 6) = "Status"
    End Sub

    Friend Shared Sub IntervalRow(body As Object(,), row As Integer, name As String, value As AgreementInterval,
                                  meaning As String, Optional constrained As Boolean = False)
        body(row, 0) = name
        body(row, 1) = value.Estimate
        body(row, 5) = meaning
        If constrained Then
            body(row, 6) = "Fixed at zero. No intercept uncertainty is estimated."
        ElseIf value.IntervalAvailable AndAlso value.Lower.Value <= value.Upper.Value Then
            body(row, 2) = value.Lower
            body(row, 3) = value.Upper
            body(row, 4) = value.StandardError
        Else
            body(row, 6) = "The confidence interval is unavailable for these observations."
        End If
    End Sub

    Friend Shared Function WithoutNonfinite(table As AnalysisTableArtifact) As AnalysisTableArtifact
        Dim source = table.Model
        Dim cells = source.Values
        For row = 0 To cells.GetLength(0) - 1
            For column = 0 To cells.GetLength(1) - 1
                Dim value = cells(row, column)
                If (TypeOf value Is Double OrElse TypeOf value Is Single) AndAlso Not AgreementPairPreparation.Finite(CDbl(value)) Then
                    cells(row, column) = Nothing
                End If
            Next
        Next
        Return New AnalysisTableArtifact(table.Index, New ResultTableOutputModel(cells, source.HeaderTopRows,
            source.HeaderLeftColumns, source.FooterRows, source.PvalueColumns, source.TitleRows, source.IsResultTable, source.PvalueCells))
    End Function

    Friend Shared Function Plot(fit As AgreementPreparedReport, key As String, caption As String,
                               series As IEnumerable(Of StatisticalPlotSeries), warnings As ICollection(Of AnalysisWarning),
                               Optional description As String = Nothing) As OutputPlotArtifact
        Dim data = fit.Plot
        Dim items = series.ToArray()
        Dim xMinimum = items.Min(Function(item) item.XValues.Min()), xMaximum = items.Max(Function(item) item.XValues.Max())
        Dim yMinimum = items.Min(Function(item) item.YValues.Min()), yMaximum = items.Max(Function(item) item.YValues.Max())
        Try
            Dim xAxis = ChartAxisScalingCore.Compute(xMinimum, xMaximum)
            Dim yAxis = ChartAxisScalingCore.Compute(yMinimum, yMaximum)
            Dim spec As New StatisticalPlotSpec(key, data.Title, data.XLabel, data.YLabel,
                Math.Min(xAxis.Min, xMinimum), Math.Max(xAxis.Max, xMaximum), xAxis.Scale,
                Math.Min(yAxis.Min, yMinimum), Math.Max(yAxis.Max, yMaximum), yAxis.Scale, False, items)
            Return New OutputPlotArtifact("plot-" & key, key, caption, OutputPlotData.FromAgreementPlot(spec),
                data.Title, If(description, data.AccessibleDescription))
        Catch ex As ArgumentException
            warnings.Add(New AnalysisWarning("agreement.plot-unavailable", "The scatter geometry exceeds the plot format's supported coordinates or size."))
            Return Nothing
        End Try
    End Function

    Friend Shared Function CapturedSeries(input As PreparedAgreementPairs, series As AgreementPlotPayloadSeries,
                                          color As Integer, Optional dashed As Boolean = False) As StatisticalPlotSeries
        Dim labels = If(series.Contributors Is Nothing, Nothing, series.Contributors.
            Select(Function(indices) ObservationLabel(input, indices)).ToArray())
        Return New StatisticalPlotSeries(series.Name, series.XValues, series.YValues,
            Not series.ConnectPoints, series.ConnectPoints, labels, color, dashed)
    End Function

    Friend Shared Function ObservationLabel(input As PreparedAgreementPairs, indices As IReadOnlyList(Of Integer)) As String
        Dim rows As New List(Of String)(indices.Count)
        For Each index In indices
            Dim pair = input.Pairs(index)
            Dim reference = pair.Reference.Origin, test = pair.Test.Origin
            If reference IsNot Nothing AndAlso test IsNot Nothing AndAlso reference.WorksheetRow > 0 AndAlso
               reference.WorksheetRow = test.WorksheetRow AndAlso reference.WorksheetColumn > 0 AndAlso test.WorksheetColumn > 0 Then
                rows.Add(String.Format(CultureInfo.InvariantCulture, "{0} (columns {1}, {2})",
                    reference.WorksheetRow, reference.WorksheetColumn, test.WorksheetColumn))
            Else
                rows.Add(String.Format(CultureInfo.InvariantCulture, "captured {0}", pair.CaptureOrdinal))
            End If
        Next
        Dim label = If(indices.Count = 1, "Row ", "Rows ") & String.Join("; ", rows)
        Dim subject = input.Pairs(indices(0)).Key?.Value
        If subject IsNot Nothing Then label &= " · Subject " & Convert.ToString(subject, CultureInfo.InvariantCulture)
        Return label
    End Function
End Class
