Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq

Partial Public NotInheritable Class PortableOutputCodec
    Friend Shared Sub ValidateRegressionDiagnosticOutput(document As OutputDocument)
        Dim plots = document.Artifacts.OfType(Of OutputPlotArtifact)().Where(
            Function(plot) plot.Data?.Kind = RegressionDiagnosticOutput.PlotKind).ToArray()
        If plots.Length = 0 Then Return
        Dim rows = document.Artifacts.OfType(Of OutputTableArtifact)().SingleOrDefault(
            Function(table) table.Id = RegressionDiagnosticOutput.TableId)
        If rows Is Nothing OrElse rows.Model.TitleRows <> 0 OrElse rows.Model.HeaderTopRows <> 1 OrElse rows.Model.FooterRows <> 0 OrElse
           rows.RowCount < 2 OrElse rows.ColumnCount < 4 Then Throw Invalid("Regression plots require their fitted-observation table.")
        Dim values = rows.Model.Values
        Dim headers = Enumerable.Range(0, rows.ColumnCount).Select(Function(i) TryCast(values(0, i), String)).ToArray()
        If Not headers.Take(3).SequenceEqual({"Source row", "Selected row", "Fit position"}) OrElse
           headers.Any(Function(header) String.IsNullOrEmpty(header)) OrElse headers.Distinct(StringComparer.Ordinal).Count() <> headers.Length Then
            Throw Invalid("Invalid fitted-observation table headings.")
        End If
        Dim indexed As New Dictionary(Of Integer, Integer)
        Dim previous As Integer = 0
        For i As Integer = 1 To rows.RowCount - 1
            If Not TypeOf values(i, 0) Is Integer OrElse Not TypeOf values(i, 1) Is Integer OrElse
               Not TypeOf values(i, 2) Is Integer OrElse CInt(values(i, 1)) <= previous OrElse
               CInt(values(i, 0)) <= 0 OrElse CInt(values(i, 2)) <= 0 OrElse CInt(values(i, 2)) >= rows.RowCount Then
                Throw Invalid("Invalid fitted-observation row identity.")
            End If
            previous = CInt(values(i, 1))
            indexed.Add(CInt(values(i, 2)) - 1, i)
        Next
        For Each artifact In plots
            Dim plot = artifact.Data.ScatterGeometry
            If Not plot.Available Then Continue For
            Dim xName = RegressionDiagnosticOutput.FittedHeader
            Dim yName = RegressionDiagnosticOutput.ObservedHeader
            Select Case plot.Key
                Case "regression-influence"
                    xName = RegressionDiagnosticOutput.LeverageHeader
                    yName = RegressionDiagnosticOutput.InfluenceHeader
                Case "regression-residual-fitted"
                    yName = RegressionDiagnosticOutput.ResidualHeader
                Case "regression-weighted-residual-fitted"
                    yName = RegressionDiagnosticOutput.WeightedResidualHeader
                Case "regression-probability"
                    xName = "Source row"
                    If plot.YMinimum <> 0 OrElse plot.YMaximum <> 1 Then Throw Invalid("Invalid probability axis.")
            End Select
            Dim xcol = Array.IndexOf(headers, xName), sourceIndex = 0
            Dim dataSeries = plot.Series.Where(Function(item) item.Markers).ToArray()
            If xcol < 0 OrElse dataSeries.Length = 0 OrElse
               (plot.Key <> "regression-probability" AndAlso dataSeries.Length <> 1) Then Throw Invalid("Invalid regression axes or series.")
            Dim yColumns = If(plot.Key = "regression-probability",
                Enumerable.Range(0, headers.Length).Where(Function(i) headers(i).StartsWith(RegressionDiagnosticOutput.ProbabilityPrefix,
                    StringComparison.Ordinal)).ToArray(), {Array.IndexOf(headers, yName)})
            Dim groupIndex = 0
            For Each ycol In yColumns
                If ycol < 0 Then Throw Invalid("Missing designated regression value column.")
                Dim indices = Enumerable.Range(1, rows.RowCount - 1).Where(
                    Function(i) IsRegressionPlotNumber(values(i, xcol)) AndAlso IsRegressionPlotNumber(values(i, ycol))).ToArray()
                If indices.Length = 0 Then Continue For
                If groupIndex >= dataSeries.Length Then Throw Invalid("Missing admissible regression series.")
                Dim series = dataSeries(groupIndex)
                Dim expectedName = If(plot.Key = "regression-probability",
                    headers(ycol).Substring(RegressionDiagnosticOutput.ProbabilityPrefix.Length), yName)
                Dim xs = series.XValues, ys = series.YValues
                If xs.Length <> indices.Length OrElse series.Name <> expectedName Then Throw Invalid("Unexpected regression series or omission.")
                For i As Integer = 0 To indices.Length - 1
                    Dim row = indices(i), source As UnivariateObservationSource
                    If sourceIndex >= artifact.Data.Sources.Count Then Throw Invalid("Incomplete regression point map.")
                    source = artifact.Data.Sources(sourceIndex)
                    sourceIndex += 1
                    Dim physical = If(source.WorksheetRow > 0, source.WorksheetRow, source.SelectedRow)
                    Dim matched As Integer
                    If source.GroupIndex <> groupIndex OrElse Not indexed.TryGetValue(source.ObservationIndex, matched) OrElse matched <> row OrElse
                       Not Equals(values(row, 0), physical) OrElse Not Equals(values(row, 1), source.SelectedRow) OrElse
                       xs(i) <> CDbl(values(row, xcol)) OrElse ys(i) <> CDbl(values(row, ycol)) Then
                        Throw Invalid("Plotted regression values do not match their source row.")
                    End If
                Next
                groupIndex += 1
            Next
            If groupIndex <> dataSeries.Length OrElse sourceIndex <> artifact.Data.Sources.Count Then
                Throw Invalid("Unexpected observations in regression plot.")
            End If
        Next
    End Sub

    Private Shared Function IsRegressionPlotNumber(value As Object) As Boolean
        Return (TypeOf value Is Double OrElse TypeOf value Is Integer) AndAlso RegressionRequestPolicy.Finite(CDbl(value))
    End Function
End Class
