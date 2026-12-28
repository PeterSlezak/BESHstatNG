Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class PcaOfficeWorkflowTests
    Private Const Tolerance As Double = 0.0000000001R

    <TestMethod>
    Public Sub FilteredNonA1SelectionKeepsOriginalRowsDuplicateHeadersAndLiteralLabels()
        Dim input = Source()
        Dim options = AnalysisOptions()
        Dim result = PcaApplicationService.Run(input, options)
        Assert.AreEqual("Échantillons", result.Source.WorksheetName)
        Assert.AreEqual("G12:J18", result.Source.SourceAddress)
        CollectionAssert.AreEqual({13, 14, 16, 17, 18}, result.Rows.Select(Function(row) row.WorksheetRow).ToArray())
        CollectionAssert.AreEqual({2, 3, 5, 6, 7}, result.Rows.Select(Function(row) row.SelectedRow).ToArray())
        CollectionAssert.AreEqual({7, 9}, result.Variables.Select(Function(column) column.WorksheetColumn).ToArray())
        CollectionAssert.AreEqual({" Δ tlak ", " Δ tlak "}, result.Variables.Select(Function(column) column.Name).ToArray())
        Dim inputIssue = result.Validation.Issues.Single()
        Assert.AreEqual("pca.row-excluded", inputIssue.Code)
        Assert.AreEqual(15, inputIssue.WorksheetRow)
        Assert.AreEqual(9, inputIssue.WorksheetColumn)
        Assert.AreEqual("987", result.Source.Cell(2, 2).NativeErrorCode)

        Dim scores = Table(result.Output, PcaReport.ScoreTableId).Model.Values
        Dim loading = Table(result.Output, PcaReport.LoadingTableId).Model.Values
        Assert.AreEqual("Scores (reduced data)", CStr(scores(0, 0)))
        Assert.AreEqual("Selected loadings (eigenvector coefficients)", CStr(loading(0, 0)))
        Assert.AreEqual("=prvý", CStr(scores(2, 2)))
        Assert.AreEqual(16, CInt(scores(4, 1)))
        Assert.AreEqual(0.0R, CDbl(scores(4, 5)))
        Assert.AreEqual(0.0R, CDbl(scores(4, 6)))
        Assert.AreEqual(" Δ tlak ", CStr(loading(2, 2)))
        Assert.AreEqual(" Δ tlak ", CStr(loading(3, 2)))
        For row = 0 To result.Rows.Count - 1
            For k = 0 To result.Fit.RetainedCount - 1
                Assert.AreEqual(result.Fit.Score(row, k), CDbl(scores(row + 2, 5 + k)), Tolerance)
            Next
        Next
        For variable = 0 To result.Variables.Count - 1
            For k = 0 To result.Fit.RetainedCount - 1
                Assert.AreEqual(result.Fit.Coefficient(variable, k), CDbl(loading(variable + 2, 3 + k)), Tolerance)
            Next
        Next
        Dim notes = Table(result.Output, "pca-source-notes").Model.Values
        Assert.AreEqual("#N/A", CStr(notes(2, 4)))
        Assert.AreEqual("987", CStr(notes(2, 5)))
    End Sub

    <TestMethod>
    Public Sub PreparedChartsKeepGroupingCoordinatesAndARealZeroPointWhenAxesChange()
        Dim result = PcaApplicationService.Run(Source(), AnalysisOptions())
        Dim original = Plot(result.Output, PcaReport.ScorePlotId)
        Assert.AreEqual(ChartAvailability.Available, original.Availability)
        Assert.AreEqual(3, original.Series.Count)
        Assert.AreEqual(3, original.Legend.Count)
        Assert.AreEqual("1", original.Legend(0).Text)
        Assert.AreEqual("1", original.Legend(1).Text)
        Assert.AreNotEqual(original.Legend(0).Key, original.Legend(1).Key)
        For Each series In original.Series
            Assert.AreEqual(ChartConnection.Disconnected, series.Connection)
        Next
        Dim originalPoints = original.Series.SelectMany(Function(series) series.Points).ToDictionary(Function(point) point.ObservationKey)
        Dim zero = originalPoints("row-5")
        Assert.AreEqual(16, zero.SourceRow.Value)
        Assert.AreEqual(0.0R, zero.X.Value)
        Assert.AreEqual(0.0R, zero.Y.Value)
        StringAssert.Contains(zero.Label, "Worksheet row 16")
        Assert.AreEqual(2, PcaReport.RetainedComponentCount(result.Output))

        Dim reprojection = PcaReport.ReprojectPlots(result.Output, 2, 1)
        Assert.AreSame(Table(result.Output, PcaReport.ScoreTableId), Table(reprojection, PcaReport.ScoreTableId))
        Dim rotated = Plot(reprojection, PcaReport.ScorePlotId)
        Assert.AreEqual(original.XAxis.Title, rotated.YAxis.Title)
        Assert.AreEqual(original.YAxis.Title, rotated.XAxis.Title)
        For Each point In rotated.Series.SelectMany(Function(series) series.Points)
            Dim expected = originalPoints(point.ObservationKey)
            Assert.AreEqual(expected.SourceRow, point.SourceRow)
            Assert.AreEqual(expected.X, point.Y)
            Assert.AreEqual(expected.Y, point.X)
        Next
        Dim loadings = Plot(reprojection, PcaReport.LoadingPlotId)
        Assert.AreEqual(-1.0R, loadings.XAxis.Minimum.Value)
        Assert.AreEqual(1.0R, loadings.YAxis.Maximum.Value)
        Assert.AreEqual("column-1", loadings.Series(0).Points(0).ObservationKey)
        Assert.AreEqual("column-3", loadings.Series(0).Points(1).ObservationKey)
        StringAssert.Contains(loadings.Series(0).Points(1).Label, "Worksheet column I")
        Assert.AreEqual(result.Fit.Coefficient(1, 1), loadings.Series(0).Points(1).X.Value)
        Assert.AreEqual(result.Fit.Coefficient(1, 0), loadings.Series(0).Points(1).Y.Value)
        Assert.AreEqual(PcaReport.ScoreTableId, rotated.Dependencies(0).TableId)
        Assert.AreEqual(PcaReport.LoadingTableId, loadings.Dependencies(0).TableId)
        Dim scree = Plot(reprojection, PcaReport.ScreePlotId)
        Assert.AreEqual(1.0R, scree.Series(0).Points(0).X.Value)
        Assert.AreEqual(2.0R, scree.Series(0).Points(1).X.Value)
        Assert.AreEqual(result.Fit.ExplainedPercent(1), scree.Series(0).Points(1).Y.Value)
    End Sub

    <TestMethod>
    Public Sub OneRetainedComponentKeepsTheSpectrumAndTablesWithSpecificPlotRefusal()
        Dim options = AnalysisOptions()
        options.FixedCount = 1
        Dim result = PcaApplicationService.Run(Source(), options)
        Assert.AreEqual(1, PcaReport.RetainedComponentCount(result.Output))
        Assert.AreEqual(6, Table(result.Output, PcaReport.ScoreTableId).ColumnCount)
        Dim scores = Plot(result.Output, PcaReport.ScorePlotId)
        Assert.AreEqual(ChartAvailability.ScientificUnavailable, scores.Availability)
        StringAssert.Contains(scores.Diagnostic, "two different retained components")
        Assert.AreEqual(0, scores.Series.Count)
        Assert.AreEqual(ChartAvailability.ScientificUnavailable, Plot(result.Output, PcaReport.LoadingPlotId).Availability)
        Assert.AreEqual(ChartAvailability.Available, Plot(result.Output, PcaReport.ScreePlotId).Availability)
    End Sub

    <TestMethod>
    Public Sub DistinctColumnRolesAreRequiredAndModelKnobsAreValidatedBeforeFit()
        Dim invalid = AnalysisOptions()
        invalid.LabelColumnIndex = invalid.GroupColumnIndex
        Assert.AreEqual("pca.roles", PcaApplicationService.Validate(Source(), invalid).Issues.Single().Code)
        invalid = AnalysisOptions()
        invalid.NumericColumnIndices = {0, 1, 2}
        Assert.AreEqual("pca.variables", PcaApplicationService.Validate(Source(), invalid).Issues.Single().Code)
        invalid = AnalysisOptions()
        invalid.Retention = MultivariatePcaRetention.Variance
        invalid.VariancePercent = Double.NaN
        Assert.AreEqual("pca.variance-percent", PcaApplicationService.Validate(Source(), invalid).Issues.Single().Code)
        invalid = AnalysisOptions()
        invalid.FixedCount = 0
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PcaApplicationService.Run(Source(), invalid))
        Dim input = Source()
        input.Rows(0)(0) = SpreadsheetCellValue.NumberCell(1.0R)
        Assert.AreEqual("header.invalid", PcaApplicationService.Validate(input, AnalysisOptions()).Issues.Single().Code)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() PcaApplicationService.Run(Source(), AnalysisOptions(), New CancellationToken(True)))
    End Sub

    <TestMethod>
    Public Sub NoHeaderAndUserSpecifiedVariableOrderKeepWorksheetCoordinates()
        Dim input = Source()
        input.Address = "G13:J18"
        input.StartRow = 13
        input.RowCount -= 1
        input.Rows.RemoveAt(0)
        Dim options = AnalysisOptions()
        options.Header = SpreadsheetHeaderMode.None
        Dim order = {2, 0}
        options.NumericColumnIndices = order
        order(0) = 1
        options.IncludePlots = False
        Dim result = PcaApplicationService.Run(input, options)
        CollectionAssert.AreEqual({9, 7}, result.Variables.Select(Function(column) column.WorksheetColumn).ToArray())
        CollectionAssert.AreEqual({"Column 3", "Column 1"}, result.Variables.Select(Function(column) column.Name).ToArray())
        CollectionAssert.AreEqual({1, 2, 4, 5, 6}, result.Rows.Select(Function(row) row.SelectedRow).ToArray())
        Assert.AreEqual(10.0R, result.Fit.Means(0), Tolerance)
        Assert.AreEqual(5.0R, result.Fit.Means(1), Tolerance)
        Assert.IsFalse(result.Output.Artifacts.OfType(Of OutputPlotArtifact)().Any())
    End Sub

    <TestMethod>
    Public Sub A1CoordinatesAreVerifiedBeforeFilteringAndCanSupplyAnOlderSnapshotOrigin()
        Dim input = Source()
        input.StartRow = 1
        Assert.AreEqual("pca.source", PcaApplicationService.Validate(input, AnalysisOptions()).Issues.Single().Code)

        input.StartRow = 0
        input.StartColumn = 0
        Dim result = PcaApplicationService.Run(input, AnalysisOptions())
        Assert.AreEqual(13, result.Rows(0).WorksheetRow)
        Assert.AreEqual(7, result.Variables(0).WorksheetColumn)
        Assert.AreEqual(0, input.StartRow)
        Assert.AreEqual(0, input.StartColumn)
    End Sub

    <TestMethod>
    Public Sub NativeProjectionKeepsConstantPositionsAndOnlyMarksUndefinedStandardization()
        Dim raw(,) As Object = {{0.1R, 1.0R, 4.0R}, {0.1R, 2.0R, 4.0R}, {0.1R, 3.0R, 4.0R}}
        Dim names = {"Constant A", "X", "Constant B"}
        Dim ids = {12, 14, 17}
        Dim intent As New MultivariateInputIntent(MultivariateAnalysisKind.PCA, 3, 3, names, ids,
                                                   Nothing, Nothing, {"source-A", "source-X", "source-B"})
        Dim options As New MultivariatePcaOptions(False, False, True, False, 1D, 3D, 80D)
        Dim model As New Global.BESHStatNG.Core.Multivariate.PCA()
        model.dataInputs(New Double(,) {{0.1, 1, 4}, {0.1, 2, 4}, {0.1, 3, 4}}, ids, names, options.Label)
        options.Configure(model, 50, 0.000001R)
        model.Calculate(options.CoreRetention, options.Value)

        Dim projection = MultivariateComponentProjectionPolicy.Pca(intent, model, options, raw)
        Dim standardized As Object(,) = Nothing
        MultivariateComponentProjectionPolicy.VisitPca(projection, raw, model,
            Sub(section, payload, tall)
                Select Case section.Role
                    Case MultivariateSectionRole.OriginalData
                        Assert.AreSame(raw, payload)
                    Case MultivariateSectionRole.StandardizedData
                        Assert.AreEqual(2, section.StartRow)
                        Assert.AreEqual(5, section.StartColumn)
                        standardized = DirectCast(payload, Object(,))
                    Case MultivariateSectionRole.ReducedScores
                        Assert.AreSame(model.ReducedDataset, payload)
                End Select
            End Sub)

        Assert.IsNotNull(standardized)
        Assert.AreEqual(3, standardized.GetLength(0))
        Assert.AreEqual(3, standardized.GetLength(1))
        For row = 0 To 2
            Assert.AreEqual("N/A", CStr(standardized(row, 0)))
            Assert.AreEqual(CDbl(row - 1), DirectCast(standardized(row, 1), Double), Tolerance)
            Assert.AreEqual("N/A", CStr(standardized(row, 2)))
        Next
        CollectionAssert.AreEqual(ids, projection.Input.SourceRowIds)
        CollectionAssert.AreEqual(names, projection.Input.VariableNames)
        Assert.AreEqual(3, model.NoExtractComponents)
        Assert.AreEqual(1, model.PlotComponentCount)
        Dim unsupported = Assert.ThrowsException(Of NotSupportedException)(Function() ComponentPlotSnapshot.Capture(model, projection))
        StringAssert.Contains(unsupported.Message, "unresolved retained directions")

        Dim one = New MultivariatePcaOptions(False, False, True, False, 1D, 1D, 80D)
        model.Calculate(one.CoreRetention, one.Value)
        Dim screeOnly = ComponentPlotSnapshot.Capture(model, MultivariateComponentProjectionPolicy.Pca(intent, model, one, raw))
        Dim restored = PortableOutputCodec.ReadComponents(PortableOutputCodec.WriteComponents(screeOnly))
        Assert.AreEqual(3, restored.Eigenvalues.Length)
        Assert.AreEqual(MultivariatePlotKind.Scree, restored.Views.Single(Function(view) view.Available).Binding.Request.Kind)
    End Sub

    Private Shared Function AnalysisOptions() As PcaAnalysisOptions
        Return New PcaAnalysisOptions With {.Retention = MultivariatePcaRetention.Fixed, .FixedCount = 2,
            .LabelColumnIndex = 1, .GroupColumnIndex = 3}
    End Function

    Private Shared Function Source() As SpreadsheetRangeData
        Dim input As New SpreadsheetRangeData With {.WorkbookId = "book-123", .WorkbookName = "Example.xlsx", .WorksheetId = "sheet-9",
            .WorksheetName = "Échantillons", .Address = "G12:J18", .StartColumn = 7, .StartRow = 12, .RowCount = 7, .ColumnCount = 4}
        input.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell(" Δ tlak "), SpreadsheetCellValue.TextCell("ID"),
            SpreadsheetCellValue.TextCell(" Δ tlak "), SpreadsheetCellValue.TextCell("Group")})
        AddSource(input, 1, "=prvý", SpreadsheetCellValue.NumberCell(9), SpreadsheetCellValue.NumberCell(1))
        AddSource(input, 3, "druhý", SpreadsheetCellValue.NumberCell(8), SpreadsheetCellValue.TextCell("1"))
        AddSource(input, 99, "vylúčený", New SpreadsheetCellValue With {.Kind = SpreadsheetCellKind.CellError, .TextValue = "#N/A", .NativeErrorCode = "987"}, SpreadsheetCellValue.TextCell("1"))
        AddSource(input, 5, "nula", SpreadsheetCellValue.NumberCell(10), SpreadsheetCellValue.BlankCell())
        AddSource(input, 7, "druhý", SpreadsheetCellValue.NumberCell(12), SpreadsheetCellValue.TextCell("1"))
        AddSource(input, 9, "piaty", SpreadsheetCellValue.NumberCell(11), SpreadsheetCellValue.NumberCell(1))
        Return input
    End Function

    Private Shared Sub AddSource(input As SpreadsheetRangeData, first As Double, label As String, last As SpreadsheetCellValue, group As SpreadsheetCellValue)
        input.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(first), SpreadsheetCellValue.TextCell(label), last, group})
    End Sub

    Private Shared Function Table(output As OutputDocument, id As String) As OutputTableArtifact
        Return output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(artifact) artifact.Id = id)
    End Function

    Private Shared Function Plot(output As OutputDocument, id As String) As ChartDescription
        Dim artifact = output.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(item) item.Id = id)
        Return ChartDocumentProjection.Capture("pca-test", {artifact}).Charts.Single()
    End Function
End Class
