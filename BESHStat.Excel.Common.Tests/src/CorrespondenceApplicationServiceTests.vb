Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class CorrespondenceApplicationServiceTests

    <DataTestMethod>
    <DataRow(False, False)>
    <DataRow(True, True)>
    <DataRow(True, False)>
    <DataRow(False, True)>
    Public Sub CaOwnerCountsPreserveInputAndChartAxes(headers As Boolean, labels As Boolean)
        Dim counts As Integer(,) = {{4, 2, 3, 2}, {4, 3, 7, 4}, {25, 10, 12, 4}, {18, 24, 33, 13}, {10, 6, 7, 2}}
        Dim firstRow = If(headers, 1, 0), firstColumn = If(labels, 1, 0)
        Dim cells(5 + firstRow - 1, 4 + firstColumn - 1) As Object
        For row = 0 To counts.GetUpperBound(0)
            If labels Then cells(row + firstRow, 0) = If(row = 2, "Žltý", "duplicate")
            For column = 0 To counts.GetUpperBound(1)
                cells(row + firstRow, column + firstColumn) = counts(row, column)
            Next
        Next
        If headers Then
            For column = 0 To counts.GetUpperBound(1)
                cells(0, firstColumn + column) = If(column = 3, "Last", "same")
            Next
        End If
        Dim input = Source(cells, startRow:=22, startColumn:=4)
        Dim options As New CorrespondenceAnalysisOptions With {
            .Header = If(headers, SpreadsheetHeaderMode.Required, SpreadsheetHeaderMode.None), .RowLabels = labels}
        Dim result = CorrespondenceApplicationService.Run(input, options)
        Dim spectrum = Table(result.Output, "ca-spectrum")
        Dim fit = result.Fit
        Assert.AreEqual(0.07475910588575571R, fit.Eigenvalues(0), 0.000000000001R)
        Assert.AreEqual(0.010017180512228774R, fit.Eigenvalues(1), 0.000000000001R)
        Assert.AreEqual(0.000413574079856225R, fit.Eigenvalues(2), 0.000000000001R)
        Assert.AreEqual(16.441643072223254R, CDbl(Summary(result.Output, "ca", "Pearson chi-square")), 0.000000001R)
        Assert.AreEqual(193L, Summary(result.Output, "ca", "Grand total"))
        Assert.AreEqual(22 + firstRow, Table(result.Output, "ca-row-source").Values(2, 2))
        Assert.AreEqual(4 + firstColumn, Table(result.Output, "ca-column-source").Values(2, 2))
        Assert.AreEqual(If(headers, "same", "Col 1"), fit.ColumNames(0))
        Assert.AreEqual(If(labels, "duplicate", "Row 1"), fit.rowNames(0))
        Assert.AreEqual(4, Table(result.Output, "ca-counts").Values(2, 1))
        Assert.AreEqual(7, Table(result.Output, "ca-counts").Values(6, 3))

        Dim map = Chart(result.Output, "ca-map")
        CollectionAssert.AreEqual({"columns", "rows", "y-zero", "x-zero"}, map.Series.Select(Function(series) series.Id).ToArray())
        Assert.AreEqual(MultivariateChartPresentation.CorrespondenceCaption(CDbl(spectrum.Values(2, 2)), 1), map.XAxis.Title)
        Assert.AreEqual(MultivariateChartPresentation.CorrespondenceCaption(CDbl(spectrum.Values(3, 2)), 2), map.YAxis.Title)
        Assert.AreNotEqual(MultivariateChartPresentation.CorrespondenceCaption(CDbl(spectrum.Values(3, 3)), 2), map.YAxis.Title)
        CollectionAssert.AreEqual(fit.ColFactors(0), map.Series(0).Points.Select(Function(point) point.X.Value).ToArray())
        CollectionAssert.AreEqual(fit.ColFactors(1), map.Series(0).Points.Select(Function(point) point.Y.Value).ToArray())
        CollectionAssert.AreEqual(fit.RowFactors(0), map.Series(1).Points.Select(Function(point) point.X.Value).ToArray())
        CollectionAssert.AreEqual(fit.RowFactors(1), map.Series(1).Points.Select(Function(point) point.Y.Value).ToArray())
        Assert.AreEqual("column-" & (1 + firstColumn).ToString(), map.Series(0).Points(0).ObservationKey)
        Assert.AreEqual(CType(22 + firstRow, Integer?), map.Series(1).Points(0).SourceRow)
        Assert.AreEqual("=Žltý O'Brien.xlsx", Summary(result.Output, "ca", "Source workbook"))
        Assert.AreEqual(input.Address, Summary(result.Output, "ca", "Source range"))
    End Sub

    <DataTestMethod>
    <DataRow(0, "ca.count-missing")>
    <DataRow(1, "ca.count-type")>
    <DataRow(2, "ca.count-error")>
    <DataRow(3, "ca.count-range")>
    <DataRow(4, "ca.count-range")>
    <DataRow(5, "ca.count-range")>
    <DataRow(6, "cell.invalid-value")>
    <DataRow(7, "cell.invalid-value")>
    <DataRow(8, "ca.count-type")>
    Public Sub CaRejectsInvalidCountCellsAtPhysicalCoordinate(example As Integer, code As String)
        Dim input = Source({{1, 2}, {3, 4}}, 12, 7)
        Dim invalid = {SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.TextCell("7"),
            SpreadsheetCellValue.ErrorCell("#N/A", "native-na"), SpreadsheetCellValue.NumberCell(-1),
            SpreadsheetCellValue.NumberCell(1.5R), SpreadsheetCellValue.NumberCell(CDbl(Integer.MaxValue) + 1),
            SpreadsheetCellValue.NumberCell(Double.NaN), SpreadsheetCellValue.NumberCell(Double.PositiveInfinity),
            SpreadsheetCellValue.BooleanCell(True)}
        input.Rows(1)(0) = invalid(example)
        Dim validation = CorrespondenceApplicationService.Validate(input, Nothing)
        Assert.IsTrue(validation.HasErrors)
        Dim issue = validation.Issues.Single()
        Assert.AreEqual(code, issue.Code)
        Assert.AreEqual(13, issue.WorksheetRow)
        Assert.AreEqual(7, issue.WorksheetColumn)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() CorrespondenceApplicationService.Run(input, Nothing))
    End Sub

    <DataTestMethod>
    <DataRow(0, "ca.zero-total")>
    <DataRow(1, "ca.zero-row")>
    <DataRow(2, "ca.zero-column")>
    Public Sub CaDistinguishesZeroTotalAndMargins(example As Integer, code As String)
        Dim data = If(example = 0, New Object(,) {{0, 0}, {0, 0}},
            If(example = 1, New Object(,) {{0, 0}, {1, 2}}, New Object(,) {{0, 2}, {0, 3}}))
        Dim validation = CorrespondenceApplicationService.Validate(Source(data), Nothing)
        Assert.AreEqual(code, validation.Issues.Single().Code)
    End Sub

    <TestMethod>
    Public Sub CaLargeValidCountsPreserveExactMarginalProductsBeyondInt64()
        Dim maximum = Integer.MaxValue
        Dim input = Source({{maximum, 3}, {5, maximum}})
        Dim result = CorrespondenceApplicationService.Run(input, Nothing)
        Assert.AreEqual(4294967302L, Summary(result.Output, "ca", "Grand total"))
        Dim expected = ((CDbl(maximum) ^ 2 - 15.0R) / ((CDbl(maximum) + 3.0R) * (CDbl(maximum) + 5.0R))) ^ 2
        Assert.AreEqual(expected, result.Fit.Eigenvalues(0), 0.000000000001R)
        Assert.AreEqual(ChartAvailability.Available, Chart(result.Output, "ca-row-contribution-1").Availability)
    End Sub

    <TestMethod>
    Public Sub MissingCellRowIsReportedEvenWhenSourceCoordinatesNeedBackfill()
        Dim input = Source({{1, 2}, {3, 4}}, 12, 7)
        input.Rows(1) = Nothing
        Dim validation = CorrespondenceApplicationService.Validate(input, Nothing)
        Assert.AreEqual("range.not-rectangular", validation.Issues.Single().Code)
    End Sub

    <TestMethod>
    Public Sub CaRankAndExactIndependenceKeepTheAppropriateTablesAndPlots()
        Dim one = CorrespondenceApplicationService.Run(Source({{0, 3, 7}, {4, 8, 2}}), Nothing)
        Assert.AreEqual(1, one.Fit.FactorCount)
        Assert.AreEqual(ChartAvailability.Available, Chart(one.Output, "ca-row-contribution-1").Availability)
        Assert.AreEqual(ChartAvailability.Available, Chart(one.Output, "ca-column-contribution-1").Availability)
        StringAssert.Contains(Chart(one.Output, "ca-column-contribution-2").Diagnostic, "stored axes")
        Assert.AreEqual(ChartAvailability.ScientificUnavailable, Chart(one.Output, "ca-map").Availability)

        Dim independent = CorrespondenceApplicationService.Run(Source({{5, 15, 30}, {7, 21, 42}, {11, 33, 66}}), Nothing)
        Assert.AreEqual(0.0R, independent.Fit.Eigenvalues.Sum())
        Assert.AreEqual("Unavailable", Table(independent.Output, "ca-row-profile").Values(2, 1))
        Assert.AreEqual("Unavailable", Table(independent.Output, "ca-spectrum").Values(2, 2))
        Assert.IsTrue(independent.Output.Artifacts.OfType(Of OutputPlotArtifact)().All(Function(plot) Not plot.Data.Available))

        Dim deficient = CorrespondenceApplicationService.Run(Source({{2, 3, 4}, {3, 4, 5}, {4, 5, 6}}), Nothing)
        Assert.AreEqual(2, deficient.Fit.FactorCount)
        Assert.AreEqual(1, Summary(deficient.Output, "ca", "Resolved axes"))
        Assert.AreEqual(ChartAvailability.Available, Chart(deficient.Output, "ca-column-contribution-1").Availability)
        StringAssert.Contains(Chart(deficient.Output, "ca-map").Diagnostic, "resolved axes")
    End Sub

    <TestMethod>
    Public Sub CaTiedAxesKeepPairedPrincipalCoordinatesAndReconstructResiduals()
        Dim result = CorrespondenceApplicationService.Run(Source({{5, 1, 1}, {1, 5, 1}, {1, 1, 5}}), Nothing)
        Dim fit = result.Fit
        Dim rows = {fit.RowFactors(0), fit.RowFactors(1)}
        Dim columns = {fit.ColFactors(0), fit.ColFactors(1)}
        For axis = 0 To 1
            Assert.AreEqual(16.0R / 49.0R, fit.Eigenvalues(axis), 0.000000000001R)
            Assert.AreEqual(0.0R, Enumerable.Range(0, 3).Sum(Function(index) fit.RowMass(index) * rows(axis)(index)), 0.000000000001R)
            Assert.AreEqual(0.0R, Enumerable.Range(0, 3).Sum(Function(index) fit.ColMass(index) * columns(axis)(index)), 0.000000000001R)
        Next
        For row = 0 To 2
            For column = 0 To 2
                Dim reconstructed As Double = 0.0R
                For axis = 0 To 1
                    reconstructed += rows(axis)(row) * columns(axis)(column) *
                        Math.Sqrt(fit.RowMass(row) * fit.ColMass(column) / fit.Eigenvalues(axis))
                Next
                Assert.AreEqual(If(row = column, 8.0R / 21.0R, -4.0R / 21.0R), reconstructed, 0.000000000001R)
            Next
        Next
        Assert.AreEqual(ChartAvailability.Available, Chart(result.Output, "ca-map").Availability)
    End Sub

    <TestMethod>
    Public Sub McaPreservesTheIndicatorAndBurtWithDuplicateHeadersAndOffsets()
        Dim input = Source({{"var", "var"}, {"No", "No"}, {"No", "No"}, {"No", "Yes"},
                            {"Yes", "No"}, {"Yes", "Yes"}, {"Yes", "Yes"}}, 28, 8)
        Dim options As New CorrespondenceAnalysisOptions With {.Multiple = True, .Header = SpreadsheetHeaderMode.Required}
        Dim result = CorrespondenceApplicationService.Run(input, options)
        Dim fit = result.Fit, design = fit.DesignMatrix, burt = fit.BurtTable
        CollectionAssert.AreEqual({0, 0, 1, 1}, fit.CategoryVariableIndices())
        CollectionAssert.AreEqual({"No", "Yes", "No", "Yes"}, fit.ColumNames)
        CollectionAssert.AreEqual(New Integer(,) {{3, 0, 2, 1}, {0, 3, 1, 2}, {2, 1, 3, 0}, {1, 2, 0, 3}}, burt)
        For row = 0 To 5
            Assert.AreEqual(1, design(row, 0) + design(row, 1))
            Assert.AreEqual(1, design(row, 2) + design(row, 3))
        Next
        For leftColumn As Integer = 0 To 3
            For rightColumn As Integer = 0 To 3
                Dim expected As Integer = 0
                For row = 0 To 5
                    expected += design(row, leftColumn) * design(row, rightColumn)
                Next
                Assert.AreEqual(expected, burt(leftColumn, rightColumn))
            Next
        Next
        Assert.AreEqual(2.0R / 3.0R, fit.Eigenvalues(0), 0.000000000001R)
        Assert.AreEqual(1.0R / 3.0R, fit.Eigenvalues(1), 0.000000000001R)
        Assert.AreEqual(1.0R, fit.Eigenvalues.Sum(), 0.000000000001R)
        Assert.AreEqual(29, Table(result.Output, "mca-indicator").Values(3, 1))
        Dim items = result.Projection.Axis(MultivariateSemanticAxis.Categories).Items
        Assert.IsTrue(items.All(Function(item) item.State = MultivariateMappingState.Known))
        Assert.AreEqual("column-2", items(2).SourceKey)
        Assert.AreEqual(9, Table(result.Output, "mca-category-source").Values(4, 2))
        Dim map = Chart(result.Output, "mca-map")
        CollectionAssert.AreEqual({"columns", "y-zero", "x-zero"}, map.Series.Select(Function(line) line.Id).ToArray())
        CollectionAssert.AreEqual(fit.ColFactors(0), map.Series(0).Points.Select(Function(point) point.X.Value).ToArray())
        Assert.AreEqual(4, map.Series(0).Points.Select(Function(point) point.ObservationKey).Distinct().Count())
        Assert.AreEqual(map.Series(0).Points(0).Label, map.Series(0).Points(2).Label)
        Dim roundTrip = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(result.Output))
        Dim contribution = Chart(roundTrip, "mca-category-contribution-1")
        Assert.AreEqual(ChartKind.Categorical, contribution.Kind)
        CollectionAssert.AreEqual(fit.ColContribution(0), contribution.Series(0).Points.Select(Function(point) point.Y.Value).ToArray())
        CollectionAssert.AreEqual(map.Series(0).Points.Select(Function(point) point.ObservationKey).ToArray(),
                                  contribution.XAxis.Categories.Select(Function(label) label.Key).ToArray())
        Assert.AreEqual("mca-category-axis-1", contribution.Dependencies.Single().TableId)
    End Sub

    <TestMethod>
    Public Sub McaOneLevelVariableHasUndefinedRepresentationAtTheExactCenter()
        Dim input = Source({{"A", "B", "Constant"}, {"No", "No", "one"}, {"No", "No", "one"},
                            {"No", "Yes", "one"}, {"Yes", "No", "one"}, {"Yes", "Yes", "one"}, {"Yes", "Yes", "one"}})
        Dim options As New CorrespondenceAnalysisOptions With {.Multiple = True, .Header = SpreadsheetHeaderMode.Required}
        Dim result = CorrespondenceApplicationService.Run(input, options)
        Dim center = Array.IndexOf(result.Fit.ColumNames, "one")
        Assert.AreEqual(0.0R, result.Fit.ColDistance(center))
        Assert.AreEqual("Unavailable", Table(result.Output, "mca-category-profile").Values(center + 2, 2))
        Assert.AreEqual("Unavailable", Table(result.Output, "mca-category-axis-1").Values(center + 2, 3))
        Assert.AreEqual(ChartAvailability.Available, Chart(result.Output, "mca-map").Availability)
    End Sub

    <TestMethod>
    Public Sub McaNoHeadingsKeepsFirstObservationAndDocumentsExcludedWorksheetErrors()
        Dim input = Source({{" 01 ", " Á "}, {"01", "Á"}, {"1", "á"}, {"r", " "},
                            {"r", "Á"}, {"only", "á"}}, 41, 5, workbook:=" ")
        input.Rows(4)(1) = SpreadsheetCellValue.ErrorCell("#N/A", "native-na")
        Dim options As New CorrespondenceAnalysisOptions With {.Multiple = True}
        Dim result = CorrespondenceApplicationService.Run(input, options)
        Assert.AreEqual("Unavailable", Summary(result.Output, "mca", "Source workbook"))
        Assert.AreEqual("Data", Summary(result.Output, "mca", "Source worksheet"))
        Dim design = Table(result.Output, "mca-indicator")
        CollectionAssert.AreEqual({41, 42, 43, 46}, Enumerable.Range(3, 4).Select(Function(row) CInt(design.Values(row, 1))).ToArray())
        Dim categoryNames = result.Fit.ColumNames
        CollectionAssert.AreEquivalent({"01", "1", "only", "Á", "á"}, categoryNames)
        Dim notes = Table(result.Output, "mca-source-notes")
        Assert.AreEqual(44, notes.Values(2, 1))
        Assert.AreEqual(45, notes.Values(3, 1))
        Assert.AreEqual("native-na", notes.Values(3, 5))

        options.Header = SpreadsheetHeaderMode.Required
        Dim withoutFirst = CorrespondenceApplicationService.Run(input, options)
        Assert.AreEqual(42, Table(withoutFirst.Output, "mca-indicator").Values(3, 1))
    End Sub

    <TestMethod>
    Public Sub McaRejectsExcessBurtCapacityBeforeFittingAndHonorsCancellation()
        Dim raw(CorrespondenceApplicationService.MaximumFitColumns, 0) As Object
        For row = 0 To raw.GetUpperBound(0)
            raw(row, 0) = row.ToString()
        Next
        Dim input = Source(raw)
        Dim options As New CorrespondenceAnalysisOptions With {.Multiple = True}
        Dim result = CorrespondenceApplicationService.Validate(input, options)
        Assert.AreEqual("mca.capacity", result.Issues(0).Code)
        Using canceled As New CancellationTokenSource
            canceled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() CorrespondenceApplicationService.Run(input, options, canceled.Token))
        End Using
    End Sub

    <TestMethod>
    Public Sub CoreMcaCapacityRefusalAndCancellationReleasePartialBuffers()
        Dim model As New CA
        Dim raw As String(,) = {{" A ", "b"}, {"A", "c"}, {"A", "b"}}
        Dim names = {"First", "Second"}
        model.DataMultiple(raw, names, CancellationToken.None, 9, 9)
        CollectionAssert.AreEqual(New Integer() {3, 2, 1, 2, 2, 0, 1, 0, 1},
                                  model.BurtTable.Cast(Of Integer)().ToArray())
        Assert.ThrowsException(Of ArgumentException)(Sub() model.DataMultiple(raw, names, CancellationToken.None, 8, 9))
        Assert.IsNull(model.DesignMatrix)
        Assert.IsNull(model.BurtTable)
        Assert.ThrowsException(Of ArgumentException)(Sub() model.DataMultiple(raw, names, CancellationToken.None, 9, 8))
        Assert.IsNull(model.DesignMatrix)
        Assert.IsNull(model.BurtTable)
        Using canceled As New CancellationTokenSource
            canceled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() model.DataMultiple(raw, names, canceled.Token))
        End Using
        model.DataMultiple(raw, names, CancellationToken.None, 9, 9)
        CollectionAssert.AreEqual(New Integer() {1, 1, 0, 1, 0, 1, 1, 1, 0},
                                  model.DesignMatrix.Cast(Of Integer)().ToArray())
    End Sub

    <TestMethod>
    Public Sub PortableFitClearsOldResultsAndCanBeReusedAfterCancellation()
        Dim model As New CA
        model.data({{1, 2}, {3, 4}})
        model.CalculatePortable(CancellationToken.None)
        Assert.AreEqual(1, model.FactorCount)
        Using canceled As New CancellationTokenSource
            canceled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() model.CalculatePortable(canceled.Token))
        End Using
        Assert.AreEqual(0, model.FactorCount)
        Assert.IsNull(model.Eigenvalues)
        model.data({{1, 0}, {0, 4}})
        model.CalculatePortable(CancellationToken.None)
        Assert.AreEqual(1.0R, model.Eigenvalues(0), 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub ExactIndicatorBoundaryProvidesCompleteTypedReportAndProgress()
        Const observations As Integer = 2500
        Const categories As Integer = 200
        Dim data(observations - 1, 0) As Object
        For row = 0 To observations - 1
            data(row, 0) = "L" & (row Mod categories).ToString("000", Globalization.CultureInfo.InvariantCulture)
        Next
        Dim input = Source(data, 12, 2, workbook:="Review workbook.xlsx")
        Dim options As New CorrespondenceAnalysisOptions With {.Multiple = True, .Header = SpreadsheetHeaderMode.None}
        Dim progress As New List(Of Integer)
        Dim prepared = SharedAnalysisApplicationService.RunDocument(AnalysisIds.MultipleCorrespondenceAnalysis,
            input, options, CancellationToken.None, AddressOf progress.Add)
        Dim output = OutputDocument.FromPreparedAnalysis(prepared)

        Assert.AreEqual("Review workbook.xlsx", Summary(output, "mca", "Source workbook"))
        Assert.AreEqual("B12:B2511", Summary(output, "mca", "Source range"))
        Assert.AreEqual(observations, Summary(output, "mca", "Retained observations"))
        Assert.AreEqual(categories - 1, Summary(output, "mca", "Resolved axes"))
        Assert.AreEqual(CDbl(categories - 1), Summary(output, "mca", "Total inertia"))
        Dim indicator = Table(output, "mca-indicator")
        Assert.AreEqual(observations + 3, indicator.RowCount)
        Assert.AreEqual(categories + 3, indicator.ColumnCount)
        Assert.AreEqual(12, indicator.Values(3, 1))
        Assert.AreEqual("L000", indicator.Values(3, 2))
        Assert.AreEqual(1, indicator.Values(3, 3))
        Assert.AreEqual(0, indicator.Values(3, 4))
        Assert.AreEqual(2511, indicator.Values(indicator.RowCount - 1, 1))
        Assert.AreEqual("L099", indicator.Values(indicator.RowCount - 1, 2))
        Assert.AreEqual(1, indicator.Values(indicator.RowCount - 1, 102))
        Dim burt = Table(output, "mca-burt")
        Assert.AreEqual(13, burt.Values(3, 2))
        Assert.AreEqual(0, burt.Values(3, 3))
        Assert.AreEqual(12, burt.Values(103, 102))
        Dim spectrum = Table(output, "mca-spectrum")
        Assert.AreEqual(1.0R, spectrum.Values(2, 1))
        Assert.AreEqual(0.0R, spectrum.Values(spectrum.RowCount - 1, 1))

        Dim tables = output.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        Assert.AreEqual(categories, tables.Count(Function(table) table.Id.StartsWith("mca-category-axis-", StringComparison.Ordinal)))
        Assert.AreEqual("mca-category-axis-1", Chart(output, "mca-category-contribution-1").Dependencies.Single().TableId)
        Assert.AreEqual(100, progress.Last())
        For index = 1 To progress.Count - 1
            Assert.IsTrue(progress(index) > progress(index - 1))
        Next
        Dim cells = tables.Sum(Function(table) CLng(table.RowCount) * table.ColumnCount)
        Console.WriteLine($"Exact 2500x200 MCA report contains {tables.Length} tables, {cells} logical cells and {progress.Count} fit progress events.")
    End Sub

    <TestMethod>
    Public Sub OfficeRetainedIndicatorMatchesCompleteTypedReport()
        Dim raw(2499, 0) As Object
        For row = 0 To raw.GetUpperBound(0)
            raw(row, 0) = "L" & (row Mod 200).ToString("000", Globalization.CultureInfo.InvariantCulture)
        Next
        Dim input = Source(raw, startRow:=12, startColumn:=2)
        Dim settings As New CorrespondenceAnalysisOptions With {.Multiple = True, .IncludePlots = False}
        Dim progress As New List(Of Integer)
        Dim retained = CorrespondenceApplicationService.RetainOfficeReport(input, settings, CancellationToken.None, AddressOf progress.Add)
        Dim reference = CorrespondenceApplicationService.Run(input, settings)
        Dim actual = retained.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        Dim expected = reference.Output.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        Assert.AreEqual(206, actual.Length)
        Assert.AreEqual(834967L, actual.Sum(Function(table) CLng(table.RowCount) * table.ColumnCount))
        Assert.AreEqual(199, reference.Fit.ResolvedFactorCount)
        Assert.AreEqual(199.0, reference.Fit.Eigenvalues.Sum(), 0.00000000001)
        Assert.AreEqual(1.0, reference.Fit.ColMass.Sum(), 0.00000000000001)
        For index = 0 To actual.Length - 1
            Dim compact = actual(index)
            Dim table = expected(index)
            Assert.IsTrue(compact.IsCompact, compact.Id)
            Assert.AreEqual(table.Id, compact.Id)
            Assert.AreEqual(table.Caption, compact.Caption)
            Assert.AreEqual(table.RowCount, compact.RowCount, compact.Id)
            Assert.AreEqual(table.ColumnCount, compact.ColumnCount, compact.Id)
            Assert.AreEqual(table.TitleRows, compact.TitleRows, compact.Id)
            Assert.AreEqual(table.HeaderTopRows, compact.HeaderTopRows, compact.Id)
            Assert.AreEqual(table.HeaderLeftColumns, compact.HeaderLeftColumns, compact.Id)
            For row = 0 To table.RowCount - 1
                For column = 0 To table.ColumnCount - 1
                    Dim expectedValue = table.ValueAt(row, column)
                    Dim actualValue = compact.ValueAt(row, column)
                    Assert.AreEqual(expectedValue, actualValue, $"{table.Id}[{row},{column}]")
                    If TypeOf expectedValue Is Double Then
                        Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(expectedValue)), BitConverter.DoubleToInt64Bits(CDbl(actualValue)))
                    End If
                Next
            Next
        Next
        Assert.IsTrue(progress.Count > 10)
        Assert.IsTrue(progress.Zip(progress.Skip(1), Function(a, b) a < b).All(Function(increasing) increasing))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() actual(0).ValueAt(-1, 0))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() actual(0).ValueAt(0, actual(0).ColumnCount))
    End Sub

    <TestMethod>
    Public Sub OfficeCorrespondenceWindowsPreservePrefixLayoutAndChartDependencies()
        Dim raw(629, 139) As Object
        For row = 0 To raw.GetUpperBound(0)
            For column = 0 To raw.GetUpperBound(1)
                raw(row, column) = If((row Mod 6 + column) Mod 13 = 0, 0, (row Mod 6 + 1) * (column + 3) Mod 11 + 1)
            Next
        Next
        Dim input = Source(raw, startRow:=12, startColumn:=2)
        Dim report = CorrespondenceApplicationService.RetainOfficeReport(input, New CorrespondenceAnalysisOptions(), CancellationToken.None, Nothing)
        Dim target As New SpreadsheetOutputTarget With {.WorksheetName = "Output", .StartRow = 4, .StartColumn = 3}
        Dim fullLayout = OutputLayoutPlanner.Create(report, target)
        Dim first = WorksheetOutputPrefix.CreateCorrespondenceWindow(report, target, 320, 0)
        Dim repeated = WorksheetOutputPrefix.CreateCorrespondenceWindow(report, target, 320, 0)
        Assert.AreEqual(320L, first.Retained)
        Assert.AreEqual(320L, first.NextPosition)
        Assert.IsFalse(first.StagingLimited)
        Assert.AreEqual(first.FirstOmittedTable, repeated.FirstOmittedTable)
        Assert.AreEqual(first.FirstOmittedRow, repeated.FirstOmittedRow)
        Assert.AreEqual(first.FirstOmittedColumn, repeated.FirstOmittedColumn)
        Assert.AreEqual(first.Layout.UsedBounds.ToString(), repeated.Layout.UsedBounds.ToString())
        Assert.IsFalse(first.Covers(Chart(report, "ca-map").Dependencies(0)))
        Dim layout = fullLayout.Placements.Where(Function(item) TypeOf item.Artifact Is OutputTableArtifact).
            ToDictionary(Function(item) item.ArtifactId, StringComparer.Ordinal)
        Dim bounds As New List(Of OutputRectangle)
        Dim position As Long = 0
        Dim windowCount = 0
        Do
            Dim window = If(position = 0, first, WorksheetOutputPrefix.CreateCorrespondenceWindow(report, target, 250000, position))
            Assert.AreEqual(position, window.StartPosition)
            Assert.AreEqual(window.StartPosition + window.Retained, window.NextPosition)
            Assert.IsTrue(window.Retained > 0L)
            Assert.IsTrue(window.Retained <= OfficeOutputPlanAdapter.MaximumPreparedCells)
            For Each block In window.Layout.Placements
                Dim original = layout.Values.Single(Function(item) item.Bounds.Contains(block.Bounds))
                Dim table = DirectCast(block.Artifact, OutputTableArtifact)
                Dim source = DirectCast(original.Artifact, OutputTableArtifact)
                Dim row = block.Bounds.StartRow - original.Bounds.StartRow
                Dim column = block.Bounds.StartColumn - original.Bounds.StartColumn
                Assert.AreEqual(source.ValueAt(row, column), table.ValueAt(0, 0))
                Assert.AreEqual(source.ValueAt(row + table.RowCount - 1, column + table.ColumnCount - 1),
                                table.ValueAt(table.RowCount - 1, table.ColumnCount - 1))
                Assert.IsFalse(bounds.Any(Function(prior) prior.Intersects(block.Bounds)), block.ArtifactId)
                bounds.Add(block.Bounds)
            Next
            position = window.NextPosition
            windowCount += 1
        Loop While position < first.Requested
        Assert.IsTrue(windowCount > 2)
        Assert.AreEqual(first.Requested, bounds.Sum(Function(box) CLng(box.EndRow - box.StartRow + 1) * (box.EndColumn - box.StartColumn + 1)))

        Dim linkedChart = Chart(report, "ca-map")
        Dim bundle = WorksheetOutputPrefix.CreateCorrespondenceChartWindow(report, target, 100000, "ca-map")
        Assert.AreEqual(bundle.Retained, bundle.Requested)
        Assert.IsTrue(linkedChart.Dependencies.All(Function(item) bundle.Covers(item)))
        Dim cutBundle = WorksheetOutputPrefix.CreateCorrespondenceChartWindow(report, target, 320, "ca-map")
        Assert.IsTrue(linkedChart.Dependencies.Any(Function(item) Not cutBundle.Covers(item)))
        Using cancelled As New CancellationTokenSource
            cancelled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() WorksheetOutputPrefix.CreateCorrespondenceWindow(report, target, 320, 0, cancellation:=cancelled.Token))
        End Using
    End Sub

    Private Shared Function Source(data As Object(,), Optional startRow As Integer = 1, Optional startColumn As Integer = 1,
                                   Optional workbook As String = "=Žltý O'Brien.xlsx") As SpreadsheetRangeData
        Dim rows = data.GetLength(0), columns = data.GetLength(1)
        Dim address = SpreadsheetRangeAddress.ColumnLetters(startColumn) & startRow &
            ":" & SpreadsheetRangeAddress.ColumnLetters(startColumn + columns - 1) & (startRow + rows - 1)
        Dim result As New SpreadsheetRangeData With {.WorkbookId = "workbook-id", .WorkbookName = workbook, .WorksheetId = "data-id",
            .WorksheetName = "Data", .Address = address, .RowCount = rows, .ColumnCount = columns}
        For row = 0 To rows - 1
            Dim cells As New List(Of SpreadsheetCellValue)
            For column = 0 To columns - 1
                Dim value = data(row, column)
                If value Is Nothing Then
                    cells.Add(SpreadsheetCellValue.BlankCell())
                ElseIf TypeOf value Is String Then
                    cells.Add(SpreadsheetCellValue.TextCell(CStr(value)))
                Else
                    cells.Add(SpreadsheetCellValue.NumberCell(CDbl(value)))
                End If
            Next
            result.Rows.Add(cells)
        Next
        Return result
    End Function

    Private Shared Function Table(output As OutputDocument, id As String) As BESHStatNG.Core.ResultTableOutputModel
        Return output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(artifact) artifact.Id = id).Model
    End Function

    Private Shared Function Summary(output As OutputDocument, prefix As String, name As String) As Object
        Dim values = Table(output, prefix & "-summary").Values
        Dim row = Enumerable.Range(1, values.GetLength(0) - 1).Single(Function(index) Equals(values(index, 0), name))
        Return values(row, 1)
    End Function

    Private Shared Function Chart(output As OutputDocument, id As String) As ChartDescription
        Dim artifact = output.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(plot) plot.Id = id)
        Return PortableOutputCodec.ReadChartDocument({artifact.Data.Payload}).Charts.Single()
    End Function
End Class
