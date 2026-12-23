Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports System.Threading.Tasks
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.survival
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class FineGrayApplicationTests
    Private Shared Function Text(s As String) As SpreadsheetCellValue
        Return SpreadsheetCellValue.TextCell(s)
    End Function

    Private Shared Function Num(x As Double) As SpreadsheetCellValue
        Return SpreadsheetCellValue.NumberCell(x)
    End Function

    Private Shared Function Input(rows As IEnumerable(Of SpreadsheetCellValue()), Optional row As Integer = 19,
                                  Optional column As Integer = 4) As SpreadsheetRangeData
        Dim result As New SpreadsheetRangeData With {.WorksheetName = "Synthetic", .WorkbookName = "Example", .StartRow = row, .StartColumn = column}
        result.Rows.AddRange(rows.Select(Function(r) r.ToList()))
        result.RowCount = result.Rows.Count
        result.ColumnCount = result.Rows(0).Count
        Return result
    End Function

    Private Shared Function Hand(Optional factors As Boolean = False) As SpreadsheetRangeData
        Dim times = {1, 2, 3, 3, 4, 4}, status = {2, 0, 1, 1, 1, 1}, x = {1, 0, 0, 1, 0, 1}
        Return Input(Enumerable.Range(0, 6).Select(Function(i) {
            Text("S" & i.ToString()), Num(times(i)), Num(status(i)), If(factors, Text(If(x(i) = 1, "Yes", "No")), Num(x(i)))}).
            Prepend({Text("ID"), Text("Time"), Text("Status"), Text("Exposure")}))
    End Function

    Private Shared Function Options(Optional factor As Boolean = False, Optional reference As String = "No") As FineGrayInputOptions
        Dim map As New CompetingRiskStatusMap(New CompetingRiskStatusDefinition(Num(0), "Censored"),
            {New CompetingRiskStatusDefinition(Num(1), "Target"), New CompetingRiskStatusDefinition(Num(2), "Competitor")})
        Return New FineGrayInputOptions(New CompetingRiskAnalysisOptions(map, 1, 2, idColumn:=0), Num(1), {3},
            If(factor, {3}, Nothing), If(factor, New Dictionary(Of Integer, SpreadsheetCellValue) From {{3, Text(reference)}}, Nothing))
    End Function

    Private Shared Function Prepare(data As SpreadsheetRangeData, settings As FineGrayInputOptions) As PreparedFineGrayInput
        Dim prepared = FineGrayPreparation.Prepare(data, settings)
        Assert.IsTrue(prepared.Success, String.Join(", ", prepared.Validation.Issues.Select(Function(issue) issue.Message)))
        Return prepared.Data
    End Function

    Private Shared Function Profile(first As SpreadsheetCellValue, second As SpreadsheetCellValue) As RegressionPredictionRequest
        Return New RegressionPredictionRequest(Input(New SpreadsheetCellValue()() {New SpreadsheetCellValue() {Text("Exposure")}, New SpreadsheetCellValue() {first}, New SpreadsheetCellValue() {second}}, row:=101))
    End Function

    <TestMethod>
    Public Sub FittedFactorDesignProjectsBothProfilesAndNumericTablesWithoutRefitting()
        Dim data = Prepare(Hand(True), Options(True))
        Dim fit = FineGrayApplicationService.Fit(data)
        Dim profiles As New FineGrayPredictionRequest(Profile(Text("No"), Text("Yes")), {"Reference", "Exposed"}, {0.0, 4.0, 4.0, 5.0})
        Dim result = FineGrayApplicationService.Project(fit, profiles)
        Assert.AreEqual(AnalysisDocumentStatus.Succeeded, result.Status)
        Assert.AreSame(fit, result.Model)
        Assert.AreEqual("No", data.References("Exposure").Value.DisplayText)
        Assert.AreEqual(0.7697586026125159, result.Predictions(1).Cif.Value, 1.0E-12)
        Assert.AreEqual(0.6035272747809773, result.Predictions(5).Cif.Value, 1.0E-12)
        Assert.AreEqual(102, result.Predictions(0).WorksheetRow)
        Assert.IsFalse(result.Predictions(3).Cif.HasValue)
        Assert.IsTrue(result.CoefficientInferenceAvailable)
        Dim document = PortableOutputCodec.WriteDocument(result.Output)
        Assert.AreEqual(document, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(document)))
        Dim alternate = FineGrayApplicationService.Run(Prepare(Hand(True), Options(True, "Yes")), profiles)
        Assert.AreEqual(-fit.Fit.Coefficients(0), alternate.Model.Fit.Coefficients(0), 1.0E-12)
        Assert.AreEqual(result.Predictions(5).Cif.Value, alternate.Predictions(5).Cif.Value, 1.0E-12)
        Dim unknown As New FineGrayPredictionRequest(Profile(Text("No"), Text("Unknown")), {"Present", "Unknown"})
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() FineGrayApplicationService.Project(fit, unknown))
    End Sub

    <TestMethod>
    Public Sub JointMissingnessRetainsPhysicalRowsAndRefusesMalformedIncompleteRecords()
        Dim input = Hand()
        input.Rows.Add({Text("Missing time"), SpreadsheetCellValue.BlankCell(), Num(1), SpreadsheetCellValue.BlankCell()}.ToList())
        input.Rows.Add({Text("Missing x"), Num(9), Num(0), SpreadsheetCellValue.BlankCell()}.ToList())
        input.RowCount += 2
        Dim prepared = Prepare(input, Options())
        Assert.AreEqual(6, prepared.Rows.Count)
        Assert.AreEqual(2, prepared.Exclusions.Count)
        Assert.AreEqual(26, prepared.Exclusions(0).Source.WorksheetRow)
        Assert.AreEqual(20, prepared.PredictorSource(0, 0).WorksheetRow)
        Assert.AreEqual(7, prepared.PredictorSource(0, 0).WorksheetColumn)
        Assert.AreEqual(4.0, FineGrayApplicationService.Fit(prepared).Fit.EndOfFollowUp.Value)
        input.Rows(7)(2) = Num(1.5)
        input.Rows(8)(3) = Text("invalid")
        Dim invalid = FineGrayPreparation.Prepare(input, Options())
        Assert.IsFalse(invalid.Success)
        Assert.IsTrue(invalid.Validation.Issues.Any(Function(issue) issue.WorksheetRow = 26 AndAlso issue.Code = "competing-risk.invalid-status"))
        Assert.IsTrue(invalid.Validation.Issues.Any(Function(issue) issue.WorksheetRow = 27 AndAlso issue.FieldPath = "predictors"))
        input = Hand()
        input.Rows(2)(0) = input.Rows(1)(0)
        Assert.IsFalse(FineGrayPreparation.Prepare(input, Options()).Success)
    End Sub

    <TestMethod>
    Public Sub IndependentProjectionsPreserveCapacityAndCancellation()
        Dim fitted = FineGrayApplicationService.Fit(Prepare(Hand(), Options()))
        Dim profileRequest = Profile(Num(0), Num(1))
        Dim profiles As New FineGrayPredictionRequest(profileRequest, {"Reference", "Exposure"}, Enumerable.Repeat(4.0, 8200))
        Dim large = FineGrayApplicationService.Project(fitted, profiles)
        Assert.AreEqual(16400, large.Predictions.Count)
        Dim overflow As New FineGrayPredictionRequest(profileRequest, {"Reference", "Exposure"}, Enumerable.Repeat(4.0, 10000))
        Dim failed = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() FineGrayApplicationService.Project(fitted, overflow))
        Assert.AreEqual("fine-gray.output-budget", failed.Report.Issues.Single().Code)
        For Each stage In {85, 95}
            Using cancellation As New CancellationTokenSource
                Assert.ThrowsException(Of OperationCanceledException)(Function() FineGrayApplicationService.Project(fitted,
                    New FineGrayPredictionRequest(profileRequest, {"a", "b"}), cancellation.Token, New StopAt(cancellation, stage)))
            End Using
        Next
        Using cancellation As New CancellationTokenSource
            Assert.ThrowsException(Of OperationCanceledException)(Function() FineGrayPreparation.Prepare(Hand(), Options(), cancellation.Token,
                progress:=New StopAt(cancellation, 8)))
        End Using
    End Sub

    <TestMethod>
    Public Sub PlacementAndParallelProjectionsPreserveImmutableDocument()
        Dim model = FineGrayApplicationService.Fit(Prepare(Hand(), Options()))
        Dim expected = FineGrayApplicationService.Project(model)
        Dim target = TargetPlanner.Create(New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.NewWorksheet,
            .WorksheetName = "Fine Gray", .StartRow = 10, .StartColumn = 3}, HostCapabilityProfiles.OfficeJsExcel("OfficeOnline"))
        Dim document = expected.Output
        Dim items = document.Artifacts.Select(Function(artifact) CompositeOutputItem.FromArtifact(artifact)).ToList()
        Dim occupiedStart = {New OutputRectangle(10, 3, 11, 8)}
        Assert.ThrowsException(Of InvalidOperationException)(Function() CompositeOutputPlanner.Create("fine-gray", document, items, target, reservations:=occupiedStart))
        Assert.AreEqual(items.Count, CompositeOutputPlanner.Create("fine-gray", document, items, target).OccupiedRectangles.Count)
        Dim baseline = PortableOutputCodec.WriteDocument(document)
        Dim jobs = Enumerable.Range(0, 4).Select(Function(i) Task.Run(Function() PortableOutputCodec.WriteDocument(FineGrayApplicationService.Project(model).Output))).ToArray()
        Task.WaitAll(jobs.Cast(Of Task)().ToArray())
        Assert.IsTrue(jobs.All(Function(job) job.Result = baseline))
        Dim refused = FineGrayApplicationService.Run(model.Input, maximumIterations:=0)
        Assert.AreEqual(AnalysisDocumentStatus.Failed, refused.Status)
        Assert.AreEqual(1, refused.Output.Artifacts.Count)
        Assert.IsInstanceOfType(refused.Output.Artifacts(0), GetType(OutputDiagnosticArtifact))
    End Sub

    <TestMethod>
    Public Sub RequiresAlignedPhysicalRangesAndSnapshotsMutableOptions()
        Dim data = Hand()
        Dim eventArea = Input(data.Rows.Select(Function(r) r.Take(3).ToArray()))
        Dim xArea = Input(data.Rows.Select(Function(r) r.Skip(3).ToArray()), column:=12)
        Dim all As New SpreadsheetRangeSetData
        all.Ranges.Add(eventArea)
        all.Ranges.Add(xArea)
        Dim result = FineGrayPreparation.Prepare(all, Options())
        Assert.IsTrue(result.Success, String.Join(", ", result.Validation.Issues.Select(Function(issue) issue.Message)))
        Assert.AreEqual(12, result.Data.PredictorSource(0, 0).WorksheetColumn)
        Assert.AreEqual(20, result.Data.PredictorSource(0, 0).WorksheetRow)
        xArea.StartRow += 1
        Assert.IsFalse(FineGrayPreparation.Prepare(all, Options()).Success)
        Dim choices = Options(True)
        choices.Target.NumberValue = 2
        choices.References(3).TextValue = "Yes"
        Dim prepared = Prepare(Hand(True), choices)
        Assert.AreEqual(0, prepared.TargetIndex)
        Assert.AreEqual("No", prepared.References("Exposure").Value.DisplayText)
    End Sub

    <TestMethod>
    <DataRow(0.0), DataRow(100.0), DataRow(137.0), DataRow(138.0), DataRow(140.0), DataRow(200.0), DataRow(-200.0)>
    Public Sub TranslatedCellsPreserveMatchedPredictionsAndOriginalScaleTables(offset As Double)
        Dim model = FineGrayApplicationService.Fit(Prepare(TranslatedHand(offset), Options()))
        Assert.AreEqual(FineGrayFitStatus.Completed, model.Fit.Status, model.Fit.Reason)
        Dim request As New FineGrayPredictionRequest(Profile(Num(offset), Num(offset + 1)), {"Reference", "Exposed"}, {0.0, 3.0, 3.5, 4.0, 5.0})
        Dim result = FineGrayApplicationService.Project(model, request)
        Dim encoded = PortableOutputCodec.WriteDocument(result.Output)
        Dim tables = PortableOutputCodec.ReadDocument(encoded).Artifacts.OfType(Of OutputTableArtifact)().ToDictionary(Function(table) table.Id)
        Dim coefficients = tables("fine-gray-coefficients").Model
        Assert.IsInstanceOfType(coefficients.Values(1, 1), GetType(Double))
        Assert.AreEqual(-0.462129450761666, CDbl(coefficients.Values(1, 1)), 1.0E-12)
        Assert.AreEqual(11, coefficients.ColumnCount)
        Assert.AreEqual(0, coefficients.PvalueColumns.Count)
        Dim baseline = tables("fine-gray-baseline").Model
        Dim expected = 1.4686269665968859 * Math.Exp(0.462129450761666 * offset)
        Assert.IsInstanceOfType(baseline.Values(2, 5), GetType(Double))
        Assert.AreEqual(1.0, CDbl(baseline.Values(2, 5)) / expected, 1.0E-9)
        Dim profiles = tables("fine-gray-predictions").Model
        Assert.AreEqual(0.7697586026125159, CDbl(profiles.Values(4, 3)), 1.0E-12)
        Assert.AreEqual(0.6035272747809773, CDbl(profiles.Values(9, 3)), 1.0E-12)
        Assert.AreEqual(profiles.Values(2, 3), profiles.Values(3, 3))
        Assert.IsNull(profiles.Values(5, 3))
        Assert.AreEqual(20, model.Input.PredictorSource(0, 0).WorksheetRow)
        Assert.IsTrue(result.CoefficientInferenceAvailable)
        Assert.AreSame(model, FineGrayApplicationService.Project(model).Model)
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(FineGrayApplicationService.Project(model, request).Output))
    End Sub

    <TestMethod>
    <DataRow(2000.0), DataRow(-2000.0)>
    Public Sub UnrepresentableZeroDesignBaselineProducesOnlyADiagnostic(offset As Double)
        Dim result = FineGrayApplicationService.Run(Prepare(TranslatedHand(offset), Options()))
        Assert.AreEqual(AnalysisDocumentStatus.Failed, result.Status)
        Assert.AreEqual(FineGrayFitStatus.NumericalFailure, result.Model.Fit.Status)
        StringAssert.Contains(result.Model.Fit.Reason, "zero-design baseline")
        Assert.IsFalse(result.CoefficientInferenceAvailable)
        Assert.AreEqual(0, result.Predictions.Count)
        Assert.AreEqual(1, result.Output.Artifacts.Count)
        Assert.IsInstanceOfType(result.Output.Artifacts(0), GetType(OutputDiagnosticArtifact))
    End Sub

    <TestMethod>
    <DataRow(0.90, -1.4331996803979, 0.508940778874565)>
    <DataRow(0.95, -1.61923099789052, 0.694972096367187)>
    <DataRow(0.99, -1.98281865514809, 1.05855975362476)>
    Public Sub ProjectsWaldAndBothCifsOnTheSameFit(level As Double, lower As Double, upper As Double)
        Dim data = Hand(), model = FineGrayApplicationService.Fit(Prepare(data, Options()))
        Dim profiles As New FineGrayPredictionRequest(Profile(Num(0), Num(1)), {"P0", "P1"}, {4.0, 5.0})
        Dim result = FineGrayApplicationService.Project(model, profiles, level, New FineGrayComparisonColumn(data, 3),
            gray:=True, observedPlot:=True, predictedPlot:=True)
        Assert.AreSame(model, result.Model)
        Assert.AreEqual(level, result.ConfidenceLevel)
        Dim tables = result.Output.Artifacts.OfType(Of OutputTableArtifact)().ToDictionary(Function(table) table.Id)
        Dim coefficients = tables("fine-gray-coefficients").Model.Values
        Assert.AreEqual(0.5903687803734775, CDbl(coefficients(1, 3)), 1.0E-12)
        Assert.AreEqual(0.433755740249734, CDbl(coefficients(1, 5)), 1.0E-12)
        Assert.AreEqual(lower, CDbl(coefficients(1, 6)), 2.0E-10)
        Assert.AreEqual(upper, CDbl(coefficients(1, 7)), 2.0E-10)
        Assert.AreEqual(Math.Exp(lower), CDbl(coefficients(1, 8)), 2.0E-10)
        Assert.AreEqual(Math.Exp(upper), CDbl(coefficients(1, 9)), 2.0E-10)
        Assert.AreEqual(0.489570810389151, CDbl(tables("competing-risk-gray-tests").Model.Values(1, 4)), 1.0E-12)
        Assert.AreEqual("Observed CIF by group", result.Plots(0).Title)
        Assert.AreEqual("Fine–Gray predicted CIF by profile", result.Plots(1).Title)
        For Each chart In result.Plots
            Assert.AreEqual(2, chart.Series.Count)
            CollectionAssert.AreEqual({0.0, 3.0, 3.0, 4.0, 4.0}, chart.Series(0).Times.ToArray())
        Next
        Assert.AreEqual(1.0, result.Plots(0).Series(0).Probabilities.Last())
        Assert.AreEqual(0.7697586026125159, result.Plots(1).Series(0).Probabilities.Last(), 1.0E-12)
        Assert.IsFalse(result.Predictions(1).Cif.HasValue)
    End Sub

    <TestMethod>
    Public Sub MissingComparisonValuesRefuseOnlyTheTest()
        Dim data = Hand(), model = FineGrayApplicationService.Fit(Prepare(data, Options()))
        data.Rows(2)(3) = SpreadsheetCellValue.BlankCell()
        Dim result = FineGrayApplicationService.Project(model, Nothing, 0.95, New FineGrayComparisonColumn(data, 3),
            gray:=True, observedPlot:=False, predictedPlot:=False)
        Assert.AreSame(model, result.Model)
        Dim test = result.Output.Artifacts.OfType(Of OutputTableArtifact)().
            Single(Function(table) table.Id = "competing-risk-gray-tests").Model.Values
        Assert.IsNull(test(1, 4))
        StringAssert.Contains(CStr(test(1, 5)), "missing comparison groups")
    End Sub

    <DataTestMethod>
    <DataRow(False, True, False)>
    <DataRow(False, True, True)>
    <DataRow(True, True, False)>
    <DataRow(True, True, True)>
    <DataRow(True, False, True)>
    Public Sub MissingComparisonKeepsSupportedProjection(gray As Boolean, observed As Boolean, predicted As Boolean)
        Dim data = Hand(), model = FineGrayApplicationService.Fit(Prepare(data, Options()))
        data.Rows(2)(3) = SpreadsheetCellValue.BlankCell()
        Dim profiles As New FineGrayPredictionRequest(Profile(Num(0), Num(1)), {"P0", "P1"}, {4.0})
        Dim result = FineGrayApplicationService.Project(model, profiles, 0.95, New FineGrayComparisonColumn(data, 3),
            gray, observed, predicted)
        Assert.AreSame(model, result.Model)
        Assert.AreEqual(0.7697586026125159, result.Predictions(0).Cif.Value, 1.0E-12)
        Assert.AreEqual(If(predicted, 1, 0), result.Plots.Count)
        Assert.AreEqual(observed, result.Output.Artifacts.Any(Function(item) item.Id = "fine-gray-observed-plot-unavailable"))
        Dim test = result.Output.Artifacts.OfType(Of OutputTableArtifact)().
            SingleOrDefault(Function(table) table.Id = "competing-risk-gray-tests")
        Assert.AreEqual(gray, test IsNot Nothing)
        If gray Then
            Assert.IsNull(test.Model.Values(1, 4))
            Assert.AreEqual(0, test.Model.PvalueCells.Count)
        End If
    End Sub

    Private Shared Function TranslatedHand(offset As Double) As SpreadsheetRangeData
        Dim data = Hand()
        For i = 1 To data.RowCount - 1
            data.Rows(i)(3) = Num(data.Rows(i)(3).NumberValue + offset)
        Next
        Return data
    End Function

    Private NotInheritable Class StopAt
        Implements IProgressReporter
        Private ReadOnly _source As CancellationTokenSource
        Private ReadOnly _threshold As Integer
        Friend Sub New(source As CancellationTokenSource, threshold As Integer)
            _source = source
            _threshold = threshold
        End Sub
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            If percent >= _threshold Then _source.Cancel()
        End Sub
    End Class
End Class
