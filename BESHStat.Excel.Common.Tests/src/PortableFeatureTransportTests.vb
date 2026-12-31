Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

'These tests transport actual owning-producer presentation outputs. They do not
'claim that a table/StatisticalPlotSpec snapshot serializes a specialized scene,
'an inference object, source sidecar, Monte Carlo session or native chart lifecycle.
#If BESHSTAT_WINDOWS_PARALLEL_POLICY Or BESHSTAT_COMMON_PARALLEL_POLICY Then
<TestClass>
Public Class PortableFeatureTransportTests
#Else
<TestClass> <DoNotParallelize>
Public Class PortableFeatureTransportTests
#End If

    Private Shared Sub SameDouble(expected As Double, actual As Double, location As String)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected), BitConverter.DoubleToInt64Bits(actual), location)
    End Sub

    Private Shared Sub SameCell(expected As Object, actual As Object, location As String)
        If expected Is Nothing Then
            Assert.IsNull(actual, location)
            Return
        End If
        Assert.IsNotNull(actual, location)
        Assert.AreEqual(expected.GetType(), actual.GetType(), location & " CLR type")
        If TypeOf expected Is Double Then
            SameDouble(CDbl(expected), CDbl(actual), location)
        ElseIf TypeOf expected Is Single Then
            CollectionAssert.AreEqual(BitConverter.GetBytes(CSng(expected)), BitConverter.GetBytes(CSng(actual)), location)
        ElseIf TypeOf expected Is Decimal Then
            CollectionAssert.AreEqual(Decimal.GetBits(CDec(expected)), Decimal.GetBits(CDec(actual)), location)
        Else
            Assert.AreEqual(expected, actual, location)
        End If
    End Sub

    Private Shared Sub SameTable(expected As ResultTableOutputModel, actual As ResultTableOutputModel)
        Assert.AreEqual(expected.RowCount, actual.RowCount)
        Assert.AreEqual(expected.ColumnCount, actual.ColumnCount)
        Assert.AreEqual(expected.TitleRows, actual.TitleRows)
        Assert.AreEqual(expected.HeaderTopRows, actual.HeaderTopRows)
        Assert.AreEqual(expected.HeaderLeftColumns, actual.HeaderLeftColumns)
        Assert.AreEqual(expected.FooterRows, actual.FooterRows)
        Assert.AreEqual(expected.IsResultTable, actual.IsResultTable)
        CollectionAssert.AreEqual(expected.PvalueColumns.ToArray(), actual.PvalueColumns.ToArray())
        Assert.AreEqual(expected.PvalueCells.Count, actual.PvalueCells.Count)
        For index = 0 To expected.PvalueCells.Count - 1
            Assert.AreEqual(expected.PvalueCells(index).BodyRow, actual.PvalueCells(index).BodyRow)
            Assert.AreEqual(expected.PvalueCells(index).BodyColumn, actual.PvalueCells(index).BodyColumn)
        Next
        For row = 0 To expected.RowCount - 1
            For column = 0 To expected.ColumnCount - 1
                SameCell(expected.Values(row, column), actual.Values(row, column),
                         "cell[" & row.ToString(CultureInfo.InvariantCulture) & "," & column.ToString(CultureInfo.InvariantCulture) & "]")
            Next
        Next
    End Sub

    Private Shared Sub SameDocument(expected As OutputDocument, actual As OutputDocument)
        Assert.AreEqual(expected.Artifacts.Count, actual.Artifacts.Count)
        For index = 0 To expected.Artifacts.Count - 1
            Dim left = expected.Artifacts(index), right = actual.Artifacts(index)
            Assert.AreEqual(left.GetType(), right.GetType())
            Assert.AreEqual(left.Id, right.Id)
            Assert.AreEqual(left.Kind, right.Kind)
            Assert.AreEqual(left.Caption, right.Caption)
            If TypeOf left Is OutputTableArtifact Then
                SameTable(DirectCast(left, OutputTableArtifact).Model, DirectCast(right, OutputTableArtifact).Model)
            ElseIf TypeOf left Is OutputDiagnosticArtifact Then
                Dim a = DirectCast(left, OutputDiagnosticArtifact), b = DirectCast(right, OutputDiagnosticArtifact)
                Assert.AreEqual(a.Severity, b.Severity)
                Assert.AreEqual(a.Code, b.Code)
                Assert.AreEqual(a.Message, b.Message)
                Assert.AreEqual(a.FieldPath, b.FieldPath)
            ElseIf TypeOf left Is OutputPlotArtifact Then
                Dim a = DirectCast(left, OutputPlotArtifact), b = DirectCast(right, OutputPlotArtifact)
                Assert.AreEqual(a.ReferenceKey, b.ReferenceKey)
                Assert.AreEqual(a.Purpose, b.Purpose)
                Assert.AreEqual(a.Description, b.Description)
            Else
                Assert.Fail("Unexpected artifact family in an owning-producer document.")
            End If
        Next
    End Sub

    Private Shared Sub Capture(key As String, json As String)
        Dim selected = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If String.IsNullOrEmpty(selected) Then Return
        'Only hardcoded keys and synthetic/checked-in statistical fixtures reach here.
        Dim directory = Path.Combine(selected, If(Environment.Version.Major < 5, "net48", "net10"))
        System.IO.Directory.CreateDirectory(directory)
        File.WriteAllText(Path.Combine(directory, key & ".json"), json, New UTF8Encoding(False))
    End Sub

    Private Shared Function RoundTrip(key As String, document As OutputDocument) As OutputDocument
        Dim json = PortableOutputCodec.WriteDocument(document)
        Dim restored = PortableOutputCodec.ReadDocument(json)
        SameDocument(document, restored)
        Capture(key, json)
        Return restored
    End Function

    Private Shared Function RoundTripModels(key As String, models As IEnumerable(Of ResultTableOutputModel)) As OutputDocument
        Dim artifacts = models.Select(Function(model, index) DirectCast(
            New OutputTableArtifact("table-" & index.ToString(CultureInfo.InvariantCulture), model), OutputArtifact)).ToArray()
        Return RoundTrip(key, New OutputDocument(artifacts))
    End Function

    Private Shared Sub RoundTripPlot(key As String, plot As StatisticalPlotSpec)
        Dim json = PortableOutputCodec.WritePlot(plot), restored = PortableOutputCodec.ReadPlot(json)
        Assert.AreEqual(plot.Key, restored.Key)
        Assert.AreEqual(plot.Title, restored.Title)
        Assert.AreEqual(plot.XAxisTitle, restored.XAxisTitle)
        Assert.AreEqual(plot.YAxisTitle, restored.YAxisTitle)
        Assert.AreEqual(plot.Available, restored.Available)
        Assert.AreEqual(plot.Diagnostic, restored.Diagnostic)
        Assert.AreEqual(plot.Logarithmic, restored.Logarithmic)
        SameDouble(plot.XMinimum, restored.XMinimum, "x minimum")
        SameDouble(plot.XMaximum, restored.XMaximum, "x maximum")
        SameDouble(plot.XMajorUnit, restored.XMajorUnit, "x major")
        SameDouble(plot.YMinimum, restored.YMinimum, "y minimum")
        SameDouble(plot.YMaximum, restored.YMaximum, "y maximum")
        SameDouble(plot.YMajorUnit, restored.YMajorUnit, "y major")
        Assert.AreEqual(plot.Series.Count, restored.Series.Count)
        For index = 0 To plot.Series.Count - 1
            Dim left = plot.Series(index), right = restored.Series(index)
            Assert.AreEqual(left.Name, right.Name)
            Assert.AreEqual(left.Markers, right.Markers)
            Assert.AreEqual(left.Connect, right.Connect)
            Assert.AreEqual(left.Color, right.Color)
            Assert.AreEqual(left.Dashed, right.Dashed)
            Assert.AreEqual(left.Emphasis, right.Emphasis)
            CollectionAssert.AreEqual(left.Labels, right.Labels)
            Dim x = left.XValues, y = left.YValues, restoredX = right.XValues, restoredY = right.YValues
            Assert.AreEqual(x.Length, restoredX.Length)
            Assert.AreEqual(y.Length, restoredY.Length)
            For point = 0 To x.Length - 1
                SameDouble(x(point), restoredX(point), "series x")
                SameDouble(y(point), restoredY(point), "series y")
            Next
        Next
        Capture(key, json)
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub ActualNormalityAndDescriptiveTablesRoundTripEveryTypedCell(ksMode As Integer)
        Dim groups As Double()() = {AndersonDarlingReportTests.Ordinary(), AndersonDarlingReportTests.Tied(),
            AndersonDarlingReportTests.OutsideCalibration(), New Double() {0, 0, 0, 0}, New Double() {-7}}
        Dim input As New AssumptionReportInput(groups, {"ordinary", "tied", "outside AD calibration", "constant", "singleton"})
        Dim options = If(ksMode = 0, New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=True),
            New AssumptionReportOptions(AssumptionReportKind.Normality,
                New KolmogorovSmirnovNormalityOptions(If(ksMode = 1, KolmogorovSmirnovNormalityMode.FixedNormal,
                    KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo), 0, 1, 1999, 2731263UI), True, False, 0.05R))
        Dim report = AssumptionReportPolicy.Build(input, options)
        Assert.IsTrue(report.Success, String.Join(";", report.Validation.Issues.Select(Function(issue) issue.Code)))
        Dim normality = report.Tables(0).ToLegacyTable().ToOutputModel()
        Assert.AreEqual(16, normality.RowCount)
        Assert.AreEqual(6, normality.ColumnCount)
        Assert.IsInstanceOfType(normality.Values(12, 1), GetType(Double))
        Assert.IsInstanceOfType(normality.Values(15, 1), GetType(Double))
        Assert.IsInstanceOfType(normality.Values(15, 5), GetType(String))
        Assert.IsInstanceOfType(normality.Values(8, 3), GetType(Double))
        Assert.IsInstanceOfType(normality.Values(9, 3), GetType(String), "AD calibration outside its supported range stays unavailable.")
        Assert.IsInstanceOfType(normality.Values(3, 4), GetType(String), "Constant SW is unavailable, not numeric zero.")
        RoundTripModels("normality-mode-" & ksMode.ToString(CultureInfo.InvariantCulture),
                        report.Tables.Select(Function(table) table.ToLegacyTable().ToOutputModel()))
        If ksMode > 0 Then
            Assert.AreEqual(ksMode = 1, report.KolmogorovSmirnov(3).PValue.HasValue)
            Assert.IsTrue(report.KolmogorovSmirnov(1).Statistic.HasTies)
            If ksMode = 2 Then Assert.AreEqual(1999, report.KolmogorovSmirnov(0).Fitted.B)
        End If
    End Sub

    <TestMethod>
    Public Sub ActualTinyShapiroProbabilityRemainsStoredBinary64()
        Dim report = AssumptionReportPolicy.Build(New AssumptionReportInput({ShapiroWilkReportTests.RetainedSample()}, {"retained fixture"}),
            New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=True))
        Assert.IsTrue(report.Success)
        Dim original = report.Tables(0).ToLegacyTable().ToOutputModel(), probability = CDbl(original.Values(3, 1))
        ShapiroWilkReportTests.PositiveReference(probability)
        Dim restored = RoundTripModels("shapiro-tiny-tail", report.Tables.Select(Function(table) table.ToLegacyTable().ToOutputModel()))
        Dim stored = DirectCast(restored.Artifacts(0), OutputTableArtifact).Model.Values(3, 1)
        Assert.IsInstanceOfType(stored, GetType(Double))
        SameDouble(probability, CDbl(stored), "Tiny positive SW probability is neither a threshold string nor zero.")
        Dim udf = AssumptionsUDFsReports.PrepareShapiroWilk(ShapiroWilkReportTests.RetainedSample()).ToOutputModel()
        RoundTrip("shapiro-typed-udf-projection", OutputDocument.FromModel(udf))
    End Sub

    <TestMethod>
    Public Sub ActualMcpAndCochranTablesRoundTripWithoutClaimingSceneTransport()
        Dim input As New AssumptionReportInput({New Double() {1, 2, 4, 5}, New Double() {3, 5, 6, 8}}, {"Control", "Treatment " & ChrW(&H3B1)})
        Dim anova = OneWayAnovaApplicationService.Run(New GroupedNumericData(input.Names, input.Groups))
        Dim dunnett = DunnettPrepared.Prepare(input, New DunnettOptions(DunnettControlSelection.Choices(input)(0), True), 0.05R, anova)
        Assert.IsTrue(dunnett.Result.Available, dunnett.Result.Diagnostic)
        Assert.IsNotNull(dunnett.Scene)
        RoundTripModels("dunnett-owning-tables", dunnett.Tables.Select(Function(table) table.Artifact.Model))
        For Each direction In {BestDirection.HighestMean, BestDirection.LowestMean}
            Dim hsu = HsuMcbPrepared.Prepare(input, New HsuMcbOptions(direction, True), 0.05R, anova)
            Assert.IsTrue(hsu.Result.Available, hsu.Result.Diagnostic)
            Assert.IsNotNull(hsu.BoundSpec)
            RoundTripModels("hsu-owning-tables-" & CInt(direction).ToString(CultureInfo.InvariantCulture), hsu.Tables.Select(Function(table) table.Artifact.Model))
        Next
        Dim blocks As Double(,) = {{1, 3, 2}, {2, 4, 1}, {1, 4, 3}, {4, 2, 1}, {2, 5, 4}, {3, 4, 2}}
        Dim friedman = FriedmanReportPolicy.Prepare(blocks, {"A", "B", "C"}, 0.05R, New FriedmanPlotOptions(True, True))
        Assert.IsNotNull(friedman.Plots)
        For index = 0 To friedman.Tables.Length - 1
            RoundTrip("friedman-owning-table-" & index.ToString(CultureInfo.InvariantCulture), OutputDocument.FromTable(friedman.Tables(index)))
        Next
        Dim varianceInput As New AssumptionReportInput({New Double() {1, 2, 3}, New Double() {2, 3, 4}, New Double() {5, 6, 7}}, {"A", "B", "C"})
        Dim cochran = CochranCPrepared.Prepare(varianceInput, New CochranCOptions(True), 0.05R)
        Assert.IsTrue(cochran.Result.Available, cochran.Result.Diagnostic)
        RoundTripModels("cochran-tied-variance-owning-tables", cochran.Tables.Select(Function(table) table.ToLegacyTable().ToOutputModel()))
        'The new profile transports those actual tables only. Specialized scenes,
        'bounds and inference objects retain their separate contract disposition.
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualRatioReportsAndForestPlotsRetainSameEndpoints(zeroCell As Boolean)
        For Each alpha In {0.05R, 0.01R}
            Dim input = If(zeroCell, ContingencyInputPolicy.FromDialog(0, 8, 6, 14).Data,
                           ContingencyInputPolicy.FromDialog(99, 32, 60, 42).Data)
            Dim report = ContingencyReportPolicy.TwoByTwo(input,
                New TwoByTwoReportOptions With {.Alpha = alpha, .OddsRatio = True, .RiskRatio = True})
            Assert.IsTrue(report.Success)
            Dim key = "ratio-" & If(zeroCell, "zero", "worked") & "-" & alpha.ToString("R", CultureInfo.InvariantCulture)
            RoundTripModels(key & "-tables", report.Tables.Select(Function(table) table.ToCoreTable().ToOutputModel()))
            Dim odds = ContingencyForestPlot.BuildOddsRatio(report.Intervals), risk = ContingencyForestPlot.BuildRiskRatio(report.Intervals)
            Assert.AreEqual(Not zeroCell, odds.Available)
            If odds.Available Then
                Assert.IsTrue(odds.Logarithmic)
                Assert.IsTrue(odds.Series.Any(Function(series) series.XValues.SequenceEqual(New Double() {1, 1})))
            End If
            RoundTripPlot(key & "-or-plot", odds)
            RoundTripPlot(key & "-rr-plot", risk)
        Next
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualOrdinalReportsAndPlotsRetainSignedAxes(degenerate As Boolean)
        Dim input = If(degenerate, ContingencyInputPolicy.FromDialog(5, 0, 0, 0).Data,
                       ContingencyInputPolicy.FromDialog(3, 1, 1, 3).Data)
        Dim report = ContingencyReportPolicy.RxC(input, New RxCReportOptions With {.Ordinal = True})
        Assert.IsTrue(report.Success)
        Dim key = "ordinal-" & If(degenerate, "degenerate", "small")
        RoundTripModels(key & "-tables", report.Tables.Select(Function(table) table.ToCoreTable().ToOutputModel()))
        Dim plots = OrdinalAssociationPlot.Build(report.Intervals)
        Assert.AreEqual(4, plots.Count)
        For index = 0 To plots.Count - 1
            Dim plot = plots(index)
            Assert.IsFalse(plot.Logarithmic)
            If plot.Available Then
                Assert.IsTrue(plot.Series.Any(Function(series) series.XValues.SequenceEqual(New Double() {0, 0})))
                Assert.IsTrue(plot.XMinimum <= report.Intervals(index).LowerLimit)
                Assert.IsTrue(plot.XMaximum >= report.Intervals(index).UpperLimit)
            End If
            RoundTripPlot(key & "-" & index.ToString(CultureInfo.InvariantCulture), plot)
        Next
    End Sub

    <DataTestMethod> <DataRow("unique")> <DataRow("tied")> <DataRow("constant")>
    Public Sub ActualGrubbsPlotsRetainObservationAndCandidateIdentity(kind As String)
        Dim values = If(kind = "constant", New Double() {7, 7, 7, 7},
                     If(kind = "tied", Enumerable.Repeat(0.0R, 18).Concat(New Double() {10, 10}).ToArray(),
                        New Double() {50, 10, 12, 11, 13}))
        Dim sources = Enumerable.Range(0, values.Length).Select(Function(index)
            Return New UnivariateObservationSource(0, index, index + 2, 1, 101 + 2 * index, 3,
                "synthetic-book", "synthetic-sheet", "Synthetic", "C101:C139")
        End Function).ToArray()
        Dim report = AssumptionReportPolicy.Build(New AssumptionReportInput({values}, {"source group"}, sources),
            New AssumptionReportOptions(AssumptionReportKind.Outliers, outlierMethod:=AssumptionOutlierMethod.Grubbs, descriptive:=True))
        Assert.IsTrue(report.Success)
        RoundTripModels("grubbs-" & kind & "-tables", report.Tables.Select(Function(table) table.ToLegacyTable().ToOutputModel()))
        Dim prepared = report.GrubbsResults(0).PreparePlot()
        Assert.AreEqual(kind <> "constant", prepared.Available)
        If kind = "unique" Then Assert.AreEqual(0, prepared.Result.SelectedIndex.Value)
        If kind = "tied" Then
            Assert.IsFalse(prepared.Result.SelectedIndex.HasValue)
            CollectionAssert.AreEqual(New Integer() {18, 19}, prepared.Result.MaximumCandidateIndices)
        End If
        RoundTripPlot("grubbs-" & kind & "-plot", prepared.Plot)
    End Sub

    <TestMethod>
    Public Sub ActualAnalysisEnvelopePresentationRetainsDiagnostics()
        Dim input As New GroupedNumericData({"A", "B", "C"},
            New Double()() {New Double() {1, 2, 4, 5}, New Double() {3, 4, 5, 7}, New Double() {6, 7, 8, 10}})
        Dim analysis = SharedAnalysisApplicationService.RunDocument(AnalysisIds.OneWayAnova, input)
        Assert.AreEqual(AnalysisDocumentStatus.Succeeded, analysis.Status)
        Assert.IsTrue(analysis.Metrics.Count > 0)
        RoundTrip("actual-anova-presentation", OutputDocument.FromAnalysis(analysis))
        'Metrics and typed detail are deliberately not members of OutputDocument.
        'An exact presentation round trip does not claim their serialization.
        Dim unsupported = SharedAnalysisApplicationService.RunDocument("synthetic.unsupported-analysis", input)
        Assert.AreEqual(AnalysisDocumentStatus.Failed, unsupported.Status)
        Assert.AreEqual(AnalysisFaultCodes.UnsupportedAnalysis, unsupported.Faults.Single().Code)
        RoundTrip("actual-unsupported-analysis-diagnostic", OutputDocument.FromAnalysis(unsupported))
    End Sub
End Class
