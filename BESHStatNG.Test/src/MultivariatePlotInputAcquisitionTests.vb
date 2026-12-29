Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel = Microsoft.Office.Interop.Excel

<TestClass>
Public Class MultivariatePlotInputAcquisitionTests
    <TestMethod>
    Public Sub AuxiliaryNativeReadFaultKeepsOriginalComErrorAndStopsBeforeLaterRows()
        Dim nativeFault As New System.Runtime.InteropServices.COMException("managed native-read sentinel", -2146827284)
        Dim readRows As New List(Of Integer), checkpoints As Integer
        Dim failure = Assert.ThrowsException(Of ArgumentException)(
            Function() Ui11PCA.ReadAuxiliaryLabels({2, 5}, 3, True, True, Sub() checkpoints += 1,
                Function(row, column)
                    Assert.AreEqual(3, column)
                    readRows.Add(row)
                    Throw nativeFault
                End Function))
        Assert.AreSame(nativeFault, failure.InnerException)
        Assert.AreEqual(-2146827284, failure.InnerException.HResult)
        StringAssert.Contains(failure.Message, "refresh")
        CollectionAssert.AreEqual({2}, readRows)
        Assert.AreEqual(2, checkpoints)
    End Sub

    Private Shared Function PhysicalFixture(original As String, addresses As String(), matrix As Object(,)) As CoreDataTable
        Return ExcelDnaDataImporter.ImportPhysicalSelection(original, addresses,
            Function(requested)
                Dim ranges As New SpreadsheetRangeSelection With {.SelectionId = "multivariate-physical-fixture"}
                For Each address In requested
                    ranges.Ranges.Add(SpreadsheetRangeReference.FromAddress(address, "Data", "Selected.xlsx"))
                Next
                Return ExcelDnaSharedApplicationAdapter.SnapshotSelection(ranges,
                    Function(area)
                        Dim values(area.RowCount - 1, 0) As Object
                        For row = 0 To area.RowCount - 1
                            values(row, 0) = matrix(area.StartRow + row - 1, area.StartColumn - 1)
                        Next
                        Return ExcelDnaSharedApplicationAdapter.SnapshotValues(area, values, Function(row, column) "General", Nothing, SpreadsheetDateSystem.Excel1900)
                    End Function)
            End Function)
    End Function

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualStartingCenterConsumerKeepsWholeAndBoundedNumericRows(whole As Boolean)
        Dim selected = If(whole, {"A:A", "B:B"}, {"A1:A3", "B1:B3"})
        Dim planned = ExcelDnaDataImporter.PlanImportSelections({selected}, {True}, Function(role, address) 3)
        Dim matrix As Object(,) = {{"x", "y"}, {1.0, 2.0}, {8.0, 9.0}}
        Dim reads As Integer
        Dim operation As New WindowsImportOperation(1,
            Function(index)
                reads += 1
                Return PhysicalFixture("center selection", planned(index), matrix)
            End Function, Nothing, planned)
        Dim actual = Ui11PCA.ImportKMeansStartingCenters(2, 2, operation)
        CollectionAssert.AreEqual({1.0, 2.0, 8.0, 9.0}, actual.Cast(Of Double)().ToArray())
        Assert.AreEqual(1, reads)
        CollectionAssert.AreEqual({"A1:A3", "B1:B3"}, operation.PlannedSelection(0))
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub PcaAuxiliaryLabelsUseSelectedDataRowsWithoutExtendingTheDataset(whole As Boolean)
        Dim selected = If(whole, {"A:A", "B:B"}, {"A1:A6", "B1:B6"})
        Dim metadata As New List(Of String), reads As New List(Of Integer)
        Dim planned = ExcelDnaDataImporter.PlanImportSelections({selected}, {False},
            Function(role, address)
                metadata.Add(address)
                Assert.IsFalse(address.StartsWith("C", StringComparison.Ordinal), "The far-down label is not a data bound.")
                Return If(address.StartsWith("B", StringComparison.Ordinal), 6, 4)
            End Function)
        CollectionAssert.AreEqual({"A1:A6", "B1:B6"}, planned(0))
        Dim operation As New WindowsImportOperation(1,
            Function(index) ExcelDnaDataImporter.ImportLegacySelection("selected data", planned(index), "Data",
                Function(column, row) If(row = 1, DirectCast(If(column = 0, "x", "y"), Object),
                    If(row = 3 OrElse row = 5, Nothing, DirectCast(row * 10 + column, Object)))), Nothing, planned)
        operation.AddAuxiliaryRange(6, 1)
        Dim data As New DataObj()
        operation.ImportInto(0, data)
        CollectionAssert.AreEqual({2, 4, 6}, data.RowIds)
        Dim values As New Dictionary(Of Integer, Object) From {{2, "  first  "}, {4, Nothing}, {6, "sixth"}, {999999, "unrelated far label"}}
        Dim labels = Ui11PCA.ReadAuxiliaryLabels(data.RowIds, 3, True, True, AddressOf operation.Verify,
            Function(row, column)
                Assert.AreEqual(3, column)
                reads.Add(row)
                Return values(row)
            End Function)
        CollectionAssert.AreEqual({2, 4, 6}, reads)
        CollectionAssert.AreEqual({"first", "4", "sixth"}, labels)
        CollectionAssert.AreEqual({2, 4, 6}, data.RowIds)
        Assert.AreEqual(If(whole, 2, 0), metadata.Count)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualCovariancePcaAcquisitionAndDeferredWriterPreserveMixedCells(whole As Boolean)
        Dim selected = If(whole, {"J:J", "G:G", "L:L"}, {"J1:J7", "G1:G7", "L1:L7"})
        Dim planned = ExcelDnaDataImporter.PlanImportSelections({selected}, {False}, Function(role, address) 7)
        CollectionAssert.AreEqual({"J1:J7", "G1:G7", "L1:L7"}, planned(0))
        Dim raw As Object(,) = {{"Tlak", "Tlak", "Konštanta"}, {1.0R, 9.0R, 4.0R}, {3.0R, 8.0R, 4.0R},
            {Nothing, 99.0R, 99.0R}, {5.0R, 10.0R, 4.0R}, {7.0R, 12.0R, 4.0R}, {9.0R, 11.0R, 4.0R}}
        Dim positions = 0, checkpoints = 0
        Dim inputAllowance As New WorksheetCellAllowance(21L)
        Dim prefix As WorksheetCellPrefix = Nothing
        Dim operation As New WindowsImportOperation(1,
            Function(role) ExcelDnaDataImporter.ImportLegacySelection("Data!J:J,G:G,L:L", planned(role), "Data",
                Function(column, row)
                    positions += 1
                    Return raw(row - 1, column)
                End Function, allowance:=inputAllowance, extract:=prefix),
            Sub() checkpoints += 1, planned)
        Dim data As New DataObj()
        operation.ImportInto(0, data)
        Assert.AreEqual(21, positions)
        Assert.AreEqual(0L, inputAllowance.Remaining.Value)
        Assert.IsFalse(prefix.WasTruncated)
        Assert.IsTrue(checkpoints >= 2)
        CollectionAssert.AreEqual({2, 3, 5, 6, 7}, data.RowIds)

        Dim selectedLabels = {"=literal", "dup", "excluded", "dup", "fourth", "Žofia"}
        Dim selectedGroups = {"a", "A", "excluded", "b", "b", "a"}
        Dim rowLabels = Ui11PCA.ReadAuxiliaryLabels(data.RowIds, 13, True, True, AddressOf operation.Verify,
            Function(row, column) selectedLabels(row - 2))
        Dim groups = Ui11PCA.ReadAuxiliaryLabels(data.RowIds, 14, True, False, AddressOf operation.Verify,
            Function(row, column) selectedGroups(row - 2))
        Dim input = WindowsMultivariateWorkflowAdapter.Capture(MultivariateAnalysisKind.PCA, data, rowLabels, groups,
                                                               selectedKeys:={"J", "G", "L"})
        Dim options As New MultivariatePcaOptions(False, False, True, False, 1D, 3D, 80D)
        Dim model = WindowsMultivariateWorkflowAdapter.PreparePca(data, input, options, 50, 0.000001R)
        CollectionAssert.AreEqual({"Tlak", "Tlak", "Konštanta"}, model.VariableNames)
        CollectionAssert.AreEqual({True, True, False}, model.StandardizedColumnAvailable)
        Assert.AreEqual(3, model.NoExtractComponents)
        Assert.AreEqual(2, model.PlotComponentCount)

        Dim projection = MultivariateComponentProjectionPolicy.Pca(input, model, options, data.FinalData)
        CollectionAssert.AreEqual({"J", "G", "L"}, input.Columns.Select(Function(column) column.SourceKey).ToArray())
        CollectionAssert.AreEqual({"=literal", "dup", "dup", "fourth", "Žofia"}, projection.Input.RowLabels)
        CollectionAssert.AreEqual({"a", "A", "b", "b", "a"}, projection.Input.GroupLabels)
        Dim deferred As New DeferredWorksheetWorkbook()
        Dim dataSheet = deferred.Add("Data")
        WindowsMultivariateWorkflowAdapter.WritePcaData(dataSheet, data.FinalData, model, projection)

        Dim remaining As Long?, requested As Long, retained As Long, firstOmission As String = Nothing
        Dim complete = DeferredWorksheetWorkbook.PlanSheetValues(dataSheet, remaining, requested, retained, firstOmission)
        Assert.AreEqual(66L, requested)
        Assert.AreEqual(requested, retained)
        Assert.IsNull(firstOmission)
        Dim transfers As New List(Of Object(,))()
        Using WindowsWorksheetIo.BeginCommand()
            Dim writer As New ExcelDnaResultWriter With {.ws = RecordPcaWorksheet(transfers), .WriteLiteralText = True}
            For Each item In complete
                Dim bounds = item.Bounds
                Dim values = DirectCast(item.Artifact, OutputTableArtifact).Model
                writer.WriteAuthorizedOutputBlock(New ResultTableOutputBlock(bounds.StartRow, bounds.StartColumn, values), Nothing, Nothing, False, bounds)
            Next
        End Using
        Assert.AreEqual(complete.Count, transfers.Count)
        Dim standardizedIndex = complete.FindIndex(Function(item) item.Bounds.StartRow = 2 AndAlso item.Bounds.StartColumn = 6)
        Dim standardized = transfers(standardizedIndex)
        Assert.AreEqual(5, standardized.GetLength(0))
        Assert.AreEqual(3, standardized.GetLength(1))
        Assert.AreEqual(0.0R, DirectCast(standardized(2, 0), Double))
        Assert.AreEqual(0.0R, DirectCast(standardized(2, 1), Double))
        For row = 0 To 4
            Assert.AreEqual("'N/A", CStr(standardized(row, 2)))
        Next
        Dim originals = transfers(complete.FindIndex(Function(item) item.Bounds.StartRow = 2 AndAlso item.Bounds.StartColumn = 3))
        Assert.AreEqual(4.0R, DirectCast(originals(2, 2), Double))
        Dim literalLabels = transfers(complete.FindIndex(Function(item) item.Bounds.StartRow = 2 AndAlso item.Bounds.StartColumn = 1))
        Assert.AreEqual("'=literal", CStr(literalLabels(0, 0)))

        remaining = 43L
        requested = 0
        retained = 0
        Dim shortened = DeferredWorksheetWorkbook.PlanSheetValues(dataSheet, remaining, requested, retained, firstOmission)
        Assert.AreEqual(66L, requested)
        Assert.AreEqual(43L, retained)
        Assert.AreEqual(0L, remaining.Value)
        Assert.AreEqual("Data, row 5, column 7", firstOmission)
        Assert.IsTrue(shortened.Any(Function(item) item.Bounds.StartRow = 5 AndAlso item.Bounds.StartColumn = 6 AndAlso item.Bounds.EndColumn = 6))

        Dim folder = Environment.GetEnvironmentVariable("BESH_CHART_SEMANTIC_CAPTURE")
        If Not String.IsNullOrWhiteSpace(folder) Then
            Dim lines As New List(Of String) From {"physical rows " & String.Join(",", data.RowIds),
                "selected columns " & String.Join(",", planned(0)),
                "positions read " & positions.ToString(CultureInfo.InvariantCulture),
                "full output 66 positions, short output 43 positions, first omitted " & firstOmission}
            For i = 0 To complete.Count - 1
                Dim bounds = complete(i).Bounds, block = transfers(i)
                For y = 0 To block.GetUpperBound(0)
                    For x = 0 To block.GetUpperBound(1)
                        Dim value = block(y, x)
                        lines.Add($"{bounds.StartRow + y},{bounds.StartColumn + x}|{value.GetType().Name}|{Convert.ToString(value, CultureInfo.InvariantCulture)}")
                    Next
                Next
            Next
            File.WriteAllLines(Path.Combine(folder, "mv1-data-sheet-" & whole.ToString() & ".txt"), lines)
        End If
    End Sub

    <TestMethod>
    Public Sub FactorWorksheetPlanKeepsMinimumNormCoefficientsAndPhysicalScoreRows()
        Dim variableNames = {"Reading", "Reading", "Third"}
        Dim expected = {-1.0R, -1.0R, -1.0R, -1.0R, 1.0R, 1.0R, 1.0R, 1.0R, 0.0R}
        Dim raw(9, 2) As Object
        For i As Integer = 0 To expected.Length - 1
            Dim row = i + If(i >= 4, 1, 0)
            raw(row, 0) = expected(i)
            raw(row, 1) = expected(i)
            raw(row, 2) = If(i = 8, 0.0R, If((i And 1) = 0, -1.0R, 1.0R))
        Next
        raw(4, 0) = 99.0R : raw(4, 2) = -99.0R
        Dim data As New DataObj With {.bAllowMissing = True}
        data.DataImportRawMatrix(raw, variableNames, firstSourceRow:=13)
        Dim input = WindowsMultivariateWorkflowAdapter.Capture(MultivariateAnalysisKind.Factor, data,
            selectedKeys:={"C", "D", "E"})
        Dim options As New MultivariateFactorOptions With {
            .Extraction = FactorAnalysisExtractionMethod.PrincipalComponents,
            .Retention = FactorAnalysisRetentionMethod.Fixed,
            .RetentionValue = 1,
            .Rotation = FactorAnalysisRotationMethod.None,
            .Scores = FactorAnalysisScoreMethod.Regression,
            .Missing = FactorAnalysisMissingValuePolicy.ListwiseDeletion}
        Dim model As New FactorAnalysis
        model.dataInputs(data.DataDbl, data.RowIds, data.varNames)
        Dim request As New MultivariateFactorRequest(input, options)
        request.Configure(model)
        model.Calculate()
        Dim projection = MultivariateFactorProjectionPolicy.Project(request, model)
        Dim deferred As New DeferredWorksheetWorkbook
        Dim dataSheet = deferred.Add(request.DataSection.SheetName)
        WindowsMultivariateWorkflowAdapter.WriteFactorData(dataSheet, data.FinalData, projection)
        Dim reportSheet = deferred.Add(request.ResultsSheetName)
        Dim report = projection.ProjectReport(model.wrapResults())
        Dim tables As New ProcessListofResultTables(report.LegacyTables())
        tables.writeToSheet(reportSheet, True)

        Dim remaining As Long?, requested As Long, retained As Long, omitted As String = Nothing
        Dim dataPlan = DeferredWorksheetWorkbook.PlanSheetValues(dataSheet, remaining, requested, retained, omitted)
        Assert.AreEqual("Data", dataSheet.Name)
        Dim values = DirectCast(dataPlan.Single().Artifact, OutputTableArtifact).Model.Values
        CollectionAssert.AreEqual({"OriginalRow", "Reading", "Reading", "Third"},
            Enumerable.Range(0, 4).Select(Function(i) CStr(values(0, i))).ToArray())
        Assert.AreEqual(17, CInt(values(5, 0)))
        Dim reportPlan = DeferredWorksheetWorkbook.PlanSheetValues(reportSheet, remaining, requested, retained, omitted)
        Assert.IsNull(omitted)
        Dim models = reportPlan.Select(Function(block) DirectCast(block.Artifact, OutputTableArtifact).Model).ToArray()
        Dim coefficients = models.Single(Function(item) Equals(item.Values(0, 0), "Factor Score Coefficients (Regression)")).Values
        Dim scores = models.Single(Function(item) Equals(item.Values(0, 0), "Factor Scores (Regression)")).Values
        Assert.AreEqual(5, coefficients.GetLength(0))
        Assert.AreEqual(2, coefficients.GetLength(1))
        Assert.AreEqual(11, scores.GetLength(0))
        Assert.AreEqual(2, scores.GetLength(1))
        CollectionAssert.AreEqual(variableNames, Enumerable.Range(2, 3).Select(Function(i) CStr(coefficients(i, 0))).ToArray())
        Const tolerance As Double = 2.0E-12
        Dim sign = Math.Sign(model.UnrotatedLoadings(0, 0))
        Assert.AreNotEqual(0, sign)
        Assert.AreEqual(0.5R, sign * CDbl(coefficients(2, 1)), tolerance)
        Assert.AreEqual(0.5R, sign * CDbl(coefficients(3, 1)), tolerance)
        Assert.AreEqual(0.0R, CDbl(coefficients(4, 1)), tolerance)
        For i As Integer = 0 To expected.Length - 1
            Assert.AreEqual(i + 13 + If(i >= 4, 1, 0), CInt(scores(i + 2, 0)))
            Assert.IsInstanceOfType(scores(i + 2, 1), GetType(Double))
            Assert.AreEqual(expected(i), sign * CDbl(scores(i + 2, 1)), tolerance)
        Next
        Assert.AreEqual(0.0R, DirectCast(scores(10, 1), Double))
        Dim details = models.Single(Function(item) Equals(item.Values(0, 0), "Factorability Diagnostics")).Values
        Assert.AreEqual(0.0R, DirectCast(details(2, 1), Double))
        Assert.IsNull(details(3, 1))
        Assert.IsNull(details(4, 1))
        Assert.AreEqual(3, CInt(details(5, 1)))
        Assert.IsNull(details(6, 1))
    End Sub

    <TestMethod>
    Public Sub FactorWorksheetPlanOmitsBothUnavailableRegressionSections()
        Dim data As New DataObj
        data.DataImportRawMatrix(New Object(,) {{-1.0R, -1.0R, -2.0R, -2.0R}, {-1.0R, -1.0R, -2.0R, 0.0R},
            {-1.0R, 1.0R, 0.0R, -2.0R}, {-1.0R, 1.0R, 0.0R, 0.0R}, {1.0R, -1.0R, 0.0R, 0.0R},
            {1.0R, -1.0R, 0.0R, 2.0R}, {1.0R, 1.0R, 2.0R, 0.0R}, {1.0R, 1.0R, 2.0R, 2.0R}}, {"A", "B", "A+B", "A+C"})
        Dim options As New MultivariateFactorOptions With {
            .Extraction = FactorAnalysisExtractionMethod.PrincipalAxis,
            .Communality = FactorAnalysisCommunalityInitialization.One,
            .Retention = FactorAnalysisRetentionMethod.Fixed,
            .RetentionValue = 1,
            .Rotation = FactorAnalysisRotationMethod.None,
            .Scores = FactorAnalysisScoreMethod.Regression,
            .MaximumIterations = 2}
        Dim input = WindowsMultivariateWorkflowAdapter.Capture(MultivariateAnalysisKind.Factor, data)
        Dim request As New MultivariateFactorRequest(input, options)
        Dim model As New FactorAnalysis
        model.dataInputs(data.DataDbl, data.RowIds, data.varNames)
        request.Configure(model)
        model.Calculate()
        Assert.AreEqual("factor.regression-scores-rhs", model.ScoreAvailabilityCode)
        Dim projection = MultivariateFactorProjectionPolicy.Project(request, model)
        Assert.AreEqual(1, projection.ActualFactorCount)
        Assert.IsFalse(projection.Arrays.Single(Function(item) item.Role = "Scores").Shape.Available)
        Assert.IsFalse(projection.Arrays.Single(Function(item) item.Role = "ScoreCoefficientMatrix").Shape.Available)

        Dim deferred As New DeferredWorksheetWorkbook
        Dim worksheet = deferred.Add(request.ResultsSheetName)
        Dim report As New ProcessListofResultTables(projection.ProjectReport(model.wrapResults()).LegacyTables())
        report.writeToSheet(worksheet, True)
        Dim remaining As Long?, requested As Long, retained As Long, omitted As String = Nothing
        Dim plan = DeferredWorksheetWorkbook.PlanSheetValues(worksheet, remaining, requested, retained, omitted)
        Assert.IsNull(omitted)
        Dim models = plan.Select(Function(block) DirectCast(block.Artifact, OutputTableArtifact).Model).ToArray()
        Assert.IsFalse(models.Any(Function(item) Convert.ToString(item.Values(0, 0), CultureInfo.InvariantCulture).
            StartsWith("Factor Score", StringComparison.Ordinal)))
        Dim summary = models.Single(Function(item) Equals(item.Values(0, 0), "Factor Analysis Summary")).Values
        StringAssert.Contains(CStr(summary(5, 1)), model.ScoreAvailabilityReason)
        Dim details = models.Single(Function(item) Equals(item.Values(0, 0), "Factorability Diagnostics")).Values
        Assert.IsNull(details(3, 1))
        Assert.IsNull(details(4, 1))
        Assert.AreEqual(6, CInt(details(5, 1)))
        Assert.IsNull(details(6, 1))
    End Sub

    <TestMethod>
    Public Sub FactorWorksheetPlanPreservesRankThreeFitAcrossScoreMethods()
        Dim data = FactorRankInput(fullRank:=False)
        Dim expectedPattern As Double() = Nothing
        Dim expectedResidual As Double? = Nothing
        Dim expectedConvergence As Boolean? = Nothing
        For Each choice In FactorRankScoreMethods()
            Dim request = FactorRankRequest(data, FactorAnalysisExtractionMethod.PrincipalAxis, 1, choice)
            Dim fit = CalculateFactorRankCase(data, request)
            Assert.AreEqual(3, fit.NumericalRank, choice.ToString())
            Assert.AreEqual(1, fit.NumberOfFactors)
            Dim departure = fit.StructureMatrix(2, 0) - (fit.StructureMatrix(0, 0) + fit.StructureMatrix(1, 0)) / Math.Sqrt(2.0R)
            Assert.IsTrue(Math.Abs(departure) > 0.001R)
            Dim tables = PlanFactorResultTables(request, fit)
            Dim pattern = tables.Single(Function(item) CStr(item.Values(0, 0)).StartsWith("Rotated Pattern Matrix", StringComparison.Ordinal)).Values
            Assert.AreEqual(6, pattern.GetLength(0))
            Assert.AreEqual(2, pattern.GetLength(1))
            Dim sign = Math.Sign(CDbl(pattern(2, 1)))
            Assert.AreNotEqual(0, sign)
            Dim coefficients = Enumerable.Range(2, 4).Select(Function(row) sign * CDbl(pattern(row, 1))).ToArray()
            If expectedPattern Is Nothing Then
                expectedPattern = coefficients
                expectedResidual = fit.RMSR
                expectedConvergence = fit.ExtractionConverged
            Else
                For i As Integer = 0 To coefficients.Length - 1
                    Assert.AreEqual(expectedPattern(i), coefficients(i), 2.0E-12)
                Next
                Assert.AreEqual(expectedResidual.Value, fit.RMSR, 2.0E-12)
                Assert.AreEqual(expectedConvergence.Value, fit.ExtractionConverged)
            End If
            Dim summary = tables.Single(Function(item) Equals(item.Values(0, 0), "Factor Analysis Summary")).Values
            Dim scoreTables = tables.Where(Function(item) CStr(item.Values(0, 0)).StartsWith("Factor Score", StringComparison.Ordinal)).ToArray()
            If choice = FactorAnalysisScoreMethod.Regression Then
                Assert.AreEqual("factor.regression-scores-rhs", fit.ScoreAvailabilityCode)
                StringAssert.Contains(CStr(summary(5, 1)), fit.ScoreAvailabilityReason)
                Assert.AreEqual(0, scoreTables.Length)
            ElseIf choice = FactorAnalysisScoreMethod.Bartlett Then
                Assert.AreEqual("Bartlett", summary(5, 1))
                Assert.AreEqual(2, scoreTables.Length)
                Dim scores = scoreTables.Single(Function(item) Equals(item.Values(0, 0), "Factor Scores (Bartlett)")).Values
                CollectionAssert.AreEqual(Enumerable.Range(13, 8).ToArray(),
                    Enumerable.Range(2, 8).Select(Function(row) CInt(scores(row, 0))).ToArray())
            Else
                Assert.AreEqual("None", summary(5, 1))
                Assert.IsNull(fit.ScoreAvailabilityCode)
                Assert.AreEqual(0, scoreTables.Length)
            End If
        Next
    End Sub

    <TestMethod>
    Public Sub PrincipalComponentsFactorWorksheetRefusesBeyondRankAcrossScoreMethods()
        Dim deficient = FactorRankInput(fullRank:=False)
        Dim independent = FactorRankInput(fullRank:=True)
        For Each choice In FactorRankScoreMethods()
            Dim accepted = FactorRankRequest(deficient, FactorAnalysisExtractionMethod.PrincipalComponents, 3, choice)
            Dim three = CalculateFactorRankCase(deficient, accepted)
            Assert.AreEqual(3, three.NumericalRank, choice.ToString())
            Assert.AreEqual(3, three.NumberOfFactors)
            Assert.AreEqual(3, three.PatternMatrix.GetLength(1))
            If choice = FactorAnalysisScoreMethod.Regression Then
                Assert.AreEqual(3, three.Scores.GetLength(1))
            End If
            Dim overRank = FactorRankRequest(deficient, FactorAnalysisExtractionMethod.PrincipalComponents, 4, choice)
            Dim refused = Assert.ThrowsException(Of FactorRetentionRankException)(Sub() CalculateFactorRankCase(deficient, overRank))
            StringAssert.Contains(refused.Message, "exceed the numerical rank")
            StringAssert.Contains(refused.Message, "4")
            StringAssert.Contains(refused.Message, "3")

            Dim recovered = FactorRankRequest(independent, FactorAnalysisExtractionMethod.PrincipalComponents, 4, choice)
            Dim four = CalculateFactorRankCase(independent, recovered)
            Assert.AreEqual(4, four.NumericalRank, choice.ToString())
            Assert.AreEqual(4, four.NumberOfFactors)
            Dim pattern = PlanFactorResultTables(recovered, four).Single(
                Function(item) CStr(item.Values(0, 0)).StartsWith("Rotated Pattern Matrix", StringComparison.Ordinal))
            Assert.AreEqual(6, pattern.RowCount)
            Assert.AreEqual(5, pattern.ColumnCount)
        Next
    End Sub

    <TestMethod>
    Public Sub FactorWorksheetPlanRetainsThreeAtCumulativeEndpointInEitherVariableOrder()
        Dim original = FactorRankInput(fullRank:=False)
        Dim halfRoot = 1.0R / Math.Sqrt(2.0R)
        Dim expectedCorrelation(,) As Double = {{1.0R, 0.0R, halfRoot, halfRoot}, {0.0R, 1.0R, halfRoot, 0.0R},
            {halfRoot, halfRoot, 1.0R, 0.5R}, {halfRoot, 0.0R, 0.5R, 1.0R}}
        Const tolerance As Double = 2.0E-6
        For Each order In {New Integer() {0, 1, 2, 3}, New Integer() {1, 2, 0, 3}}
            Dim variableNames = order.Select(Function(i) original.varNames(i)).ToArray()
            Dim arranged(7, 3) As Object
            For i As Integer = 0 To 7
                For j As Integer = 0 To 3
                    arranged(i, j) = original.FinalData(i, order(j))
                Next
            Next
            Dim data As New DataObj
            data.DataImportRawMatrix(arranged, variableNames, firstSourceRow:=13)
            Dim request = FactorRankRequest(data, FactorAnalysisExtractionMethod.PrincipalComponents,
                100, FactorAnalysisScoreMethod.Regression, FactorAnalysisRetentionMethod.Variance)
            Dim fit = CalculateFactorRankCase(data, request)
            Assert.AreEqual(3, fit.NumericalRank, String.Join(", ", variableNames))
            Assert.AreEqual(3, fit.RuleSelectedFactors)
            Assert.AreEqual(3, fit.NumberOfFactors)

            Dim tables = PlanFactorResultTables(request, fit)
            Dim pattern = tables.Single(Function(item) CStr(item.Values(0, 0)).StartsWith("Rotated Pattern Matrix", StringComparison.Ordinal)).Values
            CollectionAssert.AreEqual(variableNames, Enumerable.Range(2, 4).Select(Function(row) CStr(pattern(row, 0))).ToArray())
            Assert.AreEqual(4, pattern.GetLength(1))
            For i As Integer = 0 To 3
                For j As Integer = 0 To 3
                    Dim product As Double = 0.0R
                    For factor As Integer = 1 To 3
                        product += CDbl(pattern(i + 2, factor)) * CDbl(pattern(j + 2, factor))
                    Next
                    Assert.AreEqual(expectedCorrelation(order(i), order(j)), product, tolerance)
                Next
            Next

            Dim variance = tables.Single(Function(item) Equals(item.Values(0, 0), "Variance Explained")).Values
            Assert.AreEqual(6, variance.GetLength(0))
            Assert.AreEqual(10, variance.GetLength(1))
            For i As Integer = 0 To 3
                Assert.AreEqual(i + 1, CInt(variance(i + 2, 0)))
                Assert.AreEqual(fit.InitialEigenvalues(i), CDbl(variance(i + 2, 1)))
            Next
            Assert.AreEqual(0.0R, CDbl(variance(5, 1)), tolerance)
            Assert.AreEqual(100.0R, CDbl(variance(4, 3)), tolerance)
            Assert.IsNull(variance(5, 4))
            Dim scores = tables.Single(Function(item) Equals(item.Values(0, 0), "Factor Scores (Regression)")).Values
            Assert.AreEqual(4, scores.GetLength(1))
            CollectionAssert.AreEqual(Enumerable.Range(13, 8).ToArray(),
                Enumerable.Range(2, 8).Select(Function(row) CInt(scores(row, 0))).ToArray())
        Next
    End Sub

    Private Shared Function FactorRankInput(fullRank As Boolean) As DataObj
        Dim raw(7, 3) As Object
        For i As Integer = 0 To 7
            Dim a = If((i And 4) = 0, -1.0R, 1.0R)
            Dim b = If((i And 2) = 0, -1.0R, 1.0R)
            Dim c = If((i And 1) = 0, -1.0R, 1.0R)
            raw(i, 0) = a : raw(i, 1) = b : raw(i, 2) = a + b + If(fullRank, a * b, 0.0R) : raw(i, 3) = a + c
        Next
        Dim data As New DataObj
        data.DataImportRawMatrix(raw, {"X1", "X2", "X3", "X4"}, firstSourceRow:=13)
        Return data
    End Function

    Private Shared Function FactorRankScoreMethods() As FactorAnalysisScoreMethod()
        Return {FactorAnalysisScoreMethod.None, FactorAnalysisScoreMethod.Bartlett, FactorAnalysisScoreMethod.Regression}
    End Function

    Private Shared Function FactorRankRequest(data As DataObj, extraction As FactorAnalysisExtractionMethod,
                                               value As Integer, scores As FactorAnalysisScoreMethod,
                                               Optional retention As FactorAnalysisRetentionMethod = FactorAnalysisRetentionMethod.Fixed) As MultivariateFactorRequest
        Dim options As New MultivariateFactorOptions With {
            .MatrixType = FactorAnalysisMatrixType.Correlation, .Extraction = extraction,
            .Communality = FactorAnalysisCommunalityInitialization.One, .Retention = retention,
            .RetentionValue = value, .Rotation = FactorAnalysisRotationMethod.None, .Scores = scores,
            .MaximumIterations = 250, .Epsilon = 0.000001R}
        Return New MultivariateFactorRequest(WindowsMultivariateWorkflowAdapter.Capture(MultivariateAnalysisKind.Factor, data), options)
    End Function

    Private Shared Function CalculateFactorRankCase(data As DataObj, request As MultivariateFactorRequest) As FactorAnalysis
        Dim model As New FactorAnalysis
        model.dataInputs(data.DataDbl, data.RowIds, data.varNames)
        request.Configure(model)
        model.Calculate()
        Return model
    End Function

    Private Shared Function PlanFactorResultTables(request As MultivariateFactorRequest, model As FactorAnalysis) As ResultTableOutputModel()
        Dim projection = MultivariateFactorProjectionPolicy.Project(request, model)
        Dim deferred As New DeferredWorksheetWorkbook
        Dim worksheet = deferred.Add(request.ResultsSheetName)
        Dim report As New ProcessListofResultTables(projection.ProjectReport(model.wrapResults()).LegacyTables())
        report.writeToSheet(worksheet, True)
        Dim remaining As Long?, requested As Long, retained As Long, omitted As String = Nothing
        Dim placements = DeferredWorksheetWorkbook.PlanSheetValues(worksheet, remaining, requested, retained, omitted)
        Assert.IsNull(omitted)
        Return placements.Select(Function(block) DirectCast(block.Artifact, OutputTableArtifact).Model).ToArray()
    End Function

    Private Shared Function RecordPcaWorksheet(transfers As List(Of Object(,))) As InteropExcel.Worksheet
        Dim range As InteropExcel.Range = Nothing
        Dim rangeState As New ChartDistributionAccessibilityTests.QqState
        rangeState.CallHandler =
            Function(kind, message)
                Select Case DirectCast(message.MethodBase, MethodInfo).Name
                    Case "get_Item", "get__Default", "Item", "_Default"
                        Return Tuple.Create(True, CObj(range))
                    Case "set_Value2"
                        transfers.Add(DirectCast(DirectCast(message.Args(message.ArgCount - 1), Object(,)).Clone(), Object(,)))
                        Return Tuple.Create(True, DirectCast(Nothing, Object))
                    Case Else
                        Throw New InvalidOperationException("Unexpected PCA worksheet range command " & message.MethodName)
                End Select
            End Function
        range = DirectCast(New ChartDistributionAccessibilityTests.QqProxy(GetType(InteropExcel.Range), rangeState).GetTransparentProxy(), InteropExcel.Range)
        Dim sheetState As New ChartDistributionAccessibilityTests.QqState
        sheetState.CallHandler =
            Function(kind, message)
                Select Case DirectCast(message.MethodBase, MethodInfo).Name
                    Case "get_Cells", "get_Range", "Range"
                        Return Tuple.Create(True, CObj(range))
                    Case Else
                        Throw New InvalidOperationException("Unexpected PCA worksheet command " & message.MethodName)
                End Select
            End Function
        Return DirectCast(New ChartDistributionAccessibilityTests.QqProxy(GetType(InteropExcel.Worksheet), sheetState).GetTransparentProxy(), InteropExcel.Worksheet)
    End Function

    <DataTestMethod><DataRow(True, True, "1/2/2026", "True", "6")>
    <DataRow(True, False, "1/2/2026", "True", "(missing)")>
    <DataRow(False, True, "1/2/2026", "True", "Row 6")>
    Public Sub NativeValueLabelFormattingRetainsDateBooleanAndBlankPolicies(pca As Boolean, rowLabel As Boolean,
                                                                            dateText As String, booleanText As String, blankText As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US")
            Dim labels = Ui11PCA.ReadAuxiliaryLabels({2, 4, 6}, 8, pca, rowLabel, Nothing,
                Function(row, column) If(row = 2, DirectCast(New DateTime(2026, 1, 2), Object), If(row = 4, DirectCast(True, Object), Nothing)))
            CollectionAssert.AreEqual({dateText, booleanText, blankText}, labels)
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub AuxiliaryQuotaFailurePreventsDataAndPointPayloadReads()
        Dim reads As Integer
        Dim planned As String()() = {New String() {"A1:A5000"}}
        Dim operation As New WindowsImportOperation(1,
            Function(index)
                reads += 1
                Return CoreDataTable.FromObjectMatrix(New Object(,) {{1.0}}, {"x"})
            End Function, Nothing, planned)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() operation.AddAuxiliaryRange(5001, 1))
        Assert.ThrowsException(Of InvalidOperationException)(Function() operation.Acquire(0))
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub PointSourceBecomingStaleStopsBeforeNextLabel()
        Dim reads As Integer, stale As Boolean
        Assert.ThrowsException(Of ArgumentException)(
            Function() Ui11PCA.ReadAuxiliaryLabels({2, 5, 9}, 7, False, True,
                Sub()
                    If stale Then Throw New ArgumentException("Selected worksheet changed.")
                End Sub,
                Function(row, column)
                    reads += 1
                    stale = True
                    Return "first"
                End Function))
        Assert.AreEqual(1, reads)
    End Sub

    <DataTestMethod><DataRow("A:A", "B:B", "C:C")><DataRow("$A:$A", "$B:$B", "$C:$C")>
    <DataRow("A1:A1048576", "B1:B1048576", "C1:C1048576")><DataRow("A3:A7", "B4:B8", "C4:C7")>
    Public Sub XyzMainRolesKeepQuotedOwnerPhysicalRowsAndLabelOrder(x As String, y As String, z As String)
        Const qualifier As String = "'[Selected.xlsx]O''Brien, Plot!Data'!"
        Dim characters As Integer
        Dim reference = Ui3XYZplot.BuildPlotInputReference(qualifier & x, qualifier & y, qualifier & z,
            qualifier & "D:D", qualifier & "E:E", "Selected.xlsx", characters)
        Dim columns = WindowsInputRanges.Columns(reference)
        Assert.AreEqual(2, characters)
        CollectionAssert.AreEqual({4, 5, 1, 2, 3}, columns.Select(Function(c) c.StartColumn).ToArray())
        Assert.IsTrue(columns.All(Function(c) c.WorkbookName = "Selected.xlsx" AndAlso c.WorksheetName = "O'Brien, Plot!Data"))
        Assert.AreEqual(If(x = "A3:A7", 3, 1), columns(2).StartRow)
        Assert.AreEqual(If(y = "B4:B8", 4, 1), columns(3).StartRow)
        Assert.AreEqual(If(z = "C4:C7", 7, SpreadsheetRangeAddress.ExcelMaxRows), columns(4).EndRow)
    End Sub

    <DataTestMethod><DataRow("'[Other.xlsx]Data'!A:A", "'Data'!B:B", "'Data'!C:C")>
    <DataRow("'Data'!A:A", "'Wrong'!B:B", "'Data'!C:C")>
    <DataRow("'Data'!A:B", "'Data'!C:C", "'Data'!D:D")>
    Public Sub XyzMainShapeAndIdentityFailuresAreSpecificBeforeRead(x As String, y As String, z As String)
        Dim characters As Integer
        Assert.ThrowsException(Of ArgumentException)(Function() Ui3XYZplot.BuildPlotInputReference(x, y, z, "", "", "Selected.xlsx", characters))
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub XyzPhysicalAcquisitionFeedsExactRetainedPointsAndChartGeometry(whole As Boolean)
        Dim selection = If(whole, {"A:A", "B:B", "C:C", "D:D", "E:E"},
            {"A1:A7", "B1:B7", "C1:C7", "D1:D7", "E1:E7"})
        Dim characters As Integer
        Dim reference = Ui3XYZplot.BuildPlotInputReference("'Data'!" & selection(0), "'Data'!" & selection(1),
            "'Data'!" & selection(2), "'Data'!" & selection(3), "'Data'!" & selection(4), "Selected.xlsx", characters)
        Dim addresses = WindowsInputRanges.Columns(reference).Select(Function(area)
            Dim letter = SpreadsheetRangeAddress.ColumnLetters(area.StartColumn)
            Return letter & area.StartRow & ":" & letter & area.EndRow
        End Function).ToArray()
        Dim planned = ExcelDnaDataImporter.PlanImportSelections({addresses}, {True},
            Function(role, address) If(address.StartsWith("C", StringComparison.Ordinal), 7, 6))
        Dim matrix As Object(,) = {{"x", "y", "z", "group", "label"},
            {10.0, 100.0, 1000.0, "A", "r2"}, {20.0, Nothing, 2000.0, "A", "r3"},
            {30.0, 300.0, 3000.0, "B", "r4"}, {40.0, 400.0, 4000.0, "B", Nothing},
            {50.0, 500.0, 5000.0, "A", "r6"}, {Nothing, Nothing, 6000.0, Nothing, Nothing}}
        Dim operation As New WindowsImportOperation(1,
            Function(index) ExcelDnaDataImporter.ImportPhysicalSelection(reference, planned(index),
                Function(requested)
                    Dim ranges As New SpreadsheetRangeSelection With {.SelectionId = "xyz-whole-bounded"}
                    For Each address In requested
                        ranges.Ranges.Add(SpreadsheetRangeReference.FromAddress(address, "Data", "Selected.xlsx"))
                    Next
                    Return ExcelDnaSharedApplicationAdapter.SnapshotSelection(ranges,
                        Function(area)
                            Dim values(area.RowCount - 1, 0) As Object
                            For row = 0 To area.RowCount - 1
                                values(row, 0) = matrix(area.StartRow + row - 1, area.StartColumn - 1)
                            Next
                            Return ExcelDnaSharedApplicationAdapter.SnapshotValues(area, values, Function(row, column) "General", Nothing, SpreadsheetDateSystem.Excel1900)
                        End Function)
                End Function), Nothing, planned)
        Dim acquired As New DataObj()
        operation.ImportInto(0, acquired, characters)
        CollectionAssert.AreEqual({2, 4, 6}, acquired.RowIds)
        Dim x = Enumerable.Range(0, acquired.nRows).Select(Function(row) CDbl(acquired.FinalData(row, 2))).ToArray()
        Dim y = Enumerable.Range(0, acquired.nRows).Select(Function(row) CDbl(acquired.FinalData(row, 3))).ToArray()
        Dim z = Enumerable.Range(0, acquired.nRows).Select(Function(row) CDbl(acquired.FinalData(row, 4))).ToArray()
        Dim labels = Enumerable.Range(0, acquired.nRows).Select(Function(row) CStr(acquired.FinalData(row, 1))).ToArray()
        Dim groups = Enumerable.Range(0, acquired.nRows).Select(Function(row) CStr(acquired.FinalData(row, 0))).ToArray()
        CollectionAssert.AreEqual({10.0, 30.0, 50.0}, x)
        CollectionAssert.AreEqual({100.0, 300.0, 500.0}, y)
        CollectionAssert.AreEqual({1000.0, 3000.0, 5000.0}, z)
        CollectionAssert.AreEqual({"r2", "r4", "r6"}, labels)
        CollectionAssert.AreEqual({"A", "B", "A"}, groups)
        Dim actual As New graphics.XYZscatter(), expected As New graphics.XYZscatter()
        actual.dataInputs(x, y, z) : actual.SetDataLabels(labels) : actual.SetGroups(groups)
        expected.dataInputs({10.0, 30.0, 50.0}, {100.0, 300.0, 500.0}, {1000.0, 3000.0, 5000.0})
        expected.SetDataLabels({"r2", "r4", "r6"}) : expected.SetGroups({"A", "B", "A"})
        For Each chart In {actual, expected}
            chart.rotationAndZoomInputs(0, 50, 50, 120, 60)
            XyzAndScatterGeometryCompatibilityTests.Invoke(chart, "get_rotations")
            chart.normalizedData()
        Next
        For Each field In {"xs_norm_data", "ys_norm_data", "error_bars"}
            CollectionAssert.AreEqual(XyzAndScatterGeometryCompatibilityTests.Field(Of Double())(expected, field),
                XyzAndScatterGeometryCompatibilityTests.Field(Of Double())(actual, field))
        Next
        Dim evidence = ExcelDnaDataImporter.GetPhysicalImportEvidence(acquired.CoreTable)
        Assert.AreEqual(4, evidence.Data.SourceAt(0, 0).WorksheetColumn)
        Assert.AreEqual(3, evidence.Data.SourceAt(0, 4).WorksheetColumn)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub XyzObjectAndFrameInputsKeepIndependentExtentsWithCombinedPreflight(whole As Boolean)
        Dim mainSelections As String()() = {If(whole, {"A:A", "B:B", "C:C"}, {"A1:A5", "B1:B5", "C1:C5"})}
        Dim objectSelections As String()() = {If(whole, {"F:F", "G:G", "H:H", "I:I", "J:J"}, {"F1:F2", "G1:G2", "H1:H2", "I1:I2", "J1:J2"})}
        Dim frameSelections As String()() = {If(whole, {"L:L", "M:M", "N:N", "O:O", "P:P", "Q:Q"}, {"L1:L3", "M1:M3", "N1:N3", "O1:O3", "P1:P3", "Q1:Q3"})}
        Dim mainPlan = ExcelDnaDataImporter.PlanImportSelections(mainSelections, {True}, Function(role, address) 5)
        Dim objectPlan = ExcelDnaDataImporter.PlanImportSelections(objectSelections, {True}, Function(role, address) 2)
        Dim framePlan = ExcelDnaDataImporter.PlanImportSelections(frameSelections, {True}, Function(role, address) 3)
        Dim reads As New List(Of String)
        Dim makeOperation As Func(Of String, String()(), WindowsImportOperation) =
            Function(name, plan) New WindowsImportOperation(1,
                Function(index)
                    reads.Add(name)
                    Return CoreDataTable.FromObjectMatrix(New Object(,) {{1.0}}, {"x"})
                End Function, Nothing, plan)
        Dim main = makeOperation("main", mainPlan), objects = makeOperation("objects", objectPlan), frames = makeOperation("frames", framePlan)
        Ui3XYZplot.AddPlotAuxiliaryBudget(main, objects)
        Ui3XYZplot.AddPlotAuxiliaryBudget(main, frames)
        Assert.AreEqual(0, reads.Count)
        CollectionAssert.AreEqual({"A1:A5", "B1:B5", "C1:C5"}, main.PlannedSelection(0))
        Assert.AreEqual("F1:F2", objects.PlannedSelection(0)(0))
        Assert.AreEqual("L1:L3", frames.PlannedSelection(0)(0))
        'Animation reads frame settings first; no bound may depend on that payload.
        frames.Acquire(0) : main.Acquire(0) : objects.Acquire(0)
        CollectionAssert.AreEqual({"frames", "main", "objects"}, reads)
    End Sub

    <TestMethod>
    Public Sub OversizeLastAnimationRoleCannotExposeMainOrObjectPayload()
        Dim reads As Integer
        Dim create As Func(Of String()(), WindowsImportOperation) =
            Function(plan) New WindowsImportOperation(1,
                Function(index)
                    reads += 1
                    Return CoreDataTable.FromObjectMatrix(New Object(,) {{1.0}}, {"x"})
                End Function, Nothing, plan)
        Dim main = create({New String() {"A1:A2000", "B1:B2000", "C1:C2000"}})
        Dim objects = create({New String() {"F1:F2", "G1:G2", "H1:H2", "I1:I2", "J1:J2"}})
        Dim frames = create({New String() {"L1:L700", "M1:M700", "N1:N700", "O1:O700", "P1:P700", "Q1:Q700"}})
        Ui3XYZplot.AddPlotAuxiliaryBudget(main, objects)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() Ui3XYZplot.AddPlotAuxiliaryBudget(main, frames))
        Assert.AreEqual(0, reads)
    End Sub

    <TestMethod>
    Public Sub AuxiliaryLabelCoordinatesAreFrozenBeforeAnyCheckpointCallback()
        Dim selected = New Integer() {21, 24}, observed As New List(Of Integer)
        Dim labels = Ui11PCA.ReadAuxiliaryLabels(selected, 2, True, False,
            Sub()
                selected(0) = 1000
                selected(1) = 2000
            End Sub,
            Function(row, column)
                observed.Add(row)
                Assert.AreEqual(2, column)
                Return "row-" & row.ToString(Globalization.CultureInfo.InvariantCulture)
            End Function)
        CollectionAssert.AreEqual(New Integer() {21, 24}, observed)
        CollectionAssert.AreEqual(New String() {"row-21", "row-24"}, labels)
        Dim reads As Integer
        Assert.ThrowsException(Of ArgumentException)(Sub() Ui11PCA.ReadAuxiliaryLabels({0}, 2, False, False, Nothing,
            Function(row, column)
                reads += 1
                Return Nothing
            End Function))
        Assert.AreEqual(0, reads)
    End Sub
End Class
