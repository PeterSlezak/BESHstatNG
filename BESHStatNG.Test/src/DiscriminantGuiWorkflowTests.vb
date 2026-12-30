Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports ExcelDna.Integration
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class DiscriminantGuiWorkflowTests
    <DataTestMethod>
    <DataRow("en-US", "1.5")>
    <DataRow("sk-SK", "1,5")>
    Public Sub TypedClassesAndLocalizedPredictorsReachTheExistingFit(stringCulture As String, numericPredictor As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(stringCulture)
            Dim keys As Object() = {1.0, "001", "A", "a", "Ž", "ž", 1.5}
            Dim source = New NativeFixture(keys.Concat(keys).ToArray())
            source.Data(3, 1) = numericPredictor
            Dim options = Defaults()
            options.Model.Priors = DiscriminantPriorMode.UserSpecified
            source.Run(options, "1.5=7; ž=6; Ž=5; a=4; A=3; 001=2; 1=1")
            CollectionAssert.AreEqual(New String() {"1", "001", "A", "a", "Ž", "ž", "1.5"}, source.Model.GroupLabels)
            Assert.AreEqual(1.5, source.Model.PreparedData.ActiveOriginalData(2, 0), 0.000000000001)
            Assert.AreEqual(numericPredictor, source.Original(2, 1))
            Assert.AreEqual("1", source.Original(0, 1))
            Assert.AreEqual(0.25, source.Model.GroupStatistics.Last().PriorProbability, 0.000000000001)
            Assert.AreEqual(1, source.Publications)
            Assert.AreEqual(source.Data.Length, source.Reads)
            CollectionAssert.AreEqual(New String() {"Q", "M"}, source.Projection.Request.Predictors.
                Select(Function(column) column.Name).ToArray())
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <DataTestMethod>
    <DataRow(True)>
    <DataRow(False)>
    Public Sub RetainedClassCollisionsRefuseBeforeFitAndExcludedCollisionAllowsRetry(numeric As Boolean)
        Dim canonical As Object = If(numeric, CType(1.0, Object), "A")
        Dim collision = If(numeric, "1", " A ")
        Dim source = New NativeFixture({canonical, "B", collision, "B", canonical, "B"})
        Dim options = Defaults()
        options.Model.Missing = ClusterMissingValuePolicy.ListwiseDeletion
        Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() source.Run(options))
        Assert.AreEqual("discriminant.class-collision", refusal.Report.Issues(0).Code)
        Assert.AreEqual(8, refusal.Report.Issues(0).WorksheetColumn)
        StringAssert.Contains(WindowsDiscriminantWorkflowAdapter.DescribeIssue(refusal.Report.Issues(0)), "H13")
        StringAssert.Contains(WindowsDiscriminantWorkflowAdapter.DescribeIssue(refusal.Report.Issues(0)), "H15")
        Assert.AreEqual(0, source.Publications)
        Assert.IsNull(source.Model)
        Assert.AreEqual(source.Data.Length, source.Reads)

        source.Data(3, 1) = Nothing
        source.Run(options)
        CollectionAssert.AreEqual(New String() {If(numeric, "1", "A"), "B"}, source.Model.GroupLabels)
        CollectionAssert.AreEqual(New Integer() {3}, source.Model.PreparedData.RemovedOriginalIndices)
        Assert.AreEqual(15, source.Projection.Observations(2).SourceRowId.Value)
        Assert.AreEqual(1, source.Publications)
        Assert.AreEqual(2 * source.Data.Length, source.Reads)
    End Sub

    <DataTestMethod>
    <DataRow("", "discriminant.prior-missing")>
    <DataRow("001=1; 001 =2; Ž=3", "discriminant.prior-duplicate")>
    <DataRow("001=1; Ž=3; Other=2", "discriminant.prior-unknown")>
    <DataRow("001=1", "discriminant.prior-missing")>
    <DataRow("001=0; Ž=3", "discriminant.prior-weight")>
    <DataRow("001=-1; Ž=3", "discriminant.prior-weight")>
    <DataRow("001=NaN; Ž=3", "discriminant.prior-weight")>
    <DataRow("001=Infinity; Ž=3", "discriminant.prior-weight")>
    <DataRow("001=1e308; Ž=1e308", "discriminant.prior-sum")>
    <DataRow("001=1e-300; Ž=1e308", "discriminant.prior-sum")>
    <DataRow("=1; Ž=3", "discriminant.prior-format")>
    Public Sub WindowsOriginalPriorEntriesCannotOverwriteOrHideInvalidDefinitions(text As String, code As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US")
            Dim source = New NativeFixture({"001", "Ž", "001", "Ž", "001", "Ž"})
            Dim options = Defaults()
            options.Model.Priors = DiscriminantPriorMode.UserSpecified
            Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() source.Run(options, text))
            Assert.IsTrue(refusal.Report.Issues.Any(Function(issue) issue.Code = code))
            Assert.AreEqual(0, source.Publications)
            Assert.IsNull(source.Model)
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub WindowsPriorsMapByRetainedClassAndKeepOriginalCasewiseRows()
        Dim source = New NativeFixture({"001", "Ž", "001", "Ž", "001", "Ž"})
        source.Data(3, 1) = Nothing
        Dim options = Defaults()
        Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() source.Run(options))
        Assert.AreEqual("discriminant.missing", refusal.Report.Issues(0).Code)
        Assert.AreEqual(15, refusal.Report.Issues(0).WorksheetRow)
        Assert.AreEqual(0, source.Publications)
        options.Model.Missing = ClusterMissingValuePolicy.ListwiseDeletion
        options.Model.Folds = 1 'Inactive fold settings cannot coerce or block the current selection.
        For Each choice In {DiscriminantPriorMode.ProportionalToGroupSizes, DiscriminantPriorMode.Equal, DiscriminantPriorMode.UserSpecified}
            options.Model.Priors = choice
            source.Run(options, If(choice = DiscriminantPriorMode.UserSpecified, "Ž:9" & vbLf & "001=3", "unused invalid prior"))
            Dim expected = If(choice = DiscriminantPriorMode.ProportionalToGroupSizes, 0.4,
                If(choice = DiscriminantPriorMode.Equal, 0.5, 0.25))
            Assert.AreEqual(expected, source.Model.GroupStatistics(0).PriorProbability, 0.000000000001)
            Assert.AreEqual(1 - expected, source.Model.GroupStatistics(1).PriorProbability, 0.000000000001)
            CollectionAssert.AreEqual(New String() {"001", "Ž"}, source.Model.GroupLabels)
            CollectionAssert.AreEqual(New Integer() {13, 14, 16, 17, 18}, source.Projection.Observations.
                Where(Function(item) item.ActiveOrdinal.HasValue).Select(Function(item) item.SourceRowId.Value).ToArray())
            Assert.AreEqual(6, source.Original.GetLength(0))
            Assert.IsNull(source.Original(2, 1))
            Assert.AreEqual("Repeated", source.Model.PreparedData.ActiveRowLabels(0))
            Assert.AreEqual("Repeated", source.Model.PreparedData.ActiveRowLabels(1))
        Next
        Assert.AreEqual(3, source.Publications)

        Dim reordered = New NativeFixture({"Ž", "001", "Ž", "001", "Ž"})
        reordered.Run(options, "001=3; Ž=9")
        CollectionAssert.AreEqual(New String() {"Ž", "001"}, reordered.Model.GroupLabels)
        Assert.AreEqual(0.75, reordered.Model.GroupStatistics(0).PriorProbability, 0.000000000001)
        Assert.AreEqual(0.25, reordered.Model.GroupStatistics(1).PriorProbability, 0.000000000001)
    End Sub

    <DataTestMethod>
    <DataRow(DiscriminantAnalysisMethod.Linear)>
    <DataRow(DiscriminantAnalysisMethod.Quadratic)>
    Public Sub WindowsKFoldPreflightUsesConfirmedBudgetPrefixAndKeepsExplicitZero(method As DiscriminantAnalysisMethod)
        Dim source = New NativeFixture({"A", "B", "A", "B", "A", "B", "B", "B", "A"})
        Dim options = Defaults()
        options.Model.Method = method
        options.Model.Validation = DiscriminantValidationMode.KFold
        options.Model.Folds = 2
        options.Model.Stratified = False
        options.Model.Seed = 0
        Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() source.Run(options, limit:=27))
        Assert.AreEqual("discriminant.fold-count", refusal.Report.Issues(0).Code)
        Assert.AreEqual(1, source.PrefixConfirmations)
        Assert.AreEqual(0, source.Publications)
        Assert.AreEqual(27, source.Reads)
        options.Model.Folds = 3
        options.Model.Stratified = True
        source.Run(options, limit:=27)
        Assert.AreEqual(2, source.PrefixConfirmations)
        Assert.AreEqual(1, source.Publications)
        Assert.IsNotNull(source.Model.ValidationClassification)
        Assert.AreEqual(3, source.Projection.ValidationRequest.Options.Folds)
        Assert.AreEqual(0, source.Projection.ValidationRequest.Options.Seed)
        Assert.IsTrue(source.Projection.ValidationRequest.HasExplicitSeed)
        Assert.AreEqual(8, source.Original.GetLength(0))
    End Sub

    <DataTestMethod>
    <DataRow(1.0, False)>
    <DataRow(2.0, True)>
    <DataRow(1000.0, True)>
    <DataRow(1001.0, False)>
    <DataRow(2.5, False)>
    Public Sub WindowsActiveFoldFieldRequiresWholeValueWithinBounds(value As Double, valid As Boolean)
        If valid Then
            Assert.AreEqual(CInt(value), WindowsDiscriminantWorkflowAdapter.ActiveFoldCount(CDec(value)))
        Else
            Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                Sub() WindowsDiscriminantWorkflowAdapter.ActiveFoldCount(CDec(value)))
            Assert.AreEqual("discriminant.folds", refusal.Report.Issues(0).Code)
        End If
    End Sub

    <TestMethod>
    Public Sub WindowsRawWorksheetErrorSurvivesLegacyAcquisitionAndStopsPublication()
        Dim source = New NativeFixture({"A", "B", "A", "B", "A", "B"})
        source.Data(3, 1) = ExcelError.ExcelErrorDiv0
        Dim options = Defaults()
        options.Model.Missing = ClusterMissingValuePolicy.ListwiseDeletion
        Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() source.Run(options))
        Assert.AreEqual("discriminant.cell-error", refusal.Report.Issues(0).Code)
        StringAssert.Contains(WindowsDiscriminantWorkflowAdapter.DescribeIssue(refusal.Report.Issues(0)), "Q15")
        Assert.AreEqual(0, source.Publications)
    End Sub

    <TestMethod>
    Public Sub WindowsObservationLabelErrorsRefuseBeforeWorkbookPublication()
        Dim source = New NativeFixture({"A", "B", "A", "B", "A", "B"})
        Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Sub() source.Run(Defaults(), readLabels:=
                Function(rows) Ui11PCA.ReadAuxiliaryLabels(rows, 20, False, True, Nothing,
                    Function(row, column) If(row = 15, CType(ExcelError.ExcelErrorDiv0, Object), "Same"),
                    validateRaw:=AddressOf WindowsDiscriminantWorkflowAdapter.ValidateObservationLabel)))
        Assert.AreEqual("discriminant.cell-error", refusal.Report.Issues(0).Code)
        Assert.AreEqual("options.label", refusal.Report.Issues(0).FieldPath)
        StringAssert.Contains(WindowsDiscriminantWorkflowAdapter.DescribeIssue(refusal.Report.Issues(0)), "T15")
        Assert.AreEqual(0, source.Publications)
    End Sub

    <TestMethod>
    Public Sub WindowsNoncontiguousCapturedRowsAndDisplacedPredictorColumnsSurviveFit()
        Dim source = New NativeFixture({"A", "B", "A", "B", "A", "B"})
        Dim data = CoreDataTable.FromObjectMatrix(source.Data, {"Class", "Q", "M"}, firstSourceRow:=12,
            sourceInfo:=New DataSourceInfo With {.SheetName = "Fixture", .Address = "H12:H35,Q14:Q37,M16:M39"})
        data.RowIds = {12, 13, 16, 20, 23, 28, 35}
        Dim address = {"H12:H35", "Q14:Q37", "M16:M39"}
        Dim frame = WindowsDiscriminantWorkflowAdapter.CaptureFrame(data, address, "Fixture.xlsx", "book", "sheet", True)
        Assert.AreEqual(20, frame.Cell(3, 0).WorksheetRow)
        Assert.AreEqual(22, frame.Cell(3, 1).WorksheetRow)
        Assert.AreEqual(17, frame.Cell(3, 1).WorksheetColumn)
        Assert.AreEqual(24, frame.Cell(3, 2).WorksheetRow)
        Assert.AreEqual(13, frame.Cell(3, 2).WorksheetColumn)
        Dim acquisition = New WindowsImportOperation(1, Function(index) data, Nothing, {address})
        Dim count = 0
        WindowsDiscriminantWorkflowAdapter.Run(acquisition, Defaults(), "", "Fixture.xlsx", "book", "sheet",
            Function(rows) rows.Select(Function(row) "Repeat").ToArray(),
            Sub(model, projection, original, groups)
                count += 1
                CollectionAssert.AreEqual(New Integer() {13, 16, 20, 23, 28, 35}, projection.Observations.
                    Select(Function(item) item.SourceRowId.Value).ToArray())
                CollectionAssert.AreEqual(New String() {"A", "B"}, model.GroupLabels)
                Assert.AreEqual(6, original.GetLength(0))
            End Sub)
        Assert.AreEqual(1, count)
    End Sub

    <TestMethod>
    Public Sub WindowsDeferredWorksheetKeepsClassificationAndOriginalOrdinals()
        Const origin As Double = 1.0E9
        Dim cells As Object(,) = {{"Class", "Reading"}, {"A", origin - 2.0}, {"B", origin}, {"A", origin - 1.0},
            {"B", origin + 1.0}, {"A", origin}, {"B", origin + 2.0}}
        Dim native = CoreDataTable.FromObjectMatrix(cells, {"Class", "Reading"}, firstSourceRow:=12,
            sourceInfo:=New DataSourceInfo With {.SheetName = "Fixture", .Address = "B12:C18"})
        Dim addresses = {"B12:B18", "C12:C18"}
        Dim operation = New WindowsImportOperation(1, Function(index) native, Nothing, {addresses})
        Dim options = Defaults()
        options.Model.Priors = DiscriminantPriorMode.Equal
        options.Model.Regularization = 0
        options.Model.Validation = DiscriminantValidationMode.LeaveOneOut
        WindowsDiscriminantWorkflowAdapter.Run(operation, options, "", "Fixture.xlsx", "book", "sheet",
            Function(rows) rows.Select(Function(row) "Repeat").ToArray(),
            Sub(fit, projection, original, groups)
                Dim windows As New DeferredWorksheetWorkbook
                Dim data = windows.Add(projection.Request.DataSection.SheetName)
                WindowsMultivariateWorkflowAdapter.WriteDiscriminantData(data, original, groups, projection)
                Dim report = windows.Add(projection.Request.ResultsSheetName)
                Dim tables As New ProcessListofResultTables(projection.ProjectReport(fit.wrapResults()).LegacyTables())
                tables.writeToSheet(report, True)

                Dim remaining As Long?, requested As Long, retained As Long, omitted As String = Nothing
                Dim dataPlan = DeferredWorksheetWorkbook.PlanSheetValues(data, remaining, requested, retained, omitted)
                Dim source = DirectCast(dataPlan.Single().Artifact, OutputTableArtifact).Model.Values
                Assert.AreEqual("Row label", source(0, 0))
                Assert.AreEqual("Repeat", source(1, 0))
                Assert.AreEqual(origin - 2.0, CDbl(source(1, 2)), 1.0E-12)
                Dim reportPlan = DeferredWorksheetWorkbook.PlanSheetValues(report, remaining, requested, retained, omitted)
                Assert.IsNull(omitted)
                Dim models = reportPlan.Select(Function(block) DirectCast(block.Artifact, OutputTableArtifact).Model.Values).ToArray()
                Dim training = models.Single(Function(grid) Equals(grid(0, 0), "Training Casewise Classification"))
                Dim validation = models.Single(Function(grid) Equals(grid(0, 0), "Validation Casewise Classification"))
                Dim confusion = models.Single(Function(grid) Equals(grid(0, 0), "Training Classification Matrix (Resubstitution)"))
                Dim canonical = models.Single(Function(grid) Equals(grid(0, 0), "Canonical Discriminant Functions Summary"))
                Assert.AreEqual(9, training.GetLength(1))
                Assert.AreEqual("A", training(2, 3))
                Assert.AreEqual(1.0 / (1.0 + Math.Exp(-4.0)), CDbl(training(2, 4)), 1.0E-12)
                Assert.AreEqual(2, training(3, 0))
                Assert.AreEqual("Repeat", training(3, 1))
                Assert.AreEqual("A", training(3, 3))
                Assert.AreEqual(0.5, CDbl(training(3, 4)), 1.0E-12)
                Assert.AreEqual(13, projection.Validation.Cases(0).SourceRowId.Value)
                Assert.AreEqual(1, validation(2, 0))
                Assert.AreEqual(0.9828759666842724, CDbl(validation(2, 4)), 1.0E-12)
                Assert.AreEqual(2.7, CDbl(validation(2, 7)), 1.0E-12)
                Assert.AreEqual(10.8, CDbl(validation(2, 8)), 1.0E-12)
                Assert.AreEqual(3.0, CDbl(confusion(2, 1)), 1.0E-12)
                Assert.AreEqual(0.0, CDbl(confusion(2, 2)), 1.0E-12)
                Assert.AreEqual(1.0, CDbl(confusion(3, 1)), 1.0E-12)
                Assert.AreEqual(2.0, CDbl(confusion(3, 2)), 1.0E-12)
                Assert.AreEqual(3, canonical.GetLength(0))
                Assert.AreEqual(5, canonical.GetLength(1))
                Assert.AreEqual(1.5, CDbl(canonical(2, 1)), 1.0E-12)
                Assert.AreEqual(Math.Sqrt(3.0 / 5.0), CDbl(canonical(2, 2)), 1.0E-12)
                Assert.AreEqual(1.0, CDbl(canonical(2, 3)), 1.0E-12)
                Assert.AreEqual(2.0 / 5.0, CDbl(canonical(2, 4)), 1.0E-12)
            End Sub)

        Dim feasible = New NativeFixture({"A", "B", "A", "B", "A", "B", "A", "B"})
        options.Model.Validation = DiscriminantValidationMode.KFold
        options.Model.Folds = 2
        options.Model.Seed = 0
        Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() feasible.Run(options))
        Dim issue = refusal.Report.Issues.Single()
        Assert.AreEqual("discriminant.fit-split", issue.Code)
        Dim explanation = WindowsDiscriminantWorkflowAdapter.DescribeIssue(issue)
        StringAssert.Contains(explanation, "split 1")
        StringAssert.Contains(explanation, "class 2")
        StringAssert.Contains(explanation, "Effective seed 0.")
        Assert.IsFalse(explanation.Contains(vbLf))
        Assert.AreEqual(0, feasible.Publications)
        options.Model.Stratified = True
        feasible.Run(options)
        Assert.AreEqual(1, feasible.Publications)
    End Sub

    Private Shared Function Defaults() As DiscriminantInputAnalysisOptions
        Return New DiscriminantInputAnalysisOptions With {.GroupingColumnIndex = 0}
    End Function

    Private NotInheritable Class NativeFixture
        Friend ReadOnly Data As Object(,)
        Friend Property Reads As Integer
        Friend Property Publications As Integer
        Friend Property PrefixConfirmations As Integer
        Friend Property Model As DiscriminantAnalysis
        Friend Property Projection As MultivariateDiscriminantProjection
        Friend Property Original As Object(,)

        Friend Sub New(groups As Object())
            Dim matrix(groups.Length, 2) As Object
            Data = matrix
            Data(0, 0) = "Class"
            Data(0, 1) = "Q"
            Data(0, 2) = "M"
            For index = 0 To groups.Length - 1
                Data(index + 1, 0) = groups(index)
                Data(index + 1, 1) = CDbl(index + 1)
                Data(index + 1, 2) = CDbl(index + (index Mod 3))
            Next
        End Sub

        Friend Sub Run(options As DiscriminantInputAnalysisOptions, Optional priors As String = "", Optional limit As Long? = Nothing,
                       Optional readLabels As Func(Of Integer(), String()) = Nothing)
            Dim last = (11 + Data.GetLength(0)).ToString(CultureInfo.InvariantCulture)
            Dim addresses = {"H12:H" & last, "Q12:Q" & last, "M12:M" & last}
            Dim acquisition As WindowsImportOperation = Nothing
            acquisition = New WindowsImportOperation(1,
                Function(index)
                    Dim prefix As WorksheetCellPrefix = Nothing
                    Dim acquired = ExcelDnaDataImporter.ImportLegacySelection("Fixture", addresses, "Fixture",
                        Function(column, row)
                            Reads += 1
                            Return Data(row - 1, column)
                        End Function, allowance:=New WorksheetCellAllowance(limit), extract:=prefix,
                        preserveTypedCells:=True)
                    If prefix.WasTruncated Then acquisition.InputWarning = prefix.Describe("Fixture")
                    Return acquired
                End Function, Nothing, {addresses})
            If readLabels Is Nothing Then readLabels = Function(rowIds) rowIds.Select(Function(row) "Repeated").ToArray()
            WindowsDiscriminantWorkflowAdapter.Run(acquisition, options, priors, "Synthetic.xlsx", "book", "sheet", readLabels,
                Sub(fit, result, raw, groups)
                    Publications += 1
                    Model = fit
                    Projection = result
                    Original = raw
                End Sub,
                confirmInput:=Sub()
                                  If Not String.IsNullOrEmpty(acquisition.InputWarning) Then PrefixConfirmations += 1
                              End Sub)
        End Sub
    End Class
End Class
