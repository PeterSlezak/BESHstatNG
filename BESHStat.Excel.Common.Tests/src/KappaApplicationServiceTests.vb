Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public NotInheritable Class KappaApplicationServiceTests
    <DataTestMethod>
    <DataRow(KappaWeightingScheme.Unweighted, 1.0R / 3.0R, 5.0R / 9.0R, 1.0R / 3.0R, 0.0R)>
    <DataRow(KappaWeightingScheme.Linear, 0.4R, 13.0R / 18.0R, 29.0R / 54.0R, 0.5R)>
    <DataRow(KappaWeightingScheme.CicchettiAllison, 0.4R, 13.0R / 18.0R, 29.0R / 54.0R, 0.5R)>
    <DataRow(KappaWeightingScheme.Quadratic, 6.0R / 13.0R, 29.0R / 36.0R, 23.0R / 36.0R, 0.75R)>
    <DataRow(KappaWeightingScheme.FleissCohen, 6.0R / 13.0R, 29.0R / 36.0R, 23.0R / 36.0R, 0.75R)>
    Public Sub AllNativeWeightsUseFirstEncounterCategoryOrder(weighting As KappaWeightingScheme, estimate As Double,
                                                             observed As Double, expected As Double, adjacentWeight As Double)
        Dim run = KappaApplicationService.RunRange(OrderedRatings(), New KappaAnalysisOptions(weighting), CancellationToken.None)
        Dim levels = run.Fit.Kappa.Categories.ToArray()
        CollectionAssert.AreEqual(New Object() {"Medium", "Low", "High"}, levels)
        Dim cells = run.Tables(1).Model.Values
        Assert.AreEqual(estimate, CDbl(cells(2, 1)), 0.000000000001R)
        Assert.AreEqual(observed, CDbl(cells(5, 1)), 0.000000000001R)
        Assert.AreEqual(expected, CDbl(cells(6, 1)), 0.000000000001R)
        Assert.AreEqual(adjacentWeight, run.Fit.Kappa.CopyWeights()(0, 1), 0.000000000001R)
        Assert.AreEqual(AgreementPlotAvailability.TableOnly, run.Fit.Plot.Availability)
        Dim matrix = run.Tables(3).Model.Values
        Assert.AreEqual("Medium", CStr(matrix(2, 0)))
        Assert.AreEqual("Low", CStr(matrix(1, 2)))
        Assert.AreEqual(1.0R, CDbl(matrix(2, 2)))
        Assert.AreEqual(0.0R, CDbl(matrix(2, 3)))
        Assert.AreEqual(1.0R, CDbl(matrix(3, 3)))
        Assert.IsTrue(run.Tables(2).Model.PvalueColumns.Contains(2))
    End Sub

    <TestMethod>
    Public Sub OfficeDefaultsMatchNativeAndCustomWeightsRemainOutsideTheRoute()
        Dim options As New KappaAnalysisOptions()
        Assert.AreEqual(KappaWeightingScheme.Unweighted, options.Weighting)
        Assert.AreEqual(AgreementCiMethod.Analytical, options.CiMethod)
        Assert.AreEqual(0.05R, options.Alpha)
        Assert.AreEqual(2000, options.BootstrapReplicates)
        Assert.AreEqual(2000, (New KappaAnalysisOptions(bootstrapReplicates:=17)).BootstrapReplicates)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub()
            Dim ignored As New KappaAnalysisOptions(KappaWeightingScheme.Custom)
        End Sub)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub()
            Dim ignored As New KappaAnalysisOptions(ciMethod:=AgreementCiMethod.BootstrapPercentile, bootstrapReplicates:=199)
        End Sub)
    End Sub

    <TestMethod>
    Public Sub BcaRequestKeepsPointAndCountsWhileWithholdingInferenceAndWrite()
        Dim run = KappaApplicationService.RunRange(OrderedRatings(),
            New KappaAnalysisOptions(ciMethod:=AgreementCiMethod.BootstrapBCa, bootstrapReplicates:=200), CancellationToken.None)
        Assert.AreEqual(1.0R / 3.0R, CDbl(run.Tables(1).Model.Values(2, 1)), 0.000000000001R)
        Assert.IsInstanceOfType(run.Tables(1).Model.Values(2, 2), GetType(Double))
        Assert.IsInstanceOfType(run.Tables(1).Model.Values(2, 3), GetType(Double))
        Assert.IsInstanceOfType(run.Tables(1).Model.Values(2, 4), GetType(Double))
        Assert.IsInstanceOfType(run.Tables(2).Model.Values(2, 1), GetType(Double))
        Assert.AreEqual(2.0R, CDbl(run.Tables(3).Model.Values(2, 1)))
        Assert.IsNull(run.WriteBlockReason)
        StringAssert.Contains(run.Fit.Notes, "BCa")
    End Sub

    <TestMethod>
    Public Sub ExactDesignsWithSpuriousWaldVarianceRetainOnlyTheEstimate()
        Dim data = ContingencyInputPolicy.NumericSnapshot({{0R, 1R}, {1R, 2R}, {2R, 0R}})
        Dim cycle = KappaApplicationService.RunRange(data, Nothing, CancellationToken.None)
        Assert.AreEqual(-0.5, CDbl(cycle.Tables(1).Model.Values(2, 1)), 0.000000000001)
        Assert.AreEqual(0.0R, CDbl(cycle.Tables(1).Model.Values(2, 4)))
        Assert.IsNull(cycle.Tables(2).Model.Values(2, 0))
        Assert.AreEqual(-0.5R, CDbl(cycle.Tables(1).Model.Values(2, 2)), 0.000000000001R)
        Assert.IsNull(cycle.WriteBlockReason)

        data = ContingencyInputPolicy.NumericSnapshot({{0R, 0R}, {1R, 1R}, {2R, 2R}, {3R, 3R}})
        Dim diagonal = KappaApplicationService.RunRange(data, New KappaAnalysisOptions(KappaWeightingScheme.Linear), CancellationToken.None)
        Assert.AreEqual(1.0, CDbl(diagonal.Tables(1).Model.Values(2, 1)), 0.000000000001)
        Assert.IsNull(diagonal.Tables(2).Model.Values(2, 0))
        Assert.AreEqual(0.0R, CDbl(diagonal.Tables(1).Model.Values(2, 4)))
        Assert.IsNull(diagonal.WriteBlockReason)

        data = ContingencyInputPolicy.NumericSnapshot({{0R, 1R}, {0R, 1R}, {2R, 0R}})
        Dim weighted = KappaApplicationService.RunRange(data, New KappaAnalysisOptions(KappaWeightingScheme.Quadratic), CancellationToken.None)
        Assert.AreEqual(-0.8, CDbl(weighted.Tables(1).Model.Values(2, 1)), 0.000000000001)
        Assert.IsNull(weighted.Tables(2).Model.Values(2, 0))
        Assert.AreEqual(0.0R, CDbl(weighted.Tables(1).Model.Values(2, 4)))
        Assert.IsNull(weighted.WriteBlockReason)
    End Sub

    <TestMethod>
    Public Sub TypedCategoryCollisionReportsOriginalCellCoordinates()
        Dim data = NewRange(3)
        Add(data, SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.TextCell("1"))
        Add(data, SpreadsheetCellValue.TextCell("Green"), SpreadsheetCellValue.NumberCell(1))
        Add(data, SpreadsheetCellValue.TextCell("Green"), SpreadsheetCellValue.TextCell("Green"))
        Dim errorValue = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Sub() KappaApplicationService.RunRange(data, Nothing, CancellationToken.None))
        Dim locations = errorValue.Report.Issues.Select(Function(issue) $"{issue.WorksheetRow},{issue.WorksheetColumn}").ToArray()
        CollectionAssert.AreEquivalent({"17,8", "17,9", "18,9"}, locations)
        Assert.IsTrue(errorValue.Report.Issues.All(Function(issue) issue.Code = "agreement.kappa.category-key-collision"))
    End Sub

    <TestMethod>
    Public Sub IncompleteInteriorPairsAreExcludedWithoutShiftingLaterRatings()
        Dim data = OrderedRatings()
        data.Rows.Insert(2, New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.TextCell("Dropped")})
        data.Rows.Insert(5, New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("  "), SpreadsheetCellValue.TextCell("Dropped")})
        data.Rows.Insert(7, New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Dropped"), SpreadsheetCellValue.ErrorCell("#N/A", "NativeNA")})
        data.RowCount += 3
        data.Address = "H17:I28"
        Dim result = KappaApplicationService.RunRange(data, Nothing, CancellationToken.None)
        CollectionAssert.AreEqual({17, 18, 20, 21, 23, 25, 26, 27, 28}, result.Fit.PairInput.Pairs.
            Select(Function(pair) pair.Reference.Origin.WorksheetRow).ToArray())
        Dim excluded = result.Fit.PairInput.Records.Single(Function(pair) pair.Test.Origin.WorksheetRow = 24)
        Assert.IsFalse(excluded.PairIndex.HasValue)
        Assert.AreEqual("NativeNA", excluded.Test.Raw.ToCellValue().NativeErrorCode)
        Assert.AreEqual(3, CInt(result.Tables(0).Model.Values(5, 1)))
        Assert.AreEqual(1.0R / 3.0R, CDbl(result.Tables(1).Model.Values(2, 1)), 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub ValidatesExactCategorySquareBoundaryBeforeTheFit()
        Dim boundary = NewRange(100)
        For index = 1 To 100
            Add(boundary, SpreadsheetCellValue.NumberCell(index), SpreadsheetCellValue.NumberCell(index))
        Next
        Dim prepared = KappaApplicationService.PrepareRatings(SpreadsheetSelectionTransport.Capture(boundary).Data,
            New AgreementPairRoles(0, 1), SpreadsheetHeaderMode.None, CancellationToken.None)
        Assert.IsTrue(prepared.Success)
        KappaApplicationService.ValidateDesign(prepared.Data, New KappaAnalysisOptions())
        Dim data = NewRange(101)
        For index = 1 To 101
            Add(data, SpreadsheetCellValue.NumberCell(index), SpreadsheetCellValue.NumberCell(index))
        Next
        Dim errorValue = Assert.ThrowsException(Of ArgumentException)(
            Sub() KappaApplicationService.RunRange(data, Nothing, CancellationToken.None))
        StringAssert.Contains(errorValue.Message, "10,000")
    End Sub

    <TestMethod>
    Public Sub MinimumPairDesignDistinguishesZeroFromAnUndefinedCoefficient()
        Dim zero = NewRange(2)
        Add(zero, SpreadsheetCellValue.TextCell("A"), SpreadsheetCellValue.TextCell("B"))
        Add(zero, SpreadsheetCellValue.TextCell("A"), SpreadsheetCellValue.TextCell("B"))
        Dim result = KappaApplicationService.RunRange(zero, Nothing, CancellationToken.None)
        Assert.AreEqual(0.0R, CDbl(result.Tables(1).Model.Values(2, 1)))
        Assert.IsNull(result.Tables(2).Model.Values(2, 1))

        Dim undefined = NewRange(2)
        Add(undefined, SpreadsheetCellValue.TextCell("A"), SpreadsheetCellValue.TextCell("A"))
        Add(undefined, SpreadsheetCellValue.TextCell("A"), SpreadsheetCellValue.TextCell("A"))
        Dim failure = Assert.ThrowsException(Of ArgumentException)(
            Sub() KappaApplicationService.RunRange(undefined, Nothing, CancellationToken.None))
        StringAssert.Contains(failure.Message, "two distinct categories")
    End Sub

    <TestMethod>
    Public Sub JackknifeWithAnUndefinedOmissionRetainsPointAndBlocksUnsafeInference()
        Dim data = NewRange(3)
        Add(data, SpreadsheetCellValue.NumberCell(0), SpreadsheetCellValue.NumberCell(0))
        Add(data, SpreadsheetCellValue.NumberCell(0), SpreadsheetCellValue.NumberCell(0))
        Add(data, SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(1))
        Dim result = KappaApplicationService.RunRange(data, New KappaAnalysisOptions(ciMethod:=AgreementCiMethod.Jackknife), CancellationToken.None)
        Assert.AreEqual(1.0R, CDbl(result.Tables(1).Model.Values(2, 1)))
        Assert.IsNull(result.Tables(1).Model.Values(2, 2))
        Assert.IsNull(result.Tables(1).Model.Values(2, 3))
        Assert.IsNull(result.Tables(1).Model.Values(2, 4))
        Assert.IsNull(result.Tables(2).Model.Values(2, 1))
        StringAssert.Contains(result.Fit.Notes, "Jackknife replicates used = 2 of 3")
        Assert.IsNull(result.WriteBlockReason)
    End Sub

    <TestMethod>
    Public Sub PositiveNormalTailLossKeepsTheZAndIntervalButBlocksTheZeroPValue()
        Dim data = NewRange(200)
        For firstRater = 0 To 1
            For secondRater = 0 To 1
                For pair = 1 To If(firstRater = secondRater, 80, 20)
                    Add(data, SpreadsheetCellValue.NumberCell(firstRater), SpreadsheetCellValue.NumberCell(secondRater))
                Next
            Next
        Next
        Dim result = KappaApplicationService.RunRange(data, Nothing, CancellationToken.None)
        Dim test = result.Tables(2).Model
        Assert.AreEqual(10.6066017178R, CDbl(test.Values(2, 0)), 0.000002R)
        Assert.AreEqual(1.0R, CDbl(test.Values(2, 1)) / 2.77664938603E-26R, 0.00000000002R)
        CollectionAssert.AreEqual({2}, test.PvalueColumns.ToArray())
        Assert.AreEqual(0.48912769409499757R, CDbl(result.Tables(1).Model.Values(2, 2)), 0.000002R)
        Assert.IsNull(result.WriteBlockReason)
    End Sub

    Private Shared Function OrderedRatings() As SpreadsheetRangeData
        Dim rows As String(,) = {{"Medium", "Medium"}, {"Low", "High"}, {"High", "High"},
            {"Medium", "Low"}, {"Low", "Low"}, {"High", "Medium"}, {"Medium", "Medium"},
            {"High", "High"}, {"Low", "Medium"}}
        Dim data = NewRange(rows.GetLength(0))
        For row = 0 To rows.GetLength(0) - 1
            Add(data, SpreadsheetCellValue.TextCell(rows(row, 0)), SpreadsheetCellValue.TextCell(rows(row, 1)))
        Next
        Return data
    End Function

    Private Shared Function NewRange(rowCount As Integer) As SpreadsheetRangeData
        Return New SpreadsheetRangeData With {.RowCount = rowCount, .ColumnCount = 2,
            .StartRow = 17, .StartColumn = 8, .WorksheetName = "Rating audit", .Address = "H17:I" & (rowCount + 16).ToString(Globalization.CultureInfo.InvariantCulture)}
    End Function

    Private Shared Sub Add(data As SpreadsheetRangeData, first As SpreadsheetCellValue, second As SpreadsheetCellValue)
        data.Rows.Add(New List(Of SpreadsheetCellValue) From {first, second})
    End Sub
End Class
