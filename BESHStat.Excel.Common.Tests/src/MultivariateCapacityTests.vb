Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class MultivariateCapacityTests
    <TestMethod>
    Public Sub CorrespondenceSourceAndCategoryLimitsUseIndependentPositionCounts()
        Assert.IsTrue(CorrespondenceApplicationService.FitsInputPositions(1999, 250))
        Assert.IsTrue(CorrespondenceApplicationService.FitsInputPositions(2000, 250))
        Assert.IsFalse(CorrespondenceApplicationService.FitsInputPositions(2001, 250))
        Assert.IsFalse(CorrespondenceApplicationService.FitsInputPositions(Integer.MaxValue, Integer.MaxValue))

        For Each columns In {255, 256}
            Dim snapshot As New SpreadsheetRangeData With {.RowCount = 2, .ColumnCount = columns}
            For row = 1 To 2
                Dim cells As New List(Of SpreadsheetCellValue)
                For column = 1 To columns
                    cells.Add(SpreadsheetCellValue.NumberCell(1))
                Next
                snapshot.Rows.Add(cells)
            Next
            Assert.IsTrue(CorrespondenceApplicationService.Validate(snapshot, Nothing).IsValid)
        Next
        ' A count-only refusal exercises precedence over frame materialization.
        Dim overWidth As New SpreadsheetRangeData With {.RowCount = 2, .ColumnCount = 257}
        Dim validation = CorrespondenceApplicationService.Validate(overWidth, Nothing)
        Assert.AreEqual("columns", validation.Issues(0).FieldPath)
        Assert.AreEqual("correspondence.capacity", validation.Issues(0).Code)

        Assert.IsTrue(CorrespondenceApplicationService.FitsCategoryPositions(2499, 200))
        Assert.IsTrue(CorrespondenceApplicationService.FitsCategoryPositions(2500, 200))
        Assert.IsFalse(CorrespondenceApplicationService.FitsCategoryPositions(2501, 200))
        Assert.IsTrue(CorrespondenceApplicationService.FitsCategoryPositions(100, 255))
        Assert.IsTrue(CorrespondenceApplicationService.FitsCategoryPositions(100, 256))
        Assert.IsFalse(CorrespondenceApplicationService.FitsCategoryPositions(100, 257))
    End Sub

    <TestMethod>
    Public Sub ClusteringEstimatesKeepIndependentBoundariesAndLargeCountsFinite()
        Assert.AreEqual(79699490.0R, ClusteringApplicationService.EstimateHierarchyWork(780, 2, centroid:=False))
        Assert.AreEqual(80005640.0R, ClusteringApplicationService.EstimateHierarchyWork(781, 2, centroid:=False))
        Assert.AreEqual(20.0R, ClusteringApplicationService.EstimateHierarchyWork(4, 2, centroid:=True))
        Assert.AreEqual(67048200.0R, ClusteringApplicationService.EstimatePairStorage(1447))
        Assert.AreEqual(67140872.0R, ClusteringApplicationService.EstimatePairStorage(1448))
        Assert.IsTrue(ClusteringApplicationService.EstimatePairStorage(1447) < 64L * 1024 * 1024)
        Assert.IsTrue(ClusteringApplicationService.EstimatePairStorage(1448) > 64L * 1024 * 1024)
        Assert.IsTrue(ClusteringApplicationService.EstimateHierarchyWork(1447, 2, centroid:=False) > 80000000.0R)

        Dim forgy As New ClusteringAnalysisOptions With {.Initialization = KMeansInitializationMethod.Forgy,
            .Clusters = 1, .Starts = 10, .MaximumIterations = 1000}
        Assert.AreEqual(250000000.0R, ClusteringApplicationService.EstimateKMeansWork(forgy, 25000, 1))
        Assert.AreEqual(250010000.0R, ClusteringApplicationService.EstimateKMeansWork(forgy, 25001, 1))

        Dim hierarchy As New ClusteringAnalysisOptions With {.Hierarchical = True}
        Assert.AreEqual(450000.0R, ClusteringApplicationService.EstimateRetainedPositions(hierarchy, 9000, 6))
        Assert.AreEqual(450050.0R, ClusteringApplicationService.EstimateRetainedPositions(hierarchy, 9001, 6))
        Dim extreme = ClusteringApplicationService.EstimateRetainedPositions(hierarchy, Integer.MaxValue, Integer.MaxValue)
        Assert.IsFalse(Double.IsInfinity(extreme))
        Assert.IsTrue(extreme > Long.MaxValue)
        Dim countOnly As New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {
            New SpreadsheetRangeData With {.RowCount = Integer.MaxValue, .ColumnCount = 2}}}
        Assert.AreEqual("clustering.report-capacity", ClusteringApplicationService.Validate(countOnly, hierarchy).Issues(0).Code)
    End Sub
End Class
