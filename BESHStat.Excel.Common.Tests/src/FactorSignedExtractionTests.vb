Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class FactorSignedExtractionTests
    <DataTestMethod>
    <DataRow(1)>
    <DataRow(5)>
    Public Sub IndefiniteReducedMatrixRetainsPositiveSignedFactor(extraction As Integer)
        Dim selected = FourVariableControl()
        Dim expected(,) As Double = {{1.0, -0.09, -0.1, -0.11},
                                      {-0.09, 1.0, -0.11, -0.1},
                                      {-0.1, -0.11, 1.0, -0.09},
                                      {-0.11, -0.1, -0.09, 1.0}}
        Dim x = selected.Rows.Select(Function(row) row.Select(Function(cell) cell.NumberValue).ToArray()).ToArray()
        For i = 0 To 3
            Dim column = i
            Assert.AreEqual(0.0, x.Sum(Function(row) row(column)), 0.000000000001)
            For j = 0 To 3
                Dim sample As Double = 0
                For row = 0 To 7
                    sample += x(row)(i) * x(row)(j)
                Next
                Assert.AreEqual(expected(i, j), sample / 7.0, 0.000000000001)
            Next
        Next
        Dim result = FactorApplicationService.Run(selected, PrincipalAxisOptions(extraction))
        Dim fit = result.Fit
        Dim loadings = fit.UnrotatedLoadings
        Dim observed = Enumerable.Range(0, 4).Select(Function(i) loadings(i, 0)).ToArray()
        Console.WriteLine($"extraction={CType(extraction, FactorAnalysisExtractionMethod)} first communalities={String.Join(",", fit.InitialCommunalities)} loadings={String.Join(",", observed)}")
        For i = 0 To 3
            For j = 0 To 3
                Assert.AreEqual(expected(i, j), fit.WorkingMatrix(i, j), 0.000000000001)
            Next
        Next
        Dim originalEigenvalues = {1.12, 1.1, 1.08, 0.7}
        ' The common diagonal of R^-1 equals the mean reciprocal eigenvalue.
        Dim initial = 1.0 - 4.0 / originalEigenvalues.Sum(Function(value) 1.0 / value)
        Dim firstReduced = originalEigenvalues.Select(Function(value) value - 1.0 + initial).ToArray()
        Console.WriteLine($"original spectrum={String.Join(",", fit.InitialEigenvalues)} first PAF reduced spectrum={String.Join(",", firstReduced)}")
        For i = 0 To 3
            Assert.AreEqual(originalEigenvalues(i), fit.InitialEigenvalues(i), 0.000000001)
            Assert.AreEqual(initial, fit.InitialCommunalities(i), 0.00000001)
        Next
        Assert.IsTrue(fit.ExtractionConverged)
        Assert.AreEqual(1, fit.NumberOfFactors)
        ' The outer tolerance is on communality updates. The derivative of the
        ' symmetric update is 1/4, so 2e-6 covers the fixed-point stopping error.
        Const tolerance As Double = 0.000002
        Assert.AreEqual(0.04, observed(0) * observed(1), tolerance)
        Assert.AreEqual(-0.04, observed(0) * observed(2), tolerance)
        Dim sign = Math.Sign(observed(0))
        For i = 0 To 3
            Assert.AreEqual(If(i < 2, 0.2, -0.2) * sign, observed(i), 0.000005)
            Assert.AreEqual(0.04, fit.Communalities(i), tolerance)
        Next
        Assert.AreEqual(0.16, fit.ExtractionSumsOfSquares(0), tolerance * 4.0)
    End Sub

    <DataTestMethod>
    <DataRow(1)>
    <DataRow(5)>
    Public Sub ReducedPositiveRankRefusesUnsupportedCount(extraction As Integer)
        Dim selected = FourVariableControl()
        Dim options = PrincipalAxisOptions(extraction)
        ' All four unreduced eigenvalues are positive. The reduced matrix has
        ' three positive axes and a substantially negative fourth direction.
        options.Model.RetentionValue = 4
        Assert.IsTrue(FactorInputApplicationService.Validate(selected, options).Validation.IsValid)
        Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Sub() FactorApplicationService.Run(selected, options))
        Dim issue = refusal.Report.Issues.Single()
        Assert.AreEqual("FactorIssuePositiveRank", issue.Code)
        StringAssert.Contains(issue.Message, "fewer resolved positive eigenvalues")
        Console.WriteLine($"extraction={CType(extraction, FactorAnalysisExtractionMethod)} rank refusal={issue.Code}: {issue.Message}")
    End Sub

    Private Shared Function PrincipalAxisOptions(extraction As Integer) As FactorInputAnalysisOptions
        Return New FactorInputAnalysisOptions With {
            .Header = SpreadsheetHeaderMode.None,
            .Model = New MultivariateFactorOptions With {
                .MatrixType = FactorAnalysisMatrixType.Correlation,
                .Extraction = CType(extraction, FactorAnalysisExtractionMethod),
                .Communality = FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation,
                .Retention = FactorAnalysisRetentionMethod.Fixed, .RetentionValue = 1.0,
                .Rotation = FactorAnalysisRotationMethod.None, .Scores = FactorAnalysisScoreMethod.None,
                .MaximumIterations = 250, .Epsilon = 0.000001}}
    End Function

    Private Shared Function FourVariableControl() As SpreadsheetRangeData
        Dim result As New SpreadsheetRangeData With {.WorkbookId = "fa1-control", .WorkbookName = "FA1.xlsx",
            .WorksheetId = "factor", .WorksheetName = "FA1", .Address = "A1:D8",
            .StartRow = 1, .StartColumn = 1, .ColumnCount = 4, .RowCount = 8}
        Dim eigenvectors(,) As Double = {{1, 1, 1, 1}, {1, 1, -1, -1}, {1, -1, 1, -1}, {1, -1, -1, 1}}
        Dim scales = {Math.Sqrt(0.7), Math.Sqrt(1.12), Math.Sqrt(1.1), Math.Sqrt(1.08)}
        Dim sampleScale = Math.Sqrt(7.0 / 8.0) / 2.0
        For row = 0 To 7
            Dim a = If((row And 1) = 0, 1.0, -1.0)
            Dim b = If((row And 2) = 0, 1.0, -1.0)
            Dim c = If((row And 4) = 0, 1.0, -1.0)
            Dim contrasts = {a, b, c, a * b * c}
            result.Rows.Add(Enumerable.Range(0, 4).Select(Function(i)
                Dim value As Double = 0
                For k = 0 To 3
                    value += contrasts(k) * scales(k) * eigenvectors(i, k)
                Next
                Return SpreadsheetCellValue.NumberCell(sampleScale * value)
            End Function).ToList())
        Next
        Return result
    End Function
End Class
