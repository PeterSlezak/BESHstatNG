Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class FactorDiagnosticAvailabilityTests
    <TestMethod>
    Public Sub IdentityLeavesKmoUndefinedAndKeepsBartlettZero()
        Dim result = Fit(OrthogonalRows(3))
        Dim details = Table(result, "factor-factorability")
        Dim msa = Table(result, "factor-msa")
        Dim summary = Table(result, "factor-summary")
        Console.WriteLine($"identity determinant={details(2, 1)}, KMO={details(3, 1)}, Bartlett={details(4, 1)}/{details(5, 1)}/{details(6, 1)}, MSA={msa(2, 1)},{msa(3, 1)},{msa(4, 1)}")
        Assert.AreEqual(1.0, CDbl(details(2, 1)), 4.0E-15)
        Assert.AreEqual(0.0, details(4, 1))
        Assert.AreEqual(3, details(5, 1))
        Assert.AreEqual(1.0, details(6, 1))
        Assert.AreEqual(0.0, Measure(summary, "Bartlett Chi-square"))
        Assert.AreEqual(1.0, Measure(summary, "Bartlett p-value"))
        Assert.IsNull(details(3, 1))
        Assert.IsNull(Measure(summary, "Overall KMO"))
        For i = 2 To 4
            Assert.IsNull(msa(i, 1))
        Next
        Dim nativeDetails = UdfMultivariateReportPreparation.BuildFactorability(result.Fit, hdr:=False)
        Assert.IsNull(nativeDetails(1, 1))
        Assert.AreEqual(0.0, nativeDetails(2, 1))
        Assert.AreEqual(1.0, nativeDetails(4, 1))
    End Sub

    <TestMethod>
    Public Sub IndependentVariableLeavesOnlyItsMsaUndefined()
        Dim rows = OrthogonalRows(3)
        For Each row In rows
            row(1) = 3 * row(0) + 4 * row(1)
        Next
        Dim result = Fit(rows)
        Dim details = Table(result, "factor-factorability")
        Dim msa = Table(result, "factor-msa")
        Console.WriteLine($"block+independent determinant={details(2, 1)}, KMO={details(3, 1)}, MSA={msa(2, 1)},{msa(3, 1)},{msa(4, 1)}")
        Assert.AreEqual(0.6, result.Fit.WorkingMatrix(0, 1), 2.0E-15)
        Assert.AreEqual(0.0, result.Fit.WorkingMatrix(0, 2), 0.0)
        Assert.AreEqual(0.0, result.Fit.WorkingMatrix(1, 2), 0.0)
        Assert.AreEqual(0.64, CDbl(details(2, 1)), 2.0E-15)
        Assert.AreEqual(0.5, CDbl(details(3, 1)), 2.0E-15)
        Assert.AreEqual(0.5, CDbl(msa(2, 1)), 2.0E-15)
        Assert.AreEqual(0.5, CDbl(msa(3, 1)), 2.0E-15)
        Assert.IsNull(msa(4, 1))
    End Sub

    <TestMethod>
    Public Sub SingularCorrelationKeepsZeroDeterminantAndQualifiedExtraction()
        Dim rows = OrthogonalRows(3)
        For Each row In rows
            row(1) = row(0)
        Next
        Dim result = Fit(rows)
        Dim details = Table(result, "factor-factorability")
        Dim summary = Table(result, "factor-summary")
        Console.WriteLine($"duplicate column determinant={details(2, 1)}, KMO={details(3, 1)}, Core Bartlett={result.Fit.BartlettChiSquare:R}/{result.Fit.BartlettDegreesOfFreedom}/{result.Fit.BartlettPValue:R}")
        Assert.AreEqual(1, result.Fit.NumberOfFactors)
        Assert.IsTrue(result.Fit.ExtractionConverged)
        Assert.AreEqual(0.0, details(2, 1))
        Assert.AreEqual(3, details(5, 1))
        Assert.IsNull(details(4, 1))
        Assert.IsNull(details(6, 1))
        Assert.IsNull(Measure(summary, "Bartlett Chi-square"))
        Assert.IsNull(Measure(summary, "Bartlett p-value"))
        Assert.IsNull(details(3, 1))
        Dim nativeDetails = UdfMultivariateReportPreparation.BuildFactorability(result.Fit, hdr:=True)
        Assert.AreEqual(0.0, nativeDetails(1, 1))
        Assert.IsNull(nativeDetails(3, 1))
        Assert.IsNull(nativeDetails(5, 1))
    End Sub

    <TestMethod>
    Public Sub NearSingularResolvableCorrelationRetainsSmallUpperTail()
        Const perturbation As Double = 0.00001
        Dim rows = OrthogonalRows(4)
        For Each row In rows
            row(1) = row(0) + perturbation * row(1)
        Next
        Dim result = Fit(rows)
        Dim details = Table(result, "factor-factorability")
        ' det(R) = 1 - r² = δ² / (1 + δ²). For six df the upper tail is
        ' exp(-x) * (1 + x + x²/2), with x = chi-square/2.
        Dim determinant = perturbation * perturbation / (1 + perturbation * perturbation)
        Dim statistic = -(rows.Length - 1 - 13.0 / 6) * Math.Log(determinant)
        Dim halfStatistic = statistic / 2
        Dim probability = Math.Exp(-halfStatistic) * (1 + halfStatistic + halfStatistic ^ 2 / 2)
        Console.WriteLine($"near-singular det={CDbl(details(2, 1)):R}, expected={determinant:R}, Bartlett={CDbl(details(4, 1)):R}/{details(5, 1)}/{CDbl(details(6, 1)):R}, expected p={probability:R}")
        ' Forming r near one in binary64 incurs an absolute O(eps) error.
        ' At this 1e-10 determinant the induced relative error is O(1e-6).
        Assert.AreEqual(determinant, CDbl(details(2, 1)), 3.0E-15)
        Assert.AreEqual(statistic, CDbl(details(4, 1)), 0.0006)
        Assert.AreEqual(6, details(5, 1))
        Assert.IsTrue(CDbl(details(6, 1)) > 0.0)
        Assert.AreEqual(probability, CDbl(details(6, 1)), probability * 0.0003)
    End Sub

    Private Shared Function OrthogonalRows(width As Integer) As Double()()
        Return Enumerable.Range(0, 1 << width).
            Select(Function(row) Enumerable.Range(0, width).
                Select(Function(column) If((row And (1 << (width - 1 - column))) = 0, 1.0, -1.0)).ToArray()).
            ToArray()
    End Function

    Private Shared Function Fit(rows As Double()()) As FactorAnalysisResult
        Dim width = rows(0).Length
        Dim input As New SpreadsheetRangeData With {.WorkbookId = "factor-fa4-book", .WorksheetId = "factor-fa4-sheet",
            .WorksheetName = "Diagnostics", .StartRow = 1, .StartColumn = 1,
            .Address = $"A1:{SpreadsheetRangeAddress.ColumnLetters(width)}{rows.Length}",
            .ColumnCount = width, .RowCount = rows.Length}
        For Each row In rows
            input.Rows.Add(row.Select(AddressOf SpreadsheetCellValue.NumberCell).ToList())
        Next
        Dim options As New FactorInputAnalysisOptions With {.Header = SpreadsheetHeaderMode.None,
            .Model = New MultivariateFactorOptions With {.Extraction = FactorAnalysisExtractionMethod.PrincipalComponents,
                .RetentionValue = 1, .Rotation = FactorAnalysisRotationMethod.None, .Scores = FactorAnalysisScoreMethod.None}}
        Return FactorApplicationService.Run(input, options)
    End Function

    Private Shared Function Table(result As FactorAnalysisResult, id As String) As Object(,)
        Return result.Output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(artifact) artifact.Id = id).Model.Values
    End Function

    Private Shared Function Measure(values(,) As Object, name As String) As Object
        For row = 2 To values.GetUpperBound(0)
            If CStr(values(row, 0)) = name Then Return values(row, 1)
        Next
        Assert.Fail("Missing factor report measure " & name)
        Return Nothing
    End Function
End Class
