Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.CausalInference
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PsmModelEligibilityTests
    <TestMethod>
    Public Sub CategoryReferenceReversalRetainsPredictionsAndPartnersWhenOutcomeChanges()
        Dim source = Captured({{1, "Group A", 90}, {0, "Group A", 91}, {0, "Group A", 92}, {0, "Group A", 93},
                               {1, "Group B", 94}, {1, "Group B", 95}, {1, "Group B", 96}, {0, "Group B", 97}})
        Dim options As New PsmAnalysisOptions With {.Header = SpreadsheetHeaderMode.None, .OutcomeColumn = 2,
            .CategoricalCovariates = {1}, .Order = PsmMatchingOrder.AsInput, .Intercept = True, .Standardize = False, .Ridge = 0.0R}
        options.CategoryReferences = {New PsmCategoryReference With {.Column = 1, .Level = "Group A"}}
        Dim first = PsmApplicationService.Run(source, options)
        For i As Integer = 0 To 7
            source.Rows(i)(2) = SpreadsheetCellValue.NumberCell(800 - i * i)
        Next
        options.CategoryReferences(0).Level = "Group B"
        Dim reversed = PsmApplicationService.Run(source, options)
        Dim audit = Artifact(first, "psm-audit")
        Dim reversedAudit = Artifact(reversed, "psm-audit")
        For i As Integer = 0 To 7
            Dim probability = If(i < 4, 0.25R, 0.75R)
            Assert.AreEqual(probability, CDbl(audit(i + 2, 3)), 1.0E-8R)
            Assert.AreEqual(probability, CDbl(reversedAudit(i + 2, 3)), 1.0E-8R)
        Next
        Assert.AreEqual(-Math.Log(3), CDbl(Artifact(first, "psm-score-model")(2, 1)), 1.0E-7R)
        Assert.AreEqual(2 * Math.Log(3), CDbl(Artifact(first, "psm-score-model")(3, 1)), 1.0E-7R)
        Assert.AreEqual(Math.Log(3), CDbl(Artifact(reversed, "psm-score-model")(2, 1)), 1.0E-7R)
        Assert.AreEqual(-2 * Math.Log(3), CDbl(Artifact(reversed, "psm-score-model")(3, 1)), 1.0E-7R)
        Assert.AreEqual("Group B", Artifact(reversed, "psm-reference-levels")(2, 1))
        Dim pairs = Artifact(first, "psm-pairs")
        Dim reversedPairs = Artifact(reversed, "psm-pairs")
        For i As Integer = 2 To pairs.GetUpperBound(0)
            Assert.AreEqual(pairs(i, 1), reversedPairs(i, 1))
            Assert.AreEqual(pairs(i, 2), reversedPairs(i, 2))
        Next
        options.CategoryReferences(0).Level = "Missing group"
        Dim refused = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PsmApplicationService.Run(source, options))
        Assert.AreEqual("psm.reference-level", refused.Report.Issues(0).Code)
    End Sub

    <TestMethod>
    Public Sub ExpandedMatrixUsesRawPolynomialAndInteractionBeforeStandardization()
        Dim values(11, 2) As Object
        Dim row = 0
        For Each x In {-1, 0, 2}
            For Each category In {"Alpha", "Beta"}
                For treatment = 0 To 1
                    values(row, 0) = treatment
                    values(row, 1) = x
                    values(row, 2) = category
                    row += 1
                Next
            Next
        Next
        Dim options As New PsmAnalysisOptions With {.Header = SpreadsheetHeaderMode.None, .Covariates = {1, 2},
            .CategoricalCovariates = {2}, .IncludeDesignMatrix = True, .Intercept = True, .Standardize = False, .Ridge = 0.0R,
            .AdditionalTerms = {
                New PsmModelTerm With {.Kind = PsmModelTermKind.Polynomial, .Columns = {1}, .Degree = 2},
                New PsmModelTerm With {.Kind = PsmModelTermKind.Interaction, .Columns = {1, 2}}
            }}
        Dim source = Captured(values)
        Dim matrix = Artifact(PsmApplicationService.Run(source, options), "psm-design")
        StringAssert.Contains(CStr(matrix(1, 4)), "^2")
        StringAssert.Contains(CStr(matrix(1, 5)), "Beta")
        Assert.AreEqual(12, matrix(2, 0))
        Assert.AreEqual(1.0R, matrix(2, 4))
        Assert.AreEqual(0.0R, matrix(2, 5))
        Assert.AreEqual(-1.0R, matrix(4, 5))
        Assert.AreEqual(4.0R, matrix(12, 4))
        Assert.AreEqual(2.0R, matrix(12, 5))
        options.Standardize = True
        matrix = Artifact(PsmApplicationService.Run(source, options), "psm-design")
        Dim variance = (4 * Math.Pow(1 - 5.0R / 3, 2) + 4 * Math.Pow(5.0R / 3, 2) + 4 * Math.Pow(4 - 5.0R / 3, 2)) / 11.0R
        Assert.AreEqual((4 - 5.0R / 3) / Math.Sqrt(variance), CDbl(matrix(12, 4)), 1.0E-12R)
        options.AdditionalTerms = {options.AdditionalTerms(0), options.AdditionalTerms(0)}
        Dim refused = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PsmApplicationService.Run(source, options))
        Assert.AreEqual("psm.duplicate-term", refused.Report.Issues(0).Code)
    End Sub

    <TestMethod>
    Public Sub PostTrimRefitRetainsFrozenCohortAndBothScoreColumns()
        Dim values(23, 1) As Object
        Dim treated = {3, 2, 7}
        For x = 0 To 2
            For i = 0 To 7
                values(x * 8 + i, 0) = If(i < treated(x), 1, 0)
                values(x * 8 + i, 1) = x
            Next
        Next
        Dim options As New PsmAnalysisOptions With {.Header = SpreadsheetHeaderMode.None, .Covariates = {1},
            .Intercept = True, .Standardize = False, .Ridge = 0.0R, .Method = PsmBackendRunMethod.WeightingOnly,
            .LowerTrim = 0.3R, .RefitAfterTrimming = True, .Normalize = False}
        Dim report = PsmApplicationService.Run(Captured(values), options)
        Dim audit = Artifact(report, "psm-audit")
        Dim original = {0.25R, 0.5R, 0.75R}
        Dim updated = {0.0R, 0.25R, 0.875R}
        For i As Integer = 0 To 23
            Dim x = i \ 8
            Assert.AreEqual(12 + i, audit(i + 2, 0))
            Assert.AreEqual(original(x), CDbl(audit(i + 2, 15)), 1.0E-8R)
            If x = 0 Then
                Assert.IsNull(audit(i + 2, 16))
                Assert.AreEqual(0.0R, CDbl(audit(i + 2, 11)), 1.0E-8R)
                Assert.AreEqual("Excluded by trimming", audit(i + 2, 7))
            Else
                Assert.AreEqual(updated(x), CDbl(audit(i + 2, 16)), 1.0E-8R)
                Assert.AreEqual("Weighted", audit(i + 2, 7))
            End If
        Next
    End Sub

    <TestMethod>
    Public Sub SuppliedProbabilityOrientationComplementsOnceAndCannotRefit()
        Dim source = Captured({{1, 1, 0.25R}, {0, 2, 0.125R}, {1, 3, 0.75R}, {0, 4, 0.625R}})
        Dim options As New PsmAnalysisOptions With {.Header = SpreadsheetHeaderMode.None, .Covariates = {1},
            .ScoreMethod = PsmScoreMethod.Supplied, .ScoreColumn = 2, .ReverseTreatment = True,
            .SuppliedProbabilityArm = PsmSuppliedProbabilityArm.OriginalTreated, .Order = PsmMatchingOrder.AsInput}
        Dim first = PsmApplicationService.Run(source, options)
        Dim scores = Artifact(first, "psm-audit")
        Assert.AreEqual(0.75R, scores(2, 3))
        Assert.AreEqual(0.25R, scores(2, 10))
        Assert.AreEqual(1.0R, scores(2, 14))
        For i = 0 To 3
            source.Rows(i)(2) = SpreadsheetCellValue.NumberCell(1.0R - source.Rows(i)(2).NumberValue)
        Next
        options.SuppliedProbabilityArm = PsmSuppliedProbabilityArm.FinalTreated
        Dim second = PsmApplicationService.Run(source, options)
        CollectionAssert.AreEqual(Artifact(first, "psm-pairs").Cast(Of Object)().ToArray(),
                                  Artifact(second, "psm-pairs").Cast(Of Object)().ToArray())
        options.LowerTrim = 0.05R
        options.RefitAfterTrimming = True
        Dim refused = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PsmApplicationService.Run(source, options))
        Assert.AreEqual("psm.refit-settings", refused.Report.Issues(0).Code)
    End Sub

    <DataTestMethod, DataRow(PsmBackendRunMethod.WeightingOnly), DataRow(PsmBackendRunMethod.StandardSubclassification),
        DataRow(PsmBackendRunMethod.CoarsenedExactMatching)>
    Public Sub NonPairDesignsNeverReadmitRowsOutsideSupport(method As PsmBackendRunMethod)
        Dim source = Captured({{1, 1, 0.1R, 1}, {1, 2, 0.3R, 1}, {0, 2, 0.3R, 1}, {1, 4, 0.6R, 2},
                               {0, 4, 0.6R, 2}, {0, 6, 0.9R, 2}})
        Dim options As New PsmAnalysisOptions With {.Header = SpreadsheetHeaderMode.None, .Covariates = {1},
            .ScoreMethod = PsmScoreMethod.Supplied, .ScoreColumn = 2, .Method = method, .Strata = 2, .Normalize = False,
            .CommonSupport = PsmCommonSupportMode.DropOutsideOverlapRange}
        If method = PsmBackendRunMethod.CoarsenedExactMatching Then options.ExactColumns = {3}
        Dim report = PsmApplicationService.Run(source, options)
        Dim audit = Artifact(report, "psm-audit")
        Assert.AreEqual(0.0R, audit(2, 11))
        Assert.AreEqual(0.0R, audit(7, 11))
        Assert.AreEqual("Outside common support", audit(2, 7))
        Assert.AreEqual("Outside common support", audit(7, 7))
        For i = 3 To 6
            Assert.IsTrue(CDbl(audit(i, 11)) > 0.0R)
        Next
    End Sub

    <TestMethod>
    Public Sub StandardizedCaliperReportsTheEffectiveZeroAndTinyDivisors()
        Dim low As Double = 0.5R
        Dim high As Double = 0.50000000000001R
        Dim options As New PsmAnalysisOptions With {.Header = SpreadsheetHeaderMode.None, .Covariates = {1},
            .ScoreMethod = PsmScoreMethod.Supplied, .ScoreColumn = 2, .Order = PsmMatchingOrder.AsInput,
            .CaliperScale = PsmCaliperScale.StandardizedPropensityScore, .Caliper = 0.5R}
        Dim tiny = Captured({{1, 1, low}, {0, 2, high}})
        Dim refused = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PsmApplicationService.Run(tiny, options))
        Assert.AreEqual("psm.no-matches", refused.Report.Issues(0).Code)
        options.Caliper = 2.0R
        Dim nearest = PsmApplicationService.Run(tiny, options)
        Dim sd = (high - low) / Math.Sqrt(2)
        Assert.AreEqual(sd, CDbl(Setting(nearest, "Standardization divisor")), 1.0E-17R)
        options.Method = PsmBackendRunMethod.OptimalPairMatching
        options.Caliper = 0.5R
        Dim optimal = PsmApplicationService.Run(tiny, options)
        Assert.AreEqual(1.0E-12R, CDbl(Setting(optimal, "Standardization divisor")), 1.0E-20R)
        options.CaliperScale = PsmCaliperScale.StandardizedLogitPropensityScore
        Dim zero = PsmApplicationService.Run(Captured({{1, 1, low}, {0, 2, low}}), options)
        Assert.AreEqual(1.0R, Setting(zero, "Standardization divisor"))
        options.Method = PsmBackendRunMethod.StandardNearestNeighbor
        options.Caliper = 2.0R
        options.Distance = PsmDistanceMetric.LogitPropensityScore
        Dim logit = PsmApplicationService.Run(Captured({{1, 1, 0.25R}, {0, 2, 0.75R}}), options)
        Assert.AreEqual(2 * Math.Log(3) / Math.Sqrt(2), CDbl(Setting(logit, "Standardization divisor")), 1.0E-12R)
        Assert.AreEqual(2 * Math.Log(3), CDbl(Artifact(logit, "psm-pairs")(2, 5)), 1.0E-12R)
    End Sub

    Private Shared Function Setting(output As OutputDocument, label As String) As Object
        Dim settings = Artifact(output, "psm-settings")
        For i As Integer = 0 To settings.GetUpperBound(0)
            If Object.Equals(settings(i, 0), label) Then Return settings(i, 1)
        Next
        Throw New AssertFailedException("Setting is missing: " & label)
    End Function
    Private Shared Function Captured(values As Object(,)) As SpreadsheetRangeData
        Dim source As New SpreadsheetRangeData With {.WorkbookName = "Fixture.xlsx", .WorksheetName = "Data",
            .StartRow = 12, .StartColumn = 1, .RowCount = values.GetLength(0), .ColumnCount = values.GetLength(1)}
        For row As Integer = 0 To values.GetUpperBound(0)
            Dim cells As New List(Of SpreadsheetCellValue)
            For column As Integer = 0 To values.GetUpperBound(1)
                Dim value = values(row, column)
                cells.Add(If(TypeOf value Is String, SpreadsheetCellValue.TextCell(TryCast(value, String)),
                    SpreadsheetCellValue.NumberCell(CDbl(value))))
            Next
            source.Rows.Add(cells)
        Next
        Return source
    End Function

    Private Shared Function Artifact(output As OutputDocument, id As String) As Object(,)
        Return output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(table) table.Id = id).Model.Values
    End Function
End Class
