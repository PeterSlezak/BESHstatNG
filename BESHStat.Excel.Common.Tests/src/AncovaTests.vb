Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class AncovaTests
    <DataTestMethod>
    <DataRow(False, 20, 47.76567558690585, 14.75230287830764, 0.00011583609122159349,
             0.5959971866389946, 12.294463039137487, 16.213179901048427, 3.9187168619109407, 0.778860805704,
             2, 18, 0.8011612214458204, 0.46417825060296925)>
    <DataRow(True, 17, 32.20142101784534, 19.69887630735852, 0.00003741885955842624,
             0.6985695491071069, 12.23014430491298, 16.348435778805904, 4.118291473892926, 0.6996510814420255,
             5, 12, 0.7321748324192854, 0.6130741037051874)>
    Public Sub IndependentControlMatchesModelMarginalMeansAndSlopeDiagnostic(crossed As Boolean, df As Integer,
            sse As Double, treatmentF As Double, p As Double, eta As Double, meanA As Double, meanB As Double,
            difference As Double, se As Double, q As Integer, largerDf As Integer, slopeF As Double, slopeP As Double)
        Dim selected = If(crossed, AncovaDesign.Crossed, AncovaDesign.OneWay)
        Dim result = AncovaApplicationService.Run(ControlOne(), Options(selected,
            AncovaOutput.MarginalComparisons Or AncovaOutput.SimpleComparisons Or AncovaOutput.MeansChart Or AncovaOutput.FitChart Or AncovaOutput.ResidualChart))
        Dim output = result.Output
        Dim summary = Values(output, "fit")
        Near(df, summary(2, 2))
        Near(sse, summary(2, 3))
        Dim terms = Values(output, "terms")
        Near(treatmentF, terms(3, 4))
        Near(p, terms(3, 5))
        Near(eta, terms(3, 6))
        Dim means = Values(output, "a-means")
        Assert.AreEqual("A", means(2, 0))
        Assert.AreEqual("B", means(3, 0))
        Near(meanA, means(2, 1))
        Near(meanB, means(3, 1))
        Dim pair = Values(output, "a-pairs")
        Assert.AreEqual("B", pair(2, 0))
        Assert.AreEqual("A", pair(2, 1))
        Near(difference, pair(2, 2))
        Near(se, pair(2, 3))
        Dim slopes = Values(output, "slope-check")
        Near(q, slopes(2, 5))
        Near(largerDf, slopes(2, 6))
        Near(slopeF, slopes(2, 7))
        Near(slopeP, slopes(2, 8))
        Dim chart = output.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(a) a.Id = "ancova-adjusted").Data.PreparedXY
        Assert.AreEqual(If(crossed, 4, 2), chart.Series.Count)
        Assert.AreEqual(If(crossed, 2, 0), chart.Legend.Count)
        Assert.AreEqual(27, chart.Series(1).Points.Count)
        Assert.IsFalse(chart.Series(1).Points(2).Y.HasValue)
        If Not crossed Then Return
        Near(0.19405745615705755, terms(4, 4))
        Near(3.8413480304112575, terms(5, 4))
        Near(0.04202219858053625, terms(5, 5))
        Near(3.6474743325717514, Values(output, "a-within-1")(2, 3))
        Dim cells = Values(output, "cell-means")
        Dim expected = {12.680656532275831, 11.779632077550126, 15.135349195858117, 17.561522361753692,
            13.605144304912981, 12.840041859440404}
        For i = 0 To expected.Length - 1
            Near(expected(i), cells(i + 2, 1))
        Next
        Dim raw = {1.7959339736673427E-05, 0.19012116844920765, 0.00026660001831243027}
        Dim adjusted = {5.387801921002028E-05, 0.19012116844920765, 0.0005332000366248605}
        For i = 0 To raw.Length - 1
            Near(raw(i), pair(i + 2, 6))
            Near(adjusted(i), pair(i + 2, 7))
        Next
        Assert.AreEqual("Pointwise lower", pair(1, 8))
    End Sub

    <DataTestMethod>
    <DataRow(1, 18.6002864935)>
    <DataRow(2, 18.7907204878)>
    <DataRow(3, 19.69887630735852)>
    Public Sub SumsOfSquaresUseDifferentHypotheses(ss As Integer, expected As Double)
        Dim result = AncovaApplicationService.Run(ControlOne(), Options(AncovaDesign.Crossed, AncovaOutput.None,
            CType(ss, LinearModelSumOfSquares)))
        Near(expected, Values(result.Output, "terms")(3, 4))
    End Sub

    <DataTestMethod>
    <DataRow(0.0)>
    <DataRow(100.0)>
    Public Sub JohnsonNeymanUsesOriginalUnitsAndDirectionalBoundaries(offset As Double)
        Dim result = AncovaApplicationService.Run(ControlTwo(offset), New AncovaOptions(2, 0, {1}, heterogeneous:=True,
            output:=AncovaOutput.JohnsonNeyman Or AncovaOutput.MarginalComparisons Or AncovaOutput.Coefficients))
        Dim report = result.Output
        Near(8, Values(report, "fit")(2, 3))
        Near(28, Values(report, "slope-check")(2, 3))
        Near(15, Values(report, "slope-check")(2, 7))
        Near(0, Values(report, "a-pairs")(2, 2))
        Near(1, Values(report, "slopes-1")(2, 1))
        Near(3, Values(report, "slopes-1")(3, 1))
        Dim boundaries = Values(report, "jn-boundaries")
        Near(offset - 1.1526772837432733, boundaries(2, 0))
        Near(offset + 1.1526772837432700, boundaries(3, 0))
        Dim regions = Values(report, "jn-regions")
        Assert.AreEqual(False, regions(2, 3))
        Assert.AreEqual(False, regions(3, 2))
        Assert.AreEqual("G1", regions(2, 4))
        Assert.AreEqual("G2", regions(3, 4))
    End Sub

    <TestMethod>
    Public Sub JohnsonNeymanDoesNotMoveWithTheAdjustmentReference()
        For Each reference In {0.0, 100.0, 1.0E5, 1.0E6, 1.0E7, 3.0E7, 1.0E8, -1.0E8}
            Dim report = AncovaApplicationService.Run(ControlTwo(0), New AncovaOptions(2, 0, {1}, heterogeneous:=True,
                reference:={CType(reference, Double?)},
                output:=AncovaOutput.JohnsonNeyman Or AncovaOutput.MarginalComparisons)).Output
            Assert.AreEqual(2.0, CDbl(Values(report, "jn-support")(2, 3)), $"Reference {reference}")
            Dim roots = Values(report, "jn-boundaries")
            Assert.AreEqual(-1.15267728374327, CDbl(roots(2, 0)), 1.0E-10, $"Reference {reference}")
            Assert.AreEqual(1.15267728374327, CDbl(roots(3, 0)), 1.0E-10, $"Reference {reference}")
            Dim regions = Values(report, "jn-regions")
            Assert.AreEqual(True, regions(2, 2))
            Assert.AreEqual(False, regions(2, 3))
            Assert.AreEqual("G1", regions(2, 4))
            Assert.AreEqual(False, regions(3, 2))
            Assert.AreEqual(True, regions(3, 3))
            Assert.AreEqual("G2", regions(3, 4))
            Near(8, Values(report, "fit")(2, 3))
            Near(2 * reference, Values(report, "a-pairs")(2, 2))
        Next
    End Sub

    <TestMethod>
    Public Sub JohnsonNeymanHandlesUnitsGroupOrderAndPolynomialDegeneracies()
        Dim source = ControlTwo(0)
        Dim rows = source.Rows.Skip(1).Reverse().ToArray()
        source.Rows.RemoveRange(1, rows.Length)
        source.Rows.AddRange(rows)
        For Each row In rows
            row(1).NumberValue = row(1).NumberValue * 0.125 + 100
        Next
        Dim report = AncovaApplicationService.Run(source, New AncovaOptions(2, 0, {1}, heterogeneous:=True,
            reference:={CType(-1.0E8, Double?)}, output:=AncovaOutput.JohnsonNeyman)).Output
        Dim roots = Values(report, "jn-boundaries")
        Assert.AreEqual(-1.15267728374327, (CDbl(roots(2, 0)) - 100) / 0.125, 1.0E-10)
        Assert.AreEqual(1.15267728374327, (CDbl(roots(3, 0)) - 100) / 0.125, 1.0E-10)
        Assert.AreEqual("G1", Values(report, "jn-regions")(2, 4))
        Assert.AreEqual("G2", Values(report, "jn-regions")(3, 4))
        CollectionAssert.AreEqual(New Double() {2}, AncovaReport.QuadraticRoots(0, 0.5, -1))
        CollectionAssert.AreEqual(New Double() {1}, AncovaReport.QuadraticRoots(0.5, -1, 0.5))
        Assert.IsNull(AncovaReport.QuadraticRoots(0.5, -1, 0.49999999999999994))
        Assert.AreEqual(0, AncovaReport.QuadraticRoots(1, 0, 1).Length)
    End Sub

    <TestMethod>
    Public Sub JohnsonNeymanHandlesTouchingSupportAndZeroRoots()
        Dim source = ControlTwo(0)
        Dim options As New AncovaOptions(2, 0, {1}, heterogeneous:=True, output:=AncovaOutput.JohnsonNeyman)
        For i = 6 To 10
            source.Rows(i)(1).NumberValue += 4
            source.Rows(i)(2).NumberValue += 30
        Next
        Dim touching = AncovaApplicationService.Run(source, options).Output
        Assert.AreEqual(2.0, CDbl(Values(touching, "jn-support")(2, 1)))
        Assert.AreEqual(2.0, CDbl(Values(touching, "jn-support")(2, 2)))
        Assert.AreEqual(0, Values(touching, "jn-support")(2, 3))
        Dim singleton = Values(touching, "jn-regions")
        Assert.AreEqual(2.0, CDbl(singleton(2, 0)))
        Assert.AreEqual(2.0, CDbl(singleton(2, 1)))
        Assert.AreEqual(True, singleton(2, 2))
        Assert.AreEqual(True, singleton(2, 3))
        For i = 6 To 10
            source.Rows(i)(1).NumberValue -= 4
        Next
        Dim throughout = AncovaApplicationService.Run(source, options).Output
        Assert.AreEqual(0, Values(throughout, "jn-support")(2, 3))
        Assert.AreEqual(-2.0, CDbl(Values(throughout, "jn-regions")(2, 0)))
        Assert.AreEqual(2.0, CDbl(Values(throughout, "jn-regions")(2, 1)))
        For i = 6 To 10
            source.Rows(i)(2).NumberValue = source.Rows(i - 5)(2).NumberValue
        Next
        Dim nowhere = AncovaApplicationService.Run(source, options).Output
        Assert.IsTrue(nowhere.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(d) d.Code = "ancova.jn-no-region"))
    End Sub

    <TestMethod>
    Public Sub JohnsonNeymanExcludesEqualityAtBothObservedEndpoints()
        ' Exact endpoint statistic squared = 10. The alpha is the high-precision t(6) tail.
        Dim report = AncovaApplicationService.Run(ControlTwo(0), New AncovaOptions(2, 0, {1}, heterogeneous:=True,
            alpha:=0.019508635641151916, output:=AncovaOutput.JohnsonNeyman)).Output
        Dim roots = Values(report, "jn-boundaries")
        Assert.AreEqual(-2.0, CDbl(roots(2, 0)))
        Assert.AreEqual(2.0, CDbl(roots(3, 0)))
        Assert.IsFalse(report.Artifacts.Any(Function(item) item.Id = "table-ancova-jn-regions"))
        Assert.IsTrue(report.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(d) d.Code = "ancova.jn-no-region"))
    End Sub

    <TestMethod>
    Public Sub AncovaCapacityKeepsFeasibleCommonModelAndRefusesLargeWorkspaceBeforeAllocation()
        Assert.IsTrue(AncovaCapacity.ProjectionBytes(10000, 2001, 4000) > AncovaCapacity.DefaultBudget)
        Dim primary = CLng(AncovaCapacity.ProjectionBytes(10, 3, 3))
        Dim larger = CLng(AncovaCapacity.ProjectionBytes(10, 3, 4))
        For Each verify In {True, False}
            Dim rejected = AncovaApplicationService.Evaluate(ControlTwo(0), New AncovaOptions(2, 0, {1}), verify, Nothing, primary - 1)
            Assert.AreEqual("ancova.capacity", rejected.Validation.Issues.Single(Function(i) i.Severity = SpreadsheetValidationSeverity.Error).Code)
            Dim accepted = AncovaApplicationService.Evaluate(ControlTwo(0), New AncovaOptions(2, 0, {1}), verify, Nothing, larger - 1)
            Assert.IsTrue(accepted.Validation.IsValid)
            Dim slope = Values(accepted.Output, If(verify, "feasibility", "slope-check"))
            If verify Then
                StringAssert.Contains(CStr(slope(3, 3)), "exceeds the analytical workspace")
            Else
                Assert.IsNull(slope(2, 7))
                Assert.IsTrue(accepted.Output.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(d) d.Code = "ancova.slope-unavailable"))
            End If
        Next
        Dim optionalFamily = AncovaApplicationService.Evaluate(ControlOne(),
            Options(AncovaDesign.Crossed, AncovaOutput.CellComparisons), False, Nothing,
            CLng(AncovaCapacity.ProjectionBytes(24, 7, 12) + AncovaCapacity.GridBytes(6, 7, 1)) + 1000)
        Assert.IsTrue(optionalFamily.Validation.IsValid)
        Assert.AreEqual(24, Values(optionalFamily.Output, "fit")(2, 0))
        Assert.IsFalse(optionalFamily.Output.Artifacts.Any(Function(item) item.Id = "table-ancova-cell-pairs"))
        Assert.IsTrue(optionalFamily.Output.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(d) d.Code = "ancova.comparison-capacity"))
    End Sub

    <DataTestMethod>
    <DataRow(AncovaAdjustment.Holm)>
    <DataRow(AncovaAdjustment.Bonferroni)>
    <DataRow(AncovaAdjustment.Unadjusted)>
    Public Sub CrossedMarginalFamilyKeepsAllContrastsAndIntervalConventions(adjustment As AncovaAdjustment)
        Dim report = AncovaApplicationService.Run(ControlOne(), New AncovaOptions(3, 0, {2}, 1, AncovaDesign.Crossed,
            adjustment:=adjustment, output:=AncovaOutput.MarginalComparisons)).Output
        Dim pairs = Values(report, "a-pairs")
        Dim expected = {{4.118291473892926, 0.6996510814420255, 5.886207544201697, 1.7959339736673427E-05,
                         2.642156723218614, 5.594426224567238, 2.260720942634981, 5.975862005150871},
                        {0.9924487772637143, 0.7271963543778719, 1.3647603859521134, 0.19012116844920765,
                         -0.541801419346317, 2.526698973873746, -0.938254331986716, 2.923151886514145},
                        {-3.12584269662921, 0.6826121265896758, -4.579236985205482, 0.00026660001831243027,
                         -4.566028394926036, -1.685656998332384, -4.938174878005777, -1.313510515252643}}
        Dim fromLevels = {"B", "C", "C"}, subtractLevels = {"A", "A", "B"}
        Dim holmMultipliers = {3, 1, 2}
        Dim bonferroni = adjustment = AncovaAdjustment.Bonferroni
        Assert.AreEqual(If(bonferroni, "Simultaneous Bonferroni lower", "Pointwise lower"), pairs(1, 8))
        For i = 0 To 2
            Dim row = i + 2
            Assert.AreEqual(fromLevels(i), pairs(row, 0))
            Assert.AreEqual(subtractLevels(i), pairs(row, 1))
            Assert.AreEqual(17, pairs(row, 4))
            Near(expected(i, 0), pairs(row, 2))
            Near(expected(i, 1), pairs(row, 3))
            Near(expected(i, 2), pairs(row, 5))
            Assert.AreEqual(expected(i, 3), CDbl(pairs(row, 6)), expected(i, 3) * 1.0E-9)
            Dim multiplier = If(bonferroni, 3, If(adjustment = AncovaAdjustment.Holm, holmMultipliers(i), 1))
            Assert.AreEqual(expected(i, 3) * multiplier, CDbl(pairs(row, 7)), expected(i, 3) * 3.0E-9)
            Near(expected(i, If(bonferroni, 6, 4)), pairs(row, 8))
            Near(expected(i, If(bonferroni, 7, 5)), pairs(row, 9))
            Assert.AreEqual(If(i = 1, "Do not reject", "Reject"), pairs(row, 10))
        Next
    End Sub

    <TestMethod>
    Public Sub MissingAndInvalidRowsRetainPhysicalIdentityAndUnusedErrorsAreIgnored()
        Dim source = ControlOne()
        source.Rows(1)(1) = SpreadsheetCellValue.ErrorCell("#N/A", "native-na")
        source.Rows(2)(2) = SpreadsheetCellValue.BlankCell()
        Dim state = AncovaApplicationService.Evaluate(source, Options(AncovaDesign.OneWay, AncovaOutput.None), True)
        Assert.IsTrue(state.Validation.IsValid)
        Assert.AreEqual(13, Values(state.Output, "omissions")(2, 0))
        Assert.AreEqual("Missing X [E]", Values(state.Output, "omissions")(2, 2))
        Dim reject = AncovaApplicationService.Evaluate(source, New AncovaOptions(3, 0, {2}, skipIncomplete:=False), True)
        Assert.AreEqual(13, reject.Validation.Issues.Single().WorksheetRow)
        source.Rows(2)(2) = SpreadsheetCellValue.ErrorCell("#N/A", "native-na")
        Dim invalid = AncovaApplicationService.Evaluate(source, Options(AncovaDesign.OneWay, AncovaOutput.None), False)
        Assert.AreEqual("ancova.cell-error", invalid.Validation.Issues.Single().Code)
        StringAssert.Contains(invalid.Validation.Issues.Single().Message, "native-na")
    End Sub

    <TestMethod>
    Public Sub EmptyCellIsRefusedForCrossedAndRetainedForEstimableAdditiveModel()
        Dim source = ControlOne()
        source.Rows.RemoveRange(5, 3)
        source.RowCount -= 3
        source.Address = "C11:F32"
        Dim crossed = AncovaApplicationService.Evaluate(source, Options(AncovaDesign.Crossed, AncovaOutput.None), False)
        Assert.AreEqual("ancova.empty-cell", crossed.Validation.Issues.Single(Function(i) i.Severity = SpreadsheetValidationSeverity.Error).Code)
        Dim additive = AncovaApplicationService.Run(source, Options(AncovaDesign.Additive, AncovaOutput.CellComparisons))
        Assert.IsTrue(additive.Validation.Issues.Any(Function(i) i.Code = "ancova.empty-cell"))
        Assert.AreEqual(0, Values(additive.Output, "raw")(3, 1))
        Assert.IsNull(Values(additive.Output, "raw")(3, 2))
        Assert.IsInstanceOfType(Values(additive.Output, "cell-means")(3, 1), GetType(Double))
    End Sub

    <TestMethod>
    Public Sub CommonModelSurvivesUnavailableLargerModelButRequestedVaryingModelFails()
        Dim source = ControlTwo(0)
        For i = 1 To 5
            source.Rows(i)(1) = SpreadsheetCellValue.NumberCell(0)
        Next
        Dim common = AncovaApplicationService.Run(source, New AncovaOptions(2, 0, {1}))
        Assert.IsNull(Values(common.Output, "slope-check")(2, 7))
        Assert.IsTrue(common.Output.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(d) d.Code = "ancova.slope-unavailable"))
        Dim varied = AncovaApplicationService.Evaluate(source, New AncovaOptions(2, 0, {1}, heterogeneous:=True), True)
        Assert.IsTrue(varied.Validation.HasErrors)
        Assert.IsNull(varied.Output)
    End Sub

    <TestMethod>
    Public Sub FactorRepresentationsCannotCollapseAndCancelledFitsDoNotReturnResults()
        Dim source = ControlTwo(0)
        source.Rows(1)(0) = SpreadsheetCellValue.NumberCell(1)
        source.Rows(2)(0) = SpreadsheetCellValue.TextCell("1")
        Dim invalid = AncovaApplicationService.Evaluate(source, New AncovaOptions(2, 0, {1}), True)
        Assert.AreEqual("ancova.ambiguous-level", invalid.Validation.Issues.Single().Code)
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() AncovaApplicationService.Run(source, New AncovaOptions(2, 0, {1}), New CancellationToken(True)))
    End Sub

    <TestMethod>
    Public Sub FactorOrderAndLargeCovariateOffsetPreserveTypeThreeTests()
        Dim source = ControlOne()
        Dim data = source.Rows.Skip(1).Reverse().ToArray()
        source.Rows.RemoveRange(1, data.Length)
        source.Rows.AddRange(data)
        For Each row In data
            row(2).NumberValue = row(2).NumberValue * 0.125 + Math.Pow(2, 40)
        Next
        Dim result = AncovaApplicationService.Run(source, Options(AncovaDesign.Crossed, AncovaOutput.None))
        Near(19.69887630735852, Values(result.Output, "terms")(3, 4))
        Near(3.8413480304112575, Values(result.Output, "terms")(5, 4))
    End Sub

    <TestMethod>
    Public Sub CorrelatedCovariatesRetainFullCrossedSlopeHierarchy()
        Dim source = ControlOne()
        source.ColumnCount = 5
        source.Address = "C11:G35"
        source.Rows(0).Add(SpreadsheetCellValue.TextCell("X"))
        For i = 0 To source.RowCount - 2
            Dim x = source.Rows(i + 1)(2).NumberValue
            source.Rows(i + 1).Add(SpreadsheetCellValue.NumberCell(2 * x + ((7 * i) Mod 11 - 5) / 8.0))
        Next
        Dim result = AncovaApplicationService.Run(source, New AncovaOptions(3, 0, {2, 4}, 1, AncovaDesign.Crossed,
            heterogeneous:=True, reference:={CType(3.25, Double?), CType(6.0, Double?)}, alpha:=0.01,
            adjustment:=AncovaAdjustment.Bonferroni, output:=AncovaOutput.MarginalComparisons))
        Dim fit = Values(result.Output, "fit")
        Near(18, fit(2, 1))
        Near(6, fit(2, 2))
        Near(7.089939049323801, fit(2, 3))
        Dim diagnostic = Values(result.Output, "slope-check")
        Near(10, diagnostic(2, 5))
        Near(2.100579679060835, diagnostic(2, 7))
        Near(0.18819254847743933, diagnostic(2, 8))
        Dim pairs = Values(result.Output, "a-pairs")
        Assert.AreEqual("Simultaneous Bonferroni lower", pairs(1, 8))
        Near(Math.Min(1, 3 * CDbl(pairs(2, 6))), pairs(2, 7))
    End Sub

    <TestMethod>
    Public Sub JohnsonNeymanUsesNonzeroInterceptSlopeCovarianceAndClipsToSupport()
        Dim source = ControlTwo(0)
        For i = 6 To 10
            source.Rows(i)(1).NumberValue += 1
        Next
        Dim options As New AncovaOptions(2, 0, {1}, heterogeneous:=True, reference:={CType(0.125, Double?)},
            output:=AncovaOutput.JohnsonNeyman)
        Dim result = AncovaApplicationService.Run(source, options).Output
        Near(1, Values(result, "jn-support")(2, 3))
        Near(0.5517512643017968, Values(result, "jn-boundaries")(2, 0))
        Near(-1, Values(result, "jn-regions")(2, 0))
        Assert.AreEqual("G1", Values(result, "jn-regions")(2, 4))
        For i = 6 To 10
            source.Rows(i)(1).NumberValue += 10
        Next
        Dim disjoint = AncovaApplicationService.Run(source, options).Output
        Assert.IsTrue(disjoint.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(d) d.Code = "ancova.jn-overlap"))
    End Sub

    <TestMethod>
    Public Sub SevereImbalanceKeepsEqualMarginsWithFactorSwapAndRetainsRequestedSlopeModel()
        Dim source = ControlOne()
        Dim firstCell = source.Rows.Skip(1).Take(4).ToArray()
        For i = 1 To 30
            source.Rows.AddRange(firstCell)
        Next
        source.RowCount = source.Rows.Count
        source.Address = "C11:F155"
        Dim result = AncovaApplicationService.Run(source, New AncovaOptions(3, 1, {2}, 0, AncovaDesign.Crossed,
            output:=AncovaOutput.MarginalComparisons)).Output
        Dim fit = Values(result, "fit")
        Near(137, fit(2, 2))
        Near(4605933.0 / 34852, fit(2, 3))
        Dim terms = Values(result, "terms")
        Near(270028451066736.0 / 5969315268287, terms(4, 4))
        Assert.AreEqual(8.237063047261881E-16, CDbl(terms(4, 5)), 8.237063047261881E-25)
        Near(11.97161967430532, Values(result, "b-means")(2, 1))
        Near(16.051726985220043, Values(result, "b-means")(3, 1))
        Dim slopes = Values(result, "slope-check")
        Near(6.616081064815564, slopes(2, 7))
        Assert.IsTrue(result.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(d) d.Code = "ancova.nonparallel"))
    End Sub

    <TestMethod>
    Public Sub BalancedHolmTiesStayInTheFamilyWithNegativeChartIntervals()
        Dim source As New SpreadsheetRangeData With {.ColumnCount = 3, .RowCount = 16}
        source.Rows.Add({"Group", "X", "Y"}.Select(AddressOf SpreadsheetCellValue.TextCell).ToList())
        Dim response = {9, 8, 10, 10, 13}
        Dim labels = {"First ""site""", "Second treatment with a longer worksheet label", "Third"}
        For g = 0 To 2
            For x = 0 To 4
                source.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell(labels(g)),
                    SpreadsheetCellValue.NumberCell(x - 2), SpreadsheetCellValue.NumberCell(response(x) + 2 * g - 20)})
            Next
        Next
        Dim result = AncovaApplicationService.Run(source, New AncovaOptions(2, 0, {1},
            output:=AncovaOutput.MarginalComparisons Or AncovaOutput.MeansChart)).Output
        Dim pairs = Values(result, "a-pairs")
        For Each row In {2, 4}
            Assert.AreEqual(11, pairs(row, 4))
            Near(0.6605782590758164, pairs(row, 3))
            Near(0.011497476035717977, pairs(row, 6))
            Near(0.022994952071435953, pairs(row, 7))
        Next
        Assert.AreEqual(labels(1), pairs(2, 0))
        Assert.AreEqual(labels(0), pairs(2, 1))
        Assert.AreEqual(labels(2), pairs(4, 0))
        Assert.AreEqual(labels(1), pairs(4, 1))
        Dim chart = result.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data.PreparedXY
        StringAssert.Contains(chart.XAxis.Title, labels(0))
        StringAssert.Contains(chart.XAxis.Title, labels(1))
        Assert.IsTrue(chart.Series(1).Points.Where(Function(point) point.Y.HasValue).All(Function(point) point.Y.Value < 0))
    End Sub

    <TestMethod>
    Public Sub OneWayAncovaPredictsTheSameRowsAsOrdinaryRegression()
        Dim source = ControlOne()
        Dim prepared(23, 3) As Double
        For i = 0 To 23
            Dim row = source.Rows(i + 1)
            prepared(i, 0) = row(3).NumberValue
            prepared(i, 1) = row(2).NumberValue - 103.0 / 24
            prepared(i, 2) = If(row(0).TextValue = "B", 1.0, 0)
            prepared(i, 3) = If(row(0).TextValue = "C", 1.0, 0)
        Next
        Dim regression As New Global.BESHStatNG.Core.regression.LinearModel()
        regression.Data(prepared, {"Y", "X", "TreatmentB", "TreatmentC"})
        regression.Fit(includeIntercept:=True)
        Dim result = AncovaApplicationService.Run(source, Options(AncovaDesign.OneWay, AncovaOutput.Residuals)).Output
        Dim diagnostics = Values(result, "residuals")
        For i = 0 To 23
            Assert.AreEqual(12 + i, diagnostics(i + 2, 0))
            Near(regression.Fitted(i), diagnostics(i + 2, 3))
            Near(regression.Residuals(i), diagnostics(i + 2, 4))
        Next
    End Sub

    <TestMethod>
    Public Sub PerfectFitsDoNotSupplyConfidenceIntervalsOrPValues()
        Dim source = ControlTwo(0)
        For i = 1 To 10
            source.Rows(i)(2).NumberValue = 10 + If(i < 6, 1, 3) * source.Rows(i)(1).NumberValue
        Next
        Dim outcome = AncovaApplicationService.Run(source, New AncovaOptions(2, 0, {1}, heterogeneous:=True,
            output:=AncovaOutput.MarginalComparisons Or AncovaOutput.MeansChart)).Output
        Assert.IsNull(Values(outcome, "terms")(2, 5))
        Assert.IsNull(Values(outcome, "a-means")(2, 2))
        Assert.IsFalse(outcome.Artifacts.OfType(Of OutputPlotArtifact)().Any())
    End Sub

    Private Shared Function Options(design As AncovaDesign, output As AncovaOutput,
                                    Optional ss As LinearModelSumOfSquares = LinearModelSumOfSquares.TypeIII) As AncovaOptions
        Return New AncovaOptions(3, 0, {2}, 1, design, ss:=ss, output:=output)
    End Function

    Private Shared Function ControlOne() As SpreadsheetRangeData
        Dim groups = {
            ("A", "L", {1, 3, 5, 7}, {9, 12, 12, 16}),
            ("A", "H", {2, 5, 7}, {8, 14, 15}),
            ("B", "L", {1, 2, 4, 6, 8}, {9, 11, 15, 20, 20}),
            ("B", "H", {1, 4, 5, 7}, {14, 15, 20, 21}),
            ("C", "L", {2, 4, 7}, {11, 12, 18}),
            ("C", "H", {1, 3, 4, 6, 8}, {8, 9, 13, 16, 19})}
        Dim source As New SpreadsheetRangeData With {.WorksheetName = "Trial's data", .StartRow = 11, .StartColumn = 3,
            .Address = "C11:F35", .ColumnCount = 4, .RowCount = 25}
        source.Rows.Add({"Treatment", "Site", "X", "Y"}.Select(AddressOf SpreadsheetCellValue.TextCell).ToList())
        For Each group In groups
            For i = 0 To group.Item3.Length - 1
                source.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell(group.Item1),
                    SpreadsheetCellValue.TextCell(group.Item2), SpreadsheetCellValue.NumberCell(group.Item3(i)),
                    SpreadsheetCellValue.NumberCell(group.Item4(i))})
            Next
        Next
        Return source
    End Function

    Friend Shared Function ControlTwo(offset As Double) As SpreadsheetRangeData
        Dim source As New SpreadsheetRangeData With {.ColumnCount = 3, .RowCount = 11}
        source.Rows.Add({"Group", "X", "Y"}.Select(AddressOf SpreadsheetCellValue.TextCell).ToList())
        Dim y = {9, 8, 10, 10, 13, 5, 6, 10, 12, 17}
        For i = 0 To y.Length - 1
            source.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell(If(i < 5, "G1", "G2")),
                SpreadsheetCellValue.NumberCell(i Mod 5 - 2 + offset), SpreadsheetCellValue.NumberCell(y(i))})
        Next
        Return source
    End Function

    Private Shared Function Values(output As OutputDocument, id As String) As Object(,)
        Return output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(t) t.Id = "table-ancova-" & id).Model.Values
    End Function

    Private Shared Sub Near(expected As Double, actual As Object)
        Assert.IsNotNull(actual)
        Assert.AreEqual(expected, Convert.ToDouble(actual, Globalization.CultureInfo.InvariantCulture),
            0.0000000001 + 0.000000001 * Math.Abs(expected))
    End Sub
End Class
