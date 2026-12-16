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

<TestClass>
<DoNotParallelize>
Public Class DemingBlandAltmanApplicationServiceTests
    Private Shared ReadOnly Reference As Double() = {1, 2, 4, 7, 9, 13, 16, 20}
    Private Shared ReadOnly Test As Double() = {5, 4, 11, 12, 18, 22, 25, 31}

    <TestMethod>
    Public Sub DemingAsymmetricErrorRatioPublishesNumericCoefficientsAndSharedLines()
        Dim result = DemingApplicationService.Run(Pairs(Reference, Test),
            New DemingAnalysisOptions(interval:=DemingIntervalMethod.AnalyticalClosedForm, lambda:=4.0R), CancellationToken.None)
        Dim cells = result.Tables(1).Model.Values
        Assert.AreEqual("Slope", CStr(cells(2, 0)))
        Assert.AreEqual(1.4229554435709972R, CDbl(cells(2, 1)), 0.0000000003R)
        Assert.AreEqual("Intercept", CStr(cells(3, 0)))
        Assert.AreEqual(3.1934010078610253R, CDbl(cells(3, 1)), 0.0000000003R)
        Assert.IsInstanceOfType(cells(2, 2), GetType(Double))
        Assert.IsInstanceOfType(cells(2, 3), GetType(Double))
        Dim plot = result.PlotArtifact.Data.ScatterGeometry
        CollectionAssert.AreEqual({1.0R, 20.0R}, plot.Series(1).XValues)
        Assert.AreEqual(4.616356451432022R, plot.Series(1).YValues(0), 0.0000000003R)
        Assert.AreEqual(31.65250987928097R, plot.Series(1).YValues(1), 0.0000000003R)
        CollectionAssert.AreEqual({1.0R, 20.0R}, plot.Series(2).YValues)
        Assert.IsNull(result.WriteBlockReason)
    End Sub

    <TestMethod>
    Public Sub DemingKeepsInactiveErrorInputsOutOfItsSnapshot()
        Dim optionValue As New DemingAnalysisOptions(lambda:=4.0R, cvX:=-7.0R, cvY:=Double.PositiveInfinity)
        Assert.AreEqual(4.0R, optionValue.Lambda)
        Assert.IsTrue(Double.IsNaN(optionValue.CvX))
        Assert.IsTrue(Double.IsNaN(optionValue.CvY))
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim ignored As New DemingAnalysisOptions(DemingVarianceModel.ConstantCV, DemingIntervalMethod.AnalyticalLinnet)
        End Sub)
    End Sub

    <TestMethod>
    Public Sub DemingRejectsReproducedUnsafeDesignsWithActionableDiagnostics()
        Dim options As New DemingAnalysisOptions(interval:=DemingIntervalMethod.AnalyticalClosedForm, lambda:=4.0R)
        Dim negative = DemingApplicationService.Run(Pairs({1.0R, 2.0R, 3.0R}, {5.0R, 3.0R, 1.0R}),
            New DemingAnalysisOptions(interval:=DemingIntervalMethod.AnalyticalClosedForm), CancellationToken.None)
        Assert.AreEqual(-2.0R, CDbl(negative.Tables(1).Model.Values(2, 1)), 1.0E-12)
        Assert.AreEqual(7.0R, CDbl(negative.Tables(1).Model.Values(3, 1)), 1.0E-12)
        CollectionAssert.AreEqual({5.0R, 1.0R}, negative.PlotArtifact.Data.ScatterGeometry.Series(1).YValues)
        Dim translated = DemingApplicationService.Run(
            Pairs(Reference.Select(Function(value) value + 1000000000.0R).ToArray(),
                Test.Select(Function(value) value - 1000000000.0R).ToArray()), options, CancellationToken.None)
        Assert.IsNull(translated.WriteBlockReason)
        Assert.AreEqual(1.4229554435709972R, CDbl(translated.Tables(1).Model.Values(2, 1)), 0.0000000003R)
        Assert.AreEqual(0.089737367952952R, CDbl(translated.Tables(1).Model.Values(2, 4)), 0.0000000003R)
        Assert.IsNotNull(translated.PlotArtifact)
        Dim nearHorizontal = DemingApplicationService.Run(
            Pairs({-3.0R, -1.0R, 1.0R, 3.0R}, {1.0R, 2.0R, 2.0R, 1.00000001R}),
            options, CancellationToken.None)
        Assert.AreEqual(1.87499998391724E-9, CDbl(nearHorizontal.Tables(1).Model.Values(2, 1)), 4.0E-17)
        Dim constrained = DemingApplicationService.Run(Pairs({1.0R, 2.0R, 3.0R}, {3.0R, 3.0R, 6.0R}),
            New DemingAnalysisOptions(fitIntercept:=False, lambda:=4.0R), CancellationToken.None)
        Assert.AreEqual(1.995643261013669R, CDbl(constrained.Tables(1).Model.Values(2, 1)), 1.0E-12)
        Assert.AreEqual(0.0R, CDbl(constrained.Tables(1).Model.Values(3, 1)))
        Assert.IsNull(constrained.Tables(1).Model.Values(3, 2))
        Dim vertical = Assert.ThrowsException(Of ArgumentException)(Sub() DemingApplicationService.Run(
            Pairs({1.0R, 1.0R, 1.0R}, {2.0R, 1.0R, 3.0R}), options, CancellationToken.None))
        StringAssert.Contains(vertical.Message, "vertical")
    End Sub

    <TestMethod>
    Public Sub BlandSimpleUsesSignedDifferenceWithTypedIntervalsAndSelectedPlotLines()
        Dim input = Pairs({8.0R, 10.0R, 12.0R, 15.0R}, {11.0R, 9.0R, 16.0R, 17.0R})
        Dim options As New BlandAltmanAnalysisOptions(checkProportionalBias:=False, decisionLimits:=New BlandAgreementDecisionLimits(-8, 8))
        Dim result = BlandAltmanApplicationService.Run(input, options, CancellationToken.None)
        Dim cells = result.Tables(1).Model.Values
        Assert.AreEqual(2.0R, CDbl(cells(2, 1)))
        Assert.AreEqual(2.0R - 1.96R * Math.Sqrt(14.0R / 3), CDbl(cells(3, 1)), 0.0000000001R)
        Assert.AreEqual(2.0R + 1.96R * Math.Sqrt(14.0R / 3), CDbl(cells(4, 1)), 0.0000000001R)
        Assert.IsInstanceOfType(cells(2, 2), GetType(Double))
        Dim plot = result.PlotArtifact.Data.ScatterGeometry
        CollectionAssert.AreEqual({9.5R, 9.5R, 14.0R, 16.0R}, plot.Series(0).XValues)
        CollectionAssert.AreEqual({3.0R, -1.0R, 4.0R, 2.0R}, plot.Series(0).YValues)
        Assert.AreEqual(12, plot.Series.Count)
        Assert.IsFalse(plot.Series.Any(Function(series) series.Name = "Proportional-bias trend"))
        CollectionAssert.AreEqual({8.0R, 8.0R}, plot.Series.Last().YValues)
        Dim witness = result.Tables.Last().Model.Values
        Assert.AreEqual("Plotted observations", CStr(witness(0, 0)))
        Assert.AreEqual(plot.Series(0).Labels(0), CStr(witness(2, 1)))
        Assert.AreEqual(plot.Series(0).XValues(0), CDbl(witness(2, 2)))
        Assert.IsNull(result.WriteBlockReason)
    End Sub

    <TestMethod>
    Public Sub BlandRepeatedAnalyticalKeepsPointGeometryAndWithholdsAffectedInference()
        Dim rows As New SpreadsheetRangeData With {.RowCount = 8, .ColumnCount = 3, .StartRow = 10, .StartColumn = 2,
            .WorksheetName = "Repeated measurements", .Address = "B10:D17"}
        rows.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Reference"),
            SpreadsheetCellValue.TextCell("Test"), SpreadsheetCellValue.TextCell("Subject")})
        AddPair(rows, 10, 9, "A")
        AddPair(rows, 30, 39, "B")
        AddPair(rows, 50, 69, "C")
        rows.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.BlankCell(),
            SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.BlankCell()})
        AddPair(rows, 20, 21, "A")
        AddPair(rows, 40, 51, "B")
        AddPair(rows, 60, 81, "C")

        Dim input = AgreementPairPreparation.PrepareBlandAltman(SpreadsheetSelectionTransport.Capture(rows).Data,
            New AgreementPairRoles(0, 1, 2), SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Warn, CancellationToken.None)
        Assert.IsTrue(input.Success)
        Dim result = BlandAltmanApplicationService.Run(input.Data, New BlandAltmanAnalysisOptions(
            decisionLimits:=New BlandAgreementDecisionLimits(0, 20)), CancellationToken.None)
        Assert.IsTrue(result.Fit.UsedRepeatedModel.Value)
        Assert.IsNotNull(result.WriteBlockReason)
        Dim cells = result.Tables(1).Model.Values
        Assert.AreEqual(10.0R, CDbl(cells(2, 1)))
        Assert.AreEqual(5.773502691896258R, CDbl(cells(2, 4)), 1.0E-12)
        Assert.IsNotNull(cells(2, 2))
        Assert.IsNull(cells(3, 2))
        Assert.IsNull(cells(4, 3))
        Dim plot = result.PlotArtifact.Data.ScatterGeometry
        Assert.AreEqual(2, plot.Series.Where(Function(series) series.Name.Contains(" CI ")).Count())
        Dim means = plot.Series.Single(Function(series) series.Name = "Subject means")
        Assert.AreEqual(3, means.XValues.Length)
        StringAssert.Contains(means.Labels(0), "11 (columns 2, 3); 15 (columns 2, 3)")
        StringAssert.Contains(means.Labels(0), "Subject A")
        Assert.IsTrue(result.Tables.Any(Function(table) CStr(table.Model.Values(0, 0)) = "Allowable-bias assessment"))
        Dim partialReport = BlandAltmanApplicationService.Run(input.Data, New BlandAltmanAnalysisOptions(), CancellationToken.None)
        Assert.IsNull(partialReport.WriteBlockReason)
        Assert.IsNull(partialReport.Tables(1).Model.Values(3, 2))
    End Sub

    Private Shared Function Pairs(x As Double(), y As Double()) As PreparedAgreementPairs
        Return AgreementPairPreparation.FromNumericArrays(x, y, "Reference", "Test").Data
    End Function

    Private Shared Sub AddPair(range As SpreadsheetRangeData, reference As Double, test As Double, subject As String)
        range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(reference),
            SpreadsheetCellValue.NumberCell(test), SpreadsheetCellValue.TextCell(subject)})
    End Sub
End Class
