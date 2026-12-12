Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.ExceptionServices
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class AgreementProtocolTests
    Public Property TestContext As TestContext
    Private Shared Function CellRow(ParamArray values As Object()) As List(Of SpreadsheetCellValue)
        Return values.Select(AddressOf TypedCell).ToList()
    End Function

    Private Shared Function TypedCell(value As Object) As SpreadsheetCellValue
        If value Is Nothing Then Return SpreadsheetCellValue.BlankCell()
        If TypeOf value Is SpreadsheetCellValue Then Return DirectCast(value, SpreadsheetCellValue)
        If TypeOf value Is String Then Return SpreadsheetCellValue.TextCell(DirectCast(value, String))
        If TypeOf value Is Boolean Then Return SpreadsheetCellValue.BooleanCell(Convert.ToBoolean(value))
        Return SpreadsheetCellValue.NumberCell(Convert.ToDouble(value))
    End Function

    Private Shared Function Range(rows As List(Of SpreadsheetCellValue)()) As SpreadsheetRangeData
        Return New SpreadsheetRangeData With {.Rows = rows.ToList(), .RowCount = rows.Length, .ColumnCount = rows(0).Count,
            .WorkbookId = "book-identity", .WorkbookName = "synthetic", .WorksheetId = "sheet-identity",
            .WorksheetName = "Sheet", .StartColumn = 2, .StartRow = 5, .SelectionId = "selection", .SelectionRevision = "revision"}
    End Function

    Private Shared Function InvokeBoundReport(methodName As String, ParamArray arguments As Object()) As AgreementPreparedReport
        Dim method = GetType(AgreementExecution).GetMethod(methodName, BindingFlags.NonPublic Or BindingFlags.Static)
        Assert.IsNotNull(method)
        Try
            Return DirectCast(method.Invoke(Nothing, arguments), AgreementPreparedReport)
        Catch ex As TargetInvocationException
            ExceptionDispatchInfo.Capture(ex.InnerException).Throw()
            Throw
        End Try
    End Function

    Private Shared Function ReportTables(report As AgreementPreparedReport) As String
        Return PortableOutputCodec.WriteDocument(report.ToPassiveTables())
    End Function

    <TestMethod>
    Public Sub PassingBablokCompletionOwnsFitTimeAlphaIntervalsTablesAndArrayBits()
        Dim x = {1.0, 2.0, 3.0, 4.0, 5.0}
        Dim y = {2.0, 3.0, 5.0, 6.0, 9.0}
        Dim input = AgreementPairPreparation.FromNumericArrays(x, y, "X", "Y").Data
        Dim model As New PassinbBablok(x, y, "X", "Y")
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("PassingBablokReport", input, model))
        Dim legacy = model.PassingBablokCI()
        Dim before = InvokeBoundReport("PassingBablokReport", input, model)
        Assert.AreEqual(0.125, before.Intervals(0).Estimate.Value)
        Assert.AreEqual(1.625, before.Intervals(1).Estimate.Value)
        Assert.AreEqual(legacy.SlopeCI.LowerLimit, before.Intervals(1).Lower.Value)
        Assert.AreEqual(legacy.SlopeCI.UpperLimit, before.Intervals(1).Upper.Value)
        Assert.AreEqual(ReportTables(AgreementExecution.PassingBablok(input, 0.05)), ReportTables(before))
        Dim cleanTable = before.TablesForWriter()(1).ToOutputModel()

        model.alpha = 0.1
        legacy.SlopeCI.Estimate = 4
        legacy.SlopeCI.LowerLimit = 3
        legacy.SlopeCI.alpha = 0.3
        legacy.InterceptCI.strConfidenceInterval = "overwritten legacy text"
        x(0) = -0.5
        y(3) = 77.0
        Dim after = InvokeBoundReport("PassingBablokReport", input, model)
        Assert.AreEqual(0.05, after.Settings.Alpha)
        Assert.AreEqual(0.05, after.Intervals(1).Alpha.Value)
        Assert.AreEqual(before.Intervals(1).Lower, after.Intervals(1).Lower)
        Assert.AreEqual(before.Intervals(1).Upper, after.Intervals(1).Upper)
        Assert.AreEqual(ReportTables(before), ReportTables(after))
        CollectionAssert.AreEqual({1.75, 8.25}, after.Plot.Series(1).YValues.ToArray())
        CollectionAssert.AreEqual({1.75, 8.25}, AgreementPlotPayload.FromFitted(model).Series(1).YValues.ToArray())
        Dim detachedTables = after.TablesForWriter()
        detachedTables(1).SetBody({{CObj("changed")}})
        Assert.AreEqual(cleanTable.Values(0, 0), after.TablesForWriter()(1).ToOutputModel().Values(0, 0))

        x(0) = 1.0
        y(3) = 6.0
        model.PassingBablokCI()
        Dim refitted = InvokeBoundReport("PassingBablokReport", input, model)
        Assert.AreEqual(0.1, refitted.Settings.Alpha)
        Assert.AreEqual(0.1, refitted.Intervals(1).Alpha.Value)
        Assert.AreEqual(ReportTables(AgreementExecution.PassingBablok(input, 0.1)), ReportTables(refitted))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() model.GroupedBlockPassingBablok())
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("PassingBablokReport", input, model))

        x(0) = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim signed = AgreementPairPreparation.FromNumericArrays(x, y, "X", "Y").Data
        model.PassingBablokCI()
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(AgreementPlotPayload.FromFitted(model).Series(0).XValues(0)))
        x(0) = 0.0
        Dim swappedZero = AgreementPairPreparation.FromNumericArrays(x, y, "X", "Y").Data
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("PassingBablokReport", swappedZero, model))
        Dim signedReference = signed.Pairs.Select(Function(pair) DirectCast(pair.Reference.Value, Double)).ToArray()
        Dim wrongRole = AgreementPairPreparation.FromNumericArrays(signedReference, y, "Test", "X").Data
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("PassingBablokReport", wrongRole, model))
    End Sub

    Private Shared Function GroupedPairs(x As Double(), y As Double(), groups As Object()) As PreparedAgreementPairs
        Dim rows As New List(Of List(Of SpreadsheetCellValue)) From {CellRow("X", "Y", "Group")}
        For i = 0 To x.Length - 1
            rows.Add(CellRow(x(i), y(i), groups(i)))
        Next
        Return AgreementPairPreparation.PrepareNumeric(SpreadsheetSelectionTransport.Capture(Range(rows.ToArray())).Data,
            New AgreementPairRoles(0, 1, 2), SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Reject).Data
    End Function

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub PassingBablokCompletionBindsGroupedKeysEvenWhenCoefficientsMatch(different As Boolean)
        Dim x = {1.0, 3.0, 6.0, 2.0, 4.0, 8.0, 7.0, 5.0}
        Dim y = If(different, New Double() {2, 5, 7, 2, 6, 9, 12, 6}, New Double() {2, 5, 7, 2, 5, 9, 9, 6})
        Dim groups As Object() = {"A", "B", "C", "A", "B", "D", "C", "B"}
        Dim prepared = GroupedPairs(x, y, groups)
        Dim model As New PassinbBablok(x, y, "X", "Y", groups, "Group")
        Dim ordinary = model.PassingBablokCI()
        Dim ordinaryReport = InvokeBoundReport("PassingBablokReport", prepared, model)
        Assert.IsFalse(ordinaryReport.Settings.Grouped)
        Assert.AreEqual(2, ordinaryReport.Tables.Count)
        Dim grouped = model.GroupedBlockPassingBablok()
        Dim groupedReport = InvokeBoundReport("PassingBablokReport", prepared, model)
        Assert.AreEqual(different, Not ordinary.SlopeCI.Estimate.Equals(grouped.SlopeCI.Estimate))
        Assert.IsTrue(groupedReport.Settings.Grouped)
        Assert.AreEqual(3, groupedReport.Tables.Count)
        Assert.AreEqual(grouped.SlopeCI.Estimate, groupedReport.Intervals(1).Estimate.Value)
        Assert.AreEqual(grouped.SlopeCI.LowerLimit, groupedReport.Intervals(1).Lower.Value)
        Assert.AreEqual(grouped.SlopeCI.UpperLimit, groupedReport.Intervals(1).Upper.Value)
        Assert.AreEqual(1.0, groupedReport.Plot.Series(1).XValues(0))
        Assert.AreEqual(grouped.InterceptCI.Estimate + grouped.SlopeCI.Estimate, groupedReport.Plot.Series(1).YValues(0))
        Dim renamedGroups = groups.Select(Function(key) If(Object.Equals(key, "A"), CObj("Q"), key)).ToArray()
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("PassingBablokReport", GroupedPairs(x, y, renamedGroups), model))
        groups(0) = "Q"
        Assert.AreEqual(ReportTables(groupedReport), ReportTables(InvokeBoundReport("PassingBablokReport", prepared, model)))
        Assert.AreEqual(ReportTables(AgreementExecution.PassingBablok(prepared, 0.05, True, "Group")), ReportTables(groupedReport))
    End Sub

    <TestMethod>
    Public Sub NativeDemingAndLinFitOnceFromVerifiedPairsAndOneSelection()
        Dim x = {1.0, 2.0, 3.0, 4.0, 5.0}
        Dim y = {2.0, 3.0, 5.0, 6.0, 9.0}
        Dim input = AgreementPairPreparation.FromNumericArrays(x, y, "X", "Y").Data
        Dim demingSelection = New DemingRequestSelection(New DemingOptions With {.Alpha = 0.1, .Lambda = 2}, False, False, True, False)
        Dim wrongDeming As New WeightedDemingRegression(x, y.Reverse().ToArray(), "X", "Y")
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("FitNativeDeming", input, wrongDeming, demingSelection, Nothing))
        Assert.IsNull(wrongDeming.Result)
        Dim deming As New WeightedDemingRegression(x, y, "X", "Y")
        Dim demingReport = InvokeBoundReport("FitNativeDeming", input, deming, demingSelection, Nothing)
        Assert.AreEqual(0.1, demingReport.Intervals(1).Alpha.Value)
        Assert.AreEqual(DemingExecutionIntent.AnalyticalClosedForm, demingReport.Settings.DemingExecution.Value)
        Assert.AreEqual(ReportTables(AgreementExecution.Deming(input, demingSelection)), ReportTables(demingReport))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("FitNativeDeming", input, deming, demingSelection, Nothing))

        Dim withSd = Range({CellRow("X", "Y", "SDx", "SDy"), CellRow(1, 2, 0.4, 0.5), CellRow(2, 3, 0.5, 0.6),
            CellRow(99, Nothing, Nothing, Nothing), CellRow(3, 5, 0.6, 0.7), CellRow(4, 6, 0.7, 0.8), CellRow(5, 9, 0.8, 0.9)})
        Dim pointwise = AgreementPairPreparation.PrepareNumeric(SpreadsheetSelectionTransport.Capture(withSd).Data,
            New AgreementPairRoles(0, 1, referenceSdColumn:=2, testSdColumn:=3),
            SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip).Data
        Dim sdOptions As New DemingOptions With {.VarianceModel = DemingVarianceModel.KnownPointwiseSD,
            .SDx = {0.4, 0.5, 0.6, 0.7, 0.8}, .SDy = {0.5, 0.6, 0.7, 0.8, 0.9}}
        Dim pointwiseModel As New WeightedDemingRegression(x, y, "X", "Y")
        Dim sdReversed = DirectCast(sdOptions.SDx.Clone(), Double())
        Array.Reverse(sdOptions.SDx)
        Dim suspiciousSd = New DemingRequestSelection(sdOptions, False, False, False, False)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("FitNativeDeming", pointwise, pointwiseModel, suspiciousSd, Nothing))
        Assert.IsNull(pointwiseModel.Result)
        sdOptions.SDx = sdReversed
        Dim pointwiseSelection = New DemingRequestSelection(sdOptions, False, False, False, False)
        Dim pointwiseReport = InvokeBoundReport("FitNativeDeming", pointwise, pointwiseModel, pointwiseSelection, Nothing)
        CollectionAssert.AreEqual(sdOptions.SDx, pointwiseReport.Settings.DemingOptionsCopy().SDx)
        CollectionAssert.AreEqual(sdOptions.SDy, pointwiseReport.Settings.DemingOptionsCopy().SDy)

        Dim linSelection = New LinRequestSelection(New LinConcordanceOptions With {.Alpha = 0.2, .NullConcordance = 0.25}, True, False, False)
        Dim wrongLin As New LinConcordanceCorrelation(x, y, "Y", "X")
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("FitNativeLin", input, wrongLin, linSelection, Nothing))
        Assert.IsNull(wrongLin.Result)
        Dim lin As New LinConcordanceCorrelation(x, y, "X", "Y")
        Dim linReport = InvokeBoundReport("FitNativeLin", input, lin, linSelection, Nothing)
        Assert.AreEqual(0.2, linReport.Intervals(0).Alpha.Value)
        Assert.AreEqual(0.25, linReport.Settings.LinOptionsCopy().NullConcordance)
        Assert.AreEqual(ReportTables(AgreementExecution.LinConcordance(input, linSelection)), ReportTables(linReport))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("FitNativeLin", input, lin, linSelection, Nothing))
    End Sub

    <TestMethod>
    Public Sub NativeBlandDecisionTablesAndKappaLevelsAreBoundToOneOrderedInput()
        Dim x = {1.0, 3.0, 6.0, 2.0, 4.0, 8.0, 7.0, 5.0}
        Dim y = {2.0, 5.0, 7.0, 2.0, 5.0, 9.0, 9.0, 6.0}
        Dim groups As Object() = {"A", "B", "C", "A", "B", "D", "C", "B"}
        Dim prepared = GroupedPairs(x, y, groups)
        Dim options As New BlandAltmanOptions With {.Mode = RepeatedBlandAltmanMode.RepeatedBySubject, .SubjectIds = groups}
        Dim selection As New BlandRequestSelection(options, 0, 2)
        Dim limits As New BlandAgreementDecisionLimits(-1.0, 5.0)
        Dim bland = InvokeBoundReport("FitNativeBland", prepared, selection, limits)
        CollectionAssert.AreEqual({0, 1, 2, 3, 4, 6, 7}, bland.RepeatedSdPairs.ToArray())
        Assert.AreEqual(1.125, bland.Intervals(0).Estimate.Value)
        Dim biasTable = bland.Tables(bland.Tables.Count - 2).Model.Values.Cast(Of Object)().OfType(Of String)().ToArray()
        Dim limitsTable = bland.Tables(bland.Tables.Count - 1).Model.Values.Cast(Of Object)().OfType(Of String)().ToArray()
        CollectionAssert.Contains(biasTable, "Allowable-bias assessment")
        For Each table In {biasTable, limitsTable}
            CollectionAssert.Contains(table, "Analysis scale")
            CollectionAssert.Contains(table, "Raw difference")
        Next
        groups(0) = "Q"
        Dim wrongSelection As New BlandRequestSelection(options, 0, 2)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("FitNativeBland", prepared, wrongSelection, limits))

        Dim raw = Range({CellRow("X", "Y"), CellRow("Low", "Low"), CellRow("Low", "Medium"), CellRow("Medium", "Low"),
            CellRow("Medium", "Medium"), CellRow("High", "High"), CellRow("High", "Medium")})
        Dim raters = AgreementPairPreparation.PrepareRaters(SpreadsheetSelectionTransport.Capture(raw).Data,
            New AgreementPairRoles(0, 1), SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Reject).Data
        Dim reference = raters.Pairs.Select(Function(pair) pair.Reference.Value).ToArray()
        Dim test = raters.Pairs.Select(Function(pair) pair.Test.Value).ToArray()
        Dim kappaSelection As New KappaRequestSelection(New KappaOptions With {.Alpha = 0.1}, 2, True, False, False, False)
        Dim wrongKappa As New WeightedKappaAgreement(reference.Reverse().ToArray(), test.Reverse().ToArray(), "X", "Y")
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("FitNativeKappa", raters, wrongKappa, kappaSelection, Nothing))
        Assert.IsNull(wrongKappa.Result)
        Dim kappa As New WeightedKappaAgreement(reference, test, "X", "Y")
        Dim kappaReport = InvokeBoundReport("FitNativeKappa", raters, kappa, kappaSelection, Nothing)
        Assert.AreEqual(0.1, kappaReport.Intervals(0).Alpha.Value)
        Assert.AreEqual(KappaWeightingScheme.Quadratic, kappaReport.Settings.KappaOptionsCopy().Weighting)
        Assert.AreEqual(ReportTables(AgreementExecution.Kappa(raters, kappaSelection.CreateOptions())), ReportTables(kappaReport))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() InvokeBoundReport("FitNativeKappa", raters, kappa, kappaSelection, Nothing))
    End Sub

    Private Shared Function Gapped(mode As UnexpectedNumericCellPolicy, Optional invalid As SpreadsheetCellValue = Nothing,
                                   Optional missing As SpreadsheetIncompleteObservationPolicy = SpreadsheetIncompleteObservationPolicy.Skip) As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        Dim serial = SpreadsheetCellValue.NumberCell(5)
        serial.NumberFormat = "m/d/yyyy"
        Dim capture = Range({CellRow("Reference", Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, "Test"),
            CellRow(1, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, 2),
            CellRow(2, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, 3),
            CellRow(3, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, serial),
            CellRow(50, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, If(invalid, SpreadsheetCellValue.ErrorCell("#VALUE!"))),
            CellRow(4, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, 6),
            CellRow(5, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, 9)})
        Dim frame = SpreadsheetSelectionTransport.Capture(capture, {5, 6, 10, 12, 14, 16, 20}).Data
        Return AgreementPairPreparation.PrepareNumeric(frame, New AgreementPairRoles(0, 7), SpreadsheetHeaderMode.Required, missing, mode)
    End Function

    <TestMethod>
    Public Sub PairAdmissionBindsBothOriginsAndWholePairOmissions()
        Dim ignored = Gapped(UnexpectedNumericCellPolicy.Ignore)
        Dim warned = Gapped(UnexpectedNumericCellPolicy.Warn)
        Dim refused = Gapped(UnexpectedNumericCellPolicy.Error)
        Assert.IsTrue(ignored.Success)
        Assert.IsTrue(warned.Success)
        Assert.IsFalse(refused.Success)
        Assert.IsNull(refused.Data)
        Dim errorIssue = refused.Validation.Issues.Single(Function(issue) issue.Code = "cell.excel-error")
        Assert.AreEqual(14, errorIssue.WorksheetRow)
        Assert.AreEqual(9, errorIssue.WorksheetColumn)
        Assert.AreEqual(5, errorIssue.SelectedRow)
        Assert.AreEqual(8, errorIssue.SelectedColumn)
        Assert.AreEqual(1, warned.Data.SkippedObservationCount)
        Assert.AreEqual(1, warned.Validation.Issues.Count)
        Assert.AreEqual(0, ignored.Validation.Issues.Count)
        CollectionAssert.AreEqual({6, 10, 12, 16, 20}, warned.Data.Pairs.Select(Function(pair) pair.Test.Origin.WorksheetRow).ToArray())
        Assert.IsTrue(warned.Data.Pairs.All(Function(pair) pair.Reference.Origin.WorksheetColumn = 2 AndAlso pair.Test.Origin.WorksheetColumn = 9))
        Assert.AreEqual("m/d/yyyy", warned.Data.Pairs(2).Test.Raw.NumberFormat)
        Assert.AreEqual("book-identity", warned.Data.Pairs(2).Test.Origin.WorkbookId)
        Assert.AreEqual("unexpected-observation", warned.Data.Records(3).Exclusion)
        Assert.IsFalse(Gapped(UnexpectedNumericCellPolicy.Warn, missing:=SpreadsheetIncompleteObservationPolicy.Reject).Success)
        Assert.IsFalse(Gapped(UnexpectedNumericCellPolicy.Ignore, SpreadsheetCellValue.NumberCell(Double.NaN)).Success)
        Assert.AreEqual(5, Gapped(UnexpectedNumericCellPolicy.Ignore, SpreadsheetCellValue.TextCell("1/2/1900")).Data.Pairs.Count)
        Assert.AreEqual(5, Gapped(UnexpectedNumericCellPolicy.Ignore, SpreadsheetCellValue.BooleanCell(True)).Data.Pairs.Count)
    End Sub

    <TestMethod>
    Public Sub FourPairOwnersProvideExactGeometryAndDetachedTables()
        Dim prepared = Gapped(UnexpectedNumericCellPolicy.Warn).Data
        Dim pb = AgreementExecution.PassingBablok(prepared, 0.05)
        Assert.AreSame(prepared, pb.PairInput)
        Assert.AreEqual(0.125, pb.Intervals(0).Estimate.Value, 1.0E-12)
        Assert.AreEqual(1.625, pb.Intervals(1).Estimate.Value, 1.0E-12)
        Assert.AreEqual(AgreementPlotSeriesRole.Fit, pb.Plot.Series(1).Role)
        CollectionAssert.AreEqual({1.75, 8.25}, pb.Plot.Series(1).YValues.ToArray())
        CollectionAssert.AreEqual({1.0, 5.0}, pb.Plot.Series(2).YValues.ToArray())
        Dim writer = pb.TablesForWriter()
        Dim original = pb.Tables(1).Model.Values(0, 0)
        writer(1).SetBody({{CObj("changed")}})
        Assert.AreEqual(original, pb.Tables(1).Model.Values(0, 0))
        Assert.AreEqual(original, pb.TablesForWriter()(1).ToOutputModel().Values(0, 0))

        Dim deming = AgreementExecution.Deming(prepared, New DemingRequestSelection(New DemingOptions(), False, False, True, False))
        Assert.AreEqual(-0.24524992764400366, deming.Intervals(0).Estimate.Value, 1.0E-12)
        Assert.AreEqual(1.7484166425480012, deming.Intervals(1).Estimate.Value, 1.0E-12)
        Assert.AreEqual(DemingExecutionIntent.AnalyticalClosedForm, deming.Settings.DemingExecution.Value)

        Dim bland = AgreementExecution.BlandAltman(prepared, New BlandRequestSelection(New BlandAltmanOptions With {
            .Mode = RepeatedBlandAltmanMode.SimplePairs}, 0, 0))
        CollectionAssert.AreEqual({1.5, 2.5, 4.0, 5.0, 7.0}, bland.Plot.Series(0).XValues.ToArray())
        CollectionAssert.AreEqual({1.0, 1.0, 2.0, 2.0, 4.0}, bland.Plot.Series(0).YValues.ToArray())
        Assert.AreEqual(2.0, bland.Plot.Series(1).YValues(0), 1.0E-12)
        Assert.AreEqual(2.0 - 1.96 * Math.Sqrt(1.5), bland.Plot.Series(2).YValues(0), 1.0E-12)
        Assert.AreEqual(bland.Intervals(2).Estimate.Value, bland.Plot.Series(3).YValues(0))

        Dim lin = AgreementExecution.LinConcordance(prepared, New LinRequestSelection(New LinConcordanceOptions(), True, False, False))
        Dim originalLin As New LinConcordanceCorrelation({1.0, 2.0, 3.0, 4.0, 5.0}, {2.0, 3.0, 5.0, 6.0, 9.0}, "Reference", "Test")
        Assert.AreEqual(originalLin.Fit().ConcordanceCI.Estimate, lin.Intervals(0).Estimate.Value)
        ' The existing owner uses sample moments, including in its location-shift denominator.
        Assert.AreEqual(17.0 / 28.0, lin.Intervals(0).Estimate.Value, 1.0E-12)
        Assert.AreEqual(AgreementPlotSeriesRole.Identity, lin.Plot.Series(1).Role)
        CollectionAssert.AreEqual({1.0, 9.0}, lin.Plot.Series(1).YValues.ToArray())
        CollectionAssert.AreEqual(originalLin.wrapResults().SelectMany(Function(table) table.ToOutputModel().PvalueColumns).ToArray(),
            lin.Tables.SelectMany(Function(table) table.Model.PvalueColumns).ToArray())
        Assert.IsTrue(lin.Metrics.Any(Function(metric) metric.Role = AnalysisMetricRole.PValue))
        Dim ignoreLin = AgreementExecution.LinConcordance(Gapped(UnexpectedNumericCellPolicy.Ignore).Data,
            New LinRequestSelection(New LinConcordanceOptions(), True, False, False))
        Assert.AreEqual(lin.Intervals(0).Estimate, ignoreLin.Intervals(0).Estimate)
        CollectionAssert.AreEqual(lin.Plot.Series(0).YValues.ToArray(), ignoreLin.Plot.Series(0).YValues.ToArray())
    End Sub

    <TestMethod>
    Public Sub GroupedAndRepeatedOwnersKeepContributorIndices()
        Dim raw = Range({CellRow("Reference", "Test", "Subject"), CellRow(1, 2, "A"), CellRow(3, 5, "B"),
            CellRow(6, 7, "C"), CellRow(2, 2, "A"), CellRow(4, 5, "B"), CellRow(8, 9, "D"),
            CellRow(7, 9, "C"), CellRow(5, 6, "B"), CellRow(10, Nothing, "B")})
        Dim prepared = AgreementPairPreparation.PrepareNumeric(SpreadsheetSelectionTransport.Capture(raw).Data,
            New AgreementPairRoles(0, 1, 2), SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip).Data
        Dim grouped = AgreementExecution.PassingBablok(prepared, 0.05, True, "Subject")
        Assert.AreEqual(3, grouped.Tables.Count)
        Assert.AreEqual(grouped.Intervals(0).Estimate.Value + grouped.Intervals(1).Estimate.Value, grouped.Plot.Series(1).YValues(0), 1.0E-12)
        Dim bland = AgreementExecution.BlandAltman(prepared, New BlandRequestSelection(New BlandAltmanOptions With {
            .Mode = RepeatedBlandAltmanMode.RepeatedBySubject}, 0, 1))
        Assert.AreEqual(AgreementPlotSeriesRole.SubjectMeans, bland.Plot.Series(0).Role)
        CollectionAssert.AreEqual({0, 3}, bland.Plot.Series(0).Contributors(0).ToArray())
        CollectionAssert.AreEqual({1, 4, 7}, bland.Plot.Series(0).Contributors(1).ToArray())
        CollectionAssert.AreEqual({2, 6}, bland.Plot.Series(0).Contributors(2).ToArray())
        CollectionAssert.AreEqual({0, 1, 2, 3, 4, 6, 7}, bland.RepeatedSdPairs.ToArray())
        CollectionAssert.AreEqual(Enumerable.Range(0, 8).ToArray(), bland.AnalyzedPairs.ToArray())
    End Sub

    <TestMethod>
    Public Sub IccUsesAllSixEstimatorsAndKeepsRaggedPositions()
        Dim raw = Range({CellRow("R1", "R2", "R3"), CellRow(1, 2, 1), CellRow(2, 4, 3), CellRow(4, 5, 5), CellRow(6, 7, 6)})
        Dim expected = {241.0 / 268, 241.0 / 250, 55.0 / 61, 55.0 / 57, 33.0 / 34, 0.99}
        For i = 0 To expected.Length - 1
            Dim intent As New IccRequestIntent(i = 0, i = 1, i = 2, i = 3, i = 4, i = 5, 0.05, True)
            Dim captured = AgreementIccPreparation.Prepare(SpreadsheetSelectionTransport.Capture(raw).Data, {0, 1, 2}, i < 2,
                SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Reject)
            Assert.IsTrue(captured.Success)
            Dim report = AgreementExecution.Icc(captured.Data, intent)
            Assert.AreEqual(expected(i), report.Intervals(0).Estimate.Value, 1.0E-12)
            Assert.AreEqual(2, report.Intervals.Count)
            Assert.AreEqual(AgreementPlotAvailability.TableOnly, report.Plot.Availability)
        Next
        raw.Rows(1)(1) = SpreadsheetCellValue.BlankCell()
        Dim ragged = AgreementIccPreparation.Prepare(SpreadsheetSelectionTransport.Capture(raw).Data, {0, 1, 2}, True,
            SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip).Data
        Assert.IsNull(ragged.AdmittedSubjects(0).Measurements(1).Value)
        Assert.AreEqual(4, ragged.AdmittedSubjects(0).Measurements(2).Origin.WorksheetColumn)
        Dim complete = AgreementIccPreparation.Prepare(SpreadsheetSelectionTransport.Capture(raw).Data, {0, 1, 2}, False,
            SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip).Data
        Assert.IsFalse(complete.Subjects(0).Included)
        Assert.AreEqual(3, complete.AdmittedSubjects.Count)
    End Sub

    <TestMethod>
    Public Sub KappaUsesOneSharedCategoryOrderAndTypedSource()
        Dim labels = New Object() {"Low", "Medium", "High"}
        Dim rows As New List(Of List(Of SpreadsheetCellValue)) From {CellRow("A", "B")}
        Dim counts(,) As Integer = {{3, 1, 0}, {1, 2, 1}, {0, 1, 3}}
        For firstCategory = 0 To 2
            For secondCategory = 0 To 2
                For occurrence = 1 To counts(firstCategory, secondCategory)
                    rows.Add(CellRow(labels(firstCategory), labels(secondCategory)))
                Next
            Next
        Next
        Dim prepared = AgreementPairPreparation.PrepareRaters(SpreadsheetSelectionTransport.Capture(Range(rows.ToArray())).Data,
            New AgreementPairRoles(0, 1), SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Reject).Data
        Dim expected = {0.5, 0.625, 0.75}
        For index = 0 To 2
            Dim report = AgreementExecution.Kappa(prepared, New KappaOptions With {.Weighting = CType(index, KappaWeightingScheme), .Categories = labels})
            Assert.AreEqual(expected(index), report.Intervals(0).Estimate.Value, 1.0E-12)
            CollectionAssert.AreEqual(labels, report.Kappa.Categories.ToArray())
            Dim copied = report.Kappa.CopyCounts()
            Assert.AreEqual(3.0, copied(0, 0))
            copied(0, 0) = -2
            Assert.AreEqual(3.0, report.Kappa.CopyCounts()(0, 0))
            Assert.AreEqual(AgreementPlotAvailability.TableOnly, report.Plot.Availability)
        Next
    End Sub

    <TestMethod>
    Public Sub DirectArraysHaveUnknownOriginsAndPreserveSignedZero()
        Dim negativeZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim reference = {negativeZero, 0.0, 2.0, 3.0}
        Dim prepared = AgreementPairPreparation.FromNumericArrays(reference, {1.0, 2.0, 3.0, 4.0}, "X", "Y").Data
        reference(0) = 8.0
        Assert.IsNull(prepared.Pairs(0).Reference.Origin)
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(DirectCast(prepared.Pairs(0).Reference.Value, Double)))
        Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(DirectCast(prepared.Pairs(1).Reference.Value, Double)))
        Assert.ThrowsException(Of OperationCanceledException)(Sub() AgreementExecution.PassingBablok(prepared, 0.05, cancellation:=New CancellationToken(True)))
    End Sub

    <TestMethod>
    Public Sub PhysicallyAlignedAreasKeepBothSelectedOrdinalsAndOverhang()
        Dim reference = Range({CellRow("X"), CellRow(1), CellRow(2), CellRow(3), CellRow(4), CellRow(5), CellRow(999)})
        Dim test = Range({CellRow("Y"), CellRow(2), CellRow(3), CellRow(999), CellRow(5), CellRow(6), CellRow(9)})
        test.StartColumn = 9
        Dim joined = SpreadsheetSelectionTransport.JoinPairColumns(reference, {5, 6, 10, 12, 16, 20, 21}, test, {5, 6, 10, 11, 12, 16, 20})
        Assert.IsTrue(joined.Success)
        Assert.IsTrue(joined.Validation.Issues.Any(Function(issue) issue.Code = "alignment.unmatched-first"))
        Assert.IsTrue(joined.Validation.Issues.Any(Function(issue) issue.Code = "alignment.unmatched-second"))
        Dim prepared = AgreementPairPreparation.PrepareNumeric(joined.Data, New AgreementPairRoles(0, 1),
            SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Reject).Data
        Assert.AreEqual(5, prepared.Pairs.Count)
        Assert.AreEqual(4, prepared.Pairs(2).Reference.Origin.SelectedRow)
        Assert.AreEqual(5, prepared.Pairs(2).Test.Origin.SelectedRow)
        Assert.AreEqual(0, prepared.Pairs(2).Reference.Origin.AreaIndex)
        Assert.AreEqual(1, prepared.Pairs(2).Test.Origin.AreaIndex)
        Assert.AreEqual(12, prepared.Pairs(2).Test.Origin.WorksheetRow)
        Assert.AreEqual(9, prepared.Pairs(2).Test.Origin.WorksheetColumn)
        Assert.IsFalse(SpreadsheetSelectionTransport.JoinPairColumns(reference, {5, 6, 10, 12, 16, 20, 20}, test, {5, 6, 10, 11, 12, 16, 20}).Success)
        test.WorkbookId = "other-workbook"
        Assert.IsFalse(SpreadsheetSelectionTransport.JoinPairColumns(reference, {5, 6, 10, 12, 16, 20, 21}, test, {5, 6, 10, 11, 12, 16, 20}).Success)
    End Sub

    <TestMethod>
    Public Sub PointwiseStandardDeviationsUseAdmittedPairsAndKeepOrigins()
        Dim raw = Range({CellRow("X", "Y", "SD x", "SD y"), CellRow(1, 2, 0.4, 0.5), CellRow(2, 3, 0.5, 0.5),
            CellRow(30, Nothing, 0.0, "unused"), CellRow(3, 5, 0.6, 0.7), CellRow(4, 6, 0.6, 0.6), CellRow(5, 9, 0.6, 0.8)})
        Dim roles As New AgreementPairRoles(0, 1, referenceSdColumn:=2, testSdColumn:=3)
        Dim rows As Integer() = {5, 6, 8, 11, 15, 17, 20}
        Dim prepared = AgreementPairPreparation.PrepareNumeric(SpreadsheetSelectionTransport.Capture(raw, rows).Data,
            roles, SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip).Data
        Dim options As New DemingOptions With {.VarianceModel = DemingVarianceModel.KnownPointwiseSD}
        Dim report = AgreementExecution.Deming(prepared, New DemingRequestSelection(options, False, False, False, False))
        Assert.AreEqual(15, report.PairInput.Pairs(2).ReferenceSd.Origin.WorksheetRow)
        Assert.AreEqual(5, report.PairInput.Pairs(2).TestSd.Origin.WorksheetColumn)
        CollectionAssert.AreEqual({0.4, 0.5, 0.6, 0.6, 0.6}, report.Settings.DemingOptionsCopy().SDx)
        Dim copy = report.Settings.DemingOptionsCopy()
        copy.SDx(0) = -2
        Assert.AreEqual(0.4, report.Settings.DemingOptionsCopy().SDx(0))
        raw.Rows(4)(3) = SpreadsheetCellValue.NumberCell(0)
        Dim refused = AgreementPairPreparation.PrepareNumeric(SpreadsheetSelectionTransport.Capture(raw, rows).Data,
            roles, SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip, UnexpectedNumericCellPolicy.Ignore)
        Assert.IsFalse(refused.Success)
        Assert.AreEqual(15, refused.Validation.Issues.Single(Function(issue) issue.Code = "agreement.sd").WorksheetRow)
    End Sub

    <TestMethod>
    Public Sub FittedAgreementTablesRoundTripThroughTheExistingPassiveReader()
        Dim report = AgreementExecution.LinConcordance(Gapped(UnexpectedNumericCellPolicy.Warn).Data,
            New LinRequestSelection(New LinConcordanceOptions(), True, False, False))
        Dim projection = report.ToPassiveTables()
        Dim json = PortableOutputCodec.WriteDocument(projection)
        Dim restored = PortableOutputCodec.ReadDocument(json)
        Assert.AreEqual(json, PortableOutputCodec.WriteDocument(restored))
        Assert.AreEqual(report.Tables.Count, restored.Artifacts.OfType(Of OutputTableArtifact)().Count())
        Assert.AreEqual("agreement.plot-managed-only", restored.Artifacts.OfType(Of OutputDiagnosticArtifact)().Single().Code)
        Assert.IsFalse(restored.Artifacts.Any(Function(artifact) TypeOf artifact Is OutputPlotArtifact))
        For index = 0 To report.Tables.Count - 1
            Dim expected = report.Tables(index).Model
            Dim actual = DirectCast(restored.Artifacts(index), OutputTableArtifact).Model
            CollectionAssert.AreEqual(expected.PvalueColumns.ToArray(), actual.PvalueColumns.ToArray())
            CollectionAssert.AreEqual(expected.PvalueCells.ToArray(), actual.PvalueCells.ToArray())
            For row = 0 To expected.RowCount - 1
                For column = 0 To expected.ColumnCount - 1
                    Dim value = expected.Values(row, column)
                    Dim observed = actual.Values(row, column)
                    Assert.AreEqual(value, observed)
                    If value IsNot Nothing Then Assert.AreEqual(value.GetType(), observed.GetType())
                    If TypeOf value Is Double Then Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(value)), BitConverter.DoubleToInt64Bits(CDbl(observed)))
                Next
            Next
        Next
        Dim target As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet, .StartRow = 40, .StartColumn = 2}
        Dim semantics = OutputSemanticPlanner.Create(restored, Nothing, 0.05)
        Dim layout = OutputLayoutPlanner.Create(restored, target, New OutputLayoutOptions(1), semanticPlan:=semantics)
        Dim plan = OfficeOutputPlanAdapter.Prepare(restored, semantics, layout)
        Assert.AreEqual(report.Tables.Count, plan.Tables.Count)
        TestContext.WriteLine("AGREEMENT|Common MVID=" & GetType(AgreementExecution).Assembly.ManifestModule.ModuleVersionId.ToString())
        TestContext.WriteLine("AGREEMENT|Core MVID=" & GetType(LinConcordanceCorrelation).Assembly.ManifestModule.ModuleVersionId.ToString())
        TestContext.WriteLine("AGREEMENT|Passive=" & json)
    End Sub

    <TestMethod>
    Public Sub DecisionTablesUseTheSameBlandFitAndBootstrapSeedIsOwnerReported()
        Dim input = Gapped(UnexpectedNumericCellPolicy.Ignore).Data
        Dim selection As New BlandRequestSelection(New BlandAltmanOptions With {.Mode = RepeatedBlandAltmanMode.SimplePairs}, 0, 0)
        Dim ordinary = AgreementExecution.BlandAltman(input, selection)
        Dim withLimits = AgreementExecution.BlandAltman(input, selection, decisionLimits:=New BlandAgreementDecisionLimits(-1.0, 5.0))
        Assert.AreEqual(ordinary.Tables.Count + 2, withLimits.Tables.Count)
        Assert.AreEqual(5.0, withLimits.DecisionLimits.Upper)
        CollectionAssert.AreEqual(ordinary.Plot.Series(3).YValues.ToArray(), withLimits.Plot.Series(3).YValues.ToArray())
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() New BlandAgreementDecisionLimits(2.0, -1.0))
        Dim tooFew As New LinRequestSelection(New LinConcordanceOptions With {.BootstrapReplicates = 100}, False, True, False)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() AgreementExecution.LinConcordance(input, tooFew, 417))
        Dim linSelection As New LinRequestSelection(New LinConcordanceOptions With {.BootstrapReplicates = 200}, False, True, False)
        Dim first = AgreementExecution.LinConcordance(input, linSelection, 417)
        Dim replay = AgreementExecution.LinConcordance(input, linSelection, 417)
        Assert.AreEqual(417, first.Settings.EffectiveBootstrapSeed.Value)
        Assert.AreEqual(first.Intervals(0).Lower, replay.Intervals(0).Lower)
        Assert.AreEqual(first.Intervals(0).Upper, replay.Intervals(0).Upper)
        Assert.ThrowsException(Of InvalidOperationException)(Function() AgreementPlotPayload.FromFitted(
            New PassinbBablok({1.0, 2.0, 3.0, 4.0, 5.0}, {2.0, 3.0, 5.0, 6.0, 9.0}, "X", "Y")))
    End Sub
End Class
