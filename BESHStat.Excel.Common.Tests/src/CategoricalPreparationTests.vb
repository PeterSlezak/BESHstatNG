Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class CategoricalPreparationTests
    Public Property TestContext As TestContext
    Private Shared Function Counts() As SpreadsheetRangeData
        Return ContingencyInputPolicy.NumericSnapshot(New Double(,) {{12, 8}, {5, 15}})
    End Function
    Private Shared Function NoLabels() As SpreadsheetContingencyCountParseOptions
        Return New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = False, .HasRowLabels = False}
    End Function
    Private Shared Function AssertPrepared(result As SpreadsheetTypedParseResult(Of PreparedContingencyInput)) As PreparedContingencyInput
        Assert.IsTrue(result.Success, String.Join(";", result.Validation.Issues.Select(Function(i) i.Code & ":" & i.Message)))
        Return result.Data
    End Function
    Private Shared Function Labeled() As SpreadsheetRangeData
        Dim s = Counts()
        s.Rows.Insert(0, New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("axis"), SpreadsheetCellValue.TextCell("Yes"), SpreadsheetCellValue.TextCell("No")})
        s.Rows(1).Insert(0, SpreadsheetCellValue.TextCell("A")) : s.Rows(2).Insert(0, SpreadsheetCellValue.TextCell("B"))
        s.RowCount = 3 : s.ColumnCount = 3 : s.WorkbookId = "book" : s.WorksheetId = "sheet" : s.Address = "B5:I10"
        Return s
    End Function
    Private Shared Function Map(Optional unknown As Boolean = False) As CategoricalSourceMap
        Return New CategoricalSourceMap({2, 7, 11}, If(unknown, New Integer() {0, 0, 0}, New Integer() {5, 6, 10}),
            {New SpreadsheetFrameColumn("row", 4, If(unknown, 0, 2)), New SpreadsheetFrameColumn("yes", 8, If(unknown, 0, 3)), New SpreadsheetFrameColumn("no", 13, If(unknown, 0, 9))})
    End Function

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub CountsConsumeActualOwnersArtifactsAndRawProbabilityRoles(culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim raw = Counts(), input = AssertPrepared(CategoricalInputPreparation.PrepareCounts(raw, NoLabels()))
            CollectionAssert.AreEqual(New Long() {20, 20}, input.Table.RowTotals)
            CollectionAssert.AreEqual(New Long() {17, 23}, input.Table.ColumnTotals)
            Assert.AreEqual(40L, input.Table.GrandTotal) : Assert.AreEqual(CategoricalOriginKind.CountCells, input.OriginKind)
            Assert.IsTrue(input.Cells.All(Function(c) c.Source IsNot Nothing AndAlso c.Contributors.Count = 0 AndAlso c.Source.WorksheetRow = 0 AndAlso c.Source.WorksheetColumn = 0))
            Assert.IsTrue(input.RowLevels.All(Function(l) l.IsSynthetic.Value AndAlso l.Source Is Nothing))
            Dim options As New TwoByTwoReportOptions With {.Fisher = True, .ChiSquare = True, .OddsRatio = True, .RiskRatio = True}
            Dim prepared = CategoricalReportPreparation.TwoByTwo(input, options)
            Assert.IsTrue(prepared.Success) : Assert.AreSame(input.Selection, prepared.Report.Input)
            Assert.AreEqual(6, prepared.Tables.Count) : Assert.AreEqual(1, prepared.EffectiveDegreesOfFreedom)
            Assert.AreEqual(1960.0 / 391, CDbl(prepared.Report.Tables(2).Body(0, 1)), 0.000000000001)
            Assert.AreEqual(0.025160759200408785, CDbl(prepared.Report.Tables(2).Body(1, 1)), 0.0000000001)
            Assert.AreEqual(0.35400521619692155, CDbl(prepared.Report.Tables(3).Body(0, 1)), 0.000000000001)
            Assert.AreEqual(0.3337119062359573, CDbl(prepared.Report.Tables(3).Body(1, 1)), 0.000000000001)
            Assert.AreEqual(4.5, prepared.Report.Metrics.Single(Function(m) m.Name = "or.woolf.estimate").Value)
            Assert.AreEqual(69.0 / 34, prepared.Report.Metrics.Single(Function(m) m.Name = "rr.estimate").Value, 0.000000000001)
            Assert.AreEqual(5, prepared.Probabilities.Count)
            Assert.IsTrue(prepared.Probabilities.All(Function(p) p.Available AndAlso (p.TableIndex = 1 OrElse (p.TableIndex = 2 AndAlso p.BodyRow = 2))))
            For i = 0 To prepared.Tables.Count - 1
                Dim actual = prepared.Tables(i).Model, owner = prepared.Report.Tables(i).ToArtifact(i).Model
                CollectionAssert.AreEqual(owner.Values.Cast(Of Object)().ToArray(), actual.Values.Cast(Of Object)().ToArray())
                CollectionAssert.AreEqual(owner.PvalueColumns.ToArray(), actual.PvalueColumns.ToArray())
                CollectionAssert.AreEqual(owner.PvalueCells.ToArray(), actual.PvalueCells.ToArray())
                actual.Values(0, 0) = "mutated"
                Assert.AreNotEqual("mutated", prepared.Tables(i).Model.Values(0, 0))
            Next
            raw.Rows(0)(0).NumberValue = 99 : options.Fisher = False : options.Alpha = 0.3
            Assert.AreEqual(12L, input.Cells(0).Count) : Assert.IsTrue(prepared.Options.Fisher) : Assert.AreEqual(0.05, prepared.Options.Alpha)
            Assert.AreEqual(12, CInt(prepared.Report.Tables(0).Body(0, 0)))
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub CapturedAxesAndCountCellsRetainSeparateExactMappedRoles(unknown As Boolean)
        Dim input = AssertPrepared(CategoricalInputPreparation.PrepareCounts(Labeled(), New SpreadsheetContingencyCountParseOptions(), Map(unknown)))
        Assert.AreEqual(5, input.Headers.Count)
        Assert.AreEqual("A", input.RowLevels(0).Value.DisplayText) : Assert.AreEqual("No", input.ColumnLevels(1).Value.DisplayText)
        Assert.AreEqual(7, input.Cells(0).Source.SelectedRow) : Assert.AreEqual(8, input.Cells(0).Source.SelectedColumn)
        Assert.AreEqual(11, input.Cells(3).Source.SelectedRow) : Assert.AreEqual(13, input.Cells(3).Source.SelectedColumn)
        Assert.AreEqual(If(unknown, 0, 10), input.Cells(3).Source.WorksheetRow) : Assert.AreEqual(If(unknown, 0, 9), input.Cells(3).Source.WorksheetColumn)
        Assert.AreEqual(4, input.RowLevels(1).Source.SelectedColumn) : Assert.AreEqual(2, input.ColumnLevels(0).Source.SelectedRow)
        Assert.AreEqual(If(unknown, 0, 5), input.ColumnLevels(0).Source.WorksheetRow)
        Assert.IsFalse(input.RowLevels(0).IsSynthetic.Value)
    End Sub

    <DataTestMethod> <DataRow("count")> <DataRow("duplicate-row")> <DataRow("duplicate-column")> <DataRow("error")> <DataRow("missing")>
    Public Sub AllEarlyParserDiagnosticsUseSameValidatedProjection(kind As String)
        Dim s = Labeled(), er = 11, ec = 13, wr = 10, wc = 9, code = "contingency.invalid-count"
        Select Case kind
            Case "count" : s.Rows(2)(2) = SpreadsheetCellValue.NumberCell(1.5)
            Case "duplicate-row" : s.Rows(2)(0) = SpreadsheetCellValue.TextCell("A") : ec = 4 : wc = 2 : code = "category.duplicate"
            Case "duplicate-column" : s.Rows(0)(2) = SpreadsheetCellValue.TextCell("Yes") : er = 2 : wr = 5 : code = "category.duplicate"
            Case "error" : s.Rows(2)(2) = SpreadsheetCellValue.ErrorCell("#N/A", "native-42") : code = "cell.excel-error"
            Case "missing" : s.Rows(2)(2) = SpreadsheetCellValue.BlankCell() : code = "contingency.missing"
        End Select
        Dim original = ContingencyInputPolicy.Parse(s, New SpreadsheetContingencyCountParseOptions())
        Dim result = CategoricalInputPreparation.PrepareCounts(s, New SpreadsheetContingencyCountParseOptions(), Map())
        Assert.IsFalse(result.Success) : Assert.IsNull(result.Data)
        Dim old = original.Validation.Issues.Single(Function(i) i.Code = code)
        Dim mapped = result.Validation.Issues.Single(Function(i) i.Code = code)
        Assert.AreEqual(old.Message, mapped.Message) : Assert.AreEqual(old.FieldPath, mapped.FieldPath) : Assert.AreEqual(old.Severity, mapped.Severity)
        Assert.AreEqual(er, mapped.SelectedRow) : Assert.AreEqual(ec, mapped.SelectedColumn) : Assert.AreEqual(wr, mapped.WorksheetRow) : Assert.AreEqual(wc, mapped.WorksheetColumn)
    End Sub

    <DataTestMethod> <DataRow("rows-size")> <DataRow("rows-duplicate")> <DataRow("selected-rows")> <DataRow("columns-size")> <DataRow("selected-columns")> <DataRow("physical-columns")>
    Public Sub InvalidMapsCannotAttachPlausibleCoordinatesToEqualValuedCells(kind As String)
        Dim selected As Integer() = {1, 2, 3}, physical As Integer() = {5, 6, 10}
        Dim columns As SpreadsheetFrameColumn() = {New SpreadsheetFrameColumn("r", 1, 2), New SpreadsheetFrameColumn("a", 3, 3), New SpreadsheetFrameColumn("b", 9, 9)}
        Select Case kind
            Case "rows-size" : physical = {5, 6}
            Case "rows-duplicate" : physical = {5, 6, 6}
            Case "selected-rows" : selected = {1, 2, 2}
            Case "columns-size" : columns = columns.Take(2).ToArray()
            Case "selected-columns" : columns(2) = New SpreadsheetFrameColumn("b", 3, 9)
            Case "physical-columns" : columns(2) = New SpreadsheetFrameColumn("b", 9, 3)
        End Select
        Dim s = Labeled() : s.Rows(2)(2) = SpreadsheetCellValue.NumberCell(-1)
        Dim result = CategoricalInputPreparation.PrepareCounts(s, New SpreadsheetContingencyCountParseOptions(), New CategoricalSourceMap(selected, physical, columns))
        Assert.IsNull(result.Data)
        Dim issue = result.Validation.Issues.Single(Function(i) i.Code = "contingency.invalid-count")
        If kind.StartsWith("rows", StringComparison.Ordinal) OrElse kind = "selected-rows" Then
            Assert.AreEqual(0, issue.WorksheetRow) : Assert.AreEqual(0, issue.SelectedRow)
        Else
            Assert.AreEqual(0, issue.WorksheetColumn) : Assert.AreEqual(0, issue.SelectedColumn)
        End If
        Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code.EndsWith("-map", StringComparison.Ordinal) AndAlso i.SelectedRow = 0 AndAlso i.SelectedColumn = 0))
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub MissingZeroIsExplicitAndDistinctFromObservedZero(allow As Boolean)
        Dim s = Counts() : s.Rows(0)(0) = SpreadsheetCellValue.BlankCell() : s.Rows(1)(0).NumberValue = 0
        Dim options = NoLabels() : options.TreatMissingAsZero = allow
        Dim result = CategoricalInputPreparation.PrepareCounts(s, options)
        Assert.AreEqual(allow, result.Success)
        Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code = If(allow, "contingency.missing-zero", "contingency.missing")))
        If Not allow Then Return
        Assert.AreEqual(SpreadsheetCellKind.Blank, result.Data.Cells(0).Source.Kind)
        Assert.AreEqual(SpreadsheetCellKind.Number, result.Data.Cells(2).Source.Kind)
        options.TreatMissingAsZero = False : options.CellPolicy.AllowBooleanNumbers = True
        Assert.IsTrue(result.Data.Parsing.TreatMissingAsZero) : Assert.IsFalse(result.Data.Parsing.AllowBooleanNumbers)
    End Sub

    <DataTestMethod> <DataRow(-1.0)> <DataRow(1.5)> <DataRow(Double.NaN)> <DataRow(Double.PositiveInfinity)> <DataRow(Double.NegativeInfinity)>
    <DataRow(9007199254740991.0)> <DataRow(9007199254740992.0)> <DataRow(2147483648.0)>
    Public Sub CountRefusalsPublishNoPreparedReport(value As Double)
        Dim s = Counts() : s.Rows(0)(0) = SpreadsheetCellValue.NumberCell(value)
        Dim result = CategoricalInputPreparation.PrepareCounts(s, NoLabels())
        Assert.IsFalse(result.Success) : Assert.IsNull(result.Data)
        Dim report = CategoricalReportPreparation.TwoByTwo(result.Data, New TwoByTwoReportOptions With {.ChiSquare = True})
        Assert.IsFalse(report.Success) : Assert.AreEqual(0, report.Tables.Count)
    End Sub

    <TestMethod>
    Public Sub CountTotalsRetainInt64ParserVersusCheckedCoreInt32Boundary()
        Dim s = ContingencyInputPolicy.NumericSnapshot(New Double(,) {{Integer.MaxValue, 0}, {0, 0}})
        Assert.IsTrue(CategoricalInputPreparation.PrepareCounts(s, NoLabels()).Success)
        s.Rows(1)(1).NumberValue = 1
        Assert.IsTrue(RectangularCategoricalParsers.ParseContingencyCounts(s, NoLabels()).Success)
        Dim over = CategoricalInputPreparation.PrepareCounts(s, NoLabels())
        Assert.IsFalse(over.Success) : Assert.IsTrue(over.Validation.Issues.Any(Function(i) i.Code = "contingency.int32-total" AndAlso i.SelectedRow = 0))
        s = ContingencyInputPolicy.NumericSnapshot(New Double(,) {{0, 0}, {0, 0}})
        Assert.IsFalse(CategoricalInputPreparation.PrepareCounts(s, NoLabels()).Success)
        Dim huge(32, 32) As Double
        For r = 0 To 32 : For c = 0 To 32 : huge(r, c) = 9007199254740991.0 : Next : Next
        Dim overflow = CategoricalInputPreparation.PrepareCounts(ContingencyInputPolicy.NumericSnapshot(huge), NoLabels())
        Assert.IsFalse(overflow.Success) : Assert.IsTrue(overflow.Validation.Issues.Any(Function(i) i.Code = "contingency.overflow"))
    End Sub

    Private Shared Function Pairs(Optional header As Boolean = False) As SpreadsheetRangeData
        Dim rows As String()() = {New String() {"A", "Yes"}, New String() {"B", "No"}, New String() {Nothing, "No"}, New String() {"A", "No"}, New String() {"A", "Yes"}, New String() {"B", "Yes"}, New String() {"B", "No"}}
        Dim s As New SpreadsheetRangeData With {.ColumnCount = 3}
        If header Then s.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("group"), SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.TextCell("response")})
        For Each row In rows
            s.Rows.Add(New List(Of SpreadsheetCellValue) From {If(row(0) Is Nothing, SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.TextCell(row(0))), SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.TextCell(row(1))})
        Next
        s.RowCount = s.Rows.Count : Return s
    End Function
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub AlignedPairAdmissionRetainsExactContributorsAndWholeSkippedRow(header As Boolean)
        Dim raw = Pairs(header), options As New SpreadsheetContingencyPairsParseOptions With {.SecondColumnIndex = 2, .Missing = SpreadsheetIncompleteObservationPolicy.Skip, .Header = If(header, SpreadsheetHeaderMode.Required, SpreadsheetHeaderMode.None)}
        Dim ids = Enumerable.Range(0, raw.RowCount).Select(Function(i) 10 + i * 3).ToArray()
        Dim map As New CategoricalSourceMap(Nothing, ids, {New SpreadsheetFrameColumn("a", 4, 3), New SpreadsheetFrameColumn("gap", 7, 0), New SpreadsheetFrameColumn("b", 12, 9)})
        Dim input = AssertPrepared(CategoricalInputPreparation.PreparePairs(raw, options, map))
        Assert.AreEqual(CategoricalOriginKind.IndividualPairs, input.OriginKind)
        CollectionAssert.AreEqual(New Long() {2, 1, 1, 2}, input.Table.Counts.SelectMany(Function(r) r).ToArray())
        CollectionAssert.AreEqual(New Long() {3, 3}, input.Table.RowTotals) : Assert.AreEqual(6L, input.Table.GrandTotal)
        Assert.AreEqual(6, input.Pairs.Count) : Assert.AreEqual(1, input.ExcludedPairs.Count)
        Assert.AreEqual(0, input.Selection.Sources.Count)
        Assert.IsTrue(input.Cells.All(Function(c) c.Source Is Nothing AndAlso c.Contributors.Count = c.Count))
        Dim offset = If(header, 1, 0)
        CollectionAssert.AreEqual(New Integer() {ids(offset), ids(offset + 4)}, input.Cells(0).Contributors.Select(Function(p) p.First.WorksheetRow).ToArray())
        Assert.AreEqual(ids(offset + 2), input.ExcludedPairs(0).First.WorksheetRow)
        Assert.AreEqual(4, input.Pairs(0).First.SelectedColumn) : Assert.AreEqual(12, input.Pairs(0).Second.SelectedColumn)
        Assert.AreEqual(9, input.Pairs(0).Second.WorksheetColumn) : Assert.AreEqual(If(header, 2, 0), input.Headers.Count)
        CollectionAssert.AreEqual(New String() {"A", "B"}, input.RowLevels.Select(Function(l) l.Value.DisplayText).ToArray())
        CollectionAssert.AreEqual(New String() {"Yes", "No"}, input.ColumnLevels.Select(Function(l) l.Value.DisplayText).ToArray())
        Dim fromPairs = CategoricalReportPreparation.RxC(input, New RxCReportOptions With {.Nominal = True})
        Dim counts = AssertPrepared(CategoricalInputPreparation.PrepareCounts(ContingencyInputPolicy.NumericSnapshot(New Double(,) {{2, 1}, {1, 2}}), NoLabels()))
        Dim fromCounts = CategoricalReportPreparation.RxC(counts, New RxCReportOptions With {.Nominal = True})
        Assert.IsTrue(fromPairs.Success)
        For i = 0 To fromPairs.Tables.Count - 1
            CollectionAssert.AreEqual(fromCounts.Tables(i).Model.Values.Cast(Of Object)().ToArray(), fromPairs.Tables(i).Model.Values.Cast(Of Object)().ToArray())
        Next
        raw.Rows(offset)(0).TextValue = "changed" : options.IgnoreTextCase = True
        Assert.AreEqual("A", input.Pairs(0).First.TextValue) : Assert.IsFalse(input.Parsing.IgnoreTextCase)
        Assert.ThrowsException(Of ArgumentException)(Sub() CategoricalInputPreparation.FromCountSelection(input.Selection))
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub PairTypedCategoryKeysAndCasePolicyNeverCollapseDisplayText(ignoreCase As Boolean)
        Dim s = Pairs() : s.Rows.RemoveAt(2) : s.RowCount -= 1
        s.Rows(0)(0) = SpreadsheetCellValue.NumberCell(1) : s.Rows(1)(0) = SpreadsheetCellValue.TextCell("1")
        s.Rows(2)(0) = SpreadsheetCellValue.BooleanCell(True) : s.Rows(3)(0) = SpreadsheetCellValue.TextCell("a")
        s.Rows(4)(0) = SpreadsheetCellValue.TextCell("A")
        Dim result = AssertPrepared(CategoricalInputPreparation.PreparePairs(s, New SpreadsheetContingencyPairsParseOptions With {.SecondColumnIndex = 2, .IgnoreTextCase = ignoreCase}))
        Assert.AreEqual(If(ignoreCase, 5, 6), result.RowLevels.Count)
        Assert.AreNotEqual(result.RowLevels(0).Value.Key, result.RowLevels(1).Value.Key)
        Assert.AreEqual(result.RowLevels(0).Value.DisplayText, result.RowLevels(1).Value.DisplayText)
        Assert.AreEqual(SpreadsheetCellKind.Bool, result.RowLevels(2).Value.Kind)
    End Sub

    <TestMethod>
    Public Sub PairDenseBudgetChecksDistinctCrossProductBeforeAllocationAndCancellationRefuses()
        Dim s As New SpreadsheetRangeData With {.ColumnCount = 2, .RowCount = 202}
        For r = 0 To s.RowCount - 1
            s.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(r Mod 101), SpreadsheetCellValue.NumberCell(r Mod 101)})
        Next
        Dim result = CategoricalInputPreparation.PreparePairs(s, New SpreadsheetContingencyPairsParseOptions())
        Assert.IsFalse(result.Success) : Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code = "categorical.dense-budget"))
        Assert.ThrowsException(Of OperationCanceledException)(Sub() CategoricalInputPreparation.PreparePairs(s, Nothing, cancellation:=New CancellationToken(True)))
        s.RowCount = 100 : s.Rows.RemoveRange(100, 102)
        Assert.AreEqual(10000, AssertPrepared(CategoricalInputPreparation.PreparePairs(s, Nothing)).Cells.Count)
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub ZeroMarginsRetainOriginalCountIdentityAndQualifyEffectiveInference(kind As Integer)
        Dim raw As Double(,) = If(kind = 0, New Double(,) {{12, 8, 0}, {5, 15, 0}, {0, 0, 0}}, If(kind = 1, New Double(,) {{12, 8}, {0, 0}}, New Double(,) {{12, 0}, {0, 0}}))
        Dim input = AssertPrepared(CategoricalInputPreparation.PrepareCounts(ContingencyInputPolicy.NumericSnapshot(raw), NoLabels()))
        Dim prepared = CategoricalReportPreparation.RxC(input, New RxCReportOptions With {.Nominal = True})
        Assert.AreEqual(raw.Length, input.Cells.Count) : Assert.AreEqual(raw.GetLength(0), input.Table.RowCount)
        Assert.AreEqual(kind = 0, prepared.PearsonAvailable)
        If kind = 0 Then Assert.AreEqual(1, prepared.EffectiveDegreesOfFreedom)
        If kind > 0 Then
            Assert.IsTrue(prepared.Validation.Issues.Any(Function(i) i.Code = "categorical.pearson-unavailable"))
            Assert.IsTrue(prepared.Probabilities.Where(Function(p) p.TableIndex=1).All(Function(p) Not p.Available AndAlso Not p.Value.HasValue))
        End If
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(7)> <DataRow(20)>
    Public Sub SingleProportionUsesOwnerFullPrecisionMetricsAndOnlyActualPRow(responders As Integer)
        Dim input = CategoricalReportPreparation.PrepareProportions(ProportionsMode.SingleSample, IndependentProportionsHypothesis.Superiority, 20, responders, Double.NaN, Double.NaN, Double.NaN, 0.05, Double.NaN)
        Assert.IsTrue(input.Success)
        Dim prepared = CategoricalReportPreparation.Proportions(input.Data)
        Assert.IsTrue(prepared.Success) : Assert.AreEqual(responders / 20.0, input.Data.Rates(0).Value)
        Assert.AreEqual(1, prepared.Probabilities.Count) : Assert.AreEqual(5, prepared.Probabilities(0).BodyRow)
        Assert.IsInstanceOfType(prepared.Report.Tables(0).Body(3, 1), GetType(String))
        If responders = 7 Then
            Assert.AreEqual(0.18119182410108206, prepared.Report.Metrics.Single(Function(m) m.Name = "single.lower").Value, 0.000000000001)
            Assert.AreEqual(0.5671457233147638, prepared.Report.Metrics.Single(Function(m) m.Name = "single.upper").Value, 0.000000000001)
            Assert.AreEqual(0.26317596435546875, prepared.Probabilities(0).Value.Value, 0.000000000001)
        End If
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub IndependentProportionContrastAndExactComponentRolesUseActualReport(hypothesis As Integer)
        Dim input = CategoricalReportPreparation.PrepareProportions(ProportionsMode.Independent, CType(hypothesis, IndependentProportionsHypothesis), 20, 12, 20, 8, Double.NaN, 0.05, 0.3)
        Assert.IsTrue(input.Success)
        Dim prepared = CategoricalReportPreparation.Proportions(input.Data)
        Assert.IsTrue(prepared.Success)
        CollectionAssert.AreEqual(New Integer() {12, 8, 8, 12}, input.Data.Request.IndependentFisherTable().Cast(Of Integer)().ToArray())
        Assert.AreEqual(If(hypothesis = 0, 0.2, -0.2), CDbl(prepared.Report.Tables(0).Body(6, 1)), 0.000000000001)
        CollectionAssert.AreEqual(If(hypothesis = 0, New Integer() {9, 10}, If(hypothesis = 1, New Integer() {13}, New Integer() {12, 14, 15})), prepared.Probabilities.Select(Function(p) p.BodyRow).ToArray())
        If hypothesis = 0 Then
            Assert.AreEqual(-0.1018193360833336, prepared.Report.Metrics.Single(Function(m) m.Name = "independent.lower").Value, 0.0000000001)
            Assert.AreEqual(0.4562462593317725, prepared.Report.Metrics.Single(Function(m) m.Name = "independent.upper").Value, 0.0000000001)
            Assert.AreNotEqual(prepared.Probabilities(0).Value.Value, prepared.Probabilities(1).Value.Value)
        End If
    End Sub

    <TestMethod>
    Public Sub PairedExclusiveAccountingIsNotIndependentOrMarginalInput()
        Dim input = CategoricalReportPreparation.PrepareProportions(ProportionsMode.Paired, IndependentProportionsHypothesis.Superiority, 30, 8, Double.NaN, 3, 9, 0.05, Double.NaN)
        Assert.IsTrue(input.Success)
        Dim prepared = CategoricalReportPreparation.Proportions(input.Data)
        Assert.IsTrue(prepared.Success)
        CollectionAssert.AreEqual(New Integer() {9, 8, 3, 10}, input.Data.Request.PairedOutcomeTable().Cast(Of Integer)().ToArray())
        CollectionAssert.AreEqual(New Integer() {10, 8, 3, 9}, input.Data.Request.CoreLiddellTable().Cast(Of Integer)().ToArray())
        Assert.AreEqual(17, input.Data.Rates(0).Responders) : Assert.AreEqual(12, input.Data.Rates(1).Responders)
        Assert.AreEqual(17.0 / 30, input.Data.Rates(0).Value) : Assert.AreEqual(0.4, input.Data.Rates(1).Value)
        Assert.AreEqual(5.0 / 30, prepared.Report.Metrics.Single(Function(m) m.Name = "paired.estimate").Value, 0.000000000001)
        Assert.AreEqual(9, prepared.Report.Tables(0).Body.GetLength(0)) : Assert.AreEqual(9, prepared.Probabilities.Single().BodyRow)
        Assert.IsFalse(CategoricalReportPreparation.PrepareProportions(ProportionsMode.Paired, IndependentProportionsHypothesis.Superiority, 30, 17, 0, 12, 9, 0.05, 0).Success)
    End Sub

    <DataTestMethod> <DataRow("boolean")> <DataRow("text")> <DataRow("date")> <DataRow("policy")> <DataRow("culture")>
    <DataRow("shape")> <DataRow("minimum")> <DataRow("null")>
    Public Sub ExplicitCountPoliciesAndShapeRefusalsNeverPublishPreparation(kind As String)
        Dim s=Counts(), options=NoLabels()
        Select Case kind
            Case "boolean":s.Rows(1)(1)=SpreadsheetCellValue.BooleanCell(True)
            Case "text":s.Rows(1)(1)=SpreadsheetCellValue.TextCell("15")
            Case "date":s.Rows(1)(1)=SpreadsheetCellValue.TextCell(New DateTime(2026,12,12).ToString("O",CultureInfo.InvariantCulture))
            Case "policy":options.CellPolicy.Errors=CType(999,SpreadsheetErrorPolicy)
            Case "culture":options.CellPolicy.NumericText=SpreadsheetNumericTextPolicy.ExplicitCulture:options.CellPolicy.NumericCultureName="invalid-culture-name-42"
            Case "shape":s.Rows(1).RemoveAt(1)
            Case "minimum":options.MinimumRows=3
            Case "null":s=Nothing
        End Select
        Dim result=CategoricalInputPreparation.PrepareCounts(s,options)
        Assert.IsFalse(result.Success,kind):Assert.IsNull(result.Data)
    End Sub
    <TestMethod>
    Public Sub NumberFormatsDoNotInventDatesOrCoerceTypedCountIdentity()
        Dim raw=Counts():raw.Rows(0)(0).NumberFormat="yyyy-mm-dd"
        Dim input=AssertPrepared(CategoricalInputPreparation.PrepareCounts(raw,NoLabels()))
        Assert.AreEqual(12L,input.Cells(0).Count):Assert.AreEqual("yyyy-mm-dd",input.Cells(0).Source.NumberFormat)
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub KnownCaptureCoordinatesCannotBeReboundToEqualValuedSwappedSources(rows As Boolean)
        Dim raw=Labeled():raw.Rows(2)(2)=SpreadsheetCellValue.NumberCell(-1)
        If rows Then raw.StartRow=6 Else raw.StartColumn=2
        Dim result=CategoricalInputPreparation.PrepareCounts(raw,New SpreadsheetContingencyCountParseOptions(),Map())
        Assert.IsFalse(result.Success):Assert.IsNull(result.Data)
        Dim issue=result.Validation.Issues.Single(Function(i) i.Code="contingency.invalid-count")
        If rows Then Assert.AreEqual(0,issue.WorksheetRow) Else Assert.AreEqual(0,issue.WorksheetColumn)
    End Sub
    <DataTestMethod> <DataRow("skip-error")> <DataRow("reject-missing")> <DataRow("auto")> <DataRow("header")> <DataRow("same-role")> <DataRow("invalid-role")>
    Public Sub PairRefusalsPreserveAdmissionAndParserDiagnosticIdentity(kind As String)
        Dim s=Pairs(True),options As New SpreadsheetContingencyPairsParseOptions With {.SecondColumnIndex=2,.Header=SpreadsheetHeaderMode.Required,.Missing=SpreadsheetIncompleteObservationPolicy.Skip}
        Select Case kind
            Case "skip-error":s.Rows(2)(2)=SpreadsheetCellValue.ErrorCell("#N/A","native-42")
            Case "reject-missing":options.Missing=SpreadsheetIncompleteObservationPolicy.Reject
            Case "auto":options.Header=SpreadsheetHeaderMode.Auto
            Case "header":s.Rows(0)(2)=SpreadsheetCellValue.NumberCell(1)
            Case "same-role":options.SecondColumnIndex=0
            Case "invalid-role":options.SecondColumnIndex=3
        End Select
        Dim old=RectangularCategoricalParsers.ParseContingencyPairs(s,options), result=CategoricalInputPreparation.PreparePairs(s,options)
        Assert.IsFalse(old.Success):Assert.IsFalse(result.Success):Assert.IsNull(result.Data)
        CollectionAssert.AreEqual(old.Validation.Issues.Select(Function(i) i.Code & "|" & i.Message & "|" & i.FieldPath).ToArray(),result.Validation.Issues.Select(Function(i) i.Code & "|" & i.Message & "|" & i.FieldPath).ToArray())
    End Sub
    <DataTestMethod> <DataRow(0,0)> <DataRow(0,1)> <DataRow(1,0)>
    Public Sub SingleNOneAndPairedDiscordanceBoundariesUseExistingOwner(a As Integer,b As Integer)
        Dim singleInput=CategoricalReportPreparation.PrepareProportions(ProportionsMode.SingleSample,IndependentProportionsHypothesis.Superiority,1,a,Double.NaN,Double.NaN,Double.NaN,0.05,Double.NaN)
        Assert.IsTrue(singleInput.Success):Assert.IsTrue(CategoricalReportPreparation.Proportions(singleInput.Data).Success)
        Dim paired=CategoricalReportPreparation.PrepareProportions(ProportionsMode.Paired,IndependentProportionsHypothesis.Superiority,30,a,Double.NaN,b,9,0.05,Double.NaN)
        Assert.IsTrue(paired.Success)
        Dim actual=CategoricalReportPreparation.Proportions(paired.Data),owner=ProportionsReportPolicy.Analyze(paired.Data.Request)
        Assert.AreEqual(owner.Success,actual.Success)
        Assert.AreEqual(owner.Tables.Count,actual.Tables.Count)
        If owner.Success Then CollectionAssert.AreEqual(owner.Tables(0).Body.Cast(Of Object)().ToArray(),actual.Report.Tables(0).Body.Cast(Of Object)().ToArray())
    End Sub
    <DataTestMethod> <DataRow("n0")> <DataRow("r-over")> <DataRow("fraction")> <DataRow("alpha")> <DataRow("ni-alpha")> <DataRow("margin")> <DataRow("paired-sum")> <DataRow("combined-overflow")>
    Public Sub InvalidRelevantProportionsOptionsRetainOwnerRefusal(kind As String)
        Dim mode=ProportionsMode.Independent,hypothesis=IndependentProportionsHypothesis.Noninferiority
        Dim n1 As Double=20,r1 As Double=12,n2 As Double=20,r2 As Double=8,both As Double=0,alpha As Double=0.05,margin As Double=0.3
        Select Case kind
            Case "n0":n1=0
            Case "r-over":r1=21
            Case "fraction":r2=8.5
            Case "alpha":alpha=Double.NaN
            Case "ni-alpha":alpha=0.5
            Case "margin":margin=0
            Case "paired-sum":mode=ProportionsMode.Paired:both=9
            Case "combined-overflow":n1=Integer.MaxValue:n2=1
        End Select
        Dim result=CategoricalReportPreparation.PrepareProportions(mode,hypothesis,n1,r1,n2,r2,both,alpha,margin)
        Assert.IsFalse(result.Success):Assert.IsNull(result.Data)
        Assert.AreEqual(0,CategoricalReportPreparation.Proportions(result.Data).Tables.Count)
    End Sub
    <DataTestMethod> <DataRow("two-by-two")> <DataRow("rxc")> <DataRow("pairs")> <DataRow("single")>
    <DataRow("independent")> <DataRow("noninferiority")> <DataRow("equivalence")> <DataRow("paired")>
    Public Sub ActualPreparedReportPassiveCodecAndPlanRetainExactTypedCellsAndRoles(kind As String)
        Dim prepared As PreparedCategoricalReport
        If kind="two-by-two" OrElse kind="rxc" OrElse kind="pairs" Then
            Dim input=If(kind="pairs",AssertPrepared(CategoricalInputPreparation.PreparePairs(Pairs(),New SpreadsheetContingencyPairsParseOptions With {.SecondColumnIndex=2,.Missing=SpreadsheetIncompleteObservationPolicy.Skip})),AssertPrepared(CategoricalInputPreparation.PrepareCounts(Labeled(),New SpreadsheetContingencyCountParseOptions(),Map())))
            prepared=If(kind="rxc",CategoricalReportPreparation.RxC(input,New RxCReportOptions With {.Nominal=True}),CategoricalReportPreparation.TwoByTwo(input,New TwoByTwoReportOptions With {.Fisher=True,.ChiSquare=True,.OddsRatio=True,.RiskRatio=True}))
        Else
            Dim mode=If(kind="single",ProportionsMode.SingleSample,If(kind="paired",ProportionsMode.Paired,ProportionsMode.Independent))
            Dim hypothesis=If(kind="noninferiority",IndependentProportionsHypothesis.Noninferiority,If(kind="equivalence",IndependentProportionsHypothesis.Equivalence,IndependentProportionsHypothesis.Superiority))
            Dim input=CategoricalReportPreparation.PrepareProportions(mode,hypothesis,If(mode=ProportionsMode.Paired,30,20),If(mode=ProportionsMode.SingleSample,7,If(mode=ProportionsMode.Paired,8,12)),20,If(mode=ProportionsMode.Paired,3,8),9,0.05,0.3)
            Assert.IsTrue(input.Success):prepared=CategoricalReportPreparation.Proportions(input.Data)
        End If
        Assert.IsTrue(prepared.Success)
        Dim document As New OutputDocument(prepared.Tables.Select(Function(t) DirectCast(New OutputTableArtifact("table-" & t.Index.ToString(CultureInfo.InvariantCulture),t.Model),OutputArtifact)))
        Dim wire=PortableOutputCodec.WriteDocument(document),roundtrip=PortableOutputCodec.ReadDocument(wire)
        Assert.AreEqual(wire,PortableOutputCodec.WriteDocument(roundtrip))
        Dim semantic=OutputSemanticPlanner.Create(document,Nothing,0.05,""),layout=OutputLayoutPlanner.Create(document,New SpreadsheetOutputTarget With {.Destination=SpreadsheetOutputDestination.CurrentWorksheet,.StartRow=3,.StartColumn=8},semanticPlan:=semantic)
        Dim plan=OfficeOutputPlanAdapter.PrepareWithPortableErrors(document,semantic,layout)
        Assert.AreEqual(prepared.Tables.Count,plan.Tables.Count)
        For i=0 To prepared.Tables.Count-1
            Dim actual=DirectCast(roundtrip.Artifacts(i),OutputTableArtifact).Model,owner=prepared.Report.Tables(i).ToCoreTable().ToOutputModel()
            CollectionAssert.AreEqual(owner.PvalueColumns.ToArray(),actual.PvalueColumns.ToArray())
            CollectionAssert.AreEqual(owner.PvalueCells.ToArray(),actual.PvalueCells.ToArray())
            For r=0 To owner.RowCount-1
                For c=0 To owner.ColumnCount-1
                    Dim raw=owner.Values(r,c),restored=actual.Values(r,c)
                    If raw Is Nothing Then
                        Assert.IsNull(restored)
                    Else
                        Assert.AreEqual(raw.GetType(),restored.GetType())
                        If TypeOf raw Is Double Then
                            Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(raw)),BitConverter.DoubleToInt64Bits(CDbl(restored)))
                            If Not Double.IsNaN(CDbl(raw)) AndAlso Not Double.IsInfinity(CDbl(raw)) Then
                                Dim rr=r,cc=c
                                Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(raw)),BitConverter.DoubleToInt64Bits(plan.Tables(i).Cells.Single(Function(cell) cell.Row=rr AndAlso cell.Column=cc).Value.NumberValue.Value))
                            End If
                        Else
                            Assert.AreEqual(raw,restored)
                        End If
                    End If
                Next
            Next
        Next
        Dim folder=System.IO.Path.Combine(TestContext.TestRunDirectory,"categorical-" & kind)
        System.IO.Directory.CreateDirectory(folder)
        Dim file=System.IO.Path.Combine(folder,"document.json"):System.IO.File.WriteAllText(file,wire):TestContext.AddResultFile(file)
        Dim source As New List(Of String) From {"origin=" & If(prepared.Contingency Is Nothing,"scalar-proportions",prepared.Contingency.OriginKind.ToString())}
        If prepared.Contingency IsNot Nothing Then
            For Each cell In prepared.Contingency.Cells
                source.Add(String.Join(vbTab,{"count",cell.RowIndex.ToString(CultureInfo.InvariantCulture),cell.ColumnIndex.ToString(CultureInfo.InvariantCulture),cell.Count.ToString(CultureInfo.InvariantCulture)}))
                For Each pair In cell.Contributors
                    source.Add(String.Join(vbTab,{"pair",pair.First.SelectedRow.ToString(CultureInfo.InvariantCulture),pair.First.WorksheetRow.ToString(CultureInfo.InvariantCulture),pair.First.SelectedColumn.ToString(CultureInfo.InvariantCulture),pair.Second.SelectedColumn.ToString(CultureInfo.InvariantCulture)}))
                Next
                If cell.Source IsNot Nothing Then source.Add(String.Join(vbTab,{"cell",cell.Source.SelectedRow.ToString(CultureInfo.InvariantCulture),cell.Source.SelectedColumn.ToString(CultureInfo.InvariantCulture),cell.Source.WorksheetRow.ToString(CultureInfo.InvariantCulture),cell.Source.WorksheetColumn.ToString(CultureInfo.InvariantCulture),cell.Source.Kind.ToString()}))
            Next
        Else
            For Each currentRate As CategoricalRate In prepared.Proportions.Rates
                source.Add(currentRate.Name & vbTab & currentRate.Responders.ToString(CultureInfo.InvariantCulture) & vbTab & currentRate.Total.ToString(CultureInfo.InvariantCulture) & vbTab & BitConverter.DoubleToInt64Bits(currentRate.Value).ToString(CultureInfo.InvariantCulture))
            Next
        End If
        For Each p In prepared.Probabilities
            source.Add(String.Join(vbTab,{"p",p.TableIndex.ToString(CultureInfo.InvariantCulture),p.BodyRow.ToString(CultureInfo.InvariantCulture),p.BodyColumn.ToString(CultureInfo.InvariantCulture),p.Available.ToString()}))
        Next
        file=System.IO.Path.Combine(folder,"source.tsv"):System.IO.File.WriteAllLines(file,source):TestContext.AddResultFile(file)
#If NETCOREAPP Then
        Dim settings As New System.Text.Json.JsonSerializerOptions With {.PropertyNamingPolicy=System.Text.Json.JsonNamingPolicy.CamelCase}
        file=System.IO.Path.Combine(folder,"plan.json"):System.IO.File.WriteAllText(file,System.Text.Json.JsonSerializer.Serialize(plan,settings)):TestContext.AddResultFile(file)
#End If
    End Sub

    Private Shared Function PhysicalColumn(values As Double(), startRow As Integer, column As Integer) As SpreadsheetRangeData
        Dim matrix(values.Length - 1, 0) As Double
        For i=0 To values.Length-1:matrix(i,0)=values(i):Next
        Dim raw=ContingencyInputPolicy.NumericSnapshot(matrix)
        raw.StartRow=startRow:raw.StartColumn=column:raw.WorkbookId="book":raw.WorkbookName="Synthetic.xlsx":raw.WorksheetId="sheet":raw.WorksheetName="Input"
        raw.Address=If(column=3,"C","I") & startRow.ToString(CultureInfo.InvariantCulture) & ":" & If(column=3,"C","I") & (startRow+values.Length-1).ToString(CultureInfo.InvariantCulture)
        Return raw
    End Function
    <DataTestMethod> <DataRow("joined")> <DataRow("invalid-count")> <DataRow("blank-zero")> <DataRow("duplicate-label")> <DataRow("typed-label")>
    Public Sub ExistingTransportRetainsPerAreaSourcesOnAdmittedAndRejectedCounts(kind As String)
        Dim frame As SpreadsheetTypedParseResult(Of SpreadsheetTransportFrame),options=NoLabels()
        If kind="duplicate-label" OrElse kind="typed-label" Then
            Dim raw=Labeled():raw.StartRow=5:raw.StartColumn=2:options=New SpreadsheetContingencyCountParseOptions()
            If kind="duplicate-label" Then
                raw.Rows(2)(0)=SpreadsheetCellValue.TextCell("A")
            Else
                raw.Rows(0)(1)=SpreadsheetCellValue.NumberCell(1):raw.Rows(0)(2)=SpreadsheetCellValue.TextCell("1")
            End If
            frame=SpreadsheetSelectionTransport.Capture(raw,{5,6,10})
        Else
            Dim first=PhysicalColumn({99,12,5},4,3),second=PhysicalColumn({8,15},5,9)
            If kind="invalid-count" Then second.Rows(1)(0)=SpreadsheetCellValue.NumberCell(-1)
            If kind="blank-zero" Then second.Rows(1)(0)=SpreadsheetCellValue.BlankCell():options.TreatMissingAsZero=True
            Dim ranges As New SpreadsheetRangeSetData:ranges.Ranges.Add(first):ranges.Ranges.Add(second)
            frame=SpreadsheetSelectionTransport.JoinColumns(ranges,SpreadsheetAreaAlignment.PhysicalIntersection)
        End If
        Assert.IsTrue(frame.Success,String.Join(";",frame.Validation.Issues.Select(Function(i) i.Code & ":" & i.Message)))
        Dim result=CategoricalInputPreparation.PrepareTransportCounts(frame.Data,options,acquisitionIssues:=frame.Validation.Issues)
        If kind="invalid-count" OrElse kind="duplicate-label" Then
            Assert.IsFalse(result.Success):Assert.IsNull(result.Data)
            Dim issue=result.Validation.Issues.Single(Function(i) i.Code=If(kind="invalid-count","contingency.invalid-count","category.duplicate"))
            Assert.AreEqual(If(kind="invalid-count",6,10),issue.WorksheetRow):Assert.AreEqual(If(kind="invalid-count",9,2),issue.WorksheetColumn)
            Assert.AreEqual(If(kind="invalid-count",2,3),issue.SelectedRow):Assert.AreEqual(1,issue.SelectedColumn)
            Return
        End If
        Dim input=result.Data:Assert.IsTrue(result.Success):Assert.AreSame(frame.Data,input.Transport)
        If kind="typed-label" Then
            Assert.AreEqual(input.ColumnLevels(0).Value.DisplayText,input.ColumnLevels(1).Value.DisplayText)
            Assert.AreNotEqual(input.ColumnLevels(0).Value.Key,input.ColumnLevels(1).Value.Key)
            Assert.AreEqual(SpreadsheetCellKind.Number,input.ColumnLevels(0).Source.Kind):Assert.AreEqual(SpreadsheetCellKind.Text,input.ColumnLevels(1).Source.Kind)
        Else
            Assert.AreEqual(2,input.Cells(0).Source.SelectedRow):Assert.AreEqual(1,input.Cells(1).Source.SelectedRow)
            Assert.AreEqual(3,input.Cells(0).Source.WorksheetColumn):Assert.AreEqual(9,input.Cells(1).Source.WorksheetColumn)
            Assert.AreEqual(0,input.Transport.SourceAt(0,0).AreaIndex):Assert.AreEqual(1,input.Transport.SourceAt(0,1).AreaIndex)
            Assert.AreEqual(If(kind="blank-zero",25L,40L),input.Table.GrandTotal)
            If kind="blank-zero" Then
                Assert.AreEqual(SpreadsheetCellKind.Blank,input.Cells(3).Source.Kind)
                Assert.IsTrue(input.Validation.Issues.Any(Function(i) i.Code="contingency.missing-zero" AndAlso i.WorksheetRow=6 AndAlso i.WorksheetColumn=9))
            End If
        End If
        Assert.IsTrue(CategoricalReportPreparation.RxC(input,New RxCReportOptions()).Success)
        Dim copied=input.Transport.Data:copied.Rows(0)(0)=SpreadsheetCellValue.NumberCell(999)
        Assert.AreNotEqual(999.0,input.Cells(0).Source.NumberValue)
    End Sub

    <TestMethod>
    Public Sub ErrorBearingSelectionCannotReachReportPreparation()
        Dim parsed=ContingencyInputPolicy.Parse(Counts(),NoLabels())
        Assert.IsTrue(parsed.Success)
        Dim validation As New SpreadsheetValidationReport({New SpreadsheetValidationIssue("capture.stale",SpreadsheetValidationSeverity.Error,"The selected capture is stale.","capture")})
        Assert.ThrowsException(Of ArgumentException)(Sub() CategoricalInputPreparation.FromCountSelection(parsed.Data,validation,NoLabels()))
        Dim warning As New SpreadsheetValidationReport({New SpreadsheetValidationIssue("capture.qualified",SpreadsheetValidationSeverity.Warning,"Coordinates are unknown.","capture")})
        Dim input=CategoricalInputPreparation.FromCountSelection(parsed.Data,warning,NoLabels())
        Assert.IsTrue(CategoricalReportPreparation.TwoByTwo(input,New TwoByTwoReportOptions With {.ChiSquare=True}).Success)
        Assert.AreSame(warning,input.Validation)
    End Sub

End Class
