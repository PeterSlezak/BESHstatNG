Option Explicit On
Option Strict On
Imports BESHStatNG.Core.contingencytable
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ContingencyPolicyTests
    Friend Shared Sub SameTables(before As List(Of ResultTable), after As ContingencyReportResult)
        Assert.IsTrue(after.Success, String.Join(";", after.Validation.Issues.Select(Function(i) i.Code & ":" & i.Message)))
        Assert.AreEqual(before.Count, after.Tables.Count)
        For i = 0 To before.Count - 1
            Dim a = before(i).ToOutputModel(), b = after.Tables(i).ToCoreTable().ToOutputModel()
            Dim expected = DirectCast(a.Values.Clone(), Object(,))
            Dim expectedRoles = a.PvalueCells.ToArray()
            If CStr(expected(0, 0)) = "Odds Ratio" Then
                'Keep the original characterization untouched. Only these accepted
                'method/estimate labels and nonfinite presentation cells have successors.
                Assert.AreEqual(4, a.RowCount) : Assert.AreEqual(2, a.ColumnCount)
                Assert.AreEqual("OR", expected(1, 0))
                expected(1, 0) = "OR (sample cross-product)"
                Dim estimate = CDbl(expected(1, 1))
                If Double.IsNaN(estimate) Then
                    expected(1, 1) = "Undefined (degenerate margins)"
                ElseIf Double.IsPositiveInfinity(estimate) Then
                    expected(1, 1) = "Infinity"
                End If
                Dim oldLabel = CStr(expected(3, 0))
                Assert.IsTrue(oldLabel.EndsWith(" (Cornfield)", StringComparison.Ordinal))
                expected(3, 0) = oldLabel.Substring(0, oldLabel.Length - " (Cornfield)".Length) & " (Conditional mid-p (Cornfield))"
            End If
            If CStr(expected(0, 0)) = "Fisher's Exact Test" Then
                ' D1a qualifies the two legacy smaller-tail rows; shape, exact bits and roles still match.
                Assert.AreEqual("one-sided P-value", expected(1, 0))
                Assert.AreEqual("one-sided mid P-value", expected(3, 0))
                expected(1, 0) = "One-sided P-value (smaller probability-filtered tail)"
                expected(3, 0) = "One-sided mid P-value (smaller probability-filtered tail)"
            End If
            If CStr(expected(0, 0)) = "Cochran-Armitage Test for Linear Trend" Then
                ' D2e changes the incorrect caption only here; independent tests assert the new inputs and probabilities.
                Assert.AreEqual("two-sided P-value for Linear Trend", expected(4, 0))
                expected(4, 0) = "two-sided P-value for Departure from Linear Trend"
            End If
            If CStr(expected(0, 0)) = "Pearson's Chi-squared Test" AndAlso Double.IsNaN(CDbl(expected(2, 1))) Then
                expected(2, 1) = "Unavailable: effective margins leave no Pearson degrees of freedom."
                expectedRoles = Array.Empty(Of Global.BESHStatNG.Core.ResultTableCellAddress)()
            End If
            CollectionAssert.AreEqual(expected.Cast(Of Object)().ToArray(), b.Values.Cast(Of Object)().ToArray(), "Table " & i.ToString())
            For r = 0 To expected.GetLength(0) - 1
                For c = 0 To expected.GetLength(1) - 1
                    Dim left = expected(r, c), right = b.Values(r, c)
                    If left IsNot Nothing Then Assert.AreEqual(left.GetType(), right.GetType(), "Boxed table cell type")
                    If TypeOf left Is Double Then Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(left)), BitConverter.DoubleToInt64Bits(CDbl(right)), "Exact same-result scalar bits")
                Next
            Next
            Assert.AreEqual(a.RowCount, b.RowCount)
            Assert.AreEqual(a.ColumnCount, b.ColumnCount)
            Assert.AreEqual(a.HeaderTopRows, b.HeaderTopRows)
            Assert.AreEqual(a.HeaderLeftColumns, b.HeaderLeftColumns)
            Assert.AreEqual(a.TitleRows, b.TitleRows) : Assert.AreEqual(a.FooterRows, b.FooterRows)
            Assert.AreEqual(a.IsResultTable, b.IsResultTable)
            CollectionAssert.AreEqual(a.PvalueColumns.ToArray(), b.PvalueColumns.ToArray())
            CollectionAssert.AreEqual(expectedRoles, b.PvalueCells.ToArray())
        Next
    End Sub
    Friend Shared Function Counts(values As Double(,)) As ContingencyCountSelection
        Dim result = ContingencyInputPolicy.Parse(ContingencyInputPolicy.NumericSnapshot(values), New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = False, .HasRowLabels = False})
        Assert.IsTrue(result.Success)
        Return result.Data
    End Function

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub TwoByTwo_AllSelected_ExactLegacySemanticSnapshot(culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim input = ContingencyInputPolicy.FromDialog(12, 5, 7, 19).Data
            For Each alpha In {0.05, 0.1, 0.075}
                Dim options As New TwoByTwoReportOptions With {.Alpha = alpha, .Fisher = True, .ChiSquare = True, .Association = True, .Liddell = True, .OddsRatio = True, .RiskRatio = True}
                Dim report = ContingencyReportPolicy.TwoByTwo(input, options)
                SameTables(ContingencyLegacyCharacterization.TwoByTwo(input.CoreCounts, options), report)
                Assert.AreEqual(7, report.Tables.Count)
                Dim odds = Global.BESHStatNG.Core.contingencytable.OddsRatio(input.CoreCounts, alpha), risk = Global.BESHStatNG.Core.contingencytable.RiskRatio(input.CoreCounts, alpha)
                Assert.AreEqual(odds.Item1.LowerLimit, report.Metrics.Single(Function(m) m.Name = "or.woolf.lower").Value)
                Assert.AreEqual(risk.UpperLimit, report.Metrics.Single(Function(m) m.Name = "rr.upper").Value)
                Assert.IsTrue(Math.Abs(odds.Item1.Estimate - Global.BESHStatNG.Core.contingencytable.OddsRatio(New Integer(,) {{7,19},{12,5}}, alpha).Item1.Estimate) > 1)
                Assert.IsTrue(Math.Abs(risk.Estimate - Global.BESHStatNG.Core.contingencytable.RiskRatio(New Integer(,) {{12,7},{5,19}}, alpha).Estimate) > 0.01)
            Next
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)>
    Public Sub TwoByTwo_IndividualOptions_AndAssociationImpliesChi2(optionIndex As Integer)
        Dim options As New TwoByTwoReportOptions With {.Fisher = optionIndex = 0, .ChiSquare = optionIndex = 1, .Association = optionIndex = 2,
            .Liddell = optionIndex = 3, .OddsRatio = optionIndex = 4, .RiskRatio = optionIndex = 5}
        Dim input = ContingencyInputPolicy.FromDialog(12, 5, 7, 19).Data
        Dim report = ContingencyReportPolicy.TwoByTwo(input, options)
        If optionIndex = 6 Then
            Assert.IsFalse(report.Success) : Assert.AreEqual(0, report.Tables.Count)
        Else
            SameTables(ContingencyLegacyCharacterization.TwoByTwo(input.CoreCounts, options), report)
        End If
    End Sub

    <DataTestMethod> <DataRow(1000, False)> <DataRow(1001, False)> <DataRow(1001, True)>
    Public Sub FisherGuardAndNoPartialResult(n As Integer, chi As Boolean)
        Dim input = ContingencyInputPolicy.FromDialog(n - 3, 1, 1, 1).Data
        Dim result = ContingencyReportPolicy.TwoByTwo(input, New TwoByTwoReportOptions With {.Fisher = True, .ChiSquare = chi})
        Assert.AreEqual(n = 1000 OrElse chi, result.Success)
        Assert.AreEqual(n > 1000, result.Validation.Issues.Any(Function(i) i.Code = "contingency.fisher.too-large"))
        If Not result.Success Then Assert.AreEqual(0, result.Tables.Count)
    End Sub

    <DataTestMethod> <DataRow("fraction")> <DataRow("negative")> <DataRow("nan")> <DataRow("infinity")> <DataRow("blank")> <DataRow("error")> <DataRow("boolean")> <DataRow("text")> <DataRow("int32")> <DataRow("precision")>
    Public Sub InvalidCountHasCoordinatesAndNoCoreInput(kind As String)
        Dim f = ContingencyInputPolicy.NumericSnapshot(New Double(,) {{12,5},{7,19}})
        f.StartRow = 20 : f.StartColumn = 3
        Select Case kind
            Case "fraction" : f.Rows(0)(1) = SpreadsheetCellValue.NumberCell(1.5)
            Case "negative" : f.Rows(0)(1) = SpreadsheetCellValue.NumberCell(-1)
            Case "nan" : f.Rows(0)(1) = SpreadsheetCellValue.NumberCell(Double.NaN)
            Case "infinity" : f.Rows(0)(1) = SpreadsheetCellValue.NumberCell(Double.PositiveInfinity)
            Case "blank" : f.Rows(0)(1) = SpreadsheetCellValue.BlankCell()
            Case "error" : f.Rows(0)(1) = SpreadsheetCellValue.ErrorCell("#NUM!", "2036")
            Case "boolean" : f.Rows(0)(1) = SpreadsheetCellValue.BooleanCell(True)
            Case "text" : f.Rows(0)(1) = SpreadsheetCellValue.TextCell("1,5")
            Case "int32" : f.Rows(0)(1) = SpreadsheetCellValue.NumberCell(CDbl(Integer.MaxValue) + 1)
            Case "precision" : f.Rows(0)(1) = SpreadsheetCellValue.NumberCell(9007199254740992.0)
        End Select
        Dim result = ContingencyInputPolicy.Parse(f, New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = False, .HasRowLabels = False}, True, {40, 80})
        Assert.IsFalse(result.Success)
        Assert.IsNull(result.Data)
        Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.SelectedRow = 1 AndAlso i.SelectedColumn = 2 AndAlso i.WorksheetRow = 40 AndAlso i.WorksheetColumn = 4))
    End Sub

    <TestMethod>
    Public Sub ExplicitLabels_OrderTypesCaseAndHeadersRemainDistinct()
        Dim f As New SpreadsheetRangeData With {.RowCount = 3, .ColumnCount = 4, .StartRow = 10, .StartColumn = 7}
        f.Rows.Add(New List(Of SpreadsheetCellValue) From {Nothing, SpreadsheetCellValue.TextCell("0"), SpreadsheetCellValue.NumberCell(0), SpreadsheetCellValue.TextCell("z")})
        f.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("b"), SpreadsheetCellValue.NumberCell(12), SpreadsheetCellValue.NumberCell(5), SpreadsheetCellValue.NumberCell(1)})
        f.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("B"), SpreadsheetCellValue.NumberCell(7), SpreadsheetCellValue.NumberCell(19), SpreadsheetCellValue.NumberCell(2)})
        Dim parsed = ContingencyInputPolicy.Parse(f, New SpreadsheetContingencyCountParseOptions)
        Assert.IsTrue(parsed.Success)
        CollectionAssert.AreEqual(New String() {"b", "B"}, parsed.Data.Table.RowLevels.Select(Function(l) l.DisplayText).ToArray())
        Assert.AreNotEqual(parsed.Data.Table.ColumnLevels(0).Key, parsed.Data.Table.ColumnLevels(1).Key)
        Assert.AreEqual(11, parsed.Data.Sources(0).WorksheetRow)
        Assert.AreEqual(8, parsed.Data.Sources(0).WorksheetColumn)
        Assert.IsFalse(ContingencyInputPolicy.Parse(f, New SpreadsheetContingencyCountParseOptions With {.IgnoreTextCase = True}).Success)
        Assert.IsFalse(ContingencyInputPolicy.Parse(f, New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = False}).Success)
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub RxC_LegacyOrdinalNominalAndTrendSnapshots(shape As Integer)
        Dim values As Double(,) = If(shape = 0, New Double(,) {{4,5,6,7},{1,2,4,8},{9,6,4,2}}, If(shape = 1, New Double(,) {{12,5,7},{3,9,19}}, New Double(,) {{12,3},{5,9},{7,19}}))
        Dim input = Counts(values)
        For Each alpha In {0.05, 0.1}
            Dim options As New RxCReportOptions With {.Alpha = alpha, .Nominal = True, .Ordinal = True, .Trend = shape <> 0}
            Dim report = ContingencyReportPolicy.RxC(input, options)
            SameTables(ContingencyLegacyCharacterization.RxC(input.CoreCounts, options), report)
            Dim ordinal = Global.BESHStatNG.Core.contingencytable.cTableORDINALassoc(input.CoreCounts, alpha)
            Assert.AreEqual(ordinal.Item4.TestStatistics1, CDbl(report.Tables(3).Body(12,1)), 0.000000000001)
            CollectionAssert.AreEqual(New Integer() {4,8,12,16}, report.Tables(3).ToCoreTable().ToOutputModel().PvalueCells.Select(Function(p) p.BodyRow).ToArray())
        Next
    End Sub

    <TestMethod>
    Public Sub RxC_ExactRealSuccessAndInjectedFailurePreserveFallback()
        Dim input = Counts(New Double(,) {{1,2,3},{3,2,1}})
        Dim options As New RxCReportOptions With {.Exact = True}
        SameTables(ContingencyLegacyCharacterization.RxC(input.CoreCounts, options), ContingencyReportPolicy.RxC(input, options))
        Dim failed = ContingencyReportPolicy.RxC(input, options, Function(tab) ThrowExact())
        Assert.IsTrue(failed.Success)
        Assert.AreEqual(".error. not possible to compute", failed.Tables(2).Body(0,1))
        Assert.AreEqual(0, failed.Tables(2).ToCoreTable().ToOutputModel().PvalueCells.Count)
        Assert.IsTrue(failed.Validation.Issues.Any(Function(issue) issue.Code = "contingency.exact-unavailable"))
    End Sub
    Private Shared Function ThrowExact() As Double
        Throw New InvalidOperationException("Injected exact-engine failure; not a native test")
    End Function

    <TestMethod>
    Public Sub InvalidShapesMissingTotalsAndCopiesAreSafe()
        Assert.IsFalse(ContingencyInputPolicy.Parse(Nothing, Nothing).Success)
        Assert.IsFalse(ContingencyInputPolicy.FromDialog(0,0,0,0).Success)
        Assert.IsFalse(ContingencyInputPolicy.Parse(ContingencyInputPolicy.NumericSnapshot(New Double(,) {{1,2,3},{4,5,6}}), New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders=False,.HasRowLabels=False}, True).Success)
        Assert.IsFalse(ContingencyInputPolicy.FromDialog(Integer.MaxValue, 1, 0, 0).Success)
        Dim input = ContingencyInputPolicy.FromDialog(12,5,7,19).Data
        Dim matrix = input.CoreCounts : matrix(0,0) = 999
        Dim copy = input.Table.Counts : copy(0)(0) = 999
        Assert.AreEqual(12, input.CoreCounts(0,0))
        Dim report = ContingencyReportPolicy.TwoByTwo(input, New TwoByTwoReportOptions With {.ChiSquare=True})
        Dim body = report.Tables(0).Body : body(0,0) = 999
        Dim artifact = report.Tables(0).ToArtifact(0) : artifact.Model.Values(0,0) = 999
        Assert.AreEqual(12, report.Tables(0).Body(0,0))
        Assert.IsFalse(ContingencyReportPolicy.TwoByTwo(Nothing, New TwoByTwoReportOptions With {.ChiSquare=True}).Success)
        Assert.IsFalse(ContingencyReportPolicy.TwoByTwo(input, New TwoByTwoReportOptions With {.ChiSquare=True,.Alpha=Double.NaN}).Success)
        Assert.IsFalse(ContingencyReportPolicy.TwoByTwo(input, Nothing).Success)
        Assert.IsTrue(ContingencyReportPolicy.RxC(input, New RxCReportOptions With {.Trend=True}).Validation.HasWarnings)
        Dim oneRow=ContingencyInputPolicy.Parse(ContingencyInputPolicy.NumericSnapshot(New Double(,) {{1,2}}),New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders=False,.HasRowLabels=False,.MinimumRows=1}).Data
        Dim invalidReport=ContingencyReportPolicy.RxC(oneRow,New RxCReportOptions)
        Assert.IsFalse(invalidReport.Success)
        Assert.AreEqual("contingency.shape",invalidReport.Validation.Issues(0).Code)
    End Sub

    <DataTestMethod> <DataRow(0,5,7,19)> <DataRow(12,0,7,19)> <DataRow(12,5,0,19)>
    Public Sub ZeroCellsPreserveCoreUndefinedCIStringsWithoutParsing(a As Integer,b As Integer,c As Integer,d As Integer)
        Dim input=ContingencyInputPolicy.FromDialog(a,b,c,d).Data
        Dim options As New TwoByTwoReportOptions With {.OddsRatio=True,.RiskRatio=True}
        SameTables(ContingencyLegacyCharacterization.TwoByTwo(input.CoreCounts,options),ContingencyReportPolicy.TwoByTwo(input,options))
    End Sub

    <DataTestMethod><DataRow("")><DataRow("sk-SK")>
    Public Sub ConditionalReportFieldsAndBoundaryAvailabilityUseStoredResults(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim counts As Integer(,) = {{12, 5, 7, 19}, {12, 5, 7, 19}, {12, 5, 7, 19}, {0, 5, 7, 19}, {12, 0, 7, 19}, {12, 5, 0, 19}}
            Dim alpha As Double() = {0.05, 0.1, 0.075, 0.05, 0.05, 0.05}
            'Independent exact choose-product Decimal80/120 mid-tail inversions.
            'The established relative/log-endpoint budget remains 2e-13.
            Dim limits As Double(,) = {{1.6283392757903494, 26.47153538803337}, {1.9998794875651183, 20.635089624670595},
                {1.83014161064938, 22.953782965676725}, {0, 2.7980200406378124}, {6.9851861603645435, Double.PositiveInfinity}, {9.025876250257127, Double.PositiveInfinity}}
            For i = 0 To alpha.Length - 1
                Dim input = ContingencyInputPolicy.FromDialog(counts(i, 0), counts(i, 1), counts(i, 2), counts(i, 3)).Data
                Dim options As New TwoByTwoReportOptions With {.Alpha = alpha(i), .OddsRatio = True, .RiskRatio = True}
                Dim report = ContingencyReportPolicy.TwoByTwo(input, options)
                SameTables(ContingencyLegacyCharacterization.TwoByTwo(input.CoreCounts, options), report)
                Dim interval = report.Intervals.Single(Function(v) v.Id = "or.cornfield")
                Assert.IsTrue(interval.Available)
                For endpoint = 0 To 1
                    Dim actual = If(endpoint = 0, interval.LowerLimit, interval.UpperLimit), expected = limits(i, endpoint)
                    If expected = 0 OrElse Double.IsInfinity(expected) Then
                        Assert.AreEqual(expected, actual)
                    Else
                        Assert.IsTrue(Math.Abs(Math.Log(actual / expected)) <= 0.0000000000002)
                    End If
                Next
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.LowerLimit), BitConverter.DoubleToInt64Bits(report.Metrics.Single(Function(m) m.Name = "or.cornfield.lower").Value))
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.UpperLimit), BitConverter.DoubleToInt64Bits(report.Metrics.Single(Function(m) m.Name = "or.cornfield.upper").Value))
                Dim table = report.Tables.Single(Function(t) t.Header(0) = "Odds Ratio"), legacy = Global.BESHStatNG.Core.contingencytable.OddsRatio(input.CoreCounts, alpha(i))
                Assert.AreEqual("OR (sample cross-product)", table.Body(0, 0))
                Assert.AreEqual(legacy.Item2.CIlabel & " (Conditional mid-p (Cornfield))", table.Body(2, 0))
                Assert.AreEqual(legacy.Item2.strConfidenceInterval(CIformat.LL_to_UL), table.Body(2, 1))
                Dim forest = ContingencyForestPlot.BuildOddsRatio(report.Intervals)
                If i < 3 Then
                    Assert.IsTrue(forest.Available) : Assert.IsTrue(forest.Logarithmic)
                    Dim line = forest.Series.Single(Function(s) s.Name = "Conditional mid-p (Cornfield) interval")
                    Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.LowerLimit), BitConverter.DoubleToInt64Bits(line.XValues(0)))
                    Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.UpperLimit), BitConverter.DoubleToInt64Bits(line.XValues(3)))
                    Assert.IsTrue(forest.Series.Any(Function(s) s.Name = "Null ratio = 1"))
                Else
                    Assert.IsFalse(forest.Available, "Zero/infinite ratio endpoints cannot acquire finite log-axis bars.")
                    Assert.IsFalse(report.Intervals.Single(Function(v) v.Id = "or.woolf").Available)
                    If i = 3 Then
                        Assert.IsInstanceOfType(table.Body(0, 1), GetType(Double)) : Assert.AreEqual(0.0, CDbl(table.Body(0, 1)))
                    Else
                        Assert.AreEqual("Infinity", table.Body(0, 1))
                        Assert.IsTrue(Double.IsPositiveInfinity(interval.Estimate), "Typed infinity is retained behind its presentation label.")
                    End If
                End If
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub SourceRowMismatchAndInt32EdgesAreExplicit()
        Dim f=ContingencyInputPolicy.NumericSnapshot(New Double(,) {{12,5},{7,19}})
        f.WorkbookId="book-identity" : f.WorksheetId="sheet-identity" : f.WorksheetName="Study" : f.Address="opaque-selected-area"
        Dim options As New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders=False,.HasRowLabels=False}
        Assert.IsFalse(ContingencyInputPolicy.Parse(f,options,True,{20,20}).Success)
        Assert.IsFalse(ContingencyInputPolicy.Parse(f,options,True,{20}).Success)
        Dim selected=ContingencyInputPolicy.Parse(f,options).Data
        f.WorkbookId="mutated"
        Assert.AreEqual("book-identity",selected.WorkbookId)
        Assert.AreEqual("sheet-identity",selected.WorksheetId)
        Assert.AreEqual("Study",selected.WorksheetName)
        Assert.AreEqual("opaque-selected-area",selected.SourceAddress)
        Assert.IsTrue(ContingencyInputPolicy.FromDialog(Integer.MaxValue,0,0,0).Success)
        Dim input=ContingencyInputPolicy.FromDialog(1000000,1,1,1000).Data
        Assert.IsTrue(ContingencyReportPolicy.TwoByTwo(input,New TwoByTwoReportOptions With {.ChiSquare=True}).Success)
    End Sub
End Class
