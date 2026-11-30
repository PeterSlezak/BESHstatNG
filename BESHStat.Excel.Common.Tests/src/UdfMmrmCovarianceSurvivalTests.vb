Option Explicit On
Option Strict On
Imports BESHStatNG.Core.regression
Imports System
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class UdfMmrmCovarianceSurvivalTests
    <DataTestMethod>
    <DataRow("ID", "Identity")>
    <DataRow("exchangeable", "CS")>
    <DataRow("DIAG", "Diagonal")>
    <DataRow("CSH", "Heterogeneous CS")>
    <DataRow("auto-regressive", "AR(1)")>
    <DataRow("ARH", "Heterogeneous AR(1)")>
    <DataRow("TOEP", "Toeplitz (TOEP)")>
    <DataRow("TOEPH", "Heterogeneous Toeplitz (TOEPH)")>
    <DataRow("UN", "UN")>
    Public Sub CovarianceClassifierUsesTheSingleCanonicalAliasMap(raw As String, expected As String)
        Dim canonical As String = "stale"
        Assert.IsTrue(UdfScalarUtilitiesOptions.TryClassifyMixedModelResidualCovarianceName(raw, "fallback", canonical))
        Assert.AreEqual(expected, canonical)
        Assert.AreEqual(expected, UdfScalarUtilitiesOptions.NormalizeMixedModelResidualCovarianceName(raw, "fallback"))
    End Sub

    <TestMethod>
    Public Sub CovarianceClassifierUnknownResetsOnlyItsNewOutParameterAndOldStringApiReturnsOriginalReference()
        Dim raw As New String(New Char() {"u"c, "?"c})
        Dim canonical As String = "stale"
        Assert.IsFalse(UdfScalarUtilitiesOptions.TryClassifyMixedModelResidualCovarianceName(raw, "fallback", canonical))
        Assert.IsNull(canonical)
        Assert.AreSame(raw, UdfScalarUtilitiesOptions.NormalizeMixedModelResidualCovarianceName(raw, "fallback"))
    End Sub

    <TestMethod>
    Public Sub CovarianceClassifierBlankAndByRefAliasDefaultsRetainValues()
        Dim canonical As String = "stale"
        Assert.IsTrue(UdfScalarUtilitiesOptions.TryClassifyMixedModelResidualCovarianceName(Nothing, Nothing, canonical))
        Assert.IsNull(canonical)
        Dim aliased As String = "UN"
        Assert.IsTrue(UdfScalarUtilitiesOptions.TryClassifyMixedModelResidualCovarianceName(aliased, aliased, aliased))
        Assert.AreEqual("UN", aliased)
    End Sub

    <TestMethod>
    Public Sub MmrmAlignmentDropsCompleteRowsInOriginalOrderAndRetainsVisitAlignment()
        Dim y As Object(,) = {{1.0}, {"bad"}, {3.0}, {4.0}}
        Dim x As Object(,) = {{10.0, 11.0}, {20.0, 21.0}, {30.0, 31.0}, {Double.NaN, 41.0}}
        Dim subjects As Object(,) = {{"b"}, {"a"}, {"a"}, {"c"}}
        Dim visits As Object(,) = {{2.0}, {1.0}, {3.0}, {4.0}}
        Dim yy() As Double = Nothing, xx(,) As Double = Nothing, ss() As Object = Nothing, vv() As Double = Nothing
        Dim dropped As Integer = 0, failure As String = Nothing
        Assert.IsTrue(UdfExtendedModelPreparation.AlignMmrmRows(y, x, subjects, visits, New Integer() {1, 0}, True, 4, AddressOf StrictNumber, Function(v) Convert.ToString(v), yy, xx, ss, vv, dropped, failure))
        CollectionAssert.AreEqual(New Double() {1, 3}, yy)
        CollectionAssert.AreEqual(New Object() {"b", "a"}, ss)
        CollectionAssert.AreEqual(New Double() {2, 3}, vv)
        Assert.AreEqual(11.0, xx(0, 0))
        Assert.AreEqual(30.0, xx(1, 1))
        Assert.AreEqual(2, dropped)
        Assert.IsNull(failure)
    End Sub

    Private Shared Function StrictNumber(value As Object) As Double?
        If Not TypeOf value Is Double Then Return Nothing
        Dim d As Double = DirectCast(value, Double)
        If Double.IsNaN(d) OrElse Double.IsInfinity(d) Then Return Nothing
        Return d
    End Function

    <TestMethod>
    Public Sub MmrmAlignmentNoValidRowsPreservesFailureAndUnpublishedOutputs()
        Dim yy() As Double = Nothing, xx(,) As Double = Nothing, ss() As Object = Nothing, vv() As Double = Nothing
        Dim dropped As Integer = 0, failure As String = Nothing
        Assert.IsFalse(UdfExtendedModelPreparation.AlignMmrmRows(New Object(,) {{"bad"}}, New Object(,) {{1.0}}, New Object(,) {{"s"}}, Nothing, New Integer() {0}, False, 1, AddressOf StrictNumber, Function(v) Convert.ToString(v), yy, xx, ss, vv, dropped, failure))
        Assert.AreEqual(1, dropped)
        Assert.IsNull(yy)
        Assert.IsNull(xx)
        Assert.IsTrue(failure.StartsWith("no valid complete rows remain", StringComparison.Ordinal))
    End Sub

    <TestMethod>
    Public Sub MmrmFormulaBlankClonesNamesAndRetainsRawColumnOrder()
        Dim indices() As Integer = Nothing, selected() As String = Nothing, letters() As String = Nothing, failure As String = Nothing
        Dim names() As String = {"dose", "group"}
        Assert.IsTrue(UdfExtendedModelPreparation.ResolveMmrmFormulaColumns("", "names", 2, names, New String() {"D", "E"}, True, indices, selected, letters, failure))
        CollectionAssert.AreEqual(New Integer() {0, 1}, indices)
        CollectionAssert.AreEqual(names, selected)
        Assert.AreNotSame(names, selected)
        CollectionAssert.AreEqual(New String() {"D", "E"}, letters)
    End Sub

    <TestMethod>
    Public Sub MmrmAbsoluteFormulaRejectsMissingRangeBeforeParsing()
        Dim indices() As Integer = Nothing, selected() As String = Nothing, letters() As String = Nothing, failure As String = Nothing
        Assert.IsFalse(UdfExtendedModelPreparation.ResolveMmrmFormulaColumns("invalid(", "absolute", 2, New String() {"a", "b"}, Nothing, False, indices, selected, letters, failure))
        Assert.IsTrue(failure.StartsWith("formulaAddressing='absolute' requires", StringComparison.Ordinal))
    End Sub

    <TestMethod>
    Public Sub MmrmLetterMappingUsesFirstDuplicateAndFallbackWithoutChangingSource()
        Dim original() As String = {"first", "second", "other"}
        Dim mapped = UdfExtendedModelPreparation.MapMmrmNamesByLetter(original, New String() {"A", "A", "B"}, New String() {"B", "A", "C"}, New String() {"x", "y", "z"}, 3)
        CollectionAssert.AreEqual(New String() {"other", "first", "z"}, mapped)
        CollectionAssert.AreEqual(New String() {"first", "second", "other"}, original)
    End Sub

    <TestMethod>
    Public Sub CategoricalAllResidualBlocksKeepDifferentObservedColumnShapes()
        Dim res As New Global.BESHStatNG.Core.regression.MultinomialResiduals With {
            .Categories = New Integer() {1, 4}, .Observed = New Double(,) {{1, 0}}, .FittedMeans = New Double(,) {{0.3, 0.7}},
            .Probabilities = New Double(,) {{0.3, 0.7}}, .ResponseResiduals = New Double(,) {{0.7, -0.7}},
            .PearsonResiduals = New Double(,) {{1, -1}}, .StdPearsonResiduals = New Double(,) {{2, -2}},
            .DevianceResiduals = New Double() {3}, .StdDevianceResiduals = New Double() {4}, .Leverage = New Double() {0.5}}
        Dim mn = DirectCast(UdfExtendedModelReports.BuildMultinomialResidualOutput(res, res.Categories, True, "NA"), Object(,))
        Dim ord = DirectCast(UdfExtendedModelReports.BuildOrdinalResidualOutput(res, True, "NA"), Object(,))
        Assert.AreEqual(15, mn.GetLength(1))
        Assert.AreEqual(13, ord.GetLength(1))
        Assert.AreEqual(2, mn.GetLength(0))
        Assert.AreEqual(1.0, mn(1, 0))
        Assert.AreEqual(0.3, ord(1, 0))
        Assert.AreEqual(0.5, mn(1, 14))
        Assert.AreEqual("NA", UdfExtendedModelReports.BuildOrdinalResidualOutput(Nothing, True, "NA"))
    End Sub

    <TestMethod>
    Public Sub ZipMaterializationPadsTruncatesAndRetainsOneEmptyRow()
        Dim rows As New Collections.Generic.List(Of Object()) From {New Object() {1, 2, 3}, New Object() {4}}
        Dim table = DirectCast(UdfExtendedModelReports.MaterializeZipRows(rows, True, New String() {"a", "b"}), Object(,))
        Assert.AreEqual(3, table.GetLength(0))
        Assert.AreEqual(2, table.GetLength(1))
        Assert.AreEqual(2, table(1, 1))
        Assert.IsNull(table(2, 1))
        Dim empty = DirectCast(UdfExtendedModelReports.MaterializeZipRows(New Collections.Generic.List(Of Object())(), False, Nothing), Object(,))
        Assert.AreEqual(1, empty.Length)
    End Sub

    <TestMethod>
    Public Sub ResponseIntegerRejectionRetainsThePartialByRefArray()
        Dim response() As Integer = Nothing
        Assert.IsFalse(UdfExtendedModelPreparation.TryExtractNonnegativeIntegerResponseObjects(New Object(,) {{2.0}, {1.5}}, response, AddressOf StrictNumber))
        CollectionAssert.AreEqual(New Integer() {2, 0}, response)
        Assert.IsFalse(UdfExtendedModelPreparation.TryExtractNonnegativeIntegerResponseObjects(New Object(,) {{-1.0}}, response, AddressOf StrictNumber))
        CollectionAssert.AreEqual(New Integer() {0}, response)
    End Sub

    <TestMethod>
    Public Sub MmrmStackingKeepsBlankSeparatorsAndOriginalColumnWidths()
        Dim tables As New Collections.Generic.List(Of Object(,)) From {New Object(,) {{"a", 2}}, New Object(,) {{"b"}}}
        Dim result = UdfExtendedModelReports.StackRenderedMmrmTables(tables, 2, 2)
        Assert.AreEqual(3, result.GetLength(0))
        Assert.AreEqual("a", result(0, 0))
        Assert.IsNull(result(1, 0))
        Assert.AreEqual("b", result(2, 0))
        Assert.IsNull(result(2, 1))
    End Sub

    <DataTestMethod>
    <DataRow("LR", "logrank")>
    <DataRow("wilcoxon", "gehan-breslow")>
    <DataRow("ware", "tarone-ware")>
    <DataRow("peto-peto", "peto")>
    <DataRow("anderson", "modified peto")>
    Public Sub SurvivalWeightAliasesRemainOriginal(raw As String, expected As String)
        Assert.AreEqual(expected, UdfExtendedModelPreparation.ParseSurvivalWeightText(raw))
        Assert.IsNull(UdfExtendedModelPreparation.ParseSurvivalWeightText("unknown"))
    End Sub


    <TestMethod>
    Public Sub MigratedSelectorsRetainWindowsTextComparisonForWidthAndCase()
        Assert.AreEqual(Global.BESHStatNG.Core.regression.ReferenceCategory.First, UdfExtendedModelPreparation.GetReferenceCategory(Char.ConvertFromUtf32(&HFF26) & Char.ConvertFromUtf32(&HFF29) & Char.ConvertFromUtf32(&HFF32) & Char.ConvertFromUtf32(&HFF33) & Char.ConvertFromUtf32(&HFF34)))
        Assert.AreEqual("logrank", UdfExtendedModelPreparation.ParseSurvivalWeightText(Char.ConvertFromUtf32(&HFF2C) & Char.ConvertFromUtf32(&HFF32)))
    End Sub
    Private Enum MedianError
        NotAvailable = 42
    End Enum

    Private Shared Function MedianFinite(value As Object, ByRef parsed As Double) As Boolean
        parsed = DirectCast(value, Double)
        Return Not Double.IsNaN(parsed) AndAlso Not Double.IsInfinity(parsed)
    End Function

    Private Shared Function MedianStatus(value As Object, ByRef parsed As Integer) As Boolean
        parsed = CInt(DirectCast(value, Double))
        Return parsed = 0 OrElse parsed = 1
    End Function

    <TestMethod>
    Public Sub MedianErrorCellsRetainDistinctOriginalBoxingInPortablePreparation()
        Dim times As Object(,) = {{1.0}, {2.0}, {3.0}}
        Dim status As Object(,) = {{0.0}, {0.0}, {0.0}}
        Dim result(,) As Object = Nothing
        Assert.IsTrue(UdfExtendedModelPreparation.ComputeSurvivalMedianCi(3, times, status, Nothing, False, 0.05R, result, MedianError.NotAvailable, AddressOf MedianFinite, AddressOf MedianStatus, Function(v) Convert.ToString(v)))
        Assert.AreEqual(MedianError.NotAvailable, DirectCast(result(0, 1), MedianError))
        Assert.AreEqual(MedianError.NotAvailable, DirectCast(result(0, 2), MedianError))
        Assert.AreNotSame(result(0, 1), result(0, 2))
        Assert.AreNotSame(result(0, 2), result(0, 3))
    End Sub

End Class
