Option Explicit On
Option Strict On
Option Infer On
Imports BESHStatNG.Core.survival

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class UdfContinuation15Tests
    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub CoxRecordsPreserveInputOrderIdentityTiesAndCensorValues(stratified As Boolean)
        Dim data As New CoxPHData With {
            .TimeData = New Double() {5, 2, 5}, .CensorData = New Integer() {1, 0, 2},
            .RowIds = New Integer() {42, 8, 42}, .bStrata = stratified,
            .StrataData = New String() {"B", Nothing, "A"}}
        Dim x As Double(,) = {{1, 2}, {3, 4}, {5, Double.NaN}}
        Dim rows = UdfCoxInputPreparation38.PrepareRecords(data, 3, 2, x)
        Assert.AreEqual(3, rows.Count)
        Assert.AreEqual(42, rows(0).Index)
        Assert.AreEqual(8, rows(1).Index)
        Assert.AreEqual(42, rows(2).Index)
        Assert.AreEqual(2, rows(2).Censorship)
        Assert.AreEqual(5.0R, rows(2).Time)
        Assert.IsTrue(Double.IsNaN(rows(2).Covariates(1)))
        Assert.AreEqual(If(stratified, "B", "__ALL__"), rows(0).Stratum)
        Assert.AreEqual(If(stratified, Nothing, "__ALL__"), rows(1).strStratum)
        Assert.AreNotSame(rows(0).Covariates, rows(1).Covariates)
        x(0, 0) = 99
        Assert.AreEqual(1.0R, rows(0).Covariates(0))
    End Sub

    <TestMethod>
    Public Sub CoxRecordEmptyInputDoesNotDereferencePayload()
        Assert.AreEqual(0, UdfCoxInputPreparation38.PrepareRecords(Nothing, 0, 3, Nothing).Count)
    End Sub

    <TestMethod>
    Public Sub CoxPreparedInputDoesNotNormalizeNonzeroArrayBounds()
        Dim data As New CoxPHData With {.TimeData = New Double() {1}, .CensorData = New Integer() {1}, .RowIds = New Integer() {7}}
        Dim x = DirectCast(Array.CreateInstance(GetType(Double), New Integer() {1, 1}, New Integer() {1, 1}), Double(,))
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() UdfCoxInputPreparation38.PrepareRecords(data, 1, 1, x))
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub CoxSummaryPreservesRobustSelectionAndDisplayCallbackOrder(robust As Boolean)
        Dim result As New CoxResult With {.Coefficients = New Double() {1}, .VarCov = New Double(,) {{1}}, .VarCovRobust = New Double(,) {{4}}}
        Dim calls As New List(Of Double)
        Dim table = UdfCoxGeeReportPreparation38.BuildCoxSummaryTable(True, 1, New String() {"Dose"}, result, robust, 2, "95,5%",
            Function(value)
                calls.Add(value)
                Return CType(value, Object)
            End Function)
        Assert.AreEqual(2, table.GetLength(0))
        Assert.AreEqual(8, table.GetLength(1))
        Assert.AreEqual("HR 95,5% LCL", table(0, 6))
        Assert.AreEqual(If(robust, 2.0R, 1.0R), table(1, 2))
        CollectionAssert.AreEqual(New Double() {1, If(robust, -3.0R, -1.0R), If(robust, 5.0R, 3.0R)}, calls.ToArray())
    End Sub

    <TestMethod>
    Public Sub CoxSummaryRetainsDisplaySideEffectsBeforeMissingNameFailure()
        Dim result As New CoxResult With {.Coefficients = New Double() {0}, .VarCov = New Double(,) {{1}}}
        Dim calls As Integer
        Assert.ThrowsException(Of NullReferenceException)(
            Sub() UdfCoxGeeReportPreparation38.BuildCoxSummaryTable(False, 1, Nothing, result, False, 2, "95%",
                Function(value)
                    calls += 1
                    Return CType(value, Object)
                End Function))
        Assert.AreEqual(3, calls)
    End Sub

    <TestMethod>
    Public Sub CoxSummaryDoesNotCatchOrReplaceDisplayPolicyException()
        Dim result As New CoxResult With {.Coefficients = New Double() {0}, .VarCov = New Double(,) {{1}}}
        Dim expected As New InvalidOperationException("display policy")
        Dim observed = Assert.ThrowsException(Of InvalidOperationException)(
            Sub() UdfCoxGeeReportPreparation38.BuildCoxSummaryTable(False, 1, New String() {"X"}, result, False, 2, "95%",
                Function(value)
                    Throw expected
                    Return CType(value, Object)
                End Function))
        Assert.AreSame(expected, observed)
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub CoxTestsKeepHeaderDependentConvergedRowAndNativeFaultIdentity(header As Boolean)
        Dim fault As New Object
        Dim result As New CoxResult With {.LogLikelihoodNull = Double.NaN, .LogLikelihood = Double.PositiveInfinity, .Iterations = 4, .Converged = True}
        Dim table = UdfCoxGeeReportPreparation38.BuildCoxTestsTable(header, 2, result, fault, fault, 3.0R, 0.2R, fault)
        Dim first = If(header, 1, 0)
        Assert.AreEqual(If(header, 7, 5), table.GetLength(0))
        Assert.AreSame(fault, table(first, 1))
        Assert.AreSame(fault, table(first + 2, 1))
        Assert.AreSame(fault, table(first + 3, 1))
        Assert.AreEqual("Iterations", table(first + 4, 0))
        If header Then Assert.AreEqual("Converged", table(6, 0))
    End Sub

    <TestMethod>
    Public Sub CoxResidualPreparationKeepsSuppliedRowOrderAndNativeSpecialNumbers()
        Dim data As New Dictionary(Of Integer, Double()) From {{2, New Double() {Double.NaN, 3}}, {9, New Double() {Double.PositiveInfinity, 4}}}
        Dim table = UdfCoxGeeReportPreparation38.BuildCoxResidualTable(data, New List(Of Integer) From {9, 2}, 2, New String() {"Dose"}, ResidualType.Schoenfeld)
        Assert.AreEqual(9, table(1, 0))
        Assert.AreEqual(2, table(2, 0))
        Assert.AreEqual("Dose", table(0, 1))
        Assert.AreEqual("V2", table(0, 2))
        Assert.IsTrue(Double.IsPositiveInfinity(DirectCast(table(1, 1), Double)))
        Assert.IsTrue(Double.IsNaN(DirectCast(table(2, 1), Double)))
    End Sub

    <TestMethod>
    Public Sub CoxResidualScalarUsesExistingLabelAndRetainsRaggedFailure()
        Dim data As New Dictionary(Of Integer, Double()) From {{5, New Double() {1}}}
        Dim keys As New List(Of Integer) From {5}
        Dim table = UdfCoxGeeReportPreparation38.BuildCoxResidualTable(data, keys, 1, Nothing, ResidualType.Martingale)
        Assert.AreEqual(CoxUDFsMetadata38.ResidualLabel(ResidualType.Martingale), table(0, 1))
        data(5) = New Double() {1, 2}
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() UdfCoxGeeReportPreparation38.BuildCoxResidualTable(data, keys, 1, Nothing, ResidualType.Martingale))
    End Sub

    <DataTestMethod, DataRow("table", 4), DataRow("plot", 4), DataRow("survival", 3), DataRow("cumhaz", 3), DataRow("hazard", 4), DataRow("other", 4)>
    Public Sub CoxBaselineKeepsAliasShapeAndOriginalBlankCells(kind As String, columns As Integer)
        Dim table = UdfCoxGeeReportPreparation38.CreateCoxBaselineTable(2, kind)
        Dim row As Integer = 1
        UdfCoxGeeReportPreparation38.AppendCoxBaselineRows(table, New Double(,) {{7, 0.8, 0.2}}, "stratum", kind, row)
        Assert.AreEqual(columns, table.GetLength(1))
        Assert.AreEqual(2, row)
        Assert.AreEqual("stratum", table(1, 0))
        Assert.AreEqual(If(kind = "cumhaz" OrElse kind = "hazard", 0.2R, 0.8R), table(1, 2))
        If kind = "hazard" Then Assert.IsNull(table(1, 3))
    End Sub

    Private Class ThrowingKey
        Public Calls As Integer
        Public Overrides Function ToString() As String
            Calls += 1
            If Calls = 2 Then Throw New InvalidOperationException("second key conversion")
            Return "first"
        End Function
    End Class

    <TestMethod>
    Public Sub CoxBaselinePreservesRepeatedKeyConversionAndPartialByRefRow()
        Dim key As New ThrowingKey
        Dim table = UdfCoxGeeReportPreparation38.CreateCoxBaselineTable(3, "table")
        Dim row As Integer = 1
        Assert.ThrowsException(Of InvalidOperationException)(
            Sub() UdfCoxGeeReportPreparation38.AppendCoxBaselineRows(table, New Double(,) {{1, 0.9, 0.1}, {2, 0.8, 0.2}}, key, "table", row))
        Assert.AreEqual(2, key.Calls)
        Assert.AreEqual(2, row)
        Assert.AreEqual("first", table(1, 0))
        Assert.IsNull(table(2, 0))
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub GeeSummaryUsesInvariantConfidenceLabelAndKeepsZeroSeNumbers(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim table = UdfCoxGeeReportPreparation38.BuildGeeSummaryTable(New Double() {1, 2}, New Double() {1, 0}, New String() {"Intercept", "Dose"}, True, 0.055R)
            Assert.AreEqual("94.5% CI Lower", table(0, 6))
            Assert.AreEqual("Intercept", table(1, 1))
            Assert.AreEqual("Slope", table(2, 1))
            Assert.IsTrue(Double.IsNaN(DirectCast(table(2, 4), Double)))
            Assert.IsTrue(Double.IsNaN(DirectCast(table(2, 5), Double)))
            Assert.AreEqual(2.0R, table(2, 6))
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub GeeTestsPrefixLeavesNativeTimeRowAndPadsNarrowValues(header As Boolean)
        Dim row As Integer = 77
        Dim table = UdfCoxGeeReportPreparation38.BuildGeeTestsPrefix(New String() {"QIC"}, New Object(,) {{12.0R}}, header, row)
        Dim first = If(header, 1, 0)
        Assert.AreEqual(first + 1, row)
        Assert.AreEqual("QIC", table(first, 0))
        Assert.AreEqual("", table(first, 2))
        Assert.AreEqual("", table(first, 3))
        Assert.IsNull(table(row, 0))
        Assert.AreEqual(row + 1, table.GetLength(0))
    End Sub

    <TestMethod>
    Public Sub GeeTestsPrefixKeepsColumnFailureAndByRefProgress()
        Dim values(0, -1) As Object
        Dim row As Integer = 77
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() UdfCoxGeeReportPreparation38.BuildGeeTestsPrefix(New String() {"x"}, values, True, row))
        Assert.AreEqual(1, row)
    End Sub

    <TestMethod>
    Public Sub GeeResidualColumnOrderAndRaggedPartialListRemainVisible()
        Dim rows As New List(Of Object())
        Dim two As Double() = {1, 2}
        UdfCoxGeeReportPreparation38.AppendGeeResidualRows(rows, New Double() {1}, New Double() {2}, New Double() {3}, New Double() {4}, New Double() {5}, New Double() {6})
        CollectionAssert.AreEqual(New Object() {1.0R, 2.0R, 3.0R, 4.0R, 5.0R, 6.0R}, rows(0))
        rows.Clear()
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() UdfCoxGeeReportPreparation38.AppendGeeResidualRows(rows, two, New Double() {7}, two, two, two, two))
        Assert.AreEqual(1, rows.Count)
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub GeePredictionEmptyShapeAndRowOffsetArePreserved(header As Boolean)
        Dim first As Integer = 77
        Dim table = UdfCoxGeeReportPreparation38.CreateGeePredictionTable(0, header, first)
        Assert.AreEqual(If(header, 1, 0), table.GetLength(0))
        Assert.AreEqual(2, table.GetLength(1))
        Assert.AreEqual(If(header, 1, 0), first)
        If header Then Assert.AreEqual("LinearPredictor", table(0, 1))
    End Sub

    <TestMethod>
    Public Sub GeeMaterializationRetainsNullFaultAndRaggedPadding()
        Dim fault As New Object
        Assert.AreSame(fault, UdfCoxGeeReportPreparation38.MaterializeGeeRows(Nothing, True, Nothing, fault))
        Assert.AreSame(fault, UdfCoxGeeReportPreparation38.MaterializeGeeRows(New List(Of Object()), False, Nothing, fault))
        Dim rows As New List(Of Object()) From {New Object() {1, 2}, New Object() {3}}
        Dim table = DirectCast(UdfCoxGeeReportPreparation38.MaterializeGeeRows(rows, False, Nothing, fault), Object(,))
        Assert.AreEqual(2, table.GetLength(1))
        Assert.IsNull(table(1, 1))
        Assert.ThrowsException(Of NullReferenceException)(Sub() UdfCoxGeeReportPreparation38.MaterializeGeeRows(rows, True, Nothing, fault))
    End Sub

    <TestMethod>
    Public Sub GeeProfileDefaultsAndListAliasingAreDistinctPerOwnerAndInstance()
        Dim first As New UdfGeeAtProfile38(Of UdfLsmProfileValue38)
        Dim second As New UdfGeeAtProfile38(Of UdfLsmProfileValue38)
        Dim component As New UdfGeeComponent38(Of UdfLsmProfileValue38)
        Assert.IsFalse(first.TimeSpecified)
        Assert.IsTrue(Double.IsNaN(first.TimeValue))
        Assert.AreEqual(0.0R, component.TimeValue)
        Assert.AreNotSame(first.ProfileValues, second.ProfileValues)
        Assert.AreNotSame(first.ProfileValues, component.ProfileValues)
        Dim aliasList As New List(Of UdfLsmProfileValue38)
        first.ProfileValues = aliasList
        Assert.AreSame(aliasList, first.ProfileValues)
        first.TimeSpecified = True
        first.TimeValue = 3
        Assert.IsTrue(first.TimeSpecified)
        Assert.AreEqual(3.0R, first.TimeValue)
    End Sub

    <DataTestMethod, DataRow(""), DataRow("sk-SK")>
    Public Sub LooseNumericTextKeepsDelimiterAndInvariantFirstCultureRules(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim values As Double() = {99}
            Assert.IsTrue(UdfModelImportPreparation38.TryGetLooseNumericTextPrepared("1,5;2.5" & Convert.ToChar(9) & "-3E2", values))
            CollectionAssert.AreEqual(New Double() {1, 5, 2.5, -300}, values)
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <DataTestMethod, DataRow("bad"), DataRow("NaN"), DataRow("Infinity"), DataRow("1;bad"), DataRow("1;NaN")>
    Public Sub LooseNumericTextRejectsInvalidOrNonfiniteTokensAndResetsOutput(text As String)
        Dim values As Double() = {99}
        Assert.IsFalse(UdfModelImportPreparation38.TryGetLooseNumericTextPrepared(text, values))
        Assert.IsNull(values)
    End Sub

    <DataTestMethod, DataRow(""), DataRow(" ,; ")>
    Public Sub LooseNumericTextEmptyBranchLeavesCallerOwnedResetUntouched(text As String)
        Dim original As Double() = {99}
        Dim values = original
        Assert.IsFalse(UdfModelImportPreparation38.TryGetLooseNumericTextPrepared(text, values))
        Assert.AreSame(original, values)
    End Sub

    <DataTestMethod>
    <DataRow("ｓｕｒｖｉｖａｌ", 3, 0.8R)>
    <DataRow("ＣＵＭＨＡＺ", 3, 0.2R)>
    <DataRow("ｈａｚａｒｄ", 4, 0.2R)>
    Public Sub CoxBaselineTextComparisonPreservesWindowsWidthAndCase(kind As String, columns As Integer, value As Double)
        Dim table = UdfCoxGeeReportPreparation38.CreateCoxBaselineTable(2, kind)
        Dim row As Integer = 1
        UdfCoxGeeReportPreparation38.AppendCoxBaselineRows(table, New Double(,) {{7, 0.8, 0.2}}, "stratum", kind, row)
        Assert.AreEqual(columns, table.GetLength(1))
        Assert.AreEqual(value, table(1, 2))
        If columns = 4 Then Assert.IsNull(table(1, 3))
    End Sub
End Class
