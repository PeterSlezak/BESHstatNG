Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class MixedModelObservationTests
    Private Const AssociationTolerance As Double = 0.0000000001R

    Private Shared Function Small(lmm As Boolean, mapping As String) As MixedModelWorkflowFixture
        Dim f As New MixedModelWorkflowFixture With {
            .Y = {5.2R, 2.1R, 5.6R, 1.8R, 5.0R, 2.3R},
            .Visit = {1, 0, 1, 0, 1, 0},
            .Subjects = {"S3", "S3", "S1", "S1", "S2", "S2"},
            .X = New Double(5, 1) {},
            .Z = If(lmm, New Double(5, 0) {}, Nothing),
            .RandomNames = If(lmm, New String() {"Intercept"}, Nothing)}
        For i = 0 To 5
            f.X(i, 0) = 1 : f.X(i, 1) = f.Visit(i)
            If lmm Then f.Z(i, 0) = 1
        Next
        Select Case mapping
            Case "omitted", "one" : f.Rows = Enumerable.Range(1, 6).ToArray()
            Case "zero" : f.Rows = Enumerable.Range(0, 6).ToArray()
            Case "reverse-one" : f.Rows = Enumerable.Range(1, 6).Reverse().ToArray()
            Case "reverse-zero" : f.Rows = Enumerable.Range(0, 6).Reverse().ToArray()
            Case "offset" : f.Rows = Enumerable.Range(101, 6).ToArray()
            Case "sparse" : f.Rows = {101, 104, 107, 110, 113, 116}
            Case "gaps" : f.Rows = {20, 21, 24, 25, 27, 30}
            Case "nonmonotone" : f.Rows = {108, 101, 120, 105, 116, 112}
            Case "extreme" : f.Rows = {Integer.MaxValue, 104, 107, Integer.MinValue, 113, 116}
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(mapping))
        End Select
        Return f
    End Function

    Private Shared Function Copy(f As MixedModelWorkflowFixture) As MixedModelWorkflowFixture
        Return New MixedModelWorkflowFixture With {
            .Y = DirectCast(f.Y.Clone(), Double()), .X = DirectCast(f.X.Clone(), Double(,)),
            .Z = If(f.Z Is Nothing, Nothing, DirectCast(f.Z.Clone(), Double(,))),
            .Visit = If(f.Visit Is Nothing, Nothing, DirectCast(f.Visit.Clone(), Double())),
            .Subjects = DirectCast(f.Subjects.Clone(), Object()), .Rows = DirectCast(f.Rows.Clone(), Integer()),
            .FixedNames = DirectCast(f.FixedNames.Clone(), String()),
            .RandomNames = If(f.RandomNames Is Nothing, Nothing, DirectCast(f.RandomNames.Clone(), String()))}
    End Function

    Private Shared Function Request(f As MixedModelWorkflowFixture, lmm As Boolean,
                                    Optional data As MixedModelWorkflowData = Nothing,
                                    Optional omittedCoreIds As Boolean = False) As MixedModelWorkflowRequest
        Dim kind = If(lmm, MixedModelWorkflowKind.LMM, MixedModelWorkflowKind.MMRM)
        If data Is Nothing Then
            If omittedCoreIds Then
                Dim core = MixedModelBlockData.FromArrays(f.Y, f.X, f.Subjects, f.Z, f.Visit)
                data = MixedModelWorkflowData.FromAcquiredBlocks(core, f.Rows, f.Subjects)
            Else
                data = MixedModelWorkflowData.FromArrays(kind, f.Y, f.X, f.Subjects, f.Visit, f.Rows, f.Z)
            End If
        End If
        Dim key = If(lmm, "LMM|Random Intercept|Large-sample normal|REML|toy", "MMRM|Identity|Large-sample normal|REML|toy")
        Return New MixedModelWorkflowRequest(kind, data, "response", "subject", If(f.Visit Is Nothing, "", "visit"),
            f.FixedNames, f.RandomNames, MixedModelWorkflowRequests.Effects(True),
            If(lmm, MixedModelWorkflowRequests.Effects(True, True), Nothing), "visit",
            If(lmm, "Random intercept only", ""), MixedModelWorkflowRequests.Options(key))
    End Function

    Private Shared Function FitSmall(request As MixedModelWorkflowRequest) As MixedModelResult
        Dim core = request.CreateCoreRequest()
        ' Exact already-established six-row controls/starts from MixedModelRowOrderTests.
        ' This tests the output association, without selecting another estimator or tuning a solver.
        Dim control = MixedModelControl.CreateDefault()
        control.MaxIter = 120 : control.Epsilon = 0.000001R
        control.StepTolerance = 0.0000001R : control.FunctionTolerance = 0.0000001R
        core.Control = control : core.StartThetaR = {Math.Log(0.1R)}
        If request.Kind = MixedModelWorkflowKind.LMM Then core.StartThetaG = {Math.Log(0.05R)}
        Return New MixedModelEngine(core).Fit()
    End Function

    Private Shared Sub SameDouble(expected As Double, actual As Object, label As String)
        Assert.IsInstanceOfType(actual, GetType(Double), label & " type")
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected), BitConverter.DoubleToInt64Bits(CDbl(actual)), label & " IEEE bits")
    End Sub

    Private Shared Sub SameMatrix(expected(,) As Object, actual(,) As Object)
        Assert.AreEqual(expected.GetLength(0), actual.GetLength(0))
        Assert.AreEqual(expected.GetLength(1), actual.GetLength(1))
        For i = 0 To expected.GetLength(0) - 1
            For j = 0 To expected.GetLength(1) - 1
                If TypeOf expected(i, j) Is Double Then
                    SameDouble(CDbl(expected(i, j)), actual(i, j), "snapshot " & i & "," & j)
                Else
                    Assert.AreEqual(expected(i, j), actual(i, j), "snapshot " & i & "," & j)
                End If
            Next
        Next
    End Sub

    Private Shared Function Headers(f As MixedModelWorkflowFixture, lmm As Boolean,
                                    fitted As Boolean, residual As Boolean) As String()
        Dim expected As New List(Of String) From {"Row ID", "response"}
        expected.AddRange(f.FixedNames)
        If lmm Then expected.AddRange(f.RandomNames.Select(Function(name) "Z: " & name))
        expected.Add("subject")
        If f.Visit IsNot Nothing Then expected.Add("visit")
        If fitted Then expected.Add("Fitted marginal")
        If residual Then expected.Add("Residual")
        Return expected.ToArray()
    End Function

    Private Shared Sub AssertInputRows(sheet As MixedModelObservationSheet, f As MixedModelWorkflowFixture, lmm As Boolean)
        Assert.IsTrue(sheet.Available, String.Join(";", sheet.Diagnostics.Select(Function(d) d.Code & ":" & d.Message)))
        Dim values = sheet.Values
        Assert.AreEqual(f.Y.Length, values.GetLength(0))
        Assert.AreEqual(sheet.Headers.Length, values.GetLength(1))
        For i = 0 To f.Y.Length - 1
            Assert.AreEqual(GetType(Integer), values(i, 0).GetType())
            Assert.AreEqual(f.Rows(i), CInt(values(i, 0)), "acquisition Row ID " & i)
            SameDouble(f.Y(i), values(i, 1), "response " & i)
            Dim column = 2
            For j = 0 To f.X.GetLength(1) - 1
                SameDouble(f.X(i, j), values(i, column), "X " & i & "," & j) : column += 1
            Next
            If lmm Then
                For j = 0 To f.Z.GetLength(1) - 1
                    SameDouble(f.Z(i, j), values(i, column), "Z " & i & "," & j) : column += 1
                Next
            End If
            Assert.AreEqual(f.Subjects(i).GetType(), values(i, column).GetType(), "subject scalar type " & i)
            Assert.AreEqual(f.Subjects(i), values(i, column), "subject " & i) : column += 1
            If f.Visit IsNot Nothing Then SameDouble(f.Visit(i), values(i, column), "visit " & i)
        Next
    End Sub

    Private Shared Sub AssertJoined(request As MixedModelWorkflowRequest, result As MixedModelResult,
                                   sheet As MixedModelObservationSheet, f As MixedModelWorkflowFixture)
        Dim lmm = request.Kind = MixedModelWorkflowKind.LMM
        AssertInputRows(sheet, f, lmm)
        CollectionAssert.AreEqual(Headers(f, lmm, True, True), sheet.Headers)
        Assert.IsTrue(result.ObservationRowsBelongTo(request.Data.CoreData))
        Dim axis = result.ObservationRowIds, positions As New Dictionary(Of Integer, Integer)
        Assert.AreEqual(f.Y.Length, axis.Length)
        CollectionAssert.AreEquivalent(f.Rows, axis)
        For i = 0 To axis.Length - 1 : positions.Add(axis(i), i) : Next
        Dim values = sheet.Values, fittedColumn = sheet.Headers.Length - 2
        For i = 0 To f.Y.Length - 1
            Dim source = positions(f.Rows(i)), mean As Double = 0
            For j = 0 To f.X.GetLength(1) - 1 : mean += f.X(i, j) * result.Beta(j) : Next
            SameDouble(result.FittedMarginal(source), values(i, fittedColumn), "fitted permutation " & f.Rows(i))
            SameDouble(result.ResidualRaw(source), values(i, fittedColumn + 1), "residual permutation " & f.Rows(i))
            Assert.AreEqual(mean, CDbl(values(i, fittedColumn)), AssociationTolerance, "independent X beta at source " & f.Rows(i))
            Assert.AreEqual(f.Y(i) - mean, CDbl(values(i, fittedColumn + 1)), AssociationTolerance, "y-X beta at source " & f.Rows(i))
            Assert.AreEqual(f.Y(i), CDbl(values(i, fittedColumn)) + CDbl(values(i, fittedColumn + 1)), AssociationTolerance, "row closure " & f.Rows(i))
        Next
    End Sub

    Private Shared Sub AssertFailed(sheet As MixedModelObservationSheet, code As String)
        Assert.IsFalse(sheet.Available)
        Assert.IsNull(sheet.Values, "An invalid association must not produce a partly usable Data matrix.")
        Assert.AreEqual(0, sheet.Headers.Length)
        Assert.IsTrue(sheet.Diagnostics.Any(Function(d) d.Blocking AndAlso d.Code = code), String.Join(";", sheet.Diagnostics.Select(Function(d) d.Code)))
    End Sub

    Public Shared Iterator Function AxisCases() As IEnumerable(Of Object())
        For Each lmm In {False, True}
            For Each mapping In {"omitted", "zero", "one", "reverse-zero", "reverse-one", "offset", "sparse", "gaps", "nonmonotone", "extreme"}
                Yield New Object() {lmm, mapping}
            Next
        Next
    End Function

    <DataTestMethod, DynamicData(NameOf(AxisCases), DynamicDataSourceType.Method)>
    Public Sub PreparedRowsJoinActualVectorAxesAndPreserveTheirBits(lmm As Boolean, mapping As String)
        Dim f = Small(lmm, mapping), captured = Request(f, lmm, omittedCoreIds:=mapping = "omitted")
        Dim result = FitSmall(captured), sheet = MixedModelObservationPolicy.Prepare(captured, result, True)
        ' Two balanced visits have hand-calculated means 2.0666666666666667 and 5.2666666666666667.
        Assert.AreEqual(2.0666666666666667R, result.Beta(0), 0.000001R)
        Assert.AreEqual(3.2R, result.Beta(1), 0.000001R)
        AssertJoined(captured, result, sheet, f)
    End Sub

    <TestMethod>
    Public Sub RealThirtySixRowToeplitzRequestJoinsBothCulturesWithoutChangingItsFit()
        Const key As String = "MMRM|TOEP|Large-sample normal|REML|toy"
        Dim saved = CultureInfo.CurrentCulture
        Try
            For Each culture In {"", "sk-SK"}
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                Dim f = MixedModelWorkflowFixture.Load(key), captured = MixedModelWorkflowRequests.Request(key)
                Assert.AreEqual(36, f.Y.Length)
                Assert.AreEqual("TOEP", captured.Options.ResidualStructure)
                Dim result = MixedModelWorkflowFixture.Fit(key, captured.CreateCoreRequest())
                Dim oldFitted = DirectCast(result.FittedMarginal.Clone(), Double()), oldResidual = DirectCast(result.ResidualRaw.Clone(), Double())
                AssertJoined(captured, result, MixedModelObservationPolicy.Prepare(captured, result, True), f)
                CollectionAssert.AreEqual(oldFitted, result.FittedMarginal)
                CollectionAssert.AreEqual(oldResidual, result.ResidualRaw)
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <DataTestMethod>
    <DataRow("MMRM|AR1|Satterthwaite|REML|missing")>
    <DataRow("LMM|Random Intercept|Large-sample normal|REML|missing")>
    <DataRow("LMM|Random Intercept|unknown|REML|novisit")>
    Public Sub MissingVisitsAndAbsentVisitRolesRetainActualAcquisitionRows(key As String)
        Dim f = MixedModelWorkflowFixture.Load(key), captured = MixedModelWorkflowRequests.Request(key)
        Assert.AreEqual(If(key.EndsWith("missing", StringComparison.Ordinal), 33, 36), f.Y.Length)
        Dim result = MixedModelWorkflowFixture.Fit(key, captured.CreateCoreRequest())
        AssertJoined(captured, result, MixedModelObservationPolicy.Prepare(captured, result, True), f)
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub AcquisitionAndReturnedArraysDoNotAliasPreparedOutput(lmm As Boolean)
        Dim f = Small(lmm, "nonmonotone")
        f.Subjects = New Object() {3, 3, 1, 1, 2, 2}
        Dim expected = Copy(f), captured = Request(f, lmm)
        f.Y(0) = 900 : f.X(0, 0) = 901 : f.Rows(0) = 902 : f.Subjects(0) = "changed" : f.Visit(0) = 903
        f.FixedNames(0) = "changed"
        If lmm Then f.Z(0, 0) = 904 : f.RandomNames(0) = "changed"
        captured.Data.InputRowIds(0) = 905 : captured.Data.SubjectIds(0) = "changed"
        captured.Data.CoreData.GetBlock(0).Y(0) = 906 : captured.Data.CoreData.GetBlock(0).X(0, 0) = 907
        Dim result = FitSmall(captured), sheet = MixedModelObservationPolicy.Prepare(captured, result, True)
        AssertJoined(captured, result, sheet, expected)
        Dim axis = result.ObservationRowIds, originalFirst = axis(0)
        axis(0) = 908 : Assert.AreEqual(originalFirst, result.ObservationRowIds(0))
        Dim headers = sheet.Headers, values = sheet.Values
        headers(0) = "changed" : values(0, 0) = 909 : values(0, values.GetLength(1) - 1) = -999.0R
        AssertJoined(captured, result, sheet, expected)
        AssertJoined(captured, result, MixedModelObservationPolicy.Prepare(captured, result, True), expected)
        Dim snapshot = sheet.Values
        result.FittedMarginal(0) = 910 : result.ResidualRaw(0) = 911
        SameMatrix(snapshot, sheet.Values)
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(sheet.Diagnostics, IList(Of RegressionDiagnostic)).Clear())
    End Sub

    <TestMethod>
    Public Sub AnEqualRowSetDoesNotAuthenticateADifferentDataSnapshot()
        Dim f = Small(False, "sparse"), original = Request(f, False), result = FitSmall(original)
        Dim replacement = Request(Copy(f), False)
        Assert.IsFalse(result.ObservationRowsBelongTo(replacement.Data.CoreData))
        AssertFailed(MixedModelObservationPolicy.Prepare(replacement, result, True), "mixed.output.axis")
        Dim changed = Copy(f) : changed.Y(0) += 2
        AssertFailed(MixedModelObservationPolicy.Prepare(Request(changed, False), result, True), "mixed.output.axis")
        Dim fabricated As New MixedModelResult With {.Nobs = f.Y.Length, .Converged = True,
            .FittedMarginal = DirectCast(result.FittedMarginal.Clone(), Double()), .ResidualRaw = DirectCast(result.ResidualRaw.Clone(), Double())}
        Assert.AreEqual(0, fabricated.ObservationRowIds.Length)
        AssertFailed(MixedModelObservationPolicy.Prepare(original, fabricated, True), "mixed.output.axis")
        AssertJoined(original, result, MixedModelObservationPolicy.Prepare(original, result, True), f)
    End Sub

    <TestMethod>
    Public Sub TheSameImmutableFitSupportsAnExplicitAcquisitionPermutation()
        Dim f = Small(True, "reverse-zero"), original = Request(f, True), result = FitSmall(original), reordered = Copy(f)
        For i = 0 To 5
            Dim source = 5 - i
            reordered.Rows(i) = f.Rows(source) : reordered.Subjects(i) = f.Subjects(source)
            reordered.Y(i) = f.Y(source) : reordered.Visit(i) = f.Visit(source)
            For j = 0 To 1 : reordered.X(i, j) = f.X(source, j) : Next
            reordered.Z(i, 0) = f.Z(source, 0)
        Next
        Dim acquisition = MixedModelWorkflowData.FromAcquiredBlocks(original.Data.CoreData, reordered.Rows, reordered.Subjects)
        Dim captured = Request(reordered, True, acquisition)
        Assert.IsTrue(result.ObservationRowsBelongTo(captured.Data.CoreData))
        AssertJoined(captured, result, MixedModelObservationPolicy.Prepare(captured, result, True), reordered)
    End Sub

    <TestMethod>
    Public Sub PresentVectorsRequireCurrentLengthsWhileUnselectedResidualsStayAbsent()
        Dim f = Small(False, "sparse"), captured = Request(f, False), result = FitSmall(captured)
        Dim fitted = result.FittedMarginal, residual = result.ResidualRaw
        result.Nobs -= 1
        AssertFailed(MixedModelObservationPolicy.Prepare(captured, result, True), "mixed.output.axis")
        result.Nobs += 1 : result.FittedMarginal = {1.0R}
        AssertFailed(MixedModelObservationPolicy.Prepare(captured, result, False), "mixed.output.axis")
        result.FittedMarginal = fitted : result.ResidualRaw = {2.0R}
        AssertFailed(MixedModelObservationPolicy.Prepare(captured, result, True), "mixed.output.axis")
        Dim residualOff = MixedModelObservationPolicy.Prepare(captured, result, False)
        AssertInputRows(residualOff, f, False)
        CollectionAssert.AreEqual(Headers(f, False, True, False), residualOff.Headers)
        Assert.IsFalse(residualOff.Diagnostics.Any(Function(d) d.Code = "mixed.output.residual"))
        result.ResidualRaw = residual : result.FittedMarginal = Nothing
        Dim residualOnly = MixedModelObservationPolicy.Prepare(captured, result, True)
        AssertInputRows(residualOnly, f, False)
        CollectionAssert.AreEqual(Headers(f, False, False, True), residualOnly.Headers)
        Assert.IsTrue(residualOnly.Diagnostics.Any(Function(d) d.Code = "mixed.output.fitted" AndAlso Not d.Blocking))
        result.FittedMarginal = fitted : result.ResidualRaw = Nothing
        Dim fittedOnly = MixedModelObservationPolicy.Prepare(captured, result, True)
        AssertInputRows(fittedOnly, f, False)
        CollectionAssert.AreEqual(Headers(f, False, True, False), fittedOnly.Headers)
        Assert.IsTrue(fittedOnly.Diagnostics.Any(Function(d) d.Code = "mixed.output.residual" AndAlso Not d.Blocking))
    End Sub

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub ARealCancelledFitLeavesInputOnlyColumnsAndHonestAvailabilityWarnings(residuals As Boolean)
        Dim f = Small(False, "sparse"), captured = Request(f, False), core = captured.CreateCoreRequest()
        core.CancellationRequested = Function() True
        Dim result = New MixedModelEngine(core).Fit()
        Assert.IsTrue(result.Cancelled) : Assert.IsFalse(result.Converged)
        Assert.AreEqual(0, result.FittedMarginal.Length) : Assert.AreEqual(0, result.ResidualRaw.Length)
        Assert.AreEqual(0, result.ObservationRowIds.Length)
        Dim sheet = MixedModelObservationPolicy.Prepare(captured, result, residuals)
        AssertInputRows(sheet, f, False)
        CollectionAssert.AreEqual(Headers(f, False, False, False), sheet.Headers)
        Assert.IsTrue(sheet.Diagnostics.Any(Function(d) d.Code = "mixed.output.fitted" AndAlso Not d.Blocking))
        Assert.AreEqual(residuals, sheet.Diagnostics.Any(Function(d) d.Code = "mixed.output.residual" AndAlso Not d.Blocking))
        Assert.IsFalse(sheet.Diagnostics.Any(Function(d) d.Blocking))
    End Sub

    <TestMethod>
    Public Sub ProjectionCopiesCallerSuppliedIeeePayloadsWithoutPretendingTheyAreFitEvidence()
        Dim f = Small(False, "nonmonotone"), captured = Request(f, False), result = FitSmall(captured)
        ' Deliberately manufactured presentation-copy state on the existing mutable result API.
        ' These are not claimed as statistical estimates or an ordinary numerical failure.
        Dim fitted = New Double() {BitConverter.Int64BitsToDouble(Long.MinValue), 0.0R, Double.Epsilon,
            -Double.Epsilon, BitConverter.Int64BitsToDouble(&H7FF8000000000031L), Double.PositiveInfinity}
        Dim residual = New Double() {0.0R, BitConverter.Int64BitsToDouble(Long.MinValue), Double.NegativeInfinity,
            BitConverter.Int64BitsToDouble(&HFFF8000000000041L), 7.0R, -7.0R}
        result.FittedMarginal = fitted : result.ResidualRaw = residual
        Dim sheet = MixedModelObservationPolicy.Prepare(captured, result, True), values = sheet.Values, axis = result.ObservationRowIds
        AssertInputRows(sheet, f, False)
        For i = 0 To f.Rows.Length - 1
            Dim source = Array.IndexOf(axis, f.Rows(i)), column = values.GetLength(1) - 2
            SameDouble(fitted(source), values(i, column), "manufactured fitted payload " & i)
            SameDouble(residual(source), values(i, column + 1), "manufactured residual payload " & i)
        Next
    End Sub

    <DataTestMethod>
    <DataRow("duplicate", "mixed.rows.duplicate")><DataRow("shape", "mixed.rows.shape")>
    <DataRow("mapping", "mixed.rows.mapping")><DataRow("subject", "mixed.output.subject")>
    <DataRow("fixed-columns", "mixed.output.columns")><DataRow("random-columns", "mixed.output.columns")>
    <DataRow("fixed-blank", "mixed.fixed.names")><DataRow("fixed-duplicate", "mixed.fixed.names")>
    <DataRow("random-blank", "mixed.random.names")>
    Public Sub InvalidAcquisitionDiagnosticsPreventAnyPreparedMatrix(scenario As String, code As String)
        Dim f = Small(True, "sparse"), original = Request(f, True), rows = DirectCast(f.Rows.Clone(), Integer())
        Dim subjects = DirectCast(f.Subjects.Clone(), Object())
        Select Case scenario
            Case "duplicate" : rows(1) = rows(0)
            Case "shape" : rows = rows.Take(5).ToArray()
            Case "mapping" : rows(0) = 888
            Case "subject" : subjects(0) = "other"
            Case "fixed-columns" : f.FixedNames = {"only"}
            Case "random-columns" : f.RandomNames = {"one", "two"}
            Case "fixed-blank" : f.FixedNames = {"", "visit"}
            Case "fixed-duplicate" : f.FixedNames = {"visit", "visit"}
            Case "random-blank" : f.RandomNames = {""}
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(scenario))
        End Select
        Dim acquisition = MixedModelWorkflowData.FromAcquiredBlocks(original.Data.CoreData, rows, subjects)
        Dim captured = Request(f, True, acquisition)
        AssertFailed(MixedModelObservationPolicy.Prepare(captured, New MixedModelResult(), True), code)
    End Sub

    <TestMethod>
    Public Sub MissingRequestAndResultAreUnavailableWithoutPartialHeaders()
        Dim captured = Request(Small(False, "sparse"), False)
        AssertFailed(MixedModelObservationPolicy.Prepare(Nothing, New MixedModelResult(), True), "mixed.output.request")
        AssertFailed(MixedModelObservationPolicy.Prepare(captured, Nothing, True), "mixed.output.result")
    End Sub
End Class
