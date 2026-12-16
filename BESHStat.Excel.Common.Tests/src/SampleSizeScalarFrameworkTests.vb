Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports System.Text
Imports System.Threading
Imports System.Xml.Linq
Imports BESHStatNG.Core.SampleSizeCalc
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class SampleSizeScalarFrameworkTests
    Public Shared Iterator Function Variants() As IEnumerable(Of Object())
        For Each method As SampleSizePlanningMethod In [Enum].GetValues(GetType(SampleSizePlanningMethod))
            Yield New Object() {CInt(method)}
        Next
    End Function

    <DataTestMethod, DynamicData(NameOf(Variants), DynamicDataSourceType.Method)>
    Public Sub AllVariantsUseFreshRolesAndOneOwningResultWithExactTypedTables(methodCode As Integer)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.InvariantCulture
            Dim method = CType(methodCode, SampleSizePlanningMethod)
            Dim draft As New SampleSizeScalarDraft(method)
            Dim compiled = draft.Compile(0.05R)
            Assert.IsTrue(compiled.Success, Issues(compiled.Validation))
            Dim request = compiled.Request
            Dim prepared = SampleSizeScalarExecution.Prepare(request)
            Assert.IsTrue(prepared.Success, Issues(prepared.Validation))
            Dim result = prepared.Data
            Dim legacy = LegacyRequest(request)
            Dim original = SampleSizePlanningPolicy.Calculate(legacy)
            Assert.AreEqual(original.Text, result.NativeText)
            Assert.AreEqual(original.CoreResult.GetType().FullName, result.OwnerResultType)
            CollectionAssert.AreEqual(SampleSizePlanningDescriptions.Describe(method).FieldRoles.ToArray(), request.Values.Select(Function(v) v.Role).ToArray())
            Assert.IsTrue(request.Schema.NoWorksheetInput)
            Assert.IsTrue(request.AlphaWasDefaulted)
            Assert.AreEqual(0.05R, request.Alpha)
            Assert.AreEqual(method <> SampleSizePlanningMethod.BlandAltmanLoASampleSize, request.Beta.HasValue)
            Assert.AreEqual(0, result.Table.Model.PvalueColumns.Count)
            Assert.AreEqual(0, result.Table.Model.PvalueCells.Count)
            Assert.IsTrue(result.Table.Model.Values.Cast(Of Object)().OfType(Of Integer)().Any())
            For Each field In result.Fields
                Dim actual = original.CoreResult.GetType().GetField(field.Role).GetValue(original.CoreResult)
                Assert.AreEqual(actual.GetType(), field.Value.GetType(), field.Role)
                Assert.AreEqual(actual, field.Value, field.Role)
                If TypeOf actual Is Double Then Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(actual)), BitConverter.DoubleToInt64Bits(CDbl(field.Value)))
            Next
            Assert.AreEqual(PortableOutputCodec.WriteDocument(New OutputDocument({New OutputTableArtifact("table-1", Projection(original.CoreResult, method).ToOutputModel())})),
                            PortableOutputCodec.WriteDocument(result.ToPassiveTables()))
            Emit(result)
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub DraftResetAndDefaultAlphaAreModeOwnedAndOldPreparedResultIsDetached()
        Dim draft As New SampleSizeScalarDraft(SampleSizePlanningMethod.PairedTTest)
        Dim first = draft.Compile(0.04R).Request
        Dim prepared = SampleSizeScalarExecution.Prepare(first).Data
        Dim originalWire = PortableOutputCodec.WriteDocument(prepared.ToPassiveTables())
        Dim revision = draft.Revision
        draft.SetValue("diff", 2.0R)
        Assert.IsTrue(draft.Revision > revision)
        Assert.AreEqual(0.03R, draft.Compile(0.03R).Request.Alpha)
        draft.SetAlpha(0.025R)
        Assert.AreEqual(0.025R, draft.Compile(0.03R).Request.Alpha)
        Assert.IsFalse(draft.Compile(0.03R).Request.AlphaWasDefaulted)
        Dim model = prepared.Table.Model
        model.Values(1, 1) = 999
        draft.Reset(SampleSizePlanningMethod.IndependentProportions)
        CollectionAssert.AreEqual(New Object() {0.5R, 0.4R, 1.0R}, draft.Values.Select(Function(v) v.Value).ToArray())
        Assert.ThrowsException(Of ArgumentException)(Sub() draft.SetValue("diff", 5.0R))
        draft.Reset(SampleSizePlanningMethod.BlandAltmanLoASampleSize)
        Assert.IsFalse(draft.Compile(0.02R).Request.Beta.HasValue)
        draft.Reset(SampleSizePlanningMethod.PairedTTest)
        Assert.AreEqual(5.0R, draft.Values(0).Value)
        Assert.AreEqual(0.02R, draft.Compile(0.02R).Request.Alpha)
        Assert.AreEqual(0.04R, first.Alpha)
        Assert.AreEqual(5.0R, first.Values(0).Value)
        Assert.AreEqual(originalWire, PortableOutputCodec.WriteDocument(prepared.ToPassiveTables()))
        CollectionAssert.AreEqual(New Double() {0.4R, 0.5R, 1.0R}, SampleSizePlanningDefaults.Inputs(SampleSizePlanningMethod.IndependentProportions, True))
    End Sub

    <TestMethod>
    Public Sub CompilationRefusesMalformedRoleSetsTypesAndImplicitMissingValues()
        Dim valid = New SampleSizeScalarDraft(SampleSizePlanningMethod.PairedTTest).Values.ToArray()
        Dim invalidSets As New List(Of IEnumerable(Of SampleSizeScalarValue)) From {
            Nothing, Array.Empty(Of SampleSizeScalarValue)(), New SampleSizeScalarValue() {valid(0)},
            New SampleSizeScalarValue() {valid(0), valid(0), valid(1)},
            New SampleSizeScalarValue() {valid(0), valid(1), New SampleSizeScalarValue("marginAbsolute", 1.0R)},
            New SampleSizeScalarValue() {New SampleSizeScalarValue("DIFF", 5.0R), valid(1)},
            New SampleSizeScalarValue() {Nothing, valid(0), valid(1)}}
        For Each values In invalidSets
            Dim result = SampleSizeScalarRequest.Compile(SampleSizePlanningMethod.PairedTTest, values, 0.05R)
            Assert.IsFalse(result.Success)
            Assert.IsNull(result.Request)
            AssertCoordinatesUnknown(result.Validation)
        Next
        For Each value In New Object() {Nothing, "", "5", True, 5, 5D, Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity}
            Dim values = {New SampleSizeScalarValue("diff", value), valid(1)}
            Assert.IsFalse(SampleSizeScalarRequest.Compile(SampleSizePlanningMethod.PairedTTest, values, 0.05R).Success)
        Next
        Assert.IsFalse(SampleSizeScalarRequest.Compile(CType(99, SampleSizePlanningMethod), valid, 0.05R).Success)
        Dim explicitAlpha = SampleSizeScalarRequest.Compile(SampleSizePlanningMethod.PairedTTest, valid, alpha:=0.03R)
        Assert.IsTrue(explicitAlpha.Success)
        Assert.IsFalse(explicitAlpha.Request.AlphaWasDefaulted)
        Assert.AreEqual(0.03R, explicitAlpha.Request.Alpha)
        Assert.IsFalse(explicitAlpha.Request.EffectiveDefaultAlpha.HasValue)
        Assert.IsFalse(SampleSizeScalarRequest.Compile(SampleSizePlanningMethod.PairedTTest, valid).Success)
        Assert.IsFalse(SampleSizeScalarRequest.Compile(SampleSizePlanningMethod.PairedTTest,
            {SampleSizeScalarValue.Omitted("diff"), valid(1)}, 0.05R).Success)
        Assert.IsNull(SampleSizeScalarExecution.Prepare(Nothing).Data)
    End Sub

    Public Shared Iterator Function InvalidFields() As IEnumerable(Of Object())
        For Each value In New Double() {0.0R, -1.0R, Double.NaN, Double.PositiveInfinity}
            Yield New Object() {CInt(SampleSizePlanningMethod.PairedTTest), "sd", CObj(value)}
        Next
        Yield New Object() {9, "diff", CObj(0.0R)}
        Yield New Object() {8, "prop", CObj(0.0R)}
        Yield New Object() {8, "H0Prop", CObj(1.0R)}
        Yield New Object() {8, "prop", CObj(0.4R)}
        Yield New Object() {7, "experimentalProp", CObj(0.5R)}
        Yield New Object() {12, "kappaSuperiority", CObj(0.0R)}
        Yield New Object() {10, "expectedDifference", CObj(-5.0R)}
        Yield New Object() {11, "expectedDifference", CObj(5.0R)}
        Yield New Object() {10, "marginAbsolute", CObj(-5.0R)}
        Yield New Object() {5, "marginAbsolute", CObj(0.4R)}
        Yield New Object() {6, "experimentalProp", CObj(0.6R)}
        Yield New Object() {6, "marginAbsolute", CObj(0.0R)}
        Yield New Object() {0, "hazardRatio", CObj(1.0R)}
        Yield New Object() {0, "controlEventProportion", CObj(1.0R)}
        Yield New Object() {0, "experimentalEventProportion", CObj(0.0R)}
        Yield New Object() {2, "rSquaredWithOtherCovariates", CObj(-0.1R)}
        Yield New Object() {2, "rSquaredWithOtherCovariates", CObj(1.0R)}
        Yield New Object() {2, "overallEventProportion", CObj(0.0R)}
        Yield New Object() {2, "overallEventProportion", CObj(1.0R)}
        Yield New Object() {1, "covariateSd", CObj(0.0R)}
        Yield New Object() {3, "nullIcc", CObj(-0.1R)}
        Yield New Object() {3, "alternativeIcc", CObj(0.6R)}
        Yield New Object() {3, "alternativeIcc", CObj(1.0R)}
        Yield New Object() {3, "observationsPerSubjectValue", CObj(1)}
        Yield New Object() {3, "observationsPerSubjectValue", CObj(2.5R)}
        Yield New Object() {3, "observationsPerSubjectValue", CObj(2147483648L)}
        Yield New Object() {4, "sdDifference", CObj(0.0R)}
        Yield New Object() {4, "desiredHalfWidth", CObj(-1.0R)}
        Yield New Object() {4, "loaMultiplier", CObj(0.0R)}
    End Function

    <DataTestMethod, DynamicData(NameOf(InvalidFields), DynamicDataSourceType.Method)>
    Public Sub ScalarDomainRefusalsHaveRolePathsAndNoWorksheetCoordinates(methodCode As Integer, role As String, value As Object)
        Dim draft As New SampleSizeScalarDraft(CType(methodCode, SampleSizePlanningMethod))
        draft.SetValue(role, value)
        Dim result = draft.Compile(0.05R)
        Assert.IsFalse(result.Success, role)
        Assert.IsNull(result.Request)
        Assert.IsTrue(result.Validation.Issues.All(Function(issue) issue.FieldPath.StartsWith("planning.", StringComparison.Ordinal)))
        AssertCoordinatesUnknown(result.Validation)
    End Sub

    <DataTestMethod>
    <DataRow(0.0R)><DataRow(1.0R)><DataRow(-1.0R)><DataRow(Double.NaN)><DataRow(Double.PositiveInfinity)>
    Public Sub AlphaAndBetaAreValidatedWithoutDisplayedPowerRoundtrip(value As Double)
        Dim draft As New SampleSizeScalarDraft(SampleSizePlanningMethod.PairedTTest)
        Assert.IsFalse(draft.Compile(value).Success)
        draft.SetAlpha(value)
        Assert.IsFalse(draft.Compile(0.05R).Success)
        draft.SetAlpha(Nothing)
        draft.SetBeta(value)
        Assert.IsFalse(draft.Compile(0.05R).Success)
    End Sub

    <TestMethod>
    Public Sub OneSidedTAndPrecisionBetaHaveTheirOwnApplicabilityAndLimits()
        Dim t As New SampleSizeScalarDraft(SampleSizePlanningMethod.NonInferiorityUnpairedTTest)
        Assert.IsFalse(t.Compile(0.5R).Success)
        Dim proportions As New SampleSizeScalarDraft(SampleSizePlanningMethod.NonInferiorityIndependentProportions)
        Assert.IsTrue(proportions.Compile(0.6R).Success)
        Dim precision As New SampleSizeScalarDraft(SampleSizePlanningMethod.BlandAltmanLoASampleSize)
        precision.SetBeta(0.2R)
        Assert.IsFalse(precision.Compile(0.05R).Success)
        precision.SetBeta(Nothing)
        Assert.IsNull(precision.Compile(0.05R).Request.TargetPower)
        Dim valid = New SampleSizeScalarDraft(SampleSizePlanningMethod.PairedTTest).Compile(0.05R).Request
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(0.2R), BitConverter.DoubleToInt64Bits(valid.Beta.Value))
        Assert.AreEqual(0.8R, valid.TargetPower.Value)
    End Sub

    <DataTestMethod><DataRow(1)><DataRow(2)>
    Public Sub CoxOptionalOmissionDiffersFromSuppliedZeroAndHasNoNumericEnrollment(methodCode As Integer)
        Dim draft As New SampleSizeScalarDraft(CType(methodCode, SampleSizePlanningMethod))
        draft.Omit("rSquaredWithOtherCovariates")
        draft.Omit("overallEventProportion")
        Dim request = draft.Compile(0.05R).Request
        Assert.IsFalse(request.Values.Single(Function(v) v.Role = "rSquaredWithOtherCovariates").IsProvided)
        Assert.AreEqual(0.0R, request.Values.Single(Function(v) v.Role = "rSquaredWithOtherCovariates").Value)
        Dim result = SampleSizeScalarExecution.Prepare(request).Data
        Assert.AreEqual(SampleSizeResultFieldKind.Unavailable, result.Fields.Single(Function(v) v.Role = "EstimatedNumberOfSubjects").Kind)
        Assert.IsNull(result.Fields.Single(Function(v) v.Role = "EstimatedNumberOfSubjects").Value)
        StringAssert.Contains(result.NativeText, "not estimated (overall event proportion not provided)")
        Assert.AreEqual("Not estimated (overall event proportion not supplied)", result.Table.Model.Values(3, 1))
        draft.SetValue("rSquaredWithOtherCovariates", -0.0R)
        Dim explicitZero = draft.Compile(0.05R).Request
        Assert.IsTrue(explicitZero.Values.Single(Function(v) v.Role = "rSquaredWithOtherCovariates").IsProvided)
        Assert.AreEqual(result.Fields(0).Value, SampleSizeScalarExecution.Prepare(explicitZero).Data.Fields(0).Value)
        draft.SetValue("overallEventProportion", Nothing)
        Assert.IsFalse(draft.Compile(0.05R).Success)
        draft.SetValue("overallEventProportion", Double.NaN)
        Assert.IsFalse(draft.Compile(0.05R).Success)
    End Sub

    <TestMethod>
    Public Sub MutableInputContainersAndSignedZeroCannotAlterCompiledIntent()
        Dim minusZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim draft As New SampleSizeScalarDraft(SampleSizePlanningMethod.CoxEventCountBinaryCovariate)
        draft.SetValue("rSquaredWithOtherCovariates", minusZero)
        Dim values = draft.Values.ToArray()
        Dim result = SampleSizeScalarRequest.Compile(draft.Schema.Method, values, 0.05R)
        values(0) = New SampleSizeScalarValue("hazardRatio", 999.0R)
        draft.SetValue("hazardRatio", 3.0R)
        Assert.AreEqual(0.75R, result.Request.Values(0).Value)
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(CDbl(result.Request.Values.Single(Function(v) v.Role = "rSquaredWithOtherCovariates").Value)))
        Assert.AreEqual(0, GetType(SampleSizeScalarRequest).GetConstructors().Length)
        Assert.AreEqual(0, GetType(SampleSizePreparedResult).GetConstructors().Length)
    End Sub

    <TestMethod>
    Public Sub PreparedProducerCallsTheExistingDispatcherOnceAndHasNoForeignResultEntry()
        Dim producer = GetType(SampleSizePreparedResult).GetMethod("Execute", BindingFlags.NonPublic Or BindingFlags.Static)
        Dim instructions = producer.GetMethodBody().GetILAsByteArray()
        Dim dispatchCalls = 0
        For offset = 0 To instructions.Length - 5
            If instructions(offset) <> &H28 AndAlso instructions(offset) <> &H6F Then Continue For
            Dim called As MethodBase
            Try
                called = producer.Module.ResolveMethod(BitConverter.ToInt32(instructions, offset + 1))
            Catch failure As ArgumentException
                Continue For
            End Try
            If called.DeclaringType = GetType(SampleSizePlanningPolicy) AndAlso called.Name = "Calculate" Then dispatchCalls += 1
        Next
        Assert.AreEqual(1, dispatchCalls)
        CollectionAssert.AreEqual(New Type() {GetType(SampleSizeScalarRequest), GetType(CancellationToken)},
            producer.GetParameters().Select(Function(parameter) parameter.ParameterType).ToArray())
        Assert.IsFalse(GetType(SampleSizePreparedResult).GetMethods(BindingFlags.Public Or BindingFlags.Static).
            Any(Function(method) method.GetParameters().Any(Function(parameter) parameter.ParameterType = GetType(Object))))
    End Sub

    <TestMethod>
    Public Sub ComputationalOverflowAndInvalidLegacyCountRefuseWithoutChangingCompatibility()
        Dim tinyAllocation As New SampleSizeScalarDraft(SampleSizePlanningMethod.UnpairedTTest)
        tinyAllocation.SetValue("diff", 1.0E100R)
        tinyAllocation.SetValue("kappaSuperiority", 1.0E-100R)
        Dim request = tinyAllocation.Compile(0.05R).Request
        ' No representable experimental count can enroll even one control at this ratio.
        Assert.ThrowsException(Of OverflowException)(Sub() SampleSizePlanningPolicy.Calculate(LegacyRequest(request)))
        Dim invalidAllocation = SampleSizeScalarExecution.Prepare(request)
        Assert.IsFalse(invalidAllocation.Success)
        Assert.AreEqual("planning.overflow", invalidAllocation.Validation.Issues(0).Code)
        Dim enormous As New SampleSizeScalarDraft(SampleSizePlanningMethod.PairedTTest)
        enormous.SetValue("diff", Double.Epsilon)
        Dim overflow = SampleSizeScalarExecution.Prepare(enormous.Compile(0.05R).Request)
        Assert.IsFalse(overflow.Success)
        Assert.AreEqual("planning.overflow", overflow.Validation.Issues(0).Code)
        Dim icc As New SampleSizeScalarDraft(SampleSizePlanningMethod.IccHypothesisTestSampleSize)
        icc.SetValue("observationsPerSubjectValue", Integer.MaxValue)
        Dim widened = icc.Compile(0.05R)
        Assert.IsTrue(widened.Success)
        Dim widenedResult = SampleSizeWorkflow.Prepare(widened.Request)
        Assert.IsTrue(widenedResult.Success)
        Assert.AreEqual(14, widenedResult.Data.Fields(0).Value)
        Assert.AreEqual(Integer.MaxValue, widenedResult.Data.Fields(1).Value)
        Dim unbracketed As New SampleSizeScalarDraft(SampleSizePlanningMethod.BlandAltmanLoASampleSize)
        unbracketed.SetValue("desiredHalfWidth", Double.Epsilon)
        Dim unavailable = SampleSizeScalarExecution.Prepare(unbracketed.Compile(0.05R).Request)
        Assert.IsFalse(unavailable.Success)
        Assert.IsNull(unavailable.Data)
        Assert.AreEqual("planning.calculation-unavailable", unavailable.Validation.Issues(0).Code)
        Dim cancelled As New CancellationToken(True)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() SampleSizeScalarExecution.Prepare(request, cancelled))
    End Sub

    <DataTestMethod>
    <DataRow("fractional-t")><DataRow("equivalence-t")><DataRow("fractional-proportions")><DataRow("equivalence-proportions")>
    Public Sub IndependentRoundingExamplesRetainComponentAndArmDirections(fixture As String)
        Dim method As SampleSizePlanningMethod
        Dim expected As Integer()
        Select Case fixture
            Case "fractional-t"
                method = SampleSizePlanningMethod.UnpairedTTest
                expected = {52, 81}
            Case "equivalence-t"
                method = SampleSizePlanningMethod.EquivalenceUnpairedTTest
                expected = {36, 36, 79, 79, 79, 79}
            Case "fractional-proportions"
                method = SampleSizePlanningMethod.IndependentProportions
                expected = {319, 491, 336, 517}
            Case Else
                method = SampleSizePlanningMethod.EquivalenceIndependentProportions
                expected = {140, 214, 153, 234, 499, 768, 523, 805, 499, 768, 523, 805}
        End Select
        Dim draft As New SampleSizeScalarDraft(method)
        Select Case fixture
            Case "fractional-t", "fractional-proportions" : draft.SetValue("kappaSuperiority", 0.65R)
            Case "equivalence-t" : draft.SetValue("expectedDifference", 1.0R)
            Case Else
                draft.SetValue("experimentalProp", 0.43R)
                draft.SetValue("kappa", 0.65R)
        End Select
        Dim result = SampleSizeScalarExecution.Prepare(draft.Compile(0.05R).Request).Data
        CollectionAssert.AreEqual(expected, result.Fields.Where(Function(v) v.Kind = SampleSizeResultFieldKind.Count).Select(Function(v) CInt(v.Value)).ToArray())
        If fixture.StartsWith("equivalence", StringComparison.Ordinal) Then Assert.AreEqual("Upper bound", result.Fields.Single(Function(v) v.Role = "DrivingBound").Value)
        Emit(result)
    End Sub

    <TestMethod>
    Public Sub PrecisionAndPowerFieldsMatchProspectiveIndependentSearchChecks()
        Dim icc = SampleSizeScalarExecution.Prepare(New SampleSizeScalarDraft(SampleSizePlanningMethod.IccHypothesisTestSampleSize).Compile(0.05R).Request).Data
        Assert.AreEqual(39, icc.Fields.Single(Function(v) v.Role = "NumberOfSubjects").Value)
        Assert.AreEqual(0.8009140596431356R, CDbl(icc.Fields.Single(Function(v) v.Role = "AchievedPower").Value), 1.0E-10R)
        Dim bland = SampleSizeScalarExecution.Prepare(New SampleSizeScalarDraft(SampleSizePlanningMethod.BlandAltmanLoASampleSize).Compile(0.05R).Request).Data
        Assert.AreEqual(48, bland.Fields.Single(Function(v) v.Role = "NumberOfPairs").Value)
        Assert.AreEqual(4.997117209581114R, CDbl(bland.Fields.Single(Function(v) v.Role = "AchievedHalfWidth").Value), 1.0E-10R)
        Assert.IsFalse(bland.Fields.Any(Function(v) v.Role = "AchievedPower"))
    End Sub

    <TestMethod>
    Public Sub ProportionMarginBoundaryUsesTheActualBinary64ComponentDirection()
        Dim draft As New SampleSizeScalarDraft(SampleSizePlanningMethod.EquivalenceIndependentProportions)
        draft.SetValue("controlProp", 0.375R)
        draft.SetValue("experimentalProp", 0.5R)
        draft.SetValue("marginAbsolute", 0.125R)
        Assert.IsFalse(draft.Compile(0.05R).Success)
        draft.SetValue("experimentalProp", 0.25R)
        Assert.IsFalse(draft.Compile(0.05R).Success)
    End Sub

    <DataTestMethod><DataRow("")><DataRow("en-US")><DataRow("sk-SK")>
    Public Sub NativeTextPreservesCultureCrLfAndTerminalLines(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim draft As New SampleSizeScalarDraft(SampleSizePlanningMethod.UnpairedTTest)
            draft.SetValue("kappaSuperiority", 0.65R)
            Dim request = draft.Compile(0.05R).Request
            Dim result = SampleSizeScalarExecution.Prepare(request).Data
            Assert.AreEqual(SampleSizePlanningPolicy.Calculate(LegacyRequest(request)).Text, result.NativeText)
            Assert.IsTrue(result.NativeText.EndsWith(PlanningTextNewLine.Value, StringComparison.Ordinal))
            Assert.IsFalse(result.NativeText.Replace(PlanningTextNewLine.Value, "").Contains(Convert.ToChar(10)))
            Assert.AreEqual(52, result.Fields.Single(Function(v) v.Role = "NumberOfControls").Value)
            Assert.AreEqual(81, result.Fields.Single(Function(v) v.Role = "NumberOfExperimental").Value)
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    Private Shared Function Issues(report As SpreadsheetValidationReport) As String
        Return String.Join("; ", report.Issues.Select(Function(issue) issue.Code & " " & issue.FieldPath))
    End Function
    Private Shared Sub AssertCoordinatesUnknown(report As SpreadsheetValidationReport)
        Assert.IsTrue(report.HasErrors)
        Assert.IsTrue(report.Issues.All(Function(v) v.SelectedRow = 0 AndAlso v.SelectedColumn = 0 AndAlso v.WorksheetRow = 0 AndAlso v.WorksheetColumn = 0))
    End Sub
    Private Shared Function LegacyRequest(request As SampleSizeScalarRequest) As SampleSizePlanningRequest
        Dim values = request.Values.Select(Function(v) If(v.Value Is Nothing, Double.NaN, Convert.ToDouble(v.Value, CultureInfo.InvariantCulture))).ToArray()
        Return New SampleSizePlanningRequest(request.Method, request.Alpha, If(request.Beta, Double.NaN), values,
            If(request.Method = SampleSizePlanningMethod.IccHypothesisTestSampleSize, CInt(values(2)), 0),
            request.Values.All(Function(v) v.Role <> "overallEventProportion" OrElse v.IsProvided),
            request.Values.All(Function(v) v.Role <> "rSquaredWithOtherCovariates" OrElse v.IsProvided))
    End Function
    Private Shared Function Projection(value As Object, method As SampleSizePlanningMethod) As UdfReportProjection
        Select Case value.GetType()
            Case GetType(PairedTTestSampleSizeResult) : Return SampleSizeUDFsReports.MakeMetricValueTable("Required pairs", DirectCast(value, PairedTTestSampleSizeResult).NumberOfPairs)
            Case GetType(UnpairedTTestSampleSizeResult)
                Dim result = DirectCast(value, UnpairedTTestSampleSizeResult)
                Return SampleSizeUDFsReports.MakeTwoGroupTable("Required subjects", result.NumberOfControls, result.NumberOfExperimental)
            Case GetType(SingleProportionSampleSizeResult) : Return SampleSizeUDFsReports.MakeMetricValueTable("Required subjects", DirectCast(value, SingleProportionSampleSizeResult).NumberOfSubjects)
            Case GetType(IndependentProportionsSampleSizeResult) : Return SampleSizeUDFsReports.MakeIndependentProportionsTable(DirectCast(value, IndependentProportionsSampleSizeResult))
            Case GetType(EquivalenceUnpairedTTestSampleSizeResult) : Return SampleSizeUDFsReports.MakeEquivalenceTwoGroupTable(DirectCast(value, EquivalenceUnpairedTTestSampleSizeResult))
            Case GetType(EquivalenceIndependentProportionsSampleSizeResult) : Return SampleSizeUDFsReports.MakeEquivalenceIndependentProportionsTable(DirectCast(value, EquivalenceIndependentProportionsSampleSizeResult))
            Case GetType(LogRankSampleSizeResult) : Return SampleSizeUDFsReports.MakeLogRankPlanningTable(DirectCast(value, LogRankSampleSizeResult))
            Case GetType(CoxEventCountPlanningResult) : Return SampleSizeUDFsReports.MakeCoxPlanningTable(If(method = SampleSizePlanningMethod.CoxEventCountBinaryCovariate, "Binary covariate", "Continuous covariate"), DirectCast(value, CoxEventCountPlanningResult))
            Case GetType(IccHypothesisTestSampleSizeResult) : Return SampleSizeUDFsReports.MakeIccPlanningTable(DirectCast(value, IccHypothesisTestSampleSizeResult))
            Case GetType(BlandAltmanAgreementStudyPlanningResult) : Return SampleSizeUDFsReports.MakeBlandAltmanPlanningTable(DirectCast(value, BlandAltmanAgreementStudyPlanningResult))
            Case Else : Throw New AssertFailedException("Unexpected planning result")
        End Select
    End Function
    Private Shared Sub Emit(result As SampleSizePreparedResult)
        Dim node As New XElement("sample-size", New XAttribute("method", result.Request.Method),
            New XAttribute("alpha", result.Request.Alpha),
            New XAttribute("alpha-bits", BitConverter.DoubleToInt64Bits(result.Request.Alpha).ToString("X16", CultureInfo.InvariantCulture)),
            New XAttribute("range-free", True),
            New XElement("input", result.Request.Values.Select(Function(v) New XElement("field", New XAttribute("role", v.Role),
                New XAttribute("provided", v.IsProvided), New XAttribute("defaulted", v.WasDefaulted),
                If(TypeOf v.Value Is Double, New XAttribute("bits", BitConverter.DoubleToInt64Bits(CDbl(v.Value)).ToString("X16", CultureInfo.InvariantCulture)), Nothing),
                If(v.Value Is Nothing, "omitted", Convert.ToString(v.Value, CultureInfo.InvariantCulture))))),
            New XElement("fields", result.Fields.Select(Function(v) New XElement("field", New XAttribute("role", v.Role),
                New XAttribute("kind", v.Kind), New XAttribute("units", v.Units),
                If(TypeOf v.Value Is Double, New XAttribute("bits", BitConverter.DoubleToInt64Bits(CDbl(v.Value)).ToString("X16", CultureInfo.InvariantCulture)), Nothing),
                Convert.ToString(v.Value, CultureInfo.InvariantCulture)))),
            New XElement("text", result.NativeText), New XElement("wire", PortableOutputCodec.WriteDocument(result.ToPassiveTables())))
        Console.WriteLine("SAMPLE_SIZE_CAPTURE|" & Convert.ToBase64String(Encoding.UTF8.GetBytes(node.ToString(SaveOptions.DisableFormatting))))
    End Sub
End Class
