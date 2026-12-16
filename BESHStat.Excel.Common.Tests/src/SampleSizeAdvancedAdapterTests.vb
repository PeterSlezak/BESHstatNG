Option Explicit On
Option Strict On
Option Infer On

Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class SampleSizeAdvancedAdapterTests
    ' Constants from the independently frozen Base R reference fixtures.
    <DataTestMethod>
    <DataRow(SampleSizePlanningMethod.LogRankSampleSize, "0.7 0.57 0.21 1.7", "RequiredEvents", 502, "TotalNumberOfSubjects", 1151.0R)>
    <DataRow(SampleSizePlanningMethod.CoxEventCountBinaryCovariate, "0.68 1.4 0.3 0.225", "RequiredEvents", 588, "EstimatedNumberOfSubjects", 2614.0R)>
    <DataRow(SampleSizePlanningMethod.CoxEventCountContinuousCovariate, "1.45 0.65 0.26 0.62", "RequiredEvents", 345, "EstimatedNumberOfSubjects", 557.0R)>
    <DataRow(SampleSizePlanningMethod.IccHypothesisTestSampleSize, "0.45 0.7 5", "NumberOfSubjects", 39, "AchievedPower", 0.9017602148153945R)>
    <DataRow(SampleSizePlanningMethod.BlandAltmanLoASampleSize, "3.4 0.53 2.5758", "NumberOfPairs", 1184, "AchievedHalfWidth", 0.5298734182939129R)>
    Public Sub NondefaultAdvancedInputsKeepTheIndependentCountsAndTypedFields(
        method As SampleSizePlanningMethod, inputs As String, countRole As String, count As Integer,
        secondRole As String, secondValue As Double)

        Dim draft As New SampleSizeScalarDraft(method)
        Dim numbers = inputs.Split(" "c)
        For i = 0 To numbers.Length - 1
            Dim field = draft.Schema.Fields(i)
            Dim value As Object
            If field.Kind = SampleSizeScalarKind.ExactInteger Then
                value = Integer.Parse(numbers(i), CultureInfo.InvariantCulture)
            Else
                value = Double.Parse(numbers(i), CultureInfo.InvariantCulture)
            End If
            draft.SetValue(field.Role, value)
        Next
        Dim beta As Double? = If(method = SampleSizePlanningMethod.BlandAltmanLoASampleSize,
                                CType(Nothing, Double?), CType(0.1R, Double?))
        Dim input As New SampleSizeAnalysisInput(method, draft.Values, 0.05R, alpha:=0.01R, beta:=beta)
        Dim compiled = SampleSizeWorkflow.Compile(input)
        Assert.IsTrue(compiled.Success)
        draft.Reset(SampleSizePlanningMethod.PairedTTest)
        Dim raw = SampleSizeWorkflow.Prepare(input)
        Dim prepared = SampleSizeWorkflow.Prepare(compiled.Request)
        Assert.IsTrue(raw.Success)
        Assert.IsTrue(prepared.Success)

        Dim result = prepared.Data
        Assert.AreEqual(method, result.Request.Method)
        Assert.AreEqual(0.01R, result.Request.Alpha)
        Assert.AreEqual(beta.HasValue, result.Request.TargetPower.HasValue)
        Assert.AreEqual(count, DirectCast(Field(result, countRole).Value, Integer))
        Dim secondary = Field(result, secondRole)
        If secondary.Kind = SampleSizeResultFieldKind.Count Then
            Assert.AreEqual(CInt(secondValue), DirectCast(secondary.Value, Integer))
        Else
            Assert.AreEqual(secondValue, DirectCast(secondary.Value, Double), 0.0000000001R)
        End If
        Assert.AreEqual(PortableOutputCodec.WriteDocument(result.ToPassiveTables()),
                        PortableOutputCodec.WriteDocument(raw.Data.ToPassiveTables()))
    End Sub

    <DataTestMethod>
    <DataRow(SampleSizePlanningMethod.CoxEventCountBinaryCovariate, 380)>
    <DataRow(SampleSizePlanningMethod.CoxEventCountContinuousCovariate, 158)>
    Public Sub CoxEventOnlyResultsPreserveOmissionAndNeverSupplyZeroEnrollment(
        method As SampleSizePlanningMethod, eventCount As Integer)

        Dim draft As New SampleSizeScalarDraft(method)
        draft.Omit("rSquaredWithOtherCovariates")
        draft.Omit("overallEventProportion")
        Dim absent As New SampleSizeAnalysisInput(method, draft.Values, 0.05R)
        draft.SetValue("rSquaredWithOtherCovariates", 0.0R)
        Dim suppliedZero As New SampleSizeAnalysisInput(method, draft.Values, 0.05R)
        draft.SetValue("overallEventProportion", 0.0R)
        Dim invalid As New SampleSizeAnalysisInput(method, draft.Values, 0.05R)

        Dim omittedResult = SampleSizeWorkflow.Prepare(absent)
        Dim zeroResult = SampleSizeWorkflow.Prepare(suppliedZero)
        Assert.IsTrue(omittedResult.Success)
        Assert.IsTrue(zeroResult.Success)
        Assert.IsFalse(omittedResult.Data.Request.Values(2).IsProvided)
        Assert.IsTrue(zeroResult.Data.Request.Values(2).IsProvided)
        For Each result In {omittedResult.Data, zeroResult.Data}
            Assert.AreEqual(eventCount, DirectCast(Field(result, "RequiredEvents").Value, Integer))
            Assert.IsFalse(Field(result, "EstimatedNumberOfSubjects").IsAvailable)
            Assert.IsNull(Field(result, "EstimatedNumberOfSubjects").Value)
            Assert.IsNull(Field(result, "OverallEventProportion").Value)
        Next
        Dim failure = SampleSizeWorkflow.Prepare(invalid)
        Assert.IsFalse(failure.Success)
        Assert.IsNull(failure.Data)
        Assert.AreEqual("planning.inputs.overallEventProportion", failure.Validation.Issues(0).FieldPath)
    End Sub

    <DataTestMethod>
    <DataRow(SampleSizePlanningMethod.LogRankSampleSize, "hazardRatio", 1.0R, "planning.domain", "planning.inputs.hazardRatio")>
    <DataRow(SampleSizePlanningMethod.LogRankSampleSize, "hazardRatio", 0.9999999R, "planning.overflow", "planning.result")>
    <DataRow(SampleSizePlanningMethod.CoxEventCountBinaryCovariate, "rSquaredWithOtherCovariates", 1.0R, "planning.domain", "planning.inputs.rSquaredWithOtherCovariates")>
    <DataRow(SampleSizePlanningMethod.CoxEventCountContinuousCovariate, "covariateSd", 0.0000000001R, "planning.overflow", "planning.result")>
    <DataRow(SampleSizePlanningMethod.IccHypothesisTestSampleSize, "alternativeIcc", 0.6R, "planning.icc-order", "planning.inputs.alternativeIcc")>
    <DataRow(SampleSizePlanningMethod.IccHypothesisTestSampleSize, "observationsPerSubjectValue", 2.5R, "planning.type", "planning.inputs.observationsPerSubjectValue")>
    <DataRow(SampleSizePlanningMethod.IccHypothesisTestSampleSize, "observationsPerSubjectValue", 536870913, "planning.icc-df-overflow", "planning.inputs.observationsPerSubjectValue")>
    <DataRow(SampleSizePlanningMethod.IccHypothesisTestSampleSize, "alternativeIcc", 0.60000001R, "planning.calculation-unavailable", "planning.result")>
    <DataRow(SampleSizePlanningMethod.BlandAltmanLoASampleSize, "desiredHalfWidth", 0.0R, "planning.domain", "planning.inputs.desiredHalfWidth")>
    <DataRow(SampleSizePlanningMethod.BlandAltmanLoASampleSize, "desiredHalfWidth", 0.000001R, "planning.calculation-unavailable", "planning.result")>
    Public Sub AdvancedInvalidAndBoundedCasesReturnDiagnosticsWithoutResults(
        method As SampleSizePlanningMethod, role As String, invalidValue As Object, code As String, fieldPath As String)

        Dim draft As New SampleSizeScalarDraft(method)
        draft.SetValue(role, invalidValue)
        Dim result = SampleSizeWorkflow.Prepare(New SampleSizeAnalysisInput(method, draft.Values, 0.05R))
        If code = "planning.icc-df-overflow" Then
            ' Keep the held test identity and exercise the approved widened domain.
            Assert.IsTrue(result.Success)
            Assert.AreEqual(14, Field(result.Data, "NumberOfSubjects").Value)
            Assert.AreEqual(536870913, Field(result.Data, "NumberOfObservationsPerSubject").Value)
            Return
        End If
        Assert.IsFalse(result.Success)
        Assert.IsNull(result.Data)
        Assert.AreEqual(code, result.Validation.Issues(0).Code)
        Assert.AreEqual(fieldPath, result.Validation.Issues(0).FieldPath)
    End Sub

    Private Shared Function Field(result As SampleSizePreparedResult, role As String) As SampleSizeResultField
        Return result.Fields.Single(Function(item) item.Role = role)
    End Function
End Class
