Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class SampleSizeWorkflowTests
    <DataTestMethod>
    <DataRow(SampleSizePlanningMethod.PairedTTest, AnalysisIds.SampleSizePairedTTest)>
    <DataRow(SampleSizePlanningMethod.UnpairedTTest, AnalysisIds.SampleSizeUnpairedTTest)>
    <DataRow(SampleSizePlanningMethod.NonInferiorityUnpairedTTest, AnalysisIds.SampleSizeUnpairedTTest)>
    <DataRow(SampleSizePlanningMethod.EquivalenceUnpairedTTest, AnalysisIds.SampleSizeUnpairedTTest)>
    <DataRow(SampleSizePlanningMethod.SingleProportion, AnalysisIds.SampleSizeSingleProportion)>
    <DataRow(SampleSizePlanningMethod.IndependentProportions, AnalysisIds.SampleSizeIndependentProportions)>
    <DataRow(SampleSizePlanningMethod.NonInferiorityIndependentProportions, AnalysisIds.SampleSizeIndependentProportions)>
    <DataRow(SampleSizePlanningMethod.EquivalenceIndependentProportions, AnalysisIds.SampleSizeIndependentProportions)>
    Public Sub PublicScalarRoutesSerializeRawAndPreparedResultsIdentically(method As SampleSizePlanningMethod, id As String)
        Dim draft As New SampleSizeScalarDraft(method)
        Dim raw As New SampleSizeAnalysisInput(method, draft.Values, 0.05R, beta:=0.1R)
        Dim compiled = SampleSizeWorkflow.Compile(raw)
        Assert.IsTrue(compiled.Success)
        draft.Reset(SampleSizePlanningMethod.BlandAltmanLoASampleSize)
        Dim fromRaw = SharedAnalysisApplicationService.RunDocument(id, raw, New SampleSizeAnalysisOptions())
        Dim fromPrepared = SharedAnalysisApplicationService.RunDocument(id, compiled.Request, New SampleSizeAnalysisOptions())
        Dim rawWire = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(fromRaw))
        Dim stored = OutputDocument.FromPreparedAnalysis(fromPrepared)
        Assert.AreEqual(rawWire, PortableOutputCodec.WriteDocument(stored))
        Assert.AreEqual(rawWire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(rawWire)))
        Dim tables = stored.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        Assert.AreEqual(2, tables.Length)
        Assert.AreEqual(id, fromRaw.AnalysisId)
        Assert.AreEqual(0.9R, CDbl(tables(0).Model.Values(3, 1)), 0.0R)
        Assert.IsTrue(tables(1).Model.Values.Cast(Of Object)().OfType(Of Integer)().Any())
        Dim captureDirectory = Environment.GetEnvironmentVariable("BESHSTAT_SIZING_WIRE")
        If Not String.IsNullOrEmpty(captureDirectory) Then
            Directory.CreateDirectory(captureDirectory)
            File.WriteAllText(Path.Combine(captureDirectory, method.ToString() & ".json"), rawWire)
        End If
    End Sub

    <DataTestMethod>
    <DataRow(SampleSizePlanningMethod.LogRankSampleSize, "RequiredEvents", 380)>
    <DataRow(SampleSizePlanningMethod.CoxEventCountBinaryCovariate, "RequiredEvents", 380)>
    <DataRow(SampleSizePlanningMethod.CoxEventCountContinuousCovariate, "RequiredEvents", 158)>
    <DataRow(SampleSizePlanningMethod.IccHypothesisTestSampleSize, "NumberOfSubjects", 39)>
    <DataRow(SampleSizePlanningMethod.BlandAltmanLoASampleSize, "NumberOfPairs", 48)>
    Public Sub DeferredSizingUsesTheSamePreparationWithoutBecomingPublic(method As SampleSizePlanningMethod, headline As String, referenceCount As Integer)
        Dim draft As New SampleSizeScalarDraft(method)
        Dim raw As New SampleSizeAnalysisInput(method, draft.Values, 0.05R)
        Dim compiled = SampleSizeWorkflow.Compile(raw)
        Assert.IsTrue(compiled.Success)
        Dim fromRaw = SampleSizeWorkflow.Prepare(raw)
        Dim prepared = SampleSizeWorkflow.Prepare(compiled.Request)
        Assert.IsTrue(fromRaw.Success)
        Assert.IsTrue(prepared.Success)
        Assert.AreEqual(headline, prepared.Data.Fields(0).Role)
        Assert.AreEqual(referenceCount, CInt(prepared.Data.Fields(0).Value))
        CollectionAssert.AreEqual(compiled.Request.Schema.ResultFields.Select(Function(field) field.Role).ToArray(),
                                  prepared.Data.Fields.Select(Function(field) field.Role).ToArray())
        Assert.AreEqual(PortableOutputCodec.WriteDocument(prepared.Data.ToPassiveTables()),
                        PortableOutputCodec.WriteDocument(fromRaw.Data.ToPassiveTables()))
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub()
            SharedAnalysisApplicationService.Run(AnalysisIds.SampleSizePairedTTest, compiled.Request, New SampleSizeAnalysisOptions())
        End Sub)
        Dim id As String
        Select Case method
            Case SampleSizePlanningMethod.LogRankSampleSize : id = AnalysisIds.SampleSizeLogRank
            Case SampleSizePlanningMethod.CoxEventCountBinaryCovariate, SampleSizePlanningMethod.CoxEventCountContinuousCovariate : id = AnalysisIds.SampleSizeCox
            Case SampleSizePlanningMethod.IccHypothesisTestSampleSize : id = AnalysisIds.SampleSizeIcc
            Case SampleSizePlanningMethod.BlandAltmanLoASampleSize : id = AnalysisIds.SampleSizeBlandAltman
            Case Else : Throw New InvalidOperationException()
        End Select
        Dim typed = SharedAnalysisApplicationService.RunDocument(id, compiled.Request, New SampleSizeAnalysisOptions())
        Dim fromInput = SharedAnalysisApplicationService.RunDocument(id, raw, New SampleSizeAnalysisOptions())
        Assert.AreEqual(0, typed.Faults.Count)
        Assert.AreEqual(0, fromInput.Faults.Count)
        Assert.AreEqual(2, typed.Tables.Count)
        Dim wire = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(typed))
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(fromInput)))
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)))
        CollectionAssert.AreEqual(prepared.Data.Fields.Select(Function(field) field.Value).ToArray(),
            Enumerable.Range(2, prepared.Data.Fields.Count).Select(Function(row) typed.Tables(1).Model.Values(row, 1)).ToArray())
    End Sub

    <TestMethod>
    Public Sub CoxOmissionRemainsDistinctFromExplicitZeroAndTheResultKeepsItsSchema()
        Dim draft As New SampleSizeScalarDraft(SampleSizePlanningMethod.CoxEventCountContinuousCovariate)
        draft.Omit("rSquaredWithOtherCovariates")
        draft.Omit("overallEventProportion")
        Dim raw As New SampleSizeAnalysisInput(draft.Schema.Method, draft.Values, 0.05R)
        draft.SetValue("rSquaredWithOtherCovariates", 0.0R)
        draft.SetValue("overallEventProportion", 0.0R)
        Assert.IsFalse(SampleSizeWorkflow.Prepare(New SampleSizeAnalysisInput(draft.Schema.Method, draft.Values, 0.05R)).Success)
        Dim prepared = SampleSizeWorkflow.Prepare(raw).Data
        Assert.IsFalse(prepared.Request.Values.Single(Function(v) v.Role = "rSquaredWithOtherCovariates").IsProvided)
        Assert.IsFalse(prepared.Fields.Single(Function(field) field.Role = "EstimatedNumberOfSubjects").IsAvailable)
        Assert.AreEqual("overallEventProportion", prepared.Request.Schema.ResultFields(1).RequiresProvidedRole)
        draft.Omit("overallEventProportion")
        Dim suppliedZero = SampleSizeWorkflow.Prepare(New SampleSizeAnalysisInput(draft.Schema.Method, draft.Values, 0.05R)).Data
        Assert.IsTrue(suppliedZero.Request.Values.Single(Function(v) v.Role = "rSquaredWithOtherCovariates").IsProvided)
        Assert.AreEqual(prepared.Fields(0).Value, suppliedZero.Fields(0).Value)
    End Sub

    <DataTestMethod>
    <DataRow(SampleSizePlanningMethod.PairedTTest, AnalysisIds.SampleSizePairedTTest)>
    <DataRow(SampleSizePlanningMethod.UnpairedTTest, AnalysisIds.SampleSizeUnpairedTTest)>
    Public Sub PublicTCalculatorRefusesInheritedOneCountYetKeepsTheLegacyOwner(method As SampleSizePlanningMethod, id As String)
        ' Retain the held test identity while replacing the temporary refusal with the corrected result.
        Dim draft As New SampleSizeScalarDraft(method)
        draft.SetValue("diff", 5.0R)
        draft.SetValue(If(method = SampleSizePlanningMethod.PairedTTest, "sd", "sdSuperiority"), 1.0R)
        If method = SampleSizePlanningMethod.UnpairedTTest Then draft.SetValue("kappaSuperiority", 2.0R)
        Dim request = draft.Compile(0.05R).Request
        Dim prepared = SampleSizeWorkflow.Prepare(request)
        Assert.IsTrue(prepared.Success)
        If method = SampleSizePlanningMethod.PairedTTest Then
            Assert.AreEqual(3, CInt(prepared.Data.Fields(0).Value))
        Else
            Assert.AreEqual(4, CInt(prepared.Data.Fields(0).Value))
            Assert.AreEqual(2, CInt(prepared.Data.Fields(1).Value))
        End If
        Dim raw As New SampleSizeAnalysisInput(method, draft.Values, 0.05R)
        Dim typed = SharedAnalysisApplicationService.RunDocument(id, request, New SampleSizeAnalysisOptions())
        Dim compiled = SharedAnalysisApplicationService.RunDocument(id, raw, New SampleSizeAnalysisOptions())
        Assert.AreEqual(0, typed.Faults.Count)
        Assert.AreEqual(2, typed.Tables.Count)
        Assert.AreEqual(PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(typed)),
                        PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(compiled)))
    End Sub

    <TestMethod>
    Public Sub SizingPortableReaderRejectsMixedFamilyAndDeferredIdentities()
        Dim request = New SampleSizeScalarDraft(SampleSizePlanningMethod.PairedTTest).Compile(0.05R).Request
        Dim result = SharedAnalysisApplicationService.RunDocument(AnalysisIds.SampleSizePairedTTest, request, New SampleSizeAnalysisOptions())
        Dim wire = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(result))
        Assert.ThrowsException(Of FormatException)(Sub()
            PortableOutputCodec.ReadDocument(wire.Replace(WireText("table-sample-size.paired-t-test-1"), WireText("table-sample-size.single-proportion-1")))
        End Sub)
        Assert.ThrowsException(Of FormatException)(Sub()
            PortableOutputCodec.ReadDocument(wire.Replace(WireText("table-sample-size.paired-t-test-0"), WireText("table-sample-size.cox-0")).
                                                  Replace(WireText("table-sample-size.paired-t-test-1"), WireText("table-sample-size.cox-1")))
        End Sub)
    End Sub

    Private Shared Function WireText(value As String) As String
        Return Convert.ToBase64String(Encoding.Unicode.GetBytes(value))
    End Function

    <TestMethod>
    Public Sub PublicUnpairedSizingRefusesIndependentlyReproducedExtremeTQuantileInstability()
        ' Retain the held identity, now asserting that the verified large-df result is reportable.
        Dim draft As New SampleSizeScalarDraft(SampleSizePlanningMethod.UnpairedTTest)
        draft.SetValue("diff", 0.000121R)
        draft.SetValue("sdSuperiority", 1.0R)
        Dim request = draft.Compile(0.05R).Request
        Dim prepared = SampleSizeWorkflow.Prepare(request)
        Assert.IsTrue(prepared.Success)
        Assert.AreEqual(1072178095, CInt(prepared.Data.Fields(0).Value))
        Assert.AreEqual(1072178095, CInt(prepared.Data.Fields(1).Value))
        Dim document = SharedAnalysisApplicationService.RunDocument(AnalysisIds.SampleSizeUnpairedTTest, request, New SampleSizeAnalysisOptions())
        Assert.AreEqual(0, document.Faults.Count)
        Assert.IsTrue(document.Tables.Last().Model.Values.Cast(Of Object)().OfType(Of Integer)().Contains(2144356190))
    End Sub

    <DataTestMethod>
    <DataRow(SampleSizePlanningMethod.NonInferiorityUnpairedTTest)>
    <DataRow(SampleSizePlanningMethod.EquivalenceUnpairedTTest)>
    Public Sub PublicMarginCalculatorsRefineBothSmallDesigns(method As SampleSizePlanningMethod)
        Dim draft As New SampleSizeScalarDraft(method)
        draft.SetValue("expectedDifference", 0.0R)
        draft.SetValue("marginAbsolute", 5.0R)
        draft.SetValue("sd", 1.0R)
        Dim request = draft.Compile(0.05R).Request
        Assert.IsNotNull(request)
        Dim result = SampleSizeWorkflow.Prepare(request)
        Assert.IsTrue(result.Success)
        Dim counts = result.Data.Fields.Where(Function(field) field.Kind = SampleSizeResultFieldKind.Count).ToArray()
        Assert.AreEqual(If(method = SampleSizePlanningMethod.EquivalenceUnpairedTTest, 6, 2), counts.Length)
        Assert.IsTrue(counts.All(Function(field) CInt(field.Value) = 2))
        Dim document = SharedAnalysisApplicationService.RunDocument(AnalysisIds.SampleSizeUnpairedTTest, request, New SampleSizeAnalysisOptions())
        Assert.AreEqual(0, document.Faults.Count)
    End Sub

    <TestMethod>
    Public Sub PublicUnpairedCalculatorSeparatesEstimableSingletonArmFromCapacityFailure()
        Dim draft As New SampleSizeScalarDraft(SampleSizePlanningMethod.UnpairedTTest)
        draft.SetValue("diff", 500.0R)
        draft.SetValue("sdSuperiority", 1.0R)
        draft.SetValue("kappaSuperiority", 2.0R)
        Dim prepared = SampleSizeWorkflow.Prepare(draft.Compile(0.05R).Request)
        Assert.IsTrue(prepared.Success)
        Assert.AreEqual(2, CInt(prepared.Data.Fields(0).Value))
        Assert.AreEqual(1, CInt(prepared.Data.Fields(1).Value))
        Dim document = SharedAnalysisApplicationService.RunDocument(AnalysisIds.SampleSizeUnpairedTTest, prepared.Data.Request, New SampleSizeAnalysisOptions())
        Assert.AreEqual(0, document.Faults.Count)

        draft.SetValue("diff", 0.00012R)
        draft.SetValue("kappaSuperiority", 1.0R)
        Dim tooLarge = SharedAnalysisApplicationService.RunDocument(AnalysisIds.SampleSizeUnpairedTTest, draft.Compile(0.05R).Request, New SampleSizeAnalysisOptions())
        Assert.AreEqual("planning.overflow", tooLarge.Faults.Single().Code)
        Assert.AreEqual(0, tooLarge.Tables.Count)
    End Sub

    <TestMethod>
    Public Sub CancellationAndInactiveFieldsNeverProduceAStalePreparedResult()
        Dim draft As New SampleSizeScalarDraft(SampleSizePlanningMethod.BlandAltmanLoASampleSize)
        Dim raw As New SampleSizeAnalysisInput(draft.Schema.Method, draft.Values, 0.05R, beta:=0.2R)
        Dim invalid = SampleSizeWorkflow.Prepare(raw)
        Assert.IsFalse(invalid.Success)
        Assert.IsNull(invalid.Data)
        Assert.AreEqual("planning.beta-inactive", invalid.Validation.Issues(0).Code)
        Using cancellation As New CancellationTokenSource()
            cancellation.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() SampleSizeWorkflow.Prepare(raw, cancellation.Token))
        End Using
    End Sub
End Class
