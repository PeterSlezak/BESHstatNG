Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class LmmApplicationServiceTests
    <DataTestMethod>
    <DataRow("REML", "Large-sample normal", 4.0R, 0.66666666666666663R, "WaldNormal")>
    <DataRow("ML", "Residual DF", 3.0R, 0.5R, "ResidualDF")>
    Public Sub HandFitUsesVarianceScaleAndPhysicalRows(method As String, inference As String, g As Double, r As Double, reported As String)
        Dim range = Hand()
        Dim options = Settings(method, inference, visit:=2)
        Dim prepared = LmmApplicationService.Prepare(range, options)
        Assert.IsTrue(prepared.Success, Messages(prepared.Validation))
        Dim fit = If(method = "ML", LmmApplicationService.Run(prepared.Data, options),
            LmmApplicationService.RunRangeSet(Ranges(range), options))
        Assert.AreEqual("Converged", fit.FitStatus, fit.WriteBlockReason)
        Assert.IsNull(fit.WriteBlockReason)
        Assert.AreEqual(38, fit.Input.SubjectWorksheetColumn)
        Assert.AreEqual(39, fit.Input.VisitWorksheetColumn.Value)
        Assert.AreEqual(reported, Measure(fit, "Engine inference"))
        Assert.AreEqual(reported, Measure(fit, "Reported inference"))
        Dim fixed = Table(fit, "fixed-effects")
        Assert.AreEqual(3.0R, CDbl(fixed(2, 1)), 0.00000003R)
        Assert.AreEqual(2.0R, CDbl(fixed(3, 1)), 0.00000002R)
        AssertVarianceScale(Math.Sqrt(r / 2), CDbl(fixed(3, 2)))
        If inference = "Residual DF" Then Assert.AreEqual(6.0R, CDbl(fixed(3, 3)), 0.000000000001R)
        Dim variance = Table(fit, "covariance-parameters")
        AssertVarianceScale(g, CDbl(variance(1, 2)))
        AssertVarianceScale(r, CDbl(variance(2, 2)))
        Dim marginal = Table(fit, "marginal-covariance")
        AssertVarianceScale(g + r, CDbl(marginal(1, 1)))
        AssertVarianceScale(g, CDbl(marginal(2, 1)))
        Dim obs = Table(fit, "observations")
        CollectionAssert.AreEqual({71, 72, 74, 75, 76, 77, 78, 79},
            Enumerable.Range(1, 8).Select(Function(row) CInt(obs(row, 0))).ToArray())
        Assert.AreEqual("S4", obs(1, Column(obs, "Subject")))
        Assert.AreEqual(5.0R, CDbl(obs(1, Column(obs, "Fitted marginal"))), 0.000002R)
        Assert.AreEqual(3.0R, CDbl(obs(1, Column(obs, "Residual marginal"))), 0.000002R)
        Dim shrink = g / (g + r / 2)
        AssertVarianceScale(5.0R + 2.5R * shrink, CDbl(obs(1, Column(obs, "Fitted conditional"))))
        AssertVarianceScale(3.0R - 2.5R * shrink, CDbl(obs(1, Column(obs, "Residual conditional"))))
        Dim predictions = Table(fit, "random-effects")
        Dim s1 = Enumerable.Range(1, 4).Single(Function(i) CStr(predictions(i, 0)) = "S1")
        AssertVarianceScale(-2.5R * shrink, CDbl(predictions(s1, 1)))
        Assert.AreEqual(73, CInt(Table(fit, "exclusions")(1, 0)))
        StringAssert.Contains(CStr(Table(fit, "exclusions")(1, 1)), "Subject")
    End Sub

    <TestMethod>
    Public Sub ShiftedRowsKeepEveryConditionalPredictionAndPopulationMeanSeparate()
        Dim range = MakeRange({Row(5, "S4", 4, 0), Row(5, "S2", 2, 1), Row(4, "S3", 3, 0), Row(1, "S1", 1, 0),
            Row(8, "S4", 4, 1), Row(2, "S1", 1, 1), Row(99, Nothing, 7, 0), Row(2, "S2", 2, 0),
            Row(5, "S3", 3, 1)}, "Y", "Subject", "Visit", "Time")
        range.StartRow = 180
        range.StartColumn = 7
        Dim basis = Settings(visit:=2)
        Dim model = basis.Model
        model.PredictorColumnIndices = {3}
        model.FormulaText = "'Time'"
        Dim fit = LmmApplicationService.RunRangeSet(Ranges(range), New LmmAnalysisOptions(model, 1, 2, basis.Options, basis.Report))
        Assert.AreEqual("Converged", fit.FitStatus, fit.WriteBlockReason)
        Assert.IsTrue(LmmApplicationService.ValidateArtifactReceipt(fit.Input, fit.Document))
        Dim observations = Table(fit, "observations")
        Dim subjectOrder = {"S4", "S2", "S3", "S1", "S4", "S1", "S2", "S3"}
        Dim visitLabels = {4, 2, 3, 1, 4, 1, 2, 3}
        Dim timeOrder = {0, 1, 0, 0, 1, 1, 0, 1}
        Dim outcomeOrder = {5, 5, 4, 1, 8, 2, 2, 5}
        Dim worksheetRows = {181, 182, 183, 184, 185, 186, 188, 189}
        Dim offsets As New Dictionary(Of String, Double) From {
            {"S1", -30.0R / 13}, {"S2", -6.0R / 13}, {"S3", 6.0R / 13}, {"S4", 30.0R / 13}
        }
        For i = 0 To subjectOrder.Length - 1
            Dim marginal = 3.0R + 2.0R * timeOrder(i)
            Dim conditional = marginal + offsets(subjectOrder(i))
            Assert.AreEqual(worksheetRows(i), CInt(observations(i + 1, 0)))
            Assert.AreEqual(subjectOrder(i), observations(i + 1, Column(observations, "Subject")))
            Assert.AreEqual(CDbl(visitLabels(i)), CDbl(observations(i + 1, Column(observations, "Visit"))))
            AssertVarianceScale(marginal, CDbl(observations(i + 1, Column(observations, "Fitted marginal"))))
            AssertVarianceScale(conditional, CDbl(observations(i + 1, Column(observations, "Fitted conditional"))))
            AssertVarianceScale(outcomeOrder(i) - marginal, CDbl(observations(i + 1, Column(observations, "Residual marginal"))))
            AssertVarianceScale(outcomeOrder(i) - conditional, CDbl(observations(i + 1, Column(observations, "Residual conditional"))))
        Next
        Dim predictions = Table(fit, "random-effects")
        For i = 1 To predictions.GetLength(0) - 1
            AssertVarianceScale(offsets(CStr(predictions(i, 0))), CDbl(predictions(i, 1)))
        Next
        Dim mean = Table(fit, "population-mean-0")
        Dim measures = Enumerable.Range(1, mean.GetLength(0) - 1).ToDictionary(Function(i) CStr(mean(i, 0)), Function(i) mean(i, 1))
        Assert.AreEqual(4.0R, CDbl(measures("Estimate")), 0.000002R)
        Assert.AreEqual(False, measures("Subject BLUP applied"))
        Assert.AreEqual("Available", measures("Status"))
        Dim replacement = fit.Tables.Single(Function(tableOutput) tableOutput.Id = "table-lmm-observations")
        Dim forged = replacement.Model
        forged.Values(1, 0) = forged.Values(2, 0)
        Dim document As New OutputDocument(fit.Document.Artifacts.Select(Function(artifact) If(artifact.Id = replacement.Id,
            New OutputTableArtifact(replacement.Id, forged, replacement.Caption), artifact)))
        Assert.IsFalse(LmmApplicationService.ValidateArtifactReceipt(fit.Input, document))
    End Sub

    <DataTestMethod>
    <DataRow("Satterthwaite")>
    <DataRow("Between-within DF")>
    <DataRow("Unknown")>
    Public Sub RejectsUnsupportedInferenceOnBothTypedInputs(inference As String)
        Dim range = Hand()
        Dim validOptions = Settings()
        Dim prepared = LmmApplicationService.Prepare(range, validOptions)
        Assert.IsTrue(prepared.Success, Messages(prepared.Validation))
        Dim invalid = Settings(inference:=inference)
        AssertCode(LmmApplicationService.Prepare(range, invalid).Validation, "lmm.inference")
        AssertCode(LmmApplicationService.Validate(prepared.Data, invalid), "lmm.inference")
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() LmmApplicationService.RunRangeSet(Ranges(range), invalid))
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() LmmApplicationService.Run(prepared.Data, invalid))
    End Sub

    <TestMethod>
    Public Sub IdentityAcceptsDuplicateVisitsAndJointlyOmitsWorksheetErrors()
        Dim range = MakeRange({Row(1.0R, "S1", 0), Row(2.4R, "S2", 1), Row(2.0R, "S1", 0),
            Row(0.9R, "S2", 0), Row(4.0R, "S3", 1), Row(3.0R, "S3", 0), Row(1.0R, "S3", SpreadsheetCellValue.ErrorCell("#N/A", "native-code")),
            Row(0.1R, "singleton", 2)}, "Y", "Subject", "Visit")
        Dim options = Settings(visit:=2)
        Dim prepared = LmmApplicationService.Prepare(range, options)
        Assert.IsTrue(prepared.Success, Messages(prepared.Validation))
        Assert.AreEqual(4, prepared.Data.SubjectCount)
        CollectionAssert.AreEqual({77}, prepared.Data.ExcludedRowIds.ToArray())
        CollectionAssert.AreEqual({0.0R, 1.0R, 2.0R}, prepared.Data.VisitLevels.ToArray())
        StringAssert.Contains(CStr(Table(LmmApplicationService.Run(prepared.Data, options), "exclusions")(1, 1)), "native-code")

        Dim noVisit = LmmApplicationService.Prepare(Hand(), Settings())
        Assert.IsTrue(noVisit.Success, Messages(noVisit.Validation))
        Assert.AreEqual(0, noVisit.Data.VisitLevels.Count)
    End Sub

    <TestMethod>
    Public Sub RandomSlopesAliasedResidualsAndChangedRolesCannotRun()
        Dim range = Hand()
        Dim options = Settings()
        Dim prepared = LmmApplicationService.Prepare(range, options)
        Assert.IsTrue(prepared.Success, Messages(prepared.Validation))
        Dim slopes = New LmmAnalysisOptions(options.Model, 1, Nothing, options.Options, options.Report, {"Visit"})
        AssertCode(LmmApplicationService.Validate(prepared.Data, slopes), "lmm.random-terms")
        Dim fitOptions = options.Options
        fitOptions.RandomIntercept = False
        AssertCode(LmmApplicationService.Prepare(range, New LmmAnalysisOptions(options.Model, 1, Nothing, fitOptions)).Validation,
            "lmm.random-intercept")
        For Each residual In {"Compound Symmetry", "Unstructured", "AR(1)"}
            fitOptions = options.Options
            fitOptions.ResidualStructure = residual
            Dim aliasRequest = New LmmAnalysisOptions(options.Model, 1, Nothing, fitOptions)
            AssertCode(LmmApplicationService.Prepare(range, aliasRequest).Validation, "lmm.residual-covariance")
        Next
        AssertCode(LmmApplicationService.Validate(prepared.Data, Settings(visit:=2)), "lmm.design-changed")
        Assert.ThrowsException(Of OperationCanceledException)(Sub() LmmApplicationService.Run(prepared.Data, options, New CancellationToken(True)))
    End Sub

    <TestMethod>
    Public Sub FixedInterceptCanStandAloneAndKrCoercesMlDuringValidation()
        Dim base = Settings(method:="ML", inference:="Kenward-Roger")
        Dim model = base.Model
        model.PredictorColumnIndices = Array.Empty(Of Integer)()
        model.FormulaText = "1"
        Dim prepared = LmmApplicationService.Prepare(Hand(), New LmmAnalysisOptions(model, 1, Nothing, base.Options))
        Assert.IsTrue(prepared.Success, Messages(prepared.Validation))
        Assert.AreEqual(1, prepared.Data.Model.DesignColumnCount)
        Assert.AreEqual(MixedModelFitMethod.REML, prepared.Data.EffectiveFitMethod)
        Assert.AreEqual(MixedModelFixedInferenceMethod.KenwardRoger, prepared.Data.EffectiveInference)
        Assert.IsTrue(prepared.Validation.Issues.Any(Function(issue) issue.Code = "lmm.fit-reml"))

        model.IncludeIntercept = False
        model.PredictorColumnIndices = {2}
        model.FormulaText = "'Visit'"
        Dim onlySlope = LmmApplicationService.Prepare(Hand(), New LmmAnalysisOptions(model, 1, Nothing, base.Options))
        Assert.IsTrue(onlySlope.Success, Messages(onlySlope.Validation))
        CollectionAssert.AreEqual({"Visit"}, onlySlope.Data.Model.PredictorNames.ToArray())
    End Sub

    <TestMethod>
    Public Sub FilteredReferenceAndEverySubjectUniqueAreRejected()
        Dim source = MakeRange({Row(1.0R, "S1", 0), Row(2.4R, "S2", 1), Row(2.0R, "S1", 0),
            Row(0.9R, "S2", 0), Row(4.0R, "S3", 1), Row(3.0R, "S3", 0), Row(Nothing, "S3", 2)},
            "Y", "Subject", "Visit")
        Dim options = Settings()
        Dim model = options.Model
        model.FormulaText = "factor('Visit', ref=2)"
        model.CategoricalColumnIndices = {2}
        AssertCode(LmmApplicationService.Prepare(source, New LmmAnalysisOptions(model, 1, Nothing, options.Options)).Validation,
            "lmm.reference-unavailable")
        Dim unique = MakeRange({Row(1.0R, "S1", 0), Row(2.4R, "S2", 1), Row(2.0R, "S3", 0),
            Row(0.9R, "S4", 0), Row(4.0R, "S5", 1), Row(3.0R, "S6", 0)}, "Y", "Subject", "Visit")
        AssertCode(LmmApplicationService.Prepare(unique, options).Validation, "lmm.repeated-support")
    End Sub

    <TestMethod>
    Public Sub RemlRejectsFixedDesignThatExhaustsRandomInterceptInformation()
        Dim source = MakeRange({Row(1.0R, "S1", 0), Row(2.4R, "S2", 1), Row(2.0R, "S1", 0),
            Row(0.9R, "S2", 1), Row(4.0R, "S3", 2), Row(3.0R, "S3", 2)}, "Y", "Subject", "Group")
        Dim options = Settings()
        Dim model = options.Model
        model.FormulaText = "factor('Group', ref=0)"
        model.CategoricalColumnIndices = {2}
        AssertCode(LmmApplicationService.Prepare(source, New LmmAnalysisOptions(model, 1, Nothing, options.Options)).Validation,
            "lmm.covariance-information")
    End Sub

    <TestMethod>
    Public Sub StopsAtIterationLimitWithoutPresentingFallbackOrProvisionalInference()
        Dim options = Settings(inference:="Kenward-Roger")
        Dim control = options.Options
        control.MaximumIterations = 1
        control.Epsilon = 0.000000000001R
        Dim fit = LmmApplicationService.RunRangeSet(Ranges(Hand()),
            New LmmAnalysisOptions(options.Model, 1, Nothing, control, options.Report))
        Assert.AreEqual("IterationLimit", fit.FitStatus)
        Assert.IsNotNull(fit.WriteBlockReason)
        Assert.IsFalse(fit.Tables.Any(Function(tableOutput) tableOutput.Id = "table-lmm-fixed-effects"))
        Assert.IsTrue(fit.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(item) item.Code = LmmAnalysisResult.UnsafeWriteCode))
        Assert.AreEqual("Unavailable", Measure(fit, "Reported inference"))
    End Sub

    <DataTestMethod>
    <DataRow("REML", 37.0R / 6, 4.0R / 3, 7.0R / 12, 4)>
    <DataRow("ML", 4.5R, 1.0R, 0.25R, 6)>
    Public Sub CorrelatedSlopeFitUsesBothDesignColumns(method As String, g00 As Double, g01 As Double, g11 As Double, k As Integer)
        Dim source = SlopeControl()
        Dim options = SlopeSettings(method, "Random Intercept + Slope")
        Dim prepared = LmmApplicationService.Prepare(source, options)
        Assert.IsTrue(prepared.Success, Messages(prepared.Validation))
        Dim fit = If(method = "ML", LmmApplicationService.Run(prepared.Data, options),
            LmmApplicationService.RunRangeSet(Ranges(source), options))
        Assert.AreEqual("Converged", fit.FitStatus, fit.WriteBlockReason)
        Assert.IsTrue(LmmApplicationService.ValidateArtifactReceipt(fit.Input, fit.Document))
        CollectionAssert.AreEqual({"(Intercept)", "X"}, fit.Input.RandomNames.ToArray())
        Dim g = Table(fit, "random-covariance")
        AssertVarianceScale(g00, CDbl(g(1, 1)))
        AssertVarianceScale(g01, CDbl(g(1, 2)))
        AssertVarianceScale(g11, CDbl(g(2, 2)))
        Dim parameters = Table(fit, "covariance-parameters")
        AssertVarianceScale(1.5R, CDbl(parameters(4, 2)))
        Assert.AreEqual(k, CInt(Measure(fit, "Information criterion k")))
        Assert.AreEqual(12, CInt(Measure(fit, "Information criterion n")))
        Assert.AreEqual(If(method = "REML", -22.91261660687423R, -24.194300275368292R), CDbl(Measure(fit, "Log likelihood")), 0.00005R)
        Assert.AreEqual(If(method = "REML", 53.82523321374846R, 60.388600550736584R), CDbl(Measure(fit, "AIC")), 0.0001R)
        Assert.AreEqual(If(method = "REML", 55.76485981290046R, 63.29804044946459R), CDbl(Measure(fit, "BIC")), 0.0001R)
        Dim blups = Table(fit, "random-effects")
        Dim obs = Table(fit, "observations")
        Dim xColumn = Column(obs, "Z: X")
        Dim marginalColumn = Column(obs, "Fitted marginal")
        Dim conditionalColumn = Column(obs, "Fitted conditional")
        For rowIndex = 1 To 12
            Dim group = (rowIndex - 1) \ 3 + 1
            Dim x = CDbl(obs(rowIndex, xColumn))
            Dim marginal = CDbl(obs(rowIndex, marginalColumn))
            Assert.AreEqual(70 + rowIndex, CInt(obs(rowIndex, 0)))
            AssertVarianceScale(10 + 2 * x, marginal)
            AssertVarianceScale(marginal + CDbl(blups(group, 1)) + x * CDbl(blups(group, 2)), CDbl(obs(rowIndex, conditionalColumn)))
        Next
        If method = "REML" Then AssertVarianceScale(1.0R / 3, CDbl(Table(fit, "fixed-covariance")(2, 2)))
    End Sub

    <TestMethod>
    Public Sub CompletedComparisonRequiresMatchingLikelihoodAndRetainedAxes()
        Dim source = SlopeControl()
        Dim ri = LmmApplicationService.RunRange(source, SlopeSettings("REML", "Random Intercept"))
        Dim slope = LmmApplicationService.RunRange(source, SlopeSettings("REML", "Random Intercept + Slope"))
        Dim riSummary = LmmApplicationService.CaptureComparisonSummary(ri.Input, ri.Document)
        Dim slopeSummary = LmmApplicationService.CaptureComparisonSummary(slope.Input, slope.Document)
        Dim comparison = LmmApplicationService.Compare(slopeSummary, riSummary)
        Assert.IsTrue(comparison.Eligible, comparison.Reason)
        Dim cells = comparison.Table.Model.Values
        Dim aicRow = Enumerable.Range(1, cells.GetLength(0) - 1).Single(Function(row) CStr(cells(row, 0)) = "AIC")
        Assert.AreEqual(CDbl(Measure(slope, "AIC")) - CDbl(Measure(ri, "AIC")), CDbl(cells(aicRow, 3)), 0.00000001R)
        Assert.AreEqual(3.0428872736056R, CDbl(cells(aicRow, 3)), 0.0001R)

        Dim ml = LmmApplicationService.RunRange(source, SlopeSettings("ML", "Random Intercept + Slope"))
        Assert.AreEqual("likelihood", LmmApplicationService.Compare(ml.Input, ml.Document, ri.Input, ri.Document).Code)
        Dim options = SlopeSettings("REML", "Random Intercept")
        Dim interceptOnly = options.Model
        interceptOnly.PredictorColumnIndices = Array.Empty(Of Integer)()
        interceptOnly.FormulaText = "1"
        Dim changedFixedFit = LmmApplicationService.RunRange(source, New LmmAnalysisOptions(interceptOnly, 1, Nothing, options.Options, options.Report))
        Dim changedFixed = LmmApplicationService.Compare(changedFixedFit.Input, changedFixedFit.Document, ri.Input, ri.Document)
        Assert.AreEqual("fixed-design", changedFixed.Code, changedFixed.Reason)
        Assert.IsNull(changedFixed.Table.Model.Values(aicRow, 3))

        source.Rows(1)(3) = SpreadsheetCellValue.BlankCell()
        Dim omitted = LmmApplicationService.RunRange(source, SlopeSettings("REML", "Variance Components (VC/Diag)", "'Extra'"))
        Assert.AreEqual("sample", LmmApplicationService.Compare(omitted.Input, omitted.Document, ri.Input, ri.Document).Code)
        Assert.AreEqual(71, omitted.Input.ExcludedRowIds.Single())
        StringAssert.Contains(CStr(Table(omitted, "exclusions")(1, 1)), "Extra")
        Assert.IsNull(LmmApplicationService.CaptureComparisonSummary(slope.Input, ri.Document))
    End Sub

    <TestMethod>
    Public Sub ComparisonAcceptsVerifiedSourcePinAndRefusesForgedVariance()
        Dim source = SlopeControl()
        source.WorkbookId = String.Empty
        Dim ri = LmmApplicationService.RunRange(source, SlopeSettings("REML", "Random Intercept"))
        Dim slope = LmmApplicationService.RunRange(source, SlopeSettings("REML", "Random Intercept + Slope"))
        Assert.AreEqual("source", LmmApplicationService.Compare(slope.Input, slope.Document, ri.Input, ri.Document).Code)
        Dim current = LmmApplicationService.CaptureComparisonSummary(slope.Input, slope.Document, "source-pin-1")
        Dim comparator = LmmApplicationService.CaptureComparisonSummary(ri.Input, ri.Document, "source-pin-1")
        Dim paired = LmmApplicationService.Compare(current, comparator)
        Assert.IsTrue(paired.Eligible, paired.Reason)
        comparator = LmmApplicationService.CaptureComparisonSummary(ri.Input, ri.Document, "source-pin-2")
        Assert.AreEqual("source", LmmApplicationService.Compare(current, comparator).Code)
        Dim variance = slope.Tables.Single(Function(tableOutput) tableOutput.Id = "table-lmm-covariance-parameters")
        Dim forged = variance.Model
        forged.Values(1, 2) = 10.1R
        Dim forgedDocument As New OutputDocument(slope.Document.Artifacts.Select(Function(artifact) If(artifact.Id = variance.Id,
            New OutputTableArtifact(variance.Id, forged, variance.Caption), artifact)))
        Assert.IsNull(LmmApplicationService.CaptureComparisonSummary(slope.Input, forgedDocument, "source-pin-1"))
    End Sub

    <TestMethod>
    Public Sub ValidatesNativePromotionAndDistinctExpandedRandomColumns()
        Dim range = SlopeControl()
        Dim unresolved = SlopeSettings("REML", "Random Intercept", "'X'")
        AssertCode(LmmApplicationService.Prepare(range, unresolved).Validation, "lmm.random-covariance")
        Dim correlated = SlopeSettings("REML", "Random Intercept + Slope")
        Dim ai = correlated.Options
        ai.Optimizer = "AI/Fisher scoring (default)"
        AssertCode(LmmApplicationService.Prepare(range,
            New LmmAnalysisOptions(correlated.Model, 1, Nothing, ai, correlated.Report, correlated.RandomTerms)).Validation,
            "lmm.optimizer-slope-reml")
        Dim settings = SlopeSettings("REML", "Variance Components (VC/Diag)", "'Extra'")
        Dim slopeOnly = settings.Options
        slopeOnly.RandomIntercept = False
        Dim prepared = LmmApplicationService.Prepare(range, New LmmAnalysisOptions(settings.Model, 1, Nothing, slopeOnly, settings.Report, settings.RandomTerms))
        Assert.IsTrue(prepared.Success, Messages(prepared.Validation))
        CollectionAssert.AreEqual({"Extra"}, prepared.Data.RandomNames.ToArray())

        Dim repeated = SlopeSettings("REML", "Variance Components (VC/Diag)", "'X'", "'X'")
        Assert.IsFalse(LmmApplicationService.Prepare(range, repeated).Success)
    End Sub

    <TestMethod>
    Public Sub DistinctColumnsWithAliasedVarianceComponentsAreRefused()
        Dim range = SlopeControl()
        For rowIndex = 1 To 12
            range.Rows(rowIndex)(3) = SpreadsheetCellValue.NumberCell(If(((rowIndex - 1) \ 3) Mod 2 = 0, 1.0R, -1.0R))
        Next
        Dim options = SlopeSettings("REML", "Variance Components (VC/Diag)", "'Extra'")
        AssertCode(LmmApplicationService.Prepare(range, options).Validation, "lmm.random-variance-alias")
    End Sub

    <TestMethod>
    Public Sub ExpandedKenwardRogerKeepsDescriptiveRemlAndHoldsWrite()
        Dim base = SlopeSettings("ML", "Unstructured Random Effects", "'X'")
        Dim fitting = base.Options
        fitting.Inference = "Kenward-Roger"
        Dim options = New LmmAnalysisOptions(base.Model, 1, Nothing, fitting, base.Report, base.RandomTerms)
        Dim input = LmmApplicationService.Prepare(SlopeControl(), options)
        Assert.IsTrue(input.Success, Messages(input.Validation))
        Assert.AreEqual(MixedModelFitMethod.REML, input.Data.EffectiveFitMethod)
        Assert.IsFalse(input.Data.KenwardRogerQualified)
        Assert.IsTrue(input.Validation.Issues.Any(Function(issue) issue.Code = "lmm.kr-qualification"))
        Dim fit = LmmApplicationService.Run(input.Data, options)
        Assert.AreEqual("InferenceUnavailable", fit.FitStatus, fit.WriteBlockReason)
        Assert.AreEqual("Unavailable", Measure(fit, "Reported inference"))
        Assert.AreEqual(10.0R, CDbl(Table(fit, "fixed-estimates")(1, 1)), 0.00005R)
        Assert.IsTrue(fit.Tables.Any(Function(tableOutput) tableOutput.Id = "table-lmm-fixed-covariance"))
        Assert.IsFalse(fit.Tables.Any(Function(tableOutput) tableOutput.Id.StartsWith("table-lmm-kr-", StringComparison.Ordinal) OrElse
            tableOutput.Id = "table-lmm-fixed-effects"))
        Dim performance = Table(fit, "performance")
        Dim workspaceTime As Object = Nothing
        For rowIndex = 0 To performance.GetLength(0) - 1
            If Object.Equals(performance(rowIndex, 0), "KR workspace build time ms") Then
                workspaceTime = performance(rowIndex, 1)
                Exit For
            End If
        Next
        Assert.AreEqual("Not recorded", TryCast(workspaceTime, String))
        Assert.IsTrue(fit.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(item) item.Code = LmmAnalysisResult.UnsafeWriteCode))
    End Sub

    Private Shared Function SlopeControl() As SpreadsheetRangeData
        Dim y = {6.5R, 6.0R, 8.5R, 5.5R, 10.0R, 11.5R, 10.5R, 10.0R, 12.5R, 9.5R, 14.0R, 15.5R}
        Return MakeRange(y.Select(Function(value, i) Row(value, "S" & ((i \ 3) + 1).ToString(), i Mod 3 - 1, i Mod 3 - 1)).ToArray(),
            "Y", "Subject", "X", "Extra")
    End Function

    Private Shared Function SlopeSettings(method As String, covariance As String, ParamArray randomTerms As String()) As LmmAnalysisOptions
        Dim defaults = Settings(method)
        Dim model = defaults.Model
        model.FormulaText = "'X'"
        Dim fit = defaults.Options
        fit.RandomStructure = covariance
        If method = "REML" AndAlso covariance = "Random Intercept + Slope" Then fit.Optimizer = "Projected BFGS (analytic gradient)"
        Dim report = defaults.Report
        report.RandomCovariance = True
        If covariance = "Random Intercept + Slope" AndAlso randomTerms.Length = 0 Then randomTerms = {"'X'"}
        Return New LmmAnalysisOptions(model, 1, Nothing, fit, report, randomTerms)
    End Function

    Private Shared Sub AssertVarianceScale(expected As Double, actual As Double)
        ' Frozen independent likelihood/prediction tolerances for the interior hand controls.
        Assert.AreEqual(expected, actual, Math.Max(0.00005R, Math.Abs(expected) * 0.0005R))
    End Sub

    Private Shared Function Settings(Optional method As String = "REML", Optional inference As String = "Large-sample normal",
                                     Optional visit As Integer? = Nothing) As LmmAnalysisOptions
        Dim model As New SpreadsheetModelParseOptions With {.ResponseColumnIndex = 0, .PredictorColumnIndices = {2},
            .FormulaText = "'Visit'", .Header = SpreadsheetHeaderMode.Required, .Missing = SpreadsheetIncompleteObservationPolicy.Skip}
        Dim options = MixedModelWorkflowOptions.Defaults(MixedModelWorkflowKind.LMM)
        options.FitMethod = method
        options.Inference = inference
        Dim report = LmmAnalysisOptions.Defaults().Report
        report.RandomEffects = True
        report.ResidualCovariance = True
        Return New LmmAnalysisOptions(model, 1, visit, options, report)
    End Function

    Private Shared Function Hand() As SpreadsheetRangeData
        Return MakeRange({Row(8, "S4", 1), Row(1, "S1", 0), Row(99, Nothing, 0), Row(2, "S2", 0),
            Row(5, "S3", 1), Row(5, "S4", 0), Row(2, "S1", 1), Row(5, "S2", 1), Row(4, "S3", 0)}, "Y", "Subject", "Visit")
    End Function

    Private Shared Function Ranges(range As SpreadsheetRangeData) As SpreadsheetRangeSetData
        Return New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {range}}
    End Function

    Private Shared Function Table(fit As LmmAnalysisResult, id As String) As Object(,)
        Return fit.Tables.Single(Function(tableOutput) tableOutput.Id = "table-lmm-" & id).Model.Values
    End Function

    Private Shared Function Column(values As Object(,), label As String) As Integer
        Return Enumerable.Range(0, values.GetLength(1)).Single(Function(i) CStr(values(0, i)) = label)
    End Function

    Private Shared Function Measure(fit As LmmAnalysisResult, label As String) As Object
        Dim values = Table(fit, "fit")
        Return values(Enumerable.Range(1, values.GetLength(0) - 1).Single(Function(i) CStr(values(i, 0)) = label), 1)
    End Function

    Private Shared Function Messages(validation As SpreadsheetValidationReport) As String
        Return String.Join(" | ", validation.Issues.Select(Function(issue) issue.Code & " " & issue.Message))
    End Function

    Private Shared Sub AssertCode(validation As SpreadsheetValidationReport, code As String)
        Assert.IsFalse(validation.IsValid)
        Assert.IsTrue(validation.Issues.Any(Function(issue) issue.Code = code), Messages(validation))
    End Sub

    Private Shared Function Row(ParamArray values As Object()) As Object()
        Return values
    End Function

    Private Shared Function MakeRange(rows As Object()(), ParamArray headers As String()) As SpreadsheetRangeData
        Dim source As New SpreadsheetRangeData With {.StartRow = 70, .StartColumn = 37, .RowCount = rows.Length + 1,
            .ColumnCount = headers.Length, .WorkbookId = "workbook", .WorksheetId = "worksheet"}
        source.Rows.Add(headers.Select(Function(name) SpreadsheetCellValue.TextCell(name)).ToList())
        For Each raw In rows
            Dim cells As New List(Of SpreadsheetCellValue)
            For Each value In raw
                If value Is Nothing Then
                    cells.Add(SpreadsheetCellValue.BlankCell())
                ElseIf TypeOf value Is SpreadsheetCellValue Then
                    cells.Add(DirectCast(value, SpreadsheetCellValue))
                ElseIf TypeOf value Is String Then
                    cells.Add(SpreadsheetCellValue.TextCell(CStr(value)))
                Else
                    cells.Add(SpreadsheetCellValue.NumberCell(CDbl(value)))
                End If
            Next
            source.Rows.Add(cells)
        Next
        Return source
    End Function
End Class
