Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports DiscriminantAnalysisMethod = BESHStatNG.Core.Multivariate.DiscriminantAnalysisMethod
Imports DiscriminantValidationMode = BESHStatNG.Core.Multivariate.DiscriminantValidationMode
Imports FactorAnalysisExtractionMethod = BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod
Imports FactorAnalysisScoreMethod = BESHStatNG.Core.Multivariate.FactorAnalysisScoreMethod

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text.Json
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

''' <summary>Typed handlers, input/option checks, legacy compatibility and frozen reference parity.</summary>
<TestClass>
Public Class AnalysisHandlerRegistryTests

    Private NotInheritable Class UnsupportedInput
        Inherits SpreadsheetAnalysisInput
    End Class

    <TestMethod>
    Public Sub Registry_CoversEveryImplementedDescriptorAndBothInputShapes()
        AnalysisHandlerRegistry.ValidateRegistrations(AnalysisCatalog.All, AnalysisHandlerRegistry.All)
        Assert.AreEqual(132, AnalysisHandlerRegistry.All.Count)
        Assert.AreEqual(4, AnalysisHandlerRegistry.All.Where(Function(h) h.AnalysisId = AnalysisIds.OneWayAnova OrElse h.AnalysisId = AnalysisIds.KruskalWallis).Count())
        CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)}, AnalysisHandlerRegistry.All.Where(Function(h) h.AnalysisId = AnalysisIds.DescriptiveStatistics).Select(Function(h) h.InputType).ToArray())
        Assert.AreEqual(72, AnalysisCatalog.All.Count)
        CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetPairedRangeInput), GetType(SpreadsheetPairedNumericInput)},
            AnalysisHandlerRegistry.All.Where(Function(h) h.AnalysisId = AnalysisIds.PairedTTest).Select(Function(h) h.InputType).ToArray())
        CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetPairedRangeInput), GetType(SpreadsheetPairedNumericInput)},
            AnalysisHandlerRegistry.All.Where(Function(h) h.AnalysisId = AnalysisIds.SpearmanRankCorrelation).Select(Function(h) h.InputType).ToArray())
        For Each descriptor As IAnalysisDescriptor In AnalysisCatalog.All
            Dim matches As IAnalysisHandler() = AnalysisHandlerRegistry.All.
                Where(Function(h) String.Equals(h.AnalysisId, descriptor.Id, StringComparison.Ordinal)).ToArray()
            Assert.AreEqual(If(descriptor.Id.StartsWith("multivariate.", StringComparison.Ordinal) OrElse descriptor.Id = AnalysisIds.Ancova OrElse
                descriptor.Id = AnalysisIds.ControlCharts OrElse descriptor.Id = AnalysisIds.MultivariateControlCharts OrElse
                descriptor.Id = AnalysisIds.PropensityScoreMatching, 1, 2),
                            matches.Length, descriptor.Id)
            For Each h As IAnalysisHandler In matches
                Assert.AreEqual(descriptor.OptionsType, h.OptionsType)
                Assert.IsTrue(descriptor.InputTypes.Contains(h.InputType))
            Next
        Next
        Assert.IsInstanceOfType(AnalysisHandlerRegistry.All(0),
                                GetType(TypedAnalysisHandler(Of SpreadsheetRangeData, OneWayAnovaAnalysisOptions, OneWayAnovaApplicationResult)))
        Assert.IsInstanceOfType(AnalysisHandlerRegistry.All(3),
                                GetType(TypedAnalysisHandler(Of GroupedNumericData, KruskalWallisAnalysisOptions, KruskalWallisApplicationResult)))
        Assert.ThrowsException(Of NotSupportedException)(
            Sub() DirectCast(AnalysisHandlerRegistry.All, IList(Of IAnalysisHandler)).Clear())
    End Sub

    <TestMethod>
    Public Sub StableIdAndLegacyEnum_ProduceIdenticalResultsForFiveGoldenFixtures()
        For Each fixtureName As String In New String() {
            "anova-base", "anova-welch-tukey", "anova-all-posthoc", "kw-base", "kw-dunn"
        }
            Dim path As String = System.IO.Path.Combine(AppContext.BaseDirectory, "TestData", "Stage304", fixtureName & ".json")
            Using doc As JsonDocument = JsonDocument.Parse(File.ReadAllText(path))
                Dim fixture As JsonElement = doc.RootElement
                Dim id As String = fixture.GetProperty("analysisIdProposed").GetString()
                Dim kind As SpreadsheetAnalysisKind = CType(fixture.GetProperty("legacyEnumValue").GetInt32(), SpreadsheetAnalysisKind)
                Dim input As GroupedNumericData = ParseGroups(fixture.GetProperty("groups"))
                Dim options As SpreadsheetAnalysisOptions = ParseOptions(kind, fixture.GetProperty("options"))

                Dim oldResult As SpreadsheetAnalysisResult = SharedAnalysisApplicationService.Run(
                    New SpreadsheetAnalysisRequest(kind, input, options))
                Dim newResult As SpreadsheetAnalysisResult = SharedAnalysisApplicationService.Run(id, input, options)
                CompareResults(oldResult, newResult, fixtureName)
                Assert.AreEqual(kind, newResult.AnalysisKind)
            End Using
        Next
    End Sub

    <TestMethod>
    Public Sub Registry_SupportsBothInputShapesForEachAnalysis()
        Dim range As SpreadsheetRangeData = BuildRange()
        Dim grouped As GroupedNumericData = GroupedNumericRangeParser.Parse(range)
        For Each descriptor As IAnalysisDescriptor In AnalysisCatalog.All
            Dim options As SpreadsheetAnalysisOptions = descriptor.CreateDefaultOptions()
            If descriptor.Id.StartsWith("multivariate.", StringComparison.Ordinal) OrElse descriptor.Id = AnalysisIds.Ancova Then
                Dim matrix = If(descriptor.Id = AnalysisIds.Ancova, AncovaTests.ControlTwo(0), MultivariateFixture(descriptor.Id, registryFixture:=True))
                If descriptor.Id = AnalysisIds.Ancova Then options = New AncovaOptions(2, 0, {1})
                If descriptor.Id = AnalysisIds.DiscriminantAnalysis Then
                    options = New DiscriminantInputAnalysisOptions With {.GroupingColumnIndex = 0, .PredictorColumnIndices = {1, 2}}
                End If
                If descriptor.Id = AnalysisIds.KMeans Then DirectCast(options, ClusteringAnalysisOptions).Seed = 17
                Dim fromId = SharedAnalysisApplicationService.Run(descriptor.Id, matrix, options)
                Dim fromKind = SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(descriptor.LegacyKind.Value, matrix, options))
                Assert.IsTrue(fromId.Tables.Count > 0)
                If descriptor.Id = AnalysisIds.FactorAnalysis Then
                    Dim factor = DirectCast(fromId.Detail, FactorAnalysisResult)
                    Assert.AreEqual(FactorAnalysisExtractionMethod.PrincipalAxis, factor.Projection.Request.Options.Extraction)
                    Assert.AreEqual(2, factor.Fit.NumberOfFactors)
                End If
                CompareResults(fromKind, fromId, descriptor.Id)
                Continue For
            End If
            If TypeOf options Is LmmAnalysisOptions Then
                Dim source = LmmRanges()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, source, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitLmm(source, DirectCast(options, LmmAnalysisOptions)), options), descriptor.Id)
                Continue For
            End If
            If TypeOf options Is MmrmAnalysisOptions Then
                Dim source = MmrmRanges()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, source, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitMmrm(source, DirectCast(options, MmrmAnalysisOptions)), options), descriptor.Id)
                Continue For
            End If
            If TypeOf options Is CoxAnalysisOptions Then
                Dim source = CoxRanges()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, source, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitCox(source, DirectCast(options, CoxAnalysisOptions)), options), descriptor.Id)
                Continue For
            End If
            If TypeOf options Is CompetingRiskWorksheetOptions Then
                Dim source = CoxRanges()
                source.Ranges(0).WorkbookName = "Synthetic"
                Dim censor As New CompetingRiskStatusDefinition(SpreadsheetCellValue.NumberCell(0), "Censored")
                Dim target As New CompetingRiskStatusDefinition(SpreadsheetCellValue.NumberCell(1), "Target")
                Dim first As New CompetingRiskAnalysisOptions(New CompetingRiskStatusMap(censor, {target}), 0, 1)
                Dim prepared As SpreadsheetAnalysisInput
                If descriptor.Id = AnalysisIds.FineGray Then
                    Dim model As New FineGrayInputOptions(first, SpreadsheetCellValue.NumberCell(1), {2})
                    prepared = FineGrayPreparation.Prepare(source, model).Data
                    options = New CompetingRiskWorksheetOptions(model)
                Else
                    prepared = CompetingRiskPreparation.Prepare(source, first).Data
                    options = New CompetingRiskWorksheetOptions(first)
                End If
                Assert.IsNotNull(prepared)
                Dim ranged = SharedAnalysisApplicationService.Run(descriptor.Id, source, options)
                Dim admitted = SharedAnalysisApplicationService.Run(descriptor.Id, prepared, options)
                Assert.AreEqual(AnalysisDocumentStatus.Succeeded, ranged.Document.Status)
                Assert.AreEqual(PortableOutputCodec.WriteDocument(OutputDocument.FromResult(ranged)),
                    PortableOutputCodec.WriteDocument(OutputDocument.FromResult(admitted)))
                Continue For
            End If
            If TypeOf options Is SurvivalAnalysisOptions Then
                Dim source = SurvivalRanges()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, source, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitSurvival(DirectCast(options, SurvivalAnalysisOptions)), options), descriptor.Id)
                Continue For
            End If
            If descriptor.InputTypes.Contains(GetType(SpreadsheetPairedRangeInput)) Then
                Dim pairRanges = PairedRanges(range)
                Dim fromPairedRange = SharedAnalysisApplicationService.Run(descriptor.Id, pairRanges, options)
                Dim fromPairs = SharedAnalysisApplicationService.Run(descriptor.Id, AdmitPairs(pairRanges, options), options)
                CompareResults(fromPairedRange, fromPairs, descriptor.Id)
                Continue For
            End If
            If descriptor.InputTypes.Contains(GetType(BlockedSubjectPreparation)) Then
                Dim blockRange = If(descriptor.Id = AnalysisIds.CochranQ, BinaryRange(), range)
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, blockRange, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitBlocks(blockRange), options), descriptor.Id)
                Continue For
            End If
            If descriptor.Id = AnalysisIds.Gee Then
                Dim rangeGee = GeeRange()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, rangeGee, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitGee(rangeGee), options), descriptor.Id)
                Continue For
            End If
            If TypeOf options Is CategoricalLogitOptions Then
                Dim categoricalRange = CategoricalLogitRange()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, categoricalRange, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitCategoricalLogit(categoricalRange, options), options), descriptor.Id)
                Continue For
            End If
            If descriptor.Id = AnalysisIds.PoissonLog Then
                Dim poissonRange = LinearModelRange()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, poissonRange, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitPoissonLog(poissonRange), options), descriptor.Id)
                Continue For
            End If
            If descriptor.Id = AnalysisIds.GaussianIdentity Then
                Dim gaussianRange = LinearModelRange()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, gaussianRange, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitGaussianIdentity(gaussianRange), options), descriptor.Id)
                Continue For
            End If
            If descriptor.Id = AnalysisIds.NegativeBinomial2 Then
                Dim source = NegativeBinomial2Range()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, source, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitNegativeBinomial2(source), options), descriptor.Id)
                Continue For
            End If
            If descriptor.Id = AnalysisIds.BinomialGlm Then
                Dim source = BinomialRange()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, source, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitBinomial(source), options), descriptor.Id)
                Continue For
            End If
            If descriptor.Id = AnalysisIds.GammaGlm Then
                Dim source = GammaRange()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, source, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitGamma(source), options), descriptor.Id)
                Continue For
            End If
            If descriptor.Id = AnalysisIds.ZeroInflatedPoisson Then
                Dim source = ZipRange()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, source, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitZip(source), options), descriptor.Id)
                Continue For
            End If
            If descriptor.Id = AnalysisIds.LinearModel Then
                Dim lmRange = LinearModelRange()
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, lmRange, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, AdmitLinearModel(lmRange), options), descriptor.Id)
                Continue For
            End If
            If descriptor.Id.StartsWith("sample-size.", StringComparison.Ordinal) Then
                Dim shapes = SampleSizeShapes(descriptor.Id)
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, shapes.Item1, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, shapes.Item2, options), descriptor.Id)
                Continue For
            End If
            If descriptor.Id.StartsWith("agreement.", StringComparison.Ordinal) Then
                Dim agreement = AgreementShapes(descriptor.Id)
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, agreement.Item1, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, agreement.Item2, options), descriptor.Id)
                Continue For
            End If
            If descriptor.Id.StartsWith("contingency.", StringComparison.Ordinal) Then
                Dim shapes = CategoricalShapes(descriptor.Id)
                CompareResults(SharedAnalysisApplicationService.Run(descriptor.Id, shapes.Item1, options),
                    SharedAnalysisApplicationService.Run(descriptor.Id, shapes.Item2, options), descriptor.Id)
                Continue For
            End If
            Dim needsTwoGroups = descriptor.Id = AnalysisIds.UnpairedTTest OrElse
                descriptor.Id = AnalysisIds.MannWhitney OrElse descriptor.Id = AnalysisIds.RocCurve
            Dim admittedRange = If(needsTwoGroups, IndependentRange(range), range)
            Dim admittedGroups = If(needsTwoGroups, GroupedNumericRangeParser.Parse(admittedRange), grouped)
            If descriptor.Id = AnalysisIds.UnivariateOutliers OrElse descriptor.Id = AnalysisIds.HomogeneityOfVariance OrElse descriptor.Id = AnalysisIds.Symmetry Then
                Dim parsed = ConfigurableGroupedNumericParser.Parse(admittedRange,
                    New SpreadsheetGroupedParseOptions With {.PreserveTypedCategoryIdentity = True})
                Assert.IsTrue(parsed.Success)
                admittedGroups = New SourcedGroupedNumericData(parsed.Data.GroupNames, parsed.Data.Groups, parsed.ObservationSources)
            End If
            Dim fromRange As SpreadsheetAnalysisResult = SharedAnalysisApplicationService.Run(descriptor.Id, admittedRange, options)
            Dim fromGrouped As SpreadsheetAnalysisResult = SharedAnalysisApplicationService.Run(descriptor.Id, admittedGroups, options)
            CompareResults(fromRange, fromGrouped, descriptor.Id)
        Next
    End Sub

    <DataTestMethod, DataRow(AnalysisIds.FactorAnalysis), DataRow(AnalysisIds.DiscriminantAnalysis)>
    Public Sub Registry_MultivariateDefaultsMatchStableIdAndLegacyKind(analysisId As String)
        Dim descriptor = AnalysisCatalog.GetById(analysisId)
        Dim kind = descriptor.LegacyKind.Value
        Dim input = MultivariateFixture(analysisId)
        Dim defaults = descriptor.CreateDefaultOptions()
        Dim stableDefault = SharedAnalysisApplicationService.Run(analysisId, input, defaults)
        Dim isFactor = analysisId = AnalysisIds.FactorAnalysis
        Assert.AreEqual(If(isFactor, 21, 18), stableDefault.Tables.Count)
        If isFactor Then
            Dim factor = DirectCast(stableDefault.Detail, FactorAnalysisResult)
            Assert.AreEqual(2, factor.Fit.NumberOfFactors)
            CollectionAssert.AreEqual(Enumerable.Range(2, 16).ToArray(), factor.Input.RetainedRows.ToArray())
        Else
            Dim discriminant = DirectCast(stableDefault.Detail, DiscriminantAnalysisResult)
            Assert.AreEqual(DiscriminantAnalysisMethod.Linear, discriminant.Projection.Request.Options.Method)
            Assert.IsFalse(discriminant.Projection.EffectiveValidationSeed.HasValue)
            CollectionAssert.AreEqual(Enumerable.Range(2, 6).ToArray(), discriminant.Input.RetainedRows.ToArray())
            Assert.IsTrue(stableDefault.Document.Warnings.Any(Function(w) w.Code.EndsWith("canonical-regularized", StringComparison.Ordinal)))
        End If

        CompareMultivariateResults(stableDefault, SharedAnalysisApplicationService.Run(analysisId, input), "stable ID, omitted")
        CompareMultivariateResults(stableDefault, SharedAnalysisApplicationService.Run(analysisId, input, Nothing), "stable ID, null")
        CompareMultivariateResults(stableDefault, SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest With {
                                    .AnalysisKind = kind, .Input = input}), "legacy kind, omitted")
        CompareMultivariateResults(stableDefault, SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, input, Nothing)),
                                   "legacy kind, null")
        CompareMultivariateResults(stableDefault, SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, input, defaults)),
                                   "legacy kind, explicit defaults")

        Dim nondefault = descriptor.CreateDefaultOptions()
        If isFactor Then
            Dim factorOptions = DirectCast(nondefault, FactorInputAnalysisOptions)
            factorOptions.Model.Extraction = FactorAnalysisExtractionMethod.PrincipalComponents
            factorOptions.Model.RetentionValue = 1
            factorOptions.Model.Scores = FactorAnalysisScoreMethod.None
            factorOptions.RequestedRows = 19
        Else
            Dim discriminantOptions = DirectCast(nondefault, DiscriminantInputAnalysisOptions)
            discriminantOptions.Model.Method = DiscriminantAnalysisMethod.Quadratic
        End If
        Dim stableCustom = SharedAnalysisApplicationService.Run(analysisId, input, nondefault)
        If isFactor Then
            Dim factor = DirectCast(stableCustom.Detail, FactorAnalysisResult)
            Assert.AreEqual(1, factor.Fit.NumberOfFactors)
            Assert.AreEqual(FactorAnalysisExtractionMethod.PrincipalComponents, factor.Projection.Request.Options.Extraction)
            Assert.IsNull(factor.Fit.Scores)
            Assert.IsTrue(stableCustom.Document.Warnings.Any(Function(w) w.Code.EndsWith("input-truncated", StringComparison.Ordinal)))
        Else
            Dim discriminant = DirectCast(stableCustom.Detail, DiscriminantAnalysisResult)
            Assert.AreEqual(DiscriminantAnalysisMethod.Quadratic, discriminant.Projection.Request.Options.Method)
            Assert.IsFalse(discriminant.Output.Artifacts.Any(Function(artifact) artifact.Id = DiscriminantReport.CanonicalScoresTableId))
        End If
        CompareMultivariateResults(stableCustom, SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, input, nondefault)),
                                   "legacy kind, explicit nondefault options")
        CompareMultivariateResults(stableDefault, SharedAnalysisApplicationService.Run(analysisId, input), "fresh stable defaults after custom fit")
        CompareMultivariateResults(stableDefault, SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, input, Nothing)),
                                   "fresh legacy defaults after custom fit")
    End Sub

    <DataTestMethod, DataRow(AnalysisIds.FactorAnalysis), DataRow(AnalysisIds.DiscriminantAnalysis)>
    Public Sub Registry_MultivariateDefaultOptionsPreserveValidationAndCancellation(analysisId As String)
        Dim descriptor = AnalysisCatalog.GetById(analysisId)
        Dim input = MultivariateFixture(analysisId)
        Dim kind = descriptor.LegacyKind.Value
        Dim incorrectOptions As New PcaAnalysisOptions
        Dim stableTypeError = Assert.ThrowsException(Of ArgumentException)(
            Function() SharedAnalysisApplicationService.Run(analysisId, input, incorrectOptions))
        Dim legacyTypeError = Assert.ThrowsException(Of ArgumentException)(
            Function() SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, input, incorrectOptions)))
        Assert.AreEqual("options", stableTypeError.ParamName)
        Assert.AreEqual(stableTypeError.Message, legacyTypeError.Message)
        Dim incorrectInput As New UnsupportedInput
        Dim stableInputError = Assert.ThrowsException(Of ArgumentException)(
            Function() SharedAnalysisApplicationService.Run(analysisId, incorrectInput))
        Dim legacyInputError = Assert.ThrowsException(Of ArgumentException)(
            Function() SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, incorrectInput, Nothing)))
        Assert.AreEqual("input", stableInputError.ParamName)
        Assert.AreEqual(stableInputError.Message, legacyInputError.Message)

        Dim malformed As New SpreadsheetRangeData
        Dim expected = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Function() SharedAnalysisApplicationService.Run(analysisId, malformed, descriptor.CreateDefaultOptions()))
        Dim actual = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Function() SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, malformed, Nothing)))
        CollectionAssert.AreEqual(expected.Report.Issues.Select(Function(issue) (issue.Code, issue.Message, issue.FieldPath)).ToArray(),
                                  actual.Report.Issues.Select(Function(issue) (issue.Code, issue.Message, issue.FieldPath)).ToArray())
        Using cancelled As New CancellationTokenSource
            cancelled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Function() SharedAnalysisApplicationService.RunDocument(analysisId, input, Nothing, cancelled.Token))
        End Using
    End Sub

    <TestMethod>
    Public Sub Registry_DiscriminantGeneratedHoldoutSeedReplaysAcrossFacadeEntries()
        Dim descriptor = AnalysisCatalog.GetById(AnalysisIds.DiscriminantAnalysis)
        Dim kind = descriptor.LegacyKind.Value
        Dim input = MultivariateFixture(descriptor.Id)
        Dim options = DirectCast(descriptor.CreateDefaultOptions(), DiscriminantInputAnalysisOptions)
        options.Model.Validation = DiscriminantValidationMode.Holdout
        options.Model.Stratified = True
        options.Model.HoldoutFraction = 1.0R / 3.0R
        Dim generated = {
            SharedAnalysisApplicationService.Run(descriptor.Id, input, options),
            SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, input, options))}
        For Each result In generated
            Dim detail = DirectCast(result.Detail, DiscriminantAnalysisResult)
            Dim seed = detail.Projection.EffectiveValidationSeed
            Assert.IsTrue(seed.HasValue)
            Assert.IsFalse(detail.Projection.ValidationRequest.ConfiguredSeed.HasValue)
            Dim status = detail.Output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(table) table.Id = DiscriminantReport.StatusTableId).Model.Values
            Dim seedRow = Enumerable.Range(0, status.GetLength(0)).Single(
                Function(row) String.Equals(TryCast(status(row, 0), String), "Effective validation seed", StringComparison.Ordinal))
            Dim originRow = Enumerable.Range(0, status.GetLength(0)).Single(
                Function(row) String.Equals(TryCast(status(row, 0), String), "Validation seed source", StringComparison.Ordinal))
            Assert.AreEqual(seed.Value, CInt(status(seedRow, 1)))
            Assert.AreEqual("Generated", CStr(status(originRow, 1)))

            Dim replayOptions = options.Copy()
            replayOptions.ConfiguredSeed = seed.Value
            Dim stableReplay = SharedAnalysisApplicationService.Run(descriptor.Id, input, replayOptions)
            Dim legacyReplay = SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, input, replayOptions))
            CompareMultivariateResults(stableReplay, legacyReplay, "configured replay")
            Dim replay = DirectCast(legacyReplay.Detail, DiscriminantAnalysisResult)
            Assert.AreEqual(seed, replay.Projection.EffectiveValidationSeed)
            For Each id In {DiscriminantReport.ValidationCasesTableId, DiscriminantReport.ValidationScoresTableId}
                Dim original = detail.Output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(table) table.Id = id).Model.Values
                Dim repeated = replay.Output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(table) table.Id = id).Model.Values
                CollectionAssert.AreEqual(original.Cast(Of Object)().ToArray(), repeated.Cast(Of Object)().ToArray(), id)
            Next
        Next
        Assert.IsFalse(options.ConfiguredSeed.HasValue)
    End Sub

    <TestMethod>
    Public Sub Registry_FactorOriginalTwoVariableFixturePreservesPositiveRankRefusalAndRecovery()
        Dim descriptor = AnalysisCatalog.GetById(AnalysisIds.FactorAnalysis)
        Dim kind = descriptor.LegacyKind.Value
        Dim input = MultivariateFixture(AnalysisIds.Pca)
        Dim defaults = DirectCast(descriptor.CreateDefaultOptions(), FactorInputAnalysisOptions)
        Assert.AreEqual(2.0R, defaults.Model.RetentionValue)
        Assert.AreEqual(FactorAnalysisExtractionMethod.PrincipalAxis, defaults.Model.Extraction)
        Dim stableRefusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Function() SharedAnalysisApplicationService.Run(descriptor.Id, input, defaults))
        Dim legacyRefusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Function() SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, input, defaults)))
        Assert.AreEqual("FactorIssuePositiveRank", stableRefusal.Report.Issues(0).Code)
        Assert.AreEqual(stableRefusal.Report.Issues(0).Code, legacyRefusal.Report.Issues(0).Code)
        Assert.AreEqual(stableRefusal.Report.Issues(0).FieldPath, legacyRefusal.Report.Issues(0).FieldPath)

        Dim one = DirectCast(descriptor.CreateDefaultOptions(), FactorInputAnalysisOptions)
        one.Model.RetentionValue = 1
        Dim principalAxis = SharedAnalysisApplicationService.Run(descriptor.Id, input, one)
        CompareMultivariateResults(principalAxis, SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, input, one)),
                                   "fixed-one Principal Axis recovery")
        Dim oneFit = DirectCast(principalAxis.Detail, FactorAnalysisResult).Fit
        Assert.AreEqual(1, oneFit.NumberOfFactors)
        Dim correlation = oneFit.CorrelationMatrix(0, 1)
        Dim initials = oneFit.InitialCommunalities
        Assert.AreEqual(0.8R, correlation, 1.0E-12R)
        Assert.AreEqual(0.64R, initials(0), 1.0E-12R)
        Assert.AreEqual(0.64R, initials(1), 1.0E-12R)
        Assert.AreEqual(1.44R, initials(0) + correlation, 1.0E-12R)
        Assert.AreEqual(-0.16R, initials(0) - correlation, 1.0E-12R)

        Dim two = DirectCast(descriptor.CreateDefaultOptions(), FactorInputAnalysisOptions)
        two.Model.Extraction = FactorAnalysisExtractionMethod.PrincipalComponents
        Dim principalComponents = SharedAnalysisApplicationService.Run(descriptor.Id, input, two)
        CompareMultivariateResults(principalComponents, SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(kind, input, two)),
                                   "fixed-two Principal Components recovery")
        Assert.AreEqual(2, DirectCast(principalComponents.Detail, FactorAnalysisResult).Fit.NumberOfFactors)
    End Sub

    <TestMethod>
    Public Sub Registry_NullOptionsPreserveAnalysisSpecificDefaults()
        Dim grouped As GroupedNumericData = GroupedNumericRangeParser.Parse(BuildRange())
        For Each descriptor As IAnalysisDescriptor In AnalysisCatalog.All
            If TypeOf descriptor.CreateDefaultOptions() Is CompetingRiskWorksheetOptions Then
                Assert.ThrowsException(Of ArgumentException)(
                    Function() SharedAnalysisApplicationService.Run(descriptor.Id, CoxRanges()))
                Continue For
            End If
            Dim needsTwoGroups = descriptor.Id = AnalysisIds.UnpairedTTest OrElse
                descriptor.Id = AnalysisIds.MannWhitney OrElse descriptor.Id = AnalysisIds.RocCurve
            Dim admitted As SpreadsheetAnalysisInput = If(needsTwoGroups,
                GroupedNumericRangeParser.Parse(IndependentRange(BuildRange())), grouped)
            If descriptor.InputTypes.Contains(GetType(SpreadsheetPairedRangeInput)) Then admitted = AdmitPairs(PairedRanges(BuildRange()), descriptor.CreateDefaultOptions())
            If descriptor.InputTypes.Contains(GetType(BlockedSubjectPreparation)) Then admitted = AdmitBlocks(If(descriptor.Id = AnalysisIds.CochranQ, BinaryRange(), BuildRange()))
            If descriptor.Id.StartsWith("contingency.", StringComparison.Ordinal) Then admitted = CategoricalShapes(descriptor.Id).Item2
            If descriptor.Id.StartsWith("agreement.", StringComparison.Ordinal) Then admitted = AgreementShapes(descriptor.Id).Item2
            If descriptor.Id.StartsWith("sample-size.", StringComparison.Ordinal) Then admitted = SampleSizeShapes(descriptor.Id).Item2
            If descriptor.Id = AnalysisIds.LinearModel Then admitted = AdmitLinearModel(LinearModelRange())
            If descriptor.Id = AnalysisIds.Gee Then admitted = AdmitGee(GeeRange())
            If descriptor.Id = AnalysisIds.PoissonLog Then admitted = AdmitPoissonLog(LinearModelRange())
            If descriptor.Id = AnalysisIds.GaussianIdentity Then admitted = AdmitGaussianIdentity(LinearModelRange())
            If descriptor.Id = AnalysisIds.NegativeBinomial2 Then admitted = AdmitNegativeBinomial2(NegativeBinomial2Range())
            If descriptor.Id = AnalysisIds.BinomialGlm Then admitted = AdmitBinomial(BinomialRange())
            If descriptor.Id = AnalysisIds.GammaGlm Then admitted = AdmitGamma(GammaRange())
            If descriptor.Id = AnalysisIds.ZeroInflatedPoisson Then admitted = AdmitZip(ZipRange())
            If descriptor.Id = AnalysisIds.CoxPh Then admitted = AdmitCox(CoxRanges(), DirectCast(descriptor.CreateDefaultOptions(), CoxAnalysisOptions))
            If descriptor.Id = AnalysisIds.Lmm Then admitted = AdmitLmm(LmmRanges(), DirectCast(descriptor.CreateDefaultOptions(), LmmAnalysisOptions))
            If descriptor.Id = AnalysisIds.Mmrm Then admitted = AdmitMmrm(MmrmRanges(), DirectCast(descriptor.CreateDefaultOptions(), MmrmAnalysisOptions))
            If TypeOf descriptor.CreateDefaultOptions() Is SurvivalAnalysisOptions Then
                admitted = AdmitSurvival(DirectCast(descriptor.CreateDefaultOptions(), SurvivalAnalysisOptions))
            End If
            If TypeOf descriptor.CreateDefaultOptions() Is CategoricalLogitOptions Then
                admitted = AdmitCategoricalLogit(CategoricalLogitRange(), descriptor.CreateDefaultOptions())
            End If
            If descriptor.Id.StartsWith("multivariate.", StringComparison.Ordinal) Then admitted = MultivariateFixture(descriptor.Id, registryFixture:=True)
            Dim defaults = descriptor.CreateDefaultOptions()
            If descriptor.Id = AnalysisIds.Ancova OrElse descriptor.Id = AnalysisIds.DiscriminantAnalysis Then
                If descriptor.Id = AnalysisIds.Ancova Then admitted = AncovaTests.ControlTwo(0)
                Dim missingRoles = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                    Function() SharedAnalysisApplicationService.Run(descriptor.Id, admitted))
                Dim explicitDefaults = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                    Function() SharedAnalysisApplicationService.Run(descriptor.Id, admitted, defaults))
                CollectionAssert.AreEqual(explicitDefaults.Report.Issues.Select(Function(issue) issue.Code).ToArray(),
                    missingRoles.Report.Issues.Select(Function(issue) issue.Code).ToArray())
                Continue For
            End If
            Dim withNull = SharedAnalysisApplicationService.Run(descriptor.Id, admitted)
            Dim withDefaults = SharedAnalysisApplicationService.Run(descriptor.Id, admitted, defaults)
            If descriptor.Id = AnalysisIds.KMeans Then
                Dim options = DirectCast(defaults, ClusteringAnalysisOptions)
                Assert.AreEqual(Integer.MinValue, options.Seed)
                ' Blank seeds resolve independently. Verify each complete report against the same seed.
                For Each fit In {withNull, withDefaults}
                    Dim detail = DirectCast(fit.Detail, ClusteringAnalysisResult)
                    options.Seed = detail.KMeans.RandomSeedUsed
                    Assert.AreNotEqual(Integer.MinValue, options.Seed)
                    Assert.AreEqual(options.Seed, detail.Projection.EffectiveSeed.Value)
                    Dim replay = SharedAnalysisApplicationService.Run(descriptor.Id, admitted, options)
                    CompareResults(fit, replay, descriptor.Id)
                Next
            Else
                CompareResults(withNull, withDefaults, descriptor.Id)
            End If
        Next
    End Sub

    Private Shared Function MmrmRanges() As SpreadsheetRangeSetData
        Dim data As New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "D8:G44",
            .StartRow = 8, .StartColumn = 4, .RowCount = 37, .ColumnCount = 4}
        data.Rows.Add(New List(Of SpreadsheetCellValue) From {
            SpreadsheetCellValue.TextCell("Y"), SpreadsheetCellValue.TextCell("Subject"),
            SpreadsheetCellValue.TextCell("Visit"), SpreadsheetCellValue.TextCell("Dose")})
        For subject As Integer = 1 To 12
            Dim dose = subject Mod 2
            For visit As Integer = 0 To 2
                Dim noise = Math.Sin(subject * 2.7R + visit * 1.35R) + 0.13R * (subject * (visit + 2) Mod 5)
                data.Rows.Add(New List(Of SpreadsheetCellValue) From {
                    SpreadsheetCellValue.NumberCell(5 + dose + noise),
                    SpreadsheetCellValue.TextCell("S" & subject.ToString(CultureInfo.InvariantCulture)),
                    SpreadsheetCellValue.NumberCell(visit), SpreadsheetCellValue.NumberCell(dose)})
            Next
        Next
        Return New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {data}}
    End Function

    Private Shared Function LmmRanges() As SpreadsheetRangeSetData
        Dim data As New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "D8:E16",
            .StartRow = 8, .StartColumn = 4, .RowCount = 9, .ColumnCount = 2}
        data.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Y"), SpreadsheetCellValue.TextCell("Subject")})
        Dim responses As Double() = {1, 2, 2, 5, 4, 5, 5, 8}
        For row As Integer = 0 To responses.Length - 1
            data.Rows.Add(New List(Of SpreadsheetCellValue) From {
                SpreadsheetCellValue.NumberCell(responses(row)),
                SpreadsheetCellValue.TextCell("S" & (1 + row \ 2).ToString(CultureInfo.InvariantCulture))})
        Next
        Return New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {data}}
    End Function

    Private Shared Function AdmitLmm(source As SpreadsheetRangeSetData, options As LmmAnalysisOptions) As PreparedLmmInput
        Dim parsed = LmmApplicationService.Prepare(source, options)
        Assert.IsTrue(parsed.Success)
        Return parsed.Data
    End Function

    Private Shared Function AdmitMmrm(source As SpreadsheetRangeSetData, options As MmrmAnalysisOptions) As PreparedMmrmInput
        Dim parsed = MmrmApplicationService.Prepare(source, options)
        Assert.IsTrue(parsed.Success)
        Return parsed.Data
    End Function

    Private Shared Function CoxRanges() As SpreadsheetRangeSetData
        Dim data As New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "D8:F12",
            .StartRow = 8, .StartColumn = 4, .RowCount = 5, .ColumnCount = 3}
        data.Rows.Add(New List(Of SpreadsheetCellValue) From {
            SpreadsheetCellValue.TextCell("Time"), SpreadsheetCellValue.TextCell("Status"), SpreadsheetCellValue.TextCell("X")})
        For row As Integer = 0 To 3
            data.Rows.Add(New List(Of SpreadsheetCellValue) From {
                SpreadsheetCellValue.NumberCell(If(row < 2, 1, 2)), SpreadsheetCellValue.NumberCell(If(row < 2, 1, 0)),
                SpreadsheetCellValue.NumberCell(row Mod 2)})
        Next
        Return New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {data}}
    End Function

    Private Shared Function AdmitCox(source As SpreadsheetRangeSetData, options As CoxAnalysisOptions) As PreparedCoxInput
        Dim parsed = CoxApplicationService.Prepare(source, options)
        Assert.IsTrue(parsed.Success)
        Return parsed.Data
    End Function

    Private Shared Function SurvivalRanges() As SpreadsheetRangeSetData
        Dim input As New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "D8:F13",
                                                   .StartRow = 8, .StartColumn = 4, .RowCount = 6, .ColumnCount = 3}
        input.Rows.Add(New List(Of SpreadsheetCellValue) From {
            SpreadsheetCellValue.TextCell("Time"), SpreadsheetCellValue.TextCell("Status"), SpreadsheetCellValue.TextCell("Group")})
        For row As Integer = 0 To 4
            input.Rows.Add(New List(Of SpreadsheetCellValue) From {
                SpreadsheetCellValue.NumberCell(row + 1), SpreadsheetCellValue.NumberCell(If(row = 2, 0, 1)),
                SpreadsheetCellValue.TextCell(If(row Mod 2 = 0, "A", "B"))})
        Next
        Return New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {input}}
    End Function

    Private Shared Function AdmitSurvival(options As SurvivalAnalysisOptions) As PreparedSurvivalInput
        Dim parsed = SurvivalApplicationService.Prepare(SurvivalRanges(), options)
        Assert.IsTrue(parsed.Success)
        Return parsed.Data
    End Function

    Private Shared Function GammaRange() As SpreadsheetRangeData
        Dim response = {1, 2, 3, 2, 4, 6}
        Dim range As New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "A1:B7", .RowCount = 7, .ColumnCount = 2}
        range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Y"), SpreadsheetCellValue.TextCell("X")})
        For i As Integer = 0 To response.Length - 1
            range.Rows.Add(New List(Of SpreadsheetCellValue) From {
                SpreadsheetCellValue.NumberCell(response(i)), SpreadsheetCellValue.NumberCell(i \ 3)})
        Next
        Return range
    End Function

    Private Shared Function AdmitGamma(source As SpreadsheetRangeData) As PreparedGammaGlmInput
        Dim parsed = GammaGlmApplicationService.Prepare(source, New SpreadsheetModelParseOptions With {
            .Missing = SpreadsheetIncompleteObservationPolicy.Skip})
        Assert.IsTrue(parsed.Success)
        Return parsed.Data
    End Function

    Private Shared Function BinomialRange() As SpreadsheetRangeData
        Dim response = {0, 0, 0, 1, 0, 0, 1, 1, 0, 1, 1, 1}
        Dim range As New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "A1:B13", .RowCount = 13, .ColumnCount = 2}
        range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Y"), SpreadsheetCellValue.TextCell("X")})
        For i As Integer = 0 To response.Length - 1
            range.Rows.Add(New List(Of SpreadsheetCellValue) From {
                SpreadsheetCellValue.NumberCell(response(i)), SpreadsheetCellValue.NumberCell(i \ 4)})
        Next
        Return range
    End Function

    Private Shared Function AdmitBinomial(source As SpreadsheetRangeData) As PreparedBinomialGlmInput
        Dim parsed = BinomialGlmApplicationService.Prepare(source, New SpreadsheetModelParseOptions With {
            .Missing = SpreadsheetIncompleteObservationPolicy.Skip})
        Assert.IsTrue(parsed.Success)
        Return parsed.Data
    End Function

    Private Shared Function CategoricalLogitRange() As SpreadsheetRangeData
        Dim range As New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "A1:B25", .RowCount = 25, .ColumnCount = 2}
        range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Y"), SpreadsheetCellValue.TextCell("X")})
        For i As Integer = 0 To 23
            range.Rows.Add(New List(Of SpreadsheetCellValue) From {
                SpreadsheetCellValue.NumberCell(i Mod 3 + 1), SpreadsheetCellValue.NumberCell((i * 13 Mod 23) / 11.0R)})
        Next
        Return range
    End Function

    Private Shared Function AdmitCategoricalLogit(range As SpreadsheetRangeData, options As SpreadsheetAnalysisOptions) As PreparedCategoricalLogitInput
        Dim typed = DirectCast(options, CategoricalLogitOptions)
        Dim parsed = CategoricalLogitApplicationService.Prepare(range,
            New SpreadsheetModelParseOptions With {.ResponseColumnIndex = 0, .IncludeIntercept = typed.IncludeIntercept}, typed)
        Assert.IsTrue(parsed.Success)
        Return parsed.Data
    End Function

    Private Shared Function GeeRange() As SpreadsheetRangeData
        Dim range As New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "A1:C25", .RowCount = 25, .ColumnCount = 3}
        range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Y"), SpreadsheetCellValue.TextCell("X"), SpreadsheetCellValue.TextCell("Subject")})
        For group As Integer = 0 To 7
            For visit As Integer = 0 To 2
                range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(If((group + visit) Mod 3 = 0, 1, 0)),
                    SpreadsheetCellValue.NumberCell(visit + 0.1R * group), SpreadsheetCellValue.NumberCell(group)})
            Next
        Next
        Return range
    End Function

    Private Shared Function AdmitGee(range As SpreadsheetRangeData) As PreparedGeeInput
        Dim parsed = GeeApplicationService.Prepare(range, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip})
        Assert.IsTrue(parsed.Success)
        Return parsed.Data
    End Function

    Private Shared Function LinearModelRange() As SpreadsheetRangeData
        Dim range As New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "A1:B6", .RowCount = 6, .ColumnCount = 2}
        range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Y"), SpreadsheetCellValue.TextCell("X")})
        Dim response = {1R, 3R, 4R, 8R, 9R}
        For row As Integer = 0 To 4
            range.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(response(row)), SpreadsheetCellValue.NumberCell(row)})
        Next
        Return range
    End Function

    Private Shared Function AdmitPoissonLog(range As SpreadsheetRangeData) As PreparedPoissonLogInput
        Dim prepared = PoissonLogApplicationService.Prepare(range, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip})
        Assert.IsTrue(prepared.Success)
        Return prepared.Data
    End Function

    Private Shared Function ZipRange() As SpreadsheetRangeData
        Dim y As Integer() = {0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3, 3}
        Dim source As New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "A1:A13", .RowCount = 13, .ColumnCount = 1}
        source.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Y")})
        For Each count In y
            source.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(count)})
        Next
        Return source
    End Function

    Private Shared Function AdmitZip(source As SpreadsheetRangeData) As PreparedZeroInflatedPoissonInput
        Dim prepared = ZeroInflatedPoissonApplicationService.Prepare(source,
            New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip}, Nothing)
        Assert.IsTrue(prepared.Success)
        Return prepared.Data
    End Function

    Private Shared Function NegativeBinomial2Range() As SpreadsheetRangeData
        Dim y As Integer() = {0, 0, 1, 3, 6, 0, 1, 2, 7, 10}
        Dim source As New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "A1:B11", .RowCount = 11, .ColumnCount = 2}
        source.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Y"), SpreadsheetCellValue.TextCell("X")})
        For i As Integer = 0 To y.Length - 1
            source.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(y(i)), SpreadsheetCellValue.NumberCell(i \ 5)})
        Next
        Return source
    End Function

    Private Shared Function AdmitNegativeBinomial2(source As SpreadsheetRangeData) As PreparedNegativeBinomial2Input
        Dim prepared = NegativeBinomial2ApplicationService.Prepare(source, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip})
        Assert.IsTrue(prepared.Success)
        Return prepared.Data
    End Function

    Private Shared Function AdmitGaussianIdentity(range As SpreadsheetRangeData) As PreparedGaussianIdentityInput
        Dim prepared = GaussianIdentityApplicationService.Prepare(range, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip})
        Assert.IsTrue(prepared.Success)
        Return prepared.Data
    End Function

    Private Shared Function AdmitLinearModel(range As SpreadsheetRangeData) As PreparedLinearModelInput
        Dim prepared = LinearModelApplicationService.Prepare(range, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip})
        Assert.IsTrue(prepared.Success)
        Return prepared.Data
    End Function

    Private Shared Function SampleSizeShapes(id As String) As (SpreadsheetAnalysisInput, SpreadsheetAnalysisInput)
        Dim method As SampleSizePlanningMethod
        Select Case id
            Case AnalysisIds.SampleSizePairedTTest : method = SampleSizePlanningMethod.PairedTTest
            Case AnalysisIds.SampleSizeUnpairedTTest : method = SampleSizePlanningMethod.UnpairedTTest
            Case AnalysisIds.SampleSizeSingleProportion : method = SampleSizePlanningMethod.SingleProportion
            Case AnalysisIds.SampleSizeIndependentProportions : method = SampleSizePlanningMethod.IndependentProportions
            Case AnalysisIds.SampleSizeLogRank : method = SampleSizePlanningMethod.LogRankSampleSize
            Case AnalysisIds.SampleSizeCox : method = SampleSizePlanningMethod.CoxEventCountBinaryCovariate
            Case AnalysisIds.SampleSizeIcc : method = SampleSizePlanningMethod.IccHypothesisTestSampleSize
            Case AnalysisIds.SampleSizeBlandAltman : method = SampleSizePlanningMethod.BlandAltmanLoASampleSize
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(id))
        End Select
        Dim draft As New SampleSizeScalarDraft(method)
        Return (New SampleSizeAnalysisInput(method, draft.Values, 0.05R), draft.Compile(0.05R).Request)
    End Function

    Private Shared Function AgreementShapes(id As String) As (SpreadsheetAnalysisInput, SpreadsheetAnalysisInput)
        If id = AnalysisIds.Deming OrElse id = AnalysisIds.BlandAltman OrElse id = AnalysisIds.LinConcordance Then
            Dim data = ContingencyInputPolicy.NumericSnapshot({{1R, 5R}, {2R, 4R}, {4R, 11R}, {7R, 12R},
                {9R, 18R}, {13R, 22R}, {16R, 25R}, {20R, 31R}})
            Dim frame = SpreadsheetSelectionTransport.Capture(data).Data
            Dim roles As New AgreementPairRoles(0, 1)
            Dim typed = If(id <> AnalysisIds.BlandAltman, AgreementPairPreparation.PrepareNumeric(frame, roles, SpreadsheetHeaderMode.None,
                SpreadsheetIncompleteObservationPolicy.Skip, UnexpectedNumericCellPolicy.Warn),
                AgreementPairPreparation.PrepareBlandAltman(frame, roles, SpreadsheetHeaderMode.None, UnexpectedNumericCellPolicy.Warn))
            Assert.IsTrue(typed.Success, id)
            Return (data, typed.Data)
        End If
        If id = AnalysisIds.Kappa Then
            Dim data = ContingencyInputPolicy.NumericSnapshot({{1R, 1R}, {1R, 2R}, {2R, 1R}, {2R, 2R}, {3R, 3R}})
            Dim frame = SpreadsheetSelectionTransport.Capture(data).Data
            Return (data, KappaApplicationService.PrepareRatings(frame, New AgreementPairRoles(0, 1),
                SpreadsheetHeaderMode.None, Nothing).Data)
        End If
        If id = AnalysisIds.PassingBablok Then
            Dim data = ContingencyInputPolicy.NumericSnapshot({{1R, 5R}, {2R, 7R}, {3R, 9R}, {4R, 11R}, {5R, 13R}, {6R, 15R}, {7R, 17R}, {8R, 19R}})
            Dim frame = SpreadsheetSelectionTransport.Capture(data).Data
            Return (data, AgreementPairPreparation.PreparePassingBablok(frame, New AgreementPairRoles(0, 1),
                SpreadsheetHeaderMode.None, UnexpectedNumericCellPolicy.Warn).Data)
        End If
        Dim range = ContingencyInputPolicy.NumericSnapshot({{2R, 5R, 4R}, {7R, 10R, 5R}, {4R, 3R, 7R}, {5R, 9R, 10R}, {2R, 7R, 9R}, {6R, 6R, 8R}})
        Return (range, AgreementIccPreparation.PrepareWorksheet(SpreadsheetSelectionTransport.Capture(range).Data, {0, 1, 2},
            True, SpreadsheetHeaderMode.None, UnexpectedNumericCellPolicy.Warn).Data)
    End Function

    Private Shared Function CategoricalShapes(id As String) As (SpreadsheetAnalysisInput, SpreadsheetAnalysisInput)
        If id = AnalysisIds.Proportions Then
            Dim prepared = CategoricalReportPreparation.PrepareProportions(ProportionsMode.SingleSample,
                IndependentProportionsHypothesis.Superiority, 20, 7, 0, 0, 0, 0.05, 0.1).Data
            Return (prepared.Request, prepared)
        End If
        If id = AnalysisIds.MantelHaenszel Then
            Dim strata = ContingencyInputPolicy.NumericSnapshot({{12R, 8R}, {5R, 15R}, {15R, 5R}, {8R, 12R}})
            Return (strata, MantelHaenszelInput.Prepare(strata).Data)
        End If
        Dim range As SpreadsheetRangeData
        If id = AnalysisIds.TwoByTwoTable Then
            range = ContingencyInputPolicy.NumericSnapshot({{12R, 8R}, {5R, 15R}})
        Else
            range = ContingencyInputPolicy.NumericSnapshot({{1R, 2R, 0R}, {2R, 0R, 3R}})
        End If
        Return (range, CategoricalInputPreparation.PrepareCounts(range,
            New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = False, .HasRowLabels = False}).Data)
    End Function

    <TestMethod>
    Public Sub Registry_RejectsUnknownIdsWrongTypesAndNullsBeforeRunningCore()
        Dim grouped As GroupedNumericData = GroupedNumericRangeParser.Parse(BuildRange())
        Assert.ThrowsException(Of ArgumentNullException)(
            Function() SharedAnalysisApplicationService.Run(CType(Nothing, SpreadsheetAnalysisRequest)))
        Assert.ThrowsException(Of ArgumentException)(
            Function() SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest()))
        Assert.ThrowsException(Of ArgumentException)(
            Function() SharedAnalysisApplicationService.Run("", grouped))
        Assert.ThrowsException(Of ArgumentNullException)(
            Function() SharedAnalysisApplicationService.Run(AnalysisIds.OneWayAnova, CType(Nothing, SpreadsheetAnalysisInput)))
        Assert.ThrowsException(Of NotSupportedException)(
            Function() SharedAnalysisApplicationService.Run("ANOVA.ONEWAY", grouped))
        Assert.ThrowsException(Of NotSupportedException)(
            Function() SharedAnalysisApplicationService.Run("not.registered", grouped))
        Assert.ThrowsException(Of NotSupportedException)(
            Function() SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(CType(999, SpreadsheetAnalysisKind), grouped, Nothing)))
        Assert.ThrowsException(Of ArgumentException)(
            Function() SharedAnalysisApplicationService.Run(AnalysisIds.OneWayAnova, New UnsupportedInput()))
        Assert.ThrowsException(Of ArgumentException)(
            Function() SharedAnalysisApplicationService.Run(AnalysisIds.OneWayAnova, grouped, New KruskalWallisAnalysisOptions()))
        Assert.ThrowsException(Of ArgumentException)(
            Function() SharedAnalysisApplicationService.Run(AnalysisIds.KruskalWallis, grouped, New OneWayAnovaAnalysisOptions()))
        Assert.ThrowsException(Of ArgumentException)(
            Function() SharedAnalysisApplicationService.Run(New SpreadsheetAnalysisRequest(SpreadsheetAnalysisKind.OneWayAnova, grouped, New KruskalWallisAnalysisOptions())))
        Assert.ThrowsException(Of ArgumentException)(
            Function() SharedAnalysisApplicationService.Run(AnalysisIds.PairedTTest, grouped))
    End Sub

    <TestMethod>
    Public Sub TypedHandlerBoundary_RejectsWrongInputAndOptionTypes()
        Dim handler As IAnalysisHandler = AnalysisHandlerRegistry.All(0)
        Dim grouped As GroupedNumericData = GroupedNumericRangeParser.Parse(BuildRange())
        Assert.ThrowsException(Of ArgumentNullException)(
            Function() handler.Execute(Nothing, Nothing))
        Assert.ThrowsException(Of ArgumentException)(
            Function() handler.Execute(grouped, New OneWayAnovaAnalysisOptions()))
        Assert.ThrowsException(Of ArgumentException)(
            Function() handler.Execute(BuildRange(), New KruskalWallisAnalysisOptions()))
    End Sub

    <TestMethod>
    Public Sub Validator_RejectsDuplicateIncompleteAndOrphanRegistrations()
        Dim current As New List(Of IAnalysisHandler)(AnalysisHandlerRegistry.All)
        current.Add(AnalysisHandlerRegistry.All(0))
        Assert.ThrowsException(Of ArgumentException)(
            Sub() AnalysisHandlerRegistry.ValidateRegistrations(AnalysisCatalog.All, current))

        Dim incomplete As New List(Of IAnalysisHandler)(AnalysisHandlerRegistry.All)
        incomplete.RemoveAt(0)
        Assert.ThrowsException(Of ArgumentException)(
            Sub() AnalysisHandlerRegistry.ValidateRegistrations(AnalysisCatalog.All, incomplete))

        Dim orphan As New List(Of IAnalysisHandler)(AnalysisHandlerRegistry.All)
        orphan.Add(New TypedAnalysisHandler(Of GroupedNumericData, OneWayAnovaAnalysisOptions, OneWayAnovaApplicationResult)(
                   "not.registered", Function(input, options) CType(Nothing, OneWayAnovaApplicationResult),
                   Function(detail) CType(Nothing, SpreadsheetAnalysisResult)))
        Assert.ThrowsException(Of ArgumentException)(
            Sub() AnalysisHandlerRegistry.ValidateRegistrations(AnalysisCatalog.All, orphan))

        Dim mismatch As New List(Of IAnalysisHandler)(AnalysisHandlerRegistry.All)
        mismatch(0) = New TypedAnalysisHandler(Of SpreadsheetRangeData, KruskalWallisAnalysisOptions, KruskalWallisApplicationResult)(
            AnalysisIds.OneWayAnova, Function(input, options) CType(Nothing, KruskalWallisApplicationResult),
            Function(detail) CType(Nothing, SpreadsheetAnalysisResult))
        Assert.ThrowsException(Of ArgumentException)(
            Sub() AnalysisHandlerRegistry.ValidateRegistrations(AnalysisCatalog.All, mismatch))
        Assert.ThrowsException(Of ArgumentNullException)(
            Sub() AnalysisHandlerRegistry.ValidateRegistrations(Nothing, AnalysisHandlerRegistry.All))
        Assert.ThrowsException(Of ArgumentNullException)(
            Sub() AnalysisHandlerRegistry.ValidateRegistrations(AnalysisCatalog.All, Nothing))
    End Sub

    <TestMethod>
    Public Sub DocumentationOnlyMethodsCannotDispatch()
        Assert.AreEqual(83, GeneratedMethodMetadata.All.Count)
        Assert.AreEqual(72, AnalysisCatalog.All.Count)
        Dim docsOnly As AnalysisMethodMetadata = GeneratedMethodMetadata.All.First(Function(m) m.AnalysisId Is Nothing)
        Dim grouped As GroupedNumericData = GroupedNumericRangeParser.Parse(BuildRange())
        Assert.ThrowsException(Of NotSupportedException)(
            Function() SharedAnalysisApplicationService.Run(docsOnly.Key, grouped))
    End Sub

    Private Shared Function BinaryRange() As SpreadsheetRangeData
        Dim data = BuildRange()
        For row = 1 To data.RowCount - 1
            For column = 0 To data.ColumnCount - 1
                data.Rows(row)(column) = SpreadsheetCellValue.NumberCell(If(row = column + 1 OrElse row = 4, 1.0R, 0.0R))
            Next
        Next
        Return data
    End Function

    Private Shared Function BuildRange() As SpreadsheetRangeData
        Dim data As New SpreadsheetRangeData With {
            .WorksheetName = "Source", .Address = "A1:C5", .RowCount = 5, .ColumnCount = 3
        }
        data.Rows.Add(New List(Of SpreadsheetCellValue) From {
            SpreadsheetCellValue.TextCell("A"), SpreadsheetCellValue.TextCell("B"), SpreadsheetCellValue.TextCell("C")})
        For Each item As Double() In New Double()() {
            New Double() {1, 2, 4}, New Double() {2, 3, 5}, New Double() {2, 4, 5}, New Double() {3, 4, 6}
        }
            data.Rows.Add(New List(Of SpreadsheetCellValue) From {
                SpreadsheetCellValue.NumberCell(item(0)), SpreadsheetCellValue.NumberCell(item(1)), SpreadsheetCellValue.NumberCell(item(2))})
        Next
        Return data
    End Function

    Private Shared Function MultivariateFixture(id As String, Optional registryFixture As Boolean = False) As SpreadsheetAnalysisInput
        If id = AnalysisIds.CorrespondenceAnalysis Then
            Return New SpreadsheetRangeData With {.WorksheetName = "Source", .Address = "D8:E9", .RowCount = 2, .ColumnCount = 2,
                .Rows = New List(Of List(Of SpreadsheetCellValue)) From {
                    New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(2)},
                    New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(3), SpreadsheetCellValue.NumberCell(4)}}}
        End If
        If id = AnalysisIds.MultipleCorrespondenceAnalysis Then
            Return MultivariateRange("D8:E12", {{1.0, 2.0}, {1.0, 1.0}, {2.0, 2.0}, {2.0, 1.0}})
        End If
        If id = AnalysisIds.FactorAnalysis AndAlso Not registryFixture Then
            ' Four independent sign columns give two correlated pairs and two positive SMC-reduced roots.
            Dim data(15, 3) As Object
            For row As Integer = 0 To 15
                Dim a = If((row And 1) = 0, -1.0R, 1.0R)
                Dim b = If((row And 2) = 0, -1.0R, 1.0R)
                Dim c = If((row And 4) = 0, -1.0R, 1.0R)
                Dim d = If((row And 8) = 0, -1.0R, 1.0R)
                data(row, 0) = a
                data(row, 1) = 2.0R * a + b
                data(row, 2) = c
                data(row, 3) = 2.0R * c + d
            Next
            Return MultivariateRange("A1:D17", data, {"A", "2A+B", "C", "2C+D"})
        End If
        If id = AnalysisIds.DiscriminantAnalysis AndAlso Not registryFixture Then
            Return MultivariateRange("A1:B7", {{"A", -2.0R}, {"B", 0.0R}, {"A", -1.0R},
                                               {"B", 1.0R}, {"A", 0.0R}, {"B", 2.0R}}, {"Class", "Measure"})
        End If
        Dim first = MultivariateRange("A1:B6", {{1.0, 9.0}, {3.0, 8.0}, {5.0, 10.0}, {7.0, 12.0}, {9.0, 11.0}})
        If id = AnalysisIds.Pca Then Return first
        If id = AnalysisIds.FactorAnalysis Then
            ' Factor-spectrum Help control: two positive directions in the reduced matrix.
            Return MultivariateRange("A1:D9", {{-1.0, -1.4, -1.0, 0.2}, {-1.0, -1.4, 1.0, 1.4},
                {-1.0, -0.2, -1.0, -1.4}, {-1.0, -0.2, 1.0, -0.2}, {1.0, 0.2, -1.0, -1.4},
                {1.0, 0.2, 1.0, -0.2}, {1.0, 1.4, -1.0, 0.2}, {1.0, 1.4, 1.0, 1.4}})
        End If
        If id = AnalysisIds.DiscriminantAnalysis Then
            Return MultivariateRange("A1:C9", {{1.0, 1.0, 0.0}, {1.0, 2.0, 2.0}, {1.0, 3.0, 1.0}, {1.0, 4.0, 0.0},
                {2.0, 7.0, 4.0}, {2.0, 8.0, 5.0}, {2.0, 9.0, 3.0}, {2.0, 10.0, 5.0}})
        End If
        If id = AnalysisIds.KMeans OrElse id = AnalysisIds.HierarchicalClustering Then
            Return New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {first}}
        End If
        Return New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {
            first, MultivariateRange("E1:F5", {{3.0, 9.0}, {3.0, 11.0}, {5.0, 9.0}, {5.0, 11.0}})}}
    End Function

    Private Shared Function MultivariateRange(address As String, data As Object(,), Optional names As String() = Nothing) As SpreadsheetRangeData
        Dim shape = SpreadsheetRangeReference.FromAddress(address, "Source")
        Dim range As New SpreadsheetRangeData With {.WorkbookId = "book", .WorksheetId = "sheet", .WorksheetName = shape.WorksheetName,
            .Address = shape.Address, .StartRow = shape.StartRow, .StartColumn = shape.StartColumn, .RowCount = shape.RowCount, .ColumnCount = shape.ColumnCount}
        Dim headings = If(names, If(shape.ColumnCount = 2, {"X", "Y"}, Enumerable.Range(1, shape.ColumnCount).Select(Function(i) $"V{i}").ToArray()))
        range.Rows.Add(headings.Select(Function(heading) SpreadsheetCellValue.TextCell(heading)).ToList())
        For row As Integer = 0 To data.GetLength(0) - 1
            Dim cells As New List(Of SpreadsheetCellValue)
            For column As Integer = 0 To data.GetLength(1) - 1
                Dim value = data(row, column)
                cells.Add(If(TypeOf value Is String, SpreadsheetCellValue.TextCell(DirectCast(value, String)), SpreadsheetCellValue.NumberCell(CDbl(value))))
            Next
            range.Rows.Add(cells)
        Next
        Return range
    End Function

    Private Shared Function PairedRanges(raw As SpreadsheetRangeData) As SpreadsheetPairedRangeInput
        Dim selected = Enumerable.Range(0, 2).Select(Function(column) New SpreadsheetRangeData With {
            .WorkbookName = "Book", .WorkbookId = "book-1", .WorksheetId = "sheet-1", .WorksheetName = "Source",
            .StartRow = 1, .StartColumn = column + 1, .RowCount = raw.RowCount, .ColumnCount = 1,
            .Address = SpreadsheetRangeAddress.ColumnLetters(column + 1) & "1:" & SpreadsheetRangeAddress.ColumnLetters(column + 1) & raw.RowCount.ToString(CultureInfo.InvariantCulture),
            .Rows = raw.Rows.Select(Function(row) New List(Of SpreadsheetCellValue) From {row(column)}).ToList()}).ToArray()
        Return New SpreadsheetPairedRangeInput(selected(0), selected(1))
    End Function

    Private Shared Function AdmitPairs(input As SpreadsheetPairedRangeInput, options As SpreadsheetAnalysisOptions) As SpreadsheetPairedNumericInput
        Dim skipped As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim admitted As SpreadsheetTypedParseResult(Of SpreadsheetPairedNumericInput)
        If TypeOf options Is TheilSenAnalysisOptions Then
            Dim rank = DirectCast(options, TheilSenAnalysisOptions)
            admitted = PairedRankWorkflowSupport.AdmitWithDiagnostics(input, rank.Header, rank.UnexpectedCells, skipped)
        ElseIf TypeOf options Is KendallCorrelationAnalysisOptions Then
            Dim rank = DirectCast(options, KendallCorrelationAnalysisOptions)
            admitted = PairedRankWorkflowSupport.AdmitWithDiagnostics(input, rank.Header, rank.UnexpectedCells, skipped)
        Else
            admitted = PairedTTestApplicationService.AdmitWithDiagnostics(input, SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Error, skipped)
        End If
        Assert.IsTrue(admitted.Success)
        Return admitted.Data
    End Function

    Private Shared Function AdmitBlocks(input As SpreadsheetRangeData) As BlockedSubjectPreparation
        Dim admitted = BlockedSubjectInputAdapter.PrepareWide(input,
            New SpreadsheetBlockParseOptions With {.Header = SpreadsheetHeaderMode.Required},
            New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks))
        Assert.IsTrue(admitted.Success)
        Return admitted.Data
    End Function

    Private Shared Function ParseGroups(raw As JsonElement) As GroupedNumericData
        Dim rawNames As JsonElement = raw.GetProperty("names")
        Dim rawValues As JsonElement = raw.GetProperty("values")
        Dim names(rawNames.GetArrayLength() - 1) As String
        Dim groups(rawValues.GetArrayLength() - 1)() As Double
        For i As Integer = 0 To names.Length - 1
            names(i) = rawNames(i).GetString()
            Dim values As New List(Of Double)()
            For Each value As JsonElement In rawValues(i).EnumerateArray()
                values.Add(value.GetDouble())
            Next
            groups(i) = values.ToArray()
        Next
        Return New GroupedNumericData(names, groups)
    End Function

    Private Shared Function ParseOptions(kind As SpreadsheetAnalysisKind, raw As JsonElement) As SpreadsheetAnalysisOptions
        If kind = SpreadsheetAnalysisKind.OneWayAnova Then
            Return New OneWayAnovaAnalysisOptions With {
                .IncludeWelch = Flag(raw, "welch"),
                .IncludeFisherLsd = Flag(raw, "fisherLsd"),
                .IncludeBonferroni = Flag(raw, "bonferroni"),
                .IncludeTukeyKramer = Flag(raw, "tukeyKramer"),
                .IncludeGamesHowell = Flag(raw, "gamesHowell")
            }
        End If
        Return New KruskalWallisAnalysisOptions With {.IncludeDunnComparisons = Flag(raw, "dunn")}
    End Function

    Private Shared Function Flag(raw As JsonElement, name As String) As Boolean
        Dim propertyValue As JsonElement
        Return raw.TryGetProperty(name, propertyValue) AndAlso propertyValue.GetBoolean()
    End Function

    Private Shared Sub CompareMultivariateResults(left As SpreadsheetAnalysisResult, right As SpreadsheetAnalysisResult, description As String)
        CompareResults(left, right, description)
        CollectionAssert.AreEqual(left.Document.Warnings.Select(Function(w) (w.Code, w.Message, w.FieldPath)).ToArray(),
                                  right.Document.Warnings.Select(Function(w) (w.Code, w.Message, w.FieldPath)).ToArray(), description)
        Dim leftOutput = If(left.AnalysisKind = SpreadsheetAnalysisKind.FactorAnalysis,
                            DirectCast(left.Detail, FactorAnalysisResult).Output, DirectCast(left.Detail, DiscriminantAnalysisResult).Output)
        Dim rightOutput = If(right.AnalysisKind = SpreadsheetAnalysisKind.FactorAnalysis,
                             DirectCast(right.Detail, FactorAnalysisResult).Output, DirectCast(right.Detail, DiscriminantAnalysisResult).Output)
        CollectionAssert.AreEqual(leftOutput.Artifacts.Select(Function(artifact) (artifact.Id, artifact.Kind, artifact.Caption)).ToArray(),
                                  rightOutput.Artifacts.Select(Function(artifact) (artifact.Id, artifact.Kind, artifact.Caption)).ToArray(), description)
    End Sub

    Private Shared Sub CompareResults(left As SpreadsheetAnalysisResult, right As SpreadsheetAnalysisResult, description As String)
        Assert.AreEqual(left.AnalysisKind, right.AnalysisKind, description)
        Assert.AreEqual(left.Detail.GetType(), right.Detail.GetType(), description)
        Assert.AreEqual(left.Metrics.Count, right.Metrics.Count, description)
        For Each pair As KeyValuePair(Of String, Double) In left.Metrics
            Assert.IsTrue(right.Metrics.ContainsKey(pair.Key), description & "/" & pair.Key)
            Assert.AreEqual(pair.Value, right.Metrics(pair.Key), 0.000000000001R, description & "/" & pair.Key)
        Next
        Assert.AreEqual(left.Tables.Count, right.Tables.Count, description)
        For t As Integer = 0 To left.Tables.Count - 1
            Dim a As Global.BESHStatNG.Core.ResultTableOutputModel = left.Tables(t)
            Dim b As Global.BESHStatNG.Core.ResultTableOutputModel = right.Tables(t)
            Assert.AreEqual(a.RowCount, b.RowCount, description)
            Assert.AreEqual(a.ColumnCount, b.ColumnCount, description)
            Assert.AreEqual(a.TitleRows, b.TitleRows, description)
            Assert.AreEqual(a.HeaderTopRows, b.HeaderTopRows, description)
            Assert.AreEqual(a.HeaderLeftColumns, b.HeaderLeftColumns, description)
            Assert.AreEqual(a.FooterRows, b.FooterRows, description)
            CollectionAssert.AreEqual(a.PvalueColumns, b.PvalueColumns, description)
            Assert.AreEqual(a.PvalueCells.Count, b.PvalueCells.Count, description)
            For c As Integer = 0 To a.PvalueCells.Count - 1
                Assert.AreEqual(a.PvalueCells(c).BodyRow, b.PvalueCells(c).BodyRow, description)
                Assert.AreEqual(a.PvalueCells(c).BodyColumn, b.PvalueCells(c).BodyColumn, description)
            Next
            For row As Integer = 0 To a.RowCount - 1
                For col As Integer = 0 To a.ColumnCount - 1
                    Dim x As Object = a.Values(row, col)
                    Dim y As Object = b.Values(row, col)
                    Dim tag As String = description & " table=" & t.ToString(CultureInfo.InvariantCulture) &
                        " cell=" & row.ToString(CultureInfo.InvariantCulture) & "," & col.ToString(CultureInfo.InvariantCulture)
                    If (((description = AnalysisIds.PoissonLog OrElse description = AnalysisIds.GaussianIdentity) AndAlso t = 0) OrElse
                        (description = AnalysisIds.Gee AndAlso t = 1)) AndAlso col = 0 AndAlso row >= a.RowCount - a.FooterRows AndAlso
                        TypeOf x Is String AndAlso DirectCast(x, String).StartsWith("Computational time: ", StringComparison.Ordinal) Then
                        Dim elapsedPattern As String = "^Computational time: [0-9]+(?:[.,][0-9]+)?(?:E[+-][0-9]+)? seconds[.]$"
                        StringAssert.Matches(DirectCast(x, String), New System.Text.RegularExpressions.Regex(elapsedPattern), tag)
                        StringAssert.Matches(TryCast(y, String), New System.Text.RegularExpressions.Regex(elapsedPattern), tag)
                    ElseIf (description = AnalysisIds.Mmrm OrElse description = AnalysisIds.Lmm) AndAlso col = 1 AndAlso
                        String.Equals(TryCast(a.Values(0, 0), String), "Fit statistics", StringComparison.Ordinal) AndAlso
                        String.Equals(TryCast(a.Values(row, 0), String), "Execution time", StringComparison.Ordinal) Then
                        Dim elapsedPattern = New System.Text.RegularExpressions.Regex("^(?:[0-9]+\.[0-9]{3} s|[0-9]+(?::[0-9]{2}){1,2}\.[0-9]{3})$")
                        StringAssert.Matches(TryCast(x, String), elapsedPattern, tag)
                        StringAssert.Matches(TryCast(y, String), elapsedPattern, tag)
                    ElseIf (description = AnalysisIds.Mmrm OrElse description = AnalysisIds.Lmm) AndAlso col = 1 AndAlso
                        String.Equals(TryCast(a.Values(0, 0), String), "Performance diagnostics", StringComparison.Ordinal) AndAlso
                        If(TryCast(a.Values(row, 0), String), String.Empty).EndsWith(" time ms", StringComparison.Ordinal) AndAlso
                        (TypeOf x Is Double OrElse TypeOf y Is Double) Then
                        Assert.IsTrue(TypeOf x Is Double AndAlso Double.IsFinite(CDbl(x)) AndAlso CDbl(x) >= 0, tag)
                        Assert.IsTrue(TypeOf y Is Double AndAlso Double.IsFinite(CDbl(y)) AndAlso CDbl(y) >= 0, tag)
                    ElseIf TypeOf x Is Double AndAlso TypeOf y Is Double Then
                        Assert.AreEqual(CDbl(x), CDbl(y), 0.000000000001R, tag)
                    Else
                        Assert.AreEqual(Convert.ToString(x, CultureInfo.InvariantCulture), Convert.ToString(y, CultureInfo.InvariantCulture), tag)
                    End If
                Next
            Next
        Next
    End Sub
    'The original three-group fixture remains exact for the prior methods.
    Private Shared Function IndependentRange(source As SpreadsheetRangeData) As SpreadsheetRangeData
        Return New SpreadsheetRangeData With {.RowCount = source.RowCount, .ColumnCount = 2,
            .Rows = source.Rows.Select(Function(r) r.Take(2).ToList()).ToList()}
    End Function
End Class
