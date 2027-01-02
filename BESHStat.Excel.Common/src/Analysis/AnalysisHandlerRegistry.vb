Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading



    ''' <summary>
    ''' Immutable compile-time registry: the descriptor catalog describes available analyses,
    ''' while this registry alone supplies executable typed handlers.
    ''' Documented but unregistered methods are never dispatched.
    ''' </summary>
    Public NotInheritable Class AnalysisHandlerRegistry

        Private Shared ReadOnly _all As IReadOnlyList(Of IAnalysisHandler) = BuildHandlers()
        Private Shared ReadOnly _byId As Dictionary(Of String, IReadOnlyList(Of IAnalysisHandler)) = BuildIndex(_all)

        Private Sub New()
        End Sub

        Public Shared ReadOnly Property All As IReadOnlyList(Of IAnalysisHandler)
            Get
                Return _all
            End Get
        End Property

        ''' <summary>
        ''' Run using a stable analysis ID. Input and option types are checked before execution.
        ''' Nothing options preserve the historical defaults in each application service.
        ''' </summary>
        Public Shared Function Run(analysisId As String,
                                   input As SpreadsheetAnalysisInput,
                                   options As SpreadsheetAnalysisOptions) As SpreadsheetAnalysisResult
            Return Run(analysisId, input, options, CancellationToken.None)
        End Function

        Friend Shared Function Run(analysisId As String, input As SpreadsheetAnalysisInput, options As SpreadsheetAnalysisOptions,
                                   cancellation As CancellationToken,
                                   Optional fitProgress As Action(Of Integer) = Nothing) As SpreadsheetAnalysisResult
            cancellation.ThrowIfCancellationRequested()
            If String.IsNullOrWhiteSpace(analysisId) Then Throw New ArgumentException("Analysis ID is required.", NameOf(analysisId))
            If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))

            Dim descriptor As IAnalysisDescriptor = Nothing
            Dim handlers As IReadOnlyList(Of IAnalysisHandler) = Nothing
            If Not AnalysisCatalog.TryGetById(analysisId, descriptor) OrElse
               descriptor.Availability <> AnalysisAvailability.ImplementedInCommon OrElse
               Not _byId.TryGetValue(analysisId, handlers) Then
                Throw New NotSupportedException("The shared Excel application layer does not support analysis ID '" & analysisId & "'.")
            End If

            If options IsNot Nothing AndAlso Not descriptor.OptionsType.IsInstanceOfType(options) Then
                Throw New ArgumentException(descriptor.DisplayName & " requires " & descriptor.OptionsType.Name & ".", NameOf(options))
            End If

            For Each handler As IAnalysisHandler In handlers
                If handler.InputType.IsInstanceOfType(input) Then
                    Dim effectiveOptions = options
                    If effectiveOptions Is Nothing AndAlso (analysisId = AnalysisIds.FactorAnalysis OrElse analysisId = AnalysisIds.DiscriminantAnalysis) Then
                        effectiveOptions = descriptor.CreateDefaultOptions()
                    End If
                    Dim capturedOptions = If(effectiveOptions Is Nothing, Nothing, effectiveOptions.CaptureSnapshot())
                    Dim warnings As New List(Of AnalysisWarning)
                    If capturedOptions IsNot Nothing Then
                        'Evaluate the preserved subtype warning policy exactly once,
                        'before execution. Its side effects cannot mutate the values
                        'captured for the handler or change a late alpha diagnostic.
                        Dim warningOptions = capturedOptions.CaptureSnapshot()
                        Dim reported = warningOptions.GetWarnings()
                        If reported IsNot Nothing Then warnings.AddRange(reported)
                    End If
                    Dim cancellable = TryCast(handler, ICancellableAnalysisHandler)
                    Dim result = If(cancellable Is Nothing, handler.Execute(input, capturedOptions),
                                    cancellable.Execute(input, capturedOptions, cancellation, fitProgress))
                    cancellation.ThrowIfCancellationRequested()
                    If descriptor.LegacyKind.HasValue AndAlso result.AnalysisKind <> descriptor.LegacyKind.Value Then
                        Throw New InvalidOperationException("Handler returned an incompatible analysis kind for " & analysisId & ".")
                    End If
                    If warnings.Count > 0 Then
                        Dim combined As New List(Of AnalysisWarning)(result.Document.Warnings)
                        combined.AddRange(warnings)
                        result = result.WithWarnings(combined)
                    End If
                    Return result
                End If
            Next

            Throw New ArgumentException(descriptor.DisplayName & " does not accept input type " & input.GetType().Name & ".", NameOf(input))
        End Function

        ''' <summary>Verify that every implemented descriptor has exactly one handler for every declared input type.</summary>
        ''' <remarks>Also usable with independent test registrations; does not mutate the production catalog.</remarks>
        Public Shared Sub ValidateRegistrations(descriptors As IEnumerable(Of IAnalysisDescriptor),
                                                handlers As IEnumerable(Of IAnalysisHandler))
            If descriptors Is Nothing Then Throw New ArgumentNullException(NameOf(descriptors))
            If handlers Is Nothing Then Throw New ArgumentNullException(NameOf(handlers))
            AnalysisCatalog.ValidateDescriptors(descriptors)

            Dim byId As New Dictionary(Of String, IAnalysisDescriptor)(StringComparer.Ordinal)
            Dim seen As New Dictionary(Of String, HashSet(Of Type))(StringComparer.Ordinal)
            For Each descriptor As IAnalysisDescriptor In descriptors
                byId.Add(descriptor.Id, descriptor)
                seen.Add(descriptor.Id, New HashSet(Of Type)())
            Next

            For Each handler As IAnalysisHandler In handlers
                If handler Is Nothing OrElse String.IsNullOrWhiteSpace(handler.AnalysisId) Then
                    Throw New ArgumentException("A handler is missing its analysis ID.", NameOf(handlers))
                End If
                Dim descriptor As IAnalysisDescriptor = Nothing
                If Not byId.TryGetValue(handler.AnalysisId, descriptor) Then
                    Throw New ArgumentException("Handler has no matching descriptor: " & handler.AnalysisId, NameOf(handlers))
                End If
                If descriptor.Availability <> AnalysisAvailability.ImplementedInCommon Then
                    Throw New ArgumentException("Unimplemented analysis cannot register a handler: " & handler.AnalysisId, NameOf(handlers))
                End If
                If handler.OptionsType IsNot descriptor.OptionsType Then
                    Throw New ArgumentException("Handler options differ from catalog: " & handler.AnalysisId, NameOf(handlers))
                End If
                If handler.InputType Is Nothing OrElse Not ContainsInputType(descriptor.InputTypes, handler.InputType) Then
                    Throw New ArgumentException("Handler input differs from catalog: " & handler.AnalysisId, NameOf(handlers))
                End If
                If Not seen(handler.AnalysisId).Add(handler.InputType) Then
                    Throw New ArgumentException("Duplicate handler for " & handler.AnalysisId & "/" & handler.InputType.Name, NameOf(handlers))
                End If
            Next

            For Each descriptor As IAnalysisDescriptor In byId.Values
                If descriptor.Availability = AnalysisAvailability.ImplementedInCommon Then
                    For Each inputType As Type In descriptor.InputTypes
                        If Not seen(descriptor.Id).Contains(inputType) Then
                            Throw New ArgumentException("Missing handler for " & descriptor.Id & "/" & inputType.Name, NameOf(handlers))
                        End If
                    Next
                End If
            Next
        End Sub

        Private Shared Function ContainsInputType(types As IReadOnlyList(Of Type), candidate As Type) As Boolean
            For Each item As Type In types
                If item Is candidate Then Return True
            Next
            Return False
        End Function

        Private Shared Function BuildHandlers() As IReadOnlyList(Of IAnalysisHandler)
            Dim handlers As IAnalysisHandler() = {
                New TypedAnalysisHandler(Of SpreadsheetRangeData, OneWayAnovaAnalysisOptions, OneWayAnovaApplicationResult)(
                    AnalysisIds.OneWayAnova,
                    Function(input, options) OneWayAnovaApplicationService.Run(input, options),
                    AddressOf WrapAnova),
                New TypedAnalysisHandler(Of GroupedNumericData, OneWayAnovaAnalysisOptions, OneWayAnovaApplicationResult)(
                    AnalysisIds.OneWayAnova,
                    Function(input, options) OneWayAnovaApplicationService.Run(input, options),
                    AddressOf WrapAnova),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, KruskalWallisAnalysisOptions, KruskalWallisApplicationResult)(
                    AnalysisIds.KruskalWallis,
                    Function(input, options, cancellation) KruskalWallisApplicationService.Run(input, options, cancellation),
                    AddressOf WrapKruskalWallis),
                New TypedAnalysisHandler(Of GroupedNumericData, KruskalWallisAnalysisOptions, KruskalWallisApplicationResult)(
                    AnalysisIds.KruskalWallis,
                    Function(input, options, cancellation) KruskalWallisApplicationService.Run(input, options, cancellation),
                    AddressOf WrapKruskalWallis),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, DescriptiveStatisticsAnalysisOptions, DescriptiveStatisticsApplicationResult)(
                    AnalysisIds.DescriptiveStatistics,
                    Function(input, options) DescriptiveStatisticsApplicationService.Run(input, options),
                    AddressOf WrapDescriptive),
                New TypedAnalysisHandler(Of GroupedNumericData, DescriptiveStatisticsAnalysisOptions, DescriptiveStatisticsApplicationResult)(
                    AnalysisIds.DescriptiveStatistics,
                    Function(input, options) DescriptiveStatisticsApplicationService.Run(input, options),
                    AddressOf WrapDescriptive),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, UnpairedTTestAnalysisOptions, UnpairedTTestApplicationResult)(
                    AnalysisIds.UnpairedTTest, Function(input, options) UnpairedTTestApplicationService.Run(input, options), AddressOf WrapUnpaired),
                New TypedAnalysisHandler(Of GroupedNumericData, UnpairedTTestAnalysisOptions, UnpairedTTestApplicationResult)(
                    AnalysisIds.UnpairedTTest, Function(input, options) UnpairedTTestApplicationService.Run(input, options), AddressOf WrapUnpaired),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, MannWhitneyOptions, MannWhitneyApplicationResult)(
                    AnalysisIds.MannWhitney, Function(input, options) MannWhitneyApplicationService.Run(input, options), AddressOf WrapMannWhitney),
                New TypedAnalysisHandler(Of GroupedNumericData, MannWhitneyOptions, MannWhitneyApplicationResult)(
                    AnalysisIds.MannWhitney, Function(input, options) MannWhitneyApplicationService.Run(input, options), AddressOf WrapMannWhitney),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, NormalityAnalysisOptions, NormalityAnalysisResult)(
                    AnalysisIds.NormalityTests, Function(input, options, cancellation) NormalityApplicationService.Run(input, options, cancellation), AddressOf WrapNormality),
                New TypedAnalysisHandler(Of GroupedNumericData, NormalityAnalysisOptions, NormalityAnalysisResult)(
                    AnalysisIds.NormalityTests, Function(input, options, cancellation) NormalityApplicationService.Run(input, options, cancellation), AddressOf WrapNormality),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, UnivariateOutliersOptions, UnivariateOutliersResult)(
                    AnalysisIds.UnivariateOutliers, Function(input, options, cancellation) UnivariateOutliersApplicationService.Run(input, options, cancellation), AddressOf WrapOutliers),
                New TypedAnalysisHandler(Of GroupedNumericData, UnivariateOutliersOptions, UnivariateOutliersResult)(
                    AnalysisIds.UnivariateOutliers, Function(input, options, cancellation) UnivariateOutliersApplicationService.Run(input, options, cancellation), AddressOf WrapOutliers),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, HomogeneityAnalysisOptions, AssumptionAnalysisResult)(
                    AnalysisIds.HomogeneityOfVariance, Function(input, options, cancellation) HomogeneityApplicationService.Run(input, options, cancellation), AddressOf WrapHomogeneity),
                New TypedAnalysisHandler(Of GroupedNumericData, HomogeneityAnalysisOptions, AssumptionAnalysisResult)(
                    AnalysisIds.HomogeneityOfVariance, Function(input, options, cancellation) HomogeneityApplicationService.Run(input, options, cancellation), AddressOf WrapHomogeneity),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, SymmetryAnalysisOptions, AssumptionAnalysisResult)(
                    AnalysisIds.Symmetry, Function(input, options, cancellation) SymmetryApplicationService.Run(input, options, cancellation), AddressOf WrapSymmetry),
                New TypedAnalysisHandler(Of GroupedNumericData, SymmetryAnalysisOptions, AssumptionAnalysisResult)(
                    AnalysisIds.Symmetry, Function(input, options, cancellation) SymmetryApplicationService.Run(input, options, cancellation), AddressOf WrapSymmetry),
                New TypedAnalysisHandler(Of SpreadsheetPairedRangeInput, PairedTTestAnalysisOptions, PairedTTestAnalysisResult)(
                    AnalysisIds.PairedTTest, Function(input, options, cancellation) PairedTTestApplicationService.Run(input, options, cancellation), AddressOf WrapPaired),
                New TypedAnalysisHandler(Of SpreadsheetPairedNumericInput, PairedTTestAnalysisOptions, PairedTTestAnalysisResult)(
                    AnalysisIds.PairedTTest, Function(input, options, cancellation) PairedTTestApplicationService.Run(input, options, cancellation), AddressOf WrapPaired),
                New TypedAnalysisHandler(Of SpreadsheetPairedRangeInput, SpearmanCorrelationAnalysisOptions, SpearmanCorrelationAnalysisResult)(
                    AnalysisIds.SpearmanRankCorrelation, Function(input, options, cancellation) SpearmanCorrelationApplicationService.Run(input, options, cancellation), AddressOf WrapSpearman),
                New TypedAnalysisHandler(Of SpreadsheetPairedNumericInput, SpearmanCorrelationAnalysisOptions, SpearmanCorrelationAnalysisResult)(
                    AnalysisIds.SpearmanRankCorrelation, Function(input, options, cancellation) SpearmanCorrelationApplicationService.Run(input, options, cancellation), AddressOf WrapSpearman),
                New TypedAnalysisHandler(Of SpreadsheetPairedRangeInput, KendallCorrelationAnalysisOptions, KendallCorrelationAnalysisResult)(
                    AnalysisIds.KendallRankCorrelation, Function(input, options, cancellation) KendallCorrelationApplicationService.Run(input, options, cancellation), AddressOf WrapKendallCorrelation),
                New TypedAnalysisHandler(Of SpreadsheetPairedNumericInput, KendallCorrelationAnalysisOptions, KendallCorrelationAnalysisResult)(
                    AnalysisIds.KendallRankCorrelation, Function(input, options, cancellation) KendallCorrelationApplicationService.Run(input, options, cancellation), AddressOf WrapKendallCorrelation),
                New TypedAnalysisHandler(Of SpreadsheetPairedRangeInput, TheilSenAnalysisOptions, TheilSenAnalysisResult)(
                    AnalysisIds.TheilSenSimpleRegression, Function(input, options, cancellation) TheilSenApplicationService.Run(input, options, cancellation), AddressOf WrapTheilSen),
                New TypedAnalysisHandler(Of SpreadsheetPairedNumericInput, TheilSenAnalysisOptions, TheilSenAnalysisResult)(
                    AnalysisIds.TheilSenSimpleRegression, Function(input, options, cancellation) TheilSenApplicationService.Run(input, options, cancellation), AddressOf WrapTheilSen),
                New TypedAnalysisHandler(Of SpreadsheetPairedRangeInput, WilcoxonSignedRankAnalysisOptions, WilcoxonSignedRankAnalysisResult)(
                    AnalysisIds.WilcoxonSignedRank, Function(input, options, cancellation) WilcoxonSignedRankApplicationService.Run(input, options, cancellation), AddressOf WrapWilcoxon),
                New TypedAnalysisHandler(Of SpreadsheetPairedNumericInput, WilcoxonSignedRankAnalysisOptions, WilcoxonSignedRankAnalysisResult)(
                    AnalysisIds.WilcoxonSignedRank, Function(input, options, cancellation) WilcoxonSignedRankApplicationService.Run(input, options, cancellation), AddressOf WrapWilcoxon),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, RepeatedMeasuresAnovaAnalysisOptions, RepeatedMeasuresAnovaAnalysisResult)(
                    AnalysisIds.RepeatedMeasuresAnova, Function(input, options, cancellation) RepeatedMeasuresAnovaApplicationService.Run(PrepareBlocks(input, cancellation), options, cancellation), AddressOf WrapRepeatedMeasures),
                New TypedAnalysisHandler(Of BlockedSubjectPreparation, RepeatedMeasuresAnovaAnalysisOptions, RepeatedMeasuresAnovaAnalysisResult)(
                    AnalysisIds.RepeatedMeasuresAnova, AddressOf RepeatedMeasuresAnovaApplicationService.Run, AddressOf WrapRepeatedMeasures),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, CochranQAnalysisOptions, BlockedOmnibusResult)(
                    AnalysisIds.CochranQ, Function(input, options, cancellation) BlockedOmnibusApplicationService.RunCochran(
                        BlockedOmnibusApplicationService.PrepareRegistered(input, True, cancellation), options, cancellation), AddressOf WrapBlockedOmnibus),
                New TypedAnalysisHandler(Of BlockedSubjectPreparation, CochranQAnalysisOptions, BlockedOmnibusResult)(
                    AnalysisIds.CochranQ, AddressOf BlockedOmnibusApplicationService.RunCochran, AddressOf WrapBlockedOmnibus),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, SkillingsMackAnalysisOptions, BlockedOmnibusResult)(
                    AnalysisIds.SkillingsMack, Function(input, options, cancellation) BlockedOmnibusApplicationService.RunSkillings(
                        BlockedOmnibusApplicationService.PrepareRegistered(input, False, cancellation), options, cancellation), AddressOf WrapBlockedOmnibus),
                New TypedAnalysisHandler(Of BlockedSubjectPreparation, SkillingsMackAnalysisOptions, BlockedOmnibusResult)(
                    AnalysisIds.SkillingsMack, AddressOf BlockedOmnibusApplicationService.RunSkillings, AddressOf WrapBlockedOmnibus),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, LinearModelAnalysisOptions, LinearModelAnalysisResult)(
                    AnalysisIds.LinearModel, AddressOf LinearModelApplicationService.RunRange, AddressOf WrapLinearModel),
                New TypedAnalysisHandler(Of PreparedLinearModelInput, LinearModelAnalysisOptions, LinearModelAnalysisResult)(
                    AnalysisIds.LinearModel, AddressOf LinearModelApplicationService.Run, AddressOf WrapLinearModel),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, GeeAnalysisOptions, GeeAnalysisResult)(
                    AnalysisIds.Gee, AddressOf GeeApplicationService.RunRange, AddressOf WrapGee),
                New TypedAnalysisHandler(Of PreparedGeeInput, GeeAnalysisOptions, GeeAnalysisResult)(
                    AnalysisIds.Gee, AddressOf GeeApplicationService.Run, AddressOf WrapGee),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, MultinomialLogitOptions, CategoricalLogitResult)(
                    AnalysisIds.MultinomialLogit, AddressOf CategoricalLogitApplicationService.RunMultinomialRange, AddressOf WrapCategoricalLogit),
                New TypedAnalysisHandler(Of PreparedCategoricalLogitInput, MultinomialLogitOptions, CategoricalLogitResult)(
                    AnalysisIds.MultinomialLogit, AddressOf CategoricalLogitApplicationService.RunMultinomial, AddressOf WrapCategoricalLogit),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, OrdinalLogitOptions, CategoricalLogitResult)(
                    AnalysisIds.OrdinalLogit, AddressOf CategoricalLogitApplicationService.RunOrdinalRange, AddressOf WrapCategoricalLogit),
                New TypedAnalysisHandler(Of PreparedCategoricalLogitInput, OrdinalLogitOptions, CategoricalLogitResult)(
                    AnalysisIds.OrdinalLogit, AddressOf CategoricalLogitApplicationService.RunOrdinal, AddressOf WrapCategoricalLogit),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, PoissonLogAnalysisOptions, GeneralizedLinearModelResult)(
                    AnalysisIds.PoissonLog, AddressOf PoissonLogApplicationService.RunRange, AddressOf WrapPoissonLog),
                New TypedAnalysisHandler(Of PreparedPoissonLogInput, PoissonLogAnalysisOptions, GeneralizedLinearModelResult)(
                    AnalysisIds.PoissonLog, AddressOf PoissonLogApplicationService.Run, AddressOf WrapPoissonLog),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, GaussianIdentityAnalysisOptions, GaussianIdentityResult)(
                    AnalysisIds.GaussianIdentity, AddressOf GaussianIdentityApplicationService.RunRange, AddressOf WrapGaussianIdentity),
                New TypedAnalysisHandler(Of PreparedGaussianIdentityInput, GaussianIdentityAnalysisOptions, GaussianIdentityResult)(
                    AnalysisIds.GaussianIdentity, AddressOf GaussianIdentityApplicationService.Run, AddressOf WrapGaussianIdentity),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, NegativeBinomial2AnalysisOptions, NegativeBinomial2Result)(
                    AnalysisIds.NegativeBinomial2, AddressOf NegativeBinomial2ApplicationService.RunRange, AddressOf WrapNegativeBinomial2),
                New TypedAnalysisHandler(Of PreparedNegativeBinomial2Input, NegativeBinomial2AnalysisOptions, NegativeBinomial2Result)(
                    AnalysisIds.NegativeBinomial2, AddressOf NegativeBinomial2ApplicationService.Run, AddressOf WrapNegativeBinomial2),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, BinomialGlmAnalysisOptions, BinomialGlmResult)(
                    AnalysisIds.BinomialGlm, AddressOf BinomialGlmApplicationService.RunRange, AddressOf WrapBinomialGlm),
                New TypedAnalysisHandler(Of PreparedBinomialGlmInput, BinomialGlmAnalysisOptions, BinomialGlmResult)(
                    AnalysisIds.BinomialGlm, AddressOf BinomialGlmApplicationService.Run, AddressOf WrapBinomialGlm),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, GammaGlmAnalysisOptions, GammaGlmResult)(
                    AnalysisIds.GammaGlm, AddressOf GammaGlmApplicationService.RunRange, AddressOf WrapGammaGlm),
                New TypedAnalysisHandler(Of PreparedGammaGlmInput, GammaGlmAnalysisOptions, GammaGlmResult)(
                    AnalysisIds.GammaGlm, AddressOf GammaGlmApplicationService.Run, AddressOf WrapGammaGlm),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, ZeroInflatedPoissonAnalysisOptions, ZeroInflatedPoissonResult)(
                    AnalysisIds.ZeroInflatedPoisson, AddressOf ZeroInflatedPoissonApplicationService.RunRange, AddressOf WrapZeroInflatedPoisson),
                New TypedAnalysisHandler(Of PreparedZeroInflatedPoissonInput, ZeroInflatedPoissonAnalysisOptions, ZeroInflatedPoissonResult)(
                    AnalysisIds.ZeroInflatedPoisson, AddressOf ZeroInflatedPoissonApplicationService.Run, AddressOf WrapZeroInflatedPoisson),
                SurvivalRangeHandler(AnalysisIds.KaplanMeier, SpreadsheetAnalysisKind.KaplanMeier, SurvivalAnalysisMode.KaplanMeier),
                SurvivalPreparedHandler(AnalysisIds.KaplanMeier, SpreadsheetAnalysisKind.KaplanMeier, SurvivalAnalysisMode.KaplanMeier),
                SurvivalRangeHandler(AnalysisIds.SurvivalLogRank, SpreadsheetAnalysisKind.SurvivalLogRank, SurvivalAnalysisMode.LogRank),
                SurvivalPreparedHandler(AnalysisIds.SurvivalLogRank, SpreadsheetAnalysisKind.SurvivalLogRank, SurvivalAnalysisMode.LogRank),
                New TypedAnalysisHandler(Of SpreadsheetRangeSetData, CoxAnalysisOptions, CoxAnalysisResult)(
                    AnalysisIds.CoxPh, AddressOf CoxApplicationService.RunRangeSet, AddressOf WrapCox),
                New TypedAnalysisHandler(Of PreparedCoxInput, CoxAnalysisOptions, CoxAnalysisResult)(
                    AnalysisIds.CoxPh, AddressOf CoxApplicationService.Run, AddressOf WrapCox),
                New TypedAnalysisHandler(Of SpreadsheetRangeSetData, CompetingRiskWorksheetOptions, OutputDocument)(
                    AnalysisIds.AalenJohansen, AddressOf CompetingRiskWorksheetWorkflow.RunAalenJohansenRanges,
                    Function(detail) WrapCompetingRisk(SpreadsheetAnalysisKind.AalenJohansen, detail)),
                New TypedAnalysisHandler(Of PreparedCompetingRiskInput, CompetingRiskWorksheetOptions, OutputDocument)(
                    AnalysisIds.AalenJohansen, AddressOf CompetingRiskWorksheetWorkflow.RunAalenJohansen,
                    Function(detail) WrapCompetingRisk(SpreadsheetAnalysisKind.AalenJohansen, detail)),
                New TypedAnalysisHandler(Of SpreadsheetRangeSetData, CompetingRiskWorksheetOptions, OutputDocument)(
                    AnalysisIds.FineGray, AddressOf CompetingRiskWorksheetWorkflow.RunFineGrayRanges,
                    Function(detail) WrapCompetingRisk(SpreadsheetAnalysisKind.FineGray, detail)),
                New TypedAnalysisHandler(Of PreparedFineGrayInput, CompetingRiskWorksheetOptions, OutputDocument)(
                    AnalysisIds.FineGray, AddressOf CompetingRiskWorksheetWorkflow.RunFineGray,
                    Function(detail) WrapCompetingRisk(SpreadsheetAnalysisKind.FineGray, detail)),
                New TypedAnalysisHandler(Of SpreadsheetRangeSetData, MmrmAnalysisOptions, MmrmAnalysisResult)(
                    AnalysisIds.Mmrm, AddressOf MmrmApplicationService.RunRangeSet, AddressOf WrapMmrm),
                New TypedAnalysisHandler(Of PreparedMmrmInput, MmrmAnalysisOptions, MmrmAnalysisResult)(
                    AnalysisIds.Mmrm, AddressOf MmrmApplicationService.Run, AddressOf WrapMmrm),
                New TypedAnalysisHandler(Of SpreadsheetRangeSetData, LmmAnalysisOptions, LmmAnalysisResult)(
                    AnalysisIds.Lmm, AddressOf LmmApplicationService.RunRangeSet, AddressOf WrapLmm),
                New TypedAnalysisHandler(Of PreparedLmmInput, LmmAnalysisOptions, LmmAnalysisResult)(
                    AnalysisIds.Lmm, AddressOf LmmApplicationService.Run, AddressOf WrapLmm),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, FriedmanAnalysisOptions, FriedmanAnalysisResult)(
                    AnalysisIds.Friedman, Function(input, options, cancellation) RunRegisteredFriedman(PrepareBlocks(input, cancellation), options, cancellation), AddressOf WrapFriedman),
                New TypedAnalysisHandler(Of BlockedSubjectPreparation, FriedmanAnalysisOptions, FriedmanAnalysisResult)(
                    AnalysisIds.Friedman, AddressOf RunRegisteredFriedman, AddressOf WrapFriedman),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, TwoByTwoAnalysisOptions, CategoricalAnalysisResult)(
                    AnalysisIds.TwoByTwoTable, Function(input, options, cancellation) TwoByTwoApplicationService.Run(PrepareCounts(input, cancellation), options, cancellation),
                    Function(detail) WrapCategorical(SpreadsheetAnalysisKind.TwoByTwoTable, detail)),
                New TypedAnalysisHandler(Of PreparedContingencyInput, TwoByTwoAnalysisOptions, CategoricalAnalysisResult)(
                    AnalysisIds.TwoByTwoTable, AddressOf TwoByTwoApplicationService.Run, Function(detail) WrapCategorical(SpreadsheetAnalysisKind.TwoByTwoTable, detail)),
                New TypedAnalysisHandler(Of ProportionsRequest, ProportionsAnalysisOptions, CategoricalAnalysisResult)(
                    AnalysisIds.Proportions, AddressOf ProportionsApplicationService.RunRequest, Function(detail) WrapCategorical(SpreadsheetAnalysisKind.Proportions, detail)),
                New TypedAnalysisHandler(Of PreparedProportionsInput, ProportionsAnalysisOptions, CategoricalAnalysisResult)(
                    AnalysisIds.Proportions, AddressOf ProportionsApplicationService.Run, Function(detail) WrapCategorical(SpreadsheetAnalysisKind.Proportions, detail)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, RxCAnalysisOptions, CategoricalAnalysisResult)(
                    AnalysisIds.RxCTable, Function(input, options, cancellation) RxCApplicationService.Run(PrepareCounts(input, cancellation), options, cancellation),
                    Function(detail) WrapCategorical(SpreadsheetAnalysisKind.RxCTable, detail)),
                New TypedAnalysisHandler(Of PreparedContingencyInput, RxCAnalysisOptions, CategoricalAnalysisResult)(
                    AnalysisIds.RxCTable, AddressOf RxCApplicationService.Run, Function(detail) WrapCategorical(SpreadsheetAnalysisKind.RxCTable, detail)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, MantelHaenszelAnalysisOptions, CategoricalAnalysisResult)(
                    AnalysisIds.MantelHaenszel, Function(input, options, cancellation) MantelHaenszelApplicationService.Run(RequirePrepared(MantelHaenszelInput.Prepare(input)), options, cancellation),
                    Function(detail) WrapCategorical(SpreadsheetAnalysisKind.MantelHaenszel, detail)),
                New TypedAnalysisHandler(Of MantelHaenszelInput, MantelHaenszelAnalysisOptions, CategoricalAnalysisResult)(
                    AnalysisIds.MantelHaenszel, AddressOf MantelHaenszelApplicationService.Run, Function(detail) WrapCategorical(SpreadsheetAnalysisKind.MantelHaenszel, detail)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, PassingBablokAnalysisOptions, PassingBablokAnalysisResult)(
                    AnalysisIds.PassingBablok, AddressOf PassingBablokApplicationService.RunRange, AddressOf WrapPassingBablok),
                New TypedAnalysisHandler(Of PreparedAgreementPairs, PassingBablokAnalysisOptions, PassingBablokAnalysisResult)(
                    AnalysisIds.PassingBablok, AddressOf PassingBablokApplicationService.Run, AddressOf WrapPassingBablok),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, DemingAnalysisOptions, DemingAnalysisResult)(
                    AnalysisIds.Deming, AddressOf DemingApplicationService.RunRange, AddressOf WrapDeming),
                New TypedAnalysisHandler(Of PreparedAgreementPairs, DemingAnalysisOptions, DemingAnalysisResult)(
                    AnalysisIds.Deming, AddressOf DemingApplicationService.Run, AddressOf WrapDeming),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, BlandAltmanAnalysisOptions, BlandAltmanAnalysisResult)(
                    AnalysisIds.BlandAltman, AddressOf BlandAltmanApplicationService.RunRange, AddressOf WrapBlandAltman),
                New TypedAnalysisHandler(Of PreparedAgreementPairs, BlandAltmanAnalysisOptions, BlandAltmanAnalysisResult)(
                    AnalysisIds.BlandAltman, AddressOf BlandAltmanApplicationService.Run, AddressOf WrapBlandAltman),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, KappaAnalysisOptions, KappaAnalysisResult)(
                    AnalysisIds.Kappa, AddressOf KappaApplicationService.RunRange, AddressOf WrapKappa),
                New TypedAnalysisHandler(Of PreparedAgreementPairs, KappaAnalysisOptions, KappaAnalysisResult)(
                    AnalysisIds.Kappa, AddressOf KappaApplicationService.Run, AddressOf WrapKappa),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, LinAnalysisOptions, LinAnalysisResult)(
                    AnalysisIds.LinConcordance, AddressOf LinApplicationService.RunRange, AddressOf WrapLin),
                New TypedAnalysisHandler(Of PreparedAgreementPairs, LinAnalysisOptions, LinAnalysisResult)(
                    AnalysisIds.LinConcordance, AddressOf LinApplicationService.Run, AddressOf WrapLin),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, IccAnalysisOptions, IccAnalysisResult)(
                    AnalysisIds.Icc, AddressOf IccApplicationService.RunRange, AddressOf WrapIcc),
                New TypedAnalysisHandler(Of PreparedAgreementIcc, IccAnalysisOptions, IccAnalysisResult)(
                    AnalysisIds.Icc, AddressOf IccApplicationService.Run, AddressOf WrapIcc),
                New TypedAnalysisHandler(Of SampleSizeAnalysisInput, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizePairedTTest, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.PairedT, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizePairedTTest, detail)),
                New TypedAnalysisHandler(Of SampleSizeScalarRequest, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizePairedTTest, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.PairedT, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizePairedTTest, detail)),
                New TypedAnalysisHandler(Of SampleSizeAnalysisInput, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeUnpairedTTest, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.UnpairedT, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeUnpairedTTest, detail)),
                New TypedAnalysisHandler(Of SampleSizeScalarRequest, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeUnpairedTTest, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.UnpairedT, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeUnpairedTTest, detail)),
                New TypedAnalysisHandler(Of SampleSizeAnalysisInput, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeSingleProportion, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.SingleProportion, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeSingleProportion, detail)),
                New TypedAnalysisHandler(Of SampleSizeScalarRequest, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeSingleProportion, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.SingleProportion, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeSingleProportion, detail)),
                New TypedAnalysisHandler(Of SampleSizeAnalysisInput, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeIndependentProportions, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.IndependentProportions, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeIndependentProportions, detail)),
                New TypedAnalysisHandler(Of SampleSizeScalarRequest, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeIndependentProportions, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.IndependentProportions, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeIndependentProportions, detail)),
                New TypedAnalysisHandler(Of SampleSizeAnalysisInput, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeLogRank, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.LogRank, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeLogRank, detail)),
                New TypedAnalysisHandler(Of SampleSizeScalarRequest, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeLogRank, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.LogRank, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeLogRank, detail)),
                New TypedAnalysisHandler(Of SampleSizeAnalysisInput, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeCox, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.Cox, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeCox, detail)),
                New TypedAnalysisHandler(Of SampleSizeScalarRequest, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeCox, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.Cox, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeCox, detail)),
                New TypedAnalysisHandler(Of SampleSizeAnalysisInput, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeIcc, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.Icc, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeIcc, detail)),
                New TypedAnalysisHandler(Of SampleSizeScalarRequest, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeIcc, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.Icc, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeIcc, detail)),
                New TypedAnalysisHandler(Of SampleSizeAnalysisInput, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeBlandAltman, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.BlandAltman, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeBlandAltman, detail)),
                New TypedAnalysisHandler(Of SampleSizeScalarRequest, SampleSizeAnalysisOptions, SampleSizePreparedResult)(
                    AnalysisIds.SampleSizeBlandAltman, Function(input, options, cancellation) SampleSizeApplicationService.Run(input, SampleSizeFamily.BlandAltman, cancellation),
                    Function(detail) WrapSampleSize(SpreadsheetAnalysisKind.SampleSizeBlandAltman, detail)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, DistributionPlotOptions, DistributionPlotResult)(
                    AnalysisIds.Histogram, Function(input, options, token) DistributionPlotApplication.RunRange(input, options, SpreadsheetAnalysisKind.Histogram, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of GroupedNumericData, DistributionPlotOptions, DistributionPlotResult)(
                    AnalysisIds.Histogram, Function(input, options, token) DistributionPlotApplication.Run(input, options, SpreadsheetAnalysisKind.Histogram, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, DistributionPlotOptions, DistributionPlotResult)(
                    AnalysisIds.CategoricalHistogram, Function(input, options, token) DistributionPlotApplication.RunRange(input, options, SpreadsheetAnalysisKind.CategoricalHistogram, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of GroupedNumericData, DistributionPlotOptions, DistributionPlotResult)(
                    AnalysisIds.CategoricalHistogram, Function(input, options, token) DistributionPlotApplication.Run(input, options, SpreadsheetAnalysisKind.CategoricalHistogram, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, DistributionPlotOptions, DistributionPlotResult)(
                    AnalysisIds.BoxAndWhiskers, Function(input, options, token) DistributionPlotApplication.RunRange(input, options, SpreadsheetAnalysisKind.BoxAndWhiskers, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of GroupedNumericData, DistributionPlotOptions, DistributionPlotResult)(
                    AnalysisIds.BoxAndWhiskers, Function(input, options, token) DistributionPlotApplication.Run(input, options, SpreadsheetAnalysisKind.BoxAndWhiskers, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, DistributionPlotOptions, DistributionPlotResult)(
                    AnalysisIds.ViolinPlot, Function(input, options, token) DistributionPlotApplication.RunRange(input, options, SpreadsheetAnalysisKind.ViolinPlot, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of GroupedNumericData, DistributionPlotOptions, DistributionPlotResult)(
                    AnalysisIds.ViolinPlot, Function(input, options, token) DistributionPlotApplication.Run(input, options, SpreadsheetAnalysisKind.ViolinPlot, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of PolarWorksheetInput, PolarWorksheetOptions, PolarWorksheetResult)(
                    AnalysisIds.PolarPlot, AddressOf PolarWorksheetApplication.Run, AddressOf WrapPolar),
                New TypedAnalysisHandler(Of SankeyWorksheetInput, SankeyWorksheetOptions, SankeyWorksheetResult)(
                    AnalysisIds.SankeyPlot, AddressOf SankeyWorksheetApplication.Run, AddressOf WrapSankey),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, DistributionCurveOptions, DistributionPlotResult)(
                    AnalysisIds.CumulativeDistributionPlot, Function(input, options, token) DistributionCurveApplication.RunRange(input, options, SpreadsheetAnalysisKind.CumulativeDistributionPlot, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of GroupedNumericData, DistributionCurveOptions, DistributionPlotResult)(
                    AnalysisIds.CumulativeDistributionPlot, Function(input, options, token) DistributionCurveApplication.Run(input, options, SpreadsheetAnalysisKind.CumulativeDistributionPlot, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, DistributionCurveOptions, DistributionPlotResult)(
                    AnalysisIds.RocCurve, Function(input, options, token) DistributionCurveApplication.RunRange(input, options, SpreadsheetAnalysisKind.RocCurve, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of GroupedNumericData, DistributionCurveOptions, DistributionPlotResult)(
                    AnalysisIds.RocCurve, Function(input, options, token) DistributionCurveApplication.Run(input, options, SpreadsheetAnalysisKind.RocCurve, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, DistributionCurveOptions, DistributionPlotResult)(
                    AnalysisIds.NormalPlot, Function(input, options, token) DistributionCurveApplication.RunRange(input, options, SpreadsheetAnalysisKind.NormalPlot, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of GroupedNumericData, DistributionCurveOptions, DistributionPlotResult)(
                    AnalysisIds.NormalPlot, Function(input, options, token) DistributionCurveApplication.Run(input, options, SpreadsheetAnalysisKind.NormalPlot, token), AddressOf WrapDistribution),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, PcoaAnalysisOptions, OutputDocument)(
                    AnalysisIds.Pcoa, AddressOf PcoaApplicationService.RunReport,
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.Pcoa, detail, detail)),
                New TypedAnalysisHandler(Of PcoaRangeInputs, PcoaAnalysisOptions, OutputDocument)(
                    AnalysisIds.Pcoa, AddressOf PcoaApplicationService.RunRangeReport,
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.Pcoa, detail, detail)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, PcaAnalysisOptions, PcaAnalysisResult)(
                    AnalysisIds.Pca, AddressOf PcaApplicationService.Run,
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.Pca, detail, detail.Output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, FactorInputAnalysisOptions, FactorAnalysisResult)(
                    AnalysisIds.FactorAnalysis, Function(input, options, token)
                        Return FactorApplicationService.Run(input, If(options, New FactorInputAnalysisOptions()), token)
                    End Function,
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.FactorAnalysis, detail, detail.Output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, DiscriminantInputAnalysisOptions, DiscriminantAnalysisResult)(
                    AnalysisIds.DiscriminantAnalysis, Function(input, options, token)
                        Return DiscriminantApplicationService.Run(input, If(options, New DiscriminantInputAnalysisOptions()), token)
                    End Function,
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.DiscriminantAnalysis, detail, detail.Output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeSetData, HotellingAnalysisOptions, HotellingAnalysisResult)(
                    AnalysisIds.Hotelling, AddressOf HotellingApplicationService.Run,
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.Hotelling, detail, detail.Output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, CorrespondenceAnalysisOptions, CorrespondenceAnalysisResult)(
                    AnalysisIds.CorrespondenceAnalysis, Function(input, options, token, progress) CorrespondenceApplicationService.Run(input, options, False, token, progress),
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.CorrespondenceAnalysis, detail, detail.Output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, CorrespondenceAnalysisOptions, CorrespondenceAnalysisResult)(
                    AnalysisIds.MultipleCorrespondenceAnalysis, Function(input, options, token, progress) CorrespondenceApplicationService.Run(input, options, True, token, progress),
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.MultipleCorrespondenceAnalysis, detail, detail.Output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeSetData, ClusteringAnalysisOptions, ClusteringAnalysisResult)(
                    AnalysisIds.KMeans, Function(input, options, token) ClusteringApplicationService.Run(input, options, False, token),
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.KMeans, detail, detail.Output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeSetData, ClusteringAnalysisOptions, ClusteringAnalysisResult)(
                    AnalysisIds.HierarchicalClustering, Function(input, options, token, progress) ClusteringApplicationService.Run(input, options, True, token, progress),
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.HierarchicalClustering, detail, detail.Output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, AncovaOptions, AncovaResult)(
                    AnalysisIds.Ancova, Function(input, options, token)
                        Return AncovaApplicationService.Run(input, If(options, New AncovaOptions()), token)
                    End Function,
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.Ancova, detail, detail.Output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, ManovaOptions, ManovaResult)(
                    AnalysisIds.Manova, Function(input, options, token) ManovaApplicationService.Run(input, If(options, New ManovaOptions()), token),
                    Function(detail) WrapMultivariate(SpreadsheetAnalysisKind.Manova, detail, detail.Output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, SpcWorksheetOptions, OutputDocument)(
                    AnalysisIds.ControlCharts, Function(input, options, token)
                        Return RunProcessChart(input, If(options, New SpcWorksheetOptions()), False, token)
                    End Function,
                    Function(output) WrapMultivariate(SpreadsheetAnalysisKind.ControlCharts, output, output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, SpcWorksheetOptions, OutputDocument)(
                    AnalysisIds.MultivariateControlCharts, Function(input, options, token)
                        Return RunProcessChart(input, If(options, New SpcWorksheetOptions(True)), True, token)
                    End Function,
                    Function(output) WrapMultivariate(SpreadsheetAnalysisKind.MultivariateControlCharts, output, output)),
                New TypedAnalysisHandler(Of SpreadsheetRangeData, PsmAnalysisOptions, OutputDocument)(
                    AnalysisIds.PropensityScoreMatching, Function(input, options, token, progress)
                        Return PsmApplicationService.Run(input, If(options, New PsmAnalysisOptions()), token, progress)
                    End Function,
                    Function(output) WrapMultivariate(SpreadsheetAnalysisKind.PropensityScoreMatching, output, output))
            }
            ValidateRegistrations(AnalysisCatalog.All, handlers)
            Return Array.AsReadOnly(handlers)
        End Function

        Private Shared Function BuildIndex(handlers As IEnumerable(Of IAnalysisHandler)) As Dictionary(Of String, IReadOnlyList(Of IAnalysisHandler))
            Dim mutable As New Dictionary(Of String, List(Of IAnalysisHandler))(StringComparer.Ordinal)
            For Each handler As IAnalysisHandler In handlers
                Dim list As List(Of IAnalysisHandler) = Nothing
                If Not mutable.TryGetValue(handler.AnalysisId, list) Then
                    list = New List(Of IAnalysisHandler)()
                    mutable.Add(handler.AnalysisId, list)
                End If
                list.Add(handler)
            Next
            Dim result As New Dictionary(Of String, IReadOnlyList(Of IAnalysisHandler))(StringComparer.Ordinal)
            For Each pair As KeyValuePair(Of String, List(Of IAnalysisHandler)) In mutable
                result.Add(pair.Key, pair.Value.AsReadOnly())
            Next
            Return result
        End Function

        Private Shared Function WrapAnova(detail As OneWayAnovaApplicationResult) As SpreadsheetAnalysisResult
            Dim metrics As New Dictionary(Of String, Double)(StringComparer.Ordinal) From {
                {AnalysisMetricNames.FStatistic, detail.FStatistic},
                {AnalysisMetricNames.PValue, detail.PValue}
            }
            If detail.HasWelch Then
                metrics(AnalysisMetricNames.WelchFStatistic) = detail.WelchFStatistic
                metrics(AnalysisMetricNames.WelchPValue) = detail.WelchPValue
                metrics(AnalysisMetricNames.WelchDenominatorDf) = detail.WelchDenominatorDf
            End If
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.OneWayAnova, detail.Tables, metrics, detail, SupplementaryWarnings(detail.Supplements))
        End Function

        Private Shared Function WrapKruskalWallis(detail As KruskalWallisApplicationResult) As SpreadsheetAnalysisResult
            Dim metrics As New Dictionary(Of String, Double)(StringComparer.Ordinal) From {
                {AnalysisMetricNames.HStatistic, detail.HStatistic},
                {AnalysisMetricNames.TieCorrectedHStatistic, detail.TieCorrectedHStatistic},
                {AnalysisMetricNames.PValue, detail.PValue},
                {AnalysisMetricNames.TieCorrectedPValue, detail.TieCorrectedPValue}
            }
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.KruskalWallis, detail.Tables, metrics, detail, detail.PostHocWarnings.Concat(SupplementaryWarnings(detail.Supplements)))
        End Function

        Private Shared Function WrapDistribution(detail As DistributionPlotResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(detail.Kind, detail.Tables.ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapPolar(detail As PolarWorksheetResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.PolarPlot, detail.Tables,
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapSankey(detail As SankeyWorksheetResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.SankeyPlot, detail.Tables.ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapMultivariate(kind As SpreadsheetAnalysisKind, detail As Object,
                                                  output As OutputDocument) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(kind,
                output.Artifacts.OfType(Of OutputTableArtifact)().Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail,
                output.Artifacts.OfType(Of OutputDiagnosticArtifact)().Where(Function(item) item.Severity = OutputDiagnosticSeverity.Warning).
                    Select(Function(item) New AnalysisWarning(item.Code, item.Message, item.FieldPath)))
        End Function

        Private Shared Function RunProcessChart(input As SpreadsheetRangeData, options As SpcWorksheetOptions,
                                                multivariate As Boolean, cancellation As CancellationToken) As OutputDocument
            If SpcWorksheetApplicationService.IsMultivariate(options.Chart) <> multivariate Then
                Dim message = If(options.Culture IsNot Nothing AndAlso options.Culture.StartsWith("sk", StringComparison.OrdinalIgnoreCase),
                    "Vyberte typ diagramu z tejto skupiny.", "Choose a chart type from this method group.")
                Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
                    New SpreadsheetValidationIssue("spc-chart-family", SpreadsheetValidationSeverity.[Error], message, "options.chart")}))
            End If
            Return SpcWorksheetApplicationService.Run(input, options, cancellation)
        End Function

        Private Shared Function WrapMannWhitney(detail As MannWhitneyApplicationResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.MannWhitney,
                detail.Tables.Select(Function(t) t.Artifact.Model).ToList(),
                detail.Metrics.ToDictionary(Function(m) m.Key, Function(m) m.Value, StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapUnpaired(detail As UnpairedTTestApplicationResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.UnpairedTTest,
                detail.Tables.Select(Function(t) t.Artifact.Model).ToList(),
                detail.Metrics.ToDictionary(Function(m) m.Key, Function(m) m.Value, StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapNormality(detail As NormalityAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.NormalityTests,
                detail.Tables.Select(Function(t) t.Model).ToList(), New Dictionary(Of String, Double)(StringComparer.Ordinal),
                detail, detail.Warnings)
        End Function

        Private Shared Function WrapOutliers(detail As UnivariateOutliersResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.UnivariateOutliers,
                detail.Tables.Select(Function(t) t.Model).ToList(), New Dictionary(Of String, Double)(StringComparer.Ordinal),
                detail, detail.Warnings)
        End Function

        Private Shared Function WrapHomogeneity(detail As AssumptionAnalysisResult) As SpreadsheetAnalysisResult
            Return WrapAssumption(detail, SpreadsheetAnalysisKind.HomogeneityOfVariance)
        End Function

        Private Shared Function WrapSymmetry(detail As AssumptionAnalysisResult) As SpreadsheetAnalysisResult
            Return WrapAssumption(detail, SpreadsheetAnalysisKind.Symmetry)
        End Function

        Private Shared Function WrapPaired(detail As PairedTTestAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.PairedTTest, detail.Tables.Select(Function(t) t.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapKendallCorrelation(detail As KendallCorrelationAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.KendallRankCorrelation, detail.Tables.Select(Function(t) t.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapTheilSen(detail As TheilSenAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.TheilSenSimpleRegression, detail.Tables.Select(Function(t) t.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapSpearman(detail As SpearmanCorrelationAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.SpearmanRankCorrelation, detail.Tables.Select(Function(t) t.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapWilcoxon(detail As WilcoxonSignedRankAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.WilcoxonSignedRank, detail.Tables.Select(Function(t) t.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function PrepareBlocks(input As SpreadsheetRangeData, cancellation As Threading.CancellationToken) As BlockedSubjectPreparation
            Dim first = input.Rows?.FirstOrDefault()
            Dim header = If(first IsNot Nothing AndAlso first.Count > 0 AndAlso
                first.All(Function(cell) cell IsNot Nothing AndAlso cell.Kind = SpreadsheetCellKind.Text AndAlso
                    Not String.IsNullOrWhiteSpace(cell.TextValue)), SpreadsheetHeaderMode.Required, SpreadsheetHeaderMode.None)
            Dim parsed = BlockedSubjectInputAdapter.PrepareWide(input,
                New SpreadsheetBlockParseOptions With {.MinimumTreatments = 2, .Header = header},
                New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks), cancellation:=cancellation)
            If Not parsed.Success Then Throw New ArgumentException(String.Join(" ", parsed.Validation.Issues.Select(Function(issue) issue.Message)))
            Return parsed.Data
        End Function

        Private Shared Function WrapRepeatedMeasures(detail As RepeatedMeasuresAnovaAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.RepeatedMeasuresAnova,
                detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapBlockedOmnibus(detail As BlockedOmnibusResult) As SpreadsheetAnalysisResult
            Dim kind = If(detail.Method = AnalysisIds.CochranQ, SpreadsheetAnalysisKind.CochranQ, SpreadsheetAnalysisKind.SkillingsMack)
            Return New SpreadsheetAnalysisResult(kind, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapLinearModel(detail As LinearModelAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.LinearModel, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapGee(detail As GeeAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.Gee, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapCategoricalLogit(detail As CategoricalLogitResult) As SpreadsheetAnalysisResult
            Dim kind = If(detail.Input.Options.Kind = CategoricalLogitKind.Ordinal, SpreadsheetAnalysisKind.OrdinalLogit, SpreadsheetAnalysisKind.MultinomialLogit)
            Return New SpreadsheetAnalysisResult(kind, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapPoissonLog(detail As GeneralizedLinearModelResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.PoissonLog, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapGaussianIdentity(detail As GaussianIdentityResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.GaussianIdentity, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapNegativeBinomial2(detail As NegativeBinomial2Result) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.NegativeBinomial2, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapBinomialGlm(detail As BinomialGlmResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.BinomialGlm, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapGammaGlm(detail As GammaGlmResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.GammaGlm, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapZeroInflatedPoisson(detail As ZeroInflatedPoissonResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.ZeroInflatedPoisson, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function SurvivalRangeHandler(id As String, kind As SpreadsheetAnalysisKind,
                                                     mode As SurvivalAnalysisMode) As IAnalysisHandler
            Return New TypedAnalysisHandler(Of SpreadsheetRangeSetData, SurvivalAnalysisOptions, SurvivalAnalysisResult)(
                id, Function(input, options, cancellation) SurvivalApplicationService.RunRangeSet(input, SurvivalOptionsFor(mode, options), cancellation),
                Function(detail) WrapSurvival(kind, detail))
        End Function

        Private Shared Function SurvivalPreparedHandler(id As String, kind As SpreadsheetAnalysisKind,
                                                        mode As SurvivalAnalysisMode) As IAnalysisHandler
            Return New TypedAnalysisHandler(Of PreparedSurvivalInput, SurvivalAnalysisOptions, SurvivalAnalysisResult)(
                id, Function(input, options, cancellation) SurvivalApplicationService.Run(input, SurvivalOptionsFor(mode, options), cancellation),
                Function(detail) WrapSurvival(kind, detail))
        End Function

        Private Shared Function SurvivalOptionsFor(mode As SurvivalAnalysisMode, options As SurvivalAnalysisOptions) As SurvivalAnalysisOptions
            If options Is Nothing Then Return SurvivalAnalysisOptions.Defaults(mode)
            If options.Mode <> mode Then Throw New ArgumentException("Survival options must match the requested analysis.", NameOf(options))
            Return options
        End Function

        Private Shared Function WrapSurvival(kind As SpreadsheetAnalysisKind, detail As SurvivalAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(kind, detail.Document.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Document.Warnings)
        End Function

        Private Shared Function WrapCompetingRisk(kind As SpreadsheetAnalysisKind, detail As OutputDocument) As SpreadsheetAnalysisResult
            Dim diagnostics = detail.Artifacts.OfType(Of OutputDiagnosticArtifact)().ToArray()
            Dim fault = diagnostics.FirstOrDefault(Function(item) item.Severity = OutputDiagnosticSeverity.Fault)
            If fault IsNot Nothing Then
                Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
                    New SpreadsheetValidationIssue(fault.Code, SpreadsheetValidationSeverity.Error, fault.Message, fault.FieldPath)}))
            End If
            Return New SpreadsheetAnalysisResult(kind, detail.Artifacts.OfType(Of OutputTableArtifact)().
                Select(Function(table) table.Model).ToList(), New Dictionary(Of String, Double)(StringComparer.Ordinal), detail,
                diagnostics.Where(Function(item) item.Severity = OutputDiagnosticSeverity.Warning).
                    Select(Function(item) New AnalysisWarning(item.Code, item.Message, item.FieldPath)))
        End Function

        Private Shared Function WrapCox(detail As CoxAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.CoxPh, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail)
        End Function

        Private Shared Function WrapMmrm(detail As MmrmAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.Mmrm, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail)
        End Function

        Private Shared Function WrapLmm(detail As LmmAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.Lmm, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail)
        End Function

        Private Shared Function WrapFriedman(detail As FriedmanAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.Friedman,
                detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function PrepareCounts(input As SpreadsheetRangeData, cancellation As CancellationToken) As PreparedContingencyInput
            Return RequirePrepared(CategoricalInputPreparation.PrepareCounts(input,
                New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = False, .HasRowLabels = False}, cancellation:=cancellation))
        End Function

        Private Shared Function RequirePrepared(Of T As SpreadsheetAnalysisInput)(parsed As SpreadsheetTypedParseResult(Of T)) As T
            If Not parsed.Success Then Throw New ArgumentException(String.Join(" ", parsed.Validation.Issues.Select(Function(issue) issue.Message)))
            Return parsed.Data
        End Function

        Private Shared Function WrapDeming(detail As DemingAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.Deming,
                detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapBlandAltman(detail As BlandAltmanAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.BlandAltman,
                detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapKappa(detail As KappaAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.Kappa, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapLin(detail As LinAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.LinConcordance, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapPassingBablok(detail As PassingBablokAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.PassingBablok,
                detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapSampleSize(kind As SpreadsheetAnalysisKind, detail As SampleSizePreparedResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(kind, SampleSizeTables.Build(detail),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail)
        End Function

        Private Shared Function WrapIcc(detail As IccAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.Icc,
                detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapCategorical(kind As SpreadsheetAnalysisKind, detail As CategoricalAnalysisResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(kind, detail.Tables.Select(Function(table) table.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function RunRegisteredFriedman(input As BlockedSubjectPreparation, options As FriedmanAnalysisOptions,
                                                      cancellation As CancellationToken) As FriedmanAnalysisResult
            Dim selected = If(options, DirectCast(AnalysisCatalog.GetById(AnalysisIds.Friedman).CreateDefaultOptions(), FriedmanAnalysisOptions))
            Return FriedmanApplicationService.Run(input, selected, cancellation)
        End Function

        Private Shared Function WrapAssumption(detail As AssumptionAnalysisResult, kind As SpreadsheetAnalysisKind) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(kind, detail.Tables.Select(Function(t) t.Model).ToList(),
                New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function WrapDescriptive(detail As DescriptiveStatisticsApplicationResult) As SpreadsheetAnalysisResult
            Return New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.DescriptiveStatistics,
                detail.Tables.Select(Function(t) t.Model).ToList(), New Dictionary(Of String, Double)(StringComparer.Ordinal), detail, detail.Warnings)
        End Function

        Private Shared Function SupplementaryWarnings(supplements As GroupedAnalysisSupplementaryResult) As IEnumerable(Of AnalysisWarning)
            If supplements Is Nothing Then Return Array.Empty(Of AnalysisWarning)()
            'Retain report issue order and duplicates. Field paths explicitly refer
            'to the nested report rather than falsely identifying an omnibus cell.
            Return supplements.Report.Validation.Issues.Where(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Warning).
                Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, "supplements.report." & issue.FieldPath)).ToArray()
        End Function
    End Class
