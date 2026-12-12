Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' Windows test assembly only. Core/Common test sources remain unchanged.
' The separate partial declarations below merge their DoNotParallelize attributes
' into the original classes at compile time. Do not copy this file into other projects.
' The parallel profile is opt-in. The normal verification runner is unchanged.
<TestClass, DoNotParallelize>
Public Class WindowsParallelPolicyTests
    Private Const ParallelProfileVariable As String = "BESHSTAT_WINDOWS_SELECTIVE_PARALLEL"

    ' The initial cohort and timing-prioritized extensions are eligible for ClassLevel execution.
    ' Expensive Hsu/Games-Howell classes have explicit method-level serial exclusions.
    ' Add a class here only after reviewing its complete call graph and checking
    ' repeated serial/parallel results. Remove its serial exclusion at the same time.
    Private Shared Function ReviewedClasses() As HashSet(Of Type)
        Return New HashSet(Of Type)(New Type() {
            GetType(AgreementWorkflowTests),
            GetType(AndersonDarlingCalibrationTests),
            GetType(AndersonDarlingReportTests),
            GetType(AssumptionReportAdapterTests),
            GetType(ChartSemanticDescriptionTests),
            GetType(ComparisonChartGeometryTests),
            GetType(ComparisonSemanticDescriptionTests),
            GetType(ConfidenceIntervalSnapshotTests),
            GetType(ConstantAssumptionReportTests),
            GetType(ConstantDescriptiveTests),
            GetType(ControlChartPreparationTests),
            GetType(ControlChartRenderingTests),
            GetType(CornfieldNumericalTests),
            GetType(CornfieldReportTests),
            GetType(DescriptiveChartDirectionTests),
            GetType(Distributions_Tests),
            GetType(DunnettPlotTests),
            GetType(DunnettPreparationTests),
            GetType(DunnettTests),
            GetType(EquivalenceNonInferiorityMethods_Tests),
            GetType(FittedNormalKsTests),
            GetType(GamesHowellScalabilityTests),
            GetType(GamesHowellWorkflowTests),
            GetType(GeeWeightedFullStructureReferenceTests),
            GetType(GeeWorkflowBaselines),
            GetType(GrubbsFirstObservationTests),
            GetType(GrubbsResultTests),
            GetType(HsuMcbTests),
            GetType(KolmogorovSmirnovInferenceReportTests),
            GetType(KolmogorovSmirnovTests),
            GetType(LegacyComparisonLabelTests),
            GetType(Matrix_Array_Utilities_Tests),
            GetType(Matrix_Basic_Operations_Tests),
            GetType(Matrix_Decomposition_Tests),
            GetType(Matrix_Factorization_Tests),
            GetType(Matrix_Statistics_Tests),
            GetType(MatrixMult_Tests),
            GetType(MixedModelFittingFitParityTests),
            GetType(MixedModelFittingFittingTests),
            GetType(MixedModelKRFiniteDifferenceDerivativeValidationTests),
            GetType(MixedModelPostEstimationPostEstimationTests),
            GetType(MultivariateClusteringTests),
            GetType(MultivariateControlChartPreparationTests),
            GetType(MultivariateControlChartProjectionTests),
            GetType(MultivariateConversionTests),
            GetType(MultivariateGeometryTests),
            GetType(MultivariateSelectionTests),
            GetType(PairedDifferencePlotTests),
            GetType(PolarAndControlChartBoundsTests),
            GetType(PortableFeatureTransportTests),
            GetType(PortableIntegerTokenTests),
            GetType(PropensityScoreWorkflowTests),
            GetType(ROC_Tests),
            GetType(SharedOutputPlanTests),
            GetType(ShapiroWilkReportTests),
            GetType(ShapiroWilkTailTests),
            GetType(SpcCapabilityTests),
            GetType(SpcModelsStatisticsEngineTests),
            GetType(SpcMultivariateTests),
            GetType(SpcResultTablesAndDispatchTests),
            GetType(SpcRuleEvaluatorTests),
            GetType(SpcShewhartChartTests),
            GetType(SpcTimeWeightedChartTests),
            GetType(SpecialtyChartCompletionPreparationTests),
            GetType(SpecialtyPlotGeometryCompatibilityTests),
            GetType(StatFunc_Tests),
            GetType(SurvivalControlChartPresentationTests),
            GetType(SurvivalWorkflowWorkflowTests),
            GetType(ViolinDataCompatibilityTests),
            GetType(WindowsRuntimeHarnessTests)
        })
    End Function

    <AssemblyInitialize>
    Public Shared Sub ValidateBeforeSelectiveParallelRun(context As TestContext)
        ' Runsettings launches a testhost with this marker only in the opt-in profile.
        ' Keep ordinary serial runs and the existing verification infrastructure usable.
        If String.Equals(Environment.GetEnvironmentVariable(ParallelProfileVariable),
                         "1", StringComparison.Ordinal) Then
            ValidatePolicy()
            For Each captureVariable As String In {"BESH_DUNNETT_SCENES", "BESH_MCB_CAPTURE", "BESH_TYPED_CAPTURE",
                                                     "BESH_DUNNETT_CAPTURE", "BESH_DUNNETT_PROBABILITIES", "BESHSTAT_04A12_CAPTURE"}
                If Not String.IsNullOrEmpty(Environment.GetEnvironmentVariable(captureVariable)) Then
                    Throw New InvalidOperationException("Use test.serial.runsettings for historical reference capture: " & captureVariable & " is set.")
                End If
            Next
            context.WriteLine("BESHStatNG Windows selective parallel policy: " & ReviewedClasses().Count.ToString() & " reviewed classes; other test classes must be serial.")
        End If
    End Sub

    <TestMethod>
    Public Sub EveryTestClassIsReviewedOrExplicitlySerial()
        ValidatePolicy()
    End Sub

    Private Shared Sub ValidatePolicy()
        Dim reviewed = ReviewedClasses()
        Dim found As New HashSet(Of Type)()
        Dim errors As New List(Of String)()
        Dim assembly = GetType(WindowsParallelPolicyTests).Assembly
        For Each candidate As Type In assembly.GetTypes()
            ' A Friend helper Module in MatrixTests.vb has TestClass metadata but
            ' is a standard VB module and is not an executable test class.
            If Not candidate.IsClass OrElse candidate.IsAbstract OrElse
                candidate.IsDefined(GetType(Global.Microsoft.VisualBasic.CompilerServices.StandardModuleAttribute), False) OrElse
                Not candidate.IsDefined(GetType(TestClassAttribute), True) Then Continue For

            found.Add(candidate)
            Dim serialOnly As Boolean = candidate.IsDefined(GetType(DoNotParallelizeAttribute), True)
            If reviewed.Contains(candidate) Then
                If serialOnly Then errors.Add(candidate.FullName & ": reviewed class is still marked DoNotParallelize.")
            ElseIf Not serialOnly Then
                errors.Add(candidate.FullName & ": unreviewed class must have DoNotParallelize.")
            End If
        Next
        For Each candidate As Type In reviewed
            If Not found.Contains(candidate) Then
                errors.Add(candidate.FullName & ": reviewed class was not found as a concrete MSTest class.")
            End If
        Next
        ' These exceptions must be real attributes on the compiled methods; the guard
        ' deliberately fails closed if any linked source change is absent.
        RequireSerialMethods(GetType(HsuMcbTests), errors,
                             NameOf(HsuMcbTests.BalancedCalibrationProjectionAndClosedZeroBounds),
                             NameOf(HsuMcbTests.DeclaredEngineeringDomainAndCumulativeBudget),
                             NameOf(HsuMcbTests.ActiveQuadratureCancellationAndIndependentWorkTimeDomainLimits))
        RequireSerialMethods(GetType(GamesHowellWorkflowTests), errors,
                             NameOf(GamesHowellWorkflowTests.ModelRetryClearsUnavailableCancelledAndPreviousGamesHowellState),
                             NameOf(GamesHowellWorkflowTests.InvalidWholeDataAndCancellationAreNotMethodOnlySuccess),
                             NameOf(GamesHowellWorkflowTests.OriginalReferenceWorkLimitStillKeepsOtherGuiResults))
        RequireSerialMethods(GetType(GamesHowellScalabilityTests), errors,
                             NameOf(GamesHowellScalabilityTests.OriginalReferenceWorkIsRetainedWhileDefaultEliminatesNumericalWork),
                             NameOf(GamesHowellScalabilityTests.DensityCacheOffKeepsScientificBitsAndCannotBypassExplicitBudget),
                             NameOf(GamesHowellScalabilityTests.BoundaryDecisionUsesOriginalCalibrationWithoutPublishingPartialPairs),
                             NameOf(GamesHowellScalabilityTests.RequestDensityCacheIsBoundedClearableAndCancellableOnHits),
                             NameOf(GamesHowellScalabilityTests.IndependentConcurrentRequestsHaveNoSharedDensityOrInferenceState),
                             NameOf(GamesHowellScalabilityTests.ActiveCancellationDiscardsTheRequestAndAllowsAFreshCompleteFamily))
        RequireSerialMethods(GetType(SurvivalWorkflowWorkflowTests), errors,
                             NameOf(SurvivalWorkflowWorkflowTests.CoxConvergenceFaultAndCallbackSemanticsAreTruthful))
        If errors.Count > 0 Then
            Throw New InvalidOperationException(
                "Windows parallel policy rejected this assembly. Use the serial profile and mark unreviewed classes DoNotParallelize." &
                Environment.NewLine & String.Join(Environment.NewLine, errors.OrderBy(Function(message) message)))
        End If
    End Sub

    Private Shared Sub RequireSerialMethods(owner As Type, errors As List(Of String), ParamArray names As String())
        For Each name As String In names
            Dim method = owner.GetMethod(name)
            If method Is Nothing OrElse Not method.IsDefined(GetType(DoNotParallelizeAttribute), False) Then
                errors.Add(owner.Name & "." & name & ": shared-state or timing-sensitive test must have DoNotParallelize.")
            End If
        Next
    End Sub
End Class

' The following classes are serial-only in BESHStatNG.Test. Some may eventually
' be admitted to parallel execution after additional source and runtime review.
' Explicit class-level DoNotParallelize attributes in linked source are not repeated.
' Stage 3 extension: 259 Windows-only class exclusions remain here.

<DoNotParallelize>
Partial Public Class AcquisitionAdapterTests
End Class

<DoNotParallelize>
Partial Public Class AgreementPlanningTests
End Class

<DoNotParallelize>
Partial Public Class AgreementProtocolTests
End Class

<DoNotParallelize>
Partial Public Class SampleSizeScalarFrameworkTests
End Class

<DoNotParallelize>
Partial Public Class AgreementWorkflowAdapterTests
End Class

<DoNotParallelize>
Partial Public Class AnovaProjectionReconciliationTests
End Class

<DoNotParallelize>
Partial Public Class AnovaWorkflowAdapterTests
End Class

<DoNotParallelize>
Partial Public Class AssumptionsUdfTests
End Class

<DoNotParallelize>
Partial Public Class BinaryClassificationReportingTests
End Class

<DoNotParallelize>
Partial Public Class BlockedSubjectPreparationTests
End Class

<DoNotParallelize>
Partial Public Class BlockedSubjectWindowsTests
End Class

<DoNotParallelize>
Partial Public Class BoxAndHistogramDataCompatibilityTests
End Class

<DoNotParallelize>
Partial Public Class BulletChartFacadeTests
End Class

<DoNotParallelize>
Partial Public Class CA_Tests
End Class

<DoNotParallelize>
Partial Public Class CategoricalHistogramFacadeTests
End Class

<DoNotParallelize>
Partial Public Class CategoricalNativePreparationTests
End Class

<DoNotParallelize>
Partial Public Class CategoricalPreparationTests
End Class

<DoNotParallelize>
Partial Public Class CategoricalSurvivalUdfHelpersTests
End Class

<DoNotParallelize>
Partial Public Class ChartAccessibilityCommandTests
End Class

<DoNotParallelize>
Partial Public Class ChartAxisScalingFacadeTests
End Class

<DoNotParallelize>
Partial Public Class ChartDistributionAccessibilityTests
End Class

<DoNotParallelize>
Partial Public Class ChartDistributionSemanticTests
End Class

<DoNotParallelize>
Partial Public Class ChartPaletteTests
End Class

<DoNotParallelize>
Partial Public Class ChartSemanticCommandTests
End Class

<DoNotParallelize>
Partial Public Class ClassificationReportGenericUdfTests
End Class

<DoNotParallelize>
Partial Public Class ClusterAnalysisTests
End Class

<DoNotParallelize>
Partial Public Class CochranPlotAdapterTests
End Class

<DoNotParallelize>
Partial Public Class CochranPlotTests
End Class

<DoNotParallelize>
Partial Public Class CochranTests
End Class

<DoNotParallelize>
Partial Public Class ComparisonChartAdapterTests
End Class

<DoNotParallelize>
Partial Public Class ComparisonChartTests
End Class

<DoNotParallelize>
Partial Public Class CompositeOutputPlanTests
End Class

<DoNotParallelize>
Partial Public Class ContingencyAdapterTests
End Class

<DoNotParallelize>
Partial Public Class ContingencyForestPlotTests
End Class

<DoNotParallelize>
Partial Public Class ControlChartAcquisitionTests
End Class

<DoNotParallelize>
Partial Public Class ControlChartPreparationAdapterTests
End Class

<DoNotParallelize>
Partial Public Class ControlChartRenderingAdapterTests
End Class

<DoNotParallelize>
Partial Public Class ConvexHullPlotFacadeTests
End Class

<DoNotParallelize>
Partial Public Class CoreUtilityForwarderTests
End Class

<DoNotParallelize>
Partial Public Class CornfieldAdapterTests
End Class

<DoNotParallelize>
Partial Public Class CorrespondenceChartAvailabilityTests
End Class

<DoNotParallelize>
Partial Public Class CoxUdfTests
End Class

<DoNotParallelize>
Partial Public Class CumulativeDistributionPlotTests
End Class

<DoNotParallelize>
Partial Public Class DataObjPreparationTests
End Class

<DoNotParallelize>
Partial Public Class DetrendedNormalChartDetrendedAdapterTests
End Class

<DoNotParallelize>
Partial Public Class DetrendedNormalChartRunSeamTests
End Class

<DoNotParallelize>
Partial Public Class DiagnosticAdapterTests
End Class

<DoNotParallelize>
Partial Public Class DirectMatrixContractTests
End Class

<DoNotParallelize>
Partial Public Class DiscriminantAnalysisTests
End Class

<DoNotParallelize>
Partial Public Class DistributionPlotDataAdapterTests
End Class

<DoNotParallelize>
Partial Public Class DistributionUdfTests
End Class

<DoNotParallelize>
Partial Public Class DocumentLifecycleAdapterTests
End Class

<DoNotParallelize>
Partial Public Class DumbbellPlotFacadeTests
End Class

<DoNotParallelize>
Partial Public Class DunnettInputFollowupTests
End Class

<DoNotParallelize>
Partial Public Class DunnettMcpFollowupTests
End Class

<DoNotParallelize>
Partial Public Class DunnettPlotAdapterTests
End Class

<DoNotParallelize>
Partial Public Class DunnettPreparationAdapterTests
End Class

<DoNotParallelize>
Partial Public Class ExecutionAdapterTests
End Class

<DoNotParallelize>
Partial Public Class ExtendedRegressionAdapterTests
End Class

<DoNotParallelize>
Partial Public Class ExtendedRegressionBaselines
End Class

<DoNotParallelize>
Partial Public Class ExtendedRegressionDefectTests
End Class

<DoNotParallelize>
Partial Public Class ExtendedRegressionPolicyTests
End Class

<DoNotParallelize>
Partial Public Class FactorAnalysisTests
End Class

<DoNotParallelize>
Partial Public Class FormSelectionGenerationTests
End Class

<DoNotParallelize>
Partial Public Class FriedmanNemenyiAdapterTests
End Class

<DoNotParallelize>
Partial Public Class FriedmanPlotsAdapterTests
End Class

<DoNotParallelize>
Partial Public Class FriedmanSumRankReportAdapterTests
End Class

<DoNotParallelize>
Partial Public Class GeeWorkflowAdapterTests
End Class

<DoNotParallelize>
Partial Public Class GeeWorkflowFailureAndProvenanceTests
End Class

<DoNotParallelize>
Partial Public Class GeeWorkflowPolicyTests
End Class

<DoNotParallelize>
Partial Public Class GeeWorkflowSemanticTests
End Class

<DoNotParallelize>
Partial Public Class GlmFitLifecycleTests
End Class

<DoNotParallelize>
Partial Public Class GraphicsFoundationsCompatibilityTests
End Class

<DoNotParallelize>
Partial Public Class GrubbsAdmissionTests
End Class

<DoNotParallelize>
Partial Public Class GrubbsCandidateSemanticTests
End Class

<DoNotParallelize>
Partial Public Class GrubbsConsumerTests
End Class

<DoNotParallelize>
Partial Public Class GrubbsPlotTests
End Class

<DoNotParallelize>
Partial Public Class HeaderDiscoveryAcquisitionTests
End Class

<DoNotParallelize>
Partial Public Class HelpMetadataTests
End Class

<DoNotParallelize>
Partial Public Class HistogramBinningFacadeTests
End Class

<DoNotParallelize>
Partial Public Class HistogramBoundaryAdapterTests
End Class

<DoNotParallelize>
Partial Public Class HistogramRenderCommandTests
End Class

<DoNotParallelize>
Partial Public Class HistogramUdfOptionTests
End Class

<DoNotParallelize>
Partial Public Class HistogramUdfPreparationTests
End Class

<DoNotParallelize>
Partial Public Class HsuMcbPlotAdapterTests
End Class

<DoNotParallelize>
Partial Public Class HsuMcbPlotTests
End Class

<DoNotParallelize>
Partial Public Class HsuMcbPreparationAdapterTests
End Class

<DoNotParallelize>
Partial Public Class HsuMcbPreparationTests
End Class

<DoNotParallelize>
Partial Public Class IndependentMeanWorkflowTests
End Class

<DoNotParallelize>
Partial Public Class KiteChartFacadeTests
End Class

<DoNotParallelize>
Partial Public Class KolmogorovSmirnovChartPreparationTests
End Class

<DoNotParallelize>
Partial Public Class KolmogorovSmirnovNormalityReportTests
End Class

<DoNotParallelize>
Partial Public Class KolmogorovSmirnovPlotOutputTests
End Class

<DoNotParallelize>
Partial Public Class KolmogorovSmirnovPlotRendererTests
End Class

<DoNotParallelize>
Partial Public Class KolmogorovSmirnovPlotTests
End Class

<DoNotParallelize>
Partial Public Class LMMKenwardRogerPbkrtestScalarAndFReferenceTests
End Class

<DoNotParallelize>
Partial Public Class LMMRandomInterceptKRAgainstRReferenceTests
End Class

<DoNotParallelize>
Partial Public Class LMMRandomSlopeSleepstudyKRAgainstPbkrtestReferenceTests
End Class

<DoNotParallelize>
Partial Public Class LMMRandomSlopeSleepstudyUnbalancedKRValidationTests
End Class

<DoNotParallelize>
Partial Public Class LadderPlotFacadeTests
End Class

<DoNotParallelize>
Partial Public Class LegacyChartAccessibilityTests
End Class

<DoNotParallelize>
Partial Public Class LegacyChartSemanticTests
End Class

<DoNotParallelize>
Partial Public Class LegacyComparisonIdentityRouteTests
End Class

<DoNotParallelize>
Partial Public Class LinearBinomialInputBoundaryTests
End Class

<DoNotParallelize>
Partial Public Class LinearBinomialRegressionAdapterTests
End Class

<DoNotParallelize>
Partial Public Class LinearBinomialRegressionBaselines
End Class

<DoNotParallelize>
Partial Public Class LinearBinomialRegressionPolicyTests
End Class

<DoNotParallelize>
Partial Public Class LinearModelUdfTests
End Class

<DoNotParallelize>
Partial Public Class MMRMKenwardRogerMulticovariateReferenceTests
End Class

<DoNotParallelize>
Partial Public Class MMRMMulticovariateMissingKRInternalIngredientParityTests
End Class

<DoNotParallelize>
Partial Public Class MMRMMulticovariateMissingReferenceTests
End Class

<DoNotParallelize>
Partial Public Class MMRMOrthodontKRAgainstRReferenceTests
End Class

<DoNotParallelize>
Partial Public Class MMRMOrthodontPostEstimationTests
End Class

<DoNotParallelize>
Partial Public Class MMRMPostEstimationModule_Tests
End Class

<DoNotParallelize>
Partial Public Class MMRMReferenceGridAugmentedCsvTests
End Class

<DoNotParallelize>
Partial Public Class MannWhitneyAdmissionTests
End Class

<DoNotParallelize>
Partial Public Class MannWhitneyChartAdapterTests
End Class

<DoNotParallelize>
Partial Public Class MannWhitneyTests
End Class

<DoNotParallelize>
Partial Public Class MannWhitneyWorkflowTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelAnalyticGradientTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelCovarianceParameterScaleTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelFittingAdapterTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelFormulaServiceTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelHypothesisBuilderTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelInferenceWorkspaceCleanupTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelKRFiniteDifferenceOptionContractTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelKRPostEstimationModelReferenceTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelKRSecondDerivativeTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelKRValidationTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelKRWorkspaceEngineTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelKenwardRogerBackendTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelKenwardRogerFixedEffectInferenceIntegrationTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelKenwardRogerInferenceTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelKenwardRogerMultiDfInferenceTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelKenwardRogerPerformanceAndNumericalHardeningTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelLmmUdfExtractorTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelMmrmUdfExtractorTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelObservationAxisTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelPostEstimationAdapterTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelPostEstimationKRLinearInferenceTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelPostEstimation_Tests
End Class

<DoNotParallelize>
Partial Public Class MixedModelReferenceGridTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelReferenceTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelResultKRTermLevelWrapResultsTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelRowOrderTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelSmokeTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelWorkflowAdapterTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelWorkflowBaselines
End Class

<DoNotParallelize>
Partial Public Class MixedModelWorkflowReportTests
End Class

<DoNotParallelize>
Partial Public Class MixedModelWorkflowWorkflowTests
End Class

<DoNotParallelize>
Partial Public Class ModelInputAcquisitionTests
End Class

<DoNotParallelize>
Partial Public Class ModelReportPrecisionTests
End Class

<DoNotParallelize>
Partial Public Class ModelReportProjectionPrecisionTests
End Class

<DoNotParallelize>
Partial Public Class ModelReportingHandleUdfTests
End Class

<DoNotParallelize>
Partial Public Class MultinomialLogitModel_Tests
End Class

<DoNotParallelize>
Partial Public Class MultinomialLogitUdfTests
End Class

<DoNotParallelize>
Partial Public Class MultivariateChartAdapterTests
End Class

<DoNotParallelize>
Partial Public Class MultivariateClusteringAdapterTests
End Class

<DoNotParallelize>
Partial Public Class MultivariateControlChartPreparationAdapterTests
End Class

<DoNotParallelize>
Partial Public Class MultivariateControlChartProjectionAdapterTests
End Class

<DoNotParallelize>
Partial Public Class MultivariateConversionAdapterTests
End Class

<DoNotParallelize>
Partial Public Class MultivariateOutputAdapterTests
End Class

<DoNotParallelize>
Partial Public Class MultivariateOutputTests
End Class

<DoNotParallelize>
Partial Public Class MultivariatePlotDataAdapterTests
End Class

<DoNotParallelize>
Partial Public Class MultivariatePlotInputAcquisitionTests
End Class

<DoNotParallelize>
Partial Public Class MultivariateSelectionAdapterTests
End Class

<DoNotParallelize>
Partial Public Class NonparametricUdfTests
End Class

<DoNotParallelize>
Partial Public Class NormalPlotGeometryTests
End Class

<DoNotParallelize>
Partial Public Class NormalRocPlotAdapterTests
End Class

<DoNotParallelize>
Partial Public Class NormalRocPlotSourceIdentityTests
End Class

<DoNotParallelize>
Partial Public Class OddsRatioSnapshotTests
End Class

<DoNotParallelize>
Partial Public Class OptionalChartDestinationBaselineTests
End Class

<DoNotParallelize>
Partial Public Class OrderedPlotGroupsTests
End Class

<DoNotParallelize>
Partial Public Class OrdinalLogitModel_Tests
End Class

<DoNotParallelize>
Partial Public Class OrdinalLogitUdfTests
End Class

<DoNotParallelize>
Partial Public Class OrdinalPlotRouteTests
End Class

<DoNotParallelize>
Partial Public Class OrdinalReportPlotTests
End Class

<DoNotParallelize>
Partial Public Class OrdinalResultTests
End Class

<DoNotParallelize>
Partial Public Class OutputPresentationAdapterTests
End Class

<DoNotParallelize>
Partial Public Class OutputPresentationPresentationTests
End Class

<DoNotParallelize>
Partial Public Class OutputPresentationSafetyAndAxisTests
End Class

<DoNotParallelize>
Partial Public Class OwnedStatisticalPlotOutputTests
End Class

<DoNotParallelize>
Partial Public Class PairedBlockAdapterTests
End Class

<DoNotParallelize>
Partial Public Class PairedDifferencePlotAdapterTests
End Class

<DoNotParallelize>
Partial Public Class PairedRangeAcquisitionTests
End Class

<DoNotParallelize>
Partial Public Class ParametricUdfTests
End Class

<DoNotParallelize>
Partial Public Class Parametric_Tests
End Class

<DoNotParallelize>
Partial Public Class PcaTests
End Class

<DoNotParallelize>
Partial Public Class PhysicalImporterTests
End Class

<DoNotParallelize>
Partial Public Class PolarPlotFacadeTests
End Class

<DoNotParallelize>
Partial Public Class PortableCochranTransportTests
End Class

<DoNotParallelize>
Partial Public Class PortableDistributionTransportTests
End Class

<DoNotParallelize>
Partial Public Class PortableFriedmanTransportTests
End Class

<DoNotParallelize>
Partial Public Class PortableIntervalTransportTests
End Class

<DoNotParallelize>
Partial Public Class PortableKolmogorovSmirnovTransportTests
End Class

<DoNotParallelize>
Partial Public Class PortableMetricTransportTests
End Class

<DoNotParallelize>
Partial Public Class PortableNamespaceOwnershipTests
End Class

<DoNotParallelize>
Partial Public Class PortableNormalPlotTransportTests
End Class

<DoNotParallelize>
Partial Public Class PortableOutputLegacyTests
End Class

<DoNotParallelize>
Partial Public Class PortableSpcMultivariateTransportTests
End Class

<DoNotParallelize>
Partial Public Class PortableSurvivalControlTransportTests
End Class

<DoNotParallelize>
Partial Public Class PortableWireIdentityTests
End Class

<DoNotParallelize>
Partial Public Class PreferenceAdapterTests
End Class

<DoNotParallelize>
Partial Public Class PriorWeightedGlmReferenceTests
End Class

<DoNotParallelize>
Partial Public Class PropensityScoreWorkflowAdapterTests
End Class

<DoNotParallelize>
Partial Public Class ProspectiveChartSemanticTests
End Class

<DoNotParallelize>
Partial Public Class PsmCapabilityContractTests
End Class

<DoNotParallelize>
Partial Public Class RatioPlotRouteTests
End Class

<DoNotParallelize>
Partial Public Class RatioReportPlotTests
End Class

<DoNotParallelize>
Partial Public Class RawHistogramTests
End Class

<DoNotParallelize>
Partial Public Class RefEditFormAcquisitionTests
End Class

<DoNotParallelize>
Partial Public Class RefEditInputOwnerTests
End Class

<DoNotParallelize>
Partial Public Class ReferenceFixtureLinesTests
End Class

<DoNotParallelize>
Partial Public Class RegressionEffectsTests
End Class

<DoNotParallelize>
Partial Public Class RegressionFormulaUdfTests
End Class

<DoNotParallelize>
Partial Public Class RegressionInputBoundaryTests
End Class

<DoNotParallelize>
Partial Public Class RegressionWorkflowAdapterTests
End Class

<DoNotParallelize>
Partial Public Class RegressionWorkflowBaselines
End Class

<DoNotParallelize>
Partial Public Class RegressionWorkflowPolicyTests
End Class

<DoNotParallelize>
Partial Public Class RocGeometryTests
End Class

<DoNotParallelize>
Partial Public Class SampleSizeUdfTests
End Class

<DoNotParallelize>
Partial Public Class SankeyPlotFacadeTests
End Class

<DoNotParallelize>
Partial Public Class SpcRuleTextPolicyTests
End Class

<DoNotParallelize>
Partial Public Class SpecialtyChartAdapterTests
End Class

<DoNotParallelize>
Partial Public Class SpecialtyChartCompletionLegendTests
End Class

<DoNotParallelize>
Partial Public Class SpecialtyChartCompletionNativeStateTests
End Class

<DoNotParallelize>
Partial Public Class SpecialtyChartCompletionSeriesTests
End Class

<DoNotParallelize>
Partial Public Class SpecialtyChartLoveTests
End Class

<DoNotParallelize>
Partial Public Class SpecialtyShapeGeometryTests
End Class

<DoNotParallelize>
Partial Public Class SpreadsheetTransportAdapterTests
End Class

<DoNotParallelize>
Partial Public Class SpreadsheetTransportLeaseTests
End Class

<DoNotParallelize>
Partial Public Class StandardBoxPlotCommandTests
End Class

<DoNotParallelize>
Partial Public Class StatisticalOutputSessionTests
End Class

<DoNotParallelize>
Partial Public Class StatisticalPlotAdapterTests
End Class

<DoNotParallelize>
Partial Public Class StatisticalPlotDataAdapterTests
End Class

<DoNotParallelize>
Partial Public Class StatisticalPlotTests
End Class

<DoNotParallelize>
Partial Public Class SurvivalControlChartAdapterTests
End Class

<DoNotParallelize>
Partial Public Class SurvivalControlChartGeometryTests
End Class

<DoNotParallelize>
Partial Public Class SurvivalUdfTests
End Class

<DoNotParallelize>
Partial Public Class SurvivalWorkflowAdapterTests
End Class

<DoNotParallelize>
Partial Public Class SurvivalWorkflowBaselines
End Class

<DoNotParallelize>
Partial Public Class SurvivalWorkflowReferenceTests
End Class

<DoNotParallelize>
Partial Public Class TestRepositoryFilesTests
End Class

<DoNotParallelize>
Partial Public Class UdfHelpersTests
End Class

<DoNotParallelize>
Partial Public Class UdfImportFacadeTests
End Class

<DoNotParallelize>
Partial Public Class UdfInputBoundaryTests
End Class

<DoNotParallelize>
Partial Public Class UdfInputPolicyTests
End Class

<DoNotParallelize>
Partial Public Class UdfPreparationAdapterTests
End Class

<DoNotParallelize>
Partial Public Class UnivariateSelectionAdapterTests
End Class

<DoNotParallelize>
Partial Public Class ViolinConnectionsAdapterTests
End Class

<DoNotParallelize>
Partial Public Class ViolinIdentifierAcquisitionTests
End Class

<DoNotParallelize>
Partial Public Class ViolinPlotFacadeTests
End Class

<DoNotParallelize>
Partial Public Class WeightedLogrankWorkflowTests
End Class

<DoNotParallelize>
Partial Public Class WholeColumnImportPlanningTests
End Class

<DoNotParallelize>
Partial Public Class WholeColumnPlotInputTests
End Class

<DoNotParallelize>
Partial Public Class WholeColumnTableFormTests
End Class

<DoNotParallelize>
Partial Public Class WorkflowCompletionAdapterTests
End Class

<DoNotParallelize>
Partial Public Class XyzAndScatterGeometryCompatibilityTests
End Class
