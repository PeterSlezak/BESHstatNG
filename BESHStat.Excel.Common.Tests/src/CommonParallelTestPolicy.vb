Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' Standalone Common test assembly only (SDK default compile items).
' Do not link this file into BESHStatNG.Test or BESHStat.Core.Tests.
' Use test.common.parallel.runsettings for the reviewed ClassLevel cohort.
' Use test.common.serial.runsettings for serial benchmarks or reference capture.
<TestClass, DoNotParallelize>
Public Class CommonParallelPolicyTests
    Private Const ParallelProfileVariable As String = "BESHSTAT_COMMON_SELECTIVE_PARALLEL"

    Private Shared Function ReviewedClasses() As HashSet(Of Type)
        Return New HashSet(Of Type)(New Type() {
            GetType(AcquisitionSnapshotTests),
            GetType(AgreementPlanningTests),
            GetType(AgreementWorkflowTests),
            GetType(AndersonDarlingReportTests),
            GetType(AssumptionReportTests),
            GetType(ChartSemanticDescriptionTests),
            GetType(ComparisonSemanticDescriptionTests),
            GetType(ConfidenceIntervalSnapshotTests),
            GetType(ConstantAssumptionReportTests),
            GetType(ControlChartPreparationTests),
            GetType(ControlChartRenderingTests),
            GetType(CornfieldReportTests),
            GetType(DescriptiveChartDirectionTests),
            GetType(DunnettPlotTests),
            GetType(DunnettPreparationTests),
            GetType(GamesHowellWorkflowTests),
            GetType(GeeWorkflowBaselines),
            GetType(KolmogorovSmirnovInferenceReportTests),
            GetType(MixedModelFittingFitParityTests),
            GetType(MixedModelFittingFittingTests),
            GetType(MixedModelPostEstimationPostEstimationTests),
            GetType(MultivariateClusteringTests),
            GetType(MultivariateControlChartPreparationTests),
            GetType(MultivariateControlChartProjectionTests),
            GetType(MultivariateConversionTests),
            GetType(MultivariateSelectionTests),
            GetType(PortableFeatureTransportTests),
            GetType(PropensityScoreWorkflowTests),
            GetType(ShapiroWilkReportTests),
            GetType(SurvivalControlChartPresentationTests)
        })
    End Function

    <AssemblyInitialize>
    Public Shared Sub ValidateBeforeSelectiveParallelRun(context As TestContext)
        ' Also check the Windows marker if that solution-wide profile is selected
        ' accidentally for Common. Normal serial/capture runs are unchanged.
        If Not String.Equals(Environment.GetEnvironmentVariable(ParallelProfileVariable), "1", StringComparison.Ordinal) AndAlso
           Not String.Equals(Environment.GetEnvironmentVariable("BESHSTAT_WINDOWS_SELECTIVE_PARALLEL"), "1", StringComparison.Ordinal) Then Return
        ValidatePolicy()
        Dim captureVariables As String() = {
                "BESHSTAT_04A02_OBSERVATIONS",
                "BESHSTAT_04A03_OBSERVATIONS",
                "BESHSTAT_04A09_CAPTURE",
                "BESHSTAT_04A10_CAPTURE",
                "BESHSTAT_04A11_CAPTURE",
                "BESHSTAT_04A11_INPUT_CAPTURE",
                "BESHSTAT_04A12_CAPTURE",
                "BESHSTAT_04A12_INPUT_CAPTURE",
                "BESHSTAT_04A13_CAPTURE",
                "BESHSTAT_04A14_CAPTURE",
                "BESH_5961_CAPTURE",
                "BESH_CHART_SEMANTIC_CAPTURE",
                "BESH_DUNNETT_CAPTURE",
                "BESH_DUNNETT_PROBABILITIES",
                "BESH_DUNNETT_SCENES",
                "BESH_MCB_CAPTURE",
                "BESH_MCB_REPORTS",
                "BESH_MCB_SCENES",
                "BESH_TYPED_CAPTURE"
        }
        For Each variableName As String In captureVariables
            If Not String.IsNullOrEmpty(Environment.GetEnvironmentVariable(variableName)) Then
                Throw New InvalidOperationException("Use test.common.serial.runsettings for reference capture: " & variableName & " is set.")
            End If
        Next
        context.WriteLine("BESHStat Excel Common selective parallel policy: " & ReviewedClasses().Count.ToString() & " reviewed classes; other classes remain serial.")
    End Sub

    <TestMethod>
    Public Sub EveryCommonTestClassIsReviewedOrExplicitlySerial()
        ValidatePolicy()
    End Sub

    Private Shared Sub ValidatePolicy()
        Dim reviewed = ReviewedClasses()
        Dim found As New HashSet(Of Type)()
        Dim errors As New List(Of String)()
        For Each candidate As Type In GetType(CommonParallelPolicyTests).Assembly.GetTypes()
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
            If Not found.Contains(candidate) Then errors.Add(candidate.FullName & ": reviewed class is missing from this test assembly.")
        Next
        RequireSerialMethods(GetType(GamesHowellWorkflowTests), errors,
                             NameOf(GamesHowellWorkflowTests.ModelRetryClearsUnavailableCancelledAndPreviousGamesHowellState),
                             NameOf(GamesHowellWorkflowTests.InvalidWholeDataAndCancellationAreNotMethodOnlySuccess),
                             NameOf(GamesHowellWorkflowTests.OriginalReferenceWorkLimitStillKeepsOtherGuiResults))
        If errors.Count > 0 Then
            Throw New InvalidOperationException("Common parallel policy rejected this assembly. Use test.common.serial.runsettings and mark unreviewed classes DoNotParallelize." &
                                                Environment.NewLine & String.Join(Environment.NewLine, errors.OrderBy(Function(message) message)))
        End If
    End Sub

    Private Shared Sub RequireSerialMethods(owner As Type, errors As List(Of String), ParamArray names As String())
        For Each name As String In names
            Dim method = owner.GetMethod(name)
            If method Is Nothing OrElse Not method.IsDefined(GetType(DoNotParallelizeAttribute), False) Then
                errors.Add(owner.Name & "." & name & ": shared-state method must have DoNotParallelize.")
            End If
        Next
    End Sub
End Class

' Common-only serial exclusions. Existing source-level exclusions are not duplicated.
' Add new classes here unless they have been reviewed for admission.
<DoNotParallelize>
Partial Public Class AdvancedInputParserTests
End Class

<DoNotParallelize>
Partial Public Class AgreementProtocolTests
End Class

<DoNotParallelize>
Partial Public Class AnalysisCatalogTests
End Class

<DoNotParallelize>
Partial Public Class AnalysisHandlerRegistryTests
End Class

<DoNotParallelize>
Partial Public Class AnalysisResultDocumentTests
End Class

<DoNotParallelize>
Partial Public Class AnovaProjectionReconciliationTests
End Class

<DoNotParallelize>
Partial Public Class AnovaWorkflowTests
End Class

<DoNotParallelize>
Partial Public Class ApprovedStatisticalSourceUdfPolicyTests
End Class

<DoNotParallelize>
Partial Public Class AssumptionControlBoundaryTests
End Class

<DoNotParallelize>
Partial Public Class BlockedSubjectPreparationTests
End Class

<DoNotParallelize>
Partial Public Class CategoricalPreparationTests
End Class

<DoNotParallelize>
Partial Public Class CellValuePolicyTests
End Class

<DoNotParallelize>
Partial Public Class ChartDistributionSemanticTests
End Class

<DoNotParallelize>
Partial Public Class CochranPlotTests
End Class

<DoNotParallelize>
Partial Public Class ComparisonChartTests
End Class

<DoNotParallelize>
Partial Public Class CompositeOutputTests
End Class

<DoNotParallelize>
Partial Public Class ContingencyForestPlotTests
End Class

<DoNotParallelize>
Partial Public Class ContingencyPolicyTests
End Class

<DoNotParallelize>
Partial Public Class CorrespondenceChartAvailabilityTests
End Class

<DoNotParallelize>
Partial Public Class DetrendedNormalPlotSpecTests
End Class

<DoNotParallelize>
Partial Public Class DiagnosticTests
End Class

<DoNotParallelize>
Partial Public Class DocumentLifecycleTests
End Class

<DoNotParallelize>
Partial Public Class ExecutionCoordinatorTests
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
Partial Public Class FriedmanNemenyiReportTests
End Class

<DoNotParallelize>
Partial Public Class FriedmanPlotsTests
End Class

<DoNotParallelize>
Partial Public Class FriedmanSumRankReportTests
End Class

<DoNotParallelize>
Partial Public Class GateBOutputContractCompatibilityTests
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
Partial Public Class GeneratedMethodMetadataTests
End Class

<DoNotParallelize>
Partial Public Class GroupedAnalysisSourceLineageTests
End Class

<DoNotParallelize>
Partial Public Class GroupedAnalysisSourceSuccessorTests
End Class

<DoNotParallelize>
Partial Public Class GrubbsCandidateSemanticTests
End Class

<DoNotParallelize>
Partial Public Class GrubbsPlotTests
End Class

<DoNotParallelize>
Partial Public Class HelpLaunchTargetTests
End Class

<DoNotParallelize>
Partial Public Class HelpVersionAvailabilityTests
End Class

<DoNotParallelize>
Partial Public Class HistogramUdfPreparationTests
End Class

<DoNotParallelize>
Partial Public Class HostCapabilitiesTests
End Class

<DoNotParallelize>
Partial Public Class HsuMcbPlotTests
End Class

<DoNotParallelize>
Partial Public Class HsuMcbPreparationTests
End Class

<DoNotParallelize>
Partial Public Class IndependentMeanWorkflowTests
End Class

<DoNotParallelize>
Partial Public Class IndependentMetricTransportTests
End Class

<DoNotParallelize>
Partial Public Class InfrastructurePolicyTests
End Class

<DoNotParallelize>
Partial Public Class InputSizeLimitsTests
End Class

<DoNotParallelize>
Partial Public Class KolmogorovSmirnovChartPreparationTests
End Class

<DoNotParallelize>
Partial Public Class KolmogorovSmirnovNormalityReportTests
End Class

<DoNotParallelize>
Partial Public Class KolmogorovSmirnovPlotTests
End Class

<DoNotParallelize>
Partial Public Class LegacyChartSemanticTests
End Class

<DoNotParallelize>
Partial Public Class LinearBinomialRegressionBaselines
End Class

<DoNotParallelize>
Partial Public Class LinearBinomialRegressionPolicyTests
End Class

<DoNotParallelize>
Partial Public Class LongitudinalParserTests
End Class

<DoNotParallelize>
Partial Public Class MannWhitneyAdmissionTests
End Class

<DoNotParallelize>
Partial Public Class MannWhitneyRegistrationTests
End Class

<DoNotParallelize>
Partial Public Class MannWhitneyWorkflowTests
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
Partial Public Class ModelInputCompilerTests
End Class

<DoNotParallelize>
Partial Public Class ModelReportProjectionPrecisionTests
End Class

<DoNotParallelize>
Partial Public Class MultivariateOutputTests
End Class

<DoNotParallelize>
Partial Public Class NamespaceSourceProvenanceTests
End Class

<DoNotParallelize>
Partial Public Class NestedAnovaApprovedPolicyTests
End Class

<DoNotParallelize>
Partial Public Class NormalRocPlotSourceIdentityTests
End Class

<DoNotParallelize>
Partial Public Class OfficeDiagnosticCompatibilityTests
End Class

<DoNotParallelize>
Partial Public Class OfficeOutputPlanAdapterTests
End Class

<DoNotParallelize>
Partial Public Class OrderedPlotGroupsTests
End Class

<DoNotParallelize>
Partial Public Class OrdinalReportPlotTests
End Class

<DoNotParallelize>
Partial Public Class OutputCellTests
End Class

<DoNotParallelize>
Partial Public Class OutputDocumentTests
End Class

<DoNotParallelize>
Partial Public Class OutputLayoutPlannerTests
End Class

<DoNotParallelize>
Partial Public Class OutputPresentationPresentationTests
End Class

<DoNotParallelize>
Partial Public Class OutputPresentationSafetyAndAxisTests
End Class

<DoNotParallelize>
Partial Public Class OutputStylesTests
End Class

<DoNotParallelize>
Partial Public Class OutputTargetPlannerTests
End Class

<DoNotParallelize>
Partial Public Class PairedBlockPolicyTests
End Class

<DoNotParallelize>
Partial Public Class PhysicalImporterColumnNameTests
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
Partial Public Class PortableOutputCodecTests
End Class

<DoNotParallelize>
Partial Public Class PortableResultContractSnapshotTests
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
Partial Public Class PreferenceTests
End Class

<DoNotParallelize>
Partial Public Class PriorWeightReportTablesV1Tests
End Class

<DoNotParallelize>
Partial Public Class ProportionsPolicyTests
End Class

<DoNotParallelize>
Partial Public Class PValuePresentationPlanTests
End Class

<DoNotParallelize>
Partial Public Class RatioReportPlotTests
End Class

<DoNotParallelize>
Partial Public Class RectangularCategoricalParserTests
End Class

<DoNotParallelize>
Partial Public Class RegressionEffectAuthoringTests
End Class

<DoNotParallelize>
Partial Public Class RegressionFittingFitPolicyTests
End Class

<DoNotParallelize>
Partial Public Class RegressionFittingMixedSurvivalTests
End Class

<DoNotParallelize>
Partial Public Class RegressionWorkflowBaselines
End Class

<DoNotParallelize>
Partial Public Class RegressionWorkflowPolicyTests
End Class

<DoNotParallelize>
Partial Public Class SharedExcelLayerTests
End Class

<DoNotParallelize>
Partial Public Class SpcRuleTextPolicyTests
End Class

<DoNotParallelize>
Partial Public Class SpecialtyChartCompletionLegendTests
End Class

<DoNotParallelize>
Partial Public Class SpecialtyChartCompletionPolicyTests
End Class

<DoNotParallelize>
Partial Public Class SpecialtyChartCompletionSeriesTests
End Class

<DoNotParallelize>
Partial Public Class SpecialtyChartLoveTests
End Class

<DoNotParallelize>
Partial Public Class SpreadsheetGroupedValidationTests
End Class

<DoNotParallelize>
Partial Public Class SpreadsheetRangeIdentityTests
End Class

<DoNotParallelize>
Partial Public Class SpreadsheetTableReferenceFixtureTests
End Class

<DoNotParallelize>
Partial Public Class SpreadsheetTableSemanticTests
End Class

<DoNotParallelize>
Partial Public Class SpreadsheetTransportTests
End Class

<DoNotParallelize>
Partial Public Class StatisticalPlotTests
End Class

<DoNotParallelize>
Partial Public Class SurvivalApplicationServiceTests
End Class

<DoNotParallelize>
Partial Public Class SurvivalWorkflowBaselines
End Class

<DoNotParallelize>
Partial Public Class SurvivalWorkflowReferenceTests
End Class

<DoNotParallelize>
Partial Public Class SurvivalWorkflowWorkflowTests
End Class

<DoNotParallelize>
Partial Public Class TypedNumericRangeParserTests
End Class

<DoNotParallelize>
Partial Public Class UdfAgreementClassificationTests
End Class

<DoNotParallelize>
Partial Public Class UdfAgreementSizingTests
End Class

<DoNotParallelize>
Partial Public Class UdfCategoricalDiscriminantTests
End Class

<DoNotParallelize>
Partial Public Class UdfCorrespondenceClusteringTests
End Class

<DoNotParallelize>
Partial Public Class UdfCoxGeeTests
End Class

<DoNotParallelize>
Partial Public Class UdfDiscriminantRocTests
End Class

<DoNotParallelize>
Partial Public Class UdfHandlePolicyTests
End Class

<DoNotParallelize>
Partial Public Class UdfImportPlanningTests
End Class

<DoNotParallelize>
Partial Public Class UdfInferenceTests
End Class

<DoNotParallelize>
Partial Public Class UdfInputPolicyTests
End Class

<DoNotParallelize>
Partial Public Class UdfLmmParameterTests
End Class

<DoNotParallelize>
Partial Public Class UdfMmrmCovarianceSurvivalTests
End Class

<DoNotParallelize>
Partial Public Class UdfModelProfilePreparationTests
End Class

<DoNotParallelize>
Partial Public Class UdfMultivariateTests
End Class

<DoNotParallelize>
Partial Public Class UdfPayloadTests
End Class

<DoNotParallelize>
Partial Public Class UdfPcaFactorContingencyTests
End Class

<DoNotParallelize>
Partial Public Class UdfPreparationTests
End Class

<DoNotParallelize>
Partial Public Class UdfPropensityScoreInputTests
End Class

<DoNotParallelize>
Partial Public Class UnexpectedNumericObservationAdmissionTests
End Class

<DoNotParallelize>
Partial Public Class UnivariateSelectionPolicyTests
End Class

<DoNotParallelize>
Partial Public Class UnpairedAnalysisRegistrationTests
End Class

<DoNotParallelize>
Partial Public Class UserFaultTests
End Class

<DoNotParallelize>
Partial Public Class ViolinConnectionsSpecTests
End Class

<DoNotParallelize>
Partial Public Class WeightedLogrankWorkflowTests
End Class

<DoNotParallelize>
Partial Public Class WorkflowCompletionCommonTests
End Class

<DoNotParallelize>
Partial Public Class WriteResultTests
End Class

<DoNotParallelize>
Partial Public Class SampleSizeScalarFrameworkTests
End Class
