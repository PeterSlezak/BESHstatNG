Option Explicit On
Option Strict On

Imports System
Imports BESHStatNG.Core.StatisticalProcessControl

''' <summary>Worksheet roles use one-based selection columns. Zero leaves an optional role unassigned.</summary>
Public NotInheritable Class SpcWorksheetOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New()
        Me.New(False)
    End Sub

    Public Sub New(multivariate As Boolean)
        Chart = If(multivariate, SpcChartType.HotellingT2, SpcChartType.Individuals)
    End Sub

    Public Property Header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required
    Public Property Culture As String = "en"
    Public Property Chart As SpcChartType
    Public Property Stacked As Boolean
    Public Property MeasurementColumns As Integer()
    Public Property SubgroupColumn As Integer
    Public Property LabelColumn As Integer
    Public Property SequenceColumn As Integer
    Public Property StageColumn As Integer
    Public Property PhaseColumn As Integer
    Public Property ExclusionColumn As Integer
    Public Property ExclusionScopeColumn As Integer
    Public Property ExclusionReasonColumn As Integer
    Public Property DenominatorColumn As Integer
    Public Property ExclusionScope As SpcExclusionScope = SpcExclusionScope.EstimationAndRules
    Public Property LastPhaseIPoint As Integer?
    Public Property StageDefinitions As SpcWorksheetStage()
    Public Property Missing As SpcMissingValuePolicy = SpcMissingValuePolicy.Reject
    Public Property ParameterSource As SpcParameterSource = SpcParameterSource.EstimateFromPhaseI
    Public Property SigmaMultiplier As Double = 3
    Public Property Estimator As SpcWithinSigmaEstimator = SpcWithinSigmaEstimator.Automatic
    Public Property LimitMethod As SpcControlLimitMethod = SpcControlLimitMethod.ShewhartSigma
    Public Property NaturalLimits As SpcNaturalLimitPolicy = SpcNaturalLimitPolicy.ClipToFeasibleRange
    Public Property MovingRangeLength As Integer = 2
    Public Property BiasCorrection As Boolean = True
    Public Property RulePreset As SpcRulePreset = SpcRulePreset.RuleOneOnly
    Public Property RulePhaseScope As SpcRulePhaseScope = SpcRulePhaseScope.All
    Public Property Gap As SpcSequenceGapBehavior = SpcSequenceGapBehavior.BreakSequence
    Public Property Marking As SpcSignalMarkingMode = SpcSignalMarkingMode.TerminalPointOnly
    Public Property CustomRules As SpcWorksheetRule()
    Public Property Historical As SpcWorksheetHistory
    Public Property HistoricalStages As SpcWorksheetHistory()
    Public Property LowerSpecification As Double?
    Public Property UpperSpecification As Double?
    Public Property Target As Double?
    Public Property IncludeCapability As Boolean
    Public Property CapabilityMethod As SpcContinuousCapabilityMethod
    Public Property CapabilityConfidence As Double = 0.95
    Public Property Lambda As Double = 0.2
    Public Property ReferenceValue As Double = 0.5
    Public Property DecisionInterval As Double = 5
    Public Property HeadStart As Double
    Public Property MovingAverageSpan As Integer = 3
    Public Property SteadyState As Boolean
    Public Property ControlAlpha As Double = 0.0027
    Public Property LowerHotellingLimit As Boolean
    Public Property CovarianceRidge As Double
    Public Property AllowPseudoInverse As Boolean = True
    Public Property PcaUseCorrelation As Boolean
    Public Property PcaComponentCount As Integer?
    Public Property PcaCumulativeVariance As Double = 0.9
    Public Property MewmaLimit As Double?
    Public Property McusumInterval As Double = 5.5
    Public Property GvMultiplier As Double?
    Public Property ResetAtStageBoundary As Boolean = True
    Public Property ResetAtPhaseBoundary As Boolean = True
    Public Property ResetAfterSignal As Boolean
    Public Property HistoricalMean As Double()
    Public Property HistoricalCovariance As Double()()
    Public Property UseSequenceAxis As Boolean
    Public Property IncludePlot As Boolean = True
    Public Property ShowPointLabels As Boolean

    Public Function Copy() As SpcWorksheetOptions
        Dim snapshot = DirectCast(MemberwiseClone(), SpcWorksheetOptions)
        If MeasurementColumns IsNot Nothing Then snapshot.MeasurementColumns = DirectCast(MeasurementColumns.Clone(), Integer())
        If Historical IsNot Nothing Then snapshot.Historical = Historical.Copy()
        If HistoricalStages IsNot Nothing Then snapshot.HistoricalStages = Array.ConvertAll(HistoricalStages, Function(stage) stage?.Copy())
        If StageDefinitions IsNot Nothing Then snapshot.StageDefinitions = Array.ConvertAll(StageDefinitions, Function(stage) stage?.Copy())
        If HistoricalMean IsNot Nothing Then snapshot.HistoricalMean = DirectCast(HistoricalMean.Clone(), Double())
        If HistoricalCovariance IsNot Nothing Then
            snapshot.HistoricalCovariance = Array.ConvertAll(HistoricalCovariance,
                Function(row) If(row Is Nothing, Nothing, DirectCast(row.Clone(), Double())))
        End If
        If CustomRules IsNot Nothing Then snapshot.CustomRules = Array.ConvertAll(CustomRules, Function(rule) rule?.Copy())
        Return snapshot
    End Function
End Class

Public NotInheritable Class SpcWorksheetStage
    Public Property StageId As String = String.Empty
    Public Property DisplayName As String = String.Empty
    Public Property FirstPoint As Integer = 1
    Public Property LastPoint As Integer = 1
    Public Property Phase As SpcPhase
    Public Property LimitMode As SpcStageLimitMode
    Public Property ReferenceStageId As String = String.Empty

    Friend Function Copy() As SpcWorksheetStage
        Return DirectCast(MemberwiseClone(), SpcWorksheetStage)
    End Function

    Friend Function ToIntent() As SpcStageRowIntent
        Return New SpcStageRowIntent(StageId, DisplayName, FirstPoint, LastPoint, Phase, LimitMode,
                                     If(LimitMode = SpcStageLimitMode.UseReferenceStage, If(ReferenceStageId, String.Empty), String.Empty))
    End Function
End Class

Public NotInheritable Class SpcWorksheetHistory
    Public Property StageId As String = String.Empty
    Public Property Mean As Double?
    Public Property Sigma As Double?
    Public Property Proportion As Double?
    Public Property MeanCount As Double?
    Public Property MeanRate As Double?

    Friend Function Copy() As SpcWorksheetHistory
        Return DirectCast(MemberwiseClone(), SpcWorksheetHistory)
    End Function
End Class

Public NotInheritable Class SpcWorksheetRule
    Public Property Code As String
    Public Property Number As Integer
    Public Property Kind As SpcRuleKind
    Public Property Window As Integer = 1
    Public Property MinimumPoints As Integer = 1
    Public Property Sigma As Double = 3
    Public Property Side As SpcRuleSide
    Public Property Scope As SpcRuleScope = SpcRuleScope.AllShewhartPanels
    Public Property Name As String

    Friend Function ToCore() As SpcRuleDefinition
        Return New SpcRuleDefinition(Code, Number, Kind, Window, MinimumPoints, Sigma, Side, Scope, Name)
    End Function

    Friend Function Copy() As SpcWorksheetRule
        Return DirectCast(MemberwiseClone(), SpcWorksheetRule)
    End Function
End Class
