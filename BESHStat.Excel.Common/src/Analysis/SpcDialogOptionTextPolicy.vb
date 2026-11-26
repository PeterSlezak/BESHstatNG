Option Strict On
Imports System
Imports BESHStatNG.StatisticalProcessControl
Namespace ExcelCommon
 Public NotInheritable Class SpcDialogOptionTextPolicy
  Private Sub New()
  End Sub
Public Shared Function ParseStageLimitMode(text As String) As SpcStageLimitMode
        Select Case text.Trim().ToLowerInvariant()
            Case "estimate from stage data" : Return SpcStageLimitMode.EstimateFromStageData
            Case "use reference stage" : Return SpcStageLimitMode.UseReferenceStage
            Case "use historical parameters" : Return SpcStageLimitMode.UseHistoricalParameters
            Case Else : Throw New ArgumentException("Select a valid stage limit mode.")
        End Select
    End Function
Public Shared Function StageLimitModeText(mode As SpcStageLimitMode) As String
        Select Case mode
            Case SpcStageLimitMode.EstimateFromStageData : Return "Estimate from stage data"
            Case SpcStageLimitMode.UseReferenceStage : Return "Use reference stage"
            Case SpcStageLimitMode.UseHistoricalParameters : Return "Use historical parameters"
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(mode))
        End Select
    End Function
Public Shared Function ParseExclusionScope(text As String) As SpcExclusionScope
        Select Case text.Trim().ToLowerInvariant()
            Case "parameter estimation" : Return SpcExclusionScope.ParameterEstimation
            Case "rule evaluation" : Return SpcExclusionScope.RuleEvaluation
            Case "parameter estimation and rules" : Return SpcExclusionScope.EstimationAndRules
            Case Else : Throw New ArgumentException("Select a valid exclusion scope.")
        End Select
    End Function
Public Shared Function ExclusionScopeText(scope As SpcExclusionScope) As String
        Select Case scope
            Case SpcExclusionScope.ParameterEstimation : Return "Parameter estimation"
            Case SpcExclusionScope.RuleEvaluation : Return "Rule evaluation"
            Case SpcExclusionScope.EstimationAndRules : Return "Parameter estimation and rules"
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(scope))
        End Select
    End Function
Public Shared Function ParseRuleKind(text As String) As SpcRuleKind
        Select Case text.Trim().ToLowerInvariant()
            Case "beyond sigma" : Return SpcRuleKind.BeyondSigma
            Case "k of m beyond sigma" : Return SpcRuleKind.KOfMConsecutiveBeyondSigma
            Case "run on one side" : Return SpcRuleKind.RunOnOneSide
            Case "monotonic trend" : Return SpcRuleKind.MonotonicTrend
            Case "alternating" : Return SpcRuleKind.Alternating
            Case "all within sigma" : Return SpcRuleKind.AllWithinSigma
            Case "all beyond sigma on both sides" : Return SpcRuleKind.AllBeyondSigmaOnBothSides
            Case Else : Throw New ArgumentException("Select a valid rule pattern.")
        End Select
    End Function
Public Shared Function RuleKindText(kind As SpcRuleKind) As String
        Select Case kind
            Case SpcRuleKind.BeyondSigma : Return "Beyond sigma"
            Case SpcRuleKind.KOfMConsecutiveBeyondSigma : Return "K of M beyond sigma"
            Case SpcRuleKind.RunOnOneSide : Return "Run on one side"
            Case SpcRuleKind.MonotonicTrend : Return "Monotonic trend"
            Case SpcRuleKind.Alternating : Return "Alternating"
            Case SpcRuleKind.AllWithinSigma : Return "All within sigma"
            Case SpcRuleKind.AllBeyondSigmaOnBothSides : Return "All beyond sigma on both sides"
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(kind))
        End Select
    End Function
Public Shared Function ParseRuleSide(text As String) As SpcRuleSide
        Select Case text.Trim().ToLowerInvariant()
            Case "either side" : Return SpcRuleSide.EitherSide
            Case "upper side only" : Return SpcRuleSide.UpperSideOnly
            Case "lower side only" : Return SpcRuleSide.LowerSideOnly
            Case Else : Throw New ArgumentException("Select a valid rule side.")
        End Select
    End Function
Public Shared Function RuleSideText(side As SpcRuleSide) As String
        Select Case side
            Case SpcRuleSide.EitherSide : Return "Either side"
            Case SpcRuleSide.UpperSideOnly : Return "Upper side only"
            Case SpcRuleSide.LowerSideOnly : Return "Lower side only"
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(side))
        End Select
    End Function
Public Shared Function ParseRuleScope(text As String) As SpcRuleScope
        Select Case text.Trim().ToLowerInvariant()
            Case "location panels" : Return SpcRuleScope.LocationPanels
            Case "dispersion panels" : Return SpcRuleScope.DispersionPanels
            Case "attribute panels" : Return SpcRuleScope.AttributePanels
            Case "time-weighted panels" : Return SpcRuleScope.TimeWeightedPanels
            Case "location and attribute panels" : Return SpcRuleScope.LocationAndAttributePanels
            Case "all shewhart panels" : Return SpcRuleScope.AllShewhartPanels
            Case "all panels" : Return SpcRuleScope.All
            Case Else : Throw New ArgumentException("Select a valid rule scope.")
        End Select
    End Function
Public Shared Function RuleScopeText(scope As SpcRuleScope) As String
        Select Case scope
            Case SpcRuleScope.LocationPanels : Return "Location panels"
            Case SpcRuleScope.DispersionPanels : Return "Dispersion panels"
            Case SpcRuleScope.AttributePanels : Return "Attribute panels"
            Case SpcRuleScope.TimeWeightedPanels : Return "Time-weighted panels"
            Case SpcRuleScope.LocationAndAttributePanels : Return "Location and attribute panels"
            Case SpcRuleScope.AllShewhartPanels : Return "All Shewhart panels"
            Case SpcRuleScope.All : Return "All panels"
            Case Else : Return "All panels"
        End Select
    End Function
 End Class
End Namespace
