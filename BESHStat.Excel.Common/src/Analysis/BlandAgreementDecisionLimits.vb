Option Explicit On
Option Strict On
Option Infer On

Imports System.Collections.Generic
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.equivalencetests

Public NotInheritable Class BlandAgreementDecisionLimits
    Public Sub New(lower As Double, upper As Double)
        Dim validation = PairedOptionPolicy.ValidateLimits(True, lower, upper)
        If validation.HasErrors Then Throw New SpreadsheetInputValidationException(validation)
        Me.Lower = lower
        Me.Upper = upper
    End Sub

    Public ReadOnly Property Lower As Double
    Public ReadOnly Property Upper As Double

    Friend Sub AppendTables(tables As List(Of ResultTable), fitted As BlandAltmanResult, scaleLabel As String)
        Dim bias = EquivalenceNonInferiorityMethods.AssessAllowableBias(fitted, Lower, Upper)
        Dim limits = EquivalenceNonInferiorityMethods.AssessBlandAltmanAgainstDecisionLimits(fitted, Lower, Upper)
        AgreementReportPlan.AppendDecisionTables(tables, BuildBlandAllowableBiasTable(bias, scaleLabel, fitted.UsedRepeatedModel),
            BuildBlandDecisionLimitTable(limits, scaleLabel, fitted.UsedRepeatedModel))
    End Sub

    Private Shared Function BuildBlandAllowableBiasTable(resBias As Global.BESHStatNG.Core.equivalencetests.MarginCiAssessmentResult,
                                              analysisScaleText As String,
                                              usedRepeatedModel As Boolean) As ResultTable
        Dim t As New ResultTable
        t.AddHeaderTopRow({"Allowable-bias assessment", ""})
        t.SetBody({
                {"Analysis scale", analysisScaleText},
                {"Repeated-measures model used", usedRepeatedModel},
                {"Lower acceptable limit", resBias.LowerMargin},
                {"Upper acceptable limit", resBias.UpperMargin},
                {"Bias estimate", resBias.Estimate},
                {"Bias confidence interval", resBias.ConfidenceInterval.strConfidenceInterval(CIformat.LL_to_UL)},
                {"Point estimate within limits", resBias.IsPointEstimateWithinMargins},
                {"Confidence interval within limits", resBias.IsConfidenceIntervalWithinMargins},
                {"Lower-bound noninferiority supported", resBias.SupportsLowerNonInferiority},
                {"Upper-bound noninferiority supported", resBias.SupportsUpperNonInferiority},
                {"Conclusion", resBias.Conclusion}
            })
        t.AddFootnote("The acceptable limits are interpreted on the active Bland–Altman analysis scale.")
        Return t
    End Function

    Private Shared Function BuildBlandDecisionLimitTable(resDecision As Global.BESHStatNG.Core.equivalencetests.BlandAltmanDecisionLimitAssessmentResult,
                                              analysisScaleText As String,
                                              usedRepeatedModel As Boolean) As ResultTable
        Dim t As New ResultTable
        t.AddHeaderTopRow({"Bland–Altman decision-limit assessment", ""})
        t.SetBody({
                {"Analysis scale", analysisScaleText},
                {"Repeated-measures model used", usedRepeatedModel},
                {"Lower acceptable limit", resDecision.LowerAllowableLimit},
                {"Upper acceptable limit", resDecision.UpperAllowableLimit},
                {"Bias estimate", resDecision.BlandAltman.BiasCI.Estimate},
                {"Bias confidence interval", resDecision.BlandAltman.BiasCI.strConfidenceInterval(CIformat.LL_to_UL)},
                {"Lower limit of agreement", resDecision.BlandAltman.LowerLoACI.Estimate},
                {"Lower LoA confidence interval", resDecision.BlandAltman.LowerLoACI.strConfidenceInterval(CIformat.LL_to_UL)},
                {"Upper limit of agreement", resDecision.BlandAltman.UpperLoACI.Estimate},
                {"Upper LoA confidence interval", resDecision.BlandAltman.UpperLoACI.strConfidenceInterval(CIformat.LL_to_UL)},
                {"Observed LoA within allowable limits", resDecision.AreObservedLoAWithinAllowableLimits},
                {"LoA confidence intervals within allowable limits", resDecision.AreLoAConfidenceIntervalsWithinAllowableLimits},
                {"Conclusion", resDecision.Conclusion}
            })
        t.AddFootnote("The acceptable limits are interpreted on the active Bland–Altman analysis scale.")
        Return t
    End Function
End Class
