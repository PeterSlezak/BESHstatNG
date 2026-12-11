Option Explicit On
Option Strict On
Imports BESHStatNG.Core

''' <summary>Existing native NI/TOST table policy; no statistical calculation.</summary>
Public NotInheritable Class UnpairedTTestReportPolicy
    Private Sub New()
    End Sub
    Public Shared Function NonInferiority(resNi As Global.BESHStatNG.Core.equivalencetests.MeanNonInferiorityResult, groupNames() As String) As ResultTable
        Dim t = New ResultTable
        Dim varianceLabel As String = If(resNi.AssumeEqualVariances, "Equal variances (pooled)", "Welch unequal variances")

        t.AddHeaderTopRow({"Unpaired T-test", ""})
        t.AddHeaderTopRow({"Noninferiority", ""})
        t.SetBody({
                {"Control / Reference group", groupNames(0)},
                {"Experimental / Test group", groupNames(1)},
                {"Variance assumption", varianceLabel},
                {"Mean difference (Experimental - Control)", resNi.DifferenceExperimentalMinusControl},
                {"SE", resNi.StandardError},
                {"df", resNi.DegreesOfFreedom},
                {"One-sided alpha", resNi.AlphaOneSided},
                {"NI margin", resNi.NonInferiorityMargin},
                {"NI limit", resNi.NonInferiorityLimit},
                {"t", resNi.TestStatistic},
                {"One-sided p-value", resNi.PValue},
                {"Lower one-sided confidence limit", resNi.LowerOneSidedConfidenceLimit},
                {"Two-sided confidence interval", resNi.TwoSidedEquivalentConfidenceInterval.strConfidenceInterval(CIformat.LL_to_UL)},
                {"Conclusion", resNi.Conclusion}
            })
        t.AddPvalueCellToFormat(11, 2)
        Return t
    End Function

    Public Shared Function Equivalence(resEq As Global.BESHStatNG.Core.equivalencetests.MeanEquivalenceResult, groupNames() As String) As ResultTable
        Dim t = New ResultTable
        Dim varianceLabel As String = If(resEq.AssumeEqualVariances, "Equal variances (pooled)", "Welch unequal variances")

        t.AddHeaderTopRow({"Unpaired T-test", ""})
        t.AddHeaderTopRow({"Equivalence (TOST)", ""})
        t.SetBody({
                {"Control / Reference group", groupNames(0)},
                {"Experimental / Test group", groupNames(1)},
                {"Variance assumption", varianceLabel},
                {"Mean difference (Experimental - Control)", resEq.DifferenceExperimentalMinusControl},
                {"SE", resEq.StandardError},
                {"df", resEq.DegreesOfFreedom},
                {"One-sided alpha", resEq.AlphaOneSided},
                {"Lower margin", resEq.LowerMargin},
                {"Upper margin", resEq.UpperMargin},
                {"Lower-component t", resEq.LowerComponentStatistic},
                {"Lower-component p-value", resEq.LowerComponentPValue},
                {"Upper-component t", resEq.UpperComponentStatistic},
                {"Upper-component p-value", resEq.UpperComponentPValue},
                {"TOST p-value", resEq.TostPValue},
                {"Equivalent confidence interval", resEq.EquivalentConfidenceInterval.strConfidenceInterval(CIformat.LL_to_UL)},
                {"Conclusion", resEq.Conclusion}
            })
        t.AddPvalueCellToFormat(11, 2)
        t.AddPvalueCellToFormat(13, 2)
        t.AddPvalueCellToFormat(14, 2)
        Return t
    End Function

End Class
