Option Explicit On
Option Strict On
Imports BESHStatNG.Core.Agreement

Imports BESHStatNG.Core


    Public NotInheritable Class UdfAgreementReportPreparation
        Private Sub New()
        End Sub

        Public Shared Function BuildRegressionCoefficients(slope As ConfidenceIntervalResult, intercept As ConfidenceIntervalResult, title As String) As ResultTable
                Dim t As New ResultTable
                t.AddTitle(title)
                t.AddHeaderLeftRow({"Slope", "Intercept"})
                t.AddHeaderTopRow({"Estimate", slope.CIlabel, "Lower", "Upper"})
                t.SetBody(New Object(,) {
                    {slope.Estimate, slope.strConfidenceInterval(CIformat.LL_to_UL), slope.LowerLimit, slope.UpperLimit},
                    {intercept.Estimate, intercept.strConfidenceInterval(CIformat.LL_to_UL), intercept.LowerLimit, intercept.UpperLimit}
                })
                Return t
        End Function

        Public Shared Function BuildPassingBablokCoefficients(slope As ConfidenceIntervalResult, intercept As ConfidenceIntervalResult,
                                                             title As String) As ResultTable
            Dim table As New ResultTable
            Dim values(1, 3) As Object
            Dim intervals = {slope, intercept}
            For row = 0 To intervals.Length - 1
                Dim raw = intervals(row)
                Dim interval As New AgreementInterval(String.Empty, raw, False)
                Dim reason = PassingBablokApplicationService.IntervalStatus(interval)
                values(row, 0) = interval.Estimate
                values(row, 1) = If(reason, Global.BESHStatNG.Core.Agreement.Agreement.FormatAgreementLimitPair(raw))
                If reason Is Nothing OrElse reason = PassingBablokApplicationService.UpperUnboundedStatus Then values(row, 2) = interval.Lower
                If reason Is Nothing OrElse reason = PassingBablokApplicationService.LowerUnboundedStatus Then values(row, 3) = interval.Upper
            Next
            table.AddTitle(title)
            table.AddHeaderLeftRow({"Slope", "Intercept"})
            table.AddHeaderTopRow({"Estimate", slope.CIlabel, "Lower", "Upper"})
            table.SetBody(values)
            Return table
        End Function

        Public Shared Function BuildBlandAltmanStatistics(res As Global.BESHStatNG.Core.Agreement.BlandAltmanResult) As ResultTable
                Dim t As New ResultTable
                t.AddTitle("Bland–Altman Statistics")
                t.AddHeaderLeftRow({"Bias", If(res.UsedRepeatedModel, "Lower within-subject LoA", "Lower LoA"),
                    If(res.UsedRepeatedModel, "Upper within-subject LoA", "Upper LoA"), "SD(diff)", "Repeatability coefficient"})
                t.AddHeaderTopRow({"Estimate", res.BiasCI.CIlabel, "Lower", "Upper"})
                t.SetBody(New Object(,) {
                    {res.BiasCI.Estimate, BlandAgreementDecisionLimits.ConfidenceText(res.BiasCI), res.BiasCI.LowerLimit, res.BiasCI.UpperLimit},
                    {res.LowerLoACI.Estimate, BlandAgreementDecisionLimits.ConfidenceText(res.LowerLoACI), res.LowerLoACI.LowerLimit, res.LowerLoACI.UpperLimit},
                    {res.UpperLoACI.Estimate, BlandAgreementDecisionLimits.ConfidenceText(res.UpperLoACI), res.UpperLoACI.LowerLimit, res.UpperLoACI.UpperLimit},
                    {res.SdDifference, "", "", ""},
                    {res.RepeatabilityCoefficient, "", "", ""}
                })
                Return t
        End Function

        Public Shared Function BuildRepeatability(rc As ConfidenceIntervalResult, title As String) As ResultTable
            Dim result As New AgreementInterval("Repeatability coefficient", rc, True)
            Dim table As New ResultTable
            table.SetBody(New Object(,) {
                {result.Name, If(result.Estimate.HasValue, CObj(result.Estimate), "Unavailable")},
                {rc.CIlabel, If(result.IntervalAvailable AndAlso result.Lower.Value <= result.Upper.Value,
                                Global.BESHStatNG.Core.Agreement.Agreement.FormatAgreementLimitPair(rc), "Confidence interval unavailable")},
                {"SEM (standard error of measurement)", If(result.StandardError.HasValue, CObj(result.StandardError), "Unavailable")}
            })
            table.AddHeaderTopRow({title, ""})
            Return table
        End Function

        ''' <summary>Fitted typed model; host option conversion and its ordering remain at the caller.</summary>
        Public Shared Function FitDeming(first() As Double, second() As Double, firstName As String, secondName As String,
                                         options As Global.BESHStatNG.Core.Agreement.DemingOptions, seed As Integer, configureLegacyFields As Boolean) As Global.BESHStatNG.Core.Agreement.WeightedDemingRegression
            Dim model As New Global.BESHStatNG.Core.Agreement.WeightedDemingRegression(first, second, firstName, secondName, options)
            If configureLegacyFields Then
                model.alpha = options.Alpha
                If options.VarianceModel = Global.BESHStatNG.Core.Agreement.DemingVarianceModel.ConstantLambda Then model.Lambda = options.Lambda
            End If
            model.Fit(Nothing, seed)
            Return model
        End Function

        ''' <summary>Deferred seed readers preserve constructor-before-reader exception precedence.</summary>
        Public Shared Function FitBlandAltman(first() As Double, second() As Double, firstName As String, secondName As String,
                                             options As Global.BESHStatNG.Core.Agreement.BlandAltmanOptions, readSeed As Func(Of Integer),
                                             ByRef result As Global.BESHStatNG.Core.Agreement.BlandAltmanResult) As Global.BESHStatNG.Core.Agreement.BlandAltmanAgreement
            Dim model As New Global.BESHStatNG.Core.Agreement.BlandAltmanAgreement(first, second, firstName, secondName, options)
            result = model.Fit(readSeed())
            Return model
        End Function

        Public Shared Function FitLinConcordance(first() As Double, second() As Double, firstName As String, secondName As String,
                                                 options As Global.BESHStatNG.Core.Agreement.LinConcordanceOptions, readSeed As Func(Of Integer),
                                                 ByRef result As Global.BESHStatNG.Core.Agreement.LinConcordanceResult) As Global.BESHStatNG.Core.Agreement.LinConcordanceCorrelation
            Dim model As New Global.BESHStatNG.Core.Agreement.LinConcordanceCorrelation(first, second, firstName, secondName, options)
            result = model.Fit(Nothing, readSeed())
            Return model
        End Function

        Public Shared Function FitKappa(first() As Object, second() As Object, firstName As String, secondName As String,
                                       options As Global.BESHStatNG.Core.Agreement.KappaOptions, readSeed As Func(Of Integer),
                                       ByRef result As Global.BESHStatNG.Core.Agreement.KappaResult) As Global.BESHStatNG.Core.Agreement.WeightedKappaAgreement
            Dim model As New Global.BESHStatNG.Core.Agreement.WeightedKappaAgreement(first, second, firstName, secondName, options)
            result = model.Fit(Nothing, readSeed())
            Return model
        End Function
    End Class
