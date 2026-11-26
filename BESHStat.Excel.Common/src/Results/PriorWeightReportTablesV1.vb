Option Explicit On
Option Strict On

Imports System
Imports BESHStatNG.Reporting

Namespace ExcelCommon
    ''' <summary>Host-neutral, additive, fixed-schema report. Unavailable numbers retain an explicit status.</summary>
    Public Module PriorWeightReportTablesV1
        Public Function Build(model As GLM, meaning As WeightMeaningV1) As Object(,)
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            Return BuildFromReport(model.GetPriorWeightReportV1(meaning))
        End Function
        Public Function Build(completed As NbConsumerStateCandidateV1, meaning As WeightMeaningV1) As Object(,)
            If completed Is Nothing Then Throw New ArgumentNullException(NameOf(completed))
            Return BuildFromReport(completed.CreatePriorWeightReport(meaning))
        End Function
        Private Function BuildFromReport(r As PriorWeightReportV1) As Object(,)
            Return New Object(,) {{"Field", "Value"},
                {"ReportVersion", r.Version}, {"Family", r.Family}, {"WeightMeaning", r.WeightMeaning.ToString()},
                {"Status", r.Status}, {"LikelihoodKind", r.LikelihoodKind}, {"Normalization", r.Normalization},
                {"DispersionEstimator", r.DispersionEstimator}, {"Regularity", r.Regularity},
                {"PositiveObservations", r.PositiveObservations}, {"EffectiveObservations", r.EffectiveObservations},
                {"MeanParameters", r.MeanParameters}, {"EstimatedParameters", r.EstimatedParameters},
                {"ResidualDf", Available(r.ResidualDf)}, {"LegacyResidualDf", r.LegacyResidualDf},
                {"LogLikelihood", Available(r.LogLikelihood)}, {"MLDispersion", Available(r.MLDispersion)},
                {"CoefficientInferenceDispersion", Available(r.CoefficientInferenceDispersion)},
                {"FixedOrFittedNbAlpha", Available(r.FixedOrFittedNbAlpha)},
                {"FitObjectiveDeviance", Available(r.FitObjectiveDeviance)}, {"AIC", Available(r.AIC)},
                {"AICStatus", r.AICStatus}, {"LRStatus", r.LRStatus}}
        End Function

        Public Function BuildInference(model As GLM) As Object(,)
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            Dim r = model.GetBoundaryInferenceV1()
            Dim p As Integer = If(model.results Is Nothing, 0, model.results.Coeffs_est.Length)
            Return BuildInferenceFromReport(r, p)
        End Function
        Public Function BuildInference(completed As NbConsumerStateCandidateV1) As Object(,)
            If completed Is Nothing Then Throw New ArgumentNullException(NameOf(completed))
            Return completed.CreateJointInferenceReport().ToTable()
        End Function
        Private Function BuildInferenceFromReport(r As BoundaryInferenceV1, p As Integer) As Object(,)
            Dim table(4 + p, 3) As Object
            table(0, 0) = "Field" : table(0, 1) = "Estimate" : table(0, 2) = "StandardError" : table(0, 3) = "Status"
            table(1, 0) = "ReportVersion" : table(1, 1) = r.Version : table(1, 2) = "NOT_APPLICABLE" : table(1, 3) = r.MeanStatus
            table(2, 0) = "Alpha" : table(2, 1) = Available(r.AlphaEstimate) : table(2, 2) = r.AlphaUncertainty : table(2, 3) = r.AlphaStatus
            table(3, 0) = "KKT" : table(3, 1) = Available(r.KktMultiplier) : table(3, 2) = Available(r.ScaledKktResidual) : table(3, 3) = r.MeanStatus
            table(4, 0) = "TangentCondition" : table(4, 1) = Available(r.TangentCondition) : table(4, 2) = "NOT_APPLICABLE" : table(4, 3) = r.MeanStatus
            For j As Integer = 0 To p - 1
                Dim contrast(p - 1) As Double : contrast(j) = 1
                Dim c = r.Contrast(contrast)
                table(j + 5, 0) = "Beta" & j.ToString(Globalization.CultureInfo.InvariantCulture)
                table(j + 5, 1) = c.Estimate : table(j + 5, 2) = Available(c.StandardError) : table(j + 5, 3) = c.Status
            Next
            Return table
        End Function

        Private Function Available(value As Double) As Object
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Return "UNAVAILABLE_SEE_STATUS"
            Return value
        End Function
    End Module
End Namespace
