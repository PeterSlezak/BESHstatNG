Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Public NotInheritable Class LinearModelWeightReport
    Private Sub New()
    End Sub

    Public Shared Function Summary(weighting As LinearModelWeightFit, fit As LinearModel, source As String,
                                   meanIntercept As Boolean, omitted As Integer?) As ResultTable
        Dim table As New ResultTable
        table.AddTitle("Linear model weighting and inference")
        Dim weights = weighting.AppliedWeights
        Dim values As New List(Of Object()) From {
            New Object() {"Weighting method", LinearModel.WeightMethodLabel(weighting.Method)},
            New Object() {"Raw precision weight", Formula(weighting.Method, source)},
            New Object() {"Mean intercept", If(meanIntercept, "Included", "Excluded")},
            New Object() {"Retained observations", weights.Count},
            New Object() {"Omitted observations", If(omitted.HasValue, CObj(omitted.GetValueOrDefault()), Nothing)},
            New Object() {"Normalization", If(weighting.Scaling = LinearModelWeightScaling.MeanOne, "Mean = 1", "Original")},
            New Object() {"Log normalization divisor", weighting.LogDivisor},
            New Object() {"Minimum applied weight", weights.Min()},
            New Object() {"Maximum applied weight", weights.Max()},
            New Object() {"Sum of applied weights", Finite(weights.Sum())},
            New Object() {"Coefficient SE method", If(fit.CoefficientCovariance = LinearModelCovariance.ModelBased, "Model-based", fit.CoefficientCovariance.ToString())},
            New Object() {"Coefficient test residual df", fit.results.dfResid}}
        If weighting.AuxiliaryIntercept.HasValue Then
            values.Add({"Auxiliary intercept", If(weighting.AuxiliaryIntercept.Value, "Included", "Excluded")})
            values.Add({"Auxiliary equation", AuxiliaryScale(weighting.Method) & " ~ " & String.Join(" + ", weighting.AuxiliaryNames)})
        End If
        Dim body(values.Count - 1, 1) As Object
        For i = 0 To values.Count - 1
            body(i, 0) = values(i)(0)
            body(i, 1) = values(i)(1)
        Next
        table.SetBody(body)
        If weighting.Method <> LinearModelWeightMethod.Ordinary Then
            table.AddFootnote("Compare weighted working AIC, BIC and R² only within the same weight definition and normalization.")
        End If
        If weighting.InitialFitted IsNot Nothing Then
            table.AddFootnote("Model-based tests depend on an adequate variance model. Inference is approximate and conditional on the fitted weights. It omits first-stage uncertainty.")
        End If
        If weighting.RawWeights.Any(Function(value) Double.IsNaN(value)) Then
            table.AddFootnote("Some raw weights are outside the numeric display range. Their log weights are available in the observation output.")
        End If
        table.AddFootnote("Overall and term F tests use model-based ANOVA.")
        Return table
    End Function

    Public Shared Function Auxiliary(weighting As LinearModelWeightFit) As ResultTable
        If weighting.AuxiliaryCoefficients Is Nothing Then Return Nothing
        Dim table As New ResultTable
        table.AddTitle("Auxiliary equation coefficients")
        table.AddHeaderTopRow({"Term", AuxiliaryScale(weighting.Method)})
        Dim names = If(weighting.AuxiliaryIntercept.GetValueOrDefault(),
                       {"Intercept"}.Concat(weighting.AuxiliaryNames), weighting.AuxiliaryNames).ToArray()
        Dim values(names.Length - 1, 1) As Object
        For i = 0 To names.Length - 1
            values(i, 0) = names(i)
            values(i, 1) = Finite(weighting.AuxiliaryCoefficients(i))
        Next
        table.SetBody(values)
        Return table
    End Function

    Public Shared Function Observations(weighting As LinearModelWeightFit, fit As LinearModel, rows As Integer()) As Object(,)
        Return New LinearModelObservationWeights(weighting, fit, rows, Nothing).ToTable().Model.Values
    End Function

    Public Shared Function RetainObservations(weighting As LinearModelWeightFit, fit As LinearModel, rows As Integer(),
                                              supplied As Double()) As LinearModelObservationWeights
        Return New LinearModelObservationWeights(weighting, fit, rows, supplied)
    End Function

    Friend Shared Function ObservationHeaders(method As LinearModelWeightMethod) As String()
        Return {"Source row", "Initial fitted response", "Initial response residual", AuxiliaryScale(method),
            "Raw precision weight", "Log raw precision weight", "Applied precision weight", "Final response residual", "Final weighted residual"}
    End Function

    Public Shared Function WeightedResidualPlot(fit As LinearModel) As StatisticalPlotSpec
        Const key = "regression-weighted-residual-fitted", title = "Linear model weighted residuals versus fitted"
        Dim residual = fit.WeightedResiduals(), fitted = fit.Fitted
        If fitted.Length > RegressionDiagnosticOutput.MaxPoints Then
            Return StatisticalPlotSpec.Unavailable(key, title, "The chart exceeds the 3,000-point budget.")
        End If
        Dim valid = Enumerable.Range(0, fitted.Length).Where(Function(i)
            Return LinearModelApplicationService.Finite(fitted(i)) AndAlso LinearModelApplicationService.Finite(residual(i))
        End Function).ToArray()
        If valid.Length = 0 Then Return StatisticalPlotSpec.Unavailable(key, title, "No finite plotted values.")
        Dim x = valid.Select(Function(i) fitted(i)).ToArray(), y = valid.Select(Function(i) residual(i)).ToArray()
        Dim xa = RegressionDiagnosticOutput.Bounds(x), ya = RegressionDiagnosticOutput.Bounds(y.Concat({0.0R}))
        Dim series As StatisticalPlotSeries() = {
            New StatisticalPlotSeries("Weighted residual", x, y, True, False, color:=&H136A84),
            New StatisticalPlotSeries("Zero residual reference", {xa.Item1, xa.Item2}, {0.0R, 0.0R}, False, True, color:=&H52647A, dashed:=True)}
        Return New StatisticalPlotSpec(key, title, "Fitted response (response scale)", RegressionDiagnosticOutput.WeightedResidualHeader,
            xa.Item1, xa.Item2, RegressionDiagnosticOutput.Unit(xa), ya.Item1, ya.Item2, RegressionDiagnosticOutput.Unit(ya), False, series)
    End Function

    Private Shared Function Finite(value As Double) As Object
        Return If(LinearModelApplicationService.Finite(value), CObj(value), Nothing)
    End Function

    Private Shared Function AuxiliaryScale(method As LinearModelWeightMethod) As String
        Select Case method
            Case LinearModelWeightMethod.AbsoluteResidualSd : Return "Fitted absolute residual (response units)"
            Case LinearModelWeightMethod.SquaredResidualVariance, LinearModelWeightMethod.UclaSquaredResidual : Return "Fitted squared residual (response units squared)"
            Case LinearModelWeightMethod.LogVariance, LinearModelWeightMethod.UclaLogSquaredResidual : Return "Fitted log squared residual (natural log)"
            Case Else : Return "Auxiliary fitted scale"
        End Select
    End Function

    Private Shared Function Formula(method As LinearModelWeightMethod, source As String) As String
        Select Case method
            Case LinearModelWeightMethod.Ordinary : Return "1"
            Case LinearModelWeightMethod.Supplied : Return source
            Case LinearModelWeightMethod.AbsoluteResidualSd : Return "1 / (fitted absolute residual)^2"
            Case LinearModelWeightMethod.SquaredResidualVariance : Return "1 / fitted squared residual"
            Case LinearModelWeightMethod.LogVariance : Return "exp(−fitted log squared residual)"
            Case LinearModelWeightMethod.SquaredFittedResponse : Return "1 / (initial fitted response)^2"
            Case LinearModelWeightMethod.UclaSquaredResidual : Return "1 / (fitted squared residual)^2"
            Case LinearModelWeightMethod.UclaLogSquaredResidual : Return "1 / (fitted log squared residual)^2"
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(method))
        End Select
    End Function
End Class
