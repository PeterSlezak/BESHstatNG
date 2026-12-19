Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Core.regression

Public NotInheritable Class GammaGlmResult
    Implements IRegressionDiagnosticResult
    Friend Const UnsafeWriteCode As String = "gamma-glm.unsafe-write"

    Friend Sub New(input As PreparedGammaGlmInput, options As GammaGlmAnalysisOptions,
                   status As RegressionConvergence, coefficients As Double(), fitted As Double(), df As Integer,
                   inferenceScale As Double?, reportingScale As Double?, tables As List(Of OutputTableArtifact),
                   warnings As List(Of AnalysisWarning), hold As String,
                   Optional plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing)
        Me.Input = input
        Me.Options = options
        Me.Status = status
        Me.Coefficients = Array.AsReadOnly(If(coefficients, Array.Empty(Of Double)()))
        Me.Fitted = Array.AsReadOnly(If(fitted, Array.Empty(Of Double)()))
        Me.ResidualDegreesOfFreedom = df
        Me.InferenceScale = inferenceScale
        Me.ReportingScale = reportingScale
        Me.Tables = tables.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
        Me.WriteBlockReason = hold
        DiagnosticPlots = If(plots, Array.Empty(Of OutputPlotArtifact)())
    End Sub

    Public ReadOnly Property Input As PreparedGammaGlmInput
    Public ReadOnly Property Options As GammaGlmAnalysisOptions
    Public ReadOnly Property Status As RegressionConvergence
    Public ReadOnly Property Coefficients As IReadOnlyList(Of Double)
    Public ReadOnly Property Fitted As IReadOnlyList(Of Double)
    Public ReadOnly Property ResidualDegreesOfFreedom As Integer
    Public ReadOnly Property InferenceScale As Double?
    Public ReadOnly Property ReportingScale As Double?
    Public ReadOnly Property Tables As IReadOnlyList(Of OutputTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
    Friend ReadOnly Property DiagnosticPlots As IReadOnlyList(Of OutputPlotArtifact) Implements IRegressionDiagnosticResult.DiagnosticPlots
End Class

Friend NotInheritable Class GammaGlmReport
    Friend Const NativeDevianceMeanFloor As Double = 0.000000000000001R
    Private Const Prefix As String = "table-gamma-glm-"

    Private Sub New()
    End Sub

    Friend Shared Function Unavailable(input As PreparedGammaGlmInput, options As GammaGlmAnalysisOptions,
                                       reason As String, Optional warning As String = Nothing) As GammaGlmResult
        Dim statusTable = Table("status", New Object(,) {{"Gamma / " & options.Link.ToString(), "Fit unavailable"}, {"Details", reason}})
        Dim warnings As New List(Of AnalysisWarning) From {New AnalysisWarning("gamma-glm.fit-unavailable", reason)}
        If Not String.IsNullOrWhiteSpace(warning) Then warnings.Add(New AnalysisWarning("gamma-glm.native-warning", warning.Trim()))
        Return New GammaGlmResult(input, options, RegressionConvergence.NotConverged, Nothing, Nothing,
            input.Model.ObservationCount - input.Model.DesignColumnCount, Nothing, Nothing,
            New List(Of OutputTableArtifact) From {statusTable}, warnings, reason)
    End Function

    Friend Shared Function Prepare(input As PreparedGammaGlmInput, options As GammaGlmAnalysisOptions,
                                   fit As GLM, link As Link, ids As Integer(), prediction As RegressionPredictionRows) As GammaGlmResult
        If Not fit.HasReportData OrElse Not fit.Converged Then
            Return Unavailable(input, options, "Gamma IRLS did not establish convergence. Check the link, design and iteration limit.", fit.strError)
        End If
        Dim beta = fit.results.Coeffs_est, means = fit.PredictedResponses, eta = fit.LinPred
        Dim x = input.Model.DesignMatrix, y = input.Model.Response, weights = input.Weights
        Dim p = input.Model.DesignColumnCount, n = y.Length, df = fit.DFresid
        If beta.Length <> p OrElse means.Length <> n OrElse eta.Length <> n OrElse Not beta.All(AddressOf Finite) Then
            Return Unavailable(input, options, "The Gamma fitter did not return a finite model of the expected dimensions.", fit.strError)
        End If

        Dim gammaFamily As New Gamma()
        Dim contributions(n - 1) As Double
        For row As Integer = 0 To n - 1
            Dim expected = GammaGlmApplicationService.LinkMean(link, eta(row))
            If Not Finite(expected) OrElse expected <= NativeDevianceMeanFloor OrElse
               Not Finite(gammaFamily.Variance(expected)) OrElse means(row) <> expected Then
                Return Unavailable(input, options, "A fitted linear predictor or mean leaves the Gamma link or likelihood's numeric domain.", fit.strError)
            End If
            contributions(row) = UnitDeviance(gammaFamily, y(row), expected)
        Next
        Dim deviance = contributions.Sum()
        If Not Finite(deviance) OrElse Not Stationary(x, y, means, weights, link) Then
            Return Unavailable(input, options, "The Gamma deviance or the weighted score could not be resolved. Check the numeric scale and model.", fit.strError)
        End If

        Dim phi = fit.CoefficientInferenceScale(), reportingScale = fit.ScaleSECoef, variance = fit.VarCovar
        Dim nonunit = weights IsNot Nothing AndAlso weights.Any(Function(weight) weight <> 1.0R)
        Dim inference = df > 0 AndAlso Finite(phi) AndAlso phi > 1.0E-30R AndAlso
            variance IsNot Nothing AndAlso variance.GetLength(0) = p AndAlso variance.GetLength(1) = p AndAlso
            fit.results.Coeffs_SEs.All(Function(se) Finite(se) AndAlso se > 0.0R)
        If inference Then
            For Each element As Double In variance
                inference = inference AndAlso Finite(element * phi)
            Next
        End If

        Dim warnings As New List(Of AnalysisWarning)
        If Not inference Then warnings.Add(New AnalysisWarning("gamma-glm.inference-unavailable",
            "The Gamma dispersion or covariance is unresolved. Coefficient estimates and fitted means remain available.", "output"))
        If nonunit Then warnings.Add(New AnalysisWarning("gamma-glm.prior-weight-summary",
            "Prior weights affect the fit and coefficient dispersion. The reporting scale and model deviances use unweighted row sums. Likelihood tests, criteria and Cook distance are withheld."))
        If Not String.IsNullOrWhiteSpace(fit.strError) Then warnings.Add(New AnalysisWarning("gamma-glm.native-warning", fit.strError.Trim()))
        Dim offsets = input.Offsets, varyingOffsets = offsets IsNot Nothing AndAlso offsets.Any(Function(value) value <> offsets(0))
        Dim nullDeviance = ReadNullDeviance(input, options.Link, link, fit, varyingOffsets)
        Dim unverifiedNull = (input.Model.IncludesIntercept AndAlso varyingOffsets) OrElse Not nullDeviance.HasValue
        If unverifiedNull Then warnings.Add(New AnalysisWarning("gamma-glm.null-unavailable",
            "Null-model inference is unavailable when the null link domain or convergence cannot be established."))

        Dim tables As New List(Of OutputTableArtifact) From {
            Coefficients(input, options, fit, inference),
            Summary(input, options, fit, phi, reportingScale, deviance, nullDeviance, unverifiedNull OrElse nonunit, nonunit, inference),
            DesignTable(input)
        }
        If options.IterationDetails Then tables.Add(Iterations(input, fit))
        If options.Covariance Then tables.Add(CovarianceTable(input, variance, phi, inference))
        If options.Link = RegressionLink.Log Then AddMeanRatios(input, options, fit, inference, tables, warnings)
        If input.Omissions.Count > 0 Then tables.Add(OmissionsTable(input))

        Dim hold As String = Nothing
        Dim plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing
        If options.Residuals OrElse options.Diagnostics.Requested Then
            Dim captured As New RegressionDiagnosticOutput(input.Model, ids)
            captured.AddNumbers(RegressionDiagnosticOutput.ObservedHeader, y)
            captured.AddNumbers(RegressionDiagnosticOutput.FittedHeader, means)
            captured.AddNumbers("Linear predictor", eta)
            captured.AddNumbers("Link-scale offset", offsets)
            captured.AddNumbers("Prior weight", weights)
            AddDiagnostics(captured, fit.AllResiduals, y, means, contributions, p, nonunit, inference, warnings)
            captured.AddTo(tables, warnings, options.Diagnostics, "Gamma / " & options.Link.ToString(), False, plots, hold)
        End If
        If prediction IsNot Nothing Then
            Dim values = prediction.Means(beta, input.Model.IncludesIntercept, link)
            values(0, 0) = "Predicted Gamma mean"
            For i As Integer = 1 To values.GetLength(0) - 1
                values(i, 0) = GammaGlmApplicationService.LinkMean(link, CDbl(values(i, 1)))
            Next
            prediction.Append(tables, warnings, values, hold)
        End If
        If hold Is Nothing AndAlso tables.Sum(Function(table) CLng(table.RowCount) * table.ColumnCount) > 10000L Then
            hold = "The complete Gamma GLM report exceeds the Office table budget. Reduce the input or clear optional output."
            warnings.Add(New AnalysisWarning("regression.diagnostics.table-budget", hold, "output"))
        End If
        Return New GammaGlmResult(input, options, RegressionConvergence.Converged, beta, means, df,
            OptionalNumber(phi), OptionalNumber(reportingScale), tables, warnings, hold, plots)
    End Function

    ' Near equality the native difference of logarithms can round below zero or
    ' vanish. Expand only this report calculation, retaining the native fit objective.
    Friend Shared Function UnitDeviance(family As Gamma, y As Double, mean As Double) As Double
        Dim relative = (y - mean) / mean
        If Math.Abs(relative) <= 0.001R Then
            Return relative * relative * (1.0R + relative *
                (-2.0R / 3.0R + relative * (0.5R + relative * (-0.4R + relative * (1.0R / 3.0R - 2.0R * relative / 7.0R)))))
        End If
        If Math.Abs(relative) <= 0.5R Then Return 2.0R * (relative - distributions.LogOnePlus(relative))
        Return family.residDev_(y, mean)
    End Function

    Private Shared Function Stationary(x As Double(,), y As Double(), means As Double(), weights As Double(),
                                       link As Link) As Boolean
        For col As Integer = 0 To x.GetLength(1) - 1
            Dim score As Double = 0.0R, magnitude As Double = 0.0R
            For row As Integer = 0 To y.Length - 1
                Dim weight = If(weights Is Nothing, 1.0R, weights(row))
                If weight = 0.0R Then Continue For
                Dim mean = means(row)
                Dim relativeDerivative = link.deriv(mean) * mean
                Dim multiplier = weight * x(row, col) / relativeDerivative
                score += multiplier * ((y(row) - mean) / mean)
                magnitude += Math.Abs(multiplier) * Math.Max(1.0R, y(row) / mean)
            Next
            If Not Finite(score) OrElse Not Finite(magnitude) OrElse Math.Abs(score) > 0.00025R * magnitude Then Return False
        Next
        Return True
    End Function

    Private Shared Function ReadNullDeviance(input As PreparedGammaGlmInput, selectedLink As RegressionLink,
                                             link As Link, fit As GLM, varyingOffsets As Boolean) As Double?
        Dim family As New Gamma()
        Dim offsets = input.Offsets, y = input.Model.Response
        If Not input.Model.IncludesIntercept Then
            Dim total = 0.0R
            For row As Integer = 0 To y.Length - 1
                Dim mean = GammaGlmApplicationService.LinkMean(link, If(offsets Is Nothing, 0.0R, offsets(row)))
                If Not Finite(mean) OrElse mean <= NativeDevianceMeanFloor Then Return Nothing
                total += UnitDeviance(family, y(row), mean)
            Next
            Return OptionalNumber(total)
        End If
        If varyingOffsets Then
            If selectedLink = RegressionLink.Inverse Then Return Nothing
            Dim native = CDbl(fit.results.ModelTableVals(2, 0))
            Return If(native >= 0.0R, OptionalNumber(native), Nothing)
        End If
        Dim weights = input.Weights
        Dim weightTotal = If(weights Is Nothing, CDbl(y.Length), weights.Sum())
        Dim mean0 = If(weights Is Nothing, y.Average(),
            Enumerable.Range(0, y.Length).Sum(Function(row) y(row) * (weights(row) / weightTotal)))
        If Not Finite(mean0) OrElse mean0 <= NativeDevianceMeanFloor Then Return Nothing
        Dim matched = y.Sum(Function(value) UnitDeviance(family, value, mean0))
        Dim nativeNull = CDbl(fit.results.ModelTableVals(2, 0))
        If Not Finite(matched) OrElse Not Finite(nativeNull) OrElse
           Math.Abs(nativeNull - matched) > 0.00001R * Math.Max(1.0R, matched) Then Return Nothing
        Return matched
    End Function

    Private Shared Function Summary(input As PreparedGammaGlmInput, options As GammaGlmAnalysisOptions, fit As GLM, phi As Double,
                                    reportingScale As Double, deviance As Double, nullDeviance As Double?,
                                    withholdNullInference As Boolean, nonunit As Boolean, inference As Boolean) As OutputTableArtifact
        Dim native = fit.results.ModelTableVals, df = fit.DFresid
        Dim weights = input.Weights
        Dim lrDf = fit.DevianceG2df
        Dim delta = If(nullDeviance.HasValue, nullDeviance.GetValueOrDefault() - deviance, Double.NaN)
        Dim lr = If(Not withholdNullInference AndAlso inference AndAlso lrDf > 0 AndAlso delta >= 0.0R, delta / reportingScale, Double.NaN)
        Dim pValue = If(Finite(lr), BlockedChiSquareTail.Survival(lr, lrDf), Double.NaN)
        Dim rows As Object(,) = {
            {"Gamma GLM", "Value", "df", "P-value"},
            {"Response", input.Model.ResponseName, Nothing, Nothing},
            {"Link", options.Link.ToString(), Nothing, Nothing},
            {"Significance alpha", options.Alpha, Nothing, Nothing},
            {"Variance function", "Mean squared", Nothing, Nothing},
            {"Retained observations", input.Model.ObservationCount, Nothing, Nothing},
            {"Positive-weight observations", If(weights Is Nothing, input.Model.ObservationCount, Enumerable.Count(weights, Function(w) w > 0.0R)), Nothing, Nothing},
            {"Excluded observations", input.Omissions.Count, Nothing, Nothing},
            {"Residual degrees of freedom (physical rows minus rank)", df, Nothing, Nothing},
            {"Coefficient Pearson dispersion (prior-weighted)", Safe(phi), df, Nothing},
            {"Pearson residual sum of squares (prior-weighted)", Safe(phi * df), Nothing, Nothing},
            {"Native reporting scale (unweighted Pearson)", Safe(reportingScale), df, Nothing},
            {"Pearson residual sum of squares (unweighted)", Safe(fit.PearsonGOFchisq), Nothing, Nothing},
            {"Null deviance (unweighted row sum)", nullDeviance, Nothing, Nothing},
            {"Residual deviance (unweighted row sum)", Safe(deviance), Nothing, Nothing},
            {"Residual deviance / residual df (descriptive)", Safe(deviance / df), Nothing, Nothing},
            {"Scaled deviance reduction (chi-square reference)", Safe(lr), If(Finite(lr), CType(lrDf, Object), Nothing), Safe(pValue)},
            {"Native log likelihood (Pearson scale evaluation)", If(nonunit OrElse Not inference, Nothing, Safe(fit.LogLikelihood)), Nothing, Nothing},
            {"Native AIC (fixed dispersion 1)", If(nonunit OrElse Not inference, Nothing, Safe(fit.AIC)), Nothing, Nothing},
            {"Native AICc (fixed dispersion 1)", If(nonunit OrElse Not inference, Nothing, Safe(fit.AICc)), Nothing, Nothing},
            {"Native BIC (fixed dispersion 1)", If(nonunit OrElse Not inference, Nothing, Safe(fit.BIC)), Nothing, Nothing},
            {"IRLS iterations", native(14, 0), Nothing, Nothing},
            {"Absolute objective deviance change", Safe(CDbl(native(15, 0))), Nothing, Nothing},
            {"Converged", fit.Converged, Nothing, Nothing}
        }
        Return New OutputTableArtifact(Prefix & "fit", New ResultTableOutputModel(rows, headerTopRows:=1, headerLeftColumns:=1,
            pvalueCells:={New ResultTableCellAddress(16, 3)}))
    End Function

    Private Shared Function Coefficients(input As PreparedGammaGlmInput, options As GammaGlmAnalysisOptions, fit As GLM,
                                         inference As Boolean) As OutputTableArtifact
        Dim names = input.Model.PredictorNames, stats = fit.results.CoeffsZ_vals
        Dim values(names.Count, 6) As Object
        Dim heads = {"Coefficient", "Estimate (" & options.Link.ToString() & " scale)", "Model-based SE",
            "Wald z", "Two-sided P-value", Level(options) & " CI lower", Level(options) & " CI upper"}
        For c As Integer = 0 To heads.Length - 1
            values(0, c) = heads(c)
        Next
        For i As Integer = 0 To names.Count - 1
            values(i + 1, 0) = names(i)
            values(i + 1, 1) = Safe(stats(i, 0))
            If Not inference Then Continue For
            For c As Integer = 1 To stats.GetLength(1) - 1
                values(i + 1, c + 1) = Safe(stats(i, c))
            Next
        Next
        Return New OutputTableArtifact(Prefix & "coefficients", New ResultTableOutputModel(values,
            headerTopRows:=1, headerLeftColumns:=1, pvalueColumns:={4}))
    End Function

    Private Shared Sub AddMeanRatios(input As PreparedGammaGlmInput, options As GammaGlmAnalysisOptions, fit As GLM,
                                     inference As Boolean, tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning))
        Dim effectList = input.Model.CountDesign.Effects.Effects
        If effectList.Any(Function(effect) effect.Spec.Kind <> "MainEffect") Then Return
        If Not input.Model.IncludesIntercept AndAlso input.Factors.Count > 0 Then Return
        Dim first = If(input.Model.IncludesIntercept, 1, 0)
        Dim names = input.Model.PredictorNames
        If first = names.Count Then Return
        Dim stats = fit.results.CoeffsZ_vals
        Dim values(names.Count - first, 3) As Object
        values(0, 0) = "Coefficient"
        values(0, 1) = "Mean ratio (one unit or coded level, other predictors and offset fixed)"
        values(0, 2) = Level(options) & " CI lower"
        values(0, 3) = Level(options) & " CI upper"
        Dim unavailable = False
        For i As Integer = first To names.Count - 1
            Dim row = i - first + 1
            values(row, 0) = names(i)
            values(row, 1) = Ratio(stats(i, 0))
            If inference Then
                values(row, 2) = Ratio(stats(i, 4))
                values(row, 3) = Ratio(stats(i, 5))
            End If
            unavailable = unavailable OrElse values(row, 1) Is Nothing OrElse
                (inference AndAlso (values(row, 2) Is Nothing OrElse values(row, 3) Is Nothing))
        Next
        If unavailable Then warnings.Add(New AnalysisWarning("gamma-glm.ratio-unavailable",
            "Some mean ratios or limits exceed the available numeric range. See the log-scale coefficient table."))
        tables.Add(Table("mean-ratios", values))
    End Sub

    Private Shared Function Ratio(value As Double) As Object
        Dim exponential = Math.Exp(value)
        Return If(exponential > 0.0R, Safe(exponential), Nothing)
    End Function

    Private Shared Function CovarianceTable(input As PreparedGammaGlmInput, variance As Double(,), phi As Double,
                                            available As Boolean) As OutputTableArtifact
        Dim names = input.Model.PredictorNames
        Dim values(names.Count, names.Count) As Object
        values(0, 0) = "Coefficient covariance (Pearson-scaled)"
        For i As Integer = 0 To names.Count - 1
            values(0, i + 1) = names(i)
            values(i + 1, 0) = names(i)
            For j As Integer = 0 To names.Count - 1
                If available Then values(i + 1, j + 1) = Safe(variance(i, j) * phi)
            Next
        Next
        Return Table("covariance", values)
    End Function

    Private Shared Function Iterations(input As PreparedGammaGlmInput, fit As GLM) As OutputTableArtifact
        Dim history = fit.pItInfo, names = input.Model.PredictorNames
        Dim values(names.Count + 2, history.GetLength(1)) As Object
        values(0, 0) = "Fit trace"
        For row As Integer = 0 To names.Count - 1
            values(row + 1, 0) = names(row)
        Next
        values(names.Count + 1, 0) = "Native residual deviance (unweighted row sum)"
        values(names.Count + 2, 0) = "Absolute prior-weighted objective deviance change"
        For i As Integer = 0 To history.GetLength(1) - 1
            values(0, i + 1) = "Iteration " & (i + 1).ToString(CultureInfo.InvariantCulture)
            For j As Integer = 0 To names.Count - 1
                values(j + 1, i + 1) = Safe(history(j, i))
            Next
            If history(names.Count, i) >= 0.0R Then values(names.Count + 1, i + 1) = Safe(history(names.Count, i))
            If i > 0 Then values(names.Count + 2, i + 1) = Safe(history(names.Count + 1, i))
        Next
        Return Table("iterations", values)
    End Function

    Private Shared Sub AddDiagnostics(output As RegressionDiagnosticOutput, residuals As Object(,),
                                      y As Double(), means As Double(), contributions As Double(), rank As Integer,
                                      nonunit As Boolean, inference As Boolean, warnings As List(Of AnalysisWarning))
        Dim n = y.Length
        Dim raw(n - 1), dev(n - 1), pearson(n - 1), leverage(n - 1), devStd(n - 1), pearsonStd(n - 1), cook(n - 1) As Double
        Dim trace = 0.0R, projection = True, unavailable = False
        For i As Integer = 0 To n - 1
            Dim h = CDbl(residuals(i + 1, 3))
            leverage(i) = h
            projection = projection AndAlso Finite(h) AndAlso h >= 0.0R AndAlso h <= 1.000000000001R
            trace += h
        Next
        projection = projection AndAlso Math.Abs(trace - rank) <= 0.000001R * rank
        For i As Integer = 0 To n - 1
            raw(i) = y(i) - means(i)
            dev(i) = Math.Sign(raw(i)) * Math.Sqrt(contributions(i))
            pearson(i) = raw(i) / means(i)
            Dim resolved = projection AndAlso 1.0R - leverage(i) > 0.000000000001R
            If Not projection Then leverage(i) = Double.NaN
            Dim root = If(resolved, Math.Sqrt(1.0R - leverage(i)), Double.NaN)
            devStd(i) = dev(i) / root
            pearsonStd(i) = pearson(i) / root
            cook(i) = If(resolved AndAlso inference AndAlso Not nonunit, CDbl(residuals(i + 1, 6)), Double.NaN)
            unavailable = unavailable OrElse Not resolved
        Next
        output.AddNumbers(RegressionDiagnosticOutput.ResidualHeader, raw)
        output.AddNumbers("Signed deviance residual (unweighted)", dev)
        output.AddNumbers("Pearson residual (unweighted)", pearson)
        output.AddNumbers(RegressionDiagnosticOutput.LeverageHeader, leverage)
        output.AddNumbers("Deviance residual / sqrt(1 - leverage)", devStd)
        output.AddNumbers("Pearson residual / sqrt(1 - leverage)", pearsonStd)
        If Not nonunit AndAlso inference Then output.AddNumbers(RegressionDiagnosticOutput.InfluenceHeader, cook)
        If unavailable Then warnings.Add(New AnalysisWarning("gamma-glm.influence-unavailable",
            "The available precision did not resolve leverage or its complement for some observations. Dependent diagnostics are blank."))
    End Sub

    Private Shared Function DesignTable(input As PreparedGammaGlmInput) As OutputTableArtifact
        Dim design = input.Model.CountDesign
        Dim table As New ResultTable
        table.AddTitle("Model specification")
        table.AddHeaderTopRow({"Term", "Coefficient"})
        Dim data(input.Model.DesignColumnCount - 1, 1) As Object
        For i As Integer = 0 To input.Model.DesignColumnCount - 1
            data(i, 0) = input.ColumnEffects(i)
            data(i, 1) = input.Model.PredictorNames(i)
        Next
        table.SetBody(data)
        If design.OffsetName IsNot Nothing Then table.AddFootnote("Offset on the selected link scale: " & design.OffsetName)
        If design.WeightName IsNot Nothing Then table.AddFootnote("Prior weight: " & design.WeightName)
        For Each factor In input.Factors
            Dim coding = String.Join(", ", factor.Levels.Select(
                Function(level) level.Code.ToString("R", CultureInfo.InvariantCulture) & " = " & level.Value.DisplayText))
            Dim baseline = If(factor.Reference Is Nothing, "coded levels", "reference " & factor.Reference.Value.DisplayText)
            table.AddFootnote(factor.ColumnName & " (" & baseline & "): " & coding)
        Next
        Return OutputTableArtifact.FromTable(Prefix & "design", table)
    End Function

    Private Shared Function OmissionsTable(input As PreparedGammaGlmInput) As OutputTableArtifact
        Dim values(input.Omissions.Count, 2) As Object
        values(0, 0) = "Omitted worksheet row" : values(0, 1) = "Selected row" : values(0, 2) = "Reason"
        For i As Integer = 0 To input.Omissions.Count - 1
            Dim row = input.Omissions(i).Row
            values(i + 1, 0) = If(row.WorksheetRow > 0, CType(row.WorksheetRow, Object), Nothing)
            values(i + 1, 1) = row.SelectedRow
            values(i + 1, 2) = input.Omissions(i).Reason
        Next
        Return Table("omissions", values)
    End Function

    Private Shared Function Table(suffix As String, values As Object(,)) As OutputTableArtifact
        Return New OutputTableArtifact(Prefix & suffix, New ResultTableOutputModel(values, headerTopRows:=1))
    End Function

    Private Shared Function Level(options As GammaGlmAnalysisOptions) As String
        Return ((1.0R - options.Alpha) * 100.0R).ToString("0.##", CultureInfo.InvariantCulture) & "%"
    End Function

    Private Shared Function Safe(value As Double) As Object
        Return If(Finite(value), CType(value, Object), Nothing)
    End Function

    Private Shared Function OptionalNumber(value As Double) As Double?
        Return If(Finite(value), CType(value, Double?), Nothing)
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return RegressionRequestPolicy.Finite(value)
    End Function
End Class
