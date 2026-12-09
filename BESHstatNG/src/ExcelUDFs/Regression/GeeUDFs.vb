Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Matrix
Imports BESHStatNG.Core.WorksheetCompatibility
Imports BESHStatNG.Core.distributions
Imports BESHStatNG.Excel.Common

Imports System
Imports System.Collections.Concurrent
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core.regression, BESHStatNG.regression
Imports ExcelDna.Integration

Namespace WorksheetFunctions

    ''' <summary>
    ''' Worksheet functions for generalized estimating equations with reusable handle-based workflow from Excel.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' These worksheet functions expose marginal regression models for clustered, repeated-measures, and longitudinal data.
    ''' The marginal mean model is
    ''' <c>g(μ_ij) = η_ij = β_0 + x_ij'β + o_ij</c>,
    ''' where <c>μ_ij = E[Y_ij | x_ij]</c>, <c>g(·)</c> is the selected link, and <c>o_ij</c> is an optional offset.
    ''' Unlike subject-specific random-effects models, generalized estimating equations target the average population-level response.
    ''' </para>
    ''' <para>
    ''' Correlation within a cluster is represented through a working covariance matrix of the form
    ''' <c>V_i = φ A_i^{1/2} R_i(α) A_i^{1/2}</c>,
    ''' where <c>A_i</c> contains the marginal variances implied by the chosen family,
    ''' <c>R_i(α)</c> is the working correlation matrix, and <c>φ</c> is a scale parameter.
    ''' Supported working structures include independence, exchangeable correlation, autoregressive correlation, Toeplitz lag correlation, And an unstructured correlation matrix.
    ''' </para>
    ''' <para>
    ''' For omitted or unit case weights, the fitted coefficients solve the estimating equations
    ''' <c>Σ_i D_i' V_i^{-1} (y_i - μ_i) = 0</c>,
    ''' where <c>D_i = ∂μ_i/∂β</c>.
    ''' Estimation alternates between updating the mean parameters and updating the working association parameters.
    ''' Large-sample inference can be based on a model-based covariance, a robust sandwich covariance,
    ''' or a bias-reduced sandwich correction.
    ''' </para>
    ''' <para>
    ''' As with the GLM worksheet functions, the fit function caches the fitted model in memory and returns a text handle.
    ''' The remaining worksheet functions reuse that handle to return coefficient summaries, diagnostics, residuals,
    ''' predictions, and explicit cleanup without refitting.
    ''' </para>
    ''' <para>
    ''' Predictor formulas reuse the same regression-formula infrastructure as the generalized linear-model UDFs.
    ''' The intercept is included by default. GEE-only RHS '0 + A' or 'A - 1' removes it; categorical expansions then retain all fitted levels.
    ''' </para>
    ''' </remarks>
    Public Module GEEUDFs

        Private ReadOnly _geeCache As New ConcurrentDictionary(Of String, GeeHandle)(StringComparer.OrdinalIgnoreCase)

        Private Class GeeHandle
            Public Property Handle As String
            Public Property Model As GEE
            Public Property LinkObject As Global.BESHStatNG.Core.regression.Link
            Public Property VarNames As String()
            Public Property ExpandedPredictorNames As String()
            Public Property RawVarNames As String()
            Public Property RawPredictorKeys As String()
            Public Property RawPredictorAbsoluteLetters As String()
            Public Property RequiredRawVarNames As String()
            Public Property RequiredRawPredictorKeys As String()
            Public Property DesignSpec As RegressionFormulaDesignSpec
            Public Property OmitCategoricalReference As Boolean
            Public Property HasOffset As Boolean
            Public Property HasWeights As Boolean
            Public Property IncludeIntercept As Boolean = True
            Public Property AdmissionSummary As GeeAdmissionSummary
            Public Property HasTime As Boolean
            Public Property FittedDesign As Double(,)
            Public Property FittedTimeValues As Double()
            Public Property ClusterVarName As String
            Public Property FamilyName As String
            Public Property LinkName As String
            Public Property CovarianceName As String
            Public Property StandardErrorType As String
            Public Property Alpha As Double
        End Class

        Private Class GeeLsmEstimateProfileValue
            Inherits Global.BESHStatNG.Excel.Common.UdfLsmProfileValue
        End Class

        Private Class GeeLsmEstimateComponent
            Inherits Global.BESHStatNG.Excel.Common.UdfGeeComponent(Of GeeLsmEstimateProfileValue)
        End Class

        Private Class GeeLsmEstimateAtProfile
            Inherits Global.BESHStatNG.Excel.Common.UdfGeeAtProfile(Of GeeLsmEstimateProfileValue)
        End Class

        ''' <summary>
        ''' Fits a generalized estimating equation model and returns a reusable handle.
        ''' </summary>
        ''' <param name="y">
        ''' Numeric response vector (single column) with one observation per row.
        ''' Typical uses include repeated binary outcomes, repeated counts, and continuous outcomes observed within clusters.
        ''' </param>
        ''' <param name="x">
        ''' Raw predictor matrix with one row per observation.
        ''' Rows must align with <paramref name="y"/>, <paramref name="clusterId"/>, and the optional time, offset, and weight inputs.
        ''' </param>
        ''' <param name="clusterId">
        ''' Cluster or subject identifier (single column).
        ''' Observations with the same identifier are treated as belonging to the same marginal-response cluster.
        ''' The identifier may be numeric or text.
        ''' </param>
        ''' <param name="time">
        ''' Optional within-cluster ordering variable (single column).
        ''' GUI/UDF geeData import orders observations within each cluster by this variable before the Core setter. Direct Core/Common requests retain setter occurrence.
        ''' Weighted AR uses observed occurrence adjacency rather than numeric gaps; Toeplitz/Unstructured use their sorted global effective label slots/pairs.
        ''' When omitted, the current row order within each cluster is used.
        ''' </param>
        ''' <param name="varNames">
        ''' Optional raw predictor names supplied as a comma-separated list or as a one-row/one-column range.
        ''' These names are used by the formula parser and by the returned coefficient table.
        ''' </param>
        ''' <param name="family">
        ''' Response family for the marginal variance structure.
        ''' Accepted values include <c>binomial</c> (default), <c>poisson</c>, <c>negative binomial</c>/<c>nb</c>, <c>gaussian</c>, and <c>gamma</c>.
        ''' Representative variance functions are
        ''' <c>μ(1-μ)</c> for Binomial,
        ''' <c>μ</c> for Poisson,
        ''' <c>μ + α μ²</c> for Negative Binomial,
        ''' constant variance for Gaussian, and
        ''' <c>φ μ²</c> for Gamma-type modeling.
        ''' </param>
        ''' <param name="link">
        ''' Optional link function <c>g(·)</c> in <c>g(μ_ij)=η_ij</c>.
        ''' If omitted, the family's canonical or default link is used.
        ''' Accepted values include <c>logit</c>, <c>probit</c>, <c>log</c>, <c>identity</c>, <c>sqrt</c>, <c>inverse</c>, and <c>power</c> when compatible with the chosen family.
        ''' </param>
        ''' <param name="covariance">
        ''' Working-correlation structure.
        ''' Accepted values include <c>independence</c> (default), <c>exchangeable</c>, <c>autoregressive</c>/<c>ar1</c>, <c>toeplitz</c>/<c>toep</c>, and <c>unstructured</c>.
        ''' The working structure affects efficiency and covariance estimation but not the interpretation of the mean model itself.
        ''' </param>
        ''' <param name="stdErrType">
        ''' Covariance estimator used for coefficient standard errors.
        ''' Accepted values are <c>robust</c> (default), <c>naive</c>, and <c>bias reduced</c>.
        ''' With omitted or unit weights the robust option returns the sandwich covariance
        ''' <c>B^{-1} C B^{-1}</c>,
        ''' while the default unweighted naive option returns the model-based covariance
        ''' <c>φ B^{-1}</c>.
        ''' </param>
        ''' <param name="offset">
        ''' Optional numeric offset vector (single column).
        ''' The offset enters additively on the link scale:
        ''' <c>η_ij = β_0 + x_ij'β + o_ij</c>.
        ''' Under a log link this is commonly used for log-exposure or log-person-time adjustment.
        ''' </param>
        ''' <param name="weights">
        ''' Optional nonnegative case weights (single column), retained in response-row order.
        ''' Finite positive case weights enter the score as D' V^-1 W (y-mu); zero-weight rows are excluded before design and cluster construction.
        ''' Nonunit weights use the right-weight estimating equations and admitted per-structure association laws for all five built-in working structures. Inspect current root, domain, conditioning and resource diagnostics; implementation is not a universal convergence/inference guarantee. Weighted QIC/QICu are unavailable. Classification uses case weights separately; residual queries default to raw unweighted definitions.
        ''' </param>
        ''' <param name="formula">
        ''' Optional right-hand-side formula used to expand the raw predictor matrix before fitting.
        ''' If omitted or blank, all raw predictor columns are included as continuous main effects.
        ''' Use RHS <c>0 + A</c> or <c>A - 1</c> for no intercept, and <c>1</c> for an intercept-only model.
        ''' Formula expansion can create transformed terms, continuous-continuous interactions, categorical indicators, categorical-continuous interactions, and categorical-categorical interactions while preserving a consistent design for prediction.
        ''' </param>
        ''' <param name="formulaAddressing">
        ''' Formula-addressing mode: <c>relative</c> (default), <c>absolute</c>, or <c>names</c>.
        ''' This controls whether formula tokens refer to columns by relative worksheet letters, absolute worksheet letters, or supplied variable names.
        ''' </param>
        ''' <param name="dispersion">
        ''' Optional fixed NB2 dispersion parameter used only when <paramref name="family"/> is Negative Binomial.
        ''' In that parameterization the marginal variance is <c>μ + α μ²</c>, so this argument supplies the value of <c>α</c>.
        ''' </param>
        ''' <param name="power">
        ''' Optional power parameter used only when <paramref name="link"/> is <c>power</c>.
        ''' </param>
        ''' <param name="maxIter">
        ''' Maximum number of mean/correlation updating iterations (default 20).
        ''' </param>
        ''' <param name="tol">
        ''' Positive convergence tolerance for successive parameter updates (default 1E-8).
        ''' </param>
        ''' <param name="alpha">
        ''' Two-sided significance level used for confidence intervals stored with the fitted result (default 0.05).
        ''' This affects inferential reporting only and does not change the fitted coefficients.
        ''' </param>
        ''' <param name="useP">
        ''' Optional logical flag controlling the denominator adjustments used in scale and association-parameter updates.
        ''' When TRUE, the fitting routine applies parameter-count adjustments analogous to small-sample corrections used in some GEE software.
        ''' </param>
        ''' <param name="startParams">
        ''' Optional starting values for the mean-model coefficients, supplied as a one-row/one-column range or a comma/space-separated text list.
        ''' When included, the intercept starting value is first; otherwise supply only predictor coefficients in expanded design order.
        ''' </param>
        ''' <returns>
        ''' A text handle identifying the fitted model within the current Excel session.
        ''' The handle can be passed to the associated summary, diagnostics, residual, prediction, and cleanup worksheet functions without refitting.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This function fits the population-averaged model defined by
        ''' <c>g(μ_ij)=X_effective,ij β+o_ij</c>, with one automatic intercept only when requested,
        ''' together with the default omitted/unit-weight estimating equations
        ''' <c>Σ_i D_i'V_i^{-1}(y_i-μ_i)=0</c>.
        ''' The family determines <c>A_i</c>, the working-correlation structure determines <c>R_i(α)</c>, and the selected covariance type determines how standard errors are reported.
        ''' </para>
        ''' <para>
        ''' Omitted/unit-weight estimation alternates between updating the mean coefficients using a Fisher-scoring-style linear solve
        ''' and updating the working association parameters from the current standardized residual pattern.
        ''' Omitted/unit-weight fits retain the existing coefficient-change convergence policy.
        ''' Weighted Exchangeable additionally certifies the current score and raw association moment. Its specified Independence or explicit coefficient start with rho0 is primary; a certified primary root is retained.
        ''' Only a classified numerical failure or absent primary certificate permits a bounded safeguarded coupled fallback using declared seeds and the remaining requested controls. The first certified root wins; QL and oracle proximity do not choose a root.
        ''' Multiple valid roots can exist. Inspect the actual route, stop reason and nonconvergence diagnostics; a finite budget does not guarantee convergence or uniqueness.
        ''' The nonunit automatic independence-reference stage first uses at most 128 scoring attempts, then strict normalized-score Jacobian fallback only with remaining controls.
        ''' For automatic nonunit starts above 2048 effective rows, a GEE-only nondense family-start/weighted-projection candidate route bypasses the inherited auxiliary GLM n-by-n offset temporary exceeding 32 MiB per array.
        ''' Projection candidates use the actual p-column design and subtract offset once; only the existing stationary weighted Independence certificate makes a start usable. A seed pseudoinverse does not substitute for strict main/inference solves. Ordinary GLM and omitted/unit resources/seed chronology are unchanged.
        ''' A valid explicit nonunit coefficient start is used directly without an unused stationary Independence prerequisite, since weighted QIC/QICu are unavailable.
        ''' Weighted Exchangeable bounds auxiliary GLM seed Maxiter to 383 and reference attempts to 384; these are separate from the main 128-primary plus four 64-attempt fallback budget sharing the requested Maxiter+1 allowance.
        ''' Lower requested controls remain effective. Weighted Independence retains its existing requested reference allowance. A failed/cancelled seed stage publishes no trial mean or independence covariance, while an accepted main fit retains its established partial-output policy.
        ''' </para>
        ''' <para>
        ''' For nonunit case weights define <c>K_i = D_i' V0_i^{-1} W_i</c>,
        ''' <c>B = sum_i K_i D_i</c>, and <c>s_i = K_i (y_i-mu_i)</c>, where V0 omits the common scale.
        ''' The coefficient score is <c>sum_i s_i = 0</c>; B need not be symmetric.
        ''' Robust covariance is <c>B^{-1} (sum_i s_i s_i') B^{-T}</c>.
        ''' Model-based covariance assumes actual residual covariance <c>Sigma_i = phi V0_i</c> and is
        ''' <c>B^{-1} (sum_i K_i Sigma_i K_i') B^{-T}</c>; it is not the frequency-weight naive inverse.
        ''' Bias reduction solves <c>(I-D_i B^{-1} K_i) a_i = y_i-mu_i</c> before forming adjusted cluster scores.
        ''' A failed/rank-deficient inference solve is unavailable; no ridge covariance is manufactured.
        ''' Nonunit weights support all five built-in structures subject to their domain, root, conditioning and resource availability rules. Finite original-weight QL is available;
        ''' weighted QIC/QICu are unavailable and their diagnostic values are NaN. Compare weighted QL only with identical retained rows, weights, family primitive/additive constants and scale convention.
        ''' Weighted bias reduction evaluates the same general leverage law stably: t_i=(sum other-cluster B_j)^{-1} K_i r_i and a_i=r_i+D_i t_i, with covariance from the scaled influence Gram.
        ''' Strict general leverage/other-cluster solves and reconstructed residual checks remain required. Two tested nonconverged Binomial-Log predictor-only Exchangeable states have unavailable MD under this guard; no all-cases MD guarantee is made.
        ''' Weighted bias reduction remains unavailable above 1024 effective rows per cluster or when its solves are unreliable; already completed raw model/robust covariance remains distinct from this later failure.
        ''' The fitted GEE forces Pearson scale for all families. EstimateScale(False) and residual-specific fixed-family/no-scale routes can use 1 instead and must not be confused with the fitted covariance scale.
        ''' Weighted AR(1) uses effective observed occurrence positions, ignoring numeric label gaps/repeats; WCORR uses position=1..maximum cluster length.
        ''' Toeplitz uses global sorted distinct effective label-slot lag, and Unstructured uses those label pairs; without time, synthesized positions provide labels.
        ''' Repeated mapped labels within a weighted Toeplitz/Unstructured cluster and unidentified required pairs/lags are precise prefit refusals. Sparse UseP cell handling and raw/effective identity-shrink matrices are explicit diagnostics.
        ''' AR/Toeplitz/Unstructured use a coupled primary from the elected mean start and raw association zero; only a failed or uncertified primary permits declared deterministic fallback, and the first certified root wins.
        ''' Only exact Gaussian-Identity full-structure fits still uncertified after all four declared coupled routes may try conditional-mean elimination, beta(a)=B(a)^{-1}c(a), then the unchanged raw association equations.
        ''' Its zero/latest-association seeds use only remaining shared attempts/evaluations/work and still require the original full score/moment/scaled-Jacobian certificate. Cancellation, interruption or exhausted controls never start this extra route; previously certified results return before it.
        ''' Their bounded coupled primary/fallback shares at most 256 main attempts within requested controls, with a separate 256 automatic seed/reference bound; total unknowns at most 128, T/UN global slots at most 128 and physical pairs at most 2^20. A published algebra-work proxy is not CPU time, exact flops or overall fit cost.
        ''' Dense AR WCORR above 1024 positions is unavailable without erasing other valid analytic fit fields; default/unit labels and numerical routes remain unchanged.
        ''' Automatic nonunit initialization requires an interior stationary Independence reference under the existing numerical guards.
        ''' Such a reference may not exist, for example when a Binomial Identity likelihood has its optimum on a mean boundary.
        ''' Failure to establish this reference does not establish correlated-model infeasibility or universal lack of support for the family/link.
        ''' Failed initialization returns an explanation and registers no fitted handle. A valid explicit start does not guarantee a completed correlated fit.
        ''' Multiple roots, data-dependent numerical noncompletion and guarded inference unavailability remain possible; a finite covariance alone is not a convergence certificate.
        ''' </para>
        ''' <para>
        ''' The returned coefficients are marginal, not cluster-specific.
        ''' For example, under a Binomial-logit GEE, exponentiating a slope yields a marginal odds ratio;
        ''' under a log link, exponentiating a slope yields a multiplicative effect on the marginal mean.
        ''' </para>
        ''' <para>
        ''' Acquisition excludes rows with missing, nonnumeric or non-finite required values rather than imputing them.
        ''' Negative finite case weights are rejected. Zero-weight rows are excluded before categorical coding and effective cluster construction.
        ''' Clusters are then sorted internally, and observations within each cluster are ordered by the supplied time variable when one is provided.
        ''' The saved typed admission summary reports original admitted rows before zero-weight exclusion, effective rows/clusters and case-weight sum. Core diagnostics separately name the rows supplied to its setter.
        ''' TESTS and qualified SUMMARY outputs expose these distinct stages; Core does not reconstruct upstream excluded rows from an already filtered input.
        ''' </para>
        ''' <para>
        ''' If <c>formulaAddressing="absolute"</c> is used, the predictor argument should be a direct worksheet range so absolute worksheet column letters can be resolved.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.REGR.GEE_FIT(A2:A101,B2:D101,E2:E101)
        ''' =BESH.REGR.GEE_FIT(A2:A101,B2:E101,F2:F101,G2:G101,"Age,BMI,Treat,Visit","binomial","logit","exchangeable","robust")
        ''' =BESH.REGR.GEE_FIT(A2:A101,B2:D101,E2:E101,,"Dose,Age,Stage","poisson","log","ar1","robust",H2:H101,,"A + B + factor(C) + factor(C):B")
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_FIT",
            Category:="BESHStatNG - Regression Models",
            Description:="Fits a generalized estimating equation model and returns a reusable handle.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_FIT(
            <ExcelArgument(Name:="y", Description:="Numeric response vector (single column).")> y As Object,
            <ExcelArgument(AllowReference:=True, Name:="x", Description:="Raw predictor matrix with one row per observation.")> x As Object,
            <ExcelArgument(Name:="clusterId", Description:="Cluster or subject identifier (single column).")> clusterId As Object,
            <ExcelArgument(Name:="time", Description:="Optional within-cluster ordering variable (single column).")> Optional time As Object = Nothing,
            <ExcelArgument(Name:="varNames", Description:="Optional raw predictor names as a comma-separated list or a one-row/one-column range.")> Optional varNames As Object = Nothing,
            <ExcelArgument(Name:="family", Description:="Marginal family: ""binomial"" (default), ""poisson"", ""negative binomial"" / ""nb"", ""gaussian"", or ""gamma"".")> Optional family As Object = Nothing,
            <ExcelArgument(Name:="link", Description:="Optional link function. Defaults to the family's canonical/default link.")> Optional link As Object = Nothing,
            <ExcelArgument(Name:="covariance", Description:="Working-correlation structure: ""independence"" (default), ""exchangeable"", ""autoregressive"" / ""ar1"", ""toeplitz"" / ""toep"", or ""unstructured"".")> Optional covariance As Object = Nothing,
            <ExcelArgument(Name:="stdErrType", Description:="Coefficient covariance type: ""robust"" (default), ""naive"", or ""bias reduced"".")> Optional stdErrType As Object = Nothing,
            <ExcelArgument(Name:="offset", Description:="Optional numeric offset vector (single column).")> Optional offset As Object = Nothing,
            <ExcelArgument(Name:="weights", Description:="Optional nonnegative case weights (single column).")> Optional weights As Object = Nothing,
            <ExcelArgument(Name:="formula", Description:="Optional RHS formula used to expand the raw predictor matrix.")> Optional formula As Object = Nothing,
            <ExcelArgument(Name:="formulaAddressing", Description:="Formula-addressing mode: ""relative"" (default), ""absolute"", or ""names"".")> Optional formulaAddressing As Object = Nothing,
            <ExcelArgument(Name:="dispersion", Description:="Optional fixed NB2 dispersion parameter used only for the negative-binomial family.")> Optional dispersion As Object = Nothing,
            <ExcelArgument(Name:="power", Description:="Optional power parameter used only when link=""power"".")> Optional power As Object = Nothing,
            <ExcelArgument(Name:="maxIter", Description:="Maximum mean/correlation updating iterations (default 20).")> Optional maxIter As Object = Nothing,
            <ExcelArgument(Name:="tol", Description:="Convergence tolerance (default 1E-8).")> Optional tol As Object = Nothing,
            <ExcelArgument(Name:="alpha", Description:="Two-sided alpha used internally for confidence intervals (default 0.05).")> Optional alpha As Object = Nothing,
            <ExcelArgument(Name:="useP", Description:="TRUE to use parameter-count adjustments in the scale and association updates.")> Optional useP As Object = Nothing,
            <ExcelArgument(Name:="startParams", Description:="Optional starting values for the mean-model coefficients.")> Optional startParams As Object = Nothing
        ) As Object

            If ExcelDnaUtil.IsInFunctionWizard() Then Return "GEE_FIT (editing...)"

            Try
                Dim imported As geeData = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetGeeData(y, x, clusterId, time, varNames, offset, weights, imported) Then
                    Return ExcelError.ExcelErrorValue
                End If

                imported.ExcludeZeroWeightRows()
                Dim formulaText As String = Nothing, includeIntercept As Boolean, interceptOnly As Boolean, formulaError As String = Nothing
                If Not GeeFormulaPolicy.TryParseIntercept(AsString(formula), formulaText, includeIntercept, interceptOnly, formulaError) Then Return "#VALUE! " & formulaError
                If imported.nCols = 1 AndAlso String.IsNullOrWhiteSpace(formulaText) Then interceptOnly = True

                Dim addressingMode As String = Global.BESHStatNG.UdfDataImport.GetFormulaAddressingMode(formulaAddressing, "relative")
                Dim allowRelativeColumnLetters As Boolean = False
                Dim allowAbsoluteColumnLetters As Boolean = False
                Dim allowQuotedVariableNames As Boolean = True

                Select Case addressingMode
                    Case "absolute"
                        allowAbsoluteColumnLetters = True
                    Case "names"
                        allowQuotedVariableNames = True
                    Case Else
                        allowRelativeColumnLetters = True
                        addressingMode = "relative"
                End Select

                Dim absoluteColumnLetters As String() = Nothing
                If allowAbsoluteColumnLetters AndAlso Not String.IsNullOrWhiteSpace(formulaText) Then
                    If Not Global.BESHStatNG.UdfDataImport.TryGetAbsoluteColumnLetters(x, imported.nCols - 1, absoluteColumnLetters) Then
                        Return ExcelError.ExcelErrorValue
                    End If
                End If

                Dim designBuild As RegressionFormulaRegressionDataBuildResult = Nothing
                Dim designErr As String = Nothing
                If interceptOnly Then
                    Dim response(imported.nRows - 1, 0) As Double
                    For i = 0 To imported.nRows - 1 : response(i, 0) = CDbl(imported.FinalData(i, 0)) : Next
                    designBuild = New RegressionFormulaRegressionDataBuildResult With {
                        .RegressionDataMatrix = response, .RegressionDataVarNames = {imported.varNames(0)},
                        .ExpandedPredictorNames = Array.Empty(Of String)(), .FullRawPredictorNames = Array.Empty(Of String)(),
                        .FullRawPredictorKeys = Array.Empty(Of String)(), .FullRawPredictorAbsoluteLetters = Array.Empty(Of String)(),
                        .RequiredRawPredictorNames = Array.Empty(Of String)(), .RequiredRawPredictorKeys = Array.Empty(Of String)(),
                        .DesignSpec = New RegressionFormulaDesignSpec()}
                ElseIf Not RegressionFormulaDesignService.TryBuildExpandedRegressionDataMatrixFromFormula(raw:=imported,
                                                                                                     yKey:=imported.varNames(0),
                                                                                                     result:=designBuild,
                                                                                                     errorMessage:=designErr,
                                                                                                     formulaText:=formulaText,
                                                                                                     absoluteColumnLetters:=absoluteColumnLetters,
                                                                                                     allowRelativeColumnLetters:=allowRelativeColumnLetters,
                                                                                                     allowAbsoluteColumnLetters:=allowAbsoluteColumnLetters,
                                                                                                     allowQuotedVariableNames:=allowQuotedVariableNames,
                                                                                                     omitCategoricalReference:=includeIntercept) Then
                    Return ExcelError.ExcelErrorValue
                End If

                Dim fitData As Double(,) = designBuild.RegressionDataMatrix
                Dim fitVarNames As String() = designBuild.RegressionDataVarNames
                Dim fitPredictorNames As String() = If(designBuild.ExpandedPredictorNames, New String() {})
                Dim fitOffset() As Double = If(imported.bOffset, imported.OffsetData, Nothing)
                Dim fitWeights() As Double = If(imported.bWeights, imported.WeightData, Nothing)
                Dim fitTime() As Double = If(imported.bTime, imported.TimeData, Nothing)
                Dim fitCluster() As Object = imported.ClusterIdData
                Dim rowIds() As Integer = imported.RowIds

                If fitData Is Nothing OrElse fitVarNames Is Nothing OrElse fitVarNames.Length < 1 Then Return ExcelError.ExcelErrorValue
                If fitCluster Is Nothing OrElse fitCluster.Length <> fitData.GetLength(0) Then Return ExcelError.ExcelErrorValue
                If Not Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.HasOnlyFinite(fitOffset) Then Return ExcelError.ExcelErrorValue
                If Not Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.HasOnlyFinite(fitWeights, True) Then Return ExcelError.ExcelErrorValue
                If Not Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.HasOnlyFinite(fitTime) Then Return ExcelError.ExcelErrorValue

                Dim alphaValue As Double = 0.05R
                If Not IsMissingArg(alpha) Then
                    If Not TryParseAlpha(alpha, alphaValue) Then Return ExcelError.ExcelErrorNum
                End If

                Dim maxIterValue As Integer = GetOptionalInt(maxIter, 20)
                Dim tolValue As Double = GetOptionalDouble(tol, 0.00000001R)
                Dim usePValue As Boolean = GetOptionalBool(useP, False)
                If maxIterValue < 1 Then Return ExcelError.ExcelErrorNum
                If Double.IsNaN(tolValue) OrElse Double.IsInfinity(tolValue) OrElse tolValue <= 0.0R Then Return ExcelError.ExcelErrorNum

                Dim familyCode As String = Global.BESHStatNG.UdfDataImport.GetRegressionFamilyCode(If(Not IsMissingArg(family), family, "binomial"))
                If String.IsNullOrWhiteSpace(familyCode) Then Return ExcelError.ExcelErrorValue

                Dim dispersionValue As Double = GetOptionalDouble(dispersion, 1.0R)
                If familyCode = "NegativeBinomial" Then
                    If Double.IsNaN(dispersionValue) OrElse Double.IsInfinity(dispersionValue) OrElse dispersionValue <= 0.0R Then Return ExcelError.ExcelErrorNum
                End If

                Dim fam As Global.BESHStatNG.Core.regression.Family = Global.BESHStatNG.Core.regression.createFamily(familyCode, dispersionValue)
                If fam Is Nothing Then Return ExcelError.ExcelErrorValue

                Dim linkName As String = Global.BESHStatNG.UdfDataImport.GetRegressionLinkName(link, fam.ToString())
                If String.IsNullOrWhiteSpace(linkName) Then Return ExcelError.ExcelErrorValue
                If Not fam.testLink(linkName) Then Return ExcelError.ExcelErrorValue

                Dim lnk As Global.BESHStatNG.Core.regression.Link = Nothing
                If String.Equals(linkName, "Power", StringComparison.OrdinalIgnoreCase) Then
                    If Not Not IsMissingArg(power) Then Return ExcelError.ExcelErrorNum
                    Dim powerValue As Double = GetOptionalDouble(power, Double.NaN)
                    If Double.IsNaN(powerValue) OrElse Double.IsInfinity(powerValue) OrElse powerValue = 0.0R Then Return ExcelError.ExcelErrorNum
                    lnk = Global.BESHStatNG.Core.regression.createLink("Power", powerValue)
                Else
                    lnk = Global.BESHStatNG.Core.regression.createLink(linkName)
                End If
                If lnk Is Nothing Then Return ExcelError.ExcelErrorValue

                Dim covName As String = ParseGeeCovarianceName(covariance)
                If String.IsNullOrWhiteSpace(covName) Then Return ExcelError.ExcelErrorValue
                Dim covStr As Global.BESHStatNG.Core.regression.GEEcovStruct = Global.BESHStatNG.Core.regression.createGEEcovMat(covName)
                If covStr Is Nothing Then Return ExcelError.ExcelErrorValue

                Dim seType As String = ParseGeeStandardErrorType(stdErrType)
                If String.IsNullOrWhiteSpace(seType) Then Return ExcelError.ExcelErrorValue

                Dim mdl As New GEE(fam, lnk, covStr, seType)
                Global.BESHStatNG.Excel.Common.GeeWorkflowPolicy.ConfigureUdfFit(mdl,
                    New Global.BESHStatNG.Excel.Common.RegressionOptions With {.Alpha = alphaValue, .MaximumIterations = maxIterValue, .Epsilon = tolValue,
                        .Residuals = False, .IterationDetails = False}, New Global.BESHStatNG.Excel.Common.GeeWorkflowOptions With {.UseP = usePValue})
                mdl.SetDataWithDesign(fitData,
                         fitCluster, includeIntercept,
                         rowIds,
                         fitOffset,
                         fitWeights,
                         fitTime)
                mdl.setVarNames(fitVarNames,
                                imported.ClusterIdVarName,
                                If(imported.bOffset, imported.OffsetVarName, Nothing),
                                If(imported.bWeights, imported.WeightVarName, Nothing),
                                If(imported.bTime, imported.TimeVarName, Nothing))

                Dim parsedStartParams() As Double = Nothing
                If Not IsMissingArg(startParams) Then
                    If Not Global.BESHStatNG.UdfDataImport.TryGetLooseNumericVector(startParams, parsedStartParams) Then Return ExcelError.ExcelErrorValue
                    If parsedStartParams Is Nothing OrElse parsedStartParams.Length <> GeeWorkflowPolicy.ExpandedParameterCount(fitData, includeIntercept) Then Return ExcelError.ExcelErrorNum
                    mdl.startParams = parsedStartParams
                End If

                mdl.Fit(parsedStartParams IsNot Nothing)

                If mdl.results Is Nothing OrElse mdl.results.Coeffs_est Is Nothing OrElse mdl.results.Coeffs_SEs Is Nothing Then
                    Return ExcelError.ExcelErrorValue
                End If

                Dim handleKey As String = "GEE:" & Guid.NewGuid().ToString("N")
                Dim h As New GeeHandle With {
                    .Handle = handleKey,
                    .Model = mdl,
                    .LinkObject = lnk,
                    .VarNames = Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesMetadata.CloneStringArray(If(mdl.results.varNames, New String() {})),
                    .ExpandedPredictorNames = Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesMetadata.CloneStringArray(fitPredictorNames),
                    .RawVarNames = Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesMetadata.CloneStringArray(If(designBuild.FullRawPredictorNames, New String() {})),
                    .RawPredictorKeys = Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesMetadata.CloneStringArray(If(designBuild.FullRawPredictorKeys, New String() {})),
                    .RawPredictorAbsoluteLetters = Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesMetadata.CloneStringArray(If(designBuild.FullRawPredictorAbsoluteLetters, New String() {})),
                    .RequiredRawVarNames = Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesMetadata.CloneStringArray(If(designBuild.RequiredRawPredictorNames, New String() {})),
                    .RequiredRawPredictorKeys = Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesMetadata.CloneStringArray(If(designBuild.RequiredRawPredictorKeys, New String() {})),
                    .DesignSpec = designBuild.DesignSpec,
                    .OmitCategoricalReference = includeIntercept,
                    .IncludeIntercept = includeIntercept,
                    .AdmissionSummary = GeeWorkflowPolicy.CaptureAdmission(imported),
                    .HasOffset = (fitOffset IsNot Nothing),
                    .HasWeights = (fitWeights IsNot Nothing),
                    .HasTime = imported.bTime,
                    .FittedDesign = Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.BuildGeeFittedDesign(fitData, includeIntercept),
 .FittedTimeValues = Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.CloneDoubleArray(fitTime),
                    .ClusterVarName = imported.ClusterIdVarName,
                    .FamilyName = fam.ToString(),
                    .LinkName = lnk.ToString(),
                    .CovarianceName = covStr.ToString(),
                    .StandardErrorType = seType,
                    .Alpha = alphaValue
                }

                _geeCache(handleKey) = h
                Return handleKey

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_FIT", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns the coefficient summary table for a fitted generalized estimating equation handle.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GEE_FIT</c>.</param>
        ''' <param name="includeHeader">TRUE to include a header row (default TRUE).</param>
        ''' <param name="alpha">Optional two-sided alpha for the displayed confidence intervals.</param>
        ''' <returns>
        ''' A rectangular coefficient table with one row per estimated mean-model parameter.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' The first rows retain the coefficient table on the link scale. For a genuine nonunit-weight,
        ''' predictor-only, zero-exclusion or qualified fit, additional eight-column rows labelled
        ''' 'GEE diagnostic' expose original admission and actual fit/availability/root-route diagnostics.
        ''' Ordinary converged omitted/unit-weight intercept-on fits without exclusions and with available
        ''' full-rank inference retain the original table shape. Diagnostic rows are not coefficients.
        ''' </para>
        ''' <para>
        ''' The coefficient table is reported on the link scale.
        ''' For each parameter the function returns the estimate <c>β̂</c>, its selected standard error,
        ''' the Wald statistic <c>Z = β̂ / SE(β̂)</c>, the associated large-sample two-sided p-value,
        ''' and a two-sided confidence interval of the form
        ''' <c>β̂ ± z_{1-α/2} SE(β̂)</c>.
        ''' </para>
        ''' <para>
        ''' The standard-error column reflects the covariance estimator chosen at fit time:
        ''' model-based, robust sandwich, or bias-reduced sandwich.
        ''' This affects inference but not the coefficient estimates themselves.
        ''' </para>
        ''' <para>
        ''' No exponentiation is applied automatically.
        ''' When a marginal odds ratio or marginal rate ratio is desired, users can exponentiate the returned coefficients and confidence limits externally.
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_SUMMARY",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns the coefficient summary table for a fitted generalized estimating equation handle.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_SUMMARY(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT.")> handle As Object,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row (default TRUE).")> Optional includeHeader As Object = Nothing,
            <ExcelArgument(Name:="alpha", Description:="Optional two-sided alpha for the displayed confidence intervals.")> Optional alpha As Object = Nothing
        ) As Object

            Try
                Dim h As GeeHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _geeCache, h) Then Return ExcelError.ExcelErrorNA

                Dim alphaValue As Double = h.Alpha
                If Not IsMissingArg(alpha) Then
                    If Not TryParseAlpha(alpha, alphaValue) Then Return ExcelError.ExcelErrorNum
                End If

                Dim beta() As Double = h.Model.results.Coeffs_est
                Dim se() As Double = h.Model.results.Coeffs_SEs
                If beta Is Nothing OrElse se Is Nothing Then Return ExcelError.ExcelErrorNA
                If beta.Length <> se.Length Then Return ExcelError.ExcelErrorNA

                Dim names() As String = Global.BESHStatNG.Excel.Common.GEEUDFsMetadata.BuildParameterNames(h.VarNames, beta.Length, h.IncludeIntercept)
                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim out As Object(,) = Global.BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation.BuildGeeSummaryTable(beta, se, names, hdr, alphaValue, h.IncludeIntercept)
                If h.AdmissionSummary IsNot Nothing Then
                    Dim converged As Boolean = False
                    Dim labels = If(h.Model.results.ModelTableLabels, Array.Empty(Of String)())
                    Dim convergenceRow = Array.IndexOf(labels, "Converged?")
                    Dim values = h.Model.results.ModelTableVals
                    If convergenceRow >= 0 AndAlso values IsNot Nothing AndAlso values.GetLength(0) > convergenceRow Then Boolean.TryParse(Convert.ToString(values(convergenceRow, 0), CultureInfo.InvariantCulture), converged)
                    Dim qualified = h.Model.HasNonUnitWeights OrElse Not h.IncludeIntercept OrElse
                        h.AdmissionSummary.ExcludedZeroWeightRowIds.Length > 0 OrElse Not converged OrElse
                        Not h.Model.FullRankRobustJointInferenceAvailable OrElse se.Any(Function(value) Double.IsNaN(value) OrElse Double.IsInfinity(value))
                    If qualified Then out = UdfCoxGeeReportPreparation.AppendGeeDiagnostics(out,
                        {h.AdmissionSummary.ToDiagnostic()}.Concat(h.Model.Diagnostics).Distinct())
                End If

                Return PreparePValueTableForUdf(out, 6)

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_SUMMARY", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns model-level diagnostics and fit statistics for a fitted generalized estimating equation handle.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GEE_FIT</c>.</param>
        ''' <param name="includeHeader">TRUE to include a header row (default TRUE).</param>
        ''' <returns>
        ''' A table of model-level statistics such as family, link, working correlation structure,
        ''' numbers of observations and clusters, cluster-size summaries, scale, quasi-information criteria,
        ''' iteration counts, convergence indicators, and computational time.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Because GEE is based on estimating equations rather than a full likelihood in the general correlated-data setting,
        ''' model comparison is commonly summarized by quasi-likelihood information criteria rather than standard likelihood-ratio tests.
        ''' The reported QIC and QICu values are based on the fitted quasi-likelihood and the selected covariance structure.
        ''' </para>
        ''' <para>
        ''' The scale row summarizes the estimated overdispersion or residual scale parameter <c>φ</c>.
        ''' The cluster-size rows describe the replication pattern that underlies the sandwich covariance and working-correlation updates.
        ''' </para>
        ''' <para>
        ''' The convergence rows report the last relative coefficient-change criterion and whether the stopping rule was met before the iteration limit.
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_TESTS",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns model-level diagnostics and fit statistics for a fitted generalized estimating equation handle.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_TESTS(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT.")> handle As Object,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row (default TRUE).")> Optional includeHeader As Object = Nothing
        ) As Object

            Try
                Dim h As GeeHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _geeCache, h) Then Return ExcelError.ExcelErrorNA

                Dim labels() As String = h.Model.results.ModelTableLabels
                Dim vals(,) As Object = h.Model.results.ModelTableVals
                If labels Is Nothing OrElse vals Is Nothing Then Return ExcelError.ExcelErrorNA
                If vals.GetLength(0) <> labels.Length Then Return ExcelError.ExcelErrorNA

                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim r As Integer = 0
                Dim out As Object(,) = Global.BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation.BuildGeeTestsPrefix(labels, vals, hdr, r)

                out(r, 0) = "Computational time (s)"
                out(r, 1) = h.Model.ComputationalTimeSeconds
                out(r, 2) = ""
                out(r, 3) = ""

                Return PreparePValueTableForUdf(UdfCoxGeeReportPreparation.AppendGeeDiagnostics(out, h.Model.Diagnostics.Concat(If(h.AdmissionSummary Is Nothing, Array.Empty(Of String)(), {h.AdmissionSummary.ToDiagnostic()})).Distinct()), 4)

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_TESTS", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns the fitted working correlation matrix for a generalized estimating equation handle.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GEE_FIT</c>.</param>
        ''' <param name="includeHeader">TRUE to include row and column labels (default TRUE).</param>
        ''' <returns>
        ''' A square matrix representing the fitted working correlation structure used inside the marginal estimating equations.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Generalized estimating equations model the within-cluster covariance through the decomposition
        ''' <c>V_i = φ A_i^{1/2} R_i(α) A_i^{1/2}</c>,
        ''' where <c>R_i(α)</c> is the working correlation matrix.
        ''' This worksheet function returns that fitted correlation matrix <c>R_i(α)</c>.
        ''' It is the association structure used by the algorithm, not the empirical sample correlation matrix of the observed responses.
        ''' </para>
        ''' <para>
        ''' The interpretation depends on the selected working structure:
        ''' independence returns an identity matrix,
        ''' exchangeable returns a matrix with common off-diagonal correlation,
        ''' autoregressive returns a positional decay structure with entries of the form <c>ρ^{|j-k|}</c>,
        ''' Toeplitz returns a stationary lag-correlation structure with one fitted parameter per lag,
        ''' and unstructured returns a fully estimated symmetric correlation matrix.
        ''' </para>
        ''' <para>
        ''' Nonunit-weight built-in AR uses effective within-cluster setter occurrence positions, even when numeric time labels were supplied or repeated.
        ''' Its displayed axis is position=1 through the maximum effective cluster length; numeric gaps are ignored and excluded observations compress this axis. GUI/UDF import ordering occurs before the Core setter.
        ''' Weighted Toeplitz uses global sorted distinct effective label-slot lag; Unstructured uses those global label pairs. Their row/column labels are t=label, with synthesized occurrence labels when time is omitted.
        ''' For repaired weighted Toeplitz/Unstructured requests this function returns the actual effective working matrix, not the raw moment matrix. Raw parameters, raw moments, identity-shrink tau and conditioning/availability remain visible through TESTS and qualified SUMMARY diagnostics.
        ''' Dense AR output above 1024 positions returns the established unavailable result (#N/A), with a meaningful diagnostic, without erasing other valid analytic fit fields.
        ''' Omitted/unit-weight requests retain their existing labels and output conventions.
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_WCORR",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns the fitted working correlation matrix for a generalized estimating equation handle.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_WCORR(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT.")> handle As Object,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include row and column labels (default TRUE).")> Optional includeHeader As Object = Nothing
        ) As Object

            Try
                Dim h As GeeHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _geeCache, h) Then Return ExcelError.ExcelErrorNA

                Dim mat(,) As Double = h.Model.WorkingCorrelationMatrix
                If mat Is Nothing Then Return ExcelError.ExcelErrorNA

                Dim labels() As String = Global.BESHStatNG.Excel.Common.GEEUDFsMetadata.BuildGeeTimeLabels(h.Model, mat.GetLength(0))
                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)

                Return BuildLabeledMatrixOutput(mat, labels, labels, hdr)

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_WCORR", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns the covariance matrix of the estimated generalized estimating equation coefficients.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GEE_FIT</c>.</param>
        ''' <param name="covarianceType">
        ''' Covariance estimator to return.
        ''' Accepted values are <c>robust</c>, <c>naive</c>, and <c>bias reduced</c>.
        ''' If omitted, the covariance type selected at fit time is used.
        ''' </param>
        ''' <param name="includeHeader">TRUE to include row and column labels (default TRUE).</param>
        ''' <returns>
        ''' A square parameter-covariance matrix whose diagonal entries are coefficient variances
        ''' and whose off-diagonal entries are coefficient covariances.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Let
        ''' <c>B = Σ_i D_i' V_i^{-1} D_i</c>
        ''' and
        ''' <c>u_i = D_i' V_i^{-1} (y_i - μ_i)</c>.
        ''' With omitted or unit weights the main covariance estimators are:
        ''' </para>
        ''' <para>
        ''' <b>Naive / model-based:</b>
        ''' <c>Var_naive(β̂) = φ B^{-1}</c>
        ''' </para>
        ''' <para>
        ''' <b>Robust / empirical sandwich:</b>
        ''' <c>Var_robust(β̂) = B^{-1} (Σ_i u_i u_i') B^{-1}</c>
        ''' </para>
        ''' <para>
        ''' <b>Bias-reduced sandwich:</b>
        ''' a leverage-adjusted sandwich estimator intended to improve finite-cluster performance when the ordinary robust covariance is downward biased.
        ''' </para>
        ''' <para>
        ''' This function returns the full matrix rather than only the standard errors.
        ''' Therefore:
        ''' the square root of each diagonal entry equals the corresponding coefficient standard error,
        ''' and the off-diagonal terms quantify the joint sampling dependence between coefficient estimators.
        ''' </para>
        ''' <para>
        ''' For nonunit case weights define <c>K_i = D_i' V0_i^{-1} W_i</c>,
        ''' <c>B = sum_i K_i D_i</c>, and <c>s_i = K_i (y_i-mu_i)</c>, where V0 omits the common scale.
        ''' The coefficient score is <c>sum_i s_i = 0</c>; B need not be symmetric.
        ''' Robust covariance is <c>B^{-1} (sum_i s_i s_i') B^{-T}</c>.
        ''' Model-based covariance assumes actual residual covariance <c>Sigma_i = phi V0_i</c> and is
        ''' <c>B^{-1} (sum_i K_i Sigma_i K_i') B^{-T}</c>; it is not the frequency-weight naive inverse.
        ''' Bias reduction solves <c>(I-D_i B^{-1} K_i) a_i = y_i-mu_i</c> before forming adjusted cluster scores.
        ''' A failed/rank-deficient inference solve is unavailable; no ridge covariance is manufactured.
        ''' Nonunit weights support all five built-in structures subject to their domain, root, conditioning and resource availability rules. Finite original-weight QL is available;
        ''' weighted QIC/QICu are unavailable and their diagnostic values are NaN.
        ''' </para>
        ''' <para>
        ''' The matrix is on the linear-predictor coefficient scale.
        ''' For example, under a log link it is the covariance of log-rate or log-mean parameters,
        ''' and under a logit link it is the covariance of marginal log-odds parameters.
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_VCOV",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns the covariance matrix of the estimated generalized estimating equation coefficients.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_VCOV(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT.")> handle As Object,
            <ExcelArgument(Name:="covarianceType", Description:="Covariance estimator: ""robust"", ""naive"", or ""bias reduced"". If omitted, the fit-time choice is used.")> Optional covarianceType As Object = Nothing,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include row and column labels (default TRUE).")> Optional includeHeader As Object = Nothing
        ) As Object

            Try
                Dim h As GeeHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _geeCache, h) Then Return ExcelError.ExcelErrorNA

                Dim covName As String = h.StandardErrorType
                If Not IsMissingArg(covarianceType) Then
                    covName = ParseGeeStandardErrorType(covarianceType)
                    If String.IsNullOrWhiteSpace(covName) Then Return ExcelError.ExcelErrorValue
                End If

                Dim mat(,) As Double = h.Model.GetParameterCovarianceMatrix(covName)
                If mat Is Nothing Then Return ExcelError.ExcelErrorNA

                Dim names() As String = Global.BESHStatNG.Excel.Common.GEEUDFsMetadata.BuildParameterNames(h.VarNames, mat.GetLength(0), h.IncludeIntercept)
                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)

                Return BuildLabeledMatrixOutput(mat, names, names, hdr)

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_VCOV", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns residual diagnostics for a fitted generalized estimating equation handle.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GEE_FIT</c>.</param>
        ''' <param name="residType">
        ''' Residual block to return: <c>all</c> (default), <c>raw</c>, <c>deviance</c>, <c>pearson</c>, <c>stdpearson</c>, <c>stddeviance</c>, or <c>working</c>.
        ''' </param>
        ''' <param name="includeHeader">TRUE to include a header row (default TRUE).</param>
        ''' <returns>
        ''' Either a single residual column or a multi-column diagnostic table, depending on <paramref name="residType"/>.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' The returned residuals are marginal residual diagnostics built from the fitted mean model.
        ''' The raw residual is
        ''' <c>r_ij = y_ij - μ̂_ij</c>.
        ''' The Pearson residual rescales by the model-implied marginal standard deviation,
        ''' approximately
        ''' <c>r^P_ij = (y_ij - μ̂_ij) / sqrt(V(μ̂_ij))</c>.
        ''' </para>
        ''' <para>
        ''' The deviance residual is the signed square root of the observation-wise deviance contribution,
        ''' and the working residual is
        ''' <c>(y_ij - μ̂_ij) / (dμ_ij/dη_ij)</c>.
        ''' Scaled Pearson and scaled deviance residuals divide by <c>sqrt(φ)</c>, where <c>φ</c> is the fitted scale parameter.
        ''' </para>
        ''' <para>
        ''' These residuals diagnose the mean specification rather than the adequacy of the working-correlation structure itself.
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_RESID",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns residual diagnostics for a fitted generalized estimating equation handle.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_RESID(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT.")> handle As Object,
            <ExcelArgument(Name:="residType", Description:="Residual block: ""all"" (default), ""raw"", ""deviance"", ""pearson"", ""stdpearson"", ""stddeviance"", or ""working"".")> Optional residType As Object = Nothing,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row (default TRUE).")> Optional includeHeader As Object = Nothing
        ) As Object

            Try
                Dim h As GeeHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _geeCache, h) Then Return ExcelError.ExcelErrorNA

                h.Model.Residuals()

                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim key As String = ParseGeeResidualType(residType)

                Select Case key
                    Case "all"
                        Dim rows As New List(Of Object())
                        Dim raw() As Double = h.Model.RawResiduals
                        Dim dev() As Double = h.Model.DevianceResiduals
                        Dim pear() As Double = h.Model.PearsonResiduals
                        Dim sdev() As Double = h.Model.ScaledDevianceResiduals
                        Dim spear() As Double = h.Model.ScaledPearsonResiduals
                        Dim work() As Double = h.Model.WorkingResiduals
                        If raw Is Nothing OrElse dev Is Nothing OrElse pear Is Nothing OrElse sdev Is Nothing OrElse spear Is Nothing OrElse work Is Nothing Then
                            Return ExcelError.ExcelErrorNA
                        End If

                        Global.BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation.AppendGeeResidualRows(rows, raw, dev, pear, sdev, spear, work)

                        Return MaterializeRows(rows,
                                               hdr,
                                               New String() {"RawResidual", "DevianceResidual", "PearsonResidual", "StdDevianceResidual", "StdPearsonResidual", "WorkingResidual"})
                    Case "raw"
                        Return BuildResidualVectorOutput(h.Model.RawResiduals, "RawResidual", hdr)
                    Case "deviance"
                        Return BuildResidualVectorOutput(h.Model.DevianceResiduals, "DevianceResidual", hdr)
                    Case "pearson"
                        Return BuildResidualVectorOutput(h.Model.PearsonResiduals, "PearsonResidual", hdr)
                    Case "stdpearson"
                        Return BuildResidualVectorOutput(h.Model.ScaledPearsonResiduals, "StdPearsonResidual", hdr)
                    Case "stddeviance"
                        Return BuildResidualVectorOutput(h.Model.ScaledDevianceResiduals, "StdDevianceResidual", hdr)
                    Case "working"
                        Return BuildResidualVectorOutput(h.Model.WorkingResiduals, "WorkingResidual", hdr)
                    Case Else
                        Return ExcelError.ExcelErrorValue
                End Select

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_RESID", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns predicted marginal means and linear predictors for new data under a fitted generalized estimating equation model.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GEE_FIT</c>.</param>
        ''' <param name="newX">
        ''' New raw predictor matrix for the supplied observations.
        ''' This may be either the full raw predictor matrix in the same column order used at fitting time, or, when a formula was used,
        ''' the narrower matrix containing only the raw predictors required by that formula in formula-required order.
        ''' When the fitted model contains transformed terms, interactions, or categorical encodings, those derived columns are rebuilt automatically from this raw matrix using the original model specification.
        ''' </param>
        ''' <param name="newOffset">
        ''' Optional offset vector for the new observations.
        ''' It is required when the fitted model used an offset and enters additively on the linear-predictor scale.
        ''' </param>
        ''' <param name="includeHeader">TRUE to include a header row (default TRUE).</param>
        ''' <returns>
        ''' A two-column table containing the predicted marginal mean response <c>μ̂_i</c> and the linear predictor <c>η̂_i</c> for each supplied observation.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' For new observations the worksheet function reconstructs the expanded design columns from the stored predictor specification,
        ''' then evaluates
        ''' <c>η̂_i = β̂_0 + x_i'β̂ + o_i</c>
        ''' and
        ''' <c>μ̂_i = g^{-1}(η̂_i)</c>.
        ''' The returned mean is therefore on the natural response scale, while the second column remains on the link scale.
        ''' </para>
        ''' <para>
        ''' The prediction is marginal with respect to the working-correlation structure.
        ''' The cluster identifier and working covariance affect estimation efficiency and inference, but the fitted mean at a new covariate pattern is determined by the estimated regression coefficients and the chosen link.
        ''' </para>
        ''' <para>
        ''' Intercept-only models can be predicted without supplying <paramref name="newX"/>.
        ''' In that case, a single prediction row is returned unless a new offset vector is supplied, in which case one prediction is returned for each offset value.
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_PRED",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns predicted marginal means and linear predictors for new data under a fitted generalized estimating equation model.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_PRED(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT.")> handle As Object,
            <ExcelArgument(AllowReference:=True, Name:="newX", Description:="New raw predictor matrix: either all fit-time raw columns, or the formula-required raw columns in formula-required order.")> Optional newX As Object = Nothing,
            <ExcelArgument(Name:="newOffset", Description:="Optional offset vector for the new observations.")> Optional newOffset As Object = Nothing,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row (default TRUE).")> Optional includeHeader As Object = Nothing
        ) As Object

            Try
                Dim h As GeeHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _geeCache, h) Then Return ExcelError.ExcelErrorNA

                Dim rawPredictorKeys As String() = If(h.RawPredictorKeys, h.RawVarNames)
                If rawPredictorKeys Is Nothing Then rawPredictorKeys = New String() {}

                Dim requiredRawPredictorKeys As String() = If(h.RequiredRawPredictorKeys, rawPredictorKeys)
                If requiredRawPredictorKeys Is Nothing OrElse requiredRawPredictorKeys.Length < 1 Then requiredRawPredictorKeys = rawPredictorKeys

                Dim nRows As Integer = 0
                Dim offsetVals() As Double = Nothing
                Dim expandedX(,) As Double = Nothing

                If rawPredictorKeys.Length < 1 Then
                    If Not h.IncludeIntercept Then Return ExcelError.ExcelErrorValue
                    If Not Global.BESHStatNG.UdfDataImport.TryGetInterceptOnlyPredictionInputs(newOffset, h.HasOffset, nRows, offsetVals) Then
                        Return ExcelError.ExcelErrorValue
                    End If
                Else
                    If Not Global.BESHStatNG.UdfDataImport.TryGetPredictionDesignFromCandidateKeys(newX,
                                     newOffset,
                                     h.HasOffset,
                                     rawPredictorKeys,
                                     requiredRawPredictorKeys,
                                     h.DesignSpec,
                                     h.OmitCategoricalReference,
                                     h.ExpandedPredictorNames,
                                     nRows,
                                     offsetVals,
                                     expandedX) Then
                        Return ExcelError.ExcelErrorValue
                    End If
                End If

                Dim beta() As Double = h.Model.results.Coeffs_est
                If beta Is Nothing Then Return ExcelError.ExcelErrorNA

                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim r0 As Integer = 0
                Dim out As Object(,) = Global.BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation.CreateGeePredictionTable(nRows, hdr, r0)

                For i As Integer = 0 To nRows - 1
                    Dim eta As Double = Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.ComputeLinearPredictor(expandedX, i, beta, h.IncludeIntercept, offsetVals)
                    Dim mu As Double = h.LinkObject.inverse(eta)

                    out(r0 + i, 0) = SafeExcelNumber(mu)
                    out(r0 + i, 1) = SafeExcelNumber(eta)
                Next

                Return out

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_PRED", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns a threshold-based classification report for a fitted binomial generalized estimating equation model.
        ''' </summary>
        ''' <param name="handle">
        ''' Handle returned by <c>BESH.REGR.GEE_FIT</c> for a previously fitted generalized estimating equation model.
        ''' The handle must refer to a <b>binomial</b> GEE because the report is based on fitted event probabilities.
        ''' </param>
        ''' <param name="threshold">
        ''' Optional single classification cutoff in the closed interval <c>[0,1]</c>.
        ''' The default is <c>0.5</c>.
        ''' Observations with fitted probability <c>p_i ≥ threshold</c> are classified as predicted positives and
        ''' observations with <c>p_i &lt; threshold</c> are classified as predicted negatives.
        ''' </param>
        ''' <param name="includeHeader">
        ''' TRUE to include a descriptive header row in the returned table (default TRUE).
        ''' </param>
        ''' <returns>
        ''' A 4-column worksheet table containing a binary confusion matrix and selected summary measures.
        ''' The returned layout mirrors <c>BESH.REGR.GLM_CLASS</c> so that GLM and GEE classifier outputs are directly comparable.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This function is intended for fitted <b>binary-response</b> GEE models. It uses the model's fitted marginal means
        ''' <c>μ_i</c> as estimated event probabilities and compares them with the observed binary outcomes <c>y_i ∈ {0,1}</c>.
        ''' </para>
        ''' <para>
        ''' Because GEE is a marginal modeling framework, the returned classification summaries should be interpreted as summaries of the fitted
        ''' marginal probabilities, not as subject-specific random-effects predictions.
        ''' </para>
        ''' <para>
        ''' For a chosen threshold <c>c</c>, the predicted class is defined by <c>ŷ_i = 1</c> when <c>p_i ≥ c</c> and <c>ŷ_i = 0</c> otherwise.
        ''' The function then derives confusion-matrix counts and the associated threshold-based metrics.
        ''' </para>
        ''' <para>
        ''' Example:
        ''' <c>=BESH.REGR.GEE_CLASS(A1)</c>
        ''' or
        ''' <c>=BESH.REGR.GEE_CLASS(A1,0.40,TRUE)</c>
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_CLASS",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns a threshold-based classification report for a fitted binomial generalized estimating equation model.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_CLASS(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT for a fitted binomial generalized estimating equation model.")> handle As Object,
            <ExcelArgument(Name:="threshold", Description:="Optional single classification cutoff in [0,1]. Default = 0.5.")> Optional threshold As Object = Nothing,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row in the returned table. Default = TRUE.")> Optional includeHeader As Object = Nothing
        ) As Object
            Try
                Dim h As GeeHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _geeCache, h) Then Return ExcelError.ExcelErrorNA
                If h Is Nothing OrElse h.Model Is Nothing Then Return ExcelError.ExcelErrorNA
                If Not TypeOf h.Model.Family Is Global.BESHStatNG.Core.regression.Binomial Then Return ExcelError.ExcelErrorValue

                Dim cutoff As Double = 0.5R
                If Not TryGetSingleThresholdFromArg(threshold, cutoff, 0.5R) Then Return ExcelError.ExcelErrorValue

                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim y() As Double = h.Model.ObservedResponses
                Dim p() As Double = h.Model.PredictedResponses
                Dim w() As Double = h.Model.ObservationWeights

                Dim summary As Global.BESHStatNG.Core.regression.BinaryClassificationSummary = Global.BESHStatNG.Core.regression.BinaryClassificationCore.ComputeBinarySummary(y, p, cutoff, w)

                Return ConvertBinaryClassificationOutputForExcel(BinaryClassificationReporting.BuildBinaryCrosstabUdfOutput(summary, hdr))

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_CLASS", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns a threshold table for a fitted binomial generalized estimating equation model.
        ''' </summary>
        ''' <param name="handle">
        ''' Handle returned by <c>BESH.REGR.GEE_FIT</c> for a fitted binomial generalized estimating equation model.
        ''' </param>
        ''' <param name="thresholds">
        ''' Optional vector of one or more thresholds in <c>[0,1]</c> supplied as a row range, column range, or a single scalar.
        ''' If omitted, the function builds a default threshold grid from the unique fitted probabilities generated by the model.
        ''' </param>
        ''' <param name="includeHeader">
        ''' TRUE to include a header row in the returned table (default TRUE).
        ''' </param>
        ''' <returns>
        ''' A worksheet table with one row per threshold and the columns:
        ''' threshold, TP, FP, TN, FN, sensitivity, specificity, precision, recall, NPV,
        ''' accuracy, balanced accuracy, Youden's J, and F1.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This function evaluates a fitted binomial GEE across a sequence of decision thresholds using the model's fitted marginal probabilities.
        ''' It is useful for comparing threshold-dependent operating points after a GEE has been fitted.
        ''' </para>
        ''' <para>
        ''' When <paramref name="thresholds"/> is omitted, the function uses the sorted unique fitted probabilities as the threshold grid.
        ''' </para>
        ''' <para>
        ''' Example:
        ''' <c>=BESH.REGR.GEE_THRESH(A1)</c>
        ''' or
        ''' <c>=BESH.REGR.GEE_THRESH(A1,{0.25,0.50,0.75},TRUE)</c>
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_THRESH",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns a threshold table for a fitted binomial generalized estimating equation model.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_THRESH(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT for a fitted binomial generalized estimating equation model.")> handle As Object,
            <ExcelArgument(Name:="thresholds", Description:="Optional scalar or row/column vector of thresholds in [0,1]. If omitted, the default threshold grid from the fitted probabilities is used.")> Optional thresholds As Object = Nothing,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row in the returned table. Default = TRUE.")> Optional includeHeader As Object = Nothing
        ) As Object
            Try
                Dim h As GeeHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _geeCache, h) Then Return ExcelError.ExcelErrorNA
                If h Is Nothing OrElse h.Model Is Nothing Then Return ExcelError.ExcelErrorNA
                If Not TypeOf h.Model.Family Is Global.BESHStatNG.Core.regression.Binomial Then Return ExcelError.ExcelErrorValue

                Dim thresholdVector() As Double = Nothing
                If Not TryGetOptionalThresholdVector(thresholds, thresholdVector) Then Return ExcelError.ExcelErrorValue

                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim y() As Double = h.Model.ObservedResponses
                Dim p() As Double = h.Model.PredictedResponses
                Dim w() As Double = h.Model.ObservationWeights

                Dim rows As List(Of Global.BESHStatNG.Core.regression.BinaryThresholdRow) = Global.BESHStatNG.Core.regression.BinaryClassificationCore.BuildThresholdTable(y, p, thresholdVector, w)

                Return ConvertBinaryClassificationOutputForExcel(BinaryClassificationReporting.BuildThresholdTableUdfOutput(rows, hdr))

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_THRESH", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns calibration-plot data for a fitted binomial generalized estimating equation model.
        ''' </summary>
        ''' <param name="handle">
        ''' Handle returned by <c>BESH.REGR.GEE_FIT</c> for a fitted binomial generalized estimating equation model.
        ''' </param>
        ''' <param name="bins">
        ''' Optional positive integer giving the number of calibration bins.
        ''' The default is 10. The current implementation requires at least 2 bins.
        ''' </param>
        ''' <param name="method">
        ''' Optional calibration binning method.
        ''' Accepted values are <c>"quantile"</c> (default) and <c>"equalwidth"</c>.
        ''' </param>
        ''' <param name="includeHeader">
        ''' TRUE to include a header row in the returned table (default TRUE).
        ''' </param>
        ''' <returns>
        ''' A worksheet table with one row per calibration bin and the columns:
        ''' bin index, number of observations, mean predicted probability, observed event rate,
        ''' and lower/upper confidence limits for the observed event rate.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This function is designed to support calibration plots for fitted binary GEE models.
        ''' It groups observations by fitted marginal probability and compares mean predicted probabilities with observed event rates.
        ''' </para>
        ''' <para>
        ''' The returned table can be plotted directly in Excel by using <c>MeanPredicted</c> on the x-axis and <c>ObservedRate</c> on the y-axis.
        ''' </para>
        ''' <para>
        ''' Example:
        ''' <c>=BESH.REGR.GEE_CALIB(A1)</c>
        ''' or
        ''' <c>=BESH.REGR.GEE_CALIB(A1,10,"quantile",TRUE)</c>
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_CALIB",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns calibration-plot data for a fitted binomial generalized estimating equation model.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_CALIB(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT for a fitted binomial generalized estimating equation model.")> handle As Object,
            <ExcelArgument(Name:="bins", Description:="Optional positive integer specifying the number of calibration bins. Default = 10.")> Optional bins As Object = Nothing,
            <ExcelArgument(Name:="method", Description:="Optional calibration binning method: 'quantile' (default) or 'equalwidth'.")> Optional method As Object = Nothing,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row in the returned table. Default = TRUE.")> Optional includeHeader As Object = Nothing
        ) As Object
            Try
                Dim h As GeeHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _geeCache, h) Then Return ExcelError.ExcelErrorNA
                If h Is Nothing OrElse h.Model Is Nothing Then Return ExcelError.ExcelErrorNA
                If Not TypeOf h.Model.Family Is Global.BESHStatNG.Core.regression.Binomial Then Return ExcelError.ExcelErrorValue

                Dim binCount As Integer = 10
                If Not TryGetOptionalPositiveInteger(bins, binCount, 10, 2) Then Return ExcelError.ExcelErrorValue

                Dim methodName As String = BinaryClassificationReporting.ParseCalibrationMethod(method, "quantile")
                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim y() As Double = h.Model.ObservedResponses
                Dim p() As Double = h.Model.PredictedResponses
                Dim w() As Double = h.Model.ObservationWeights

                Dim rows As List(Of Global.BESHStatNG.Core.regression.CalibrationBinSummary) = Global.BESHStatNG.Core.regression.BinaryClassificationCore.BuildCalibrationBins(y, p, binCount, w, methodName)

                Return ConvertBinaryClassificationOutputForExcel(BinaryClassificationReporting.BuildCalibrationTableUdfOutput(rows, hdr))

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_CALIB", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns the Brier score for a fitted binomial generalized estimating equation model.
        ''' </summary>
        ''' <param name="handle">
        ''' Handle returned by <c>BESH.REGR.GEE_FIT</c> for a fitted binomial generalized estimating equation model.
        ''' </param>
        ''' <param name="includeHeader">
        ''' TRUE to include a header row in the returned table (default TRUE).
        ''' </param>
        ''' <returns>
        ''' A small worksheet table containing the Brier score and, for convenience, the sample size and event rate.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' For observed binary outcomes <c>y_i</c> and fitted marginal probabilities <c>p_i</c>, the Brier score is the mean squared probability error.
        ''' In the unweighted case it is <c>(1/n) Σ (y_i - p_i)^2</c>; when observation weights are present, the corresponding weighted mean is returned.
        ''' </para>
        ''' <para>
        ''' This summary is threshold-free and complements the threshold-based reports returned by <c>BESH.REGR.GEE_CLASS</c> and <c>BESH.REGR.GEE_THRESH</c>.
        ''' </para>
        ''' <para>
        ''' Example:
        ''' <c>=BESH.REGR.GEE_BRIER(A1)</c>
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_BRIER",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns the Brier score for a fitted binomial generalized estimating equation model.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_BRIER(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT for a fitted binomial generalized estimating equation model.")> handle As Object,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row in the returned table. Default = TRUE.")> Optional includeHeader As Object = Nothing
        ) As Object
            Try
                Dim h As GeeHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _geeCache, h) Then Return ExcelError.ExcelErrorNA
                If h Is Nothing OrElse h.Model Is Nothing Then Return ExcelError.ExcelErrorNA
                If Not TypeOf h.Model.Family Is Global.BESHStatNG.Core.regression.Binomial Then Return ExcelError.ExcelErrorValue

                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim y() As Double = h.Model.ObservedResponses
                Dim p() As Double = h.Model.PredictedResponses
                Dim w() As Double = h.Model.ObservationWeights

                Dim score As Double = Global.BESHStatNG.Core.regression.BinaryClassificationCore.ComputeBrierScore(y, p, w)
                Dim eventRate As Double = Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.ComputeBinaryEventRate(y, w)

                Return ConvertBinaryClassificationOutputForExcel(BinaryClassificationReporting.BuildBrierScoreUdfOutput(score, y.Length, eventRate, hdr))

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_BRIER", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns custom LS-mean estimates or contrasts for a fitted generalized estimating equation handle.
        ''' </summary>
        ''' <remarks>
        ''' <para>
        ''' <c>BESH.REGR.GEE_LSMESTIMATE</c> evaluates one or more user-defined linear functions of the fitted
        ''' marginal mean-model coefficients from a previously fitted GEE model. It is intended for custom
        ''' population-averaged estimates, differences, weighted averages, or other worksheet-defined estimands
        ''' that can be expressed by averaging observed fitted design rows and applying user-supplied weights.
        ''' </para>
        ''' <para>
        ''' The <paramref name="spec"/> range must contain a header row and at least one data row. It must include
        ''' a <c>weight</c> column. Accepted aliases are <c>coef</c>, <c>coefficient</c>, and <c>contrastweight</c>.
        ''' Rows with the same optional <c>label</c> value are accumulated into one final estimate as
        ''' <c>sum(weight * L(profile)) * beta</c>, where <c>L(profile)</c> is the average fitted design row among
        ''' retained observations matching the requested profile columns.
        ''' </para>
        ''' <para>
        ''' The optional <c>time</c> column restricts a profile contribution to observations with a specific fitted
        ''' time/order value when a time column was supplied to <c>BESH.REGR.GEE_FIT</c>. Any additional nonblank
        ''' column header in <paramref name="spec"/> must match a fitted coefficient/design column name. Matching
        ''' is case-insensitive and ignores punctuation. Numeric cell values in those columns are matched against
        ''' the saved fitted design rows. The intercept column is supplied automatically by the fitted design and
        ''' should normally be omitted from the specification.
        ''' </para>
        ''' <para>
        ''' The optional <paramref name="at"/> range supplies common profile settings, similar in spirit to the
        ''' SAS <c>AT</c> option. It may be a two-column name/value table or a wide one-row table. Values in
        ''' <paramref name="spec"/> override values in <paramref name="at"/> for the same profile column.
        ''' </para>
        ''' <para>
        ''' The reported standard errors and confidence intervals use the selected coefficient covariance matrix:
        ''' <c>robust</c>, <c>naive</c>, or <c>bias reduced</c>. GEE inference is large-sample Wald inference.
        ''' If <paramref name="scale"/> is <c>response</c>, the estimate and confidence limits are transformed
        ''' through the inverse link; the Wald statistic and p-value remain based on the link-scale linear function.
        ''' For contrasts, the link scale is usually the most interpretable scale.
        ''' </para>
        ''' </remarks>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GEE_FIT</c>.</param>
        ''' <param name="spec">Range with headers: label(optional), weight(required), time(optional), and fitted design profile columns.</param>
        ''' <param name="covarianceType">Coefficient covariance type: <c>robust</c>, <c>naive</c>, or <c>bias reduced</c>. Defaults to the fit-time choice.</param>
        ''' <param name="alpha">Optional two-sided alpha for confidence intervals. Default is the alpha stored in the fitted handle.</param>
        ''' <param name="at">Optional common profile settings supplied as name/value rows or one wide row.</param>
        ''' <param name="scale">Output scale: <c>link</c> (default) or <c>response</c>.</param>
        ''' <returns>A dynamic array with one row per custom estimate/contrast.</returns>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_LSMESTIMATE",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns custom LS-mean estimates/contrasts for a fitted generalized estimating equation handle.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_LSMESTIMATE(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT.")> handle As Object,
            <ExcelArgument(Name:="spec", Description:="Range with headers: label(optional), weight(required), time(optional), and fitted design profile columns.")> spec As Object,
            <ExcelArgument(Name:="covarianceType", Description:="Coefficient covariance type: robust, naive, or bias reduced. Defaults to the fit-time choice.")> Optional covarianceType As Object = Nothing,
            <ExcelArgument(Name:="alpha", Description:="Optional alpha for confidence intervals. Default is the fit alpha.")> Optional alpha As Object = Nothing,
            <ExcelArgument(Name:="at", Description:="Optional AT-style common profile settings as name/value rows or one wide row.")> Optional at As Object = Nothing,
            <ExcelArgument(Name:="scale", Description:="Output scale: link (default) or response.")> Optional scale As Object = Nothing
        ) As Object

            Try
                Dim h As GeeHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _geeCache, h) Then Return ExcelError.ExcelErrorNA
                If h Is Nothing OrElse h.Model Is Nothing OrElse h.Model.results Is Nothing Then Return ExcelError.ExcelErrorNA

                Dim beta() As Double = h.Model.results.Coeffs_est
                If beta Is Nothing OrElse beta.Length = 0 Then Return ExcelError.ExcelErrorNA

                Dim covName As String = h.StandardErrorType
                If Not IsMissingArg(covarianceType) Then
                    covName = ParseGeeStandardErrorType(covarianceType)
                    If String.IsNullOrWhiteSpace(covName) Then Return ExcelError.ExcelErrorValue
                End If

                Dim cov(,) As Double = h.Model.GetParameterCovarianceMatrix(covName)
                If cov Is Nothing OrElse cov.GetLength(0) <> beta.Length OrElse cov.GetLength(1) <> beta.Length Then Return ExcelError.ExcelErrorNA

                Dim alphaValue As Double = h.Alpha
                If Not IsMissingArg(alpha) Then
                    If Not TryParseAlpha(alpha, alphaValue) Then Return ExcelError.ExcelErrorNum
                End If

                Dim responseScale As Boolean = ParseGeeLsmEstimateScale(scale)
                Dim parameterNames() As String = Global.BESHStatNG.Excel.Common.GEEUDFsMetadata.BuildParameterNames(h.VarNames, beta.Length, h.IncludeIntercept)

                If h.FittedDesign Is Nothing OrElse h.FittedDesign.GetLength(1) <> beta.Length Then
                    Return "BESH.REGR.GEE_LSMESTIMATE error: the fit does not contain usable fitted design rows and names."
                End If

                Dim components As List(Of GeeLsmEstimateComponent) = Nothing
                Dim errorMessage As String = Nothing
                If Not TryGetGeeLsmEstimateSpec(spec, parameterNames, components, errorMessage) Then
                    Return "BESH.REGR.GEE_LSMESTIMATE error: " & errorMessage
                End If

                Dim atProfile As GeeLsmEstimateAtProfile = Nothing
                If Not TryGetGeeLsmEstimateAtSpec(at, parameterNames, atProfile, errorMessage) Then
                    Return "BESH.REGR.GEE_LSMESTIMATE error: " & errorMessage
                End If

                If atProfile IsNot Nothing Then ApplyGeeLsmEstimateAtProfile(components, atProfile)

                Dim labels As New List(Of String)()
                Dim lByLabel As New Dictionary(Of String, Double())(StringComparer.OrdinalIgnoreCase)
                Dim pCount As Integer = beta.Length

                For Each component As GeeLsmEstimateComponent In components
                    If Math.Abs(component.Weight) <= 0.0R Then Continue For

                    Dim matchedCount As Integer = 0
                    Dim lProfile() As Double = AverageGeeFittedDesignRowForLsmProfile(h, component, matchedCount)
                    If lProfile Is Nothing Then
                        Return "BESH.REGR.GEE_LSMESTIMATE error: no observed design rows matched profile for label '" & component.Label & "'."
                    End If

                    If Not lByLabel.ContainsKey(component.Label) Then
                        Dim lZero(pCount - 1) As Double
                        lByLabel(component.Label) = lZero
                        labels.Add(component.Label)
                    End If

                    Dim lTarget() As Double = lByLabel(component.Label)
                    For j As Integer = 0 To pCount - 1
                        lTarget(j) += component.Weight * lProfile(j)
                    Next
                Next

                If labels.Count = 0 Then
                    Return "BESH.REGR.GEE_LSMESTIMATE error: no non-zero custom contrast rows were produced."
                End If

                Dim out As Object(,) = Global.BESHStatNG.Excel.Common.UdfRegressionFamilyReportPreparation.CreateGeeLsmEstimateTable(labels.Count, alphaValue)

                Dim zCrit As Double = Global.BESHStatNG.Core.distributions.NormSInv(1.0R - alphaValue / 2.0R)
                For r As Integer = 0 To labels.Count - 1
                    Dim lRow() As Double = lByLabel(labels(r))
                    Dim eta As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.DotProduct(lRow, beta)
                    Dim v As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.QuadraticForm(lRow, cov)
                    If v < 0.0R AndAlso v > -0.0000000001R Then v = 0.0R
                    Dim seLink As Double = If(v >= 0.0R, Math.Sqrt(v), Double.NaN)
                    Dim z As Double = If(seLink > 0.0R, eta / seLink, Double.NaN)
                    Dim pValue As Double = If(Double.IsNaN(z), Double.NaN, Global.BESHStatNG.Core.distributions.Erfc(Math.Abs(z) / Math.Sqrt(2.0R)))
                    Dim lo As Double = eta - zCrit * seLink
                    Dim hi As Double = eta + zCrit * seLink
                    Dim estOut As Double = eta
                    Dim seOut As Double = seLink
                    Dim loOut As Double = lo
                    Dim hiOut As Double = hi
                    Dim scaleLabel As String = "Link"

                    If responseScale Then
                        estOut = h.LinkObject.inverse(eta)
                        seOut = Math.Abs(h.LinkObject.inverseDeriv(eta)) * seLink
                        loOut = h.LinkObject.inverse(lo)
                        hiOut = h.LinkObject.inverse(hi)
                        scaleLabel = "Response"
                    End If

                    Global.BESHStatNG.Excel.Common.UdfRegressionFamilyReportPreparation.AppendGeeLsmEstimateRow(out, r, labels(r), estOut, seOut, z, pValue, loOut, hiOut, scaleLabel, covName, AddressOf SafeExcelNumber)

                Next

                Return PreparePValueTableForUdf(out, 5)

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GEE_LSMESTIMATE", ex)
            End Try
        End Function

        ''' <summary>
        ''' Removes a fitted generalized estimating equation handle from the in-memory cache.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GEE_FIT</c>.</param>
        ''' <returns>
        ''' TRUE if the handle was found and removed; otherwise FALSE.
        ''' </returns>
        ''' <remarks>
        ''' Handles persist only for the current Excel session and reference fitted models stored in memory.
        ''' This function explicitly releases one cached model so that repeated refits do not keep unnecessary objects alive.
        ''' Existing worksheet formulas that still reference a dropped handle will subsequently return a handle-not-found error until the model is refitted.
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GEE_DROP",
            Category:="BESHStatNG - Regression Models",
            Description:="Removes a fitted generalized estimating equation handle from memory.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GEE_DROP(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GEE_FIT.")> handle As Object
        ) As Object
            Dim key As String = AsString(handle)
            If String.IsNullOrWhiteSpace(key) Then Return ExcelError.ExcelErrorValue
            Dim removed As GeeHandle = Nothing
            Return _geeCache.TryRemove(key, removed)
        End Function

        Private Function ParseGeeLsmEstimateScale(v As Object) As Boolean
            Return Global.BESHStatNG.Excel.Common.GEEUDFsOptions.ParseGeeLsmEstimateScale(Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.AsString(v))
        End Function

        Private Function TryGetGeeLsmEstimateSpec(spec As Object,
                                                  parameterNames() As String,
                                                  ByRef components As List(Of GeeLsmEstimateComponent),
                                                  ByRef errorMessage As String) As Boolean
            components = New List(Of GeeLsmEstimateComponent)()
            errorMessage = Nothing

            Dim arr As Object(,) = Global.BESHStatNG.UdfDataImport.Get2D(spec)
            If arr Is Nothing Then
                errorMessage = "spec must be a worksheet range with a header row."
                Return False
            End If

            Return Global.BESHStatNG.Excel.Common.UdfModelProfilePreparation.TryGetGeeSpec(Of GeeLsmEstimateComponent, GeeLsmEstimateProfileValue)(
                arr, parameterNames, AddressOf Global.BESHStatNG.WorksheetFunctions.ExcelArgPredicates.IsBlankCell,
                AddressOf Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.CellToTrimmedText, AddressOf Global.BESHStatNG.WorksheetFunctions.ExcelArgNumeric.TryGetFiniteDouble,
                components, errorMessage)
        End Function

        Private Function TryGetGeeLsmEstimateAtSpec(at As Object,
                                                    parameterNames() As String,
                                                    ByRef atProfile As GeeLsmEstimateAtProfile,
                                                    ByRef errorMessage As String) As Boolean
            atProfile = Nothing
            errorMessage = Nothing

            If ExcelArgPredicates.IsMissingArg(at) Then Return True

            Dim arr As Object(,) = Global.BESHStatNG.UdfDataImport.Get2D(at)
            If arr Is Nothing Then
                errorMessage = "at must be blank or a worksheet range with a header row."
                Return False
            End If

            Return Global.BESHStatNG.Excel.Common.UdfModelProfilePreparation.TryGetGeeAtSpec(Of GeeLsmEstimateAtProfile, GeeLsmEstimateProfileValue)(
                arr, parameterNames,
                AddressOf Global.BESHStatNG.WorksheetFunctions.ExcelArgPredicates.IsBlankCell, AddressOf Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.CellToTrimmedText,
                AddressOf Global.BESHStatNG.WorksheetFunctions.ExcelArgNumeric.TryGetFiniteDouble, atProfile, errorMessage)
        End Function



        Private Sub ApplyGeeLsmEstimateAtProfile(components As List(Of GeeLsmEstimateComponent),
                                                 atProfile As GeeLsmEstimateAtProfile)
            Global.BESHStatNG.Excel.Common.UdfModelProfilePreparation.ApplyGeeAtProfile(Of GeeLsmEstimateComponent, GeeLsmEstimateAtProfile, GeeLsmEstimateProfileValue)(components, atProfile)
        End Sub



        Private Function AverageGeeFittedDesignRowForLsmProfile(h As GeeHandle,
                                                                component As GeeLsmEstimateComponent,
                                                                ByRef matchedCount As Integer) As Double()
            matchedCount = 0
            If h Is Nothing OrElse h.FittedDesign Is Nothing OrElse component Is Nothing Then Return Nothing
            Return Global.BESHStatNG.Core.WorksheetCompatibility.UdfProfilePreparation.AverageDesign(
                h.FittedDesign, h.FittedTimeValues, component.TimeSpecified, component.TimeValue,
                component.ProfileValues, Function(profile) profile.ColumnIndex, Function(profile) profile.Value,
                AddressOf Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.NearlyEqual, matchedCount)
        End Function

        Private Function BuildLabeledMatrixOutput(matrix(,) As Double,
                                                  rowNames() As String,
                                                  colNames() As String,
                                                  includeHeader As Boolean) As Object

            Return MaterializePortableReport(Global.BESHStatNG.Excel.Common.GEEUDFsReports.BuildLabeledMatrixOutput(matrix, rowNames, colNames, includeHeader))
        End Function

        Private Function ParseGeeCovarianceName(v As Object) As String
            Return Global.BESHStatNG.Excel.Common.GEEUDFsOptions.ParseGeeCovarianceName(Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.AsString(v))
        End Function

        Private Function ParseGeeStandardErrorType(v As Object) As String
            Return Global.BESHStatNG.Excel.Common.GEEUDFsOptions.ParseGeeStandardErrorType(Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.AsString(v))
        End Function

        Private Function ParseGeeResidualType(v As Object) As String
            Return Global.BESHStatNG.Excel.Common.GEEUDFsOptions.ParseGeeResidualType(Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.AsString(v))
        End Function

        Private Function MaterializeRows(rows As List(Of Object()), includeHeader As Boolean, headers() As String) As Object
            Return Global.BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation.MaterializeGeeRows(rows, includeHeader, headers, ExcelError.ExcelErrorNA)

        End Function

    End Module

End Namespace
