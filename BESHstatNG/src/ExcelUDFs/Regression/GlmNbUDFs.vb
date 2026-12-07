Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.Reporting
Imports BESHStatNG.Core.WorksheetCompatibility
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common

Imports System
Imports System.Collections.Concurrent
Imports System.Collections.Generic
Imports System.Globalization
Imports ExcelDna.Integration

Namespace WorksheetFunctions

    ''' <summary>
    ''' Worksheet functions for the overdispersion-estimating Negative Binomial generalized linear model implemented by <see cref="GLM_NB"/>.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' These worksheet functions expose a handle-based Excel interface to the NB2 Negative Binomial regression model for count data.
    ''' The conditional mean is linked to predictors through a linear predictor
    ''' <c>η_i = β_0 + x_i'β + o_i</c>, where <c>o_i</c> is an optional offset, and the response mean satisfies
    ''' <c>μ_i = g^{-1}(η_i)</c>.
    ''' </para>
    ''' <para>
    ''' The fitted count response is assumed to follow the NB2 mean-variance relationship
    ''' <c>E[Y_i | x_i] = μ_i</c> and
    ''' <c>Var(Y_i | x_i) = μ_i + α μ_i^2</c>,
    ''' where <c>α &gt; 0</c> is the overdispersion parameter. Equivalently, with <c>θ = 1/α</c>,
    ''' <c>Var(Y_i | x_i) = μ_i + μ_i^2 / θ</c>.
    ''' </para>
    ''' <para>
    ''' Unlike the fixed-dispersion Negative Binomial family exposed through the general GLM worksheet functions,
    ''' this module reaches the bounded log-link profile estimator in <see cref="GLM_NB"/>.
    ''' Conditional mean fits and observed-Newton polishing support a finite dispersion scan and score refinement.
    ''' A published finite-interior local candidate is not a global-MLE or finite-sample coverage claim.
    ''' </para>
    ''' <para>
    ''' The fit function stores the estimated model in an in-memory cache for the current Excel session and returns a text handle.
    ''' The remaining worksheet functions reuse that handle to return coefficient tables, model diagnostics, residuals, predictions,
    ''' and explicit cache cleanup without refitting the model.
    ''' </para>
    ''' <para>
    ''' Predictor formulas reuse the same regression-formula infrastructure used by the other model UDF modules.
    ''' This allows additive terms, polynomial terms, continuous-continuous interactions, categorical main effects, categorical-continuous interactions, and categorical-categorical interactions to be defined from the raw predictor matrix.
    ''' </para>
    ''' </remarks>
    Public Module GLMNbUDFs

        Private ReadOnly _glmNbCache As New ConcurrentDictionary(Of String, GlmNbHandle)(StringComparer.OrdinalIgnoreCase)

        Private Class GlmNbHandle
            Public Property Handle As String
            Public Property Model As GLM_NB
            Public Property VarNames As String()
            Public Property ExpandedPredictorNames As String()
            Public Property RawVarNames As String()
            Public Property RawPredictorKeys As String()
            Public Property RawPredictorAbsoluteLetters As String()
            Public Property DesignSpec As RegressionFormulaDesignSpec
            Public Property OmitCategoricalReference As Boolean
            Public Property HasOffset As Boolean
            Public Property HasWeights As Boolean
            Public Property InterceptIncluded As Boolean
            Public Property LinkName As String
            Public Property ConfidenceAlpha As Double
        End Class

        ''' <summary>
        ''' Fits a Negative Binomial regression model with estimated overdispersion and returns a reusable handle.
        ''' </summary>
        ''' <param name="y">
        ''' Numeric response vector (single column) containing nonnegative count outcomes.
        ''' Each row corresponds to one observation.
        ''' </param>
        ''' <param name="x">
        ''' Raw predictor matrix with one row per observation and one column per raw predictor.
        ''' The rows must align with <paramref name="y"/>, <paramref name="offset"/>, and <paramref name="weights"/> when supplied.
        ''' </param>
        ''' <param name="varNames">
        ''' Optional raw predictor names supplied either as a comma-separated string or as a one-row/one-column range.
        ''' If omitted, fallback names such as X1, X2, … are assigned internally.
        ''' </param>
        ''' <param name="link">
        ''' Optional link function for the mean model.
        ''' The default is <c>log</c>, which yields <c>μ_i = exp(η_i)</c>.
        ''' Accepted values follow the underlying Negative Binomial family implementation and include <c>log</c>, <c>identity</c>, and <c>power</c>.
        ''' </param>
        ''' <param name="offset">
        ''' Optional numeric offset vector (single column).
        ''' The offset enters additively on the link scale:
        ''' <c>η_i = β_0 + x_i'β + o_i</c>.
        ''' For rate models with exposure <c>t_i</c>, a common choice under the log link is <c>o_i = log(t_i)</c>.
        ''' </param>
        ''' <param name="weights">
        ''' Optional nonnegative case weights (single column).
        ''' These weights are passed into the fitting engine and act multiplicatively in the IRLS working weights and in the dispersion update objective.
        ''' </param>
        ''' <param name="includeIntercept">
        ''' TRUE to include an intercept term (default TRUE).
        ''' When FALSE, the fitted linear predictor omits <c>β_0</c>.
        ''' </param>
        ''' <param name="formula">
        ''' Optional right-hand-side formula used to expand the raw predictor matrix before fitting. Supported terms include additive effects, polynomial terms, <c>A:B</c>, <c>factor(C)</c>, <c>factor(C):B</c>, and <c>factor(C):factor(D)</c>.
        ''' If omitted or blank, all raw predictor columns are included as continuous main effects.
        ''' </param>
        ''' <param name="formulaAddressing">
        ''' Formula-addressing mode: <c>relative</c> (default), <c>absolute</c>, or <c>names</c>.
        ''' This controls how bare column tokens are interpreted inside <paramref name="formula"/>.
        ''' </param>
        ''' <param name="power">
        ''' Optional power parameter used only when <paramref name="link"/> is <c>power</c>.
        ''' If the power link is selected, this parameter is required and must be finite and nonzero.
        ''' </param>
        ''' <param name="maxIter">
        ''' Maximum conditional-fit iterations (default 20); the current bounded estimator requires at least eight.
        ''' </param>
        ''' <param name="tol">
        ''' Positive finite conditional-fit tolerance (default 1E-8); profile score, curvature and work gates also apply.
        ''' </param>
        ''' <param name="alpha">
        ''' Two-sided significance level used for confidence intervals stored in the fitted result object (default 0.05).
        ''' This parameter does not control the Negative Binomial dispersion; it controls reporting intervals only.
        ''' </param>
        ''' <returns>
        ''' A text handle identifying the fitted Negative Binomial model within the current Excel session.
        ''' The handle can be passed to the other <c>GLMNB_*</c> worksheet functions to retrieve summaries, tests, residuals, and predictions without refitting.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' This function fits the NB2 Negative Binomial regression model
        ''' <c>Y_i | x_i ~ NB(μ_i, α)</c>
        ''' with
        ''' <c>E[Y_i | x_i] = μ_i</c>
        ''' and
        ''' <c>Var(Y_i | x_i) = μ_i + α μ_i^2</c>.
        ''' Under the default log link,
        ''' <c>log(μ_i) = β_0 + x_i'β + o_i</c>,
        ''' so exponentiated coefficients represent multiplicative effects on the conditional mean count.
        ''' </para>
        ''' <para>
        ''' The current bounded estimator admits only the built-in log link, 2..1024 rows, 1..16 parameters and n greater than p.
        ''' Counts must be integers 0..4096 with total count work at most 65536; offsets/design must be finite,
        ''' and weights finite nonnegative with positive total. The objective is sum w log full NB2 mass.
        ''' Significance alpha is strictly between zero and one and is distinct from estimated dispersion alpha.
        ''' Only a completed terminal candidate registers a handle; interrupted, cancelled or exhausted fits return an error.
        ''' Coefficient intervals use conditional expected Fisher information with plug-in dispersion and normal quantiles.
        ''' Joint observed inference is separate; AICc and null-refitted LR inference remain unavailable.
        ''' Source NONSHIPPING labels versus existing Windows exposure require a separate owner policy decision.
        ''' </para>
        ''' <para>
        ''' Internally the model reports overdispersion in the NB2 parameterization <c>α</c>, while some software instead reports
        ''' <c>θ = 1/α</c>. Both quantities are made available through the test/diagnostic output returned by <c>BESH.REGR.GLMNB_TESTS</c>.
        ''' </para>
        ''' <para>
        ''' Rows with invalid values in the response, predictors, offset, or weights are excluded before fitting.
        ''' If too few valid rows remain, or if the resulting design has no estimable parameters, the function returns an Excel error.
        ''' </para>
        ''' <para>
        ''' If <c>formulaAddressing="absolute"</c> is used, the <paramref name="x"/> argument should be supplied as a direct worksheet range so that absolute worksheet column letters can be resolved.
        ''' </para>
        ''' </remarks>
        ''' <example>
        ''' <code>
        ''' =BESH.REGR.GLMNB_FIT(A2:A101,B2:D101,"Age,BMI,Treat")
        ''' =BESH.REGR.GLMNB_FIT(A2:A101,B2:E101,"Dose,Age,Stage,Center","log",F2:F101,,TRUE,"A + B + factor(D) + factor(D):B","relative")
        ''' =BESH.REGR.GLMNB_FIT(A2:A101,B2:C101,"X1,X2","power",,,,TRUE,,,0.5)
        ''' </code>
        ''' </example>
        <ExcelFunction(
            Name:="BESH.REGR.GLMNB_FIT",
            Category:="BESHStatNG - Regression Models",
            Description:="Fits a Negative Binomial regression model with estimated overdispersion and returns a reusable handle.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GLMNB_FIT(
            <ExcelArgument(Name:="y", Description:="Numeric response vector (single column) of nonnegative count outcomes.")> y As Object,
            <ExcelArgument(AllowReference:=True, Name:="x", Description:="Raw predictor matrix with one row per observation.")> x As Object,
            <ExcelArgument(Name:="varNames", Description:="Optional raw predictor names as a comma-separated list or a one-row/one-column range.")> Optional varNames As Object = Nothing,
            <ExcelArgument(Name:="link", Description:="Optional link function: ""log"" (default), ""identity"", or ""power"" where supported by the family.")> Optional link As Object = Nothing,
            <ExcelArgument(Name:="offset", Description:="Optional numeric offset vector (single column).")> Optional offset As Object = Nothing,
            <ExcelArgument(Name:="weights", Description:="Optional nonnegative case weights (single column).")> Optional weights As Object = Nothing,
            <ExcelArgument(Name:="includeIntercept", Description:="TRUE to include an intercept term (default TRUE).")> Optional includeIntercept As Object = Nothing,
            <ExcelArgument(Name:="formula", Description:="Optional RHS formula used to expand the raw predictor matrix.")> Optional formula As Object = Nothing,
            <ExcelArgument(Name:="formulaAddressing", Description:="Formula-addressing mode: ""relative"" (default), ""absolute"", or ""names"".")> Optional formulaAddressing As Object = Nothing,
            <ExcelArgument(Name:="power", Description:="Optional power parameter used only when link=""power"".")> Optional power As Object = Nothing,
            <ExcelArgument(Name:="maxIter", Description:="Maximum number of fitting iterations (default 20).")> Optional maxIter As Object = Nothing,
            <ExcelArgument(Name:="tol", Description:="Convergence tolerance (default 1E-8).")> Optional tol As Object = Nothing,
            <ExcelArgument(Name:="alpha", Description:="Two-sided alpha used internally for confidence intervals (default 0.05).")> Optional alpha As Object = Nothing
        ) As Object

            If ExcelDnaUtil.IsInFunctionWizard() Then Return "GLMNB_FIT (editing...)"

            Try
                Dim imported As glmData = Nothing
                If Not Global.BESHStatNG.UdfDataImport.TryGetGlmData(y, x, varNames, offset, weights, imported) Then Return ExcelError.ExcelErrorValue

                Dim formulaText As String = AsString(formula)
                If String.IsNullOrWhiteSpace(formulaText) Then formulaText = Nothing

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
                If Not RegressionFormulaDesignService.TryBuildExpandedRegressionDataMatrixFromFormula(raw:=imported,
                                                                                                     yKey:=imported.varNames(0),
                                                                                                     result:=designBuild,
                                                                                                     errorMessage:=designErr,
                                                                                                     formulaText:=formulaText,
                                                                                                     absoluteColumnLetters:=absoluteColumnLetters,
                                                                                                     allowRelativeColumnLetters:=allowRelativeColumnLetters,
                                                                                                     allowAbsoluteColumnLetters:=allowAbsoluteColumnLetters,
                                                                                                     allowQuotedVariableNames:=allowQuotedVariableNames,
                                                                                                     omitCategoricalReference:=True) Then
                    Return ExcelError.ExcelErrorValue
                End If

                Dim fitData As Double(,) = designBuild.RegressionDataMatrix
                Dim fitVarNames As String() = designBuild.RegressionDataVarNames
                Dim fitPredictorNames As String() = If(designBuild.ExpandedPredictorNames, New String() {})
                Dim fitOffset() As Double = If(imported.bOffset, imported.OffsetData, Nothing)
                Dim fitWeights() As Double = If(imported.bWeights, imported.WeightData, Nothing)
                Dim rowIds() As Integer = imported.RowIds

                If fitData Is Nothing OrElse fitVarNames Is Nothing OrElse fitVarNames.Length < 1 Then
                    Return ExcelError.ExcelErrorValue
                End If
                If Not Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.HasOnlyFinite(fitOffset) Then Return ExcelError.ExcelErrorValue
                If Not Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.HasOnlyFinite(fitWeights, True) Then Return ExcelError.ExcelErrorValue

                Dim interceptFlag As Boolean = GetOptionalBool(includeIntercept, True)
                If Not interceptFlag AndAlso fitVarNames.Length < 2 Then Return ExcelError.ExcelErrorNum

                Dim ciAlpha As Double = 0.05R
                If Not IsMissingArg(alpha) Then
                    If Not TryParseAlpha(alpha, ciAlpha) Then Return ExcelError.ExcelErrorNum
                End If

                Dim maxIterValue As Integer = GetOptionalInt(maxIter, 20)
                Dim tolValue As Double = GetOptionalDouble(tol, 0.00000001R)
                If maxIterValue < 1 Then Return ExcelError.ExcelErrorNum
                If Double.IsNaN(tolValue) OrElse Double.IsInfinity(tolValue) OrElse tolValue <= 0.0R Then Return ExcelError.ExcelErrorNum

                Dim linkName As String = Global.BESHStatNG.UdfDataImport.GetRegressionLinkName(link, "Negative Binomial")
                If String.IsNullOrWhiteSpace(linkName) Then Return ExcelError.ExcelErrorValue

                Dim family As New Global.BESHStatNG.Core.regression.NegativeBinomial()
                If Not family.testLink(linkName) Then Return ExcelError.ExcelErrorValue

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

                Dim mdl As New GLM_NB(lnk)
                Global.BESHStatNG.Excel.Common.RegressionRequestPolicy.ConfigureUdfGlmFit(mdl,
                    New Global.BESHStatNG.Excel.Common.RegressionOptions With {.Alpha = ciAlpha, .MaximumIterations = maxIterValue, .Epsilon = tolValue,
                        .Residuals = False, .Covariance = False, .IterationDetails = False})
                mdl.data(fitData,
                         rowIds,
                         fitOffset,
                         fitWeights)
                mdl.setVarNames(fitVarNames)
                mdl.Fit(If(interceptFlag, 1, 0), False)

                Dim completed As NbConsumerStateCandidate = mdl.GetCompletedConsumerCandidate()

                Dim handleKey As String = "GLMNB:" & Guid.NewGuid().ToString("N")
                Dim h As New GlmNbHandle With {
                    .Handle = handleKey,
                    .Model = mdl,
                    .VarNames = completed.ParameterNames,
                    .ExpandedPredictorNames = Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesMetadata.CloneStringArray(fitPredictorNames),
                    .RawVarNames = Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesMetadata.CloneStringArray(If(designBuild.FullRawPredictorNames, New String() {})),
                    .RawPredictorKeys = Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesMetadata.CloneStringArray(If(designBuild.FullRawPredictorKeys, New String() {})),
                    .RawPredictorAbsoluteLetters = Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesMetadata.CloneStringArray(If(designBuild.FullRawPredictorAbsoluteLetters, New String() {})),
                    .DesignSpec = designBuild.DesignSpec,
                    .OmitCategoricalReference = True,
                    .HasOffset = (fitOffset IsNot Nothing),
                    .HasWeights = (fitWeights IsNot Nothing),
                    .InterceptIncluded = interceptFlag,
                    .LinkName = lnk.ToString(),
                    .ConfidenceAlpha = ciAlpha
                }

                _glmNbCache(handleKey) = h
                Return handleKey

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GLMNB_FIT", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns the coefficient summary table for a fitted Negative Binomial regression handle.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GLMNB_FIT</c>.</param>
        ''' <param name="includeHeader">TRUE to include a header row (default TRUE).</param>
        ''' <param name="alpha">
        ''' Optional two-sided significance level used to construct the displayed Wald confidence intervals.
        ''' This argument controls only interval reporting and does not refit the model.
        ''' </param>
        ''' <returns>
        ''' A rectangular coefficient table containing parameter labels, standard errors, Wald z statistics, p-values, and confidence limits.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' The coefficient table is built from the fitted mean-model parameters <c>β</c> and their standard errors.
        ''' For coefficient <c>β_j</c> with standard error <c>SE(β_j)</c>, the worksheet output reports the Wald statistic
        ''' <c>z_j = β_j / SE(β_j)</c> and the two-sided p-value
        ''' <c>2 Φ(-|z_j|)</c>, where <c>Φ</c> is the standard normal CDF.
        ''' </para>
        ''' <para>
        ''' A <c>(1-α)</c> Wald confidence interval is displayed as
        ''' <c>β_j ± z_{1-α/2} SE(β_j)</c>.
        ''' Under the log link, exponentiating a slope coefficient yields the estimated multiplicative change in the conditional mean count for a one-unit increase in the predictor, holding other predictors fixed.
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GLMNB_SUMMARY",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns the coefficient summary table for a fitted Negative Binomial regression handle.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GLMNB_SUMMARY(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GLMNB_FIT.")> handle As Object,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row (default TRUE).")> Optional includeHeader As Object = Nothing,
            <ExcelArgument(Name:="alpha", Description:="Optional two-sided alpha for the displayed confidence intervals.")> Optional alpha As Object = Nothing
        ) As Object

            Try
                Dim h As GlmNbHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _glmNbCache, h) Then Return ExcelError.ExcelErrorNA
                Dim completed As NbConsumerStateCandidate = h.Model.GetCompletedConsumerCandidate()
                completed.ValidateCachedSchema(h.VarNames, h.InterceptIncluded, h.HasOffset, h.HasWeights)

                Dim ciAlpha As Double = completed.ConfidenceAlpha
                If Not IsMissingArg(alpha) Then
                    If Not TryParseAlpha(alpha, ciAlpha) Then Return ExcelError.ExcelErrorNum
                End If

                Dim beta() As Double = completed.Coefficients
                Dim se() As Double = completed.StandardErrors
                If beta Is Nothing OrElse se Is Nothing Then Return ExcelError.ExcelErrorNA
                If beta.Length <> se.Length Then Return ExcelError.ExcelErrorNA

                Dim names() As String = BuildParameterNames(h, beta.Length)
                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim out As Object(,) = Global.BESHStatNG.Excel.Common.UdfRegressionFamilyReportPreparation.BuildGlmCoefficientTable(beta, se, names, hdr, ciAlpha, h.InterceptIncluded)

                Return PreparePValueTableForUdf(out, 6)

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GLMNB_SUMMARY", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns model-level diagnostics and fit statistics for a fitted Negative Binomial regression handle.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GLMNB_FIT</c>.</param>
        ''' <param name="includeHeader">TRUE to include a header row (default TRUE).</param>
        ''' <returns>
        ''' A rectangular table containing family/link information, deviance diagnostics, information criteria, convergence information,
        ''' the estimated NB2 dispersion parameter <c>α</c>, its reciprocal <c>θ = 1/α</c>, and computation metadata.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' The returned table is based primarily on the model summary table produced by <see cref="GLM_NB"/> after fitting.
        ''' In addition, this worksheet function explicitly reports the NB2 overdispersion estimate <c>α</c> and the reciprocal form
        ''' <c>θ = 1/α</c>, because different software packages report one or the other.
        ''' </para>
        ''' <para>
        ''' The NB2 variance function is
        ''' <c>V(μ) = μ + α μ^2</c>.
        ''' When <c>α</c> is close to 0, the model approaches a Poisson mean-variance relationship.
        ''' Larger values of <c>α</c> indicate stronger overdispersion relative to Poisson.
        ''' </para>
        ''' <para>
        ''' Information-criterion rows already account for the estimated dispersion parameter inside the underlying <see cref="GLM_NB"/> implementation.
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GLMNB_TESTS",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns model-level diagnostics and fit statistics for a fitted Negative Binomial regression handle.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GLMNB_TESTS(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GLMNB_FIT.")> handle As Object,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row (default TRUE).")> Optional includeHeader As Object = Nothing
        ) As Object

            Try
                Dim h As GlmNbHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _glmNbCache, h) Then Return ExcelError.ExcelErrorNA
                Dim completed As NbConsumerStateCandidate = h.Model.GetCompletedConsumerCandidate()
                completed.ValidateCachedSchema(h.VarNames, h.InterceptIncluded, h.HasOffset, h.HasWeights)

                Dim labels() As String = completed.ModelLabels
                Dim vals(,) As Object = completed.ModelValues
                If labels Is Nothing OrElse vals Is Nothing Then Return ExcelError.ExcelErrorNA
                If vals.GetLength(0) <> labels.Length Then Return ExcelError.ExcelErrorNA

                Dim extraRows As Integer = 3
                If Not String.IsNullOrWhiteSpace(completed.Warnings) Then extraRows += 1

                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim r As Integer = 0
                Dim out As Object(,) = Global.BESHStatNG.Excel.Common.UdfRegressionFamilyReportPreparation.BuildRegressionTestsPrefix(labels, vals, hdr, extraRows, r)

                Dim nbAlpha As Double = completed.Alpha
                out(r, 0) = "NB2 dispersion alpha"
                out(r, 1) = nbAlpha
                out(r, 2) = ""
                out(r, 3) = ""
                r += 1

                out(r, 0) = "Theta = 1/alpha"
                out(r, 1) = If(nbAlpha > 0.0R, CType(1.0R / nbAlpha, Object), CType("Inf", Object))
                out(r, 2) = ""
                out(r, 3) = ""
                r += 1

                out(r, 0) = "Computational time (s)"
                out(r, 1) = completed.ComputationalSeconds
                out(r, 2) = ""
                out(r, 3) = ""
                r += 1

                If Not String.IsNullOrWhiteSpace(completed.Warnings) Then
                    out(r, 0) = "Warnings"
                    out(r, 1) = completed.Warnings.Trim()
                    out(r, 2) = ""
                    out(r, 3) = ""
                End If

                Return PreparePValueTableForUdf(out, 4)

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GLMNB_TESTS", ex)
            End Try
        End Function

        ''' <summary>
        ''' Returns residual diagnostics for a fitted Negative Binomial regression handle.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GLMNB_FIT</c>.</param>
        ''' <param name="residType">
        ''' Residual block to return: <c>all</c> (default), <c>raw</c>, <c>deviance</c>, <c>pearson</c>,
        ''' <c>stdpearson</c>, <c>stddeviance</c>, <c>leverage</c>, or <c>cook</c>.
        ''' </param>
        ''' <param name="includeHeader">TRUE to include a header row (default TRUE).</param>
        ''' <returns>A residual matrix or vector, depending on <paramref name="residType"/>.</returns>
        ''' <remarks>
        ''' <para>
        ''' Residual diagnostics are based on the fitted Negative Binomial mean model and include several commonly used quantities.
        ''' The raw residual is <c>y_i - μ_i</c>.
        ''' The Pearson residual rescales that difference by the model-implied standard deviation,
        ''' while the deviance residual is based on the signed square root of the per-observation deviance contribution.
        ''' </para>
        ''' <para>
        ''' Standardized residuals adjust for leverage, and the leverage/Cook's-distance columns are useful for influence screening.
        ''' The <c>all</c> option returns the full seven-column block used by the internal GLM diagnostics.
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GLMNB_RESID",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns residual diagnostics for a fitted Negative Binomial regression handle.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GLMNB_RESID(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GLMNB_FIT.")> handle As Object,
            <ExcelArgument(Name:="residType", Description:="Residual block: ""all"" (default), ""raw"", ""deviance"", ""pearson"", ""stdpearson"", ""stddeviance"", ""leverage"", or ""cook"".")> Optional residType As Object = Nothing,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row (default TRUE).")> Optional includeHeader As Object = Nothing
        ) As Object

            Try
                Dim h As GlmNbHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _glmNbCache, h) Then Return ExcelError.ExcelErrorNA
                Dim completed As NbConsumerStateCandidate = h.Model.GetCompletedConsumerCandidate()
                completed.ValidateCachedSchema(h.VarNames, h.InterceptIncluded, h.HasOffset, h.HasWeights)

                ' One detached completed packet; never read mutable base residual fields.
                Dim packet As Double(,) = ReadCompletedNbResidualPacketCandidate(completed)
                Dim raw As Double() = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(packet, 0)
                Dim deviance As Double() = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(packet, 1)
                Dim pearson As Double() = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(packet, 2)
                Dim leverage As Double() = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(packet, 3)
                Dim stdDeviance As Double() = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(packet, 4)
                Dim stdPearson As Double() = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(packet, 5)
                Dim cook As Double() = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(packet, 6)

                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim key As String = ParseGlmResidualType(residType)

                Select Case key
                    Case "all"
                        Return Global.BESHStatNG.Excel.Common.UdfRegressionFamilyReportPreparation.BuildAllGlmResidualTable(raw, deviance, pearson, leverage, stdDeviance, stdPearson, cook, hdr)
                    Case "raw"
                        Return BuildResidualVectorOutput(raw, "RawResidual", hdr)
                    Case "deviance"
                        Return BuildResidualVectorOutput(deviance, "DevianceResidual", hdr)
                    Case "pearson"
                        Return BuildResidualVectorOutput(pearson, "PearsonResidual", hdr)
                    Case "stdpearson"
                        Return BuildResidualVectorOutput(stdPearson, "StdPearsonResidual", hdr)
                    Case "stddeviance"
                        Return BuildResidualVectorOutput(stdDeviance, "StdDevianceResidual", hdr)
                    Case "leverage"
                        Return BuildResidualVectorOutput(leverage, "Leverage", hdr)
                    Case "cook"
                        Return BuildResidualVectorOutput(cook, "CookDistance", hdr)
                    Case Else
                        Return Global.BESHStatNG.Excel.Common.UdfRegressionFamilyReportPreparation.BuildAllGlmResidualTable(raw, deviance, pearson, leverage, stdDeviance, stdPearson, cook, hdr)
                End Select

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GLMNB_RESID", ex)
            End Try
        End Function

        ' Paired NONSHIPPING policy: requires exact NB8v3 immutable terminal getter.
        ' Core packet header spellings are not the worksheet export contract.
        Private Function ReadCompletedNbResidualPacketCandidate(completed As NbConsumerStateCandidate) As Double(,)
            Dim snapshot As Object(,) = completed.ResidualValues
            If snapshot Is Nothing OrElse snapshot.GetLength(1) <> 7 OrElse snapshot.GetLength(0) < 2 Then
                Throw New InvalidOperationException("Completed NB residual packet has an unsupported shape.")
            End If
            Dim count As Integer = snapshot.GetLength(0) - 1
            Dim numeric(count - 1, 6) As Double
            For i As Integer = 0 To count - 1
                For j As Integer = 0 To 6
                    If Not TypeOf snapshot(i + 1, j) Is Double Then
                        Throw New InvalidOperationException("Completed NB residual packet contains a non-Double body cell.")
                    End If
                    numeric(i, j) = DirectCast(snapshot(i + 1, j), Double)
                Next
            Next
            Return numeric
        End Function


        ''' <summary>
        ''' Returns predicted means and linear predictors for new data under a fitted Negative Binomial regression model.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GLMNB_FIT</c>.</param>
        ''' <param name="newX">
        ''' New raw predictor matrix in the same raw-column order used at fitting time.
        ''' If the fitted model used a formula, the same stored formula design is reapplied to this raw matrix.
        ''' </param>
        ''' <param name="newOffset">
        ''' Optional offset vector for the new observations.
        ''' If the fitted model included an offset, this argument is required and is added on the link scale.
        ''' </param>
        ''' <param name="includeHeader">TRUE to include a header row (default TRUE).</param>
        ''' <returns>
        ''' A two-column table containing the predicted conditional mean response and the corresponding linear predictor.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' For each new row, the worksheet function reconstructs the fitted design columns, evaluates the linear predictor
        ''' <c>η_new = β_0 + x_new'β + o_new</c>, and then returns the mean prediction
        ''' <c>μ_new = g^{-1}(η_new)</c>.
        ''' </para>
        ''' <para>
        ''' Under the default log link, the output therefore satisfies
        ''' <c>μ_new = exp(η_new)</c>,
        ''' which is the fitted conditional mean count for the supplied covariate pattern and offset.
        ''' </para>
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GLMNB_PRED",
            Category:="BESHStatNG - Regression Models",
            Description:="Returns predicted means and linear predictors for new data under a fitted Negative Binomial regression model.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GLMNB_PRED(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GLMNB_FIT.")> handle As Object,
            <ExcelArgument(AllowReference:=True, Name:="newX", Description:="New raw predictor matrix in the same raw-column order used at fitting time.")> Optional newX As Object = Nothing,
            <ExcelArgument(Name:="newOffset", Description:="Optional offset vector for the new observations.")> Optional newOffset As Object = Nothing,
            <ExcelArgument(Name:="includeHeader", Description:="TRUE to include a header row (default TRUE).")> Optional includeHeader As Object = Nothing
        ) As Object

            Try
                Dim h As GlmNbHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _glmNbCache, h) Then Return ExcelError.ExcelErrorNA
                Dim completed As NbConsumerStateCandidate = h.Model.GetCompletedConsumerCandidate()
                completed.ValidateCachedSchema(h.VarNames, h.InterceptIncluded, h.HasOffset, h.HasWeights)

                Dim rawPredictorKeys As String() = If(h.RawPredictorKeys, h.RawVarNames)
                If rawPredictorKeys Is Nothing Then rawPredictorKeys = New String() {}

                Dim nRows As Integer = 0
                Dim offsetVals() As Double = Nothing
                Dim expandedX(,) As Double = Nothing

                If rawPredictorKeys.Length < 1 Then
                    If Not Global.BESHStatNG.UdfDataImport.TryGetInterceptOnlyPredictionInputs(newOffset, h.HasOffset, nRows, offsetVals) Then
                        Return ExcelError.ExcelErrorValue
                    End If
                Else
                    Dim imported As glmData = Nothing
                    If Not Global.BESHStatNG.UdfDataImport.TryGetPredictorData(newX, rawPredictorKeys, newOffset, h.HasOffset, imported) Then
                        Return ExcelError.ExcelErrorValue
                    End If
                    If imported.nCols <> rawPredictorKeys.Length Then Return ExcelError.ExcelErrorValue

                    Dim expandedNames() As String = Nothing
                    Dim designErr As String = Nothing
                    If Not RegressionFormulaDesignService.TryBuildExpandedPredictorMatrixFromDesignSpec(rawX:=imported.DataDbl,
                                                                                                        fullRawPredictorKeys:=rawPredictorKeys,
                                                                                                        designSpec:=h.DesignSpec,
                                                                                                        expandedX:=expandedX,
                                                                                                        expandedPredictorNames:=expandedNames,
                                                                                                        errorMessage:=designErr,
                                                                                                        omitCategoricalReference:=h.OmitCategoricalReference) Then
                        Return ExcelError.ExcelErrorValue
                    End If

                    If expandedNames Is Nothing Then expandedNames = New String() {}
                    If expandedNames.Length <> h.ExpandedPredictorNames.Length Then Return ExcelError.ExcelErrorValue

                    nRows = imported.nRows
                    offsetVals = If(imported.bOffset, imported.OffsetData, Nothing)
                    If Not Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.HasOnlyFinite(offsetVals) Then Return ExcelError.ExcelErrorValue
                End If

                Dim beta() As Double = completed.Coefficients
                If beta Is Nothing Then Return ExcelError.ExcelErrorNA

                Dim hdr As Boolean = GetOptionalBool(includeHeader, True)
                Dim r0 As Integer = 0
                Dim out As Object(,) = Global.BESHStatNG.Excel.Common.UdfCoxGeeReportPreparation.CreateGeePredictionTable(nRows, hdr, r0)

                For i As Integer = 0 To nRows - 1
                    Dim eta As Double = Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.ComputeLinearPredictor(expandedX, i, beta, h.InterceptIncluded, offsetVals)
                    Dim mu As Double = completed.InverseLink(eta)

                    out(r0 + i, 0) = SafeExcelNumber(mu)
                    out(r0 + i, 1) = SafeExcelNumber(eta)
                Next

                Return out

            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GLMNB_PRED", ex)
            End Try
        End Function

        ''' <summary>
        ''' Removes a fitted Negative Binomial regression handle from the in-memory cache.
        ''' </summary>
        ''' <param name="handle">Handle returned by <c>BESH.REGR.GLMNB_FIT</c>.</param>
        ''' <returns>
        ''' TRUE when the handle was found and removed; otherwise FALSE.
        ''' </returns>
        ''' <remarks>
        ''' Handles are session-scoped identifiers for cached fitted models.
        ''' Removing a handle frees the corresponding in-memory model object for the current Excel session and invalidates subsequent lookups using that handle.
        ''' </remarks>
        <ExcelFunction(
            Name:="BESH.REGR.GLMNB_DROP",
            Category:="BESHStatNG - Regression Models",
            Description:="Removes a fitted Negative Binomial regression handle from memory.",
            HelpTopic:=HelpLinks.FallbackBaseUrl & "/udf/regression-models/"
        )>
        Public Function GLMNB_DROP(
            <ExcelArgument(Name:="handle", Description:="Handle returned by BESH.REGR.GLMNB_FIT.")> handle As Object
        ) As Object
            Dim key As String = AsString(handle)
            If String.IsNullOrWhiteSpace(key) Then Return ExcelError.ExcelErrorValue
            Dim removed As GlmNbHandle = Nothing
            Return _glmNbCache.TryRemove(key, removed)
        End Function

        Private Function BuildParameterNames(h As GlmNbHandle, coefficientCount As Integer) As String()
            Dim out(coefficientCount - 1) As String
            Dim nextIndex As Integer = 0

            If h.InterceptIncluded AndAlso coefficientCount > 0 Then
                out(0) = "Intercept"
                nextIndex = 1
            End If

            Return Global.BESHStatNG.Excel.Common.UdfRegressionFamilyReportPreparation.CompleteRegressionParameterNames(out, nextIndex, h.VarNames)

        End Function


        <ExcelFunction(Name:="BESH.REGR.GLMNB_REPORT_V1", Category:="BESHStatNG - Regression Models", Description:="Explicit version 1 policy report; retains legacy report entry points.")>
        Public Function GLMNB_REPORT_V1(handle As Object, weightMeaning As String) As Object
            Try
                Dim h As GlmNbHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _glmNbCache, h) Then Return ExcelError.ExcelErrorNA
                Dim completed As NbConsumerStateCandidate = h.Model.GetCompletedConsumerCandidate()
                completed.ValidateCachedSchema(h.VarNames, h.InterceptIncluded, h.HasOffset, h.HasWeights)
                Dim meaning As Global.BESHStatNG.Core.Reporting.WeightMeaningV1
                If Not [Enum].TryParse(Of Global.BESHStatNG.Core.Reporting.WeightMeaningV1)(weightMeaning, True, meaning) OrElse Not [Enum].IsDefined(GetType(Global.BESHStatNG.Core.Reporting.WeightMeaningV1), meaning) Then Return ExcelError.ExcelErrorValue
                Return Global.BESHStatNG.Excel.Common.PriorWeightReportTablesV1.Build(completed, meaning)
            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GLMNB_REPORT_V1", ex)
            End Try
        End Function

        <ExcelFunction(Name:="BESH.REGR.GLMNB_INFERENCE_V1", Category:="BESHStatNG - Regression Models", Description:="Explicit version 1 policy report; retains legacy report entry points.")>
        Public Function GLMNB_INFERENCE_V1(handle As Object) As Object
            Try
                Dim h As GlmNbHandle = Nothing
                If Not UdfCacheHelpers.TryGetCachedHandle(handle, _glmNbCache, h) Then Return ExcelError.ExcelErrorNA
                Dim completed As NbConsumerStateCandidate = h.Model.GetCompletedConsumerCandidate()
                completed.ValidateCachedSchema(h.VarNames, h.InterceptIncluded, h.HasOffset, h.HasWeights)
                Return Global.BESHStatNG.Excel.Common.PriorWeightReportTablesV1.BuildInference(completed)
            Catch ex As Exception
                Return LoggedUdfExceptionText("BESH.REGR.GLMNB_INFERENCE_V1", ex)
            End Try
        End Function
    End Module

End Namespace
