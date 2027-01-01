Option Explicit On
Option Strict On

Imports System.Diagnostics
Imports System.Reflection
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public Enum LogCountFitStatus
    NotApplicable
    Finite
    Boundary
    Unresolved
End Enum

''' <summary>
''' Generalized Linear Model (GLM) fitted by Iteratively Reweighted Least Squares (IRLS).
''' </summary>
''' <remarks>
''' <para>
''' This implementation fits regression coefficients <c>β</c> in the mean model:
''' </para>
''' <para><c>ηᵢ = xᵢᵀ β + oᵢ</c> (linear predictor with optional offset <c>oᵢ</c>)</para>
''' <para><c>μᵢ = g⁻¹(ηᵢ)</c> where <c>g</c> is the link function.</para>
''' <para>
''' The response distribution is represented via an exponential-family-like object (<see cref="regression.Family"/>)
''' providing at least a variance function <c>Var(μ)</c>, deviance <c>D(y, μ)</c>, and a log-likelihood routine.
''' </para>
'''
''' <h3>IRLS / Fisher scoring update used in this code</h3>
''' <para>
''' At iteration <c>t</c>, with current <c>μ</c> and <c>η</c>, define:
''' </para>
''' <list type="bullet">
''' <item><description><c>dη/dμ = g'(μ)</c> (this code uses <c>pLink.deriv(μ)</c>).</description></item>
''' <item><description>Working weights
''' <c>wᵢ = wBaseᵢ / ( (dη/dμ)² · Var(μᵢ) )</c>,
''' where <c>wBaseᵢ</c> is an optional user weight (<c>pWeights</c>).</description></item>
''' <item><description>Working response
''' <c>zᵢ = ηᵢ + (yᵢ − μᵢ)(dη/dμ) − oᵢ</c>.
''' (The subtraction of <c>oᵢ</c> is required because <c>ηᵢ</c> stored in the code already includes the offset.)</description></item>
''' </list>
''' <para>
''' Then the updated coefficients are obtained by weighted least squares:
''' </para>
''' <para><c>β(new) = argmin_β Σᵢ wᵢ (zᵢ − xᵢᵀβ)²</c></para>
''' <para>
''' i.e. <c>β(new) = (Xᵀ W X)⁻¹ Xᵀ W z</c>.
''' </para>
'''
''' <h3>Deviance, convergence, and step-halving</h3>
''' <para>
''' After each update, the fitted means are recomputed and the prior-weight deviance <c>Σᵢ wBaseᵢ Dᵢ(yᵢ, μᵢ)</c> is evaluated.
''' If the deviance increases or fitted means become invalid (e.g., out of bounds), the code performs step-halving:
''' </para>
''' <para><c>β ← (β + β_old)/2</c> repeatedly (up to <c>pInnerLoopMaxIter</c>) until the issue is resolved.</para>
''' <para>
''' Convergence is declared when the absolute change in prior-weight deviance is below <c>pEps</c>:
''' <c>|D_t − D_{t−1}| &lt; pEps</c>.
''' </para>
'''
''' <h3>Scale / dispersion and standard errors</h3>
''' <para>
''' The scale factor returned by <see cref="ScaleSECoef"/> is:
''' </para>
''' <list type="bullet">
''' <item><description><c>1</c> for Binomial, Poisson, Negative Binomial.</description></item>
''' <item><description>For other families, either Pearson-based or Deviance-based as selected by <c>pScaleEstimation</c>.</description></item>
''' </list>
''' <para>
''' Pearson dispersion is computed as <see cref="DispestionParameterPhi"/> = <c>X² / (n − p)</c>,
''' where <c>X² = Σ (y−μ)²/Var(μ)</c>.
''' </para>
''' <para>
''' Parameter covariance is computed as <c>(Xᵀ W X)⁻¹</c> (see <see cref="VarCovar"/>).
''' Standard errors reported in <c>results</c> are scaled in the code as:
''' <c>SEᵢ = sqrt(coefficientScale * (Xᵀ W_final X)⁻¹ᵢᵢ)</c>.
''' For continuous families, coefficientScale uses prior-weight Pearson or deviance dispersion.
''' Public deviance, likelihood and dispersion reports retain their unweighted row-sum definitions.
''' For positive ridge, the existing penalized-information covariance convention is retained.
''' </para>
''' </remarks>
Public Class GLM

    ''' <summary>
    ''' Optional starting values for the coefficient vector <c>β</c> (including intercept if used).
    ''' </summary>
    ''' <remarks>
    ''' Used when calling <see cref="Fit"/> with <c>bStartParams:=True</c>.
    ''' Length must match the number of fitted parameters <c>p</c>.
    ''' </remarks>
    Public startParams() As Double = Nothing 'Starting parameter values

    ''' <summary>
    ''' If <c>True</c>, residuals, leverage, standardized residuals, and Cook’s distance are computed after fitting.
    ''' </summary>
    ''' <remarks>
    ''' Residual outputs are exposed via <see cref="AllResiduals"/>.
    ''' </remarks>
    Public bComputeResiduals As Boolean = False

    ''' <summary>
    ''' Populated after a successful <see cref="Fit"/> with coefficient estimates, standard errors, and model tables.
    ''' </summary>
    Public results As LMresult = Nothing

    ''' <summary>
    ''' If <c>True</c>, <see cref="wrapResults"/> includes the covariance matrix table for the fitted parameters.
    ''' </summary>
    ''' <remarks>
    ''' The covariance matrix is computed by <see cref="VarCovar"/> (ultimately <c>(XᵀWX)⁻¹</c>).
    ''' </remarks>
    Public bReturnCov As Boolean = False

    ''' <summary>
    ''' If <c>True</c>, iteration history (coefficients, deviance, and deviance change per iteration) is retained
    ''' and included in <see cref="wrapResults"/>.
    ''' </summary>
    Public bIterationDetails As Boolean = False

    ''' <summary>
    ''' Indicates that complete separation was detected for Binomial/logistic-like models.
    ''' </summary>
    ''' <remarks>
    ''' Separation is certified from the positive-weight outcome constraints on the admitted design.
    ''' If complete separation is detected, maximum likelihood estimates may not exist and results can be unstable.
    ''' </remarks>
    Public bSeparation As Boolean = False

    ''' <summary>
    ''' Indicates that quasi-separation was detected for Binomial/logistic-like models.
    ''' </summary>
    ''' <remarks>
    ''' Quasi-separation warns that the IRLS iterates produce a nontrivial fraction of near-0/near-1 fitted probabilities.
    ''' The code may prompt the user to continue.
    ''' </remarks>
    Public bQuasiSeparation As Boolean = False

    ''' <summary>
    ''' If <c>True</c> and the family is Binomial, computes the Hosmer–Lemeshow goodness-of-fit test after fitting.
    ''' </summary>
    ''' <remarks>
    ''' The test is computed by binning predicted probabilities (typically deciles, collapsed if ties occur),
    ''' then comparing observed vs expected successes and failures within bins.
    ''' </remarks>
    Public bHosmerLemeshow As Boolean = True

    Private pWlsRidgePenalty As Double = 0.0

    ''' <summary>
    ''' Optional ridge penalty applied to the weighted least-squares normal equations used inside IRLS.
    ''' </summary>
    ''' <remarks>
    ''' The default value of 0 preserves the original GLM behaviour. When positive, the IRLS WLS step solves
    ''' <c>(XᵀWX + Λ)β = XᵀWz</c>, where Λ is diagonal and contains this value for penalized columns.
    ''' By default the intercept is not penalized when an intercept is present. This is mainly intended for
    ''' numerically stabilizing binomial/logit fits used by propensity-score models.
    ''' </remarks>
    Public Property WlsRidgePenalty As Double
        Get
            Return pWlsRidgePenalty
        End Get
        Set(value As Double)
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) OrElse value < 0.0 Then
                Throw New ArgumentOutOfRangeException(NameOf(WlsRidgePenalty), "WLS ridge penalty must be a finite non-negative value.")
            End If
            pWlsRidgePenalty = value
        End Set
    End Property

    ''' <summary>
    ''' If True, <see cref="WlsRidgePenalty"/> is not applied to the intercept column when the model includes an intercept.
    ''' </summary>
    Public Property WlsRidgeExcludeIntercept As Boolean = True


    ''' <summary>
    ''' Initializes a GLM with a specified family and link function.
    ''' </summary>
    ''' <param name="f">Distribution/family object providing variance, deviance, and log-likelihood routines.</param>
    ''' <param name="l">Link function mapping <c>μ → η</c> with inverse <c>η → μ</c> and derivative <c>dη/dμ</c>.</param>
    ''' <remarks>
    ''' Default controls set here:
    ''' <list type="bullet">
    ''' <item><description><c>pEps = 1e-8</c> (deviance-change tolerance)</description></item>
    ''' <item><description><c>pMaxiter = 20</c> (IRLS maximum iterations)</description></item>
    ''' <item><description><c>pInnerLoopMaxIter = 100</c> (step-halving cap)</description></item>
    ''' <item><description><c>pAlpha = 0.05</c> (for CIs / p-values in output formatting)</description></item>
    ''' <item><description><c>pScaleEstimation = "Pearson chisq"</c> (scale selection for non-canonical families)</description></item>
    ''' </list>
    ''' </remarks>
    Public Sub New(f As Global.BESHStatNG.Core.regression.Family, l As Global.BESHStatNG.Core.regression.Link)
        pLink = l
        pFamily = f

        pEps = 0.00000001
        pMaxiter = 20
        pInnerLoopMaxIter = 100
        pAlpha = 0.05 'significance level
        pScaleEstimation = "Pearson chisq"
    End Sub

    Protected Friend CompTime As Double
    Protected Friend pAlpha As Double
    Protected Friend pMaxiter As Integer
    Protected Friend pEps As Double
    Protected Friend pInnerLoopMaxIter As Integer
    Protected Friend pIRLSiterations As Integer
    Protected Friend strError As String

    Protected Friend pLink As Global.BESHStatNG.Core.regression.Link
    Protected Friend pFamily As Global.BESHStatNG.Core.regression.Family
    Protected Friend pRowNums() As Integer
    Protected Friend pData(,) As Double 'It is assumed that response varaible is in the 1st column
    Protected Friend pVarNames() As String
    Protected Friend pOffset() As Double
    Protected Friend pbOffset As Boolean
    Protected Friend pbWeigts As Boolean
    Protected Friend pWeights() As Double
    Protected Friend pFinalWeights() As Double
    Protected Friend pbConverged As Boolean
    Protected Friend p As Integer 'number of parameters
    Protected Friend n As Integer 'number of pRecords
    Protected Friend y() As Double
    Protected Friend x(,) As Double               'predictor variables including intercept in the 1st column
    Protected Friend pItInfo(,) As Double
    Protected Friend pOdds(,) As Double
    Protected Friend pSuccess As Integer
    Protected Friend pFail As Integer
    Protected Friend pNullDeviance As Double
    Protected Friend pFinalDeviance As Double
    Protected Friend pNullLogLikelihood As Double
    Protected Friend pLastIterLLchange As Double
    Protected Friend mu() As Double
    Protected Friend pLin_pred(,) As Double
    Protected Friend pScaleEstimation As String
    Protected Friend pbIntercept As Boolean

    Protected Friend pRaw_res() As Double          'Raw residuals
    Protected Friend pPearsChisq_res() As Double   'Pearson Chi-square residuals
    Protected Friend pDeviance_res() As Double     'Deviance residuals
    Protected Friend pStPearsChisq_res() As Double 'Standardized Pearson Chi-square residuals
    Protected Friend pStDeviance_res() As Double   'Standardized Deviance residuals
    Protected Friend pLeverage() As Double
    Protected Friend pCookDistance() As Double
    Protected Friend pbVarCovarComputed As Boolean
    Protected Friend pVarCovar(,) As Double 'variance convariance matrix
    Private pHosmerLemeshowTab(,) As Double
    Private pHosmerLemeshowTest As TestResult = New TestResult

    ''' <summary>
    ''' Returns a per-observation residual table: raw, deviance, Pearson, leverage, standardized residuals, and Cook’s distance.
    ''' </summary>
    ''' <value>
    ''' An <c>Object(,)</c> table with columns:
    ''' Raw Residual, Deviance Residual, Pearson Residual, Leverage, Std Deviance Residual, Std Pearson Residual, Cook’s D.
    ''' </value>
    ''' <remarks>
    ''' Definitions as implemented:
    ''' <list type="bullet">
    ''' <item><description><b>Raw</b>: <c>rᵢ = yᵢ − μᵢ</c></description></item>
    ''' <item><description><b>Pearson</b>: <c>rᵢ / sqrt(Var(μᵢ))</c></description></item>
    ''' <item><description><b>Deviance</b>: <c>pFamily.residDev(yᵢ, μᵢ)</c> (family-specific)</description></item>
    ''' <item><description><b>Leverage</b> (<c>hᵢ</c>): diagonal of the hat matrix computed from
    ''' <c>X_v = diag(sqrt(w)) X</c> and <c>VarCovar = (Xᵀ W X)⁻¹</c>:
    ''' <c>H = X_v VarCovar X_vᵀ</c>, so <c>hᵢ = Hᵢᵢ</c>.</description></item>
    ''' <item><description><b>Standardized Pearson</b>: <c>r_P / sqrt(1 − hᵢ)</c></description></item>
    ''' <item><description><b>Standardized Deviance</b>: <c>r_D / sqrt(1 − hᵢ)</c></description></item>
    ''' <item><description><b>Cook’s distance</b> (as coded):
    ''' <c>Dᵢ = ( (1/p) · (hᵢ/(1−hᵢ)) · (StdPearsonᵢ)² ) / ScaleSECoef</c>.</description></item>
    ''' </list>
    ''' </remarks>
    Friend ReadOnly Property UsesPoissonLogReporting As Boolean
        Get
            Return pFamily IsNot Nothing AndAlso pFamily.GetType() Is GetType(Global.BESHStatNG.Core.regression.Poisson) AndAlso
                pLink IsNot Nothing AndAlso pLink.GetType() Is GetType(Global.BESHStatNG.Core.regression.Log)
        End Get
    End Property

    Friend ReadOnly Property HasNonunitPoissonPriors As Boolean
        Get
            Return TypeOf pFamily Is Poisson AndAlso pWeights IsNot Nothing AndAlso Array.Exists(pWeights, Function(w) w <> 1.0R)
        End Get
    End Property

    Friend Const PoissonPriorWarning As String = "Nonunit prior weights affect fitting. Deviance, Pearson and log mass summaries are descriptive unweighted row sums. LR inference, goodness-of-fit probabilities and information criteria are unavailable."

    Friend ReadOnly Property PoissonProjectionFault As Boolean
        Get
            Return poissonProjectionInvalid
        End Get
    End Property

    Friend ReadOnly Property PoissonUnitLeverage As Boolean
        Get
            Return poissonUnresolvedComplement
        End Get
    End Property

    Private poissonProjectionInvalid As Boolean
    Private countFitStatus As LogCountFitStatus

    Public ReadOnly Property CountLikelihoodStatus As LogCountFitStatus
        Get
            Return countFitStatus
        End Get
    End Property
    Private poissonUnresolvedComplement As Boolean

    Public Overridable ReadOnly Property AllResiduals() As Object(,)
        Get
            If Me.pRaw_res Is Nothing Then Return Nothing
            Dim t = New ResultTable
            Dim o(n - 1, 6) As Double
            For i = 0 To n - 1
                o(i, 0) = Me.pRaw_res(i)
                o(i, 1) = Me.pDeviance_res(i)
                o(i, 2) = Me.pPearsChisq_res(i)
                o(i, 3) = Me.pLeverage(i)
                o(i, 4) = Me.pStDeviance_res(i)
                o(i, 5) = Me.pStPearsChisq_res(i)
                o(i, 6) = Me.pCookDistance(i)
            Next
            If UsesPoissonLogReporting Then
                Dim cells(n - 1, 6) As Object
                For i As Integer = 0 To n - 1
                    For j As Integer = 0 To 6
                        cells(i, j) = PoissonReportCell(o(i, j))
                    Next
                Next
                t.SetBody(cells)
            Else
                t.SetBody(o)
            End If
            t.AddHeaderTopRow({"Raw Resid.", "Deviance Resid.", "Pearson Resid.", "Laverage", "Std Deviance Resid.", "Std Pearson Resid.", "Cook Distance"})
            Return t.returnSelf()
        End Get
    End Property

    Protected pBoundaryReportV1 As Global.BESHStatNG.Core.Reporting.BoundaryInferenceV1

    ' This maps completed report uncertainty only. Estimation continues to use
    ' raw internal information and the original likelihood/objective fields.
    Protected Sub FinalizeNbInferenceV1()
        pBoundaryReportV1 = GetBoundaryInferenceV1()
        Dim status As String = pBoundaryReportV1.MeanStatus
        If status = "NOT_APPLICABLE" OrElse status = "NOT_FITTED" Then Return
        Dim boundary As Boolean = status <> "INTERIOR_MEAN_INFERENCE_CONDITIONAL_ON_MODEL"
        Dim alphaBoundary As Boolean = pBoundaryReportV1.AlphaStatus.StartsWith("POISSON_DISPERSION_BOUNDARY", StringComparison.Ordinal)
        If Not boundary AndAlso Not alphaBoundary Then Return
        If boundary Then
            For j As Integer = 0 To Me.results.Coeffs_est.Length - 1
                If pBoundaryReportV1.CoefficientSupported Is Nothing OrElse Not pBoundaryReportV1.CoefficientSupported(j) Then
                    Me.results.Coeffs_SEs(j) = Double.NaN
                    Me.results.Coeffs_SEsT(j) = Double.NaN
                End If
            Next
        End If
        Dim count As Integer = Me.results.ModelTableLabels.Length
        Dim labels(count) As String, values(count, 2) As Object
        Array.Copy(Me.results.ModelTableLabels, labels, count)
        For i As Integer = 0 To count - 1
            For j As Integer = 0 To 2 : values(i, j) = Me.results.ModelTableVals(i, j) : Next
        Next
        labels(count) = "NB inference status (v1)"
        values(count, 0) = status : values(count, 1) = pBoundaryReportV1.AlphaStatus
        values(count, 2) = "Unsupported uncertainty unavailable; supported tangent inference is asymptotic"
        Me.results.ModelTableLabels = labels : Me.results.ModelTableVals = values
    End Sub

    Private Function PublicCovarianceV1(raw As Double(,)) As Double(,)
        If pBoundaryReportV1 Is Nothing OrElse pBoundaryReportV1.MeanStatus = "NOT_APPLICABLE" OrElse pBoundaryReportV1.MeanStatus = "INTERIOR_MEAN_INFERENCE_CONDITIONAL_ON_MODEL" Then Return raw
        Dim mapped( Me.results.Coeffs_est.Length - 1, Me.results.Coeffs_est.Length - 1) As Double
        For i As Integer = 0 To mapped.GetLength(0) - 1
            For j As Integer = 0 To mapped.GetLength(1) - 1
                mapped(i, j) = If(pBoundaryReportV1.TangentCovariance IsNot Nothing AndAlso pBoundaryReportV1.CoefficientSupported(i) AndAlso pBoundaryReportV1.CoefficientSupported(j), If(pBoundaryReportV1.TangentCovariance Is Nothing, Double.NaN, pBoundaryReportV1.TangentCovariance(i, j)), Double.NaN)
            Next
        Next
        Return mapped
    End Function

    Public Overridable Function GetPriorWeightReportV1(meaning As Global.BESHStatNG.Core.Reporting.WeightMeaningV1) As Global.BESHStatNG.Core.Reporting.PriorWeightReportV1
        Return Global.BESHStatNG.Core.Reporting.PriorWeightReportV1.Create(Me, Me.pFamily, meaning, False)
    End Function

    Public Overridable Function GetBoundaryInferenceV1() As Global.BESHStatNG.Core.Reporting.BoundaryInferenceV1
        Return Global.BESHStatNG.Core.Reporting.BoundaryInferenceV1.Create(Me, Me.pFamily, False)
    End Function

    Public ReadOnly Property ObservedResponses() As Double()
        Get
            Return ReadObservedResponsesCore()
        End Get
    End Property

    Protected Overridable Function ReadObservedResponsesCore() As Double()
            Return Me.y
    End Function

    Public ReadOnly Property ObservationWeights() As Double()
        Get
            Return ReadObservationWeightsCore()
        End Get
    End Property

    Protected Overridable Function ReadObservationWeightsCore() As Double()
            Return Me.pWeights
    End Function

    ''' <summary>
    ''' Returns the (unscaled) covariance matrix of the coefficient estimates: <c>(Xᵀ W X)⁻¹</c>.
    ''' </summary>
    ''' <remarks>
    ''' The code constructs the weighted design matrix via <c>X_v(i,j) = sqrt(wᵢ) X(i,j)</c>
    ''' and computes:
    ''' <para><c>VarCovar = (Xᵀ W X)⁻¹</c></para>
    ''' where <c>W = diag(wᵢ)</c> uses the final IRLS weights stored in <c>pFinalWeights</c>.
    ''' <para>
    ''' If <c>pbVarCovarComputed</c> is False, this property triggers computation.
    ''' </para>
    ''' </remarks>
    Public ReadOnly Property VarCovar() As Double(,)
        Get
            Return ReadCovarianceCore()
        End Get
    End Property

    Protected Overridable Function ReadCovarianceCore() As Double(,)
            If UsesBinomialSeparation() AndAlso Not pbConverged Then Return Nothing
            If Me.pbVarCovarComputed Then Return PublicCovarianceV1(pVarCovar) Else Return PublicCovarianceV1(computeVarCovar())
    End Function

    ''' <summary>
    ''' Pearson dispersion estimate <c>φ</c> computed as <c>X² / (n − p)</c>.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' Here <c>X²</c> is the Pearson goodness-of-fit statistic:
    ''' <c>X² = Σ (yᵢ − μᵢ)² / Var(μᵢ)</c>,
    ''' and <c>n − p</c> is the residual degrees of freedom.
    ''' </para>
    ''' <para>
    ''' This property is primarily used when <see cref="ScaleSECoef"/> selects Pearson scaling for non-canonical families.
    ''' </para>
    ''' </remarks>
    Public ReadOnly Property DispestionParameterPhi() As Double
        Get
            Return Me.PearsonGOFchisq / Me.DFresid
        End Get
    End Property

    ''' <summary>
    ''' Residual degrees of freedom: <c>n − p</c>.
    ''' </summary>
    Public ReadOnly Property DFresid() As Integer
        Get
            Return ReadResidualDegreesCore()
        End Get
    End Property

    Protected Overridable Function ReadResidualDegreesCore() As Integer
            Return Me.n - Me.p
    End Function

    ''' <summary>
    ''' Pearson goodness-of-fit statistic <c>X²</c>.
    ''' </summary>
    ''' <remarks>
    ''' Computed as:
    ''' <para><c>X² = Σᵢ (yᵢ − μᵢ)² / Var(μᵢ)</c></para>
    ''' using the family variance function <c>Var(μ)</c>.
    ''' </remarks>
    Public ReadOnly Property PearsonGOFchisq() As Double
        Get
            Return If(HasNonunitPoissonPriors, Double.NaN, PearsonRowSum())
        End Get
    End Property

    Private Function PearsonRowSum() As Double
        Dim sum As Double = 0.0
        For i As Integer = 0 To Me.n - 1
            sum += If(probitRows Is Nothing, (y(i) - mu(i)) ^ 2 / pFamily.Variance(mu(i)),
                      probitRows(i).PearsonResidual(y(i)) ^ 2)
        Next
        Return sum
    End Function

    ''' <summary>
    ''' Upper-tail p-value for the Pearson goodness-of-fit statistic using a chi-square reference distribution.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' Uses <c>df = n − p</c> and returns:
    ''' </para>
    ''' <para><c>p = 1 − F_{χ²(df)}(X²)</c>.</para>
    ''' <para>
    ''' Returns <see cref="Double.NaN"/> if <c>df ≤ 0</c>.
    ''' </para>
    ''' </remarks>
    Public ReadOnly Property PearsonGOFpvalue() As Double
        Get
            If Me.DFresid <= 0 Then Return Double.NaN
            If UsesPoissonLogReporting Then Return PoissonTestProbability(Me.PearsonGOFchisq, Me.DFresid)
            Return 1.0 - Global.BESHStatNG.Core.distributions.ChiSquareCDF(Me.PearsonGOFchisq, Me.DFresid)
        End Get
    End Property

    ''' <summary>
    ''' Likelihood-ratio / deviance reduction statistic (G²) comparing the fitted model to the null model.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' Computed as:
    ''' <c>G² = (D_null − D_model) / ScaleSECoef</c>,
    ''' where <c>D</c> is deviance and <see cref="ScaleSECoef"/> applies scale correction when appropriate.
    ''' </para>
    ''' </remarks>
    Public ReadOnly Property DevianceG2chisq() As Double
        Get
            Return If(HasNonunitPoissonPriors, Double.NaN, (Me.pNullDeviance - Me.pFinalDeviance) / Me.ScaleSECoef)
        End Get
    End Property

    ''' <summary>
    ''' Degrees of freedom for the deviance reduction test (G²).
    ''' </summary>
    ''' <remarks>
    ''' If an intercept is included, the null model uses an intercept-only fit, and the df is <c>p − 1</c>.
    ''' Otherwise, df is <c>p</c>.
    ''' </remarks>
    Public ReadOnly Property DevianceG2df() As Integer
        Get
            If Me.pbIntercept Then
                Return Me.p - 1
            Else
                Return Me.p
            End If
        End Get
    End Property

    ''' <summary>
    ''' Upper-tail p-value for the deviance reduction test statistic (G²) using a chi-square reference distribution.
    ''' </summary>
    ''' <remarks>
    ''' Returns <c>1 − F_{χ²(df)}(G²)</c>, with <c>df</c> from <see cref="DevianceG2df"/>.
    ''' </remarks>
    Public ReadOnly Property DevianceG2pvalue() As Double
        Get
            Dim df As Integer = Me.DevianceG2df
            If df <= 0 Then Return Double.NaN
            If UsesPoissonLogReporting Then Return PoissonTestProbability(Me.DevianceG2chisq, df)
            Return 1.0 - Global.BESHStatNG.Core.distributions.ChiSquareCDF(Me.DevianceG2chisq, df)
        End Get
    End Property

    ''' <summary>
    ''' Deviance goodness-of-fit statistic: <c>D_model / ScaleSECoef</c>.
    ''' </summary>
    ''' <remarks>
    ''' Often compared to <c>χ²(n − p)</c> as an approximate GOF check.
    ''' </remarks>
    Public ReadOnly Property DevianceGOFchisq() As Double
        Get 'deviance goodnes of fit
            Return If(HasNonunitPoissonPriors, Double.NaN, Me.pFinalDeviance / Me.ScaleSECoef)
        End Get
    End Property

    ''' <summary>
    ''' Upper-tail p-value for the deviance goodness-of-fit statistic using a chi-square reference distribution.
    ''' </summary>
    ''' <remarks>
    ''' Returns <c>1 − F_{χ²(n−p)}(D_model/ScaleSECoef)</c>. Returns NaN if <c>n − p ≤ 0</c>.
    ''' </remarks>
    Public ReadOnly Property DevianceGOFpvalue() As Double
        Get
            If Me.DFresid <= 0 Then Return Double.NaN
            If UsesPoissonLogReporting Then Return PoissonTestProbability(Me.DevianceGOFchisq, Me.DFresid)
            Return 1.0 - Global.BESHStatNG.Core.distributions.ChiSquareCDF(Me.DevianceGOFchisq, Me.DFresid)
        End Get
    End Property

    ''' <summary>
    ''' Scaled log-likelihood of the fitted model: <c>loglike(y, μ, scale)</c>.
    ''' </summary>
    ''' <remarks>
    ''' This calls <c>pFamily.loglike(y, μ, ScaleSECoef)</c>.
    ''' Depending on the family implementation, <c>scale</c> may affect the likelihood (e.g., Gaussian).
    ''' </remarks>
    Public ReadOnly Property LogLikelihood() As Double
        Get
            Return If(HasNonunitPoissonPriors OrElse CountLikelihoodUnavailable(), Double.NaN, ReadLogLikelihoodCore())
        End Get
    End Property

    Protected Overridable Function ReadLogLikelihoodCore() As Double
            If UsesBinomialSeparation() AndAlso Not pbConverged Then Return Double.NaN
            If UsesStableProbit() Then Return ProbitLogLikelihood(probitRows)
            If pFamily.GetType() Is GetType(Binomial) AndAlso pLink.GetType() Is GetType(Logit) Then Return LogitRowLogLikelihood()
            Return pFamily.loglike(Me.y, Me.mu, Me.ScaleSECoef)
    End Function

    ''' <summary>
    ''' Unscaled log-likelihood of the fitted model: <c>loglike(y, μ, 1)</c>.
    ''' </summary>
    ''' <remarks>
    ''' This is the log-likelihood used by AIC/BIC/AICc properties in this code.
    ''' </remarks>
    Public ReadOnly Property LogLikelihoodUnscaled() As Double
        Get
            Return If(HasNonunitPoissonPriors OrElse CountLikelihoodUnavailable(), Double.NaN, ReadUnscaledLogLikelihoodCore())
        End Get
    End Property

    Protected Overridable Function ReadUnscaledLogLikelihoodCore() As Double
            If UsesBinomialSeparation() AndAlso Not pbConverged Then Return Double.NaN
            If UsesStableProbit() Then Return ProbitLogLikelihood(probitRows)
            If pFamily.GetType() Is GetType(Binomial) AndAlso pLink.GetType() Is GetType(Logit) Then Return LogitRowLogLikelihood()
            Return pFamily.loglike(Me.y, Me.mu, 1.0)
    End Function

    Private Function LogitRowLogLikelihood() As Double
        If pLin_pred Is Nothing OrElse y Is Nothing Then Return Double.NaN
        Dim likelihood = 0.0R
        For row As Integer = 0 To n - 1
            Dim eta = pLin_pred(row, 0)
            If Not NumericGuards.IsFinite(eta) Then Return Double.NaN
            Dim normalizer = distributions.LogOnePlus(Math.Exp(-Math.Abs(eta)))
            likelihood -= normalizer + If(eta >= 0.0R, (1.0R - y(row)) * eta, -y(row) * eta)
        Next
        Return likelihood
    End Function

    ''' <summary>
    ''' Akaike Information Criterion (AIC) using the unscaled log-likelihood.
    ''' </summary>
    ''' <remarks>
    ''' Computed as <c>AIC = −2·LL + 2p</c>, where <c>LL</c> is <see cref="LogLikelihoodUnscaled"/>.
    ''' </remarks>
    Public Overridable ReadOnly Property AIC() As Double
        Get
            Return -2.0 * Me.LogLikelihoodUnscaled + 2.0 * Me.p
        End Get
    End Property

    ''' <summary>
    ''' Bayesian Information Criterion (BIC) using the unscaled log-likelihood.
    ''' </summary>
    ''' <remarks>
    ''' Computed as <c>BIC = −2·LL + log(n)·p</c>, where <c>LL</c> is <see cref="LogLikelihoodUnscaled"/>.
    ''' </remarks>
    Public Overridable ReadOnly Property BIC() As Double
        Get
            Return -2.0 * Me.LogLikelihoodUnscaled + Math.Log(Me.n) * Me.p
        End Get
    End Property

    ''' <summary>
    ''' Small-sample corrected AIC (AICc) using the unscaled log-likelihood.
    ''' </summary>
    ''' <remarks>
    ''' Computed here as:
    ''' <para><c>AICc = −2·LL + 2·p·n / ( (n−p) − 1 )</c></para>
    ''' Returns NaN if the denominator is non-positive.
    ''' </remarks>
    Public Overridable ReadOnly Property AICc() As Double
        Get
            Dim denom As Double = Me.DFresid - 1.0
            If denom <= 0.0 Then Return Double.NaN
            Return -2.0 * Me.LogLikelihoodUnscaled + (2.0 * Me.p * Me.n / denom)
        End Get
    End Property

    ''' <summary>
    ''' Pseudo R² based on the deviance ratio: <c>1 − D_model / D_null</c>.
    ''' </summary>
    ''' <remarks>
    ''' This is the quantity returned by the code (and labeled in output as pseudo R²).
    ''' It is deviance-based:
    ''' <para><c>R²_pseudo = 1 − D(β̂) / D_null</c>.</para>
    ''' If <c>D_null</c> is non-positive or not finite, returns 0.
    ''' </remarks>
    Public ReadOnly Property PseudoR2() As Double
        Get
            If HasNonunitPoissonPriors Then Return Double.NaN
            If Me.pNullDeviance <= 0.0 OrElse Double.IsNaN(Me.pNullDeviance) OrElse Double.IsInfinity(Me.pNullDeviance) Then
                Return 0.0
            End If
            Return 1.0 - Me.pFinalDeviance / Me.pNullDeviance
        End Get
    End Property

    ''' <summary>
    ''' Reporting scale used for deviance-based statistics. Coefficient standard errors use prior-weight dispersion separately.
    ''' </summary>
    ''' <remarks>
    ''' Returns:
    ''' <list type="bullet">
    ''' <item><description><c>1</c> for Binomial, Poisson, Negative Binomial.</description></item>
    ''' <item><description>If <c>pScaleEstimation="Pearson chisq"</c>: <see cref="DispestionParameterPhi"/>.</description></item>
    ''' <item><description>If <c>pScaleEstimation="Deviance"</c>: <c>D_model/(n−p)</c>.</description></item>
    ''' </list>
    ''' </remarks>
    Public ReadOnly Property ScaleSECoef() As Double
        Get
            If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Or TypeOf pFamily Is Global.BESHStatNG.Core.regression.Poisson Or TypeOf pFamily Is Global.BESHStatNG.Core.regression.NegativeBinomial Then
                Return 1.0
            Else
                If pScaleEstimation = "Pearson chisq" Then
                    Return DispestionParameterPhi
                ElseIf pScaleEstimation = "Deviance" Then
                    Return pFinalDeviance / (Me.DFresid)
                ElseIf pScaleEstimation = "Maximum Likelihood" Then
                    CoreServices.Errors.LogAndThrow(New NotImplementedException("Scale coeficient using Maximum likelihood method is not implemented yet."))
                    Return Nothing
                Else
                    Return 1.0
                End If
            End If
        End Get
    End Property

    ''' <summary>
    ''' Returns fitted means <c>μ</c> for each observation.
    ''' </summary>
    ''' <remarks>
    ''' Ordering matches the input rows passed to <see cref="data"/>.
    ''' </remarks>
    Public ReadOnly Property PredictedResponses() As Double()
        Get
            Return ReadPredictedResponsesCore()
        End Get
    End Property

    Protected Overridable Function ReadPredictedResponsesCore() As Double()
            If Me.results IsNot Nothing AndAlso Not Me.HasReportData Then Return Nothing
            Return Me.mu
    End Function

    ''' <summary>
    ''' Returns the design matrix <c>X</c> used in fitting (including intercept column if selected).
    ''' </summary>
    Public ReadOnly Property Xdata() As Double(,)
        Get
            Return ReadDesignCore()
        End Get
    End Property

    Protected Overridable Function ReadDesignCore() As Double(,)
            Return Me.x
    End Function

    ''' <summary>
    ''' Returns the fitted linear predictor <c>η</c> for each observation (including the offset).
    ''' </summary>
    ''' <remarks>
    ''' <para><c>η = Xβ + offset</c></para>
    ''' Ordering matches the input rows passed to <see cref="data"/>.
    ''' </remarks>
    Public ReadOnly Property LinPred() As Double()
        Get
            Return ReadLinearPredictorCore()
        End Get
    End Property

    Protected Overridable Function ReadLinearPredictorCore() As Double()
            Return Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Me.pLin_pred, 0)
    End Function

    ''' <summary>
    ''' Indicates whether the IRLS algorithm met the convergence criterion.
    ''' </summary>
    ''' <remarks>
    ''' Convergence is based on the absolute deviance change falling below <c>pEps</c>.
    ''' </remarks>
    Public ReadOnly Property Converged() As Boolean
        Get
            Return ReadConvergedCore()
        End Get
    End Property

    Protected Overridable Function ReadConvergedCore() As Boolean
            Return Me.pbConverged
    End Function

    ''' <summary>
    ''' Supplies the observation-level dataset and optional offset/weights to the model.
    ''' </summary>
    ''' <param name="x">
    ''' Rectangular array where column 0 is the response <c>y</c> and remaining columns are predictors.
    ''' The intercept column is handled in <see cref="Fit"/> intercept argument.
    ''' </param>
    ''' <param name="RowNums">
    ''' Optional mapping back to original row indices; if omitted, uses <c>0..n−1</c>.
    ''' </param>
    ''' <param name="Offset">
    ''' Optional offset vector <c>o</c> added to the linear predictor:
    ''' <c>η = Xβ + o</c>. If omitted, a zero vector is used.
    ''' </param>
    ''' <param name="Weights">
    ''' Optional nonnegative weights <c>wBase</c>. If omitted, a vector of ones is used.
    ''' These weights enter IRLS as the multiplicative factor in the working weights:
    ''' <c>wᵢ = wBaseᵢ / ( (dη/dμ)² · Var(μᵢ) )</c>.
    ''' </param>
    ''' <remarks>
    ''' Offsets are treated as “present” (<c>pbOffset=True</c>) only if at least one offset element is nonzero.
    ''' </remarks>
    Public Sub data(x(,) As Double,
         Optional RowNums() As Integer = Nothing,
         Optional Offset() As Double = Nothing,
         Optional Weights() As Double = Nothing)
        SetDataCore(x, RowNums, Offset, Weights)
    End Sub

    Protected Overridable Sub SetDataCore(x(,) As Double, Optional RowNums() As Integer = Nothing, Optional Offset() As Double = Nothing, Optional Weights() As Double = Nothing)

        pData = x
        CoreServices.Logger.Trace($"GLM.data start. rows={x.GetLength(0)}; cols={x.GetLength(1)}; rowNumsProvided={RowNums IsNot Nothing}; offsetProvided={Offset IsNot Nothing}; weightsProvided={Weights IsNot Nothing}")

        ' Offsets are additive in eta (as used throughout GLM.Fit).
        ' Passing an all-zero offset should behave exactly like having no offset.
        pbOffset = False
        If Offset Is Nothing Then
            pOffset = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.ConstantVector(pData.GetUpperBound(0), 0.0)   ' length = n (rows)
        Else
            pOffset = Offset
            For i As Integer = 0 To Offset.GetUpperBound(0)
                If Offset(i) <> 0.0 Then
                    pbOffset = True
                    Exit For
                End If
            Next
        End If

        pbWeigts = (Weights IsNot Nothing)
        If Weights Is Nothing Then
            pWeights = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.ConstantVector(pData.GetUpperBound(0), 1.0)     ' length = n (rows)
        Else
            pWeights = Weights
        End If

        If RowNums Is Nothing Then
            ReDim pRowNums(x.GetUpperBound(0))
            For i As Integer = 0 To x.GetUpperBound(0)
                pRowNums(i) = i
            Next
        Else
            pRowNums = RowNums
        End If

        CoreServices.Logger.Trace($"GLM.data completed. pbOffset={pbOffset}; pbWeights={pbWeigts}; n={pData.GetLength(0)}")
    End Sub

    ''' <summary>
    ''' Sets general fitting controls (alpha, iteration limit, and convergence tolerance).
    ''' </summary>
    ''' <param name="dAlpha">Significance level used for intervals and p-values in output formatting.</param>
    ''' <param name="lMaxiter">Maximum IRLS iterations.</param>
    ''' <param name="dEps">Convergence tolerance for deviance change.</param>
    Public Sub settingInputs(dAlpha As Double, lMaxiter As Integer, dEps As Double)
        SetFitControlsCore(dAlpha, lMaxiter, dEps)
    End Sub

    Protected Overridable Sub SetFitControlsCore(dAlpha As Double, lMaxiter As Integer, dEps As Double)
        pAlpha = dAlpha
        pMaxiter = lMaxiter
        pEps = dEps
    End Sub

    ''' <summary>
    ''' Stores variable names used in reporting (tables/headers).
    ''' </summary>
    ''' <param name="names">
    ''' Names aligned to the data columns: index 0 is the response name; subsequent names are predictor names.
    ''' </param>
    ''' <remarks>
    ''' These labels do not affect estimation; they are used by <see cref="wrapResults"/> and by <c>LMresult</c>.
    ''' </remarks>
    Public Sub setVarNames(names() As String)
        SetVariableNamesCore(names)
    End Sub

    Protected Overridable Sub SetVariableNamesCore(names() As String)
        Me.pVarNames = names
    End Sub

    ''' <summary>
    ''' Produces a list of formatted result tables (coefficients, model info, diagnostics, iteration history, etc.).
    ''' </summary>
    ''' <param name="strOffsetVar">Optional offset variable name to include as a footnote.</param>
    ''' <param name="strWeightsVar">Optional weights variable name to include as a footnote.</param>
    ''' <returns>A list of <c>ResultTable</c> objects suitable for UI/report rendering.</returns>
    ''' <remarks>
    ''' Typically includes:
    ''' <list type="bullet">
    ''' <item><description>Coefficient table with z/t statistics and p-values.</description></item>
    ''' <item><description>Model summary table (family/link, deviance, GOF tests, AIC/AICc/BIC, etc.).</description></item>
    ''' <item><description>Hosmer–Lemeshow table for Binomial (if enabled).</description></item>
    ''' <item><description>Iteration trace (if <see cref="bIterationDetails"/> True).</description></item>
    ''' <item><description>Covariance matrix table (if <see cref="bReturnCov"/> True).</description></item>
    ''' </list>
    ''' </remarks>
    ''' <summary>Availability of completed Core inference/diagnostic payloads, independent of
    ''' optimizer convergence. An early failed fit must not fabricate coefficient/HL output.</summary>
    Public ReadOnly Property HasReportData As Boolean
        Get
            If boundedBinomialInferenceUnavailable Then Return False
            Return Me.results IsNot Nothing AndAlso Me.results.Coeffs_est IsNot Nothing AndAlso
                Me.results.ModelTableLabels IsNot Nothing AndAlso Me.results.ModelTableVals IsNot Nothing
        End Get
    End Property

    Public Function wrapResults(Optional strOffsetVar As String = "",
                                Optional strWeightsVar As String = "") As List(Of ResultTable)
        Dim out As New List(Of ResultTable)
        Dim t = New ResultTable

        If Not Me.HasReportData Then
            t.AddTitle("GLM results unavailable")
            t.SetBody(New Object(,) {{"Status", "Fit did not produce the required inference and diagnostic payloads."},
                                    {"Details", Me.strError}})
            If Me.bHosmerLemeshow AndAlso TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then t.AddFootnote("Hosmer-Lemeshow test unavailable; no statistic or p-value was produced.")
            out.Add(t)
            Return out
        End If

        'coefficients, SE table
        t = Me.results.CoeffsZ_toPrint()
        t.AddPvalueToFormat(4)
        If strOffsetVar IsNot Nothing Then t.AddFootnote($"Offset Variable: {strOffsetVar}")
        If strWeightsVar IsNot Nothing Then t.AddFootnote($"Weights Variable: {strWeightsVar}")
        If Me.startParams IsNot Nothing Then t.AddFootnote($"Starting values: {ArrayToString(Me.startParams)}")
        If Me.bSeparation Then
            t.AddFootnote("Complete separation of data points. Maximum likelihood estimates may not exist.")
        ElseIf Me.bQuasiSeparation Then
            t.AddFootnote("Quasi-separation of the iterative algorithm. Results may be misleading.")
        End If
        t.AddFootnote($"Computational time: {Me.CompTime} seconds.")
        out.Add(t)

        'Model Info
        t = Me.results.getModelDiagnasticTable_toPrint()
        If HasNonunitPoissonPriors Then t.AddFootnote(PoissonPriorWarning)
        If UsesPoissonLogReporting AndAlso poissonProjectionInvalid Then t.AddFootnote("The covariance-based leverage failed projection checks. Dependent influence is unavailable.")
        If UsesPoissonLogReporting AndAlso poissonUnresolvedComplement Then t.AddFootnote("Standardized residuals and Cook distances are unavailable where the leverage complement is zero or numerically unresolved.")
        out.Add(t)

        If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
            t = New ResultTable
            t.SetBody({{Me.pSuccess}, {Me.pFail}})
            t.AddHeaderLeftRow({"Cases where Y>0", "Cases where Y=0"})
            out.Add(t)

            ' Exponentiation has an odds-ratio interpretation for the logit link.
            Dim nSlopes As Integer = Me.p - If(Me.pbIntercept, 1, 0)
            If nSlopes > 0 Then
                If TypeOf pLink Is Global.BESHStatNG.Core.regression.Logit Then
                    out.Add(Me.results.OR_toPrint)
                Else
                    t = New ResultTable
                    t.SetBody(Me.results.ParameterOdds)
                    Dim ciLabel As String = $"{100.0 * (1.0 - Me.results.alpha):0.##}%"
                    t.AddHeaderTopRow({"exp(coefficient)", "Wald Chi2", "P-value", ciLabel & " CI Lower", ciLabel & " CI Upper"})
                    t.AddHeaderLeftRow(Me.results.varNames)
                    t.AddFootnote("For the " & Me.pLink.ToString() & " link, exp(coefficient) is not an odds ratio; interpret coefficients on the link scale.")
                    out.Add(t)
                End If
            End If

            If bHosmerLemeshow AndAlso Me.pHosmerLemeshowTab IsNot Nothing AndAlso Me.pHosmerLemeshowTest IsNot Nothing Then
                'Hosmer Lemeshow Test
                t = New ResultTable
                t.SetBody(Me.pHosmerLemeshowTab)
                t.AddHeaderTopRow({"Group", "Cut Point", "Resp.>0 Obs", "Resp.>0 Exp", "Resp.= 0 Obs", "Resp.= 0 Exp", "Total"})
                t.AddTitle("Contingency table for Hosmer and Lemeshow test")
                t.AddFootnote($"Chi2={Me.pHosmerLemeshowTest.TestStatistics1}, DF={Me.pHosmerLemeshowTest.DF1}, P-value={Me.pHosmerLemeshowTest.Pvalue}")
                out.Add(t)
            ElseIf bHosmerLemeshow Then
                out(0).AddFootnote("Hosmer-Lemeshow test unavailable; no statistic or p-value was produced.")
            End If
        End If

        'iteration info
        If Me.bIterationDetails Then
            t = New ResultTable
            t.SetBody(Me.pItInfo)
            Dim selectedNbProfile As Boolean = TypeOf Me Is GLM_NB AndAlso
                Me.pItInfo.GetLength(0) = Me.p + 3 AndAlso Me.pItInfo.GetLength(1) = 1
            Dim ItLabels(Me.pItInfo.GetLength(1) - 1) As String
            For i = 0 To ItLabels.Length - 1
                ItLabels(i) = If(selectedNbProfile, "Selected profile", $"Iteration {i + 1}")
            Next
            t.AddHeaderTopRow(ItLabels)
            Dim coefficientLabels(Me.p - 1) As String
            For i = 0 To Me.p - 1
                Dim nameIndex As Integer = i - If(Me.pbIntercept, 1, 0)
                coefficientLabels(i) = If(Me.pbIntercept AndAlso i = 0, "Intercept",
                    If(Me.results.varNames IsNot Nothing AndAlso nameIndex >= 0 AndAlso nameIndex < Me.results.varNames.Length,
                        Me.results.varNames(Math.Max(0, nameIndex)), "Coefficient " & (i + 1).ToString(Globalization.CultureInfo.InvariantCulture)))
            Next
            Dim vars = ConcatArrays(coefficientLabels, If(selectedNbProfile,
                New String() {"Dispersion alpha", "Unweighted log likelihood at selected profile", "Maximum normalized joint score"},
                New String() {"Unweighted deviance", "Absolute objective deviance change"}))
            t.AddHeaderLeftRow(vars)
            out.Add(t)
        End If

        'Return covariance
        If Me.bReturnCov Then
            t = New ResultTable
            t.SetBody(Me.VarCovar)
            Dim vars = If(Me.pVarNames Is Nothing, Array.Empty(Of String)(), DirectCast(Me.pVarNames.Clone(), String()))
            Dim h(Math.Max(1, vars.Length) - 1) As String
            h(0) = "Covariance matrix of parameters"
            t.AddHeaderTopRow(h)
            If Me.pbIntercept AndAlso vars.Length > 0 Then vars(0) = "Intercept"
            t.AddHeaderTopRow(vars)
            t.AddHeaderLeftRow(vars)
            If vars.Length <> Me.pData.GetLength(1) Then t.AddFootnote("Covariance parameter labels unavailable or incomplete.")
            out.Add(t)
        End If

        Return out
    End Function

    Private Shared Function ConcatArrays(Of T)(first() As T, second() As T) As T()
        If first Is Nothing Then Throw New ArgumentNullException(NameOf(first))
        If second Is Nothing Then Throw New ArgumentNullException(NameOf(second))

        Dim output(first.Length + second.Length - 1) As T
        Array.Copy(first, 0, output, 0, first.Length)
        Array.Copy(second, 0, output, first.Length, second.Length)
        Return output
    End Function

    Private Shared Function ArrayToString(Of T)(values() As T) As String
        If values Is Nothing Then Return "[]"

        Dim builder As New System.Text.StringBuilder("[")
        For i As Integer = 0 To values.Length - 1
            If i > 0 Then builder.Append(", ")
            Dim boxed As Object = values(i)
            If boxed IsNot Nothing Then builder.Append(boxed.ToString())
        Next
        builder.Append("]")
        Return builder.ToString()
    End Function

    Private Shared Function ArrayToString(Of T)(values(,) As T) As String
        If values Is Nothing Then Return "[]"

        Dim builder As New System.Text.StringBuilder("[")
        For i As Integer = 0 To values.GetLength(0) - 1
            builder.Append("[")
            For j As Integer = 0 To values.GetLength(1) - 1
                If j > 0 Then builder.Append(", ")
                Dim boxed As Object = values(i, j)
                If boxed Is Nothing Then
                    builder.Append("<nothing>")
                Else
                    builder.Append(boxed.ToString())
                End If
            Next
            builder.Append("]")
            If i < values.GetLength(0) - 1 Then builder.Append("; ")
        Next
        builder.Append("]")
        Return builder.ToString()
    End Function

    Shared Function SafePredictorNames(names() As String) As String()
        If names Is Nothing OrElse names.Length <= 1 Then
            Return New String() {} ' no predictors; intercept only model
        End If
        Return Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Slice(names, 1)
    End Function

    ' Restore the fresh-instance derived state at the existing admitted-fit boundary.
    ' Request data, row IDs, weights, offsets, names, starts, controls and ridge/scale
    ' selections remain caller-owned inputs. HasReportData defines fit availability;
    ' raw unavailable getters retain their existing fresh-instance behavior.
    Private boundedBinomialInferenceUnavailable As Boolean
    Private probitRows() As Global.BESHStatNG.Core.regression.ProbitObservation

    Private Function UsesStableProbit() As Boolean
        Return WlsRidgePenalty <= 0.0R AndAlso pFamily.GetType() Is GetType(Global.BESHStatNG.Core.regression.Binomial) AndAlso
               pLink.GetType() Is GetType(Global.BESHStatNG.Core.regression.Probit)
    End Function

    Private Function UsesBinomialSeparation() As Boolean
        Return WlsRidgePenalty <= 0.0R AndAlso pFamily.GetType() Is GetType(Global.BESHStatNG.Core.regression.Binomial) AndAlso
               (pLink.GetType() Is GetType(Global.BESHStatNG.Core.regression.Logit) OrElse UsesStableProbit())
    End Function

    Private Sub ResetFitOutputs()
        probitRows = Nothing
        pbConverged = False
        boundedBinomialInferenceUnavailable = False
        bSeparation = False
        bQuasiSeparation = False
        Me.results = New LMresult
        Me.pBoundaryReportV1 = Nothing
        poissonProjectionInvalid = False
        poissonUnresolvedComplement = False
        countFitStatus = LogCountFitStatus.NotApplicable
        Me.pbVarCovarComputed = False
        Me.pVarCovar = Nothing
        Me.y = Nothing
        Me.x = Nothing
        Me.mu = Nothing
        Me.pLin_pred = Nothing
        Me.pFinalWeights = Nothing
        Me.pRaw_res = Nothing
        Me.pPearsChisq_res = Nothing
        Me.pDeviance_res = Nothing
        Me.pStPearsChisq_res = Nothing
        Me.pStDeviance_res = Nothing
        Me.pLeverage = Nothing
        Me.pCookDistance = Nothing
        Me.pItInfo = Nothing
        Me.pOdds = Nothing
        Me.pSuccess = 0
        Me.pFail = 0
        Me.pIRLSiterations = 0
        Me.pNullDeviance = 0.0R
        Me.pFinalDeviance = 0.0R
        Me.pNullLogLikelihood = 0.0R
        Me.pLastIterLLchange = 0.0R
        Me.CompTime = 0.0R
        Me.strError = Nothing
    End Sub

    ''' <summary>
    ''' Fits the GLM by IRLS and populates <see cref="results"/> and diagnostic properties.
    ''' </summary>
    ''' <param name="intercept">
    ''' 1 to include an intercept term; 0 to fit without an intercept.
    ''' </param>
    ''' <param name="bStartParams">
    ''' If <c>True</c>, uses <see cref="startParams"/> as initial <c>β</c>. Otherwise uses family-specific starting means.
    ''' </param>
    ''' <param name="progress">Optional host-neutral progress reporter.</param>
    ''' <remarks>
    ''' <para>
    ''' The null deviance is computed “R-compatibly”:
    ''' </para>
    ''' <list type="bullet">
    ''' <item><description>If intercept is included, fits an intercept-only model by IRLS using the same offset and uses its deviance.</description></item>
    ''' <item><description>If no intercept, uses <c>η = offset</c> and computes deviance directly.</description></item>
    ''' </list>
    ''' <para>
    ''' For Binomial models, the implementation applies numerical safeguards:
    ''' </para>
    ''' <list type="bullet">
    ''' <item><description>Clamps <c>η</c> to avoid overflow in inverse link evaluation.</description></item>
    ''' <item><description>Keeps <c>μ</c> away from 0 and 1 to prevent exploding weights.</description></item>
    ''' <item><description>Uses step-halving when <c>μ</c> leaves the valid domain or when deviance increases.</description></item>
    ''' </list>
    ''' <para>
    ''' When <see cref="bComputeResiduals"/> is True, calls the internal residual routine to compute the table returned by
    ''' <see cref="AllResiduals"/>. When <see cref="bHosmerLemeshow"/> is True and the family is Binomial, computes the
    ''' Hosmer–Lemeshow test table and p-value.
    ''' </para>
    ''' </remarks>
    Public Overridable Sub Fit(intercept As Integer,
                               Optional bStartParams As Boolean = False,
                               Optional progress As IProgressReporter = Nothing)
        FitCore(intercept, bStartParams, progress, evaluationOnly:=False)
    End Sub

    Public Function FitForEvaluation(includeIntercept As Boolean) As RegressionFitEvaluation
        If Me.GetType() IsNot GetType(GLM) Then Throw New InvalidOperationException("Use the estimator-specific evaluation for derived GLMs.")
        Estimate(If(includeIntercept, 1, 0))
        Return GetFitEvaluation()
    End Function

    Friend Sub Estimate(intercept As Integer, Optional useStarts As Boolean = False)
        FitCore(intercept, useStarts, Nothing, evaluationOnly:=True)
    End Sub

    Public Function GetFitEvaluation() As RegressionFitEvaluation
        If Not pbConverged OrElse bSeparation OrElse bQuasiSeparation Then
            Return UnavailableEvaluation(If(String.IsNullOrWhiteSpace(strError), "The GLM did not converge.", strError.Trim()))
        End If
        If WlsRidgePenalty <> 0.0R Then Return UnavailableEvaluation("Regularized fits cannot be scored.")
        If TypeOf pFamily Is Gaussian Then
            If pWeights.Any(Function(value) value <= 0.0R OrElse Not NumericGuards.IsFinite(value)) Then
                Return UnavailableEvaluation("Gaussian precision weights must be positive and finite.")
            End If
        ElseIf pWeights.Any(Function(value) value <> 1.0R) Then
            Return UnavailableEvaluation("Prior weights have no qualified likelihood interpretation for this family.")
        End If
        Dim direction As Double() = Nothing, scaledScore As Double
        If Not TryQualifiedInformationSolve(BuildWeightedCrossProduct(x, pFinalWeights), New Double(p - 1) {}, direction, scaledScore) Then
            Return UnavailableEvaluation("The fitted information matrix is rank deficient or unresolved.")
        End If
        If TypeOf pFamily Is Gaussian Then
            Dim maxWeight = pWeights.Max()
            Dim responseScale = Math.Max(1.0R, y.Max(Function(value) Math.Abs(value)))
            Dim rootSum = 0.0R
            For row As Integer = 0 To n - 1
                Dim difference = y(row) - mu(row)
                Dim scaled = If(NumericGuards.IsFinite(difference), difference / responseScale, y(row) / responseScale - mu(row) / responseScale)
                Dim residual = Math.Sqrt(pWeights(row)) / Math.Sqrt(maxWeight) * scaled
                rootSum = RegressionFitEvaluation.Hypot(rootSum, residual)
            Next
            Return RegressionFitEvaluation.Gaussian(n, p, 2.0R * (Math.Log(rootSum) + Math.Log(responseScale)),
                Double.NaN, Math.Log(maxWeight), pWeights)
        End If
        If TypeOf pFamily Is Binomial AndAlso Not UsesStableProbit() AndAlso
            mu.Any(Function(value) value <= 0.00000001R OrElse value >= 0.99999999R) Then
            Return UnavailableEvaluation("Binomial boundary or clipped fitted means prevent a qualified likelihood.")
        End If
        If (TypeOf pFamily Is Poisson OrElse TypeOf pFamily Is NegativeBinomial) AndAlso
            Enumerable.Range(0, n).Any(Function(row) y(row) <> Math.Truncate(y(row)) OrElse mu(row) <= 0.0R) Then
            Return UnavailableEvaluation("Count likelihood requires integer responses and positive fitted means.")
        End If
        If TypeOf pFamily Is Gamma Then
            Dim profiled = GammaProfileLikelihood.Evaluate(y, mu)
            If Not NumericGuards.IsFinite(profiled) Then Return UnavailableEvaluation("The fitted Gamma shape is undefined or the means are outside the positive domain.")
            Return New RegressionFitEvaluation(n, p, p + 1, profiled)
        End If
        Dim likelihood = LogLikelihoodUnscaled
        If Not NumericGuards.IsFinite(likelihood) Then Return UnavailableEvaluation("The fitted likelihood is unavailable.")
        Return New RegressionFitEvaluation(n, p, p, likelihood)
    End Function

    Private Function UnavailableEvaluation(reason As String) As RegressionFitEvaluation
        Return New RegressionFitEvaluation(n, 0, 0, Double.NaN, failure:=reason)
    End Function

    Private Sub FitCore(intercept As Integer, bStartParams As Boolean, progress As IProgressReporter, evaluationOnly As Boolean)
        CoreServices.Logger.Debug($"GLM.Fit start. family={pFamily.GetType().Name}; link={pLink.GetType().Name}; intercept={intercept}; startParams={bStartParams}; maxIter={pMaxiter}; eps={pEps}; dataShape={pData.GetLength(0)}x{pData.GetLength(1)}; offset={pbOffset}; weights={pbWeigts}; wlsRidge={Me.WlsRidgePenalty}; ridgeExcludeIntercept={Me.WlsRidgeExcludeIntercept}")
        'Intercept = 1 if Yes; 0 if No
        Dim j As Integer, pi1 As Integer, dev As Double, params(,) As Double, hold As Double, y_mean As Double
        Dim ii As Integer, weights() As Double, old_params() As Double, wlsendog() As Double
        Dim StdErr() As Double
        Const LL As Double = 0.00000001, UL As Double = 0.99999999
        ' Only these Binomial links naturally produce mu in (0,1).
        ' For Binomial+Log and Binomial+Identity we MUST NOT clamp; we must step-half back in-bounds instead.
        Dim boundedBinomialLink As Boolean = (TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial) AndAlso (TypeOf pLink Is Global.BESHStatNG.Core.regression.Logit OrElse TypeOf pLink Is Global.BESHStatNG.Core.regression.Probit)
        Dim power2Mode As Boolean = IsBuiltInPower2Fit()
        Dim requireStationarity As Boolean = UsesQualifiedIrlsConvergence()

        Dim stopwatch As Stopwatch = Stopwatch.StartNew()
        Me.ResetFitOutputs()
        If TypeOf pFamily Is NegativeBinomial AndAlso
            (Not NumericGuards.IsFinite(pFamily.pdAlpha) OrElse pFamily.pdAlpha <= 0.0R) Then
            Throw New ArgumentException("Fixed negative binomial dispersion must be positive and finite.")
        End If
        If TypeOf pLink Is Power Then
            Dim exponent = DirectCast(pLink, Power).pwr
            If Not NumericGuards.IsFinite(exponent) OrElse exponent = 0.0R Then
                Throw New ArgumentException("The Power link requires a finite nonzero exponent. Use Log for a logarithmic link.")
            End If
        End If
        If pOffset.Length <> pData.GetLength(0) OrElse pOffset.Any(Function(value) Not NumericGuards.IsFinite(value)) Then
            Throw New ArgumentException("GLM offsets must be finite and aligned with observations.")
        End If
        If pWeights.Length <> pData.GetLength(0) OrElse pWeights.Any(Function(value) Not NumericGuards.IsFinite(value) OrElse value < 0.0R) OrElse
            Not pWeights.Any(Function(value) value > 0.0R) Then
            Throw New ArgumentException("GLM weights must be finite, nonnegative, aligned with observations and positive on at least one row.")
        End If

        ' Preserve the existing Binomial-specific unavailable-report defaults.
        If TypeOf Me.pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
            Me.pHosmerLemeshowTab = Nothing
            Me.pHosmerLemeshowTest = New TestResult
            Me.bSeparation = False : Me.bQuasiSeparation = False
            Me.strError = String.Empty
        End If

        'Set defaults
        pbConverged = False
        Me.pbIntercept = If(intercept = 1, True, False)

        'Set variable number constants
        pi1 = pData.GetLength(1)  'Columns of predictor variables and responses
        Me.p = pi1 - 1 + intercept '# of variables initially in the model.
        Me.n = pData.GetLength(0)     '# of observations

        If Me.p <= 0 Then
            CoreServices.Errors.LogAndThrow(New ArgumentException("Model has no parameters (no intercept and no predictors)."))
            Me.strError += " Model has no parameters (no intercept and no predictors)."
            Exit Sub
        End If

        If Not evaluationOnly Then ReDim pItInfo(Me.p + 1, pMaxiter + 1)
        'Test for insufficient observations
        If n <= p Then
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("Insufficient observations to complete analysis.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
            Me.strError += " Insufficient observations to complete analysis."
            Exit Sub
        End If

        'Initialize arrays and format input data
        If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
            Dim nSlopes As Integer = Me.p - intercept  ' number of non-intercept coefficients
            If nSlopes <= 0 Then
                ReDim pOdds(0, 4)  'dummy (not used)
            Else
                ReDim pOdds(nSlopes - 1, 4)
            End If
        End If

        Me.results.bIntercept = Me.pbIntercept
        Me.results.alpha = Me.pAlpha
        Me.results.varNames = SafePredictorNames(pVarNames)
        ReDim Me.y(Me.n - 1), x(Me.n - 1, Me.p - 1), StdErr(Me.p - 1), Me.results.Coeffs_est(Me.p - 1), Me.results.Coeffs_SEs(Me.p - 1), Me.results.Coeffs_SEsT(Me.p - 1)
        ReDim Me.mu(Me.n - 1), pLin_pred(Me.n - 1, 0), weights(Me.n - 1), wlsendog(Me.n - 1), old_params(Me.p - 1)

        For i = 0 To Me.n - 1
            Me.y(i) = pData(i, 0)  'It is assumed that response varaible is in the 1st column
            If Me.y(i) > 0 Then pSuccess += 1 'For logistic regression
        Next

        If CheckResponse(Me.y) Then
            strError = "The response is outside the domain of the selected family."
            Return
        End If
        pFail = n - pSuccess
        If intercept = 1 Then
            For i = 0 To n - 1
                x(i, 0) = 1.0
            Next
        End If
        For j = 1 To pi1 - 1 'all variables except Y
            For i = 0 To Me.n - 1
                If intercept = 1 Then
                    x(i, j) = pData(i, j)
                Else
                    x(i, j - 1) = pData(i, j) 'no itercept so j-1
                End If
            Next
        Next

        CoreServices.Regression.ThrowIfCancellationRequested("GLM calculation cancelled by user.")
        If UsesBinomialSeparation() Then
            Select Case Global.BESHStatNG.Core.regression.BinomialSeparation.Classify(x, y, pWeights)
                Case Global.BESHStatNG.Core.regression.BinomialSeparationKind.Complete
                    bSeparation = True
                    strError = "Complete separation: a finite binomial maximum-likelihood estimate does not exist."
                    WithholdRegularInference(0)
                    Return
                Case Global.BESHStatNG.Core.regression.BinomialSeparationKind.QuasiComplete
                    bQuasiSeparation = True
                    strError = "Quasi-complete separation: a finite binomial maximum-likelihood estimate does not exist."
                    If Not Global.BESHStatNG.Core.regression.GLMHostInteraction.ShouldContinueAfterQuasiSeparation() Then
                        WithholdRegularInference(0)
                        Return
                    End If
                Case Global.BESHStatNG.Core.regression.BinomialSeparationKind.Unresolved
                    strError = "Binomial numerical difficulty: separation could not be resolved on the admitted design."
                    WithholdRegularInference(0)
                    Return
            End Select
        End If

        If TypeOf pLink Is Log AndAlso (TypeOf pFamily Is Poisson OrElse TypeOf pFamily Is NegativeBinomial) AndAlso
           WlsRidgePenalty = 0.0R Then
            countFitStatus = QualifyLogCountDesign(x, y, pWeights)
            If CountLikelihoodUnavailable() Then
                strError = If(countFitStatus = LogCountFitStatus.Boundary,
                    "Log-count boundary: a finite maximum-likelihood estimate does not exist on the active design.",
                    "Log-count numerical difficulty: existence of a finite estimate could not be resolved on the active design.")
                WithholdRegularInference(0)
                Return
            End If
        End If

        ' Null model uses the same fixed offset as the full fit.
        Dim mu0(Me.n - 1) As Double
        If UsesStableProbit() Then
            Dim nullEta(,) As Double = Nothing
            Dim nullRows() As Global.BESHStatNG.Core.regression.ProbitObservation = Nothing
            Dim nullBeta() As Double = Nothing, nullWeights() As Double = Nothing
            Dim nullOk As Boolean
            If evaluationOnly Then
                nullOk = False
            ElseIf pbIntercept Then
                Dim nullDesign(n - 1, 0) As Double
                For row As Integer = 0 To n - 1
                    nullDesign(row, 0) = 1.0R
                Next
                nullOk = FitProbit(nullDesign, Nothing, True, Nothing, stopwatch, nullBeta, nullEta, nullRows, nullWeights)
            Else
                Dim objective As Double
                nullOk = EvaluateProbit(x, Array.Empty(Of Double)(), nullEta, nullRows, objective)
            End If
            pNullLogLikelihood = If(nullOk, ProbitLogLikelihood(nullRows), Double.NaN)
            pNullDeviance = -2.0R * pNullLogLikelihood
            Dim start = If(bStartParams, Me.startParams, Nothing)
            If bStartParams AndAlso start Is Nothing Then Throw New ArgumentException("Supply starting coefficients when requested.", NameOf(startParams))
            pbConverged = FitProbit(x, start, False, progress, stopwatch, results.Coeffs_est, pLin_pred, probitRows, pFinalWeights)
            If bQuasiSeparation Then pbConverged = False
            If Not pbConverged Then
                WithholdRegularInference(pIRLSiterations + 1)
                Return
            End If
            For row As Integer = 0 To n - 1
                mu(row) = probitRows(row).Lower
            Next
            pFinalDeviance = -2.0R * ProbitLogLikelihood(probitRows)
        Else
        If evaluationOnly Then
            pNullDeviance = Double.NaN
        ElseIf Me.pbIntercept Then
            pNullDeviance = ComputeNullDevianceByIRLS(mu0)
        Else
            ' No-intercept "null" model: eta = offset only
            For i = 0 To Me.n - 1
                Dim eta0 As Double = If(Me.pbOffset, Me.pOffset(i), 0.0)
                mu0(i) = pLink.inverse(eta0)
            Next
            pNullDeviance = pFamily.Deviance(Me.y, mu0)
        End If

        ' Use the same loglike routine as the fitted model (unscaled, like your AIC uses)
        pNullLogLikelihood = If(Double.IsNaN(pNullDeviance), Double.NaN, pFamily.loglike(Me.y, mu0, 1.0))


        'initial values
        y_mean = y.Average()
        If power2Mode Then
            If bStartParams AndAlso Me.startParams Is Nothing Then Throw New ArgumentException("Power(2) supplied starting coefficients are required when requested.", NameOf(startParams))
            Dim seed As Double() = Power2StartingCoefficients(x, Me.pbIntercept, If(bStartParams, Me.startParams, Nothing))
            If Not TryPower2Prediction(x, seed, pLin_pred, mu) Then Throw New InvalidOperationException("Power(2) interior initialization became unavailable.")
            seed.CopyTo(old_params, 0) : seed.CopyTo(Me.results.Coeffs_est, 0)
            hold = FitObjectiveDeviance(mu)
            If Double.IsNaN(hold) OrElse Double.IsInfinity(hold) Then Throw New InvalidOperationException("Power(2) initial weighted objective is not finite.")
        ElseIf UsesNaturalGammaPower() AndAlso (bStartParams OrElse pbIntercept) Then
            Dim seed As Double() = If(bStartParams, startParams, New Double(p - 1) {})
            If Not bStartParams Then seed(0) = GammaPowerInterceptSeed(y_mean)
            If seed Is Nothing OrElse seed.Length <> p Then Throw New ArgumentException("Supply one starting coefficient per fitted parameter.")
            seed.CopyTo(old_params, 0)
            pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(x, seed), pOffset)
            For i = 0 To n - 1
                mu(i) = pLink.inverse(pLin_pred(i, 0))
            Next
            If OutsideIrlsDomain(mu) Then Throw New ArgumentException("Gamma starting coefficients and offsets must produce positive finite fitted means.")
            hold = FitObjectiveDeviance(mu)
        ElseIf Not bStartParams Then
            For i = 0 To Me.n - 1
                Me.mu(i) = pFamily.startingMu(Me.y(i), y_mean)
                pLin_pred(i, 0) = pLink.transform(mu(i))
            Next
            ' Add offset once (offset is zeros when pbOffset=False)
            If Me.pbOffset Then pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(pLin_pred, pOffset)
        Else
            pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(x, startParams)
            pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(pLin_pred, pOffset)
            For i = 0 To Me.n - 1
                Me.mu(i) = pLink.inverse(pLin_pred(i, 0))
            Next
        End If


        'Do IRLS iterations
        For pIRLSiterations = 0 To pMaxiter
            CoreServices.Regression.ThrowIfCancellationRequested("GLM calculation cancelled by user.")
            If progress IsNot Nothing AndAlso pIRLSiterations > 0 AndAlso CoreServices.Regression.IsInterruptionRequested() Then
                Me.strError += " Calculation interrupted by user; latest accepted IRLS estimates returned."
                Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("GLM calculation interrupted by user; returning latest accepted IRLS estimates.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
                Exit For
            End If

            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"IRLS iteration #{pIRLSiterations}")
            For i = 0 To Me.n - 1
                weights(i) = pWeights(i) * 1.0 / (pLink.deriv(mu(i)) ^ 2 * pFamily.Variance(mu(i))) 'eim (expected information (hassian) matrix
                wlsendog(i) = pLin_pred(i, 0) + ((Me.y(i) - mu(i)) * pLink.deriv(mu(i))) - pOffset(i)
            Next

            params = FitIrlsWeightedLeastSquares(wlsendog, x, weights)

            For i = 0 To params.GetLength(0) - 1
                Me.results.Coeffs_est(i) = params(i, 0)
                StdErr(i) = params(i, 1)
            Next

            If power2Mode Then
                Me.results.Coeffs_est = AcceptPower2Step(x, old_params, Me.results.Coeffs_est, hold, pLin_pred, mu)
            Else
            pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(x, Me.results.Coeffs_est)
            pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(pLin_pred, pOffset)

            If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
                For i = 0 To Me.n - 1
                    Dim eta As Double = pLin_pred(i, 0)

                    ' avoid exp overflow
                    If eta < -700.0 Then eta = -700.0
                    If eta > 700.0 Then eta = 700.0

                    Me.mu(i) = pLink.inverse(eta)
                Next

                If boundedBinomialLink Then
                    For i = 0 To Me.n - 1
                        Me.mu(i) = Math.Max(LL, Math.Min(UL, Me.mu(i)))
                    Next
                End If
            Else
                For i = 0 To Me.n - 1
                    Dim eta As Double = pLin_pred(i, 0)

                    ' Prevent inverse-link blowups (mu = 1/eta) when eta approaches 0
                    If Not UsesNaturalGammaPower() AndAlso (TypeOf pLink Is Global.BESHStatNG.Core.regression.Inverse OrElse
                        (TypeOf pLink Is Global.BESHStatNG.Core.regression.Power AndAlso CType(pLink, Global.BESHStatNG.Core.regression.Power).pwr < 0)) Then
                        If Math.Abs(eta) < 0.000000000001 Then eta = If(eta >= 0.0, 0.000000000001, -0.000000000001)
                    End If

                    Me.mu(i) = pLink.inverse(eta)
                Next
            End If

            ' For non-binomial families, mu can still become NaN/Inf (e.g., inverse link / extreme eta).
            ' If so, do step-halving toward the previous iteration's parameters until mu is finite.
            If OutsideIrlsDomain(Me.mu) Then
                ii = 0
                Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("step size truncated: non-finite mu", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)

                Do While OutsideIrlsDomain(Me.mu)
                    If (ii > pInnerLoopMaxIter) Then Exit Do
                    ii += 1

                    For k As Integer = 0 To Me.results.Coeffs_est.Length - 1
                        Me.results.Coeffs_est(k) = (Me.results.Coeffs_est(k) + old_params(k)) / 2.0
                    Next

                    pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(x, Me.results.Coeffs_est)
                    pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(pLin_pred, pOffset)

                    For r As Integer = 0 To Me.n - 1
                        Dim eta2 As Double = pLin_pred(r, 0)
                        If Not UsesNaturalGammaPower() AndAlso TypeOf pLink Is Global.BESHStatNG.Core.regression.Inverse Then
                            If Math.Abs(eta2) < 0.000000000001 Then eta2 = If(eta2 >= 0.0, 0.000000000001, -0.000000000001)
                        End If
                        Me.mu(r) = pLink.inverse(eta2)
                    Next
                Loop

                If OutsideIrlsDomain(Me.mu) Then
                    Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("IRLS - Step size truncated: non-finite mu. Cannot correct step size.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
                    Me.strError += " IRLS - Step size truncated: non-finite mu. Cannot correct step size."
                    If UsesBinomialSeparation() Then WithholdRegularInference(pIRLSiterations + 1)
                    Exit Sub
                End If
            End If

            End If

            'TODO: update the checkresponse function and do step halving when fit is outside of meaningfull range
            If CheckMu(mu) And TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then

                If pIRLSiterations = 0 Then
                    Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("IRLS algorithm. No valid set of coefficients has been found: please supply starting values.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
                    'Me.strError += " IRLS algorithm. No valid set of coefficients has been found: please supply starting values."
                Else

                    ii = 0
                    Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("step size truncated: out of bounds")
                    Do While (CheckMu(mu))
                        If (ii > pInnerLoopMaxIter) Then Exit Do
                        ii += 1
                        For i = 0 To Me.results.Coeffs_est.Length - 1
                            Me.results.Coeffs_est(i) = (Me.results.Coeffs_est(i) + old_params(i)) / 2.0
                        Next
                        pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(x, Me.results.Coeffs_est)
                        pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(pLin_pred, pOffset)
                        For i = 0 To Me.n - 1
                            Dim eta As Double = pLin_pred(i, 0)
                            If eta < -700.0 Then eta = -700.0
                            If eta > 700.0 Then eta = 700.0

                            Me.mu(i) = pLink.inverse(eta)

                            If boundedBinomialLink Then
                                If Me.mu(i) < LL Then Me.mu(i) = LL
                                If Me.mu(i) > UL Then Me.mu(i) = UL
                            End If
                        Next
                    Loop
                    If ii > pInnerLoopMaxIter Then
                        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("IRLS - Step size truncated: out of bounds. Inner loop 2; cannot correct step size.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
                        Me.strError += " IRLS - Step size truncated: out of bounds. Inner loop 2; cannot correct step size."
                    Else
                        dev = FitObjectiveDeviance(mu)
                        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($" Step halved: new deviance ={dev} ii ={ii}")
                    End If
                End If
            End If

            ' For binomial models (ALL links), keep mu away from 0 and 1 to avoid exploding weights.
            ' This matches R's glm behavior (mu is forced into (eps, 1-eps) each iteration).
            If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
                For i = 0 To Me.n - 1
                    If Me.mu(i) < LL Then Me.mu(i) = LL
                    If Me.mu(i) > UL Then Me.mu(i) = UL
                Next
            End If

            dev = FitObjectiveDeviance(mu)
            If Not power2Mode AndAlso (((dev - hold) / (0.1 + Math.Abs(dev)) >= 0.00000001) And (pIRLSiterations > 0)) Then
                ii = 0

                Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log(" step size truncated due to increasing deviance")
                Do While OutsideIrlsDomain(mu) OrElse ((dev - hold) / (0.1 + Math.Abs(dev))) > 0.00000001

                    If (ii > pInnerLoopMaxIter) Then Exit Do
                    ii += 1

                    For i = 0 To Me.results.Coeffs_est.Length - 1
                        Me.results.Coeffs_est(i) = (Me.results.Coeffs_est(i) + old_params(i)) / 2.0
                    Next
                    pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(x, Me.results.Coeffs_est)
                    pLin_pred = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(pLin_pred, pOffset)

                    For i = 0 To Me.n - 1
                        Dim eta As Double = pLin_pred(i, 0)
                        If Not UsesNaturalGammaPower() Then eta = Math.Max(-700.0R, Math.Min(700.0R, eta))

                        Me.mu(i) = pLink.inverse(eta)

                        If boundedBinomialLink Then
                            If Me.mu(i) < LL Then Me.mu(i) = LL
                            If Me.mu(i) > UL Then Me.mu(i) = UL
                        End If
                    Next

                    dev = FitObjectiveDeviance(mu)
                    Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"inner loop 3; ii={ii} dev={dev} hold={hold}")
                Loop
                If ii > pInnerLoopMaxIter Then
                    Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("IRLS - Step size truncated due to increasing deviance. Inner loop 3; cannot correct step size.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
                    Me.strError += " IRLS - Step size truncated due to increasing deviance. Inner loop 3; cannot correct step size."
                Else
                    Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($" Step halved: new deviance ={dev} ii ={ii}")
                End If
            End If

            'save iteration info
            If Me.bIterationDetails AndAlso Not evaluationOnly Then
                For i = 0 To Me.p
                    pItInfo(i, pIRLSiterations) = If(i = p, pFamily.Deviance(y, mu), Me.results.Coeffs_est(i))
                Next
            End If

            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($" eps={pEps} Abs(Abs(dev) - Abs(hold))={Math.Abs(Math.Abs(dev) - Math.Abs(hold))}")
            If pIRLSiterations > 0 Then

                pLastIterLLchange = Math.Abs(Math.Abs(dev) - Math.Abs(hold))
                If Not evaluationOnly Then pItInfo(Me.p + 1, pIRLSiterations) = pLastIterLLchange
                If progress IsNot Nothing Then
                    progress.Report(Convert.ToInt32(100.0 * (Me.pIRLSiterations + 1) / (Me.pMaxiter + 1)),
                                    $"Elapsed Time: {Math.Round(stopwatch.Elapsed.TotalSeconds, 2)}[s]   Iterations: {Me.pIRLSiterations + 1}   Absolute objective deviance change = {pLastIterLLchange}")
                End If

                Dim objectiveSettled = pLastIterLLchange < pEps
                ' An absolute tolerance smaller than the rounding of the objective can
                ' otherwise exhaust IRLS even when the ordinary logit score is resolved.
                If Not objectiveSettled AndAlso UsesBinomialSeparation() AndAlso
                   pLastIterLLchange <= 8.0E-15R * Math.Abs(dev) AndAlso
                   Not mu.Any(Function(value) value <= LL OrElse value >= UL) Then
                    objectiveSettled = HasQualifiedIrlsScore(x, mu, pLin_pred)
                End If
                If objectiveSettled AndAlso (Not power2Mode OrElse Power2ScaledScore(x, mu) <= pEps) AndAlso
                   (Not requireStationarity OrElse HasQualifiedIrlsScore(x, mu, pLin_pred)) Then
                    pbConverged = True
                    Exit For
                End If
            End If

            'save data for next iteration
            Me.results.Coeffs_est.CopyTo(old_params, 0)
            hold = dev
        Next pIRLSiterations

        If bQuasiSeparation Then
            WithholdRegularInference(Math.Min(pIRLSiterations, pMaxiter) + 1)
            Return
        End If

        ' Preserve the public unweighted reporting definition; fitting uses prior weights.
        Me.pFinalDeviance = pFamily.Deviance(y, mu)
        ReDim Me.pFinalWeights(weights.Length - 1)
        For i = 0 To weights.Length - 1
            If requireStationarity AndAlso pbConverged Then
                Dim meanDerivative = If(UsesNaturalGammaPower(), 1.0R / pLink.deriv(mu(i)), pLink.inverseDeriv(pLin_pred(i, 0)))
                Me.pFinalWeights(i) = pWeights(i) * meanDerivative * meanDerivative / pFamily.Variance(mu(i))
            Else
                Me.pFinalWeights(i) = pWeights(i) / (pLink.deriv(mu(i)) ^ 2 * pFamily.Variance(mu(i)))
            End If
        Next

        'Test for convergence or divergence and warn user
        If pIRLSiterations >= pMaxiter + 1 Then 'Too many iterations
            If UsesBinomialSeparation() Then Me.strError &= " The binomial fit exhausted the iteration limit."
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("Algorithm failed To converge. Results may be misleading. Excessive iterations Of IRLS algorithm In .Fit. ", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
            Me.strError += " Algorithm failed To converge. Results may be misleading. Excessive iterations Of IRLS algorithm In .Fit. "
        ElseIf Not pbConverged Then
            If UsesBinomialSeparation() Then
                If Not Me.strError.Contains("interrupted") Then Me.strError &= " Binomial numerical difficulty: IRLS could not complete the fit."
            Else
                Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("Algorithm Is diverging. Failure Of IRLS algorithm In .Fit.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
                Me.strError += " Algorithm Is diverging. Failure Of IRLS algorithm In .Fit."
            End If
        End If
        If UsesBinomialSeparation() Then
            If pbConverged Then
                Dim direction() As Double = Nothing, scaledScore As Double
                If Not TryQualifiedInformationSolve(BuildWeightedCrossProduct(x, pFinalWeights), New Double(p - 1) {}, direction, scaledScore) Then
                    strError &= " Binomial numerical difficulty: the active design information is rank deficient or unresolved."
                    pbConverged = False
                End If
            End If
            If Not pbConverged Then
                WithholdRegularInference(Math.Min(pIRLSiterations, pMaxiter) + 1)
                Return
            End If
        End If
        If UsesNaturalGammaPower() AndAlso Not pbConverged Then
            WithholdRegularInference(Math.Min(pIRLSiterations, pMaxiter) + 1)
            Return
        End If
        If requireStationarity AndAlso pIRLSiterations > pMaxiter Then pIRLSiterations = pMaxiter
        End If
        If evaluationOnly Then Return
        If Me.bIterationDetails Then
            If pIRLSiterations > 0 Then ReDim Preserve pItInfo(pItInfo.GetLength(0) - 1, pIRLSiterations) Else ReDim Preserve pItInfo(pItInfo.GetLength(0) - 1, 0)
        End If
        pIRLSiterations += 1

        'Fit model coefficient estimates, standard errors, pZ and Chi2
        'statistics, and upper and lower confidence intervals for parameters
        Dim finalInformationInverse(,) As Double = Me.computeVarCovar(True)
        For i = 0 To Me.p - 1
            Me.results.Coeffs_SEs(i) = Math.Sqrt(finalInformationInverse(i, i) * CoefficientInferenceScale())
            Me.results.Coeffs_SEsT(i) = Me.results.Coeffs_SEs(i)
        Next



        If Me.bComputeResiduals Then Me.Residuals()
        If Me.bHosmerLemeshow And TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then Me.HosmerLemeshowTest()

        Me.results.ModelTableLabels = {"Family", "Link Function", "Null deviance", "Residual deviance", "Log Likelihood",
                "# observations", "Deviance G² (likelihood ratio) chisq", "Deviance goodness of fit chisq",
                "Pearson goodness of fit chisq", "Pseudo R² (deviance ratio)", "AIC", "AICc", "BIC", "Scale",
                "Number of Iterations", "Absolute objective deviance change", "Converged?"}
        Me.results.ModelTableVals = {{Me.pFamily.ToString(), "", ""},
                                    {Me.pLink.ToString(), "", ""},
                                    {Me.pNullDeviance, "", ""},
                                    {Me.pFinalDeviance, "", ""},
                                    {Me.LogLikelihood(), "", ""},
                                    {Me.n, "", ""},
                                    {Me.DevianceG2chisq, Me.DevianceG2df, Me.DevianceG2pvalue},
                                    {Me.DevianceGOFchisq, Me.DFresid, Me.DevianceGOFpvalue},
                                    {Me.PearsonGOFchisq, Me.DFresid, Me.PearsonGOFpvalue},
                                    {Me.PseudoR2, "", ""},
                                    {Me.AIC, Me.p, ""},
                                    {Me.AICc, Me.p, ""},
                                    {Me.BIC, Me.p, ""},
                                    {Me.ScaleSECoef, "", ""},
                                    {Me.pIRLSiterations, "", ""},
                                    {Me.pLastIterLLchange, "", ""},
                                    {Me.pbConverged.ToString(), "", ""}}

        If UsesPoissonLogReporting OrElse HasNonunitPoissonPriors Then QualifyPoissonModelSummary(mu0)
        If Me.pFamily.GetType() Is GetType(Global.BESHStatNG.Core.regression.NegativeBinomial) Then FinalizeNbInferenceV1()
        stopwatch.Stop()
        Me.CompTime = stopwatch.Elapsed.TotalSeconds
        CoreServices.Logger.Debug($"GLM.Fit completed. converged={Me.pbConverged}; iterations={Me.pIRLSiterations}; finalDeviance={Me.pFinalDeviance}; logLikelihood={Me.LogLikelihood()}; compTime={Me.CompTime}")
        If progress IsNot Nothing Then progress.Report(100)
    End Sub


    ' Fits the intercept-only GLM via IRLS using the SAME offset in eta (R-compatible null model).
    ' Returns the null deviance and outputs mu0 (fitted means under the null).
    ' Fits the intercept-only GLM via IRLS using the SAME offset in eta (R-compatible null model).
    ' Returns the null deviance and outputs mu0 (fitted means under the null).
    Private Function ComputeNullDevianceByIRLS(ByRef mu0() As Double) As Double

        Dim n As Integer = Me.n
        Dim power2Mode As Boolean = IsBuiltInPower2Fit()
        Dim requireStationarity As Boolean = UsesQualifiedIrlsConvergence()
        Dim nullConverged As Boolean = False
        ReDim mu0(n - 1)

        ' --- constants/flags matching the main IRLS routine ---
        Const LL As Double = 0.00000001
        Const UL As Double = 0.99999999

        ' Only these Binomial links naturally produce mu in (0,1).
        Dim boundedBinomialLink As Boolean =
        (TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial) AndAlso
        (TypeOf pLink Is Global.BESHStatNG.Core.regression.Logit OrElse TypeOf pLink Is Global.BESHStatNG.Core.regression.Probit)

        ' Design matrix for intercept-only model
        Dim x0(n - 1, 0) As Double
        For i As Integer = 0 To n - 1
            x0(i, 0) = 1.0
        Next

        Dim eta0(n - 1, 0) As Double
        Dim weights0(n - 1) As Double
        Dim wlsendog0(n - 1) As Double

        ' Starting values (same approach as the full model)
        Dim yMean As Double = Me.y.Average()
        For i As Integer = 0 To n - 1
            mu0(i) = pFamily.startingMu(Me.y(i), yMean)
            eta0(i, 0) = pLink.transform(mu0(i))
        Next

        ' Add offset once (offset is all-zeros if pbOffset=False; but guard anyway)
        If Me.pbOffset AndAlso Me.pOffset IsNot Nothing Then
            eta0 = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(eta0, Me.pOffset)
        End If

        Dim devOld As Double = Double.PositiveInfinity
        Dim devNew As Double = Double.PositiveInfinity
        Dim betaOld As Double = 0.0
        Dim betaNew As Double = 0.0
        If UsesNaturalGammaPower() Then
            betaOld = GammaPowerInterceptSeed(yMean)
            For row As Integer = 0 To n - 1
                eta0(row, 0) = betaOld + pOffset(row)
                mu0(row) = pLink.inverse(eta0(row, 0))
            Next
            If OutsideIrlsDomain(mu0) Then Return Double.NaN
            devOld = FitObjectiveDeviance(mu0)
        End If
        If power2Mode Then
            Dim seed As Double() = Power2StartingCoefficients(x0, True, Nothing)
            betaOld = seed(0)
            If Not TryPower2Prediction(x0, seed, eta0, mu0) Then Throw New InvalidOperationException("Power(2) null-model interior initialization became unavailable.")
            devOld = FitObjectiveDeviance(mu0)
            If Double.IsNaN(devOld) OrElse Double.IsInfinity(devOld) Then Throw New InvalidOperationException("Power(2) null-model initial objective is not finite.")
        End If

        For iter As Integer = 0 To Me.pMaxiter

            ' --- Build IRLS working weights and response (same form as main fit) ---
            For i As Integer = 0 To n - 1
                Dim off As Double = If(Me.pbOffset AndAlso Me.pOffset IsNot Nothing, Me.pOffset(i), 0.0)
                weights0(i) = Me.pWeights(i) * 1.0 / (pLink.deriv(mu0(i)) ^ 2 * pFamily.Variance(mu0(i)))
                wlsendog0(i) = eta0(i, 0) + ((Me.y(i) - mu0(i)) * pLink.deriv(mu0(i))) - off
            Next

            Dim params0 As Double(,) = FitIrlsWeightedLeastSquares(wlsendog0, x0, weights0)
            betaNew = params0(0, 0)

            If power2Mode Then
                Dim accepted As Double() = AcceptPower2Step(x0, New Double() {betaOld}, New Double() {betaNew}, devOld, eta0, mu0)
                betaNew = accepted(0)
            Else
            ' --- Update eta and mu under the null: eta = beta0 + offset ---
            For i As Integer = 0 To n - 1
                Dim off As Double = If(Me.pbOffset AndAlso Me.pOffset IsNot Nothing, Me.pOffset(i), 0.0)
                Dim eta As Double = betaNew + off

                If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
                    ' avoid exp overflow
                    If eta < -700.0 Then eta = -700.0
                    If eta > 700.0 Then eta = 700.0

                    Dim muVal As Double = pLink.inverse(eta)

                    ' Separation diagnostics not needed for null fit; only keep bounded links in-range
                    If boundedBinomialLink Then
                        If muVal < LL Then muVal = LL
                        If muVal > UL Then muVal = UL
                    End If

                    mu0(i) = muVal
                Else
                    ' Prevent inverse-link blowups (mu = 1/eta) when eta approaches 0
                    If Not UsesNaturalGammaPower() AndAlso (TypeOf pLink Is Global.BESHStatNG.Core.regression.Inverse OrElse
                   (TypeOf pLink Is Global.BESHStatNG.Core.regression.Power AndAlso CType(pLink, Global.BESHStatNG.Core.regression.Power).pwr < 0)) Then
                        If Math.Abs(eta) < 0.000000000001 Then
                            eta = If(eta >= 0.0, 0.000000000001, -0.000000000001)
                        End If
                    End If

                    mu0(i) = pLink.inverse(eta)
                End If

                eta0(i, 0) = eta
            Next

            End If

            ' --- Non-finite mu safeguard (matches main fit behavior) ---
            If OutsideIrlsDomain(mu0) Then
                Dim ii As Integer = 0
                Do While OutsideIrlsDomain(mu0) AndAlso ii < Me.pInnerLoopMaxIter
                    ii += 1
                    betaNew = (betaNew + betaOld) / 2.0

                    For i As Integer = 0 To n - 1
                        Dim off As Double = If(Me.pbOffset AndAlso Me.pOffset IsNot Nothing, Me.pOffset(i), 0.0)
                        Dim eta As Double = betaNew + off

                        If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
                            If eta < -700.0 Then eta = -700.0
                            If eta > 700.0 Then eta = 700.0
                            Dim muVal As Double = pLink.inverse(eta)
                            If boundedBinomialLink Then
                                If muVal < LL Then muVal = LL
                                If muVal > UL Then muVal = UL
                            End If
                            mu0(i) = muVal
                        Else
                            If Not UsesNaturalGammaPower() AndAlso (TypeOf pLink Is Global.BESHStatNG.Core.regression.Inverse OrElse
                           (TypeOf pLink Is Global.BESHStatNG.Core.regression.Power AndAlso CType(pLink, Global.BESHStatNG.Core.regression.Power).pwr < 0)) Then
                                If Math.Abs(eta) < 0.000000000001 Then
                                    eta = If(eta >= 0.0, 0.000000000001, -0.000000000001)
                                End If
                            End If
                            mu0(i) = pLink.inverse(eta)
                        End If

                        eta0(i, 0) = eta
                    Next
                Loop
            End If

            If UsesNaturalGammaPower() AndAlso OutsideIrlsDomain(mu0) Then Return Double.NaN

            ' --- Binomial out-of-bounds safeguard (same pattern as main fit) ---
            If (TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial) AndAlso CheckMu(mu0) Then
                Dim ii As Integer = 0
                Do While CheckMu(mu0) AndAlso ii < Me.pInnerLoopMaxIter
                    ii += 1
                    betaNew = (betaNew + betaOld) / 2.0

                    For i As Integer = 0 To n - 1
                        Dim off As Double = If(Me.pbOffset AndAlso Me.pOffset IsNot Nothing, Me.pOffset(i), 0.0)
                        Dim eta As Double = betaNew + off

                        If eta < -700.0 Then eta = -700.0
                        If eta > 700.0 Then eta = 700.0

                        Dim muVal As Double = pLink.inverse(eta)

                        If boundedBinomialLink Then
                            If muVal < LL Then muVal = LL
                            If muVal > UL Then muVal = UL
                        End If

                        mu0(i) = muVal
                        eta0(i, 0) = eta
                    Next
                Loop
            End If

            ' For binomial models (ALL links), keep mu away from 0 and 1 (matches main fit)
            If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
                For i As Integer = 0 To n - 1
                    If mu0(i) < LL Then mu0(i) = LL
                    If mu0(i) > UL Then mu0(i) = UL
                Next
            End If

            devNew = FitObjectiveDeviance(mu0)

            ' --- Step-halving if deviance increases (same style as main fit) ---
            If Not power2Mode AndAlso (iter > 0) AndAlso (((devNew - devOld) / (0.1 + Math.Abs(devNew))) > 0.00000001) Then
                Dim ii As Integer = 0
                Do While (OutsideIrlsDomain(mu0) OrElse ((devNew - devOld) / (0.1 + Math.Abs(devNew))) > 0.00000001) AndAlso ii < Me.pInnerLoopMaxIter
                    ii += 1
                    betaNew = (betaNew + betaOld) / 2.0

                    For i As Integer = 0 To n - 1
                        Dim off As Double = If(Me.pbOffset AndAlso Me.pOffset IsNot Nothing, Me.pOffset(i), 0.0)
                        Dim eta As Double = betaNew + off

                        If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
                            If eta < -700.0 Then eta = -700.0
                            If eta > 700.0 Then eta = 700.0

                            Dim muVal As Double = pLink.inverse(eta)
                            If boundedBinomialLink Then
                                If muVal < LL Then muVal = LL
                                If muVal > UL Then muVal = UL
                            End If
                            mu0(i) = muVal
                        Else
                            If Not UsesNaturalGammaPower() AndAlso (TypeOf pLink Is Global.BESHStatNG.Core.regression.Inverse OrElse
                           (TypeOf pLink Is Global.BESHStatNG.Core.regression.Power AndAlso CType(pLink, Global.BESHStatNG.Core.regression.Power).pwr < 0)) Then
                                If Math.Abs(eta) < 0.000000000001 Then
                                    eta = If(eta >= 0.0, 0.000000000001, -0.000000000001)
                                End If
                            End If
                            mu0(i) = pLink.inverse(eta)
                        End If

                        eta0(i, 0) = eta
                    Next

                    If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
                        For i As Integer = 0 To n - 1
                            If mu0(i) < LL Then mu0(i) = LL
                            If mu0(i) > UL Then mu0(i) = UL
                        Next
                    End If

                    devNew = FitObjectiveDeviance(mu0)
                Loop
            End If

            ' Convergence: deviance change (same criterion as main fit)
            If Math.Abs(devOld - devNew) < Me.pEps AndAlso (Not power2Mode OrElse Power2ScaledScore(x0, mu0) <= Me.pEps) AndAlso
               (Not requireStationarity OrElse HasQualifiedIrlsScore(x0, mu0, eta0)) Then
                devOld = devNew
                nullConverged = True
                Exit For
            End If

            devOld = devNew
            betaOld = betaNew
        Next

        If power2Mode AndAlso Not nullConverged Then Throw New InvalidOperationException("Power(2) null model did not establish an interior stationary fit within the existing iteration limit; boundary inference is not validated.")
        If requireStationarity AndAlso Not nullConverged Then
            Me.strError &= " The intercept-only model did not establish a stationary fit within the iteration limit."
            Return Double.NaN
        End If
        Return pFamily.Deviance(Me.y, mu0)
    End Function



    Private Function CountLikelihoodUnavailable() As Boolean
        Return countFitStatus = LogCountFitStatus.Boundary OrElse countFitStatus = LogCountFitStatus.Unresolved
    End Function

    Public Shared Function QualifyLogCountDesign(design As Double(,), responses As Double(), weights As Double(),
                                                      Optional cancellation As Threading.CancellationToken = Nothing) As LogCountFitStatus
        ' A positive count imposes equality (both signs); a zero imposes a
        ' nonpositive predictor change. A strict inequality at a zero is a
        ' likelihood recession direction. Fixed finite offsets cancel.
        Dim constraints(responses.Length - 1) As Double
        Dim hasActiveZero As Boolean = False
        For row As Integer = 0 To responses.Length - 1
            constraints(row) = If(responses(row) > 0.0R, 0.5R, 0.0R)
            hasActiveZero = hasActiveZero OrElse (responses(row) = 0.0R AndAlso (weights Is Nothing OrElse weights(row) > 0.0R))
        Next
        If Not hasActiveZero Then Return LogCountFitStatus.Finite
        Select Case BinomialSeparation.Classify(design, constraints, weights, cancellation)
            Case BinomialSeparationKind.Overlap
                Return LogCountFitStatus.Finite
            Case BinomialSeparationKind.Complete, BinomialSeparationKind.QuasiComplete
                Return LogCountFitStatus.Boundary
            Case Else
                Return LogCountFitStatus.Unresolved
        End Select
    End Function

    Private Sub WithholdRegularInference(iterations As Integer)
        boundedBinomialInferenceUnavailable = True
        pbConverged = False
        For col As Integer = 0 To p - 1
            results.Coeffs_SEs(col) = Double.NaN
            results.Coeffs_SEsT(col) = Double.NaN
        Next
        results.ModelTableLabels = {"Number of Iterations", "Converged?"}
        results.ModelTableVals = {{iterations, "", ""}, {False.ToString(), "", ""}}
    End Sub

    ' The same eta-domain scoring and acceptance are used for full and null fits.
    ' Expected information qualifies convergence; observed curvature can recover
    ' a step when a supplied extreme start makes Fisher scoring unusable.
    Private Function FitProbit(design As Double(,), starting As Double(), isNull As Boolean,
                               progress As IProgressReporter, clock As Stopwatch,
                               ByRef coefficients As Double(), ByRef eta As Double(,), ByRef observations As Global.BESHStatNG.Core.regression.ProbitObservation(),
                               ByRef informationWeights As Double()) As Boolean
        Dim columns = design.GetLength(1)
        Dim objective As Double
        Dim delta() As Double = Nothing
        Dim scaledScore As Double
        Dim first As Integer = 0
        If starting Is Nothing Then
            ' Project the existing response-based initialization onto the design.
            Dim seedResponse(n - 1) As Double, seedWeights(n - 1) As Double
            Dim average = y.Average()
            For row As Integer = 0 To n - 1
                If pWeights(row) = 0.0R Then Continue For
                Dim mean = pFamily.startingMu(y(row), average)
                Dim seedEta = pLink.transform(mean)
                Dim derivative = pLink.inverseDeriv(seedEta)
                seedWeights(row) = pWeights(row) * derivative * derivative / pFamily.Variance(mean)
                seedResponse(row) = seedWeights(row) * (seedEta + (y(row) - mean) / derivative)
            Next
            If Not SolveProbitSystem(design, seedWeights, seedResponse, coefficients, scaledScore) Then
                strError &= " Probit numerical difficulty: the active starting information is rank deficient or unresolved."
                Return False
            End If
            If Not EvaluateProbit(design, coefficients, eta, observations, objective) Then
                strError &= " Probit numerical difficulty: the initial likelihood is outside the finite numeric range."
                Return False
            End If
            If Not isNull Then RecordProbitIteration(0, coefficients, observations, 0.0R, progress, clock)
            first = 1
        Else
            If starting.Length <> columns Then Throw New ArgumentException("Supply one starting coefficient per design column.", NameOf(startParams))
            coefficients = DirectCast(starting.Clone(), Double())
            If Not EvaluateProbit(design, coefficients, eta, observations, objective) Then
                strError &= " Probit numerical difficulty: the supplied start is outside the finite likelihood range."
                Return False
            End If
        End If

        For iteration As Integer = first To pMaxiter
            CoreServices.Regression.ThrowIfCancellationRequested("GLM calculation cancelled by user.")
            If Not isNull AndAlso progress IsNot Nothing AndAlso iteration > 0 AndAlso CoreServices.Regression.IsInterruptionRequested() Then
                strError &= " Calculation interrupted by user."
                Return False
            End If
            Dim trial() As Double = Nothing, trialEta(,) As Double = Nothing
            Dim trialRows() As Global.BESHStatNG.Core.regression.ProbitObservation = Nothing
            Dim trialObjective As Double
            Dim hasFisher = ProbitDirection(design, observations, False, informationWeights, delta, scaledScore)
            If Not (hasFisher AndAlso AcceptProbitStep(design, coefficients, delta, objective, trial, trialEta, trialRows, trialObjective)) Then
                Dim observedWeights() As Double = Nothing
                If Not ProbitDirection(design, observations, True, observedWeights, delta, scaledScore) OrElse
                   Not AcceptProbitStep(design, coefficients, delta, objective, trial, trialEta, trialRows, trialObjective) Then
                    strError &= " Probit numerical difficulty: no finite improving step could be established."
                    Return False
                End If
            End If
            Dim change = Math.Abs(objective - trialObjective)
            coefficients = trial : eta = trialEta : observations = trialRows : objective = trialObjective
            If Not isNull Then RecordProbitIteration(iteration, coefficients, observations, change, progress, clock)
            If iteration > 0 AndAlso change < pEps AndAlso
               ProbitDirection(design, observations, False, informationWeights, delta, scaledScore) AndAlso scaledScore <= 0.00000001R Then Return True
        Next
        strError &= If(isNull, " The intercept-only probit fit exhausted the iteration limit.", " The probit fit exhausted the iteration limit.")
        Return False
    End Function

    Private Function EvaluateProbit(design As Double(,), beta As Double(), ByRef eta As Double(,),
                                    ByRef observations As Global.BESHStatNG.Core.regression.ProbitObservation(), ByRef objective As Double) As Boolean
        ReDim eta(n - 1, 0), observations(n - 1)
        objective = 0.0R
        For row As Integer = 0 To n - 1
            Dim value = pOffset(row)
            For col As Integer = 0 To beta.Length - 1
                value += design(row, col) * beta(col)
            Next
            If Not Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(value) OrElse Math.Abs(value) > 1.0E150R Then Return False
            eta(row, 0) = value
            observations(row) = New Global.BESHStatNG.Core.regression.ProbitObservation(value)
            If pWeights(row) <> 0.0R Then objective -= (2.0R * observations(row).LogLikelihood(y(row))) * pWeights(row)
        Next
        Return Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(objective)
    End Function

    Private Function AcceptProbitStep(design As Double(,), beta As Double(), delta As Double(), objective As Double,
                                      ByRef trial As Double(), ByRef eta As Double(,),
                                      ByRef observations As Global.BESHStatNG.Core.regression.ProbitObservation(), ByRef trialObjective As Double) As Boolean
        ReDim trial(beta.Length - 1)
        Dim fraction = 1.0R
        For attempt As Integer = 0 To pInnerLoopMaxIter
            CoreServices.Regression.ThrowIfCancellationRequested("GLM calculation cancelled by user.")
            For col As Integer = 0 To beta.Length - 1
                trial(col) = beta(col) + fraction * delta(col)
            Next
            If EvaluateProbit(design, trial, eta, observations, trialObjective) AndAlso
               trialObjective <= objective + 8.0E-15R * Math.Abs(objective) Then Return True
            fraction *= 0.5R
        Next
        Return False
    End Function

    Private Function ProbitDirection(design As Double(,), observations As Global.BESHStatNG.Core.regression.ProbitObservation(),
                                     observed As Boolean, ByRef weights As Double(), ByRef stepEstimate As Double(), ByRef scaledScore As Double) As Boolean
        ReDim weights(n - 1)
        Dim scores(n - 1) As Double
        For row As Integer = 0 To n - 1
            If pWeights(row) = 0.0R Then Continue For
            scores(row) = pWeights(row) * observations(row).Score(y(row))
            weights(row) = pWeights(row) * If(observed, observations(row).ObservedInformation(y(row)), observations(row).Information)
        Next
        Return SolveProbitSystem(design, weights, scores, stepEstimate, scaledScore)
    End Function

    Private Function SolveProbitSystem(design As Double(,), weights As Double(), scores As Double(),
                                       ByRef stepEstimate As Double(), ByRef scaledScore As Double) As Boolean
        Dim information = BuildWeightedCrossProduct(design, weights)
        Dim unit(n - 1) As Double
        For row As Integer = 0 To n - 1
            If Not Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(weights(row)) OrElse weights(row) < 0.0R Then Return False
            unit(row) = 1.0R
        Next
        Dim score = BuildWeightedCrossProductResponse(design, scores, unit)
        Return TryQualifiedInformationSolve(information, score, stepEstimate, scaledScore)
    End Function

    Private Sub RecordProbitIteration(iteration As Integer, beta As Double(),
                                      observations As Global.BESHStatNG.Core.regression.ProbitObservation(), change As Double,
                                      progress As IProgressReporter, clock As Stopwatch)
        pIRLSiterations = iteration
        pLastIterLLchange = change
        If pItInfo Is Nothing Then Return
        pItInfo(p + 1, iteration) = change
        If bIterationDetails Then
            For col As Integer = 0 To beta.Length - 1
                pItInfo(col, iteration) = beta(col)
            Next
            pItInfo(p, iteration) = -2.0R * ProbitLogLikelihood(observations)
        End If
        If progress IsNot Nothing AndAlso iteration > 0 Then
            progress.Report(Convert.ToInt32(100.0R * (iteration + 1) / (pMaxiter + 1)),
                            $"Elapsed Time: {Math.Round(clock.Elapsed.TotalSeconds, 2)}[s]   Iterations: {iteration + 1}   Absolute objective deviance change = {change}")
        End If
    End Sub

    Private Function ProbitLogLikelihood(observations As Global.BESHStatNG.Core.regression.ProbitObservation()) As Double
        Dim value = 0.0R
        For row As Integer = 0 To n - 1
            value += observations(row).LogLikelihood(y(row))
        Next
        Return value
    End Function

    Private Function UsesNaturalGammaPower() As Boolean
        Return TypeOf pFamily Is Gamma AndAlso TypeOf pLink Is Power AndAlso DirectCast(pLink, Power).pwr < 0.0R
    End Function

    Private Function OutsideIrlsDomain(means As Double()) As Boolean
        Return HasNonFinite(means) OrElse (UsesNaturalGammaPower() AndAlso means.Any(Function(mean) mean <= 0.0R))
    End Function

    Private Function GammaPowerInterceptSeed(mean As Double) As Double
        Return pLink.transform(mean) - Math.Min(0.0R, pOffset.Min())
    End Function

    Private Function UsesQualifiedIrlsConvergence() As Boolean
        If Me.WlsRidgePenalty > 0.0 Then Return False
        Return UsesNaturalGammaPower() OrElse
               (TypeOf pFamily Is Gaussian AndAlso TypeOf pLink Is Log)
    End Function

    ' The Fisher-scoring displacement has length sqrt(U' I^-1 U) in information units.
    ' Equilibrate I before testing rank and solving so predictor units cannot determine convergence.
    Private Function HasQualifiedIrlsScore(design As Double(,), means As Double(), eta As Double(,)) As Boolean
        Const scoreTolerance As Double = 0.00000001
        Dim informationWeights(Me.n - 1) As Double
        Dim workingResiduals(Me.n - 1) As Double
        For row As Integer = 0 To Me.n - 1
            Dim mean As Double = means(row)
            If Not Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(eta(row, 0)) OrElse
               Not Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(mean) OrElse mean <= 0.0 Then Return False
            If Me.pWeights(row) = 0.0 Then Continue For
            If TypeOf Me.pLink Is Global.BESHStatNG.Core.regression.Log AndAlso
               (eta(row, 0) >= 700.0 OrElse mean <= 0.000000000000001) Then Return False
            Dim meanDerivative As Double = If(UsesNaturalGammaPower(), 1.0R / pLink.deriv(mean), pLink.inverseDeriv(eta(row, 0)))
            Dim variance As Double = Me.pFamily.Variance(mean)
            Dim weight As Double = Me.pWeights(row) * meanDerivative * meanDerivative / variance
            Dim workingResidual As Double = (Me.y(row) - mean) / meanDerivative
            If weight <= 0.0 OrElse Not Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(weight) OrElse
               Not Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(workingResidual) Then Return False
            informationWeights(row) = weight
            workingResiduals(row) = workingResidual
        Next

        Dim information As Double(,) = BuildWeightedCrossProduct(design, informationWeights)
        Dim score As Double() = BuildWeightedCrossProductResponse(design, workingResiduals, informationWeights)
        Dim stepEstimate() As Double = Nothing, scaledScore As Double
        Return TryQualifiedInformationSolve(information, score, stepEstimate, scaledScore) AndAlso scaledScore <= scoreTolerance
    End Function

    Private Shared Function TryQualifiedInformationSolve(information As Double(,), score As Double(),
                                                         ByRef stepEstimate As Double(), ByRef scaledScore As Double) As Boolean
        Const minimumPivot As Double = 0.000001
        Dim scale(score.Length - 1) As Double
        For column As Integer = 0 To score.Length - 1
            scale(column) = Math.Sqrt(information(column, column))
            If scale(column) <= 0.0 OrElse Not Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(scale(column)) Then Return False
        Next
        For column As Integer = 0 To score.Length - 1
            score(column) /= scale(column)
            If Not Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(score(column)) Then Return False
            For other As Integer = 0 To score.Length - 1
                information(column, other) = information(column, other) / scale(column) / scale(other)
                If Not Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(information(column, other)) Then Return False
            Next
        Next

        Dim fault As Integer
        Dim factor = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(information, fault, False)
        If fault <> 0 OrElse factor Is Nothing Then Return False
        For column As Integer = 0 To score.Length - 1
            If factor(column, column) <= minimumPivot Then Return False
        Next
        stepEstimate = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(factor, score)
        Dim scoreLengthSquared As Double = 0.0
        For column As Integer = 0 To score.Length - 1
            scoreLengthSquared += score(column) * stepEstimate(column)
            stepEstimate(column) /= scale(column)
            If Not Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(stepEstimate(column)) Then Return False
        Next
        scaledScore = Math.Sqrt(scoreLengthSquared)
        Return Global.BESHStatNG.Core.AppInfrastructure.NumericGuards.IsFinite(scaledScore)
    End Function

    ' Prior-weight deviance is the objective whose score is solved by weighted IRLS.
    ' Keep public deviance/likelihood/dispersion reports on their existing row-sum convention.
    Private Function FitObjectiveDeviance(fitted() As Double) As Double
        Dim objective As Double = 0.0
        For i As Integer = 0 To Me.n - 1
            If Me.pWeights(i) <> 0.0 Then objective += Me.pWeights(i) * Me.pFamily.residDev_(Me.y(i), fitted(i))
        Next
        Return objective
    End Function

    ' Coefficient inference retains weighted continuous-family dispersion, independently
    ' of the historical unweighted public reporting scale. Fixed-unit families use 1.
    Friend Function CoefficientInferenceScale() As Double
        If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial OrElse TypeOf pFamily Is Global.BESHStatNG.Core.regression.Poisson OrElse TypeOf pFamily Is Global.BESHStatNG.Core.regression.NegativeBinomial Then Return 1.0
        If pScaleEstimation = "Pearson chisq" Then
            Dim pearson As Double = 0.0
            For i As Integer = 0 To Me.n - 1
                If pWeights(i) <> 0.0 Then pearson += pWeights(i) * (y(i) - mu(i)) ^ 2 / pFamily.Variance(mu(i))
            Next
            Return pearson / Me.DFresid
        ElseIf pScaleEstimation = "Deviance" Then
            Return FitObjectiveDeviance(mu) / Me.DFresid
        End If
        Return ScaleSECoef
    End Function

    ' Power(2) is fitted on the differentiable interior eta > 0. These helpers
    ' implement feasible initialization, step acceptance and a stationarity check
    ' only for this named path; public report definitions remain unchanged.
    Private Function IsBuiltInPower2Fit() As Boolean
        If Me.WlsRidgePenalty > 0.0 OrElse Me.pLink.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Power) Then Return False
        If DirectCast(Me.pLink, Global.BESHStatNG.Core.regression.Power).pwr <> 2.0 Then Return False
        Dim familyType As Type = Me.pFamily.GetType()
        Return familyType Is GetType(Global.BESHStatNG.Core.regression.Gaussian) OrElse familyType Is GetType(Global.BESHStatNG.Core.regression.Gamma) OrElse
               familyType Is GetType(Global.BESHStatNG.Core.regression.Poisson) OrElse familyType Is GetType(Global.BESHStatNG.Core.regression.NegativeBinomial)
    End Function

    Private Function TryPower2Prediction(design As Double(,), beta As Double(),
                                         ByRef eta As Double(,), ByRef means As Double()) As Boolean
        ReDim eta(design.GetLength(0) - 1, 0), means(design.GetLength(0) - 1)
        For i As Integer = 0 To design.GetLength(0) - 1
            Dim value As Double = If(Me.pbOffset, Me.pOffset(i), 0.0)
            For j As Integer = 0 To design.GetLength(1) - 1 : value += design(i, j) * beta(j) : Next
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) OrElse value <= 0.0 Then Return False
            eta(i, 0) = value : means(i) = Math.Sqrt(value)
            Dim variance As Double = Me.pFamily.Variance(means(i))
            Dim derivative As Double = 2.0 * means(i)
            Dim denominator As Double = derivative * derivative * variance
            If Double.IsNaN(denominator) OrElse Double.IsInfinity(denominator) OrElse denominator <= 0.0 Then Return False
            Dim workingWeight As Double = Me.pWeights(i) / denominator
            If Double.IsNaN(workingWeight) OrElse Double.IsInfinity(workingWeight) Then Return False
        Next
        Return True
    End Function

    Private Function Power2StartingCoefficients(design As Double(,), hasIntercept As Boolean,
                                                supplied As Double()) As Double()
        Dim columns As Integer = design.GetLength(1)
        Dim beta(columns - 1) As Double, eta(,) As Double = Nothing, means() As Double = Nothing
        Dim validatedWeight As Double = 0.0
        For i As Integer = 0 To Me.n - 1
            If Double.IsNaN(Me.pWeights(i)) OrElse Double.IsInfinity(Me.pWeights(i)) OrElse Me.pWeights(i) < 0.0 Then Throw New ArgumentException("Power(2) prior weights must be finite and nonnegative.")
            validatedWeight += Me.pWeights(i)
            If Me.pbOffset AndAlso (Double.IsNaN(Me.pOffset(i)) OrElse Double.IsInfinity(Me.pOffset(i))) Then Throw New ArgumentException("Power(2) offsets must be finite.")
            For j As Integer = 0 To columns - 1
                If Double.IsNaN(design(i, j)) OrElse Double.IsInfinity(design(i, j)) Then Throw New ArgumentException("Power(2) design entries must be finite.")
            Next
        Next
        If validatedWeight <= 0.0 OrElse Double.IsInfinity(validatedWeight) Then Throw New ArgumentException("Power(2) requires a finite positive total prior weight.")
        If supplied IsNot Nothing Then
            If supplied.Length <> columns OrElse supplied.Any(Function(v) Double.IsNaN(v) OrElse Double.IsInfinity(v)) Then
                Throw New ArgumentException("Power(2) starting coefficients must be finite and match the design.", NameOf(supplied))
            End If
            beta = DirectCast(supplied.Clone(), Double())
            If Not TryPower2Prediction(design, beta, eta, means) Then
                Throw New ArgumentException("Power(2) starting coefficients must define finite differentiable predictions with eta > 0 for every retained source row.", NameOf(supplied))
            End If
            Return beta
        End If

        Dim weightSum As Double = 0.0, targetMean As Double = 0.0
        For i As Integer = 0 To Me.n - 1
            Dim weight As Double = Me.pWeights(i)
            If Double.IsNaN(weight) OrElse Double.IsInfinity(weight) OrElse weight < 0.0 Then
                Throw New ArgumentException("Power(2) prior weights must be finite and nonnegative.")
            End If
            If weight > 0.0 Then
                Dim nextSum As Double = weightSum + weight
                targetMean += (weight / nextSum) * (Math.Abs(Me.y(i)) - targetMean)
                weightSum = nextSum
            End If
        Next
        If weightSum <= 0.0 OrElse Double.IsInfinity(weightSum) Then
            Throw New ArgumentException("Power(2) requires a finite positive total prior weight.")
        End If
        If targetMean = 0.0 Then targetMean = 1.0 ' An interior seed, never a fitted-mean floor.
        Dim targetEta As Double = targetMean * targetMean
        If Double.IsNaN(targetEta) OrElse Double.IsInfinity(targetEta) OrElse targetEta <= 0.0 Then
            Throw New InvalidOperationException("Power(2) cannot represent a finite interior initialization for this response scale.")
        End If
        If hasIntercept Then
            Dim minimumOffset As Double = 0.0
            If Me.pbOffset Then minimumOffset = Me.pOffset.Min()
            beta(0) = targetEta - minimumOffset
            If TryPower2Prediction(design, beta, eta, means) Then Return beta
        End If

        ' First test exact feasible candidates; a numerical phase-I margin is not
        ' a model restriction and cannot exclude an already feasible narrow interval.
        Array.Clear(beta, 0, beta.Length)
        If TryPower2Prediction(design, beta, eta, means) Then Return beta
        Dim target(Me.n - 1) As Double
        For i As Integer = 0 To Me.n - 1 : target(i) = targetEta - If(Me.pbOffset, Me.pOffset(i), 0.0) : Next
        Try
            Dim leastSquares As Double(,) = FitIrlsWeightedLeastSquares(target, design, Me.pWeights)
            For j As Integer = 0 To columns - 1 : beta(j) = leastSquares(j, 0) : Next
            If TryPower2Prediction(design, beta, eta, means) Then Return beta
        Catch ex As ApplicationException
            ' A singular least-squares seed does not prove domain infeasibility.
        End Try

        ' Deterministic cyclic halfspace projections, with bounded shrinking margin.
        ' Every accepted result is checked against the actual eta > 0 constraints.
        Const machineEpsilon As Double = 0.00000000000000022204460492503131
        Dim margin As Double = 32.0 * machineEpsilon * Math.Max(1.0, targetEta)
        Array.Clear(beta, 0, beta.Length)
        For marginAttempt As Integer = 0 To 31
            For sweep As Integer = 0 To Me.pInnerLoopMaxIter - 1
                CoreServices.Regression.ThrowIfCancellationRequested("Power(2) initialization cancelled.")
                For i As Integer = 0 To Me.n - 1
                    Dim value As Double = If(Me.pbOffset, Me.pOffset(i), 0.0), rowScale As Double = 0.0
                    For j As Integer = 0 To columns - 1
                        value += design(i, j) * beta(j) : rowScale = Math.Max(rowScale, Math.Abs(design(i, j)))
                    Next
                    If rowScale = 0.0 Then
                        If value <= 0.0 Then Throw New InvalidOperationException("Power(2) has no strictly positive-eta prediction for a zero design row with nonpositive offset.")
                        Continue For
                    End If
                    If value < margin Then
                        Dim squaredNorm As Double = 0.0
                        For j As Integer = 0 To columns - 1 : squaredNorm += (design(i, j) / rowScale) ^ 2 : Next
                        Dim correction As Double = ((margin - value) / rowScale) / squaredNorm
                        For j As Integer = 0 To columns - 1 : beta(j) += correction * (design(i, j) / rowScale) : Next
                    End If
                Next
                If TryPower2Prediction(design, beta, eta, means) Then Return beta
            Next
            margin *= 0.5
        Next
        Throw New InvalidOperationException("Power(2) could not certify an interior starting point within bounded phase I. This is not a proof of infeasibility; supply valid starting coefficients. Zero-weight rows do not contribute to the objective, but their retained predictions still require a defined link.")
    End Function

    Private Function Power2ScaledScore(design As Double(,), means As Double()) As Double
        Dim maximum As Double = 0.0
        For j As Integer = 0 To design.GetLength(1) - 1
            Dim score As Double = 0.0, bound As Double = 0.0
            For i As Integer = 0 To Me.n - 1
                If Me.pWeights(i) = 0.0 Then Continue For
                Dim factor As Double = Me.pWeights(i) * design(i, j) / (2.0 * means(i) * Me.pFamily.Variance(means(i)))
                score += factor * (Me.y(i) - means(i))
                bound += Math.Abs(factor) * (Math.Abs(Me.y(i)) + Math.Abs(means(i)))
            Next
            If Double.IsNaN(score) OrElse Double.IsInfinity(score) OrElse Double.IsNaN(bound) OrElse Double.IsInfinity(bound) Then Return Double.PositiveInfinity
            Dim relative As Double = If(bound > 0.0, Math.Abs(score) / bound, If(score = 0.0, 0.0, Double.PositiveInfinity))
            maximum = Math.Max(maximum, relative)
        Next
        Return maximum
    End Function

    Private Function AcceptPower2Step(design As Double(,), accepted As Double(), proposed As Double(),
                                      previousObjective As Double, ByRef eta As Double(,),
                                      ByRef means As Double()) As Double()
        Dim fraction As Double = 1.0
        Const machineEpsilon As Double = 0.00000000000000022204460492503131
        Dim roundingBudget As Double = 32.0 * machineEpsilon * Me.n * Math.Max(1.0, Math.Abs(previousObjective))
        For attempt As Integer = 0 To Me.pInnerLoopMaxIter
            CoreServices.Regression.ThrowIfCancellationRequested("Power(2) line search cancelled.")
            Dim candidate(accepted.Length - 1) As Double, candidateEta(,) As Double = Nothing, candidateMeans() As Double = Nothing
            For j As Integer = 0 To candidate.Length - 1 : candidate(j) = accepted(j) + fraction * (proposed(j) - accepted(j)) : Next
            If TryPower2Prediction(design, candidate, candidateEta, candidateMeans) Then
                Dim objective As Double = FitObjectiveDeviance(candidateMeans)
                If Not Double.IsNaN(objective) AndAlso Not Double.IsInfinity(objective) AndAlso objective <= previousObjective + roundingBudget Then
                    eta = candidateEta : means = candidateMeans : Return candidate
                End If
            End If
            fraction *= 0.5
        Next
        Throw New InvalidOperationException("Power(2) could not accept a finite in-domain weighted-objective step within the bounded line search; convergence is unavailable.")
    End Function

    Private Shared Function HasNonFinite(vals() As Double) As Boolean
        If vals Is Nothing Then Return True
        For i As Integer = 0 To vals.GetUpperBound(0)
            Dim v As Double = vals(i)
            If Double.IsNaN(v) OrElse Double.IsInfinity(v) Then Return True
        Next
        Return False
    End Function

    Private Function CheckResponse(vals() As Double) As Boolean
        ' Returns TRUE if values are OUTSIDE the valid range (i.e., response check FAILED).
        ' Does NOT throw. Throwing should be handled by the caller after step-halving attempts.
        If vals Is Nothing OrElse vals.Length = 0 Then Return True

        If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
            For i As Integer = 0 To vals.GetUpperBound(0)
                Dim v As Double = vals(i)
                If Double.IsNaN(v) OrElse Double.IsInfinity(v) OrElse v < 0.0 OrElse v > 1.0 Then
                    Return True
                End If
            Next
            Return False
        End If

        If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Poisson OrElse TypeOf pFamily Is Global.BESHStatNG.Core.regression.NegativeBinomial Then
            For i As Integer = 0 To vals.GetUpperBound(0)
                Dim v As Double = vals(i)
                If Double.IsNaN(v) OrElse Double.IsInfinity(v) OrElse v < 0.0 Then
                    Return True
                End If
            Next
            Return False
        End If

        If TypeOf pFamily Is Gamma Then Return HasNonFinite(vals) OrElse vals.Any(Function(value) value <= 0.0R)
        Return HasNonFinite(vals)
    End Function

    ' Validates FITTED VALUES (mu), not the raw response y.
    ' For binomial, mu must be strictly inside (0,1) (R behaves this way).
    Private Function CheckMu(vals() As Double) As Boolean
        If vals Is Nothing OrElse vals.Length = 0 Then Return True

        If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Then
            Const epsMu As Double = 0.000000000001
            For i As Integer = 0 To vals.GetUpperBound(0)
                Dim v As Double = vals(i)
                If Double.IsNaN(v) OrElse Double.IsInfinity(v) Then Return True
                If v <= epsMu OrElse v >= 1.0 - epsMu Then Return True
            Next
            Return False
        End If

        If TypeOf pFamily Is Global.BESHStatNG.Core.regression.Poisson OrElse TypeOf pFamily Is Global.BESHStatNG.Core.regression.NegativeBinomial Then
            For i As Integer = 0 To vals.GetUpperBound(0)
                Dim v As Double = vals(i)
                If Double.IsNaN(v) OrElse Double.IsInfinity(v) OrElse v < 0.0 Then Return True
            Next
            Return False
        End If

        ' Gaussian etc: only finite is required
        Return HasNonFinite(vals)
    End Function


    Protected Friend Function computeVarCovar(Optional bForceRecalculate As Boolean = False) As Double(,)
        'Call this once IRLS is done
        Dim xv(n - 1, p - 1) As Double

        If Not pbVarCovarComputed Or bForceRecalculate Then
            For j = 0 To p - 1
                For i = 0 To n - 1
                    xv(i, j) = Math.Sqrt(Me.pFinalWeights(i)) * Me.x(i, j)
                Next
            Next
            pVarCovar = hessian(x, Me.pFinalWeights)
            pbVarCovarComputed = True
            Return pVarCovar
        Else
            Return pVarCovar
        End If
    End Function

    Private Function hessian(x(,) As Double, V() As Double) As Double(,)
        ' For finite full-rank unpenalized designs, invert information through the
        ' weighted-design singular values rather than squaring its conditioning in X'VX.
        If Me.WlsRidgePenalty <= 0.0 Then
            Dim weightedDesign(x.GetLength(0) - 1, x.GetLength(1) - 1) As Double
            Dim finiteNonnegative As Boolean = True
            For i As Integer = 0 To x.GetLength(0) - 1
                If V(i) < 0.0 OrElse Double.IsNaN(V(i)) OrElse Double.IsInfinity(V(i)) Then finiteNonnegative = False
                Dim rootWeight As Double = Math.Sqrt(Math.Max(0.0, V(i)))
                For j As Integer = 0 To x.GetLength(1) - 1
                    weightedDesign(i, j) = rootWeight * x(i, j)
                    If Double.IsNaN(weightedDesign(i, j)) OrElse Double.IsInfinity(weightedDesign(i, j)) Then finiteNonnegative = False
                Next
            Next
            If finiteNonnegative Then
                Try
                    Dim svd = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.DecomposeSvd(weightedDesign)
                    Dim largest As Double = svd.SingularValues.Max()
                    Const machineEpsilon As Double = 0.00000000000000022204460492503131
                    Dim threshold As Double = machineEpsilon * Math.Max(x.GetLength(0), x.GetLength(1)) * largest
                    Dim fullRank As Boolean = largest > 0.0 AndAlso Not Double.IsInfinity(largest)
                    For Each singular As Double In svd.SingularValues
                        If Double.IsNaN(singular) OrElse Double.IsInfinity(singular) OrElse singular <= threshold Then fullRank = False
                    Next
                    If fullRank Then
                        Dim covariance(x.GetLength(1) - 1, x.GetLength(1) - 1) As Double
                        Dim finiteCovariance As Boolean = True
                        For i As Integer = 0 To covariance.GetLength(0) - 1
                            For j As Integer = 0 To covariance.GetLength(1) - 1
                                For k As Integer = 0 To svd.SingularValues.Length - 1
                                    covariance(i, j) += (svd.V(i, k) / svd.SingularValues(k)) * (svd.V(j, k) / svd.SingularValues(k))
                                Next
                                If Double.IsNaN(covariance(i, j)) OrElse Double.IsInfinity(covariance(i, j)) Then finiteCovariance = False
                            Next
                        Next
                        If finiteCovariance Then Return covariance
                    End If
                Catch ex As ApplicationException
                    ' Retain the historical information inversion fallback if this
                    ' mathematical factorization fails; cancellation and other failures propagate.
                End Try
            End If
        End If
        ' Existing ridge and rank-deficient/pseudoinverse policy is unchanged.
        Dim xtwx As Double(,) = BuildWeightedCrossProduct(x, V)
        ApplyWlsRidgePenalty(xtwx)
        Return Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(xtwx, "CHOL")
    End Function

    Private Function FitIrlsWeightedLeastSquares(endog() As Double, exog(,) As Double, weights() As Double) As Double(,)
        If Me.WlsRidgePenalty <= 0.0 Then Return Global.BESHStatNG.Core.Matrix.MatrixStatisticsCore.FitWeightedLeastSquares(endog, exog, weights)

        Dim xtwx As Double(,) = BuildWeightedCrossProduct(exog, weights)
        Dim xtwy() As Double = BuildWeightedCrossProductResponse(exog, endog, weights)
        ApplyWlsRidgePenalty(xtwx)

        Dim ifault As Integer = 0
        Dim chol As Double(,) = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(xtwx, ifault, False)
        If ifault <> 0 Then
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("Ridge WLS normal equations were Not positive definite; retrying with a larger numerical ridge.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
            For j As Integer = 0 To xtwx.GetUpperBound(0)
                xtwx(j, j) += Math.Max(Me.WlsRidgePenalty, 0.00000001) * 100.0
            Next
            ifault = 0
            chol = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(xtwx, ifault, True)
        End If

        Dim beta() As Double = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(chol, xtwy)
        Dim invInfo As Double(,) = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(xtwx, "CHOL")
        Dim out(beta.Length - 1, 1) As Double
        For j As Integer = 0 To beta.Length - 1
            out(j, 0) = beta(j)
            out(j, 1) = Math.Sqrt(Math.Max(0.0, invInfo(j, j)))
        Next
        Return out
    End Function

    Private Function BuildWeightedCrossProduct(exog(,) As Double, weights() As Double) As Double(,)
        Dim nRows As Integer = exog.GetLength(0)
        Dim nCols As Integer = exog.GetLength(1)
        Dim xtwx(nCols - 1, nCols - 1) As Double

        For j As Integer = 0 To nCols - 1
            For k As Integer = j To nCols - 1
                Dim s As Double = 0.0
                For i As Integer = 0 To nRows - 1
                    Dim w As Double = If(weights(i) > 0.0, weights(i), 0.0)
                    s += exog(i, j) * w * exog(i, k)
                Next
                xtwx(j, k) = s
                xtwx(k, j) = s
            Next
        Next
        Return xtwx
    End Function

    Private Function BuildWeightedCrossProductResponse(exog(,) As Double, endog() As Double, weights() As Double) As Double()
        Dim nRows As Integer = exog.GetLength(0)
        Dim nCols As Integer = exog.GetLength(1)
        Dim xtwy(nCols - 1) As Double

        For j As Integer = 0 To nCols - 1
            Dim s As Double = 0.0
            For i As Integer = 0 To nRows - 1
                Dim w As Double = If(weights(i) > 0.0, weights(i), 0.0)
                s += exog(i, j) * w * endog(i)
            Next
            xtwy(j) = s
        Next

        Return xtwy
    End Function

    Private Sub ApplyWlsRidgePenalty(ByRef xtwx(,) As Double)
        If Me.WlsRidgePenalty <= 0.0 OrElse xtwx Is Nothing Then Return

        For j As Integer = 0 To xtwx.GetUpperBound(0)
            If ShouldApplyWlsRidgeToColumn(j) Then xtwx(j, j) += Me.WlsRidgePenalty
        Next
    End Sub

    Private Function ShouldApplyWlsRidgeToColumn(columnIndex As Integer) As Boolean
        If Me.WlsRidgePenalty <= 0.0 Then Return False
        If Me.WlsRidgeExcludeIntercept AndAlso Me.pbIntercept AndAlso columnIndex = 0 Then Return False
        Return True
    End Function

    Private Function PoissonTestProbability(statistic As Double, df As Integer) As Double
        If Not pbConverged OrElse HasNonunitPoissonPriors OrElse bSeparation OrElse bQuasiSeparation Then Return Double.NaN
        Return Global.BESHStatNG.Core.regression.PoissonLogDiagnostics.Survival(statistic, df)
    End Function

    Private Shared Function PoissonReportCell(value As Double) As Object
        If Not Global.BESHStatNG.Core.regression.PoissonLogDiagnostics.Finite(value) Then Return Nothing
        Return value
    End Function

    Private Sub QualifyPoissonModelSummary(nullMeans() As Double)
        Dim values = results.ModelTableVals, labels = results.ModelTableLabels
        For index As Integer = 6 To 8
            values(index, 2) = PoissonReportCell(CDbl(values(index, 2)))
        Next
        If Not HasNonunitPoissonPriors Then Return
        labels(2) = "Null deviance (descriptive unweighted row sum)"
        labels(3) = "Residual deviance (descriptive unweighted row sum)"
        labels(4) = "Log likelihood (descriptive unweighted row sum)"
        labels(6) = "LR inference unavailable (nonunit prior weights)"
        labels(7) = "Residual deviance (descriptive unweighted row sum; GOF p unavailable)"
        labels(8) = "Pearson statistic (descriptive unweighted row sum; GOF p unavailable)"
        labels(9) = "Deviance ratio pseudo R-squared (descriptive unweighted)"
        values(4, 0) = PoissonReportCell(ReadLogLikelihoodCore())
        values(6, 0) = Nothing
        values(6, 1) = Nothing
        ' Descriptive rows use the actual reported means. The legacy deviance
        ' values used by the fitting and unit-weight tests stay untouched.
        Dim nullSum = Global.BESHStatNG.Core.regression.PoissonLogDiagnostics.RowSum(y, nullMeans, True)
        Dim residualSum = Global.BESHStatNG.Core.regression.PoissonLogDiagnostics.RowSum(y, mu, True)
        values(2, 0) = PoissonReportCell(nullSum)
        values(3, 0) = PoissonReportCell(residualSum)
        values(7, 0) = PoissonReportCell(residualSum)
        values(8, 0) = PoissonReportCell(Global.BESHStatNG.Core.regression.PoissonLogDiagnostics.RowSum(y, mu, False))
        values(9, 0) = If(nullSum > 0.0R AndAlso Global.BESHStatNG.Core.regression.PoissonLogDiagnostics.Finite(nullSum),
                          PoissonReportCell(1.0R - residualSum / nullSum), Nothing)
        For index As Integer = 10 To 12
            values(index, 0) = Nothing
        Next
    End Sub

    Protected Friend Sub Residuals()
        'call this sub only after we have parameters estimated
        Dim xv(n - 1, p - 1) As Double
        ReDim pRaw_res(n - 1), pPearsChisq_res(n - 1), pDeviance_res(n - 1), pCookDistance(n - 1)
        ReDim pLeverage(n - 1), pStPearsChisq_res(n - 1), pStDeviance_res(n - 1)

        Dim poisson = UsesPoissonLogReporting
        For i = 0 To n - 1
            If probitRows IsNot Nothing Then
                pRaw_res(i) = probitRows(i).RawResidual(y(i))
                pPearsChisq_res(i) = probitRows(i).PearsonResidual(y(i))
                pDeviance_res(i) = Math.Sign(pRaw_res(i)) * Math.Sqrt(-2.0R * probitRows(i).LogLikelihood(y(i)))
            Else
                pRaw_res(i) = Me.y(i) - Me.mu(i)
                pPearsChisq_res(i) = pRaw_res(i) / Math.Sqrt(pFamily.Variance(mu(i)))
                pDeviance_res(i) = If(poisson, Global.BESHStatNG.Core.regression.PoissonLogDiagnostics.SignedDeviance(Me.y(i), mu(i)),
                                     pFamily.residDev(Me.y(i), mu(i)))
            End If
        Next

        'Compute Leverage - diagonals of the Hat matrix H
        For j = 0 To p - 1
            For i = 0 To n - 1
                xv(i, j) = Math.Sqrt(Me.pFinalWeights(i)) * x(i, j)
            Next
        Next
        ' NONSHIPPING: only diag(Xv Cov Xv') is needed. Preserve the original
        ' first Multiply and each diagonal dot-product summation order exactly.
        ' O(n*p) storage and O(n*p^2) work; never materialize an n-by-n matrix.
        Dim weightedCovariance = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(xv, VarCovar)
        For i = 0 To n - 1
            Dim diagonal As Double = 0.0R
            For k As Integer = 0 To p - 1
                diagonal += weightedCovariance(i, k) * xv(i, k)
            Next
            pLeverage(i) = diagonal 'Leverage
            If poisson Then Continue For
            pStPearsChisq_res(i) = pPearsChisq_res(i) / Math.Sqrt(1.0 - pLeverage(i)) 'Std Pearson
            pStDeviance_res(i) = pDeviance_res(i) / Math.Sqrt(1.0 - pLeverage(i)) 'Std Deviance
            pCookDistance(i) = ((1.0 / p) * (pLeverage(i) / (1.0 - pLeverage(i))) * pStPearsChisq_res(i) ^ 2) / ScaleSECoef
        Next
        If poisson Then CompletePoissonInfluence()
    End Sub

    Private Sub CompletePoissonInfluence()
        Dim leverage() As Double = Nothing
        Dim complement() As Global.BESHStatNG.Core.regression.LinearModelNumber = Nothing
        Dim projected = Global.BESHStatNG.Core.regression.PoissonLogDiagnostics.TryProjection(x, pFinalWeights, leverage, complement)
        ' Keep the covariance check. A reliable orthogonal projection alone does
        ' not qualify the unchanged inverse-information calculation for writing.
        poissonProjectionInvalid = Not projected
        poissonUnresolvedComplement = False
        Const boundRoundoff As Double = 3.552713678800501E-15R
        Dim trace As Double = 0.0R
        For i As Integer = 0 To n - 1
            Dim old = pLeverage(i)
            trace += old
            If Not Global.BESHStatNG.Core.regression.PoissonLogDiagnostics.Finite(old) OrElse old < -boundRoundoff OrElse old > 1.0R + boundRoundoff Then poissonProjectionInvalid = True
            If projected AndAlso Math.Abs(old - leverage(i)) > 0.000001R Then poissonProjectionInvalid = True
        Next
        If Math.Abs(trace - p) > 0.000001R * p Then poissonProjectionInvalid = True

        For i As Integer = 0 To n - 1
            pLeverage(i) = If(projected, leverage(i), Double.NaN)
            pStPearsChisq_res(i) = Double.NaN
            pStDeviance_res(i) = Double.NaN
            pCookDistance(i) = Double.NaN
            If Not projected Then Continue For
            Dim gap = complement(i).Value
            If gap = 0.0R Then
                poissonUnresolvedComplement = True
                Continue For
            End If
            If poissonProjectionInvalid Then Continue For
            Dim root = Math.Sqrt(gap)
            pStPearsChisq_res(i) = pPearsChisq_res(i) / root
            pStDeviance_res(i) = pDeviance_res(i) / root
            Dim scaled = (pPearsChisq_res(i) * Math.Sqrt(pLeverage(i) / p)) / gap
            pCookDistance(i) = scaled * scaled
        Next
    End Sub

    Friend Function TryGetHosmerLemeshowReport(ByRef groups As Double(,), ByRef statistic As Double,
                                              ByRef degreesOfFreedom As Integer, ByRef probability As Double) As Boolean
        If Me.pHosmerLemeshowTab Is Nothing OrElse Me.pHosmerLemeshowTest Is Nothing Then Return False
        groups = DirectCast(Me.pHosmerLemeshowTab.Clone(), Double(,))
        statistic = Me.pHosmerLemeshowTest.TestStatistics1
        degreesOfFreedom = CInt(Me.pHosmerLemeshowTest.DF1)
        probability = Me.pHosmerLemeshowTest.Pvalue
        Return True
    End Function

    Private Sub HosmerLemeshowTest()
        'Fit Hosmer Lemeshow Goodness of Fit test
        'Computed as described in Hosmer, Lemeshow Applied Logistic Regression, 3rd ed. page 170 STATA
        Dim sharedBins = Global.BESHStatNG.Core.regression.BinaryClassificationCore.BuildPercentileCutpointBins(mu, 10)

        Dim results = sharedBins.Select(Function(b) New With {.Bin = b.BinIndex,
                                                              .Cut = b.CutUpper,
                                                              .SuccessObs = b.Indices.Count(Function(idx) y(idx) > 0),
                                                              .FailureObs = b.Indices.Count(Function(idx) y(idx) = 0),
                                                              .SuccessExp = b.Indices.Sum(Function(idx) mu(idx)),
                                                              .FailureExp = b.Indices.Count() - b.Indices.Sum(Function(idx) mu(idx))}).ToList()

        pHosmerLemeshowTest.TestStatistics1 = results.Sum(
                    Function(r)
                        Dim s As Double = 0.0
                        If r.SuccessExp > 0 Then s += (r.SuccessObs - r.SuccessExp) ^ 2 / r.SuccessExp
                        If r.FailureExp > 0 Then s += (r.FailureObs - r.FailureExp) ^ 2 / r.FailureExp
                        Return s
                    End Function)

        ' DF and p-value
        pHosmerLemeshowTest.DF1 = Math.Max(0, results.Count - 2)
        If pHosmerLemeshowTest.DF1 > 0 Then
            pHosmerLemeshowTest.Pvalue = 1.0 - Global.BESHStatNG.Core.distributions.ChiSquareCDF(pHosmerLemeshowTest.TestStatistics1, Convert.ToDouble(pHosmerLemeshowTest.DF1))
        Else
            pHosmerLemeshowTest.Pvalue = Double.NaN
        End If

        'Create table For Hosmer Lemeshow test (see Hosmer Lemeshow, Applied Logistic regression table 5.1
        ReDim pHosmerLemeshowTab(results.Count - 1, 6)
        For i As Integer = 0 To results.Count - 1
            Dim r = results(i)
            pHosmerLemeshowTab(i, 0) = r.Bin
            pHosmerLemeshowTab(i, 1) = r.Cut
            pHosmerLemeshowTab(i, 2) = r.SuccessObs
            pHosmerLemeshowTab(i, 3) = r.SuccessExp
            pHosmerLemeshowTab(i, 4) = r.FailureObs
            pHosmerLemeshowTab(i, 5) = r.FailureExp
            pHosmerLemeshowTab(i, 6) = r.SuccessObs + r.FailureObs
        Next
    End Sub
End Class
