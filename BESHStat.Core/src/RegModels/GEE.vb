Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports System.Diagnostics
Imports BESHStatNG.Core.AppInfrastructure

''' <summary>
''' Fits a marginal regression model for clustered/longitudinal data using
''' <b>Generalized Estimating Equations (GEE)</b>.
''' </summary>
''' <remarks>
''' <para>
''' This class estimates regression parameters <c>β</c> for a generalized linear mean model while allowing
''' for within-cluster correlation via a user-supplied working covariance structure (<see cref="regression.GEEcovStruct"/>).
''' </para>
'''
''' <h3>Mean model</h3>
''' <para>
''' For observation <c>j</c> in cluster <c>i</c>:
''' </para>
''' <para>
''' <c>ηᵢⱼ = xᵢⱼᵀ β + oᵢⱼ</c>  (optionally includes offset <c>oᵢⱼ</c>)
''' </para>
''' <para>
''' <c>μᵢⱼ = g⁻¹(ηᵢⱼ)</c> where <c>g</c> is the link (<see cref="regression.Link"/>).
''' </para>
'''
''' <h3>Working covariance</h3>
''' <para>
''' Let <c>yᵢ</c> and <c>μᵢ</c> be the response and mean vectors for cluster <c>i</c> with size <c>mᵢ</c>.
''' The working covariance is typically of the form:
''' </para>
''' <para>
''' <c>Vᵢ = φ Aᵢ^(1/2) R(α) Aᵢ^(1/2)</c>
''' </para>
''' <para>
''' where <c>Aᵢ</c> is diagonal with entries <c>Var(μᵢⱼ)</c> (as defined by the family),
''' <c>R(α)</c> is the working correlation matrix parameterized by association parameters <c>α</c>,
''' and <c>φ</c> is a scale/dispersion parameter.
''' </para>
'''
''' <h3>Estimating equation (score)</h3>
''' <para>
''' The GEE score is:
''' </para>
''' <para>
''' <c>U(β) = Σᵢ Dᵢᵀ Vᵢ⁻¹ (yᵢ − μᵢ) = 0</c>
''' </para>
''' <para>
''' with derivative matrix:
''' </para>
''' <para>
''' <c>Dᵢ = ∂μᵢ/∂β = diag(dμ/dη) Xᵢ</c>.
''' </para>
'''
''' <h3>Parameter update used here</h3>
''' <para>
''' This implementation uses a Fisher-scoring / IRLS-like step:
''' </para>
''' <para>
''' <c>β(new) = β(old) + (B)⁻¹ U</c>
''' </para>
''' <para>
''' where <c>B = Σᵢ Dᵢᵀ Vᵢ⁻¹ Dᵢ</c> and <c>U = Σᵢ Dᵢᵀ Vᵢ⁻¹ (yᵢ − μᵢ)</c>.
''' </para>
'''
''' <h3>Covariance of β</h3>
''' <para>
''' Model-based (naive): <c>Var_naive(β̂) = φ B⁻¹</c>
''' </para>
''' <para>
''' Robust (sandwich): <c>Var_robust(β̂) = B⁻¹ C B⁻¹</c>, where
''' <c>C = Σᵢ uᵢ uᵢᵀ</c> and <c>uᵢ = Dᵢᵀ Vᵢ⁻¹ (yᵢ − μᵢ)</c>.
''' </para>
''' <para>
''' Optional bias-reduced sandwich covariance is also available (Mancl–DeRouen-style),
''' matching your <c>ComputeBScovMat</c> implementation.
''' </para>
'''
''' <h3>Data layout expectations</h3>
''' <para>
''' <see cref="data"/> assumes the response variable is stored in column 0 of <c>pData</c>.
''' Columns 1..(p−1) are predictors. An intercept column is added internally.
''' Clusters are defined by the <c>repeat()</c> array (e.g., subject id).
''' </para>
''' <para>
''' The existing <see cref="data"/> signature retains an automatic intercept;
''' <see cref="SetDataWithDesign"/> also admits a real predictor-only design.
''' Positive nonunit case weights use <c>K = Dᵀ V0⁻¹ W</c>, <c>U = Σ K r</c>,
''' and the generally nonsymmetric <c>B = Σ K D</c>, with V0 unscaled.
''' Robust and adjusted-score covariance use <c>B⁻¹ M B⁻ᵀ</c>.
''' Weighted model covariance assumes actual residual covariance <c>Σ = φ V0</c>;
''' weights do not redefine it as an analytic or frequency-weight variance.
''' Weighted QIC/QICu are explicitly unavailable. Unit/default requests retain
''' the existing unweighted arithmetic and criterion definitions.
''' </para>
''' </remarks>
Public Class GEE

    Private pLink As Global.BESHStatNG.Core.regression.Link
    Private pFamily As Global.BESHStatNG.Core.regression.Family
    Private pCovStruct As Global.BESHStatNG.Core.regression.GEEcovStruct

    Private pData(,) As Double 'It is assumed that response varaible is in the 1st column
    Private pOffset() As Double ', pOffsetUntrunsformed() As Double
    Private pbOffset As Boolean
    Private pWeights() As Double
    Private pbWeights As Boolean
    Private pIncludeIntercept As Boolean = True
    Private pHasNonUnitWeights As Boolean
    Private pWeightNormalization As Double = 1.0
    Private pAdmittedObservationCount As Integer
    Private pExcludedZeroWeightRowIds() As Integer = New Integer() {}
    Private pWeightLi As New List(Of Double())
    Private pDiagnostics As New List(Of String)
    Private pWeightedBreadConditionMaximum As Double
    Private pWeightedJacobianConditionMaximum As Double
    Private pWeightedFinalScore As Double = Double.NaN
    Private pWeightedFinalMoment As Double = Double.NaN
    Private pWeightedAssociationState As Global.BESHStatNG.Core.regression.WeightedAssociationState
    Private pWeightedCorrelationBudget As Global.BESHStatNG.Core.regression.WeightedCorrelationWorkBudget

    Friend NotInheritable Class WeightedNumericalException
        Inherits InvalidOperationException
        Friend Sub New(message As String, Optional cause As Exception = Nothing)
            MyBase.New(message, cause)
        End Sub
    End Class

    Private Function MeanStepFailure(message As String) As InvalidOperationException
        If pHasNonUnitWeights Then Return New WeightedNumericalException(message)
        Return New InvalidOperationException(message)
    End Function

    ''' <summary>Whether the effective fitted design automatically includes one intercept column.</summary>
    Public ReadOnly Property Converged As Boolean
        Get
            Return pConverged
        End Get
    End Property

    Public ReadOnly Property IncludeIntercept As Boolean
        Get
            Return pIncludeIntercept
        End Get
    End Property

    ''' <summary>Whether at least one effective positive case weight differs from one.</summary>
    Public ReadOnly Property HasNonUnitWeights As Boolean
        Get
            Return pHasNonUnitWeights
        End Get
    End Property

    ''' <summary>True only for a nonunit-weight built-in AR request whose working axis is observed positions.</summary>
    Public ReadOnly Property WorkingCorrelationUsesObservationPositions As Boolean
        Get
            Return pHasNonUnitWeights AndAlso pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Autoregressive)
        End Get
    End Property

    Friend ReadOnly Property IsWeightedFullCorrelationRequest As Boolean
        Get
            Return pHasNonUnitWeights AndAlso (pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Autoregressive) OrElse pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Toeplitz) OrElse pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Unstructured))
        End Get
    End Property

    Friend ReadOnly Property WeightedArParameter As Double
        Get
            If pWeightedAssociationState Is Nothing Then Throw New InvalidOperationException("No current weighted working-association state is available.")
            Return pWeightedAssociationState.ArParameter
        End Get
    End Property

    Friend Function WeightedFullGlobalMatrix(raw As Boolean) As Double(,)
        If pWeightedAssociationState Is Nothing OrElse pCachedMeans.Count = 0 Then Return Nothing
        Return pWeightedAssociationState.GlobalMatrix(raw)
    End Function

    Friend Function WeightedFullClusterMatrix(group As Integer) As Double(,)
        If pWeightedAssociationState Is Nothing Then Return Nothing
        Return pWeightedAssociationState.ClusterMatrix(group)
    End Function

    Friend Sub SolveWeightedFullWorking(group As Integer, stDev() As Double, design(,) As Double, residual() As Double,
                                        ByRef solvedDesign(,) As Double, ByRef solvedResidual() As Double)
        Dim correlation(,) As Double = WeightedFullClusterMatrix(group)
        If correlation Is Nothing Then Throw New WeightedNumericalException("The current dense weighted working block is unavailable; no unweighted solve was substituted.")
        Dim fault As Integer = 0
        Dim lower(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(correlation, fault, False)
        If fault <> 0 OrElse Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(lower) Then Throw New WeightedNumericalException("The actual effective weighted working block did not establish a finite Cholesky solve; no additional repair was substituted.")
        solvedDesign = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(lower, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(design, stDev)), stDev)
        solvedResidual = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(lower, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(residual, stDev)), stDev)
    End Sub

    ''' <summary>Rows received by the current Core setter before its zero-weight exclusion; upstream host admission counts are separate.</summary>
    Public ReadOnly Property AdmittedObservationCount As Integer
        Get
            Return pAdmittedObservationCount
        End Get
    End Property

    ''' <summary>A detached copy of source row identifiers excluded by the current Core setter because their case weight is zero.</summary>
    Public ReadOnly Property ExcludedZeroWeightRowIds As Integer()
        Get
            Return DirectCast(pExcludedZeroWeightRowIds.Clone(), Integer())
        End Get
    End Property

    ''' <summary>Sum of original positive effective case weights, separately from row and cluster counts.</summary>
    Public ReadOnly Property SumOfWeights As Double
        Get
            Return If(pWeights Is Nothing, 0.0, pWeights.Sum())
        End Get
    End Property

    ''' <summary>A detached current-fit diagnostic snapshot, including availability, numerical route, working-matrix repair and bounded-work status.</summary>
    ''' <remarks>Encountered condition bounds include numerical trial solves; final score/moment residuals describe the retained current point. No uniqueness or survey-coverage claim is implied.</remarks>
    Public ReadOnly Property Diagnostics As String()
        Get
            Dim snapshot As New List(Of String)(pDiagnostics)
            If pHasNonUnitWeights AndAlso pCachedMeans.Count > 0 Then snapshot.Add("Weighted bread maximum encountered infinity-norm condition bound=" & pWeightedBreadConditionMaximum.ToString("R", System.Globalization.CultureInfo.InvariantCulture) & "; every completed weighted solve requires finite full numerical rank and a backward-error check.")
            If pWeightedJacobianConditionMaximum > 0.0 Then snapshot.Add("Weighted score/coupled Jacobian maximum encountered infinity-norm condition bound=" & pWeightedJacobianConditionMaximum.ToString("R", System.Globalization.CultureInfo.InvariantCulture) & "; general scaled solve, no covariance ridge or pseudoinverse.")
            If pHasNonUnitWeights AndAlso pCachedMeans.Count > 0 Then
                Dim associationStatus As String = If(pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Independence), "not applicable (Independence)", pWeightedFinalMoment.ToString("R", System.Globalization.CultureInfo.InvariantCulture))
                If pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Exchangable) AndAlso pClusterSize.Max() <= 1 Then associationStatus = "unavailable (association unidentified with all-singleton clusters)"
                If pWeightedAssociationState IsNot Nothing AndAlso pWeightedAssociationState.AssociationCount = 0 Then associationStatus = "unavailable (one-position identity working convention; no identified association)"
                snapshot.Add("Current normalized weighted score residual=" & pWeightedFinalScore.ToString("R", System.Globalization.CultureInfo.InvariantCulture) & "; current association-moment residual=" & associationStatus & ".")
                If pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Exchangable) Then
                    If pClusterSize.Max() <= 1 Then
                        snapshot.Add("Weighted Exchangeable association is unidentified: all effective clusters are singletons. Effective rho=0 and identity working blocks are conventions, not an estimated association.")
                    Else
                        snapshot.Add(DirectCast(pCovStruct, Global.BESHStatNG.Core.regression.Exchangable).WeightedAssociationDiagnostic)
                    End If
                End If
            End If
            If pWeightedAssociationState IsNot Nothing AndAlso pCachedMeans.Count > 0 Then snapshot.AddRange(pWeightedAssociationState.DiagnosticSnapshot())
            Return snapshot.ToArray()
        End Get
    End Property

    Friend Function ClusterObservationWeights(index As Integer) As Double()
        Return pWeightLi(index).Select(Function(value) value / pWeightNormalization).ToArray()
    End Function

    Private Function NumericalWeight(group As Integer, row As Integer) As Double
        Return pWeightLi(group)(row) / pWeightNormalization
    End Function

    Private Function NumericalWeightSum(group As Integer) As Double
        Dim total As Double = 0.0
        For row As Integer = 0 To pWeightLi(group).Length - 1 : total += NumericalWeight(group, row) : Next
        Return total
    End Function

    Friend Sub AddDiagnostic(message As String)
        If Not pDiagnostics.Contains(message) Then pDiagnostics.Add(message)
    End Sub
    Private pVarNames() As String
    Private pClusterIdVarName As String = String.Empty
    Private pTimeVarName As String = String.Empty
    Private pOffsetVarName As String = String.Empty
    Private pWeightsVarName As String = String.Empty
    Private pRowNums() As Integer
    Private pRepeats() As Object 'variable data specifying repeats (e.g. subjid in longitudinal data)
    Private pTimeRaw() As Double 'time variable (i.e. within cluster ordering variable)
    Private pbMissingTime As Boolean = False '.True. if time variable was not provided
    Private pNoGroup As Integer
    Private pGroupLabels() As String
    Friend pEndogLi As New List(Of Double()) 'Core covariance structures borrow internal views; public queries copy.
    Private pExogLi As New List(Of Double(,)) 'list of independent variable(s) arrays corresponding to the cluster structure
    Private pOffsetLi As New List(Of Double()) 'list of offset variable arrays corresponding to the cluster structure
    Friend pTimeLi As New List(Of Double())
    Friend pCachedMeans As New List(Of (Double(), Double(,)))
    Private pClusterSize() As Integer

    Private pEps As Double = 0.00000001
    Private pMaxiter As Integer = 20
    Private pAlpha As Double = 0.05 'significance level
    Private pbUseP As Boolean = False
    Private pScalingFactor As Double = 1.0
    Private pStdErrType As String = "Robust"
    Private pScaleType As Integer = 0 '0 means None. Otherwise provide a value of the scale parameter
    Private CompTime As Double
    Friend pUniqueTimesDict As New Dictionary(Of Double, Integer)
    Private pGroupIndices As New Dictionary(Of String, Integer())

    Private n As Integer
    Private p As Integer 'number of independent variables/Exogs including intercept
    Private pDFmodel As Integer
    Private pDFresid As Integer
    Private pScale As Double
    Private pQL As Double 'The quasi-likelihood value
    Private pQIC As Double 'A QIC that can be used to compare the mean and covariance structures of the model.
    Private pQICu As Double 'A simplified QIC that can be used to compare mean structures but not covariance structures
    Private pIndependenceNaiveVarCovar(,) As Double 'needed for QIC
    Private pClusterScoreRank As Integer = 0

    Public ReadOnly Property ClusterScoreNumericRank As Integer
        Get
            Return pClusterScoreRank
        End Get
    End Property

    Public ReadOnly Property StationaryRobustRankUpperBound As Integer
        Get
            Return Math.Max(0, Math.Min(p, pNoGroup - 1))
        End Get
    End Property

    Public ReadOnly Property FullRankRobustJointInferenceAvailable As Boolean
        Get
            Return pCovarianceAvailable AndAlso pConverged AndAlso pNoGroup > p AndAlso pClusterScoreRank = p AndAlso
                pCovRobust IsNot Nothing AndAlso Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(pCovRobust)
        End Get
    End Property

    ' A raw sandwich may be useful for a scalar estimable contrast even when the
    ' full p-dimensional Wald system is singular. Never silently pseudoinvert it.
    Public Function TryGetFullRankRobustJointCovariance(ByRef covariance As Double(,)) As Boolean
        covariance = Nothing
        If Not FullRankRobustJointInferenceAvailable Then Return False
        covariance = DirectCast(pCovRobust.Clone(), Double(,))
        Return True
    End Function

    Private pCovRobust(,) As Double
    Private pCovNaive(,) As Double
    Private pCovBiasCorr(,) As Double
    Private pCovarianceAvailable As Boolean = False
    Private pItInfo(,) As Double
    Private pConverged As Boolean = False
    Private pItration As Integer = 0

    ''' <summary>
    ''' Holds fitted model results (coefficients, standard errors, diagnostics tables, etc.).
    ''' Populated after <see cref="Fit"/> completes.
    ''' </summary>
    ''' <remarks>
    ''' This instance is created inside <see cref="Fit"/> and then filled with coefficient estimates,
    ''' standard errors (according to the selected covariance type), convergence metadata, QIC/QICu,
    ''' and other model diagnostics.
    ''' </remarks>
    Public results As LMresult

    ''' <summary>
    ''' If <c>True</c>, <see cref="wrapResults"/> will include an iteration trace table
    ''' (parameter values and the convergence criterion per iteration).
    ''' </summary>
    Public bIterationDetails As Boolean = False

    ''' <summary>
    ''' If <c>True</c>, <see cref="Fit"/> will compute residual arrays via <c>ComputeResiduals</c>.
    ''' </summary>
    Public bComputeResiduals As Boolean = False

    ''' <summary>
    ''' Optional starting parameter vector <c>β₀</c> used when <see cref="Fit"/> is called with
    ''' <c>bStartParams:=True</c>.
    ''' </summary>
    ''' <remarks>
    ''' Expected length is <see cref="Nparams"/> (including the intercept).
    ''' If not provided (or if <c>bStartParams</c> is False), starting values are obtained by fitting
    ''' a corresponding GLM under independence via <c>GetStartParams</c>.
    ''' </remarks>
    Private pSuppliedStartReportSnapshot() As Double = Nothing
    Public startParams() As Double = Nothing 'Starting parameter values

    Private Const VAR_EPS As Double = 0.000000000001

    'Residuals
    ''' <summary>Raw (response) residuals: y − μ.</summary>
    Private pRawRes() As Double
    ''' <summary>
    ''' Pearson residuals: (y − μ) / sqrt(V(μ)).
    ''' If weights are requested, returns sqrt(w) * (y − μ) / sqrt(V(μ)).
    ''' </summary>
    Private pPearsonRes() As Double
    ''' <summary>
    ''' Scaled Pearson residuals: Pearson / sqrt(φ) where φ is the model scale.
    ''' </summary>
    Private pPearsonScaledRes() As Double
    ''' <summary>
    ''' Deviance residuals: sign(y − μ) * sqrt(Dᵢ).
    ''' If weights are requested, returns sign(y − μ) * sqrt(w * Dᵢ).
    ''' </summary>
    Private pDevianceRes() As Double
    ''' <summary>
    ''' Scaled deviance residuals: Deviance / sqrt(φ) where φ is the model scale.
    ''' </summary>
    Private pDevianceScaledRes() As Double
    ''' <summary>
    ''' Working residuals: (y − μ) / (dμ/dη).
    ''' If weights are requested, returns sqrt(w) * (y − μ) / (dμ/dη).
    ''' </summary>
    Private pWorkingRes() As Double

    ''' <summary>
    ''' Initializes a new GEE model with the given family, link, and working covariance structure.
    ''' </summary>
    ''' <param name="fam">
    ''' The exponential-family object providing at minimum:
    ''' variance function <c>Var(μ)</c>, deviance contributions, and quasi-likelihood pieces used for QIC.
    ''' </param>
    ''' <param name="lin">
    ''' The link function <c>g</c> with inverse <c>g⁻¹</c> and derivative of the inverse <c>dμ/dη</c>.
    ''' </param>
    ''' <param name="covStr">
    ''' Working covariance structure used to define/solve with <c>Vᵢ</c> (and to update association parameters).
    ''' </param>
    ''' <param name="strSEtype">
    ''' Standard error / covariance estimator type. Expected values in this implementation:
    ''' <c>"Robust"</c>, <c>"Naive"</c>, or <c>"Bias Reduced"</c>.
    ''' </param>
    ''' <remarks>
    ''' You must call <see cref="data"/> before <see cref="Fit"/>.
    ''' </remarks>
    Public Sub New(fam As Global.BESHStatNG.Core.regression.Family, lin As Global.BESHStatNG.Core.regression.Link, covStr As Global.BESHStatNG.Core.regression.GEEcovStruct, Optional strSEtype As String = "Robust") ' make sure these object are created and ready at the very beginning
        Me.pFamily = fam
        Me.pLink = lin
        Me.pCovStruct = covStr
        Me.pStdErrType = strSEtype
    End Sub

    ''' <summary>
    ''' Sets general fitting controls used by the iterative GEE solver.
    ''' </summary>
    ''' <param name="dAlpha">Significance level used for p-values / confidence interpretation in result formatting.</param>
    ''' <param name="lMaxiter">Maximum number of GEE iterations allowed.</param>
    ''' <param name="dEps">
    ''' Convergence tolerance for the SAS-style “max parameter change” criterion used in <see cref="Fit"/>.
    ''' </param>
    ''' <param name="bUseP">
    ''' If <c>True</c>, the scale estimate divisor is adjusted by a degrees-of-freedom factor as implemented in <see cref="EstimateScale"/>.
    ''' </param>
    ''' <remarks>
    ''' <para>
    ''' Convergence criterion used in <see cref="Fit"/>:
    ''' </para>
    ''' <para>
    ''' For each parameter <c>βⱼ</c>, compute absolute change <c>|βⱼ(new) − βⱼ(old)|</c>.
    ''' If <c>|βⱼ(new)|</c> is larger than a fixed threshold (0.08 in the code), use relative change
    ''' <c>|βⱼ(new) − βⱼ(old)| / |βⱼ(new)|</c>. The iteration’s criterion is the maximum over <c>j</c>.
    ''' </para>
    ''' <para>
    ''' The retained unit/default route is declared converged after this criterion
    ''' is below <c>dEps</c> for two consecutive iterations and an association
    ''' update has occurred. New nonunit paths additionally require the current
    ''' normalized estimating-score and, when identified, raw association-moment
    ''' and scaled-correction certificates. Their declared deterministic
    ''' iteration/evaluation/work budgets may terminate with explicit
    ''' nonconvergence even when a mathematical root exists.
    ''' </para>
    ''' </remarks>
    Public Sub settingInputs(dAlpha As Double, lMaxiter As Integer, dEps As Double, bUseP As Boolean)
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(dEps) OrElse dEps <= 0.0R Then Throw New ArgumentOutOfRangeException(NameOf(dEps), "GEE convergence epsilon must be finite and positive; no controls or fitted state were changed.")
        pAlpha = dAlpha
        pMaxiter = lMaxiter
        pEps = dEps
        pbUseP = bUseP
    End Sub

    ''' <summary>
    ''' Supplies the raw observation-level dataset and cluster identifiers to the model and performs preprocessing.
    ''' </summary>
    ''' <param name="data">
    ''' Rectangular array of shape (n × k) in which column 0 is the response <c>y</c>.
    ''' Columns 1..(k−1) are predictors. An intercept is added internally, so the fitted parameter count is:
    ''' <c>p = k</c> (intercept + (k−1) predictors).
    ''' </param>
    ''' <param name="repeat">
    ''' Cluster/subject identifier for each row (length n). Observations with the same <c>repeat</c> value form one cluster.
    ''' </param>
    ''' <param name="RowNums">
    ''' Optional mapping of model-row indices to original row numbers. If omitted, uses 0..n−1.
    ''' This is used primarily for reporting / alignment back to the original dataset.
    ''' </param>
    ''' <param name="Offset">
    ''' Optional offset vector <c>o</c> (length n) added to the linear predictor:
    ''' <c>η = Xβ + o</c>. If omitted, offsets are treated as 0 and <c>pbOffset</c> is False.
    ''' </param>
    ''' <param name="Weights">
    ''' Optional nonnegative weights (length n). If omitted, all weights are 1 and <c>pbWeights</c> is False.
    ''' Positive case weights enter the fitted score, bread and inference. Zero rows are excluded before clustering.
    ''' Omitted or all-one weights preserve the existing mathematical path.
    ''' </param>
    ''' <param name="time">
    ''' Optional within-cluster time labels (length n). If omitted, synthetic observed
    ''' positions are generated per cluster. The Core setter retains occurrence order.
    ''' Nonunit AR uses observed-position lags; Toeplitz and Unstructured map sorted
    ''' unique global labels to lag slots and visit pairs, respectively.
    ''' </param>
    ''' <exception cref="ArgumentException">
    ''' Thrown if the number of observations <c>n</c> is not greater than the number of parameters <c>p</c>.
    ''' </exception>
    ''' <remarks>
    ''' <para>
    ''' This method calls <c>PreProcessData()</c> which:
    ''' </para>
    ''' <list type="bullet">
    ''' <item><description>Groups rows by <paramref name="repeat"/> into clusters <c>i = 1..G</c>.</description></item>
    ''' <item><description>Builds per-cluster arrays <c>yᵢ</c>, <c>Xᵢ</c>, offsets, and times.</description></item>
    ''' <item><description>Adds an intercept column to each <c>Xᵢ</c>.</description></item>
    ''' <item><description>Builds <see cref="UniqueTimesDict"/> (sorted) needed for correlation matrix dimensioning.</description></item>
    ''' </list>
    ''' </remarks>
    Public Sub data(data(,) As Double, repeat() As Object,
             Optional RowNums() As Integer = Nothing,
             Optional Offset() As Double = Nothing,
             Optional Weights() As Double = Nothing,
             Optional time() As Double = Nothing)
        'The original setter invalidates before a rejected dataset. Preserve that
        'lifecycle boundary; the additive design setter validates before admission.
        ResetFitState()
        SetDataWithDesign(data, repeat, True, RowNums, Offset, Weights, time)

    End Sub

    ''' <summary>Supplies a real intercept-on or predictor-only design without changing the existing data ABI.</summary>
    Public Sub SetDataWithDesign(data(,) As Double, repeat() As Object, includeIntercept As Boolean,
                                 Optional RowNums() As Integer = Nothing,
                                 Optional Offset() As Double = Nothing,
                                 Optional Weights() As Double = Nothing,
                                 Optional time() As Double = Nothing)
        'Validate the new options before admitted-state mutation. Preprocessing itself
        'retains its documented nontransactional boundary for unexpected failures.
        If data Is Nothing OrElse repeat Is Nothing OrElse data.GetLength(0) = 0 OrElse data.GetLength(1) = 0 OrElse repeat.Length <> data.GetLength(0) Then Throw New ArgumentException("GEE requires aligned nonempty response/predictor rows and cluster IDs.")
        Dim admitted As Integer = repeat.Length
        If RowNums IsNot Nothing AndAlso RowNums.Length <> admitted Then Throw New ArgumentException("GEE row identities must match the data rows.", NameOf(RowNums))
        If Offset IsNot Nothing AndAlso Offset.Length <> admitted Then Throw New ArgumentException("GEE offsets must match the data rows.", NameOf(Offset))
        If time IsNot Nothing AndAlso time.Length <> admitted Then Throw New ArgumentException("GEE times must match the data rows.", NameOf(time))
        If Weights IsNot Nothing AndAlso Weights.Length <> admitted Then Throw New ArgumentException("GEE observation weights must match the data rows.", NameOf(Weights))
        Dim keep As New List(Of Integer), excluded As New List(Of Integer), nonunit As Boolean = False
        Dim weightTotal As Double = 0.0
        For row As Integer = 0 To admitted - 1
            Dim weight As Double = If(Weights Is Nothing, 1.0, Weights(row))
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(weight) OrElse weight < 0.0 Then Throw New ArgumentException("GEE case weights must be finite and nonnegative; missing weights are not imputed.", NameOf(Weights))
            If weight = 0.0 Then
                excluded.Add(If(RowNums Is Nothing, row, RowNums(row)))
                Continue For
            End If
            If repeat(row) Is Nothing Then Throw New ArgumentException("GEE effective rows require cluster identifiers.", NameOf(repeat))
            For column As Integer = 0 To data.GetLength(1) - 1
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(data(row, column)) Then Throw New ArgumentException("GEE effective response and predictor values must be finite.", NameOf(data))
            Next
            If Offset IsNot Nothing AndAlso Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(Offset(row)) Then Throw New ArgumentException("GEE offsets must be finite.", NameOf(Offset))
            If time IsNot Nothing AndAlso Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(time(row)) Then Throw New ArgumentException("GEE times must be finite.", NameOf(time))
            keep.Add(row)
            nonunit = nonunit OrElse weight <> 1.0
            weightTotal += weight
        Next
        Dim parameterCount As Integer = data.GetLength(1) - If(includeIntercept, 0, 1)
        If parameterCount <= 0 Then Throw New ArgumentException("GEE without an intercept requires at least one predictor.", NameOf(includeIntercept))
        If keep.Count <= parameterCount Then Throw New ArgumentException($"Not enough effective observations to fit GEE: n={keep.Count}, parameters={parameterCount}. Need n > p.")
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(weightTotal) OrElse weightTotal <= 0.0 Then Throw New ArgumentException("GEE total effective case weight must be finite and positive.", NameOf(Weights))
        If nonunit Then
            For Each row As Integer In keep
                If Not pFamily.validata(data(row, 0)) Then Throw New ArgumentException("GEE effective response is outside the existing family domain; no fit or dataset was admitted.", NameOf(data))
            Next
            Dim largestWeight As Double = keep.Max(Function(row) Weights(row))
            For Each row As Integer In keep
                If Weights(row) / largestWeight = 0.0 Then Throw New ArgumentException("GEE positive case weights span an unsupported numerical range: normalization would underflow an admitted weight to zero.", NameOf(Weights))
            Next
        End If
        If nonunit AndAlso pCovStruct.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Independence) AndAlso pCovStruct.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Exchangable) AndAlso pCovStruct.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Autoregressive) AndAlso pCovStruct.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Toeplitz) AndAlso pCovStruct.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Unstructured) Then Throw New NotSupportedException("Nonunit GEE case weights require an admitted built-in working-correlation structure; no custom unweighted solve was substituted.")
        ResetFitState()
        n = keep.Count : p = parameterCount
        pIncludeIntercept = includeIntercept : pHasNonUnitWeights = nonunit
        pWeightNormalization = If(nonunit, keep.Max(Function(row) Weights(row)), 1.0)
        pAdmittedObservationCount = admitted : pExcludedZeroWeightRowIds = excluded.ToArray()
        pDFmodel = p - If(includeIntercept, 1, 0) : pDFresid = n - p
        ReDim pData(n - 1, data.GetLength(1) - 1), pRepeats(n - 1), pRowNums(n - 1), pOffset(n - 1), pWeights(n - 1), pTimeRaw(n - 1)
        pbOffset = Offset IsNot Nothing : pbWeights = Weights IsNot Nothing : pbMissingTime = time Is Nothing
        For row As Integer = 0 To n - 1
            Dim original As Integer = keep(row)
            For column As Integer = 0 To data.GetLength(1) - 1 : pData(row, column) = data(original, column) : Next
            pRepeats(row) = repeat(original)
            pRowNums(row) = If(RowNums Is Nothing, original, RowNums(original))
            pOffset(row) = If(Offset Is Nothing, 0.0, Offset(original))
            pWeights(row) = If(Weights Is Nothing, 1.0, Weights(original))
            If time IsNot Nothing Then pTimeRaw(row) = time(original)
        Next
        PreProcessData()
    End Sub

    ''' <summary>
    ''' Stores variable names for reporting (tables/footnotes) and optional special-variable labels.
    ''' </summary>
    ''' <param name="names">
    ''' Array of variable names where index 0 corresponds to the dependent variable name,
    ''' and indices 1.. correspond to predictor names (excluding the intercept).
    ''' </param>
    ''' <param name="strClusterIDname">Name of the cluster id variable (for reporting/footnotes).</param>
    ''' <param name="strOffsetName">Optional name of the offset variable (for reporting/footnotes).</param>
    ''' <param name="strWeightsName">Optional name of the weights variable (for reporting/footnotes).</param>
    ''' <param name="strTimeName">Optional name of the within-cluster time/order variable (for reporting/footnotes).</param>
    ''' <remarks>
    ''' These names do not affect estimation; they are used in <see cref="wrapResults"/> and result tables.
    ''' </remarks>
    Public Sub setVarNames(names() As String, strClusterIDname As String,
                    Optional strOffsetName As String = Nothing,
                    Optional strWeightsName As String = Nothing,
                    Optional strTimeName As String = Nothing)
        Me.pVarNames = names
        Me.pClusterIdVarName = strClusterIDname
        Me.pOffsetVarName = strOffsetName
        Me.pWeightsVarName = strWeightsName
        Me.pTimeVarName = strTimeName
    End Sub

    ''' <summary>
    ''' Returns fitted marginal means <c>μ</c> for all observations in (cluster-concatenated) row order.
    ''' </summary>
    ''' <value>
    ''' A length-<c>n</c> vector containing the most recently cached fitted means.
    ''' </value>
    ''' <remarks>
    ''' Values are taken from <see cref="CachedMeans"/> which is updated whenever <c>β</c> changes
    ''' (see <c>UpdateCachedMeans</c>). The ordering follows the preprocessing cluster loop used by the class.
    ''' </remarks>
    Public ReadOnly Property PredictedResponses() As Double()
        Get
            If pCachedMeans.Count <> pNoGroup OrElse pCachedMeans.Count = 0 Then Return Nothing
            Dim mu(n - 1) As Double
            Dim k As Integer = 0
            For i = 0 To pNoGroup - 1
                For j = 0 To pCachedMeans(i).Item1.GetUpperBound(0)
                    mu(k) = pCachedMeans(i).Item1(j)
                    k += 1
                Next
            Next
            Return mu
        End Get
    End Property

    ''' <summary>
    ''' Returns the observed responses <c>y</c> in original model-row order.
    ''' </summary>
    ''' <value>
    ''' A length-<c>n</c> vector aligned to the rows passed to <see cref="data"/>.
    ''' </value>
    ''' <remarks>
    ''' <para>
    ''' Internally, GEE stores responses cluster-by-cluster in <see cref="pEndogLi"/>.
    ''' This accessor flattens those cluster-local arrays back into the original row order using
    ''' <see cref="pGroupIndices"/>.
    ''' </para>
    ''' <para>
    ''' This is the preferred accessor for post-fit classifier/reporting summaries that must align
    ''' with row-wise fitted probabilities and worksheet data.
    ''' </para>
    ''' </remarks>
    Public ReadOnly Property ObservedResponses() As Double()
        Get
            Dim yFlat(n - 1) As Double
            If pEndogLi Is Nothing OrElse pEndogLi.Count = 0 Then Return yFlat

            For g As Integer = 0 To pNoGroup - 1
                Dim idx() As Integer = pGroupIndices(pGroupLabels(g))
                Dim y() As Double = pEndogLi(g)
                Dim upper As Integer = Math.Min(idx.Length, y.Length) - 1
                For j As Integer = 0 To upper
                    Dim row As Integer = idx(j)
                    If row >= 0 AndAlso row <= yFlat.GetUpperBound(0) Then yFlat(row) = y(j)
                Next
            Next

            Return yFlat
        End Get
    End Property

    ''' <summary>Fitted means aligned to the effective input rows, including interleaved clusters.</summary>
    Public ReadOnly Property PredictedResponsesInInputOrder As Double()
        Get
            If pCachedMeans.Count <> pNoGroup OrElse pCachedMeans.Count = 0 Then Return Nothing
            Dim values(n - 1) As Double
            For group As Integer = 0 To pNoGroup - 1
                Dim indices() As Integer = pGroupIndices(pGroupLabels(group))
                For row As Integer = 0 To indices.Length - 1 : values(indices(row)) = pCachedMeans(group).Item1(row) : Next
            Next
            Return values
        End Get
    End Property

    ''' <summary>
    ''' Returns the fitted linear predictor <c>η</c> in original model-row order.
    ''' </summary>
    ''' <value>
    ''' A length-<c>n</c> vector aligned to the rows passed to <see cref="data"/>.
    ''' </value>
    ''' <remarks>
    ''' <para>
    ''' The linear predictor is stored per cluster in <see cref="pCachedMeans"/> as <c>Item2</c>.
    ''' This accessor flattens <c>η</c> back into original row order using <see cref="pGroupIndices"/>.
    ''' </para>
    ''' </remarks>
    Public ReadOnly Property LinearPredictors() As Double()
        Get
            Dim etaFlat(n - 1) As Double
            If pCachedMeans Is Nothing OrElse pCachedMeans.Count <> pNoGroup OrElse pCachedMeans.Count = 0 Then Return Nothing

            For g As Integer = 0 To pNoGroup - 1
                Dim idx() As Integer = pGroupIndices(pGroupLabels(g))
                Dim eta(,) As Double = pCachedMeans(g).Item2
                Dim upper As Integer = Math.Min(idx.Length, eta.GetUpperBound(0) + 1) - 1
                For j As Integer = 0 To upper
                    Dim row As Integer = idx(j)
                    If row >= 0 AndAlso row <= etaFlat.GetUpperBound(0) Then etaFlat(row) = eta(j, 0)
                Next
            Next

            Return etaFlat
        End Get
    End Property

    ''' <summary>
    ''' Returns observation-level weights in original model-row order.
    ''' </summary>
    ''' <value>
    ''' A length-<c>n</c> vector aligned to the rows passed to <see cref="data"/>.
    ''' If no weights were supplied, the returned vector is filled with ones.
    ''' </value>
    Public ReadOnly Property ObservationWeights() As Double()
        Get
            Dim w(n - 1) As Double
            If pbWeights AndAlso pWeights IsNot Nothing AndAlso pWeights.Length = n Then
                Array.Copy(pWeights, w, n)
            Else
                For i As Integer = 0 To n - 1
                    w(i) = 1.0
                Next
            End If
            Return w
        End Get
    End Property

    ''' <summary>
    ''' Returns a table-like object containing multiple residual types per observation.
    ''' </summary>
    ''' <value>
    ''' An object matrix shaped (n × 6) in the following column order:
    ''' Raw, Deviance, Pearson, Std Deviance, Std Pearson, Working.
    ''' </value>
    ''' <remarks>
    ''' Residuals are computed only if <see cref="bComputeResiduals"/> is True (and <see cref="Fit"/> ran to completion).
    ''' Definitions used:
    ''' <list type="bullet">
    ''' <item><description><b>Raw</b>: <c>r = y − μ</c></description></item>
    ''' <item><description><b>Pearson</b>: <c>r / sqrt(Var(μ))</c></description></item>
    ''' <item><description><b>Scaled Pearson</b>: <c>(Pearson) / sqrt(φ)</c></description></item>
    ''' <item><description><b>Deviance</b>: <c>sign(y−μ) * sqrt(Dᵢ)</c>, with <c>Dᵢ</c> from the family deviance contribution</description></item>
    ''' <item><description><b>Scaled Deviance</b>: <c>(Deviance) / sqrt(φ)</c></description></item>
    ''' <item><description><b>Working</b>: <c>(y−μ) / (dμ/dη)</c></description></item>
    ''' </list>
    ''' </remarks>
    Public ReadOnly Property AllResiduals() As Object(,)
        Get
            If pRawRes Is Nothing OrElse pDevianceRes Is Nothing OrElse pPearsonRes Is Nothing OrElse
                pDevianceScaledRes Is Nothing OrElse pPearsonScaledRes Is Nothing OrElse pWorkingRes Is Nothing Then Return Nothing
            Dim t = New ResultTable
            Dim o(n - 1, 5) As Double
            For i = 0 To n - 1
                o(i, 0) = Me.pRawRes(i)
                o(i, 1) = Me.pDevianceRes(i)
                o(i, 2) = Me.pPearsonRes(i)
                o(i, 3) = Me.pDevianceScaledRes(i)
                o(i, 4) = Me.pPearsonScaledRes(i)
                o(i, 5) = Me.pWorkingRes(i)
            Next
            t.SetBody(o)
            t.AddHeaderTopRow({"Raw Resid.", "Deviance Resid.", "Pearson Resid.", "Std Deviance Resid.", "Std Pearson Resid.", "Working Resid."})
            Return t.returnSelf()
        End Get
    End Property

    ''' <summary>
    ''' Recomputes residual arrays for the current fitted mean model.
    ''' </summary>
    ''' <param name="useWeights">
    ''' If <c>True</c> and case weights were supplied, appropriate residual types are multiplied by <c>sqrt(w_i)</c>.
    ''' </param>
    ''' <param name="scaleResiduals">
    ''' If <c>True</c>, scaled Pearson and scaled deviance residuals divide by <c>sqrt(φ)</c>.
    ''' </param>
    Public Sub Residuals(Optional useWeights As Boolean = False,
                         Optional scaleResiduals As Boolean = True)
        ComputeResiduals(useWeights:=useWeights, scaleResiduals:=scaleResiduals)
    End Sub

    Public ReadOnly Property RawResiduals() As Double()
        Get
            If Me.pRawRes Is Nothing Then Return Nothing
            Return DirectCast(Me.pRawRes.Clone(), Double())
        End Get
    End Property

    Public ReadOnly Property DevianceResiduals() As Double()
        Get
            If Me.pDevianceRes Is Nothing Then Return Nothing
            Return DirectCast(Me.pDevianceRes.Clone(), Double())
        End Get
    End Property

    Public ReadOnly Property PearsonResiduals() As Double()
        Get
            If Me.pPearsonRes Is Nothing Then Return Nothing
            Return DirectCast(Me.pPearsonRes.Clone(), Double())
        End Get
    End Property

    Public ReadOnly Property ScaledDevianceResiduals() As Double()
        Get
            If Me.pDevianceScaledRes Is Nothing Then Return Nothing
            Return DirectCast(Me.pDevianceScaledRes.Clone(), Double())
        End Get
    End Property

    Public ReadOnly Property ScaledPearsonResiduals() As Double()
        Get
            If Me.pPearsonScaledRes Is Nothing Then Return Nothing
            Return DirectCast(Me.pPearsonScaledRes.Clone(), Double())
        End Get
    End Property

    Public ReadOnly Property WorkingResiduals() As Double()
        Get
            If Me.pWorkingRes Is Nothing Then Return Nothing
            Return DirectCast(Me.pWorkingRes.Clone(), Double())
        End Get
    End Property

    ''' <summary>
    ''' Returns the fitted working correlation matrix <c>R(α)</c> used inside the generalized estimating equations.
    ''' </summary>
    ''' <value>
    ''' A detached display matrix for the fitted working-correlation structure.
    ''' For a nonunit-weight AR request its axis is observed within-cluster
    ''' occurrence positions up to the largest cluster size; above 1024 it is
    ''' unavailable (Nothing) while analytic fit/covariance queries can remain usable.
    ''' Nonunit Toeplitz/Unstructured return the effective global label-slot matrix
    ''' after the explicitly diagnosed identity shrink. The old unit/default
    ''' display axis and shape are preserved.
    ''' </value>
    ''' <remarks>
    ''' <para>
    ''' In generalized estimating equations, the cluster-level working covariance is commonly written as
    ''' <c>V_i = φ A_i^{1/2} R_i(α) A_i^{1/2}</c>,
    ''' where <c>A_i</c> contains the marginal variance terms implied by the selected family,
    ''' <c>φ</c> is a scale parameter, and <c>R_i(α)</c> is the working correlation matrix.
    ''' </para>
    ''' <para>
    ''' This property returns the fitted correlation component <c>R(α)</c>, not the full covariance matrix <c>V_i</c>.
    ''' Therefore, the diagonal entries are 1 and the off-diagonal entries describe the assumed within-cluster association pattern.
    ''' For example:
    ''' </para>
    ''' <list type="bullet">
    ''' <item><description><b>Independence</b>: <c>R_i = I</c>.</description></item>
    ''' <item><description><b>Exchangeable</b>: all off-diagonal entries are equal to a common correlation parameter <c>ρ</c>.</description></item>
    ''' <item><description><b>Autoregressive AR(1)</b>: entry <c>(s,t)</c> is <c>ρ^{|t-s|}</c> under equally spaced repeated measures.</description></item>
    ''' <item><description><b>Toeplitz</b>: each distinct lag has its own stationary working-correlation parameter.</description></item>
    ''' <item><description><b>Unstructured</b>: each distinct pairwise correlation is estimated separately subject to matrix feasibility.</description></item>
    ''' </list>
    ''' <para>
    ''' The returned matrix is the fitted working structure used to improve efficiency and to define the model-based covariance calculations.
    ''' It should not be interpreted as the empirical sample correlation matrix of the observed outcomes.
    ''' For nonunit AR, numeric time-label distances and repeated labels do not change
    ''' observed-position lags. Core retains setter occurrence order; host imports
    ''' may sort upstream. Toeplitz uses sorted global label-slot lags and
    ''' Unstructured uses global label pairs. Their raw moment matrix may differ
    ''' from this effective matrix; actual cluster blocks use the corresponding
    ''' principal effective matrix with the retained observation mapping.
    ''' </para>
    ''' </remarks>
    Public ReadOnly Property WorkingCorrelationMatrix() As Double(,)
        Get
            If Me.pCovStruct Is Nothing Then Return Nothing
            Dim m(,) As Double = Me.pCovStruct.DepParams(Me, True)
            If m Is Nothing Then Return Nothing
            Return DirectCast(m.Clone(), Double(,))
        End Get
    End Property

    ''' <summary>
    ''' Returns the estimated covariance matrix of the regression-parameter estimator.
    ''' </summary>
    ''' <param name="covarianceType">
    ''' Covariance estimator type.
    ''' Accepted values are <c>"Naive"</c>, <c>"Robust"</c>, and <c>"Bias Reduced"</c>.
    ''' If omitted or blank, the covariance type used for the fitted coefficient summary is returned.
    ''' </param>
    ''' <returns>
    ''' A square matrix whose <c>(j,j)</c> element is the estimated variance of the <c>j</c>-th coefficient
    ''' and whose off-diagonal elements are the estimated covariances between coefficients.
    ''' </returns>
    ''' <remarks>
    ''' <para>
    ''' For the retained unweighted/unit route, the symmetric bread is
    ''' <c>B = sum(D_i' V0_i^-1 D_i)</c>; the existing model covariance is
    ''' <c>phi B^-1</c> and the robust sandwich uses the same symmetric inverse
    ''' on either side. Its accepted arithmetic and scale definitions are unchanged.
    ''' </para>
    ''' <para>
    ''' Positive nonunit case weights use <c>K_i = D_i' V0_i^-1 W_i</c>,
    ''' <c>s_i = K_i (y_i-mu_i)</c> and the potentially nonsymmetric
    ''' <c>B = sum(K_i D_i)</c>. Robust covariance is
    ''' <c>B^-1 sum(s_i s_i') B^-T</c>. Model-based covariance assumes actual
    ''' residual <c>Sigma_i = phi V0_i</c> and equals
    ''' <c>B^-1 sum(K_i Sigma_i K_i') B^-T</c>; it is generally not
    ''' <c>phi B^-1</c>. The requested positive covariance scaling factor is
    ''' applied once. These weights are neither frequency replication nor
    ''' analytic-variance or complex-survey weights.
    ''' </para>
    ''' <para>
    ''' Weighted Toeplitz/Unstructured covariance-only working-block solves
    ''' use at most three compensated-residual refinement corrections under
    ''' the same effective R and existing backward/rank/condition guards.
    ''' Mean/root solve arithmetic is separate; covariance availability does
    ''' not establish convergence.
    ''' </para>
    ''' <para>
    ''' Weighted Mancl-DeRouen covariance uses leverage
    ''' <c>H_i = D_i B^-1 K_i</c>, solves <c>(I-H_i) a_i = r_i</c>, and
    ''' sandwiches adjusted scores <c>K_i a_i</c> with transpose on the right.
    ''' The numerically equivalent leave-other-cluster-bread influence is used
    ''' with general-solve, backward-error and leverage certification. Dense
    ''' leverage is unavailable above 1024 observations in a cluster or when
    ''' the required numerical certificates fail; existing raw covariance
    ''' remains retrievable after a later bias-covariance failure.
    ''' </para>
    ''' <para>
    ''' The square roots of the diagonal entries are the coefficient standard errors used in Wald statistics
    ''' and confidence intervals. The covariance matrix is reported on the coefficient scale of the linear predictor,
    ''' not on the response scale.
    ''' </para>
    ''' <para>
    ''' Returns Nothing until the current admitted fit computes covariance. A prior generation is never reused.
    ''' If the bias-reduced covariance was not stored during fitting, it is computed on demand from the current fitted state.
    ''' </para>
    ''' </remarks>
    Public Function GetParameterCovarianceMatrix(Optional covarianceType As String = Nothing) As Double(,)
        Dim covType As String = If(covarianceType, String.Empty)
        covType = covType.Trim()

        If String.IsNullOrWhiteSpace(covType) Then
            covType = Me.pStdErrType
        End If

        If Not pCovarianceAvailable Then Return Nothing

        Select Case covType.ToLowerInvariant().Replace(" ", "")
            Case "naive", "model", "modelbased"
                If Me.pCovNaive Is Nothing Then Return Nothing
                Return DirectCast(Me.pCovNaive.Clone(), Double(,))

            Case "robust", "sandwich", "empirical"
                If Me.pCovRobust Is Nothing Then Return Nothing
                Return DirectCast(Me.pCovRobust.Clone(), Double(,))

            Case "biasreduced", "biascorrected", "biascorr", "manclderouen"
                If Me.pCovNaive Is Nothing Then Return Nothing
                If Me.pCovBiasCorr Is Nothing Then
                    Me.pCovBiasCorr = ComputeBScovMat(DirectCast(Me.pCovNaive.Clone(), Double(,)))
                End If
                Return DirectCast(Me.pCovBiasCorr.Clone(), Double(,))

            Case Else
                Return Nothing
        End Select
    End Function

    ''' <summary>
    ''' Dictionary of unique time values to contiguous indices (0..T−1) used by certain covariance structures.
    ''' </summary>
    ''' <remarks>
    ''' Built in <c>PreProcessData()</c> by sorting unique time values within the dataset (or synthetic times if missing).
    ''' </remarks>
    Public ReadOnly Property TimesDict() As Dictionary(Of Double, Integer)
        Get
            Return New Dictionary(Of Double, Integer)(Me.pUniqueTimesDict)
        End Get
    End Property

    ''' <summary>
    ''' Per-cluster time arrays aligned with clustered endog/exog arrays.
    ''' </summary>
    ''' <remarks>
    ''' If no time is supplied, synthetic times 0..(mᵢ−1) are assigned per cluster.
    ''' </remarks>
    Public ReadOnly Property TimeClustered() As List(Of Double())
        Get
            Return Me.pTimeLi.Select(Function(values) DirectCast(values.Clone(), Double())).ToList()
        End Get
    End Property

    ''' <summary>
    ''' Cached mean vectors and linear predictors per cluster.
    ''' </summary>
    ''' <value>
    ''' A list of tuples <c>(μᵢ, ηᵢ)</c> for clusters <c>i</c>, where:
    ''' <c>μᵢ</c> is a vector of fitted means and <c>ηᵢ</c> is an (mᵢ × 1) array of linear predictors.
    ''' </value>
    ''' <remarks>
    ''' Updated by <c>UpdateCachedMeans(β)</c> after each parameter update and before covariance computations.
    ''' </remarks>
    Public ReadOnly Property CachedMeans() As List(Of (Double(), Double(,)))
        Get
            Return Me.pCachedMeans.Select(Function(values) (DirectCast(values.Item1.Clone(), Double()), DirectCast(values.Item2.Clone(), Double(,)))).ToList()
        End Get
    End Property

    ''' <summary>
    ''' Clustered dependent-variable vectors <c>yᵢ</c>.
    ''' </summary>
    Public ReadOnly Property EndogClustered() As List(Of Double())
        Get
            Return Me.pEndogLi.Select(Function(values) DirectCast(values.Clone(), Double())).ToList()
        End Get
    End Property

    ''' <summary>
    ''' Alias for <see cref="TimesDict"/> (unique time → index mapping).
    ''' </summary>
    Public ReadOnly Property UniqueTimesDict() As Dictionary(Of Double, Integer)
        Get
            Return New Dictionary(Of Double, Integer)(Me.pUniqueTimesDict)
        End Get
    End Property

    ''' <summary>
    ''' Gets the family used to define the mean/variance relationship and deviance/quasi-likelihood calculations.
    ''' </summary>
    Public ReadOnly Property Family() As Global.BESHStatNG.Core.regression.Family
        Get
            Return Me.pFamily
        End Get
    End Property

    ''' <summary>
    ''' Number of clusters (groups) discovered in preprocessing.
    ''' </summary>
    Public ReadOnly Property NoGroup() As Integer
        Get
            Return Me.pNoGroup
        End Get
    End Property

    ''' <summary>
    ''' Number of regression parameters <c>p</c> including intercept.
    ''' </summary>
    Public ReadOnly Property Nparams() As Integer
        Get
            Return Me.p
        End Get
    End Property

    ''' <summary>
    ''' Number of observations <c>n</c>.
    ''' </summary>
    Public ReadOnly Property Nobs() As Integer
        Get
            Return Me.n
        End Get
    End Property

    ''' <summary>
    ''' Gets whether the scale estimator applies the additional degrees-of-freedom adjustment implemented in <see cref="EstimateScale"/>.
    ''' </summary>
    Public ReadOnly Property UseP() As Boolean
        Get
            Return Me.pbUseP
        End Get
    End Property

    ''' <summary>
    ''' Indicates whether a time/order variable was supplied (<c>True</c>) or synthesized (<c>False</c>).
    ''' </summary>
    Public ReadOnly Property hasTime() As Boolean
        Get
            Return Not Me.pbMissingTime
        End Get
    End Property

    ''' <summary>
    ''' Residual degrees of freedom <c>n − p</c>.
    ''' </summary>
    Public ReadOnly Property DFresid() As Integer
        Get
            Return Me.pDFresid
        End Get
    End Property

    ''' <summary>
    ''' Returns the elapsed fitting time in seconds for the most recent call to <see cref="Fit"/>.
    ''' </summary>
    Public ReadOnly Property ComputationalTimeSeconds() As Double
        Get
            Return Me.CompTime
        End Get
    End Property

    ''' <summary>
    ''' Wraps the fitted model output into a list of <c>ResultTable</c> objects for presentation.
    ''' </summary>
    ''' <returns>
    ''' A list that typically includes:
    ''' (1) coefficient table with standard errors and p-values,
    ''' (2) model diagnostics table,
    ''' (3) working correlation matrix,
    ''' (4) covariance matrix (naive),
    ''' (5) covariance matrix (robust),
    ''' and optionally (6) bias-reduced covariance and (7) iteration trace.
    ''' </returns>
    ''' <remarks>
    ''' <para>
    ''' This method assumes <see cref="Fit"/> has already populated:
    ''' <c>results</c>, <c>pCovStruct.DepParams</c>, <c>pCovNaive</c>, <c>pCovRobust</c>,
    ''' and (if selected) <c>pCovBiasCorr</c>.
    ''' </para>
    ''' <para>
    ''' Variable labels used in tables are based on <see cref="setVarNames"/>:
    ''' predictor names are reported without the dependent variable name and with an explicit "Intercept".
    ''' </para>
    ''' </remarks>
    Public Overloads Function wrapResults() As List(Of ResultTable)
        Return wrapResults(True)
    End Function

    Public Overloads Function wrapResults(includeDenseWorkingCorrelation As Boolean) As List(Of ResultTable)
        Dim out As New List(Of ResultTable)
        Dim t = New ResultTable

        'coefficients, SE table
        t = Me.results.CoeffsZ_toPrint()
        t.AddPvalueToFormat(4)
        If Me.pOffsetVarName IsNot Nothing Then t.AddFootnote($"Offset Variable: {Me.pOffsetVarName}")
        If Me.pWeightsVarName IsNot Nothing Then t.AddFootnote($"Weights Variable: {Me.pWeightsVarName}")
        If Me.pSuppliedStartReportSnapshot IsNot Nothing Then t.AddFootnote($"Starting values: {Global.BESHStatNG.Core.regression.GEECoreFormatting.ArrayToString(Me.pSuppliedStartReportSnapshot)}")
        'If Me.bSeparation Then
        '    t.AddFootnote("Complete separation of data points. Maximum likelihood estimates may not exist.")
        'ElseIf Me.bQuasiSeparation Then
        '    t.AddFootnote("Quasi-separation of the iterative algorithm. Results may be misleading.")
        'End If
        t.AddFootnote($"Computational time: {Me.CompTime} seconds.")
        out.Add(t)

        'Model Info
        out.Add(Me.results.getModelDiagnasticTable_toPrint())

        'Working correlation matrix
        t = New ResultTable
        Dim workingMatrix(,) As Double = If(includeDenseWorkingCorrelation, Me.pCovStruct.DepParams(Me), Nothing)
        If Not includeDenseWorkingCorrelation Then
            t.SetBody(New Object(,) {{"Unavailable: the dense working-correlation table exceeds the selected report budget. The fitted working structure was retained."}})
        ElseIf workingMatrix Is Nothing AndAlso IsWeightedFullCorrelationRequest Then
            t.SetBody(New Object(,) {{"Unavailable: dense AR working-correlation output exceeds 1024 positions; analytic fitted means and available covariance remain valid."}})
        Else
            t.SetBody(workingMatrix)
            If WorkingCorrelationUsesObservationPositions Then
                Dim labels() As String = Enumerable.Range(1, workingMatrix.GetLength(0)).Select(Function(index) "position=" & index.ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray()
                t.AddHeaderTopRow(labels) : t.AddHeaderLeftRow(labels)
            End If
        End If
        t.AddTitle("Working Correlation MatrixType")
        out.Add(t)

        'Covariance MatrixType - Model based (Naive)
        Dim strVars() As String = If(pIncludeIntercept, Enumerable.Concat(New String() {"Intercept"}, Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Slice(pVarNames, 1)).ToArray(), Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Slice(pVarNames, 1))
        t = New ResultTable
        t.SetBody(Me.pCovNaive)
        t.AddHeaderLeftRow(strVars)
        t.AddHeaderTopRow(strVars)
        t.AddTitle("Covariance MatrixType - Model based (Naive)")
        out.Add(t)

        'Covariance MatrixType - Model based (Naive)
        t = New ResultTable
        t.SetBody(Me.pCovRobust)
        t.AddHeaderLeftRow(strVars)
        t.AddHeaderTopRow(strVars)
        t.AddTitle("Covariance MatrixType - Empirical (Robust)")
        out.Add(t)

        'Covariance MatrixType - Bias Reduced
        If Me.pStdErrType = "Bias Reduced" Then
            t = New ResultTable
            t.SetBody(Me.pCovBiasCorr)
            t.AddHeaderLeftRow(strVars)
            t.AddHeaderTopRow(strVars)
            t.AddTitle("Covariance MatrixType - Bias Reduced")
            out.Add(t)
        End If

        'iteration info
        If Me.bIterationDetails Then
            t = New ResultTable
            t.SetBody(Me.pItInfo)
            Dim ItLabels(Me.pItration) As String
            For i = 0 To Me.pItration : ItLabels(i) = $"Iteration {i + 1}" : Next
            t.AddHeaderTopRow(ItLabels)
            Dim parameterNames() As String = If(pIncludeIntercept, Me.pVarNames, Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Slice(pVarNames, 1))
            t.AddHeaderLeftRow(Enumerable.Concat(parameterNames, New String() {"Parameter Change"}).ToArray())
            out.Add(t)
        End If

        Return out
    End Function

    ' Derived state belongs to one admitted fit/data generation. Controls,
    ' caller-owned starts and the working association object remain caller-owned.
    Private Sub ResetFitState()
        pConverged = False
        pDiagnostics.Clear()
        pWeightedBreadConditionMaximum = 0.0
        pWeightedJacobianConditionMaximum = 0.0
        pWeightedFinalScore = Double.NaN : pWeightedFinalMoment = Double.NaN
        pWeightedAssociationState = Nothing : pWeightedCorrelationBudget = Nothing
        pCovarianceAvailable = False
        results = Nothing
        pCovNaive = Nothing
        pCovRobust = Nothing
        pCovBiasCorr = Nothing
        pIndependenceNaiveVarCovar = Nothing
        pCachedMeans.Clear()
        pItInfo = Nothing
        pItration = -1
        pClusterScoreRank = 0
        pScale = Double.NaN
        pQL = Double.NaN
        pQIC = Double.NaN
        pQICu = Double.NaN
        CompTime = Double.NaN
        pSuppliedStartReportSnapshot = Nothing
        pRawRes = Nothing
        pPearsonRes = Nothing
        pPearsonScaledRes = Nothing
        pDevianceRes = Nothing
        pDevianceScaledRes = Nothing
        pWorkingRes = Nothing
    End Sub

    ''' <summary>
    ''' Fits the GEE mean model by iterating between mean-parameter updates and association-parameter updates.
    ''' </summary>
    ''' <param name="bStartParams">
    ''' If <c>True</c>, uses <see cref="startParams"/> as the initial <c>β</c>.
    ''' Otherwise obtains starting values from an independence GLM fit (<c>GetStartParams</c>).
    ''' </param>
    ''' <param name="scalingFactor">
    ''' Multiplicative scaling applied to the covariance matrices after computation.
    ''' This class stores it as <c>pScalingFactor</c> and applies it in <c>ComputeCovMat</c>/<c>ComputeBScovMat</c>.
    ''' </param>
    ''' <param name="progress">Optional host-neutral progress reporter.</param>
    ''' <remarks>
    ''' <h3>Iteration structure</h3>
    ''' <para>
    ''' For iteration <c>t</c>:
    ''' </para>
    ''' <list type="number">
    ''' <item>
    ''' <description>
    ''' Compute mean step: obtain <c>U(β)</c> and <c>B(β)</c> and update
    ''' <c>β ← β + B⁻¹U</c>.
    ''' </description>
    ''' </item>
    ''' <item>
    ''' <description>
    ''' Update cached means <c>μᵢ</c> and <c>ηᵢ</c> for all clusters.
    ''' </description>
    ''' </item>
    ''' <item>
    ''' <description>
    ''' Check convergence using max(abs/relative) change in <c>β</c>.
    ''' Requires two consecutive iterations below <c>pEps</c>.
    ''' </description>
    ''' </item>
    ''' <item>
    ''' <description>
    ''' Update working association parameters <c>α</c> via <c>pCovStruct.updateAssoc(Me, ...)</c>.
    ''' </description>
    ''' </item>
    ''' </list>
    '''
    ''' <h3>After convergence / max iterations</h3>
    ''' <para>
    ''' The method computes:
    ''' </para>
    ''' <list type="bullet">
    ''' <item><description>Scale <c>φ</c> via <see cref="EstimateScale"/>.</description></item>
    ''' <item><description>Naive and robust covariance matrices via <c>ComputeCovMat</c>.</description></item>
    ''' <item><description>Optional bias-reduced covariance via <c>ComputeBScovMat</c> when <c>pStdErrType="Bias Reduced"</c>.</description></item>
    ''' <item><description>QIC and QICu via <c>EstimateQIC</c>.</description></item>
    ''' <item><description>Optional residual arrays via <c>ComputeResiduals</c>.</description></item>
    ''' </list>
    ''' </remarks>
    Public Sub Fit(bStartParams As Boolean,
                         Optional scalingFactor As Double = 1.0#,
                         Optional progress As IProgressReporter = Nothing)
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(scalingFactor) OrElse scalingFactor <= 0.0R Then Throw New ArgumentOutOfRangeException(NameOf(scalingFactor), "GEE covariance scaling factor must be finite and positive; no fit state was changed.")
        If bStartParams AndAlso (Me.startParams Is Nothing OrElse Me.startParams.Length <> p OrElse
                                Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(Me.startParams)) Then
            Throw New ArgumentException("GEE supplied starting parameters must be finite and match the coefficient count.", NameOf(startParams))
        End If
        If bStartParams AndAlso WeightedDerivativeBranchUnavailable(startParams) Then Throw New InvalidOperationException("Weighted GEE supplied starts enter an inverse-link derivative branch below the retained 1e-12 numerical floor. This branch is unavailable; mathematical family-domain infeasibility is not asserted. No fit state was changed.")
        Try
        ResetFitState()
        If pHasNonUnitWeights AndAlso pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Exchangable) Then DirectCast(pCovStruct, Global.BESHStatNG.Core.regression.Exchangable).ResetWeightedAssociation()
        Me.pSuppliedStartReportSnapshot = If(bStartParams, DirectCast(Me.startParams.Clone(), Double()), Nothing)
        CoreServices.Logger.Debug($"GEE.Fit start. family={pFamily.GetType().Name}; link={pLink.GetType().Name}; startParams={bStartParams}; maxIter={pMaxiter}; eps={pEps}; dataShape={pData.GetLength(0)}x{pData.GetLength(1)}; offset={pbOffset}")
        Dim update() As Double = Nothing, score() As Double = Nothing, del_params As Double, strTmpTrace As String = String.Empty
        Dim stopwatch As Stopwatch = Stopwatch.StartNew()
        Me.pScalingFactor = scalingFactor
        Dim power2Mode As Boolean = IsBuiltInPower2GEE(), power2Score As Double = Double.PositiveInfinity
        Me.results = New LMresult
        Me.results.bIntercept = pIncludeIntercept
        AddDiagnostic($"Core setter input rows: {pAdmittedObservationCount}; Core effective rows: {n}; zero-weight rows excluded by Core setter: {pExcludedZeroWeightRowIds.Length}; clusters: {pNoGroup}; sum of case weights: {SumOfWeights.ToString("R", System.Globalization.CultureInfo.InvariantCulture)}; intercept: {pIncludeIntercept}.")
        If pHasNonUnitWeights Then AddDiagnostic("Case weights enter the fitted score as D' V0^-1 W; they are not frequency replication, inverse-variance or survey weights. Model covariance assumes actual residual Sigma=phi V0.")
        If pHasNonUnitWeights AndAlso pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Exchangable) Then
            If pClusterSize.Max() <= 1 Then
                AddDiagnostic("With all-singleton clusters, convergence certifies only the mean estimating equations. Exchangeable association is unavailable; identity working blocks are an effective convention.")
            Else
                AddDiagnostic("Convergence certifies the current estimating-equation and association-moment root; it does not establish uniqueness. The fitted root can depend on initialization.")
            End If
        End If
        If pHasNonUnitWeights AndAlso pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Exchangable) AndAlso pUniqueTimesDict.Count <> pClusterSize.Max() Then AddDiagnostic($"The working-correlation display is {pUniqueTimesDict.Count} by {pUniqueTimesDict.Count} on distinct time labels. Each Exchangeable solve uses its actual cluster observation count (maximum {pClusterSize.Max()}) with the same effective rho; repeated labels do not collapse observations.")
        Me.results.varNames = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Slice(pVarNames, 1)
        If IsWeightedFullCorrelationRequest Then
            pWeightedCorrelationBudget = New Global.BESHStatNG.Core.regression.WeightedCorrelationWorkBudget()
            pWeightedAssociationState = New Global.BESHStatNG.Core.regression.WeightedAssociationState(Me, pCovStruct.GetType().Name, pWeightedCorrelationBudget)
            If pWeightedAssociationState.AssociationCount = 0 Then
                AddDiagnostic("This working structure has no identified association parameter; effective identity blocks are a convention and the deterministic solver certifies the mean root only.")
            Else
                AddDiagnostic("Weighted full association uses a deterministic primary coupled root from the elected Independence mean start and raw association zero; fallback is permitted only after primary failure. Convergence does not establish uniqueness.")
            End If
        End If
        Dim traceMaximum As Integer = If(IsWeightedFullCorrelationRequest, Math.Min(pMaxiter, 255), If(pHasNonUnitWeights AndAlso pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Exchangable), Math.Min(pMaxiter, 383), pMaxiter))
        ReDim pItInfo(p, traceMaximum)

        'Initialize the independence covariance used by QIC for either start policy.
        'A supplied vector remains the GEE starting vector; it is not replaced by the GLM fit.
        Dim suppliedStarts() As Double = If(bStartParams, DirectCast(Me.startParams.Clone(), Double()), Nothing)
        Dim independenceStarts() As Double = Nothing, meanParams() As Double = Nothing
        Try
            If pHasNonUnitWeights AndAlso bStartParams Then
                Dim activeFloor As Boolean = False
                If Not TrySetQuasiMeanCache(suppliedStarts, activeFloor) Then
                    If activeFloor Then Throw New InvalidOperationException("GEE numerical certification is unavailable in the retained 1e-12 variance-floor region for the supplied starting point; coefficients were not changed and mathematical domain infeasibility is not claimed.")
                    Throw New ArgumentException("Supplied GEE starts do not define a finite differentiable working-mean point.", NameOf(suppliedStarts))
                End If
                meanParams = suppliedStarts
                AddDiagnostic("The valid supplied weighted mean start is used directly. A stationary Independence reference is not a prerequisite for the selected working structure; weighted QIC/QICu remain unavailable.")
            Else
                independenceStarts = GetStartParams(suppliedStarts)
                meanParams = If(bStartParams, suppliedStarts, independenceStarts)
            End If
            Me.UpdateCachedMeans(meanParams)
        Catch
            'Reference/seed proposals are not accepted GEE fits. They must not be
            'observable as current predictions if initialization fails or is cancelled.
            pCachedMeans.Clear()
            pIndependenceNaiveVarCovar = Nothing
            pWeightedAssociationState = Nothing
            AddDiagnostic("GEE initialization did not establish an accepted mean-model state; reference trial predictions are unavailable.")
            Throw
        End Try

        Dim prevParams() As Double = CType(meanParams.Clone(), Double())
        Dim consecOK As Integer = 0
        Const SAS_REL_THRESH As Double = 0.08   'SAS GENMOD GEE threshold :contentReference[oaicite:1]{index=1}

        If IsWeightedFullCorrelationRequest Then
            meanParams = FitWeightedFullAssociation(meanParams, progress, del_params)
        ElseIf pHasNonUnitWeights AndAlso pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Exchangable) Then
            meanParams = FitWeightedExchangeable(meanParams, progress, stopwatch, del_params)
        Else
        For pItration = 0 To Me.pMaxiter
            CoreServices.Regression.ThrowIfCancellationRequested("GEE calculation cancelled by user.")
            If pItration > 0 AndAlso CoreServices.Regression.IsInterruptionRequested() Then
                Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("GEE calculation interrupted by user; returning latest accepted estimating-equation parameters.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
                Exit For
            End If

            'Compute step (same as your current code)
            Me.updateMeanParams(update, score)
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"Iteration={pItration + 1} update:{Global.BESHStatNG.Core.regression.GEECoreFormatting.ArrayToString(update)} score: {Global.BESHStatNG.Core.regression.GEECoreFormatting.ArrayToString(score)}")

            'Apply step (same as your current code)
            If power2Mode OrElse pHasNonUnitWeights Then
                meanParams = AcceptQuasiMeanStep(meanParams, update, pCovStruct, power2Score)
            Else
                meanParams = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(meanParams, update)
                Me.UpdateCachedMeans(meanParams)
            End If

            '--- SAS-style convergence criterion: max change in beta (abs or relative) ---
            del_params = 0.0
            For j = 0 To meanParams.GetUpperBound(0)
                Dim d As Double = Math.Abs(meanParams(j) - prevParams(j))
                If Math.Abs(meanParams(j)) > SAS_REL_THRESH Then
                    d = d / Math.Abs(meanParams(j))   'relative change
                End If
                If d > del_params Then del_params = d
            Next

            'two successive iterations required
            If del_params < pEps Then
                consecOK += 1
            Else
                consecOK = 0
            End If

            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"Iteration={pItration + 1} meanParams:{Global.BESHStatNG.Core.regression.GEECoreFormatting.ArrayToString(meanParams)} sas_del={del_params} consecOK={consecOK}")

            'save iteration info (store criterion in last row, like before)
            For i = 0 To p
                pItInfo(i, pItration) = If(i = p, del_params, meanParams(i))
            Next

            'check for convergence (SAS: two successive iterations)
            'keep your rule: don't exit until assoc updated at least once
            Dim currentScoreOK As Boolean = True
            If pHasNonUnitWeights Then
                Dim unused() As Double = Nothing, currentScore() As Double = Nothing, bound(p - 1) As Double
                updateMeanParams(unused, currentScore, bound, scoreOnly:=True)
                Dim scoreSquare As Double = 0.0
                currentScoreOK = QuasiScoreMeasure(currentScore, bound, scoreSquare) <= pEps
            End If
            If (consecOK >= 2) AndAlso (pItration > 0) AndAlso (Not power2Mode OrElse power2Score <= pEps) AndAlso currentScoreOK Then
                pConverged = True
                Exit For
            End If

            'Update dependence structure
            pCovStruct.updateAssoc(Me, strTmpTrace)
            If strTmpTrace <> String.Empty Then Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"strTmpTrace= {strTmpTrace}")

            'UI progress
            'Progress
            If progress IsNot Nothing Then
                progress.Report(Convert.ToInt32(100 * (Me.pItration + 1) / (Me.pMaxiter + 1)),
                                $"Elapsed Time: {Math.Round(stopwatch.Elapsed.TotalSeconds, 2)}[s]  Iter {Me.pItration + 1}   Last convergence crit. value = {del_params}")
            End If

            'update prevParams for next iteration
            prevParams = CType(meanParams.Clone(), Double())

        Next pItration
        End If
        '-----------------------------------------------

        If pHasNonUnitWeights Then CaptureWeightedFinalCertificate()
        If Not pConverged Then Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"Iteration limit reached prior to convergence", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
        If pItration > -1 Then ReDim Preserve pItInfo(pItInfo.GetUpperBound(0), pItration)

        If Not pConverged Then AddDiagnostic("GEE did not converge; inspect the termination/iteration controls and treat inference as qualified.")
        Me.pScale = EstimateScale(True)
        Me.ComputeCovMat()
        If pStdErrType = "Bias Reduced" Then Me.pCovBiasCorr = ComputeBScovMat(pCovNaive)
        AddDiagnostic($"Cluster score rank: {pClusterScoreRank}/{p}; stationary rank bound: {StationaryRobustRankUpperBound}; full-rank robust joint inference available: {FullRankRobustJointInferenceAvailable}.")

        'Save results
        Me.results.alpha = pAlpha
        Me.results.Coeffs_est = meanParams
        ReDim Me.results.Coeffs_SEs(Me.p - 1)
        For i = 0 To Me.p - 1
            If pStdErrType = "Bias Reduced" Then
                Me.results.Coeffs_SEs(i) = Math.Sqrt(Me.pCovBiasCorr(i, i))
            ElseIf pStdErrType = "Robust" Then
                Me.results.Coeffs_SEs(i) = Math.Sqrt(Me.pCovRobust(i, i))
            ElseIf pStdErrType = "Naive" Then
                Me.results.Coeffs_SEs(i) = Math.Sqrt(Me.pCovNaive(i, i))
            End If
        Next

        'quasi information criterion
        Me.EstimateQIC()
        If Me.bComputeResiduals Then Me.ComputeResiduals()

        Me.results.ModelTableLabels = {"Dep.Variable", "Family", "Link Function", "Dependence Structure", "Covariance Type",
                "# observations", "# clusters", "Min. Cluster Size", "Max. Cluster Size", "Mean Cluster Size",
                "Correlation MatrixType Dimension", "Scale", "QIC", "QICu", "Quasi Likelihood", "Number of Iterations",
                "Relative Parameter Values Change", "Converged?", "Cluster score numeric rank", "Stationary sandwich rank upper bound", "Full-rank robust joint inference available?"}
        Me.results.ModelTableTopRow = {"Model Analysis", "", "df"}
        Me.results.ModelTableVals = {{Me.pVarNames(0), ""},
                                     {Me.pFamily.ToString(), ""},
                                     {Me.pLink.ToString(), ""},
                                     {Me.pCovStruct.ToString(), ""},
                                     {Me.pStdErrType, ""},
                                     {Me.n, ""},
                                     {Me.pNoGroup, ""},
                                     {Me.pClusterSize.Min(), ""},
                                     {Me.pClusterSize.Max(), ""},
                                     {Me.pClusterSize.Average(), ""},
                                     {If(WorkingCorrelationUsesObservationPositions, pWeightedAssociationState.AxisSize, Me.pUniqueTimesDict.Count), ""},
                                     {Me.pScale, ""},
                                     {Me.pQIC, Me.p},
                                     {Me.pQICu, Me.p},
                                     {Me.pQL, ""},
                                     {Me.pItration, ""},
                                     {del_params, ""},
                                     {Me.pConverged.ToString(), ""},
                                     {Me.pClusterScoreRank, ""},
                                     {Me.StationaryRobustRankUpperBound, ""},
                                     {Me.FullRankRobustJointInferenceAvailable.ToString(), ""}}

        stopwatch.Stop()
        Me.CompTime = stopwatch.Elapsed.TotalSeconds
        CoreServices.Logger.Debug($"GEE.Fit completed. converged={Me.pConverged}; iterations={Me.pItration}; logLikelihood={Me.pQL}; compTime={Me.CompTime}")

        If progress IsNot Nothing Then progress.Report(100)
        Catch failure As WeightedNumericalException
            Throw New InvalidOperationException(failure.Message, failure)
        Catch failure As Global.BESHStatNG.Core.regression.WeightedCorrelationWorkLimitException
            Throw New InvalidOperationException(failure.Message, failure)
        End Try
    End Sub

    ''' <summary>
    ''' Returns <c>sqrt(Var(μ))</c> with a small lower bound for numerical stability.
    ''' </summary>
    ''' <param name="mu">Mean value <c>μ</c> at which to evaluate the family variance function.</param>
    ''' <returns>
    ''' <c>sqrt(max(Var(μ), VAR_EPS))</c>, or <see cref="Double.NaN"/> if the variance evaluation returns NaN.
    ''' </returns>
    ''' <remarks>
    ''' Many algorithms in this class divide by <c>sqrt(Var(μ))</c>. Bounding away from zero avoids blow-ups when
    ''' the mean approaches boundaries where variance becomes extremely small.
    ''' </remarks>
    Private Function SafeStDevFromMu(mu As Double) As Double
        Dim v As Double = pFamily.Variance(mu)
        If Double.IsNaN(v) Then Return Double.NaN
        If v < VAR_EPS Then v = VAR_EPS
        Return Math.Sqrt(v)
    End Function

    Private Function WeightedPoint(beta() As Double, rho As Double) As Double()
        Dim point(p) As Double
        Array.Copy(beta, point, p) : point(p) = rho
        Return point
    End Function

    Private Sub CaptureWeightedFinalCertificate()
        Dim unused() As Double = Nothing, score() As Double = Nothing, bound(p - 1) As Double, square As Double = 0.0
        updateMeanParams(unused, score, bound, scoreOnly:=True)
        pWeightedFinalScore = QuasiScoreMeasure(score, bound, square)
        If pWeightedAssociationState IsNot Nothing Then
            Dim moments() As Double = pWeightedAssociationState.EvaluateMoments(Me), parameters() As Double = pWeightedAssociationState.Parameters()
            pWeightedAssociationState.RecordMoments(moments)
            pWeightedFinalMoment = If(moments.Length = 0, Double.NaN, 0.0)
            For index As Integer = 0 To moments.Length - 1 : pWeightedFinalMoment = Math.Max(pWeightedFinalMoment, Math.Abs(moments(index) - parameters(index))) : Next
        ElseIf pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Exchangable) Then
            Dim workingStructure = DirectCast(pCovStruct, Global.BESHStatNG.Core.regression.Exchangable), maximumSize As Integer = 1
            Dim moment As Double = workingStructure.EvaluateWeightedMoment(Me, maximumSize)
            pWeightedFinalMoment = If(maximumSize <= 1, Double.NaN, Math.Abs(moment - workingStructure.WeightedAssociation))
        End If
    End Sub

    Private Sub RestoreWeightedJointState(point() As Double, route As String)
        Dim workingStructure = DirectCast(pCovStruct, Global.BESHStatNG.Core.regression.Exchangable)
        Dim beta(p - 1) As Double : Array.Copy(point, beta, p)
        If Not workingStructure.TrySetWeightedAssociation(point(p), pClusterSize.Max()) OrElse Not TrySetQuasiMeanCache(beta) Then Throw New WeightedNumericalException("Weighted GEE could not restore its last accepted finite mean/association state.")
        Dim maximumSize As Integer = 1
        Dim moment As Double = workingStructure.EvaluateWeightedMoment(Me, maximumSize)
        workingStructure.RecordWeightedMoment(moment, route)
    End Sub

    Private Function TryWeightedJointPoint(point() As Double, ByRef residual() As Double,
                                           ByRef scoreMeasure As Double, ByRef momentMeasure As Double,
                                           ByRef evaluations As Long, evaluationBudget As Long,
                                           route As String) As Boolean
        If evaluations >= evaluationBudget Then Return False
        evaluations += 1
        CoreServices.Regression.ThrowIfCancellationRequested("Coupled weighted GEE calculation cancelled.")
        If point Is Nothing OrElse point.Length <> p + 1 OrElse Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(point) Then Return False
        Dim workingStructure = DirectCast(pCovStruct, Global.BESHStatNG.Core.regression.Exchangable)
        If Not workingStructure.TrySetWeightedAssociation(point(p), pClusterSize.Max()) Then Return False
        Dim beta(p - 1) As Double : Array.Copy(point, beta, p)
        If Not TrySetQuasiMeanCache(beta) Then Return False
        Dim unused() As Double = Nothing, score() As Double = Nothing, bound(p - 1) As Double
        updateMeanParams(unused, score, bound, scoreOnly:=True)
        Dim square As Double = 0.0
        scoreMeasure = QuasiScoreMeasure(score, bound, square)
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(scoreMeasure) Then Return False
        ReDim residual(p)
        For j As Integer = 0 To p - 1
            residual(j) = If(bound(j) > 0.0, score(j) / bound(j), If(score(j) = 0.0, 0.0, Double.NaN))
        Next
        Dim maximumSize As Integer = 1
        Dim moment As Double = workingStructure.EvaluateWeightedMoment(Me, maximumSize)
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(moment) Then Return False
        residual(p) = moment - point(p) : momentMeasure = Math.Abs(residual(p))
        workingStructure.RecordWeightedMoment(moment, route)
        Return Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(residual)
    End Function

    Private Function WeightedJointJacobian(point() As Double, residual() As Double, scales() As Double,
                                           ByRef evaluations As Long, evaluationBudget As Long,
                                           route As String) As Double(,)
        Const initialDifference As Double = 0.000006055454452393343R
        Dim jacobian(p, p) As Double
        Try
            For column As Integer = 0 To p
                Dim fraction As Double = initialDifference, found As Boolean = False
                Dim oneSided() As Double = Nothing, oneSidedFraction As Double = 0.0, oneSidedSign As Double = 1.0
                For halving As Integer = 0 To 20
                    Dim plus() As Double = DirectCast(point.Clone(), Double()), minus() As Double = DirectCast(point.Clone(), Double())
                    plus(column) += fraction * scales(column) : minus(column) -= fraction * scales(column)
                    Dim positive() As Double = Nothing, negative() As Double = Nothing, ignoredScore As Double = 0.0, ignoredMoment As Double = 0.0
                    Dim validPlus As Boolean = TryWeightedJointPoint(plus, positive, ignoredScore, ignoredMoment, evaluations, evaluationBudget, route)
                    Dim validMinus As Boolean = TryWeightedJointPoint(minus, negative, ignoredScore, ignoredMoment, evaluations, evaluationBudget, route)
                    If validPlus AndAlso validMinus Then
                        For row As Integer = 0 To p : jacobian(row, column) = (positive(row) - negative(row)) / (2.0 * fraction) : Next
                        found = True : Exit For
                    End If
                    If oneSided Is Nothing AndAlso (validPlus OrElse validMinus) Then
                        oneSided = If(validPlus, positive, negative) : oneSidedFraction = fraction : oneSidedSign = If(validPlus, 1.0, -1.0)
                    End If
                    fraction *= 0.5
                Next
                If Not found AndAlso oneSided IsNot Nothing Then
                    For row As Integer = 0 To p : jacobian(row, column) = oneSidedSign * (oneSided(row) - residual(row)) / oneSidedFraction : Next
                    AddDiagnostic("A coupled weighted GEE Jacobian column used a feasible one-sided difference after bounded two-sided domain checks.")
                    found = True
                End If
                If Not found Then Throw New WeightedNumericalException("A coupled weighted GEE Jacobian column could not be established within bounded domain/working-correlation checks.")
            Next
            Return jacobian
        Finally
            RestoreWeightedJointState(point, route)
        End Try
    End Function

    Private Sub SaveWeightedIteration(beta() As Double, criterion As Double, index As Integer)
        pItration = index
        For j As Integer = 0 To p - 1 : pItInfo(j, index) = beta(j) : Next
        pItInfo(p, index) = criterion
    End Sub

    Private Function FitWeightedExchangeable(initial() As Double, progress As IProgressReporter,
                                             stopwatch As Stopwatch, ByRef parameterChange As Double) As Double()
        Dim workingStructure = DirectCast(pCovStruct, Global.BESHStatNG.Core.regression.Exchangable)
        Dim totalBudget As Long = CLng(pMaxiter) + 1L, primaryBudget As Integer = CInt(Math.Min(totalBudget, 128L))
        Dim used As Integer = 0, evaluations As Long = 0L
        Dim evaluationFactor As Long = 64L * (CLng(p) + 2L)
        Dim evaluationBudget As Long = If(totalBudget > Long.MaxValue \ evaluationFactor, Long.MaxValue, evaluationFactor * totalBudget)
        Dim beta() As Double = DirectCast(initial.Clone(), Double()), previous() As Double = DirectCast(initial.Clone(), Double())
        Dim latest() As Double = WeightedPoint(beta, workingStructure.WeightedAssociation), initialPoint() As Double = DirectCast(latest.Clone(), Double())
        Dim reason As String = "primary iteration budget exhausted", route As String = If(pSuppliedStartReportSnapshot Is Nothing, "primary weighted Independence start with rho0", "primary explicit user start with rho0")
        Dim interrupted As Boolean = False, consecutive As Integer = 0
        Dim power2 As Boolean = IsBuiltInPower2GEE(), powerScore As Double = Double.PositiveInfinity
        RestoreWeightedJointState(latest, route)
        Try
            For iteration As Integer = 0 To primaryBudget - 1
                CoreServices.Regression.ThrowIfCancellationRequested("Weighted GEE calculation cancelled.")
                If used > 0 AndAlso CoreServices.Regression.IsInterruptionRequested() Then interrupted = True : reason = "interrupted by user" : Exit For
                used += 1
                Try
                    Dim update() As Double = Nothing, score() As Double = Nothing
                    updateMeanParams(update, score)
                    For j As Integer = 0 To p - 1 : update(j) *= 0.5 : Next
                    beta = AcceptQuasiMeanStep(beta, update, pCovStruct, powerScore)
                    parameterChange = 0.0
                    For j As Integer = 0 To p - 1
                        Dim change As Double = Math.Abs(beta(j) - previous(j))
                        If Math.Abs(beta(j)) > 0.08 Then change /= Math.Abs(beta(j))
                        parameterChange = Math.Max(parameterChange, change)
                    Next
                    consecutive = If(parameterChange < pEps, consecutive + 1, 0)
                    SaveWeightedIteration(beta, parameterChange, used - 1)
                    Dim trace As String = String.Empty : workingStructure.updateAssoc(Me, trace)
                    Dim unused() As Double = Nothing, current() As Double = Nothing, bound(p - 1) As Double, square As Double = 0.0
                    updateMeanParams(unused, current, bound, scoreOnly:=True)
                    latest = WeightedPoint(beta, workingStructure.WeightedAssociation)
                    If consecutive >= 2 AndAlso iteration > 0 AndAlso (Not power2 OrElse powerScore <= pEps) AndAlso QuasiScoreMeasure(current, bound, square) <= pEps AndAlso workingStructure.WeightedMomentResidual <= pEps Then
                        pConverged = True : reason = If(pClusterSize.Max() <= 1, "current mean-score certificate; association unidentified; effective identity convention", "current joint score/moment certificate") : Exit For
                    End If
                Catch failure As WeightedNumericalException
                    reason = failure.Message
                    RestoreWeightedJointState(latest, route)
                    Array.Copy(latest, beta, p)
                    SaveWeightedIteration(beta, Double.NaN, used - 1)
                    Exit For
                End Try
                If progress IsNot Nothing Then progress.Report(CInt(100L * used / totalBudget), "Weighted GEE primary route; iteration " & used.ToString(System.Globalization.CultureInfo.InvariantCulture))
                previous = DirectCast(beta.Clone(), Double())
            Next
            If pConverged OrElse interrupted Then
                AddDiagnostic("Weighted GEE route: " & route & "; stop: " & reason & "; attempted steps: " & used.ToString(System.Globalization.CultureInfo.InvariantCulture) & ".")
                Return beta
            End If
            Dim primaryLatest() As Double = DirectCast(latest.Clone(), Double())
            Dim seeds As New List(Of Double()) From {initialPoint, primaryLatest}
            If pClusterSize.Max() > 1 Then
                seeds.Add(WeightedPoint(initial, -0.5 / (pClusterSize.Max() - 1)))
                seeds.Add(WeightedPoint(initial, 0.5))
            End If
            AddDiagnostic("Weighted GEE primary route did not establish the joint certificate: " & reason & ". Safeguarded coupled fallback is permitted only with remaining controls.")
            For seedIndex As Integer = 0 To seeds.Count - 1
                If used >= totalBudget OrElse evaluations >= evaluationBudget Then Exit For
                Dim selectedSeed() As Double = seeds(seedIndex)
                If seedIndex > 0 AndAlso seeds.Take(seedIndex).Any(Function(item) item.SequenceEqual(selectedSeed)) Then Continue For
                Dim point() As Double = DirectCast(selectedSeed.Clone(), Double())
                route = "coupled fallback seed " & seedIndex.ToString(System.Globalization.CultureInfo.InvariantCulture)
                Dim seedStartedAt As Integer = used
                reason = "coupled seed iteration budget exhausted"
                For attempt As Integer = 0 To 63
                    If used >= totalBudget Then reason = "shared fit iteration budget exhausted" : Exit For
                    If evaluations >= evaluationBudget Then reason = "coupled point-evaluation budget exhausted" : Exit For
                    CoreServices.Regression.ThrowIfCancellationRequested("Coupled weighted GEE calculation cancelled.")
                    If CoreServices.Regression.IsInterruptionRequested() Then interrupted = True : reason = "interrupted by user" : Exit For
                    used += 1
                    SaveWeightedIteration(beta, Double.NaN, used - 1)
                    Dim residual() As Double = Nothing, scoreMeasure As Double = 0.0, momentMeasure As Double = 0.0
                    If Not TryWeightedJointPoint(point, residual, scoreMeasure, momentMeasure, evaluations, evaluationBudget, route) Then reason = "seed/point does not establish a finite feasible joint residual" : Exit For
                    Try
                        Dim scales(p) As Double
                        For j As Integer = 0 To p - 1 : scales(j) = Math.Max(1.0, Math.Abs(point(j))) : Next
                        scales(p) = 1.0
                        Dim jacobian(,) As Double = WeightedJointJacobian(point, residual, scales, evaluations, evaluationBudget, route)
                        Dim inverse(,) As Double = InvertWeightedSystem(jacobian, True)
                        Dim correction() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(inverse, residual), 0)
                        Dim correctionNorm As Double = 0.0
                        For j As Integer = 0 To p : correction(j) = -correction(j) : correctionNorm = Math.Max(correctionNorm, Math.Abs(correction(j))) : Next
                        If scoreMeasure <= pEps AndAlso momentMeasure <= pEps AndAlso correctionNorm <= pEps Then
                            latest = DirectCast(point.Clone(), Double()) : Array.Copy(point, beta, p)
                            parameterChange = correctionNorm
                            SaveWeightedIteration(beta, correctionNorm, used - 1)
                            pConverged = True : reason = If(pClusterSize.Max() <= 1, "current mean-score and scaled Newton-correction certificate; association unidentified; effective identity convention", "current joint score/moment and scaled Newton-correction certificate") : Exit For
                        End If
                        Dim merit As Double = residual.Sum(Function(value) value * value), fraction As Double = 1.0, accepted As Boolean = False
                        For line As Integer = 0 To 31
                            Dim candidate() As Double = DirectCast(point.Clone(), Double())
                            For j As Integer = 0 To p : candidate(j) += fraction * correction(j) * scales(j) : Next
                            Dim trial() As Double = Nothing, trialScore As Double = 0.0, trialMoment As Double = 0.0
                            If TryWeightedJointPoint(candidate, trial, trialScore, trialMoment, evaluations, evaluationBudget, route) Then
                                Dim trialMerit As Double = trial.Sum(Function(value) value * value)
                                If trialMerit <= (1.0 - 0.0001 * fraction) * merit Then
                                    point = candidate : latest = DirectCast(point.Clone(), Double()) : Array.Copy(point, beta, p)
                                    parameterChange = fraction * correctionNorm
                                    SaveWeightedIteration(beta, parameterChange, used - 1)
                                    accepted = True : Exit For
                                End If
                            End If
                            fraction *= 0.5
                        Next
                        If Not accepted Then reason = "bounded coupled merit line search did not establish an accepted step" : Exit For
                    Catch failure As WeightedNumericalException
                        reason = failure.Message : Exit For
                    Finally
                        RestoreWeightedJointState(latest, route)
                    End Try
                    If progress IsNot Nothing Then progress.Report(CInt(100L * used / totalBudget), "Weighted GEE " & route & "; attempted step " & used.ToString(System.Globalization.CultureInfo.InvariantCulture))
                Next
                AddDiagnostic("Weighted GEE route attempt: " & route & "; outcome: " & If(pConverged, "certified", If(interrupted, "interrupted", "not certified")) & "; stop: " & reason & "; attempted steps on this seed: " & (used - seedStartedAt).ToString(System.Globalization.CultureInfo.InvariantCulture) & ".")
                If pConverged OrElse interrupted Then Exit For
            Next
            AddDiagnostic("Weighted GEE route: " & route & "; stop: " & reason & "; attempted steps: " & used.ToString(System.Globalization.CultureInfo.InvariantCulture) & "; coupled point evaluations: " & evaluations.ToString(System.Globalization.CultureInfo.InvariantCulture) & "/" & evaluationBudget.ToString(System.Globalization.CultureInfo.InvariantCulture) & ". Root dependence is not a uniqueness claim.")
            Return beta
        Finally
            RestoreWeightedJointState(latest, route)
            pItration = used - 1
        End Try
    End Function

    'General inverse of the potentially nonsymmetric weighted bread. Reuse the
    'strict SVD engine, check numerical rank/conditioning, and certify A A^-1.
    Private Function FullWeightedPoint(beta() As Double, association() As Double) As Double()
        Dim point(p + association.Length - 1) As Double
        Array.Copy(beta, point, p) : Array.Copy(association, 0, point, p, association.Length)
        Return point
    End Function

    Private Sub RestoreFullWeightedPoint(point() As Double, saved As Global.BESHStatNG.Core.regression.WeightedAssociationState.Snapshot)
        pWeightedAssociationState.Restore(saved)
        Dim beta(p - 1) As Double : Array.Copy(point, beta, p)
        If Not TrySetQuasiMeanCache(beta) Then Throw New WeightedNumericalException("Weighted GEE could not restore its last accepted full mean/working-map snapshot.")
    End Sub

    Private Function TryFullWeightedPoint(point() As Double, preconditioned As Boolean, ByRef residual() As Double,
                                          ByRef meanMeasure As Double, ByRef momentMeasure As Double,
                                          ByRef evaluations As Long, evaluationBudget As Long, ByRef reason As String) As Boolean
        If evaluations >= evaluationBudget Then reason = "joint point-evaluation budget exhausted" : Return False
        CoreServices.Regression.ThrowIfCancellationRequested("Weighted full-association point evaluation cancelled.")
        If point Is Nothing OrElse point.Length <> pWeightedAssociationState.Dimension OrElse Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(point) Then reason = "joint point is nonfinite or misaligned" : Return False
        pWeightedAssociationState.ChargePoint() : evaluations += 1
        Dim beta(p - 1) As Double, association(point.Length - p - 1) As Double
        Array.Copy(point, beta, p) : Array.Copy(point, p, association, 0, association.Length)
        If Not pWeightedAssociationState.TrySetParameters(association, reason) Then Return False
        If Not TrySetQuasiMeanCache(beta) Then reason = "joint mean point is outside its finite differentiable family/link branch" : Return False
        Dim unused() As Double = Nothing, score() As Double = Nothing, bound(p - 1) As Double, bread(,) As Double = Nothing
        updateMeanParams(unused, score, bound, bread, scoreOnly:=True)
        Dim square As Double = 0.0
        meanMeasure = QuasiScoreMeasure(score, bound, square)
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(meanMeasure) Then reason = "current normalized mean score is not finite" : Return False
        ReDim residual(point.Length - 1)
        Try
            If preconditioned Then
                pWeightedCorrelationBudget.Charge(256L * p * p * p, "fallback mean-score preconditioning SVD")
                Dim correction() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(InvertWeightedSystem(bread), score), 0)
                For j As Integer = 0 To p - 1 : residual(j) = correction(j) / Math.Max(1.0, Math.Abs(beta(j))) : Next
            Else
                For j As Integer = 0 To p - 1 : residual(j) = If(bound(j) > 0.0, score(j) / bound(j), If(score(j) = 0.0, 0.0, Double.NaN)) : Next
            End If
            Dim moments() As Double = pWeightedAssociationState.EvaluateMoments(Me)
            momentMeasure = 0.0
            For j As Integer = 0 To moments.Length - 1 : residual(p + j) = moments(j) - association(j) : momentMeasure = Math.Max(momentMeasure, Math.Abs(residual(p + j))) : Next
            If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(residual) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(residual.Sum(Function(value) value * value)) Then reason = "joint residual merit exceeds finite numerical representation" : Return False
            pWeightedAssociationState.RecordMoments(moments)
            Return True
        Catch failure As WeightedNumericalException
            reason = failure.Message : Return False
        End Try
    End Function

    Private Function FullWeightedJacobian(point() As Double, residual() As Double, scales() As Double,
                                          preconditioned As Boolean, ByRef evaluations As Long, evaluationBudget As Long) As Double(,)
        Const initialDifference As Double = 0.000006055454452393343R
        Dim dimension As Integer = point.Length
        pWeightedCorrelationBudget.Charge(CLng(dimension) * dimension, "joint Jacobian preparation")
        Dim jacobian(dimension - 1, dimension - 1) As Double, saved = pWeightedAssociationState.Capture()
        Try
            For column As Integer = 0 To dimension - 1
                Dim fraction As Double = initialDifference, found As Boolean = False
                Dim oneSided() As Double = Nothing, oneSidedFraction As Double = 0.0, oneSidedSign As Double = 1.0
                For halving As Integer = 0 To 20
                    Dim plus() As Double = DirectCast(point.Clone(), Double()), minus() As Double = DirectCast(point.Clone(), Double())
                    plus(column) += fraction * scales(column) : minus(column) -= fraction * scales(column)
                    Dim positive() As Double = Nothing, negative() As Double = Nothing, ignoredMean As Double = 0.0, ignoredMoment As Double = 0.0, reason As String = Nothing
                    Dim validPlus As Boolean = TryFullWeightedPoint(plus, preconditioned, positive, ignoredMean, ignoredMoment, evaluations, evaluationBudget, reason)
                    Dim validMinus As Boolean = TryFullWeightedPoint(minus, preconditioned, negative, ignoredMean, ignoredMoment, evaluations, evaluationBudget, reason)
                    If validPlus AndAlso validMinus Then
                        For row As Integer = 0 To dimension - 1 : jacobian(row, column) = (positive(row) - negative(row)) / (2.0 * fraction) : Next
                        found = True : Exit For
                    End If
                    If oneSided Is Nothing AndAlso (validPlus OrElse validMinus) Then
                        oneSided = If(validPlus, positive, negative) : oneSidedFraction = fraction : oneSidedSign = If(validPlus, 1.0, -1.0)
                    End If
                    fraction *= 0.5
                Next
                If Not found AndAlso oneSided IsNot Nothing Then
                    For row As Integer = 0 To dimension - 1 : jacobian(row, column) = oneSidedSign * (oneSided(row) - residual(row)) / oneSidedFraction : Next
                    found = True
                    AddDiagnostic("A full weighted GEE Jacobian column used a feasible one-sided difference after bounded two-sided checks.")
                End If
                If Not found Then Throw New WeightedNumericalException("A full weighted GEE Jacobian column could not be established within bounded domain/working-map checks.")
            Next
            Return jacobian
        Finally
            RestoreFullWeightedPoint(point, saved)
        End Try
    End Function

    Private Function TryGaussianProfiledPoint(association() As Double, ByRef point() As Double,
                                              ByRef residual() As Double, ByRef jointResidual() As Double,
                                              ByRef meanMeasure As Double, ByRef momentMeasure As Double,
                                              ByRef evaluations As Long, evaluationBudget As Long, ByRef reason As String) As Boolean
        If evaluations >= evaluationBudget Then reason = "joint point-evaluation budget exhausted" : Return False
        CoreServices.Regression.ThrowIfCancellationRequested("Weighted Gaussian profiled mean evaluation cancelled.")
        pWeightedAssociationState.ChargePoint() : evaluations += 1
        If Not pWeightedAssociationState.TrySetParameters(association, reason) Then Return False
        If Not TrySetQuasiMeanCache(New Double(p - 1) {}) Then reason = "Gaussian beta-zero offset point is not finite" : Return False
        Try
            'For Gaussian Identity, U=c-B beta exactly; score at beta=zero is
            'c=sum X'R^-1W(y-offset). This subtracts the actual offset once.
            Dim unused() As Double = Nothing, score() As Double = Nothing, bound(p - 1) As Double, bread(,) As Double = Nothing
            updateMeanParams(unused, score, bound, bread, scoreOnly:=True)
            pWeightedCorrelationBudget.Charge(256L * p * p * p, "profiled Gaussian conditional mean SVD")
            Dim beta() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(InvertWeightedSystem(bread), score), 0)
            If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(beta) Then reason = "Gaussian conditional mean coefficients are nonfinite" : Return False
            point = FullWeightedPoint(beta, association)
            If Not TryFullWeightedPoint(point, False, jointResidual, meanMeasure, momentMeasure, evaluations, evaluationBudget, reason) Then Return False
            residual = New Double(association.Length - 1) {}
            Array.Copy(jointResidual, p, residual, 0, association.Length)
            Return True
        Catch failure As WeightedNumericalException
            reason = failure.Message : Return False
        End Try
    End Function

    Private Function GaussianProfiledJacobian(association() As Double, point() As Double, residual() As Double,
                                               scales() As Double, ByRef evaluations As Long, evaluationBudget As Long) As Double(,)
        Const initialDifference As Double = 0.000006055454452393343R
        Dim count As Integer = association.Length, jacobian(count - 1, count - 1) As Double, saved = pWeightedAssociationState.Capture()
        pWeightedCorrelationBudget.Charge(CLng(count) * count, "profiled Gaussian association Jacobian preparation")
        Try
            For column As Integer = 0 To count - 1
                Dim fraction As Double = initialDifference, found As Boolean = False
                Dim oneSided() As Double = Nothing, oneFraction As Double = 0.0, oneSign As Double = 1.0
                For halving As Integer = 0 To 20
                    Dim plus() As Double = DirectCast(association.Clone(), Double()), minus() As Double = DirectCast(association.Clone(), Double())
                    plus(column) += fraction * scales(column) : minus(column) -= fraction * scales(column)
                    Dim positive() As Double = Nothing, negative() As Double = Nothing, trialPoint() As Double = Nothing, ignoredJoint() As Double = Nothing
                    Dim ignoredMean As Double = 0.0, ignoredMoment As Double = 0.0, reason As String = Nothing
                    Dim validPlus As Boolean = TryGaussianProfiledPoint(plus, trialPoint, positive, ignoredJoint, ignoredMean, ignoredMoment, evaluations, evaluationBudget, reason)
                    Dim validMinus As Boolean = TryGaussianProfiledPoint(minus, trialPoint, negative, ignoredJoint, ignoredMean, ignoredMoment, evaluations, evaluationBudget, reason)
                    If validPlus AndAlso validMinus Then
                        For row As Integer = 0 To count - 1 : jacobian(row, column) = (positive(row) - negative(row)) / (2.0 * fraction) : Next
                        found = True : Exit For
                    End If
                    If oneSided Is Nothing AndAlso (validPlus OrElse validMinus) Then
                        oneSided = If(validPlus, positive, negative) : oneFraction = fraction : oneSign = If(validPlus, 1.0, -1.0)
                    End If
                    fraction *= 0.5
                Next
                If Not found AndAlso oneSided IsNot Nothing Then
                    For row As Integer = 0 To count - 1 : jacobian(row, column) = oneSign * (oneSided(row) - residual(row)) / oneFraction : Next
                    found = True
                    AddDiagnostic("A profiled Gaussian association Jacobian column used a feasible one-sided difference after bounded two-sided checks.")
                End If
                If Not found Then Throw New WeightedNumericalException("A profiled Gaussian association Jacobian column could not be established within bounded working-map checks.")
            Next
            Return jacobian
        Finally
            RestoreFullWeightedPoint(point, saved)
        End Try
    End Function

    Private Sub FitGaussianProfiledFallback(progress As IProgressReporter, ByRef beta() As Double,
                                            ByRef latest() As Double, ByRef latestMap As Global.BESHStatNG.Core.regression.WeightedAssociationState.Snapshot,
                                            ByRef used As Integer, totalBudget As Integer, ByRef evaluations As Long, evaluationBudget As Long,
                                            ByRef route As String, ByRef reason As String, ByRef parameterChange As Double,
                                            ByRef interrupted As Boolean, ByRef workExhausted As Boolean)
        Dim count As Integer = pWeightedAssociationState.AssociationCount, entryAssociation(count - 1) As Double
        Array.Copy(latest, p, entryAssociation, 0, count)
        For seed As Integer = 0 To 1
            If used >= totalBudget OrElse evaluations >= evaluationBudget OrElse workExhausted OrElse interrupted Then Exit For
            Dim association() As Double = If(seed = 0, New Double(count - 1) {}, DirectCast(entryAssociation.Clone(), Double())), phaseStart As Integer = used
            route = If(seed = 0, "profiled Gaussian mean fallback association zero", "profiled Gaussian mean fallback entry last accepted association")
            reason = "profiled Gaussian fallback iteration allocation exhausted"
            For attempt As Integer = 0 To 63
                If used >= totalBudget Then reason = "shared full-association fit iteration budget exhausted" : Exit For
                If evaluations >= evaluationBudget Then reason = "joint point-evaluation budget exhausted" : Exit For
                CoreServices.Regression.ThrowIfCancellationRequested("Weighted Gaussian profiled fallback cancelled.")
                If used > 0 AndAlso CoreServices.Regression.IsInterruptionRequested() Then interrupted = True : reason = "interrupted by user" : Exit For
                used += 1 : SaveWeightedIteration(beta, Double.NaN, used - 1)
                Try
                    Dim point() As Double = Nothing, residual() As Double = Nothing, jointResidual() As Double = Nothing, meanMeasure As Double = 0.0, momentMeasure As Double = 0.0
                    If Not TryGaussianProfiledPoint(association, point, residual, jointResidual, meanMeasure, momentMeasure, evaluations, evaluationBudget, reason) Then Exit For
                    Dim scales(count - 1) As Double
                    For j As Integer = 0 To count - 1 : scales(j) = Math.Max(1.0, Math.Abs(association(j))) : Next
                    Dim jacobian(,) As Double = GaussianProfiledJacobian(association, point, residual, scales, evaluations, evaluationBudget)
                    pWeightedCorrelationBudget.Charge(256L * count * count * count, "profiled Gaussian association Jacobian SVD")
                    Dim correction() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(InvertWeightedSystem(jacobian, True), residual), 0)
                    If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(correction) Then Throw New WeightedNumericalException("Profiled Gaussian moment correction exceeds finite numerical representation.")
                    Dim correctionNorm As Double = 0.0
                    For j As Integer = 0 To count - 1 : correction(j) = -correction(j) : correctionNorm = Math.Max(correctionNorm, Math.Abs(correction(j))) : Next
                    If meanMeasure <= pEps AndAlso momentMeasure <= pEps AndAlso correctionNorm <= pEps Then
                        'Keep the original full scaled-correction certificate; a
                        'small reduced moment residual alone is insufficient.
                        Dim fullScales(point.Length - 1) As Double
                        For j As Integer = 0 To point.Length - 1 : fullScales(j) = Math.Max(1.0, Math.Abs(point(j))) : Next
                        Dim fullJacobian(,) As Double = FullWeightedJacobian(point, jointResidual, fullScales, False, evaluations, evaluationBudget)
                        pWeightedCorrelationBudget.Charge(256L * point.Length * point.Length * point.Length, "profiled final original joint Jacobian SVD")
                        Dim fullCorrection() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(InvertWeightedSystem(fullJacobian, True), jointResidual), 0)
                        Dim fullNorm As Double = fullCorrection.Select(Function(value) Math.Abs(value)).Max()
                        If Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(fullCorrection) AndAlso fullNorm <= pEps Then
                            latest = DirectCast(point.Clone(), Double()) : latestMap = pWeightedAssociationState.Capture() : Array.Copy(point, beta, p)
                            parameterChange = fullNorm : SaveWeightedIteration(beta, fullNorm, used - 1) : pConverged = True
                            reason = "current original mean-score/raw-moment/full scaled-correction certificate after exact Gaussian conditional mean elimination" : Exit For
                        End If
                    End If
                    Dim merit As Double = residual.Sum(Function(value) value * value), fraction As Double = 1.0, accepted As Boolean = False
                    For line As Integer = 0 To 31
                        Dim candidate() As Double = DirectCast(association.Clone(), Double())
                        For j As Integer = 0 To count - 1 : candidate(j) += fraction * correction(j) * scales(j) : Next
                        Dim trialPoint() As Double = Nothing, trial() As Double = Nothing, trialJoint() As Double = Nothing, trialMean As Double = 0.0, trialMoment As Double = 0.0, trialReason As String = Nothing
                        If TryGaussianProfiledPoint(candidate, trialPoint, trial, trialJoint, trialMean, trialMoment, evaluations, evaluationBudget, trialReason) AndAlso trial.Sum(Function(value) value * value) <= (1.0 - 0.0001 * fraction) * merit Then
                            association = candidate : latest = DirectCast(trialPoint.Clone(), Double()) : latestMap = pWeightedAssociationState.Capture() : Array.Copy(trialPoint, beta, p)
                            parameterChange = fraction * correctionNorm : SaveWeightedIteration(beta, parameterChange, used - 1) : accepted = True : Exit For
                        End If
                        fraction *= 0.5
                    Next
                    If Not accepted Then reason = "bounded profiled Gaussian moment merit line search did not establish an accepted point" : Exit For
                Catch failure As Global.BESHStatNG.Core.regression.WeightedCorrelationWorkLimitException
                    workExhausted = True : reason = failure.Message : Exit For
                Catch failure As WeightedNumericalException
                    reason = failure.Message : Exit For
                Finally
                    RestoreFullWeightedPoint(latest, latestMap)
                End Try
                If progress IsNot Nothing Then progress.Report(CInt(100L * used / totalBudget), "Weighted GEE full association " & route & "; attempted step " & used.ToString(System.Globalization.CultureInfo.InvariantCulture))
            Next
            AddDiagnostic("Weighted full-association route attempt: " & route & "; outcome=" & If(pConverged, "certified", If(interrupted, "interrupted", "not certified")) & "; stop=" & reason & "; attempted steps=" & (used - phaseStart).ToString(System.Globalization.CultureInfo.InvariantCulture) & ".")
            If pConverged OrElse interrupted OrElse workExhausted Then Exit For
        Next
    End Sub


    Private Function FitWeightedFullAssociation(initial() As Double, progress As IProgressReporter, ByRef parameterChange As Double) As Double()
        Dim totalBudget As Integer = CInt(Math.Min(CLng(pMaxiter) + 1L, 256L)), used As Integer = 0, evaluations As Long = 0L
        Dim dimension As Integer = pWeightedAssociationState.Dimension, evaluationBudget As Long = Math.Min(64L * (dimension + 1L) * totalBudget, 8192L)
        Dim beta() As Double = DirectCast(initial.Clone(), Double()), original() As Double = FullWeightedPoint(initial, pWeightedAssociationState.Parameters())
        Dim latest() As Double = Nothing, latestMap As Global.BESHStatNG.Core.regression.WeightedAssociationState.Snapshot = Nothing
        Dim route As String = "primary Independence/supplied mean start with association zero", reason As String = "primary coupled iteration allocation exhausted"
        Dim interrupted As Boolean = False, workExhausted As Boolean = False
        Try
            Dim firstResidual() As Double = Nothing, firstMean As Double = 0.0, firstMoment As Double = 0.0
            If Not TryFullWeightedPoint(original, False, firstResidual, firstMean, firstMoment, evaluations, evaluationBudget, reason) Then Throw New WeightedNumericalException("Weighted GEE could not establish an accepted initial joint point: " & reason & ". No unweighted fit or association substitute was published.")
            latest = DirectCast(original.Clone(), Double()) : latestMap = pWeightedAssociationState.Capture()
            For phase As Integer = 0 To 3
                If used >= totalBudget OrElse evaluations >= evaluationBudget OrElse workExhausted OrElse interrupted Then Exit For
                Dim preconditioned As Boolean = phase > 0, point() As Double
                Select Case phase
                    Case 0
                        point = DirectCast(original.Clone(), Double())
                    Case 1
                        point = DirectCast(latest.Clone(), Double())
                        route = "left-preconditioned fallback latest accepted point continuation"
                    Case Else
                        point = DirectCast(original.Clone(), Double())
                        Dim value As Double = If(phase = 2, If(pWeightedAssociationState.IsAutoregressive, -0.5, -0.5 / Math.Max(1, pWeightedAssociationState.AxisSize - 1)), 0.5)
                        For j As Integer = p To point.Length - 1 : point(j) = value : Next
                        route = If(phase = 2, "left-preconditioned fallback original mean with negative interior association", "left-preconditioned fallback original mean with positive interior association")
                End Select
                Dim phaseStart As Integer = used
                reason = If(phase = 0, "primary coupled iteration allocation exhausted", "fallback coupled iteration allocation exhausted")
                For attempt As Integer = 0 To 63
                    If used >= totalBudget Then reason = "shared full-association fit iteration budget exhausted" : Exit For
                    If evaluations >= evaluationBudget Then reason = "joint point-evaluation budget exhausted" : Exit For
                    CoreServices.Regression.ThrowIfCancellationRequested("Weighted full-association solve cancelled.")
                    If used > 0 AndAlso CoreServices.Regression.IsInterruptionRequested() Then interrupted = True : reason = "interrupted by user" : Exit For
                    used += 1 : SaveWeightedIteration(beta, Double.NaN, used - 1)
                    Try
                        Dim residual() As Double = Nothing, meanMeasure As Double = 0.0, momentMeasure As Double = 0.0
                        If Not TryFullWeightedPoint(point, preconditioned, residual, meanMeasure, momentMeasure, evaluations, evaluationBudget, reason) Then Exit For
                        Dim scales(dimension - 1) As Double
                        For j As Integer = 0 To dimension - 1 : scales(j) = Math.Max(1.0, Math.Abs(point(j))) : Next
                        Dim jacobian(,) As Double = FullWeightedJacobian(point, residual, scales, preconditioned, evaluations, evaluationBudget)
                        pWeightedCorrelationBudget.Charge(256L * dimension * dimension * dimension, "general joint Jacobian SVD")
                        Dim correction() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(InvertWeightedSystem(jacobian, True), residual), 0)
                        If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(correction) Then Throw New WeightedNumericalException("Full weighted GEE Newton correction exceeds finite numerical representation.")
                        Dim correctionNorm As Double = 0.0
                        For j As Integer = 0 To dimension - 1 : correction(j) = -correction(j) : correctionNorm = Math.Max(correctionNorm, Math.Abs(correction(j))) : Next
                        If meanMeasure <= pEps AndAlso momentMeasure <= pEps AndAlso correctionNorm <= pEps Then
                            latest = DirectCast(point.Clone(), Double()) : latestMap = pWeightedAssociationState.Capture() : Array.Copy(point, beta, p)
                            parameterChange = correctionNorm : SaveWeightedIteration(beta, correctionNorm, used - 1)
                            pConverged = True : reason = If(pWeightedAssociationState.AssociationCount = 0, "current mean-score/scaled-correction certificate; association unavailable and effective identity convention", "current original mean-score/raw-moment/scaled-correction certificate") : Exit For
                        End If
                        Dim merit As Double = residual.Sum(Function(value) value * value), fraction As Double = 1.0, accepted As Boolean = False
                        For line As Integer = 0 To 31
                            Dim candidate() As Double = DirectCast(point.Clone(), Double())
                            For j As Integer = 0 To dimension - 1 : candidate(j) += fraction * correction(j) * scales(j) : Next
                            Dim trial() As Double = Nothing, trialMean As Double = 0.0, trialMoment As Double = 0.0, trialReason As String = Nothing
                            If TryFullWeightedPoint(candidate, preconditioned, trial, trialMean, trialMoment, evaluations, evaluationBudget, trialReason) AndAlso trial.Sum(Function(value) value * value) <= (1.0 - 0.0001 * fraction) * merit Then
                                point = candidate : latest = DirectCast(point.Clone(), Double()) : latestMap = pWeightedAssociationState.Capture() : Array.Copy(point, beta, p)
                                parameterChange = fraction * correctionNorm : SaveWeightedIteration(beta, parameterChange, used - 1) : accepted = True : Exit For
                            End If
                            fraction *= 0.5
                        Next
                        If Not accepted Then reason = "bounded full joint merit line search did not establish an accepted point" : Exit For
                    Catch failure As Global.BESHStatNG.Core.regression.WeightedCorrelationWorkLimitException
                        workExhausted = True : reason = failure.Message : Exit For
                    Catch failure As WeightedNumericalException
                        reason = failure.Message : Exit For
                    Finally
                        RestoreFullWeightedPoint(latest, latestMap)
                    End Try
                    If progress IsNot Nothing Then progress.Report(CInt(100L * used / totalBudget), "Weighted GEE full association " & route & "; attempted step " & used.ToString(System.Globalization.CultureInfo.InvariantCulture))
                Next
                AddDiagnostic("Weighted full-association route attempt: " & route & "; outcome=" & If(pConverged, "certified", If(interrupted, "interrupted", "not certified")) & "; stop=" & reason & "; attempted steps=" & (used - phaseStart).ToString(System.Globalization.CultureInfo.InvariantCulture) & ".")
                If pConverged OrElse interrupted OrElse workExhausted Then Exit For
            Next
            If Not pConverged AndAlso Not interrupted AndAlso Not workExhausted AndAlso used < totalBudget AndAlso evaluations < evaluationBudget AndAlso
               pWeightedAssociationState.AssociationCount > 0 AndAlso pFamily.GetType() Is GetType(Global.BESHStatNG.Core.regression.Gaussian) AndAlso pLink.GetType() Is GetType(Global.BESHStatNG.Core.regression.Identity) Then
                AddDiagnostic("The four original full-association routes did not certify a root. Exact Gaussian Identity conditional-mean elimination is attempted only as a deterministic fallback within the same remaining iteration, point-evaluation and algebra-work budgets; no alternate scientific equation or QL root preference is used.")
                FitGaussianProfiledFallback(progress, beta, latest, latestMap, used, totalBudget, evaluations, evaluationBudget, route, reason, parameterChange, interrupted, workExhausted)
            End If
            AddDiagnostic("Weighted full-association route=" & route & "; stop=" & reason & "; total attempted steps=" & used.ToString(System.Globalization.CultureInfo.InvariantCulture) & "/" & totalBudget.ToString(System.Globalization.CultureInfo.InvariantCulture) & "; attempted point evaluations=" & evaluations.ToString(System.Globalization.CultureInfo.InvariantCulture) & "/" & evaluationBudget.ToString(System.Globalization.CultureInfo.InvariantCulture) & ". Final root certification uses the original score and raw moment equations; no uniqueness claim.")
            Return beta
        Finally
            If latest Is Nothing Then
                pCachedMeans.Clear()
            Else
                RestoreFullWeightedPoint(latest, latestMap)
            End If
            pItration = used - 1
        End Try
    End Function

    Private Function InvertWeightedSystem(bread(,) As Double, Optional jacobian As Boolean = False) As Double(,)
        Const eps As Double = 0.00000000000000022204460492503131R
        Dim dimension As Integer = bread.GetLength(0), purpose As String = If(jacobian, "coupled Jacobian", "bread")
        If bread.GetLength(1) <> dimension OrElse Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(bread) Then Throw New WeightedNumericalException("Weighted GEE " & purpose & " is non-finite or nonsquare; estimation/inference unavailable.")
        Dim inverse(,) As Double
        Try
            inverse = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(bread, method:="SVD", allowPseudoinverse:=False)
        Catch ex As ApplicationException
            Throw New WeightedNumericalException("Weighted GEE " & purpose & " is singular or numerically rank-deficient; no generalized-inverse fit is published.", ex)
        End Try
        Dim norm As Double = 0.0, inverseNorm As Double = 0.0
        For i As Integer = 0 To dimension - 1
            Dim row As Double = 0.0, inverseRow As Double = 0.0
            For j As Integer = 0 To dimension - 1 : row += Math.Abs(bread(i, j)) : inverseRow += Math.Abs(inverse(i, j)) : Next
            norm = Math.Max(norm, row) : inverseNorm = Math.Max(inverseNorm, inverseRow)
        Next
        Dim condition As Double = norm * inverseNorm
        If Global.BESHStatNG.Core.AppInfrastructure.IsFinite(condition) Then
            If jacobian Then
                pWeightedJacobianConditionMaximum = Math.Max(pWeightedJacobianConditionMaximum, condition)
            Else
                pWeightedBreadConditionMaximum = Math.Max(pWeightedBreadConditionMaximum, condition)
            End If
        End If
        If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(inverse) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(condition) OrElse dimension * eps * condition > Math.Sqrt(eps) Then Throw New WeightedNumericalException("Weighted GEE " & purpose & " is too ill-conditioned for reliable estimation/inference.")
        Dim product As Double(,) = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(bread, inverse)
        For i As Integer = 0 To dimension - 1
            For j As Integer = 0 To dimension - 1
                If Math.Abs(product(i, j) - If(i = j, 1.0, 0.0)) > 64.0 * dimension * eps * Math.Max(1.0, condition) Then Throw New WeightedNumericalException("Weighted GEE " & purpose & " solve failed its backward-error check.")
            Next
        Next
        Return inverse
    End Function

    Private Function WeightedClusterOperator(index As Integer, ByRef derivative(,) As Double, ByRef inverseWorking(,) As Double) As Double(,)
        Dim means() As Double = pCachedMeans(index).Item1, size As Integer = means.Length
        derivative = MeanDeriv(pExogLi(index), pCachedMeans(index).Item2, index, False)
        Dim deviation(size - 1) As Double
        For row As Integer = 0 To size - 1 : deviation(row) = SafeStDevFromMu(means(row)) : Next
        If pWeightedAssociationState IsNot Nothing AndAlso Not pWeightedAssociationState.IsAutoregressive Then
            'Covariance only: mean/root arithmetic keeps the existing working
            'solve. Refine the same admitted R^-1(D/sigma), then divide by sigma.
            Dim rhs(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(derivative, deviation)
            Dim refined(,) As Double = Global.BESHStatNG.Core.regression.GEEcovStructUtils.SolveWeightedCovarianceWorkingBlock(pWeightedAssociationState.ClusterMatrix(index), rhs)
            inverseWorking = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(refined, deviation)
            AddDiagnostic("Weighted Toeplitz/Unstructured covariance-only working-block solves use at most three compensated-residual refinement corrections with the same effective R and existing backward/rank/condition guards; covariance availability does not establish convergence.")
        Else
            Dim ignored() As Double = Nothing, zeros(size - 1) As Double
            pCovStruct.covarianceMatrixSolve(means, index, Me, deviation, derivative, zeros, inverseWorking, ignored)
        End If
        If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(inverseWorking) Then Throw New InvalidOperationException("Weighted GEE effective working covariance solve is non-finite.")
        'V0 is symmetric. Solving p right-hand sides avoids constructing a dense
        'cluster inverse merely to form D'V0^-1W.
        Dim operatorMatrix(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Transpose(inverseWorking)
        For row As Integer = 0 To p - 1
            For column As Integer = 0 To size - 1 : operatorMatrix(row, column) *= NumericalWeight(index, column) : Next
        Next
        Return operatorMatrix
    End Function

    Private Sub ValidateWeightedMdResidual(system(,) As Double, rhs() As Double, adjusted() As Double)
        Const eps As Double = 0.00000000000000022204460492503131R
        Dim normSystem As Double = 0.0, normRhs As Double = 0.0, normAdjusted As Double = 0.0, normResidual As Double = 0.0
        For i As Integer = 0 To rhs.Length - 1
            Dim row As Double = 0.0, fitted As Double = 0.0
            For j As Integer = 0 To rhs.Length - 1 : row += Math.Abs(system(i, j)) : fitted += system(i, j) * adjusted(j) : Next
            normSystem = Math.Max(normSystem, row) : normRhs = Math.Max(normRhs, Math.Abs(rhs(i)))
            normAdjusted = Math.Max(normAdjusted, Math.Abs(adjusted(i))) : normResidual = Math.Max(normResidual, Math.Abs(fitted - rhs(i)))
        Next
        Dim tolerance As Double = 64.0 * rhs.Length * eps * Math.Max(1.0, normSystem * normAdjusted + normRhs)
        If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(adjusted) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(normResidual) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(tolerance) OrElse normResidual > tolerance Then Throw New InvalidOperationException("Weighted GEE bias-reduced covariance unavailable: reconstructed general leverage adjustment failed its existing backward-error bound.")
    End Sub

    Private Sub AccumulateWeightedMdInfluence(first As Integer, last As Integer, outsideBread(,) As Double,
                                              operators As List(Of Double(,)), derivatives As List(Of Double(,)),
                                              inverse(,) As Double, ByRef covariance(,) As Double)
        CoreServices.Regression.ThrowIfCancellationRequested("Weighted GEE bias-reduced influence calculation cancelled.")
        If first = last Then
            Dim k(,) As Double = operators(first), d(,) As Double = derivatives(first)
            Dim residual() As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(pEndogLi(first), pCachedMeans(first).Item1)
            If residual.Length > 1024 Then
                AddDiagnostic("Weighted bias-reduced covariance is unavailable for clusters exceeding 1024 observations; completed robust/model covariance remains available.")
                Throw New InvalidOperationException("Weighted GEE bias-reduced covariance is unavailable for clusters exceeding 1024 observations: the bounded dense leverage correction was not executed. Raw robust/model covariance remains available.")
            End If
            Dim system(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.IdentityMatrix(residual.Length - 1), Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(d, inverse), k))
            'Retain the elected general I-H rank, conditioning and backward-error
            'availability guard. Its rounded adjustment is not composed through B again.
            SolveBiasReducedResidualSystem(system, residual)
            Dim score() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(k, residual), 0)
            Dim leaveoutInverse(,) As Double = InvertWeightedSystem(outsideBread)
            Dim influence() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(leaveoutInverse, score), 0)
            Dim normSystem As Double = 0.0, normScore As Double = 0.0, normInfluence As Double = 0.0, errorNorm As Double = 0.0
            For i As Integer = 0 To p - 1
                Dim row As Double = 0.0, fitted As Double = 0.0
                For j As Integer = 0 To p - 1 : row += Math.Abs(outsideBread(i, j)) : fitted += outsideBread(i, j) * influence(j) : Next
                normSystem = Math.Max(normSystem, row) : normScore = Math.Max(normScore, Math.Abs(score(i)))
                normInfluence = Math.Max(normInfluence, Math.Abs(influence(i))) : errorNorm = Math.Max(errorNorm, Math.Abs(fitted - score(i)))
            Next
            Const eps As Double = 0.00000000000000022204460492503131R
            Dim tolerance As Double = 64.0 * p * eps * Math.Max(1.0, normSystem * normInfluence + normScore)
            If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(influence) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(errorNorm) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(tolerance) OrElse errorNorm > tolerance Then Throw New InvalidOperationException("Weighted GEE bias-reduced covariance unavailable: leave-other-cluster influence solve failed its backward-error check.")
            Dim adjusted() As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(residual, Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(d, influence), 0))
            ValidateWeightedMdResidual(system, residual, adjusted)
            For i As Integer = 0 To p - 1
                For j As Integer = i To p - 1
                    Dim value As Double = influence(i) * influence(j)
                    covariance(i, j) += value
                    If i <> j Then covariance(j, i) += value
                Next
            Next
            Return
        End If
        'Recompute aggregate blocks by levels: O(log G * sum m_i*p^2) work,
        'O(log G*p^2) auxiliary storage. Never subtract a dominant own bread
        'from the rounded global total, and never perform G^2 cluster sums.
        Dim middle As Integer = first + (last - first) \ 2
        Dim leftBread(p - 1, p - 1) As Double, rightBread(p - 1, p - 1) As Double
        For group As Integer = first To middle
            leftBread = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(leftBread, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(operators(group), derivatives(group)))
        Next
        For group As Integer = middle + 1 To last
            rightBread = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(rightBread, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(operators(group), derivatives(group)))
        Next
        AccumulateWeightedMdInfluence(first, middle, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(outsideBread, rightBread), operators, derivatives, inverse, covariance)
        AccumulateWeightedMdInfluence(middle + 1, last, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(outsideBread, leftBread), operators, derivatives, inverse, covariance)
    End Sub

    Private Sub AddFullWeightedModelInfluence(ByRef covariance(,) As Double, vector() As Double, inverse(,) As Double, innovation As Double)
        Dim influence() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(inverse, vector), 0)
        Dim scale As Double = Math.Sqrt(pScale) * Math.Sqrt(innovation)
        For i As Integer = 0 To p - 1 : influence(i) *= scale : Next
        If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(influence) Then Throw New InvalidOperationException("Weighted model influence exceeds finite numerical representation; no partial covariance was published.")
        For i As Integer = 0 To p - 1
            For j As Integer = i To p - 1
                Dim value As Double = influence(i) * influence(j)
                covariance(i, j) += value
                If i <> j Then covariance(j, i) += value
            Next
        Next
    End Sub

    Private Function ComputeFullWeightedModelCovariance(operators As List(Of Double(,)), inverse(,) As Double) As Double(,)
        Dim covariance(p - 1, p - 1) As Double
        For group As Integer = 0 To pNoGroup - 1
            CoreServices.Regression.ThrowIfCancellationRequested("Weighted actual-working-matrix model covariance cancelled.")
            Dim k(,) As Double = operators(group), means() As Double = pCachedMeans(group).Item1, size As Integer = means.Length
            If pWeightedAssociationState.IsAutoregressive Then
                'T R T' = v0 v0' +(1-rho^2)sum(j>=1)vj vj',
                'vj=T[:,j]+rho*v(j+1), T=K diag(sigma). No dense AR block.
                Dim suffix(p - 1) As Double, rho As Double = pWeightedAssociationState.ArParameter
                For row As Integer = size - 1 To 0 Step -1
                    If row Mod 256 = 0 Then CoreServices.Regression.ThrowIfCancellationRequested("Weighted analytic AR model covariance cancelled.")
                    For coefficient As Integer = 0 To p - 1 : suffix(coefficient) = k(coefficient, row) * SafeStDevFromMu(means(row)) + rho * suffix(coefficient) : Next
                    AddFullWeightedModelInfluence(covariance, suffix, inverse, If(row = 0, 1.0, 1.0 - rho * rho))
                Next
            Else
                Dim correlation(,) As Double = pWeightedAssociationState.ClusterMatrix(group), fault As Integer = 0
                Dim lower(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(correlation, fault, False)
                If fault <> 0 OrElse Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(lower) Then Throw New InvalidOperationException("Actual effective weighted working matrix did not establish its model-covariance factor; no additional repair was substituted.")
                For column As Integer = 0 To size - 1
                    Dim vector(p - 1) As Double
                    For coefficient As Integer = 0 To p - 1
                        For row As Integer = column To size - 1 : vector(coefficient) += k(coefficient, row) * SafeStDevFromMu(means(row)) * lower(row, column) : Next
                    Next
                    AddFullWeightedModelInfluence(covariance, vector, inverse, 1.0)
                Next
            End If
        Next
        Return covariance
    End Function

    Private Function ComputeWeightedCovariance(biasReduced As Boolean) As Double(,)
        Dim bread(p - 1, p - 1) As Double, meat(p - 1, p - 1) As Double, modelMeat(p - 1, p - 1) As Double
        Dim operators As New List(Of Double(,)), derivatives As New List(Of Double(,))
        For group As Integer = 0 To pNoGroup - 1
            Dim d(,) As Double = Nothing, inverseV(,) As Double = Nothing
            Dim k(,) As Double = WeightedClusterOperator(group, d, inverseV)
            bread = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(bread, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(k, d))
            operators.Add(k) : derivatives.Add(d)
        Next
        Dim inverse(,) As Double = InvertWeightedSystem(bread), scores(pNoGroup - 1, p - 1) As Double
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(pScale) OrElse pScale < 0.0 Then Throw New InvalidOperationException("Weighted GEE inference requires a finite nonnegative Pearson scale.")
        If biasReduced Then
            Dim biasCovariance(p - 1, p - 1) As Double, outsideBread(p - 1, p - 1) As Double
            AccumulateWeightedMdInfluence(0, pNoGroup - 1, outsideBread, operators, derivatives, inverse, biasCovariance)
            biasCovariance = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(biasCovariance, pScalingFactor)
            If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(biasCovariance) Then Throw New InvalidOperationException("Weighted GEE bias-reduced covariance is non-finite; no partial matrix was published.")
            AddDiagnostic("Weighted bias-reduced covariance uses the algebraically equivalent leave-other-cluster influence solve and Gram sum, with unchanged general leverage/rank/condition and dense-cluster availability guards.")
            Return biasCovariance
        End If
        Dim fullModel(,) As Double = If(pWeightedAssociationState Is Nothing, Nothing, ComputeFullWeightedModelCovariance(operators, inverse))
        For group As Integer = 0 To pNoGroup - 1
            CoreServices.Regression.ThrowIfCancellationRequested("Weighted GEE covariance calculation cancelled.")
            Dim k(,) As Double = operators(group), d(,) As Double = derivatives(group)
            Dim residual() As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(pEndogLi(group), pCachedMeans(group).Item1)
            Dim score() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(k, residual), 0)
            Dim influence() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(inverse, score), 0)
            For i As Integer = 0 To p - 1
                For j As Integer = i To p - 1
                    Dim value As Double = influence(i) * influence(j)
                    meat(i, j) += value
                    If i <> j Then meat(j, i) += value
                Next
            Next
            For j As Integer = 0 To p - 1 : scores(group, j) = score(j) : Next
            If Not biasReduced AndAlso pWeightedAssociationState Is Nothing Then
                'For the two original weighted structures, construct the actual V0 explicitly.
                'The model assumption is Sigma=phi V0, not V0/W.
                Dim means() As Double = pCachedMeans(group).Item1
                Dim association As Double = If(pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Exchangable), DirectCast(pCovStruct, Global.BESHStatNG.Core.regression.Exchangable).WeightedAssociation, 0.0)
                Dim transformed(p - 1, means.Length - 1) As Double, total(p - 1) As Double
                For i As Integer = 0 To p - 1
                    For j As Integer = 0 To means.Length - 1
                        transformed(i, j) = k(i, j) * SafeStDevFromMu(means(j))
                        total(i) += transformed(i, j)
                    Next
                Next
                For i As Integer = 0 To p - 1
                    For j As Integer = 0 To p - 1
                        Dim dot As Double = 0.0
                        For row As Integer = 0 To means.Length - 1 : dot += transformed(i, row) * transformed(j, row) : Next
                        modelMeat(i, j) += pScale * ((1.0 - association) * dot + association * total(i) * total(j))
                    Next
                Next
            End If
        Next
        Dim covariance(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(meat, pScalingFactor)
        If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(covariance) Then Throw New InvalidOperationException("Weighted GEE covariance is non-finite; no partial matrix was published.")
        If biasReduced Then Return covariance
        Dim model(,) As Double = If(pWeightedAssociationState Is Nothing, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(inverse, modelMeat), Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Transpose(inverse)), fullModel)
        model = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(model, pScalingFactor)
        If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(model) Then Throw New InvalidOperationException("Weighted GEE model covariance is non-finite; no partial matrix was published.")
        pClusterScoreRank = Global.BESHStatNG.Core.regression.MixedModelNumericalDiagnostics.NumericRankBySvd(scores)
        pCovNaive = model : pCovRobust = covariance : pCovarianceAvailable = True
        Return covariance
    End Function

    ''' <summary>
    ''' Computes the Mancl-DeRouen-style bias-reduced sandwich covariance.
    ''' </summary>
    ''' <param name="cnaive">The established model-based covariance baseline for the omitted/unit-weight route.
    ''' Nonunit-weight covariance is derived from the actual score operator, not inferred from this baseline.</param>
    ''' <returns>A completed bias-reduced coefficient covariance, or an explicit availability failure.</returns>
    ''' <remarks>
    ''' <para>For nonunit case weights, K_i = D_i^T V0_i^-1 W_i, B = sum(K_i D_i),
    ''' H_i = D_i B^-1 K_i, and (I-H_i) a_i = r_i. The generally nonsymmetric
    ''' leverage system requires finite full numerical rank, conditioning and backward-error certificates.</para>
    ''' <para>With adjusted score s_i* = K_i a_i, the covariance is
    ''' scalingFactor * B^-1 sum(s_i* s_i*^T) B^-T. Both sandwich sides retain the
    ''' correct transpose; W_i is applied once at the observation operator.</para>
    ''' <para>The weighted implementation evaluates the same influence stably as
    ''' t_i = (sum_{j != i} K_j D_j)^-1 K_i r_i and a_i = r_i + D_i t_i,
    ''' then forms scalingFactor * sum(t_i t_i^T). It additionally certifies the
    ''' leave-other-cluster solve and reconstructed general leverage residual.
    ''' No covariance ridge, generalized inverse or blanket symmetrization is used.</para>
    ''' <para>The omitted/unit-weight route retains its established symmetric-bread arithmetic,
    ''' scale and finite-sample conventions. Weighted dense leverage corrections above1024
    ''' observations per cluster are unavailable. A failed lazy correction leaves already
    ''' completed raw robust/model covariance available and publishes no partial bias matrix.</para>
    ''' </remarks>
    Private Function ComputeBScovMat(cnaive(,) As Double) As Double(,)
        If pHasNonUnitWeights Then
            Try
                Return ComputeWeightedCovariance(True)
            Catch failure As WeightedNumericalException
                'Lazy public queries retain the established public exception type.
                'Only the fully completed local matrix may become the bias cache.
                Throw New InvalidOperationException(failure.Message, failure)
            End Try
        End If
        'Fit the bias-corrected sandwich estimate of Mancl and DeRouen.
        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("proc started: gee.ComputeBScovMat")

        Dim strTmpTrace As String = String.Empty, srt() As Double = Nothing

        cnaive = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(cnaive, 1.0 / pScalingFactor)
        If pScale = 0 Then pScale = EstimateScale()
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(pScale) OrElse pScale <= 0.0 Then
            Throw New InvalidOperationException("GEE bias-reduced covariance requires a finite positive residual scale.")
        End If

        Dim bcm(p - 1, p - 1) As Double
        For i = 0 To pNoGroup - 1
            Dim expval = pCachedMeans(i).Item1
            Dim lin_pred = pCachedMeans(i).Item2
            Dim endog = pEndogLi(i)
            Dim exog = pExogLi(i)

            Dim sdev(expval.GetUpperBound(0)) As Double ', resid(1 To expval.GetUpperBound(0))
            Dim resid = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(endog, expval)
            Dim dmat = MeanDeriv(exog, lin_pred, i, False)
            For j = 0 To expval.GetUpperBound(0)
                sdev(j) = SafeStDevFromMu(expval(j))
            Next

            Dim vinv_d(,) As Double = Nothing, vinv_resid() As Double = Nothing
            pCovStruct.covarianceMatrixSolve(expval, i, Me, sdev, dmat, resid, vinv_d, vinv_resid, strTmpTrace) ' vinv_d, vinv_resid - are results
            If strTmpTrace <> String.Empty Then Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"strTmpTrace= {strTmpTrace}")

            vinv_d = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(vinv_d, 1.0 / pScale)
            Dim hmat(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(vinv_d, cnaive), Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Transpose(dmat))
            hmat = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Transpose(hmat)

            Dim tmp2 = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.IdentityMatrix(resid.GetUpperBound(0)), hmat)
            Dim aresid() As Double = SolveBiasReducedResidualSystem(tmp2, resid)
            strTmpTrace = String.Empty
            pCovStruct.covarianceMatrixSolve(expval, i, Me, sdev, dmat, aresid, tmp2, srt, strTmpTrace) ' tmp2, srt - are results (reusing tmp2)
            If strTmpTrace <> String.Empty Then Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"strTmpTrace= {strTmpTrace}")

            srt = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Transpose(dmat), srt), 0)
            For j = 0 To srt.GetUpperBound(0)
                srt(j) /= pScale
            Next
            bcm = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(bcm, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.OuterProduct(srt, srt))
        Next

        Dim covariance(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(cnaive, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(bcm, cnaive))
        covariance = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(covariance, pScalingFactor)

        Return covariance
    End Function

    ''' <summary>
    ''' Solves the generally nonsymmetric Mancl-DeRouen system without symmetrizing
    ''' I-H, substituting tiny pivots, or returning a generalized-inverse variance.
    ''' Rank, conditioning, finite values, and backward error are checked explicitly.
    ''' </summary>
    Private Shared Function SolveBiasReducedResidualSystem(system(,) As Double, rhs() As Double) As Double()
        Const MachineEpsilon As Double = 0.00000000000000022204460492503131R
        If system Is Nothing OrElse rhs Is Nothing OrElse rhs.Length = 0 OrElse
           system.GetLength(0) <> rhs.Length OrElse system.GetLength(1) <> rhs.Length OrElse
           Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(system) OrElse
           Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(rhs) Then
            Throw New InvalidOperationException("GEE bias-reduced residual system must be square, finite, and nonempty.")
        End If

        Dim inverse(,) As Double
        Try
            'The existing strict SVD inverse rejects numerical rank deficiency.
            'It never uses the legacy LU tiny-pivot substitution or a pseudoinverse.
            inverse = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(system, method:="SVD", allowPseudoinverse:=False)
        Catch ex As ApplicationException
            Throw New InvalidOperationException("GEE bias-reduced covariance unavailable: I-H is singular or numerically rank-deficient.", ex)
        End Try
        If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(inverse) Then
            Throw New InvalidOperationException("GEE bias-reduced covariance unavailable: the residual-system inverse is non-finite.")
        End If

        Dim normSystem As Double = 0.0, normInverse As Double = 0.0, normRhs As Double = 0.0
        For i As Integer = 0 To rhs.Length - 1
            Dim rowSystem As Double = 0.0, rowInverse As Double = 0.0
            For j As Integer = 0 To rhs.Length - 1
                rowSystem += Math.Abs(system(i, j))
                rowInverse += Math.Abs(inverse(i, j))
            Next
            normSystem = Math.Max(normSystem, rowSystem)
            normInverse = Math.Max(normInverse, rowInverse)
            normRhs = Math.Max(normRhs, Math.Abs(rhs(i)))
        Next
        'The normwise forward-error bound must retain at least half of double precision.
        Dim conditioningBound As Double = rhs.Length * MachineEpsilon * normSystem * normInverse
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(conditioningBound) OrElse conditioningBound > Math.Sqrt(MachineEpsilon) Then
            Throw New InvalidOperationException("GEE bias-reduced covariance unavailable: I-H is too ill-conditioned for a reliable residual correction.")
        End If

        Dim solution() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(inverse, rhs), 0)
        If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(solution) Then
            Throw New InvalidOperationException("GEE bias-reduced covariance unavailable: the residual correction is non-finite.")
        End If
        Dim normSolution As Double = 0.0, normResidual As Double = 0.0
        For i As Integer = 0 To rhs.Length - 1
            normSolution = Math.Max(normSolution, Math.Abs(solution(i)))
            Dim fitted As Double = 0.0
            For j As Integer = 0 To rhs.Length - 1
                fitted += system(i, j) * solution(j)
            Next
            normResidual = Math.Max(normResidual, Math.Abs(fitted - rhs(i)))
        Next
        Dim residualScale As Double = normSystem * normSolution + normRhs
        Dim residualTolerance As Double = 64.0 * rhs.Length * MachineEpsilon * Math.Max(1.0, residualScale)
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(normResidual) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(residualTolerance) OrElse normResidual > residualTolerance Then
            Throw New InvalidOperationException("GEE bias-reduced covariance unavailable: the residual-system solve failed its backward-error check.")
        End If
        Return solution
    End Function

    ''' <summary>
    ''' Computes model-based and robust sandwich coefficient covariance matrices.
    ''' </summary>
    ''' <remarks>
    ''' <para>For nonunit case weights, K_i = D_i^T V0_i^-1 W_i,
    ''' B = sum(K_i D_i), and s_i = K_i r_i. Robust covariance is
    ''' scalingFactor * B^-1 sum(s_i s_i^T) B^-T, evaluated as the equivalent
    ''' influence Gram sum. The bread may be nonsymmetric and requires a strict general solve.</para>
    ''' <para>Weighted model covariance assumes actual residual Sigma_i = phi V0_i and is
    ''' scalingFactor * B^-1 sum(K_i Sigma_i K_i^T) B^-T. It is not phi B^-1
    ''' under unequal case weights. The working matrices actually used by the solve determine Sigma_i.</para>
    ''' <para>The omitted/unit-weight route retains the established symmetric-bread,
    ''' covariance scaling and qualified rank policy. Its mathematical sandwich can likewise
    ''' be written with B^-T because that bread is symmetric; its existing arithmetic is unchanged.</para>
    ''' <para>Covariance is published only after a finite completed local matrix is available.
    ''' Joint robust inference additionally requires the reported cluster-score rank and fit
    ''' availability conditions. Later bias-reduction or criterion failures do not erase
    ''' successful raw covariance retrieval.</para>
    ''' </remarks>
    Private Sub ComputeCovMat()
        If pHasNonUnitWeights Then
            ComputeWeightedCovariance(False)
            Return
        End If
        'Returns the sampling covariance matrix of the regression parameters and related quantities.
        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("proc started: gee.ComputeCovMat")
        Dim strTmpTrace As String = String.Empty

        Dim bmat(p - 1, p - 1) As Double, cmat(p - 1, p - 1) As Double
        Dim clusterScores(pNoGroup - 1, p - 1) As Double
        pClusterScoreRank = 0
        ' Independence has diagonal working covariance. Preserve its weighted design
        ' so full-rank bread inversion need not square the design conditioning.
        Dim independentDesign(,) As Double = Nothing
        If pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Independence) AndAlso n >= p Then ReDim independentDesign(n - 1, p - 1)
        Dim designRow As Integer = 0
        Dim finiteIndependentDesign As Boolean = True
        For i = 0 To pNoGroup - 1
            Dim expval = pCachedMeans(i).Item1
            Dim lin_pred = pCachedMeans(i).Item2
            Dim endog = pEndogLi(i)
            Dim exog = pExogLi(i)

            Dim resid(expval.GetUpperBound(0)) As Double, sdev(expval.GetUpperBound(0)) As Double
            resid = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(endog, expval)
            Dim dmat = MeanDeriv(exog, lin_pred, i, False)
            For j = 0 To expval.GetUpperBound(0)
                sdev(j) = SafeStDevFromMu(expval(j))
            Next

            If independentDesign IsNot Nothing Then
                For row As Integer = 0 To dmat.GetLength(0) - 1
                    For column As Integer = 0 To p - 1
                        Dim entry As Double = dmat(row, column) / sdev(row)
                        independentDesign(designRow, column) = entry
                        If Double.IsNaN(entry) OrElse Double.IsInfinity(entry) Then finiteIndependentDesign = False
                    Next
                    designRow += 1
                Next
            End If
            Dim wresid = resid
            Dim wdmat = dmat
            Dim vinv_d(,) As Double = Nothing, vinv_resid() As Double = Nothing
            pCovStruct.covarianceMatrixSolve(expval, i, Me, sdev, wdmat, wresid, vinv_d, vinv_resid, strTmpTrace) ' vinv_d, vinv_resid - are results
            If strTmpTrace <> String.Empty Then Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"strTmpTrace= {strTmpTrace}")
            bmat = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(bmat, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Transpose(dmat), vinv_d))
            Dim dvinv_resid = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Transpose(dmat), vinv_resid)
            For j As Integer = 0 To p - 1 : clusterScores(i, j) = dvinv_resid(j, 0) : Next
            cmat = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(cmat, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.OuterProduct(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(dvinv_resid, 0), Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(dvinv_resid, 0)))
        Next

        pClusterScoreRank = Global.BESHStatNG.Core.regression.MixedModelNumericalDiagnostics.NumericRankBySvd(clusterScores)
        If pScale = 0 Then pScale = EstimateScale()
        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"bmatfull={Global.BESHStatNG.Core.regression.GEECoreFormatting.ArrayToString(bmat)}")
        Dim covarianceNaive(p - 1, p - 1), covarianceRobust(p - 1, p - 1) As Double
        'compute matrix inversion

        Dim bmatInv(,) As Double = Nothing
        If independentDesign IsNot Nothing AndAlso finiteIndependentDesign AndAlso designRow = n Then bmatInv = TryIndependentBreadInverse(independentDesign)
        If bmatInv Is Nothing Then bmatInv = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(bmat, method:="CHOL", allowPseudoinverse:=True)
        covarianceRobust = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(bmatInv, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(cmat, bmatInv))

        For i = 0 To p - 1
            For j = 0 To p - 1
                covarianceNaive(i, j) = bmatInv(i, j) * pScale * pScalingFactor
                covarianceRobust(i, j) = covarianceRobust(i, j) * pScalingFactor
            Next
        Next
        pCovNaive = covarianceNaive
        pCovRobust = covarianceRobust
        pCovarianceAvailable = True
    End Sub

    ''' <summary>
    ''' Estimates the scale/dispersion parameter <c>φ</c> used in covariance scaling and scaled residuals.
    ''' </summary>
    ''' <param name="bForce">
    ''' If <c>True</c>, forces recomputation even when the family implies <c>φ = 1</c> under the current configuration.
    ''' </param>
    ''' <returns>The estimated scale parameter <c>φ</c>.</returns>
    ''' <remarks>
    ''' <para>
    ''' For many canonical count/binary families, the code returns <c>1.0</c> when <c>pScaleType = 0</c>:
    ''' Binomial, Poisson, and Negative Binomial.
    ''' </para>
    ''' <para>
    ''' Otherwise, this implementation computes Pearson-residual scale:
    ''' </para>
    ''' <para>
    ''' Let <c>rᵢⱼ = (yᵢⱼ − μᵢⱼ) / sqrt(Var(μᵢⱼ))</c>.
    ''' Then <c>φ</c> is proportional to the average of <c>rᵢⱼ²</c> over all observations.
    ''' </para>
    ''' <para>
    ''' In code:
    ''' </para>
    ''' <para>
    ''' <c>φ = (Σ r²) / denom</c>,
    ''' where <c>denom = fSum</c> (total observation count) by default, and if <c>UseP</c> is True:
    ''' <c>denom = fSum * (n − p)/n</c>.
    ''' </para>
    ''' <para>
    ''' This matches your current logic and may differ from other common conventions (e.g., dividing by <c>n − p</c>).
    ''' </para>
    ''' </remarks>
    Function EstimateScale(Optional bForce As Boolean = False) As Double
        'The scale parameter is estimated as the sum of squared Pearson residuals divided by

        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("proc started: gee.estimateScale")
        If bForce Then GoTo 1

        If pScaleType = 0 And (TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial Or TypeOf pFamily Is Global.BESHStatNG.Core.regression.Poisson Or TypeOf pFamily Is Global.BESHStatNG.Core.regression.NegativeBinomial) Then
            Return 1.0
        Else
1:          Dim estScale As Double = 0.0
            Dim fSum As Double = 0.0
            For i = 0 To pNoGroup - 1
                Dim expval = pCachedMeans(i).Item1
                Dim endog = pEndogLi(i)
                Dim ResId(expval.GetUpperBound(0)) As Double, sdev(expval.GetUpperBound(0)) As Double

                For j = 0 To expval.GetUpperBound(0)
                    sdev(j) = SafeStDevFromMu(expval(j))
                Next

                ' If any NaN stdev appears, bail out safely
                If sdev.Any(Function(z) Double.IsNaN(z)) Then Return Double.NaN

                ResId = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(endog, expval), sdev)

                For j = 0 To ResId.GetUpperBound(0)
                    If pHasNonUnitWeights Then
                        estScale += NumericalWeight(i, j) * ResId(j) * ResId(j)
                    Else
                        estScale += ResId(j) * ResId(j)
                    End If
                Next
                fSum += If(pHasNonUnitWeights, NumericalWeightSum(i), CDbl(ResId.Length()))
            Next

            estScale /= If(Me.pbUseP, (fSum * (n - p) / n), fSum)
            Return estScale
        End If

    End Function

    ''' <summary>
    ''' Computes the GEE score vector and Newton/Fisher-scoring update step for the mean parameters <c>β</c>.
    ''' </summary>
    ''' <param name="update">
    ''' Output: the parameter step vector <c>Δβ = B⁻¹U</c> used by <see cref="Fit"/>.
    ''' </param>
    ''' <param name="score">
    ''' Output: the score vector <c>U(β) = Σ Dᵀ V⁻¹ (y − μ)</c>.
    ''' </param>
    ''' <remarks>
    ''' For each cluster <c>i</c> this method obtains from the covariance structure solver:
    ''' <c>Vᵢ⁻¹ Dᵢ</c> and <c>Vᵢ⁻¹ (yᵢ − μᵢ)</c>, then accumulates
    ''' <c>B += Dᵢᵀ (Vᵢ⁻¹ Dᵢ)</c> and <c>U += Dᵢᵀ (Vᵢ⁻¹ (yᵢ − μᵢ))</c>.
    ''' Finally, it returns <c>Δβ = B⁻¹ U</c>.
    ''' </remarks>
    Private Sub updateMeanParams(ByRef update() As Double, ByRef score() As Double,
                                 Optional ByRef scoreBound() As Double = Nothing,
                                 Optional ByRef bread(,) As Double = Nothing,
                                 Optional working As Global.BESHStatNG.Core.regression.GEEcovStruct = Nothing,
                                 Optional scoreOnly As Boolean = False)
        'update and score is the output

        Dim strTmpTrace As String, bmat(p - 1, p - 1) As Double, score_(p - 1, 0) As Double
        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("proc started: gee.updateMeanParams")
        For i = 0 To p - 1 : score_(i, 0) = 0 : Next
        Dim workingStructure As Global.BESHStatNG.Core.regression.GEEcovStruct = If(working, pCovStruct)
        If scoreBound IsNot Nothing Then Array.Clear(scoreBound, 0, scoreBound.Length)

        For i = 0 To pNoGroup - 1
            Dim expval = pCachedMeans(i).Item1
            Dim lin_pred = pCachedMeans(i).Item2
            Dim endog = pEndogLi(i)
            Dim exog = pExogLi(i)

            Dim resid(expval.GetUpperBound(0)) As Double, sdev(expval.GetUpperBound(0)) As Double
            resid = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(endog, expval)
            Dim dmat(,) As Double = MeanDeriv(exog, lin_pred, i, False)
            For j = 0 To expval.GetUpperBound(0)
                sdev(j) = SafeStDevFromMu(expval(j))
            Next

            Dim wresid = resid
            Dim wdmat = dmat
            If pHasNonUnitWeights Then
                wresid = DirectCast(resid.Clone(), Double())
                wdmat = DirectCast(dmat.Clone(), Double(,))
                For row As Integer = 0 To resid.Length - 1
                    wresid(row) *= NumericalWeight(i, row)
                    For column As Integer = 0 To p - 1 : wdmat(row, column) *= NumericalWeight(i, row) : Next
                Next
            End If

            Dim vinv_d(,) As Double = Nothing, vinv_resid() As Double = Nothing
            strTmpTrace = String.Empty
            workingStructure.covarianceMatrixSolve(expval, i, Me, sdev, wdmat, wresid, vinv_d, vinv_resid, strTmpTrace) ' vinv_d, vinv_resid - are results
            If strTmpTrace <> String.Empty Then Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"strTmpTrace= {strTmpTrace}")

            bmat = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(bmat, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Transpose(dmat), vinv_d))
            score_ = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(score_, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Transpose(dmat), vinv_resid))
            If scoreBound IsNot Nothing Then
                If pHasNonUnitWeights Then
                    Dim unweightedSolved(,) As Double = Nothing, ignoredWeighted() As Double = Nothing
                    workingStructure.covarianceMatrixSolve(expval, i, Me, sdev, dmat, resid, unweightedSolved, ignoredWeighted, strTmpTrace)
                    For row As Integer = 0 To endog.Length - 1
                        For column As Integer = 0 To p - 1
                            scoreBound(column) += Math.Abs(unweightedSolved(row, column)) * NumericalWeight(i, row) * (Math.Abs(endog(row)) + Math.Abs(expval(row)))
                        Next
                    Next
                Else
                Dim inverseWorking(,) As Double = Nothing, ignored() As Double = Nothing
                Dim identity As Double(,) = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.IdentityMatrix(resid.GetUpperBound(0))
                workingStructure.covarianceMatrixSolve(expval, i, Me, sdev, identity, resid, inverseWorking, ignored, strTmpTrace)
                For row As Integer = 0 To endog.Length - 1
                    Dim signal As Double = 0.0
                    For column As Integer = 0 To endog.Length - 1
                        signal += Math.Abs(inverseWorking(row, column)) * (Math.Abs(endog(column)) + Math.Abs(expval(column))) * If(pHasNonUnitWeights, NumericalWeight(i, column), 1.0)
                    Next
                    For j As Integer = 0 To p - 1 : scoreBound(j) += Math.Abs(dmat(row, j)) * signal : Next
                Next
                End If
            End If
        Next

        score = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(score_, 0)
        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"bmatfull= {Global.BESHStatNG.Core.regression.GEECoreFormatting.ArrayToString(bmat)} scorefull={Global.BESHStatNG.Core.regression.GEECoreFormatting.ArrayToString(score)}")

        bread = bmat
        If scoreOnly Then Return
        Dim tmp = If(pHasNonUnitWeights, InvertWeightedSystem(bmat), Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(bmat, method:="CHOL", allowPseudoinverse:=True))
        update = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(tmp, score_), 0)

    End Sub

    ''' <summary>
    ''' Computes <c>D = ∂μ/∂β</c> for one cluster, i.e. the derivative of the mean vector with respect to <c>β</c>.
    ''' </summary>
    ''' <param name="exog">Cluster design matrix <c>Xᵢ</c> including intercept (shape mᵢ × p).</param>
    ''' <param name="lin_pred">
    ''' Cluster linear predictor array <c>ηᵢ</c> (shape mᵢ × 1). This may be modified to include the offset depending on flags.
    ''' </param>
    ''' <param name="idx">Cluster index used to retrieve the matching offset vector.</param>
    ''' <param name="bUseOffset">
    ''' If <c>True</c> and an offset was supplied, adds the offset to <paramref name="lin_pred"/> before evaluating <c>dμ/dη</c>.
    ''' </param>
    ''' <returns>
    ''' MatrixType <c>Dᵢ</c> where row <c>j</c> is <c>xᵢⱼ * (dμ/dη)(ηᵢⱼ)</c>.
    ''' </returns>
    ''' <remarks>
    ''' Using the inverse link derivative:
    ''' <c>dμ/dη = (g⁻¹)'(η)</c>.
    ''' Then
    ''' <c>Dᵢ = diag(dμ/dη) Xᵢ</c>.
    ''' </remarks>
    Private Function MeanDeriv(exog(,) As Double, lin_pred(,) As Double, idx As Integer,
                               Optional bUseOffset As Boolean = True) As Double(,)
        'Returns: The value of the derivative of the expected endog with respect to the parameter vector.
        'Notes: If there is exposure, it should be added to lin_pred prior to calling this function.

        Dim idl(lin_pred.GetUpperBound(0)) As Double, dmat(exog.GetUpperBound(0), exog.GetUpperBound(1)) As Double
        For i = 0 To lin_pred.GetUpperBound(0)
            If pbOffset And bUseOffset Then lin_pred(i, 0) += pOffsetLi(idx)(i)
            If IsBuiltInPower2GEE() Then
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(lin_pred(i, 0)) OrElse lin_pred(i, 0) <= 0.0 Then Throw New InvalidOperationException("Power(2) GEE derivative requires finite eta > 0.")
                idl(i) = 1.0 / (2.0 * Math.Sqrt(lin_pred(i, 0)))
            Else
                idl(i) = pLink.inverseDeriv(lin_pred(i, 0))
            End If
        Next

        For i = 0 To exog.GetUpperBound(0)
            For j = 0 To exog.GetUpperBound(1)
                dmat(i, j) = exog(i, j) * idl(i)
            Next
        Next

        Return dmat
    End Function

    ''' <summary>
    ''' Updates the cached per-cluster mean vectors <c>μᵢ</c> and linear predictors <c>ηᵢ</c> for a given parameter vector <c>β</c>.
    ''' </summary>
    ''' <param name="mean_params">Current regression parameter vector (including intercept).</param>
    ''' <remarks>
    ''' For each cluster <c>i</c>:
    ''' <c>ηᵢ = Xᵢ β (+ offsetᵢ)</c>, then <c>μᵢ = g⁻¹(ηᵢ)</c>.
    ''' These cached arrays are used by score, covariance, scale, QIC, and residual computations.
    ''' </remarks>
    Private Sub UpdateCachedMeans(mean_params() As Double)
        'pCachedMeans should always contain the most recent calculation of the group-wise mean vectors. This sub should be
        'called every time the regression parameters are changed, to keep the cached means up to date.
        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("proc started: gee.updateCachedMeans")

        Dim bFirstCall As Boolean = If(pCachedMeans.Count = 0, True, False)

        For i = 0 To pNoGroup - 1
            'Debug.Print(array2str(pExogLi(i)))
            Dim tmpExog(,) As Double = pExogLi(i)
            Dim lin_pred(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(tmpExog, mean_params)

            Dim expval(tmpExog.GetUpperBound(0)) As Double
            For j = 0 To tmpExog.GetUpperBound(0)
                If pbOffset Then lin_pred(j, 0) = lin_pred(j, 0) + pOffsetLi(i)(j)
                expval(j) = pLink.inverse(lin_pred(j, 0))
            Next

            If bFirstCall Then
                pCachedMeans.Add((expval, lin_pred))
            Else
                pCachedMeans(i) = (expval, lin_pred)
            End If
        Next
    End Sub

    Private Function TryIndependentBreadInverse(independentDesign As Double(,)) As Double(,)
        If independentDesign Is Nothing OrElse independentDesign.GetLength(0) <> n OrElse independentDesign.GetLength(1) <> p OrElse n < p OrElse
           Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(independentDesign) Then Return Nothing
        Dim bmatInv(,) As Double = Nothing
            Try
                Dim svd = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.DecomposeSvd(independentDesign)
                Dim largest As Double = svd.SingularValues.Max()
                Const machineEpsilon As Double = 0.00000000000000022204460492503131
                Dim threshold As Double = machineEpsilon * Math.Max(n, p) * largest
                Dim fullRank As Boolean = largest > 0.0 AndAlso Not Double.IsInfinity(largest)
                For Each singular As Double In svd.SingularValues
                    If Double.IsNaN(singular) OrElse Double.IsInfinity(singular) OrElse singular <= threshold Then fullRank = False
                Next
                If fullRank Then
                    ' Existing Core left-inverse engine; full rank is certified above,
                    ' so no new rank-deficient pseudoinverse policy is introduced.
                    Dim leftInverse = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.ComputePseudoInverse(independentDesign, threshold)
                    Dim covariance = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(leftInverse, Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Transpose(leftInverse))
                    Dim finiteCovariance As Boolean = True
                    For Each entry As Double In covariance
                        If Double.IsNaN(entry) OrElse Double.IsInfinity(entry) Then finiteCovariance = False
                    Next
                    If finiteCovariance Then bmatInv = covariance
                End If
            Catch ex As ApplicationException
                ' Preserve the historical path after mathematical factorization failure.
                ' Cancellation and other unexpected failures continue to propagate.
            End Try
        Return bmatInv
    End Function

    Private Function IsBuiltInPower2GEE() As Boolean
        If pLink.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Power) OrElse DirectCast(pLink, Global.BESHStatNG.Core.regression.Power).pwr <> 2.0 Then Return False
        Dim familyType As Type = pFamily.GetType()
        Return familyType Is GetType(Global.BESHStatNG.Core.regression.Gaussian) OrElse familyType Is GetType(Global.BESHStatNG.Core.regression.Gamma) OrElse
               familyType Is GetType(Global.BESHStatNG.Core.regression.Poisson) OrElse familyType Is GetType(Global.BESHStatNG.Core.regression.NegativeBinomial)
    End Function

    Private Function CanUseIndependentQuasiFallback() As Boolean
        If IsBuiltInPower2GEE() Then Return True
        If pFamily.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Gamma) Then Return False
        If pLink.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Inverse) AndAlso pLink.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Log) Then Return False
        For i As Integer = 0 To n - 1
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(pData(i, 0)) OrElse pData(i, 0) < 0.0 Then Return False
        Next
        Return True
    End Function

    Private Function TrySetQuasiMeanCache(beta As Double(), Optional ByRef floorActive As Boolean = False) As Boolean
        floorActive = False
        If beta Is Nothing OrElse beta.Length <> p OrElse Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(beta) Then Return False
        Dim proposed As New List(Of (Double(), Double(,)))
        For g As Integer = 0 To pNoGroup - 1
            Dim exog As Double(,) = pExogLi(g)
            Dim eta(exog.GetLength(0) - 1, 0) As Double, means(exog.GetLength(0) - 1) As Double
            For i As Integer = 0 To exog.GetLength(0) - 1
                Dim value As Double = If(pbOffset, pOffsetLi(g)(i), 0.0)
                For j As Integer = 0 To p - 1 : value += exog(i, j) * beta(j) : Next
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(value) Then Return False
                If pHasNonUnitWeights AndAlso TypeOf pLink Is Global.BESHStatNG.Core.regression.Power AndAlso DirectCast(pLink, Global.BESHStatNG.Core.regression.Power).pwr <> 1.0 AndAlso value < 0.000000000001R Then floorActive = True : Return False
                If IsBuiltInPower2GEE() Then
                    If value <= 0.0 Then Return False
                    means(i) = Math.Sqrt(value)
                Else
                    If pLink.GetType() Is GetType(Global.BESHStatNG.Core.regression.Inverse) AndAlso value < 0.000000000001 Then Return False
                    means(i) = pLink.inverse(value)
                End If
                eta(i, 0) = value
                Dim identityLink As Boolean = pLink.GetType() Is GetType(Global.BESHStatNG.Core.regression.Identity) OrElse (pLink.GetType() Is GetType(Global.BESHStatNG.Core.regression.Power) AndAlso DirectCast(pLink, Global.BESHStatNG.Core.regression.Power).pwr = 1.0)
                Dim realGaussian As Boolean = pFamily.GetType() Is GetType(Global.BESHStatNG.Core.regression.Gaussian) AndAlso identityLink
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(means(i)) OrElse (Not realGaussian AndAlso means(i) <= 0.0) Then Return False
                If pFamily.GetType() Is GetType(Global.BESHStatNG.Core.regression.Binomial) AndAlso means(i) >= 1.0 Then Return False
                Dim variance As Double = pFamily.Variance(means(i))
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(variance) OrElse variance < 0.0 Then Return False
                If variance < 0.000000000001 Then floorActive = True : Return False
            Next
            proposed.Add((means, eta))
        Next
        pCachedMeans = proposed
        Return True
    End Function

    Private Function WeightedDerivativeBranchUnavailable(beta() As Double) As Boolean
        If Not pHasNonUnitWeights OrElse Not TypeOf pLink Is Global.BESHStatNG.Core.regression.Power OrElse DirectCast(pLink, Global.BESHStatNG.Core.regression.Power).pwr = 1.0 Then Return False
        For group As Integer = 0 To pNoGroup - 1
            For row As Integer = 0 To pExogLi(group).GetLength(0) - 1
                Dim eta As Double = If(pbOffset, pOffsetLi(group)(row), 0.0)
                For column As Integer = 0 To p - 1 : eta += pExogLi(group)(row, column) * beta(column) : Next
                If eta < 0.000000000001R Then Return True
            Next
        Next
        Return False
    End Function

    Private Shared Function QuasiScoreMeasure(score As Double(), bound As Double(), ByRef squared As Double) As Double
        Dim maximum As Double = 0.0 : squared = 0.0
        For j As Integer = 0 To score.Length - 1
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(score(j)) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(bound(j)) Then Return Double.PositiveInfinity
            Dim value As Double = If(bound(j) > 0.0, Math.Abs(score(j)) / bound(j), If(score(j) = 0.0, 0.0, Double.PositiveInfinity))
            maximum = Math.Max(maximum, value) : squared += value * value
        Next
        Return maximum
    End Function

    Private Function IndependenceQuasiObjective() As Double
        Dim value As Double = 0.0
        For g As Integer = 0 To pNoGroup - 1
            For i As Integer = 0 To pEndogLi(g).Length - 1
                value -= 2.0 * If(pHasNonUnitWeights, NumericalWeight(g, i), 1.0) * pFamily.geeQuasiLike(pEndogLi(g)(i), pCachedMeans(g).Item1(i))
            Next
        Next
        Return value
    End Function

    Private Function AcceptQuasiMeanStep(accepted As Double(), direction As Double(), working As Global.BESHStatNG.Core.regression.GEEcovStruct,
                                         ByRef acceptedScore As Double) As Double()
        Dim activeFloor As Boolean = False
        If Not TrySetQuasiMeanCache(accepted, activeFloor) Then
            If activeFloor Then Throw MeanStepFailure("GEE numerical certification is unavailable in the retained 1e-12 variance-floor region; this is not mathematical domain infeasibility.")
            Throw MeanStepFailure("GEE quasi step requires a finite in-domain accepted mean.")
        End If
        Dim publishCandidate As Boolean = False
        Try
        Dim unused() As Double = Nothing, score() As Double = Nothing, bound(p - 1) As Double, bread(,) As Double = Nothing
        updateMeanParams(unused, score, bound, bread, working, True)
        Dim oldMerit As Double = 0.0, oldScore As Double = QuasiScoreMeasure(score, bound, oldMerit)
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(oldScore) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(oldMerit) Then Throw MeanStepFailure("GEE quasi mean score is not finite at the accepted point.")
        Dim independence As Boolean = working.GetType() Is GetType(Global.BESHStatNG.Core.regression.Independence)
        Dim oldObjective As Double = If(independence, IndependenceQuasiObjective(), 0.0)
        Const machineEpsilon As Double = 0.00000000000000022204460492503131
        Dim budget As Double = 32.0 * machineEpsilon * n * Math.Max(1.0, Math.Abs(oldObjective))
        Dim fraction As Double = 1.0
        For attempt As Integer = 0 To 100
            CoreServices.Regression.ThrowIfCancellationRequested("GEE quasi line search cancelled.")
            Dim candidate(p - 1) As Double
            For j As Integer = 0 To p - 1 : candidate(j) = accepted(j) + fraction * direction(j) : Next
            If TrySetQuasiMeanCache(candidate) Then
                updateMeanParams(unused, score, bound, bread, working, True)
                Dim merit As Double = 0.0, measure As Double = QuasiScoreMeasure(score, bound, merit)
                Dim good As Boolean = Global.BESHStatNG.Core.AppInfrastructure.IsFinite(measure)
                If independence Then
                    Dim objective As Double = IndependenceQuasiObjective()
                    good = good AndAlso Global.BESHStatNG.Core.AppInfrastructure.IsFinite(objective) AndAlso Global.BESHStatNG.Core.AppInfrastructure.IsFinite(oldObjective) AndAlso objective <= oldObjective + budget
                Else
                    ' A correlated GEE generally has no scalar GLM likelihood merit.
                    ' Hold association fixed, recompute D and working variance, and
                    ' require decrease in the actual estimating-equation residual.
                    good = good AndAlso (merit < oldMerit OrElse measure <= pEps)
                End If
                If good Then acceptedScore = measure : publishCandidate = True : Return candidate
            End If
            fraction *= 0.5
        Next
        TrySetQuasiMeanCache(accepted)
        Throw MeanStepFailure("GEE quasi mean step did not establish a finite above-floor working point and decreasing merit within bounded backtracking; convergence is unavailable. This is not a proof of mathematical infeasibility.")
        Finally
            If Not publishCandidate Then TrySetQuasiMeanCache(accepted)
        End Try
    End Function

    Private Function TryIndependentScorePoint(beta() As Double, ByRef residual() As Double, ByRef measure As Double,
                                               ByRef evaluations As Long, evaluationBudget As Long) As Boolean
        If evaluations >= evaluationBudget Then Return False
        evaluations += 1
        CoreServices.Regression.ThrowIfCancellationRequested("Weighted GEE independence reference cancelled.")
        If Not TrySetQuasiMeanCache(beta) Then Return False
        Dim unused() As Double = Nothing, score() As Double = Nothing, bound(p - 1) As Double
        updateMeanParams(unused, score, bound, working:=New Global.BESHStatNG.Core.regression.Independence(), scoreOnly:=True)
        Dim square As Double = 0.0
        measure = QuasiScoreMeasure(score, bound, square)
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(measure) Then Return False
        ReDim residual(p - 1)
        For j As Integer = 0 To p - 1
            residual(j) = If(bound(j) > 0.0, score(j) / bound(j), If(score(j) = 0.0, 0.0, Double.NaN))
        Next
        Return Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(residual)
    End Function

    Private Function IndependentScoreJacobian(beta() As Double, residual() As Double, scales() As Double,
                                               ByRef evaluations As Long, evaluationBudget As Long) As Double(,)
        Const initialDifference As Double = 0.000006055454452393343R
        Dim jacobian(p - 1, p - 1) As Double
        Try
            For column As Integer = 0 To p - 1
                Dim fraction As Double = initialDifference, found As Boolean = False
                Dim oneSided() As Double = Nothing, oneSidedFraction As Double = 0.0, oneSidedSign As Double = 1.0
                For halving As Integer = 0 To 20
                    Dim plus() As Double = DirectCast(beta.Clone(), Double()), minus() As Double = DirectCast(beta.Clone(), Double())
                    plus(column) += fraction * scales(column) : minus(column) -= fraction * scales(column)
                    Dim positive() As Double = Nothing, negative() As Double = Nothing, ignored As Double = 0.0
                    Dim validPlus As Boolean = TryIndependentScorePoint(plus, positive, ignored, evaluations, evaluationBudget)
                    Dim validMinus As Boolean = TryIndependentScorePoint(minus, negative, ignored, evaluations, evaluationBudget)
                    If validPlus AndAlso validMinus Then
                        For row As Integer = 0 To p - 1 : jacobian(row, column) = (positive(row) - negative(row)) / (2.0 * fraction) : Next
                        found = True : Exit For
                    End If
                    If oneSided Is Nothing AndAlso (validPlus OrElse validMinus) Then
                        oneSided = If(validPlus, positive, negative) : oneSidedFraction = fraction : oneSidedSign = If(validPlus, 1.0, -1.0)
                    End If
                    fraction *= 0.5
                Next
                If Not found AndAlso oneSided IsNot Nothing Then
                    For row As Integer = 0 To p - 1 : jacobian(row, column) = oneSidedSign * (oneSided(row) - residual(row)) / oneSidedFraction : Next
                    found = True
                    AddDiagnostic("A weighted Independence reference Jacobian column used a feasible one-sided difference after bounded two-sided domain checks.")
                End If
                If Not found Then Throw New WeightedNumericalException("Weighted Independence reference Jacobian is unavailable within bounded domain checks.")
            Next
            Return jacobian
        Finally
            TrySetQuasiMeanCache(beta)
        End Try
    End Function

    Private Function PublishIndependentReference(beta() As Double) As Double()
        Dim design(n - 1, p - 1) As Double, row As Integer = 0
        For g As Integer = 0 To pNoGroup - 1
            Dim dmat As Double(,) = MeanDeriv(pExogLi(g), pCachedMeans(g).Item2, g, False)
            For i As Integer = 0 To dmat.GetLength(0) - 1
                Dim sdev As Double = SafeStDevFromMu(pCachedMeans(g).Item1(i))
                For j As Integer = 0 To p - 1 : design(row, j) = Math.Sqrt(If(pHasNonUnitWeights, NumericalWeight(g, i), 1.0)) * dmat(i, j) / sdev : Next
                row += 1
            Next
        Next
        Dim inverse As Double(,) = TryIndependentBreadInverse(design)
        If inverse Is Nothing Then Throw New InvalidOperationException("GEE independence reference information is not finite full rank; QIC is unavailable.")
        pIndependenceNaiveVarCovar = inverse 'Unscaled B_ind^-1, never Pearson/scaling-factor covariance.
        Return beta
    End Function

    Private Function RefineIndependentScoreReference(latest() As Double, original() As Double, used As Integer, totalBudget As Long) As Double()
        Dim evaluations As Long = 0L, evaluationBudget As Long = If(totalBudget > Long.MaxValue \ 64L \ (CLng(p) + 1L), Long.MaxValue, 64L * (CLng(p) + 1L) * totalBudget)
        Dim seeds As New List(Of Double()) From {DirectCast(latest.Clone(), Double()), DirectCast(original.Clone(), Double())}
        Dim reason As String = "reference shared iteration budget exhausted"
        Try
            For seedIndex As Integer = 0 To seeds.Count - 1
                If used >= totalBudget OrElse evaluations >= evaluationBudget Then Exit For
                If seedIndex > 0 AndAlso seeds(0).SequenceEqual(seeds(seedIndex)) Then Continue For
                Dim beta() As Double = DirectCast(seeds(seedIndex).Clone(), Double()), seedSteps As Integer = 0
                reason = "reference seed iteration budget exhausted"
                For attempt As Integer = 0 To 127
                    If used >= totalBudget Then reason = "reference shared iteration budget exhausted" : Exit For
                    If evaluations >= evaluationBudget Then reason = "reference point-evaluation budget exhausted" : Exit For
                    used += 1 : seedSteps += 1
                    Dim residual() As Double = Nothing, measure As Double = 0.0
                    If Not TryIndependentScorePoint(beta, residual, measure, evaluations, evaluationBudget) Then reason = "reference seed does not establish a finite feasible score" : Exit For
                    Try
                        Dim scales(p - 1) As Double
                        For j As Integer = 0 To p - 1 : scales(j) = Math.Max(1.0, Math.Abs(beta(j))) : Next
                        Dim jacobian(,) As Double = IndependentScoreJacobian(beta, residual, scales, evaluations, evaluationBudget)
                        Dim correction() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(InvertWeightedSystem(jacobian, True), residual), 0)
                        Dim correctionNorm As Double = 0.0
                        For j As Integer = 0 To p - 1 : correction(j) = -correction(j) : correctionNorm = Math.Max(correctionNorm, Math.Abs(correction(j))) : Next
                        If measure <= pEps AndAlso correctionNorm <= pEps Then
                            latest = DirectCast(beta.Clone(), Double())
                            AddDiagnostic("Weighted Independence reference: strict score-Newton fallback seed " & seedIndex.ToString(System.Globalization.CultureInfo.InvariantCulture) & "; current score/correction certificate; attempted steps: " & used.ToString(System.Globalization.CultureInfo.InvariantCulture) & ".")
                            Return PublishIndependentReference(beta)
                        End If
                        Dim merit As Double = residual.Sum(Function(value) value * value), fraction As Double = 1.0, accepted As Boolean = False
                        For line As Integer = 0 To 31
                            Dim candidate() As Double = DirectCast(beta.Clone(), Double())
                            For j As Integer = 0 To p - 1 : candidate(j) += fraction * correction(j) * scales(j) : Next
                            Dim trial() As Double = Nothing, trialMeasure As Double = 0.0
                            If TryIndependentScorePoint(candidate, trial, trialMeasure, evaluations, evaluationBudget) AndAlso trial.Sum(Function(value) value * value) <= (1.0 - 0.0001 * fraction) * merit Then
                                beta = candidate : latest = DirectCast(beta.Clone(), Double()) : accepted = True : Exit For
                            End If
                            fraction *= 0.5
                        Next
                        If Not accepted Then reason = "bounded reference score-Newton line search did not establish an accepted step" : Exit For
                    Catch failure As WeightedNumericalException
                        reason = failure.Message : Exit For
                    Finally
                        TrySetQuasiMeanCache(latest)
                    End Try
                Next
                AddDiagnostic("Weighted Independence reference fallback seed " & seedIndex.ToString(System.Globalization.CultureInfo.InvariantCulture) & "; stop: " & reason & "; seed attempted steps: " & seedSteps.ToString(System.Globalization.CultureInfo.InvariantCulture) & ".")
            Next
            AddDiagnostic("Weighted Independence reference unavailable: " & reason & "; attempted steps: " & used.ToString(System.Globalization.CultureInfo.InvariantCulture) & "; point evaluations: " & evaluations.ToString(System.Globalization.CultureInfo.InvariantCulture) & "/" & evaluationBudget.ToString(System.Globalization.CultureInfo.InvariantCulture) & ".")
            If pFamily.GetType() Is GetType(Global.BESHStatNG.Core.regression.Binomial) AndAlso pLink.GetType() Is GetType(Global.BESHStatNG.Core.regression.Identity) Then
                Throw New InvalidOperationException("Weighted GEE automatic initialization did not establish an interior stationary Independence reference within the existing numerical controls. Such a reference may not exist, for example at a Binomial Identity boundary optimum; this does not establish correlated-model infeasibility. No fitted result is available. Weighted QIC/QICu are unavailable.")
            End If
            Throw New InvalidOperationException("GEE independence estimating equations did not establish a stationary reference within the existing iteration limit; QIC is unavailable.")
        Finally
            TrySetQuasiMeanCache(latest)
        End Try
    End Function

    Private Function SolveIndependentQuasiReference(supplied As Double(), auxiliary As Double()) As Double()
        Dim beta(p - 1) As Double
        If supplied IsNot Nothing Then
            beta = DirectCast(supplied.Clone(), Double())
            Dim activeFloor As Boolean = False
            If Not TrySetQuasiMeanCache(beta, activeFloor) Then
                If activeFloor Then Throw New InvalidOperationException("GEE numerical certification is unavailable in the retained 1e-12 variance-floor region for the supplied starting point; coefficients were not changed and mathematical domain infeasibility is not claimed.")
                Throw New ArgumentException("Supplied GEE starts do not define a finite differentiable working-mean point.", NameOf(supplied))
            End If
        ElseIf auxiliary IsNot Nothing AndAlso TrySetQuasiMeanCache(auxiliary) Then
            beta = DirectCast(auxiliary.Clone(), Double()) ' A candidate only; score and information are certified below.
        ElseIf pHasNonUnitWeights AndAlso pFamily.GetType() Is GetType(Global.BESHStatNG.Core.regression.Binomial) AndAlso pLink.GetType() Is GetType(Global.BESHStatNG.Core.regression.Identity) Then
            Dim totalWeight As Double = 0.0, responseMean As Double = 0.0, found As Boolean = False
            For group As Integer = 0 To pNoGroup - 1 : totalWeight += NumericalWeightSum(group) : Next
            For group As Integer = 0 To pNoGroup - 1
                For row As Integer = 0 To pEndogLi(group).Length - 1 : responseMean += (NumericalWeight(group, row) / totalWeight) * pEndogLi(group)(row) : Next
            Next
            For route As Integer = 0 To 2
                Dim reason As String = Nothing, candidate() As Double = TryWeightedResourceSeed(route, responseMean, reason)
                If candidate IsNot Nothing AndAlso TrySetQuasiMeanCache(candidate) Then
                    beta = candidate : found = True
                    AddDiagnostic("Weighted Binomial Identity uses validated family/link seed candidate " & route.ToString(System.Globalization.CultureInfo.InvariantCulture) & " after the auxiliary mean point was unavailable. The actual design/offset is retained; the unchanged Independence estimating equations must still establish their stationary certificate.")
                    Exit For
                End If
            Next
            If Not found Then Throw New InvalidOperationException("Weighted Binomial Identity initialization is unavailable after the declared finite family/link design candidates; no logarithmic mean substitution or mathematical infeasibility claim was made.")
        Else
            Dim meanMagnitude As Double = 0.0, minimumOffset As Double = 0.0, maximumOffset As Double = 0.0
            For i As Integer = 0 To n - 1 : meanMagnitude += Math.Abs(pData(i, 0)) / n : Next
            If meanMagnitude = 0.0 Then meanMagnitude = 1.0
            If pbOffset Then minimumOffset = pOffset.Min() : maximumOffset = pOffset.Max()
            If IsBuiltInPower2GEE() Then
                beta(0) = meanMagnitude * meanMagnitude - minimumOffset
            ElseIf pLink.GetType() Is GetType(Global.BESHStatNG.Core.regression.Inverse) Then
                beta(0) = 1.0 / meanMagnitude - minimumOffset
            Else
                beta(0) = Math.Log(meanMagnitude) - (minimumOffset / 2.0 + maximumOffset / 2.0)
            End If
            If Not pIncludeIntercept Then
                'Project the constant target linear predictor onto the real predictor-only
                'design. Never smuggle an intercept into a fallback or reference fit.
                Dim target As Double = beta(0), design(n - 1, p - 1) As Double, rhs(n - 1) As Double, row As Integer = 0
                For g As Integer = 0 To pNoGroup - 1
                    For i As Integer = 0 To pExogLi(g).GetLength(0) - 1
                        rhs(row) = target
                        For j As Integer = 0 To p - 1 : design(row, j) = pExogLi(g)(i, j) : Next
                        row += 1
                    Next
                Next
                Dim projection As Double(,) = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.ComputePseudoInverse(design)
                beta = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(projection, rhs), 0)
            End If
            Dim initialFloorActive As Boolean = False
            If Not TrySetQuasiMeanCache(beta, initialFloorActive) Then
                If initialFloorActive Then Throw New InvalidOperationException("GEE independence-reference numerical certification is unavailable in the retained 1e-12 variance-floor region; mathematical domain infeasibility is not claimed.")
                Throw New InvalidOperationException("GEE could not establish a numerically certified finite independence working-mean initialization.")
            End If
        End If
        Dim independent As New Global.BESHStatNG.Core.regression.Independence(), consecutive As Integer = 0
        Dim original() As Double = DirectCast(beta.Clone(), Double()), used As Integer = 0
        Dim maximum As Integer = IndependenceReferenceMaximumIteration(), primaryMaximum As Integer = If(pHasNonUnitWeights, Math.Min(maximum, 127), maximum)
        For iteration As Integer = 0 To primaryMaximum
            CoreServices.Regression.ThrowIfCancellationRequested("GEE independence reference cancelled.")
            used += 1
            Dim direction() As Double = Nothing, score() As Double = Nothing, bound(p - 1) As Double, bread(,) As Double = Nothing
            Dim measure As Double = 0.0, previous As Double() = DirectCast(beta.Clone(), Double())
            Try
                updateMeanParams(direction, score, bound, bread, independent)
                beta = AcceptQuasiMeanStep(beta, direction, independent, measure)
            Catch failure As WeightedNumericalException When pHasNonUnitWeights
                AddDiagnostic("Weighted Independence reference primary numerical stop: " & failure.Message)
                Exit For
            End Try
            Dim change As Double = 0.0
            For j As Integer = 0 To p - 1
                Dim value As Double = Math.Abs(beta(j) - previous(j))
                If Math.Abs(beta(j)) > 0.08 Then value /= Math.Abs(beta(j))
                change = Math.Max(change, value)
            Next
            consecutive = If(change < pEps AndAlso measure <= pEps, consecutive + 1, 0)
            If consecutive >= 2 Then Return PublishIndependentReference(beta)
        Next
        If pHasNonUnitWeights Then
            AddDiagnostic("Weighted Independence reference primary did not establish a stationary certificate within its bounded allocation; fallback shares the remaining existing controls.")
            Return RefineIndependentScoreReference(beta, original, used, CLng(maximum) + 1L)
        End If
        Throw New InvalidOperationException("GEE independence estimating equations did not establish a stationary reference within the existing iteration limit; QIC is unavailable.")
    End Function

    Private Function StartIndependentQuasiFallback(auxiliary As GLM, supplied As Double()) As Double()
        Dim candidate() As Double = Nothing
        If auxiliary.results IsNot Nothing AndAlso auxiliary.results.Coeffs_est IsNot Nothing Then candidate = auxiliary.results.Coeffs_est
        ' Auxiliary coefficients are only a seed. No unconverged covariance is reused.
        Return SolveIndependentQuasiReference(supplied, candidate)
    End Function

    Private Function IndependenceReferenceMaximumIteration() As Integer
        If IsWeightedFullCorrelationRequest Then
            If pMaxiter > 255 Then AddDiagnostic("Weighted full-association auxiliary seed and independent-reference work are bounded to 256 attempts; lower requested iteration controls are retained. The main correlation work proxy is separate.")
            Return Math.Min(pMaxiter, 255)
        End If
        If pHasNonUnitWeights AndAlso pCovStruct.GetType() Is GetType(Global.BESHStatNG.Core.regression.Exchangable) Then
            If pMaxiter > 383 Then AddDiagnostic("Weighted Exchangeable auxiliary seed and independent-reference work are bounded to 384 attempts; lower requested iteration controls are retained.")
            Return Math.Min(pMaxiter, 383)
        End If
        Return pMaxiter
    End Function

    Private Function TryWeightedResourceSeed(route As Integer, weightedMean As Double, ByRef reason As String) As Double()
        If route = 2 Then Return New Double(p - 1) {}
        Dim design(n - 1, p - 1) As Double, target(n - 1) As Double, row As Integer = 0
        For group As Integer = 0 To pNoGroup - 1
            CoreServices.Regression.ThrowIfCancellationRequested("Weighted nondense reference initialization cancelled.")
            For local As Integer = 0 To pEndogLi(group).Length - 1
                Dim mean As Double = If(route = 0, pFamily.startingMu(pEndogLi(group)(local), weightedMean), pFamily.startingMu(weightedMean, weightedMean))
                Dim eta As Double = pLink.transform(mean)
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(eta) Then reason = "the declared family/link target is not finite" : Return Nothing
                Dim rootWeight As Double = Math.Sqrt(NumericalWeight(group, local))
                target(row) = (eta - If(pbOffset, pOffsetLi(group)(local), 0.0)) * rootWeight
                For column As Integer = 0 To p - 1 : design(row, column) = pExogLi(group)(local, column) * rootWeight : Next
                row += 1
            Next
        Next
        Try
            Dim projection(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.ComputePseudoInverse(design)
            Dim candidate() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(projection, target), 0)
            If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(candidate) Then reason = "the actual-design seed projection is nonfinite" : Return Nothing
            Return candidate
        Catch failure As ApplicationException
            reason = "the actual-design candidate projection did not establish its bounded numerical factorization" : Return Nothing
        End Try
    End Function

    Private Function GetNondenseWeightedStart() As Double()
        Dim total As Double = 0.0, weightedMean As Double = 0.0
        For group As Integer = 0 To pNoGroup - 1 : total += NumericalWeightSum(group) : Next
        For group As Integer = 0 To pNoGroup - 1
            For row As Integer = 0 To pEndogLi(group).Length - 1 : weightedMean += (NumericalWeight(group, row) / total) * pEndogLi(group)(row) : Next
        Next
        AddDiagnostic("Weighted default initialization bypasses the auxiliary GLM under the declared 32 MiB per-array budget for inherited n-by-n auxiliary temporaries. The existing nondense weighted Independence reference kernel must certify the elected start; ordinary GLM and unit requests are unchanged.")
        For route As Integer = 0 To 2
            Dim reason As String = Nothing, candidate() As Double = TryWeightedResourceSeed(route, weightedMean, reason)
            If candidate IsNot Nothing AndAlso TrySetQuasiMeanCache(candidate) Then
                AddDiagnostic("Weighted nondense Independence initialization uses declared candidate " & route.ToString(System.Globalization.CultureInfo.InvariantCulture) & " (rowwise family/link projection, constant family/link projection, then beta-zero offset-only in that order); this is a seed until the reference score/rank certificate succeeds.")
                Return SolveIndependentQuasiReference(Nothing, candidate)
            End If
            AddDiagnostic("Weighted nondense initialization candidate " & route.ToString(System.Globalization.CultureInfo.InvariantCulture) & " was not a certified finite differentiable seed: " & If(reason, "actual mean/domain/floor validation failed") & ".")
        Next
        Throw New InvalidOperationException("Weighted GEE could not establish a finite nondense Independence seed within its declared candidates; initialization is unavailable, not proved mathematically infeasible.")
    End Function

    ''' <summary>
    ''' Obtains default starting values from the actual-design independence equations.
    ''' </summary>
    ''' <returns>Initial coefficient vector suitable for starting the GEE iteration.</returns>
    ''' <remarks>
    ''' Small default requests obtain a GLM seed using the actual family/link,
    ''' design and offset. A nonunit request whose inherited auxiliary dense
    ''' temporary would exceed 32 MiB instead obtains an actual-design projection
    ''' of declared family/link starting means and certifies the same independent
    ''' estimating equations with the existing nondense kernel. Valid supplied
    ''' nonunit starts bypass this unused reference stage. When an exact
    ''' nonunit Binomial Identity auxiliary point is unavailable, the declared
    ''' actual-family/link design candidates precede the same unchanged
    ''' Independence reference solver. A valid candidate does not certify
    ''' that reference or a completed fit. Only the retained
    ''' unweighted criteria use the independence inverse; weighted QIC/QICu
    ''' remain explicitly unavailable.
    ''' A named Power(2) or Gamma inverse/log auxiliary failure instead triggers a separately
    ''' stationary independent quasi-equation solve; an unconverged GLM covariance is never reused,
    ''' and returns the certified independence coefficient estimates as the initial <c>β</c>.
    ''' </remarks>
    Private Function GetStartParams(Optional suppliedStarts() As Double = Nothing) As Double()
        'estimate starting parameters using the GLM fit

        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("proc started: gee.getStartParams")
        If pHasNonUnitWeights AndAlso CLng(n) * n > 4194304L Then Return GetNondenseWeightedStart()

        If Not pIncludeIntercept AndAlso n <= pData.GetLength(1) Then
            'The ordinary GLM guard uses the raw y+predictor width. This new
            'predictor-only request has n>p and must not inherit that extra column.
            'Build a candidate in the actual design and certify the independent root.
            Dim design(n - 1, p - 1) As Double, target(n - 1) As Double, row As Integer = 0
            Dim weightedMean As Double = 0.0, total As Double = 0.0
            For group As Integer = 0 To pNoGroup - 1
                For i As Integer = 0 To pEndogLi(group).Length - 1
                    Dim weight As Double = If(pHasNonUnitWeights, NumericalWeight(group, i), 1.0)
                    weightedMean += weight * pEndogLi(group)(i) : total += weight
                Next
            Next
            weightedMean /= total
            If pFamily.GetType() Is GetType(Global.BESHStatNG.Core.regression.Binomial) Then weightedMean = Math.Max(0.0001, Math.Min(0.9999, weightedMean))
            If pFamily.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Gaussian) OrElse pLink.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Identity) Then weightedMean = Math.Max(0.0001, weightedMean)
            Dim targetEta As Double = pLink.transform(weightedMean)
            For group As Integer = 0 To pNoGroup - 1
                For i As Integer = 0 To pEndogLi(group).Length - 1
                    target(row) = targetEta - pOffsetLi(group)(i)
                    For j As Integer = 0 To p - 1 : design(row, j) = pExogLi(group)(i, j) : Next
                    row += 1
                Next
            Next
            Dim leftInverse(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.ComputePseudoInverse(design)
            Dim candidate() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(leftInverse, target), 0)
            Return SolveIndependentQuasiReference(suppliedStarts, candidate)
        End If

        Dim glm As New GLM(pFamily, pLink)
        Try
        With glm
            If pbOffset Then
                .data(Me.pData, Me.pRowNums, Me.pOffset, If(pHasNonUnitWeights, Me.pWeights.Select(Function(value) value / pWeightNormalization).ToArray(), Nothing))
            Else
                .data(Me.pData, Me.pRowNums, Weights:=If(pHasNonUnitWeights, Me.pWeights.Select(Function(value) value / pWeightNormalization).ToArray(), Nothing))
            End If
            .bHosmerLemeshow = False
            .settingInputs(pAlpha, IndependenceReferenceMaximumIteration(), pEps)
            .setVarNames(Me.pVarNames)
            If suppliedStarts Is Nothing Then
                .Fit(If(pIncludeIntercept, 1, 0))
            Else
                .startParams = DirectCast(suppliedStarts.Clone(), Double())
                .Fit(If(pIncludeIntercept, 1, 0), True)
            End If
            If Not .Converged Then
                Throw New InvalidOperationException("GEE independence reference fit did not converge; QIC cannot be initialized.")
            End If
            Dim independenceCovariance(,) As Double = .VarCovar
            If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(independenceCovariance) Then
                Throw New InvalidOperationException("GEE independence reference covariance is non-finite; QIC cannot be initialized.")
            End If
            pIndependenceNaiveVarCovar = DirectCast(independenceCovariance.Clone(), Double(,))
        End With
        Catch ex As InvalidOperationException When CanUseIndependentQuasiFallback() OrElse pHasNonUnitWeights
            Return StartIndependentQuasiFallback(glm, suppliedStarts)
        Catch ex As ApplicationException When CanUseIndependentQuasiFallback() OrElse pHasNonUnitWeights
            Return StartIndependentQuasiFallback(glm, suppliedStarts)
        Catch ex As ArgumentException When CanUseIndependentQuasiFallback() OrElse pHasNonUnitWeights
            Return StartIndependentQuasiFallback(glm, suppliedStarts)
        End Try
        If pHasNonUnitWeights Then Return SolveIndependentQuasiReference(suppliedStarts, glm.results.Coeffs_est)
        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"start params: {Global.BESHStatNG.Core.regression.GEECoreFormatting.ArrayToString(glm.results.Coeffs_est)}")

        Return glm.results.Coeffs_est
    End Function

    ''' <summary>
    ''' Computes quasi-likelihood and Pan’s QIC / QICu information criteria for the fitted model.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' The class accumulates a quasi-likelihood-like quantity:
    ''' <c>QL = Σᵢ Σⱼ Q(yᵢⱼ, μᵢⱼ)</c> using <c>pFamily.geeQuasiLike</c>.
    ''' </para>
    ''' <para>
    ''' QICu (mean-structure comparison): <c>QICu = −2 QL + 2 p</c>.
    ''' </para>
    ''' <para>
    ''' QIC (mean + covariance comparison): <c>QIC = −2 QL + 2 trace(Ω_I⁻¹ V̂)</c>,
    ''' where <c>Ω_I</c> is the independence-model covariance (from the GLM start fit) and <c>V̂</c> is the robust covariance.
    ''' </para>
    ''' <para>
    ''' Your code computes <c>trace(Ω_I⁻¹ V̂)</c> by multiplying <c>inv(Ω_I)</c> with <c>V̂</c> and summing diagonal elements.
    ''' </para>
    ''' </remarks>
    Private Sub EstimateQIC()
        'Returns quasi-information criteria and quasi-likelihood values.
        'W. Pan (2001).  Akaike's information criterion in generalized estimating equations.  Biometrics (57) 1.
        Dim Trace As Double
        'A new QIC evaluation must not retain quasi-likelihood from a prior Fit.
        Me.pQL = 0.0
        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("proc started: gee.estimateQIC")

        For i = 0 To pNoGroup - 1
            Dim expval = pCachedMeans(i).Item1
            For j = 0 To expval.GetUpperBound(0)
                pQL += If(pHasNonUnitWeights, pWeightLi(i)(j), 1.0) * pFamily.geeQuasiLike(Convert.ToDouble(pEndogLi(i)(j)), expval(j))
            Next
        Next

        If pHasNonUnitWeights Then
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(pQL) Then
                pQL = Double.NaN
                AddDiagnostic("Weighted quasi-likelihood is unavailable because its original case-weight sum exceeds finite numerical representation; fitted coefficients and completed covariance remain available.")
            End If
            pQIC = Double.NaN : pQICu = Double.NaN
            AddDiagnostic("Weighted quasi-likelihood uses the admitted case weights when finite. Weighted QIC/QICu are unavailable: the weighted model-selection criterion and comparability law have not been independently established.")
            Return
        End If
        Dim NaiveInv(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(pIndependenceNaiveVarCovar)
        Dim tmp = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(NaiveInv, pCovRobust)

        For i = 0 To tmp.GetUpperBound(0)
            ' Q uses the unscaled variance function. Remove presentation-only covariance scaling.
            Trace += tmp(i, i) / pScalingFactor
        Next
        pQICu = -2.0 * pQL + 2.0 * Me.p
        pQIC = -2.0 * pQL + 2.0 * Trace
    End Sub

    ''' <summary>
    ''' Converts row-wise inputs into per-cluster arrays and builds time/correlation indexing helpers.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' This method:
    ''' </para>
    ''' <list type="bullet">
    ''' <item><description>Groups observations by cluster id (<c>pRepeats</c>).</description></item>
    ''' <item><description>Builds <c>pEndogLi</c> (yᵢ), <c>pExogLi</c> (Xᵢ with intercept), <c>pOffsetLi</c>, and <c>pTimeLi</c>.</description></item>
    ''' <item><description>Builds <c>pGroupIndices</c> to map cluster-local positions back to original row indices.</description></item>
    ''' <item><description>Constructs and sorts unique times, then assigns contiguous indices in <see cref="UniqueTimesDict"/>.</description></item>
    ''' </list>
    ''' <para>
    ''' The time dictionary is required by covariance structures that depend on a shared set of time points
    ''' (e.g., unstructured correlation, AR(1) with a common index mapping).
    ''' </para>
    ''' </remarks>
    Private Sub PreProcessData()
        pGroupIndices.Clear()
        pUniqueTimesDict.Clear()
        pEndogLi.Clear()
        pExogLi.Clear()
        pOffsetLi.Clear()
        pWeightLi.Clear()
        pTimeLi.Clear()

        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("proc started: Extracted Information:")
        Dim uniqueTimesColl = New Dictionary(Of Double, String)
        'data should be already sorted by repeats (clusetr/subject id) and within cluster order variable (time)
        Dim tmpGrp As Dictionary(Of Object, Integer) = Me.pRepeats.GroupBy(Function(x) x).
                                                                   ToDictionary(Function(g) g.Key,
                                                                                Function(g) g.Count())
        pNoGroup = tmpGrp.Count

        ReDim pGroupLabels(pNoGroup - 1), pClusterSize(pNoGroup - 1)

        Dim timeDim As Integer = 0
        Dim i As Integer = 0
        For Each grp In tmpGrp.Keys
            pGroupLabels(i) = grp.ToString()
            pClusterSize(i) = tmpGrp(grp)
            Dim indices(pClusterSize(i) - 1) As Integer, tmpEndog(pClusterSize(i) - 1) As Double, tmpExog(pClusterSize(i) - 1, Me.p - 1) As Double
            Dim tmpOffset(pClusterSize(i) - 1) As Double, tmpTime(pClusterSize(i) - 1) As Double, tmpWeight(pClusterSize(i) - 1) As Double

            Dim k As Integer = 0
            For j = 0 To n - 1
                If pGroupLabels(i) = pRepeats(j).ToString() Then
                    indices(k) = j
                    tmpEndog(k) = pData(j, 0) 'Response/Endog variable should always be in the first column
                    tmpOffset(k) = pOffset(j)
                    tmpWeight(k) = pWeights(j)
                    If Not pbMissingTime Then
                        tmpTime(k) = pTimeRaw(j)
                        If Not uniqueTimesColl.ContainsKey(Convert.ToDouble(pTimeRaw(j), System.Globalization.CultureInfo.CurrentCulture)) Then
                            uniqueTimesColl.Add(Convert.ToDouble(pTimeRaw(j), System.Globalization.CultureInfo.CurrentCulture), Convert.ToString(pTimeRaw(j), System.Globalization.CultureInfo.CurrentCulture))
                        End If
                    End If

                    For ii = 0 To p - 1
                        If pIncludeIntercept AndAlso ii = 0 Then
                            tmpExog(k, ii) = 1
                        Else
                            tmpExog(k, ii) = pData(j, ii + If(pIncludeIntercept, 0, 1))
                        End If
                    Next
                    k += 1
                End If
            Next j

            pGroupIndices.Add(pGroupLabels(i), indices)
            pEndogLi.Add(tmpEndog)
            pExogLi.Add(tmpExog)
            pOffsetLi.Add(tmpOffset)
            pWeightLi.Add(tmpWeight)
            If pbMissingTime Then
                For k = 0 To pClusterSize(i) - 1
                    tmpTime(k) = Convert.ToDouble(k)
                    Try
                        uniqueTimesColl.Add(Convert.ToDouble(k), Convert.ToString(k, System.Globalization.CultureInfo.CurrentCulture))
                    Catch
                    End Try
                Next
            End If
            pTimeLi.Add(tmpTime)

            If timeDim < pClusterSize(i) Then timeDim = pClusterSize(i)
            i += 1
        Next

        ' set the covariance matrix dimensions (needed for the unstructureded or AR1 covariance structure types)
        ' the call will be ignored iternaly for other covariance structures
        Dim UniqueTimes() As Double = uniqueTimesColl.Keys.ToArray()

        Array.Sort(UniqueTimes)
        For i = 0 To uniqueTimesColl.Count - 1
            pUniqueTimesDict.Add(UniqueTimes(i), i)
        Next

        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"pGroupLabels={Global.BESHStatNG.Core.regression.GEECoreFormatting.ArrayToString(pGroupLabels)}")
        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log($"# of unique times: {uniqueTimesColl.Count}; UniqueTimes={Global.BESHStatNG.Core.regression.GEECoreFormatting.ArrayToString(UniqueTimes)}")
    End Sub


    ''' <summary>
    ''' Computes common GLM-style residuals for a fitted GEE mean model (marginal residuals).
    ''' </summary>
    ''' <param name="tol">
    ''' Small positive number used to guard divisions by near-zero values (variance, derivatives, scale).
    ''' </param>
    ''' <param name="useWeights">
    ''' If True and weights exist, residuals are multiplied by sqrt(weight) where appropriate.
    ''' <b>Note:</b> this does not change the parameter fit itself; it affects only residual outputs.
    ''' </param>
    ''' <param name="scaleResiduals">
    ''' If True, also returns scaled variants (dividing Pearson/Deviance by sqrt(φ)).
    ''' </param>
    ''' <remarks>
    ''' <para>
    ''' Residual definitions for observation i:
    ''' </para>
    ''' <list type="bullet">
    ''' <item><description><b>Raw</b>: <c>r = y − μ</c></description></item>
    ''' <item><description><b>Pearson</b>: <c>r / sqrt(Var(μ))</c></description></item>
    ''' <item><description><b>Deviance</b>: <c>sign(r) * sqrt(D)</c>, where <c>D</c> is the family deviance contribution</description></item>
    ''' <item><description><b>Working</b>: <c>r / (dμ/dη)</c></description></item>
    ''' </list>
    ''' <para>
    ''' Scaled variants divide Pearson/Deviance residuals by <c>sqrt(φ)</c> where <c>φ</c> is obtained from <c>GetResidualScale()</c>.
    ''' The retained residual convention uses scale one when that scale is
    ''' below <c>1e-12</c>; this is distinct from the displayed Pearson scale.
    ''' </para>
    ''' </remarks>
    Private Sub ComputeResiduals(Optional tol As Double = 0.000000000001,
                                 Optional useWeights As Boolean = False,
                                 Optional scaleResiduals As Boolean = True)

        ' Ensure cached means correspond to the final fitted parameters (if available)
        If Me.results IsNot Nothing AndAlso Me.results.Coeffs_est IsNot Nothing Then Me.UpdateCachedMeans(Me.results.Coeffs_est)

        Dim Yresponse(Me.n - 1) As Double, Fitted(Me.n - 1) As Double, LinearPredictor(Me.n - 1) As Double
        ReDim pRawRes(Me.n - 1), pPearsonRes(Me.n - 1), pPearsonScaledRes(Me.n - 1)
        ReDim pDevianceRes(Me.n - 1), pDevianceScaledRes(Me.n - 1), pWorkingRes(Me.n - 1)

        Dim phi As Double = 1.0
        If scaleResiduals Then
            phi = GetResidualScale()
            If phi < tol Then phi = 1.0
        End If

        For g As Integer = 0 To pNoGroup - 1

            Dim mu() As Double = pCachedMeans(g).Item1
            Dim eta(,) As Double = pCachedMeans(g).Item2
            Dim y() As Double = pEndogLi(g)
            ' Original row indices for this cluster
            Dim idx() As Integer = pGroupIndices(pGroupLabels(g))

            For j As Integer = 0 To idx.Length - 1
                Dim row As Integer = idx(j)
                Dim yi As Double = y(j)
                Dim mui As Double = mu(j)
                Dim etai As Double = eta(j, 0)
                Dim wi As Double = 1.0
                If useWeights AndAlso pbWeights Then
                    wi = pWeights(row)
                    If wi < 0.0 Then wi = 0.0
                End If

                Dim ri As Double = yi - mui
                Dim vmu As Double = pFamily.Variance(mui)
                Dim dmu_deta As Double = pLink.inverseDeriv(etai)

                Yresponse(row) = yi
                Fitted(row) = mui
                LinearPredictor(row) = etai
                Me.pRawRes(row) = ri

                ' Pearson residual
                If vmu > tol Then
                    Dim pr As Double = ri / Math.Sqrt(vmu)
                    If useWeights Then pr *= Math.Sqrt(wi)
                    Me.pPearsonRes(row) = pr
                    Me.pPearsonScaledRes(row) = If(scaleResiduals, pr / Math.Sqrt(phi), pr)
                Else
                    Me.pPearsonRes(row) = Double.NaN
                    Me.pPearsonScaledRes(row) = Double.NaN
                End If

                ' Deviance residual: sign(y-mu)*sqrt(D_i)
                ' Family implements residDev_(y, mu) as the deviance contribution D_i.
                Dim Di As Double = WeightedGeeDevianceContribution(yi, mui)
                If Di >= 0 AndAlso Not Double.IsNaN(Di) Then
                    Dim dr As Double = Math.Sign(ri) * Math.Sqrt(Di)
                    If useWeights Then dr *= Math.Sqrt(wi)
                    Me.pDevianceRes(row) = dr
                    Me.pDevianceScaledRes(row) = If(scaleResiduals, dr / Math.Sqrt(phi), dr)
                Else
                    Me.pDevianceRes(row) = Double.NaN
                    Me.pDevianceScaledRes(row) = Double.NaN
                End If

                ' Working residual: (y - mu)/(dmu/deta)
                If Math.Abs(dmu_deta) > tol Then
                    Dim wr As Double = ri / dmu_deta
                    If useWeights Then wr *= Math.Sqrt(wi)
                    Me.pWorkingRes(row) = wr
                Else
                    Me.pWorkingRes(row) = Double.NaN
                End If

            Next
        Next
    End Sub

    Private Function WeightedGeeDevianceContribution(observed As Double, mean As Double) As Double
        'Use the authoritative family primitive ordinarily. The new weighted
        'Gamma/NB2 near-equality evaluations use cancellation-free forms of
        'the SAME deviances; ordinary GLM/NB2 and unit GEE stay unchanged.
        If pHasNonUnitWeights AndAlso pFamily.GetType() Is GetType(Global.BESHStatNG.Core.regression.Gamma) AndAlso observed > 0.0 AndAlso mean > 0.0 Then
            Dim gammaRelative As Double = (observed - mean) / mean
            If Global.BESHStatNG.Core.AppInfrastructure.IsFinite(gammaRelative) AndAlso Math.Abs(gammaRelative) <= 0.01 Then
                'D=2*(delta-log(1+delta)); 12 terms have absolute remainder
                '<=2*abs(delta)^14/[14*(1-abs(delta))] for abs(delta)<=.01.
                Dim gammaPower As Double = 1.0, gammaSum As Double = 0.0
                For k As Integer = 0 To 11
                    gammaSum += gammaPower / (k + 2.0) : gammaPower *= -gammaRelative
                Next
                Return 2.0 * gammaRelative * gammaRelative * gammaSum
            End If
        End If
        If Not pHasNonUnitWeights OrElse pFamily.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.NegativeBinomial) OrElse mean <= 0.0 OrElse observed < 0.0 Then Return pFamily.residDev_(observed, mean)
        Dim alpha As Double = pFamily.pdAlpha, relative As Double = (observed - mean) / mean
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(alpha) OrElse alpha <= 0.0 OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(relative) OrElse Math.Abs(relative) > 0.01 Then Return pFamily.residDev_(observed, mean)
        Dim denominator As Double = 1.0 + alpha * mean, theta As Double = alpha * mean / denominator
        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(denominator) Then Return pFamily.residDev_(observed, mean)
        'D = 2 ∫mean^y (y-t)/V(t) dt. For NB2, expand
        '1/[(1+u)(1+theta*u)]. The retained 12 terms have relative
        'remainder < 2e-25 for |relative|<=.01 and 0<=theta<1.
        Dim power As Double = relative * relative, thetaPower As Double = 1.0, geometric As Double = 1.0, sum As Double = 0.0
        For k As Integer = 0 To 11
            sum += geometric * power / ((k + 1.0) * (k + 2.0))
            power *= -relative : thetaPower *= theta : geometric += thetaPower
        Next
        Return (2.0 * mean / denominator) * sum
    End Function

    ''' <summary>
    ''' Returns the scale parameter <c>φ</c> to use for scaled residuals, matching <see cref="EstimateScale"/> conventions.
    ''' </summary>
    ''' <returns>
    ''' <c>1</c> for certain families when <c>pScaleType = 0</c>; otherwise <c>pScale</c> if already computed,
    ''' else recomputes via <see cref="EstimateScale"/>.
    ''' </returns>
    Private Function GetResidualScale() As Double
        ' Match EstimateScale(): for Binomial/Poisson/NegBin with pScaleType=0 => phi = 1
        If pScaleType = 0 AndAlso (TypeOf pFamily Is Global.BESHStatNG.Core.regression.Binomial OrElse
                                   TypeOf pFamily Is Global.BESHStatNG.Core.regression.Poisson OrElse
                                   TypeOf pFamily Is Global.BESHStatNG.Core.regression.NegativeBinomial) Then
            Return 1.0
        End If

        ' Otherwise use current pScale if set; else estimate it
        If pScale > 0 Then Return pScale
        Return EstimateScale(True)
    End Function

End Class
