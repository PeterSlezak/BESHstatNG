Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.Matrix

Namespace regression


    '==========================================================
    '  GENERAL LINEAR MODEL (Gaussian/Identity) - WLS/OLS
    '==========================================================
    ''' <summary>
    ''' Specifies the sum-of-squares convention used for term-wise ANOVA tables.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' This enumeration controls how the contribution of each <em>term</em> (a group of one or more design-matrix columns)
    ''' is tested in the presence of other terms.
    ''' </para>
    ''' <list type="bullet">
    '''   <item>
    '''     <description>
    '''       <see cref="TermSumOfSquaresType.TypeI"/>: sequential (a.k.a. "Type I") sums of squares. Each term is added
    '''       in the provided order and tested by the reduction in residual sum of squares (RSS/SSE) relative to the previous model.
    '''     </description>
    '''   </item>
    '''   <item>
    '''     <description>
    '''       <see cref="TermSumOfSquaresType.TypeIII"/>: partial (a.k.a. "Type III") sums of squares. Each term is tested
    '''       by comparing the full model to a reduced model with that term's columns removed.
    '''     </description>
    '''   </item>
    ''' </list>
    ''' <para>
    ''' The definition of a "term" is provided by <c>customTermGroups</c> in <see cref="LinearModel.Fit"/>; 
    ''' for example, a multi-level factor or  an interaction may span multiple columns.
    ''' </para>
    ''' </remarks>

    Public Enum TermSumOfSquaresType
        TypeI = 1
        TypeIII = 3
    End Enum

    ''' <summary>
    ''' Fits a (weighted) Gaussian linear regression model using ordinary/weighted least squares (OLS/WLS) and produces
    ''' commonly used diagnostics and tabular outputs.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' Model form (with optional intercept):
    ''' </para>
    ''' <para>
    ''' <c>y = X β + ε</c>,
    ''' where <c>y</c> is an <c>n×1</c> response vector, <c>X</c> is an <c>n×p</c> design matrix, <c>β</c> is a <c>p×1</c> coefficient vector,
    ''' and <c>ε</c> are errors.
    ''' </para>
    ''' <para>
    ''' Estimation is performed by minimizing the weighted sum of squared residuals
    ''' </para>
    ''' <para>
    ''' <c>SSE = Σ_i w_i (y_i − x_i' β)^2</c>,
    ''' </para>
    ''' <para>
    ''' which yields the normal-equation solution:
    ''' </para>
    ''' <para>
    ''' <c>β̂ = (X' W X)^{-1} X' W y</c>,
    ''' where <c>W</c> is diagonal with entries <c>w_i</c>.
    ''' </para>
    ''' <para>
    ''' Implementation details:
    ''' </para>
    ''' <list type="bullet">
    '''   <item><description>
    '''     Coefficients are estimated using <see cref="MatrixStatisticsCore.FitWeightedLeastSquares"/>, which applies the
    '''     usual WLS transformation and solves the transformed OLS problem.
    '''   </description></item>
    '''   <item><description>
    '''     The (scaled) coefficient covariance is computed as <c>Var(β̂) = MSE · (X'WX)^{-1}</c> with
    '''     <c>MSE = SSE / (n − p)</c>. The matrix inverse is obtained via <see cref="MatrixDecompositionCore.InvertMatrix"/> ("CHOL").
    '''   </description></item>
    '''   <item><description>
    '''     T-based inference (p-values and confidence intervals) uses the Student t distribution functions in
    '''     <see cref="Distributions"/> (e.g., <see cref="Distributions.T_CDF"/> and <see cref="Distributions.T_Inv"/>).
    '''     Overall model F-tests use <see cref="Distributions.F_RT"/>.
    '''   </description></item>
    '''   <item><description>
    '''     Tabular outputs are returned as <see cref="ResultTable"/> instances for consistent printing/export within the project.
    '''   </description></item>
    ''' </list>
    ''' <para>
    ''' AIC/BIC: this implementation computes the Gaussian log-likelihood with the ML variance estimator
    ''' <c>σ̂² = SSE / n</c> and then uses:
    ''' </para>
    ''' <para>
    ''' <c>logLik = −(n/2) [ log(2πσ̂²) + 1 ]</c>,
    ''' <c>AIC = −2·logLik + 2p</c>,
    ''' <c>BIC = −2·logLik + log(n)·p</c>.
    ''' </para>
    ''' <para>
    ''' Some software (e.g., SAS PROC REG) reports <c>AIC* = n·log(SSE/n) + 2p</c>, which differs by the constant
    ''' <c>n·(log(2π)+1)</c>; model comparisons on the same data are unaffected by this constant offset.
    ''' For weighted fits, the likelihood is a Gaussian working likelihood using the weighted SSE; comparisons are most meaningful
    ''' when the same weights are used across the compared models.
    ''' </para>
    ''' </remarks>
    ''' <seealso cref="LMresult"/>
    ''' <seealso cref="LMresult.getModelDiagnasticTable_toPrint"/>
    ''' <seealso cref="LMresult.CoeffsT_toPrint"/>
    ''' <seealso cref="ResultTable"/>
    Partial Public Class LinearModel

        '' <summary>When <c>True</c>, computes residual diagnostics (leverage, standardized residuals, Cook's distance, jackknife/PRESS residuals).</summary>
        Public bComputeResiduals As Boolean = True

        ''' <summary>When <c>True</c>, computes and stores the coefficient covariance matrix <c>Var(β̂)</c>.</summary>
        Public bReturnCov As Boolean = True

        ''' <summary>Significance level used for coefficient confidence intervals and hypothesis tests (default 0.05).</summary>
        ''' <remarks>
        ''' Used for two-sided t-based confidence intervals: <c>β̂ ± t_{1−α/2, df}·SE</c>.
        ''' See <see cref="Distributions.T_Inv"/>.
        ''' </remarks>
        Public Alpha As Double = 0.05

        'Primary results container used across your project (GLM/LM/etc.)
        ''' <summary>
        ''' Holds the fitted model results (coefficients, standard errors, test statistics, and model summary metrics).
        ''' </summary>
        ''' <remarks>
        ''' The <see cref="LMresult"/> object is populated by <see cref="Fit"/> and is used to render coefficient and model diagnostic tables
        ''' via <see cref="LMresult.CoeffsT_toPrint"/> and <see cref="LMresult.getModelDiagnasticTable_toPrint"/>.
        ''' </remarks>
        Public results As LMresult

        'Tabular outputs (ResultTable)
        Private pAnovaOverall As ResultTable
        Private pAnovaTypeI As ResultTable
        Private pAnovaTypeIII As ResultTable
        Private pVIF As ResultTable

        'Raw vectors/matrices (kept for downstream usage)
        Private pFitted() As Double
        Private pResiduals() As Double
        Private pLeverage() As Double
        Private pStdResidual() As Double
        Private pJackknifeResidual() As Double
        Private pCooksD() As Double
        Private pCovariance(,) As Double
        Private covarianceFactor As LinearModelQr
        Private weightedDesign As LinearModelWeightedDesign
        Private normalizedResidualSum As LinearModelNumber
        Private normalizedMse As LinearModelNumber
        Private fittedCoefficients() As LinearModelNumber
        Private polynomialColumns As LinearModelPolynomialColumn() = Array.Empty(Of LinearModelPolynomialColumn)()


        'Model scalars
        Private pSSE As Double
        Private pSST As Double
        Private pSSR As Double
        Private pMSE As Double
        Private pRMSE As Double
        Private pRSquared As Double
        Private pAdjRSquared As Double
        Private pLogLik As Double
        Private pAIC As Double
        Private pBIC As Double
        Private pDFModel As Integer
        Private pDFResid As Integer
        Private pDFTotal As Integer
        Private pIncludeIntercept As Boolean

        'Input storage
        Private pData(,) As Double
        Private pVarNames() As String
        Private pWeights() As Double
        Private pRowNums() As Integer

        'Working arrays
        Private n As Integer
        Private p As Integer
        Private y() As Double
        Private X(,) As Double
        Private w() As Double

        'Key = term name, Value = X-column indices (0..p-1) after intercept handling
        Private termGroups As Dictionary(Of String, Integer())

        'Footnotes for categorical coding / reference levels
        Private pPredictorCodingFootnotes As New List(Of String)

        '==========================
        ' Input
        '==========================
        ''' <summary>
        ''' Loads the response and predictor data (and optional weights/labels) into the model object.
        ''' </summary>
        ''' <param name="dataMatrix">
        ''' A rectangular <c>n×(k+1)</c> matrix where column 0 is the response <c>y</c> and columns 1..k are predictors.
        ''' Interaction terms must be computed by the caller and included as additional predictor columns.
        ''' </param>
        ''' <param name="varNames">
        ''' Optional column names for <paramref name="dataMatrix"/>. When provided, this array must have the same length as the
        ''' number of columns in <paramref name="dataMatrix"/> and must include the response name at index 0.
        ''' The response name is discarded internally; only predictor names (columns 1..k) are stored.
        ''' </param>
        ''' <param name="RowNums">
        ''' Optional row identifiers (length <c>n</c>). When omitted, row indices 0..n-1 are used.
        ''' These are surfaced in diagnostic tables to help map results back to the original dataset.
        ''' </param>
        ''' <param name="weights">
        ''' Optional WLS weights (length <c>n</c>). If omitted, all weights are 1 (OLS).
        ''' Weights must be finite and strictly positive. The fitted coefficients minimize
        ''' <c>Σ w_i (y_i − x_i'β)^2</c>.
        ''' </param>
        ''' <remarks>
        ''' <para>
        ''' This method stores the provided inputs; estimation is performed by <see cref="Fit"/>.
        ''' </para>
        ''' <seealso cref="Fit"/>
        ''' <seealso cref="MatrixArithmeticCore.ConstantVector(Integer, Double)"/>
        ''' </remarks>
        Public Sub Data(dataMatrix(,) As Double,
                    Optional varNames() As String = Nothing,
                    Optional RowNums() As Integer = Nothing,
                    Optional weights() As Double = Nothing)
            Data(dataMatrix, varNames, RowNums, weights, Nothing)
        End Sub

        Public Sub Data(dataMatrix(,) As Double, varNames() As String, rowNums() As Integer, weights() As Double,
                        authoredPowers As IEnumerable(Of LinearModelPolynomialColumn))
            results = Nothing
            robustDiagnostic = Nothing
            pCovariance = Nothing
            covarianceFactor = Nothing
            pFitted = Nothing
            pResiduals = Nothing
            fitStatistics = Nothing
            polynomialColumns = If(authoredPowers, Enumerable.Empty(Of LinearModelPolynomialColumn)()).ToArray()
            If dataMatrix Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(dataMatrix)))
            Me.pData = dataMatrix

            Me.n = pData.GetLength(0)
            If n <= 1 Then CoreServices.Errors.LogAndThrow(New ArgumentException("Data matrix must have at least 2 rows."))

            '--- varNames incoming includes Y at index 0; store predictors only (drop index 0) ---
            If varNames IsNot Nothing Then
                Dim expectedCols As Integer = pData.GetLength(1)
                If varNames.Length <> expectedCols Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("varNames length must match number of columns in dataMatrix (including Y at index 0)."))
                End If

                Dim pPredictors As Integer = expectedCols - 1
                If pPredictors = 0 Then 'Intercept-only model: no predictor names
                    Me.pVarNames = New String() {}
                Else
                    ReDim Me.pVarNames(pPredictors - 1)
                    Array.Copy(varNames, 1, Me.pVarNames, 0, pPredictors) 'skip Y name
                End If

            Else
                Me.pVarNames = Nothing
            End If

            If RowNums Is Nothing Then
                ReDim pRowNums(n - 1)
                For i As Integer = 0 To n - 1
                    pRowNums(i) = i
                Next
            Else
                If RowNums.Length <> n Then CoreServices.Errors.LogAndThrow(New ArgumentException("RowNums length must match #rows."))
                Me.pRowNums = CType(RowNums.Clone(), Integer())
            End If

            If weights Is Nothing Then
                ' IdentityVect expects last index, so n-1 gives length n
                Me.pWeights = MatrixArithmeticCore.ConstantVector(n - 1, 1.0R)
            Else
                If weights.Length <> n Then CoreServices.Errors.LogAndThrow(New ArgumentException("weights length must match #rows."))
                Me.pWeights = CType(weights.Clone(), Double())
            End If
        End Sub

        ''' <summary>
        ''' Stores explanatory footnotes about predictor coding, e.g. which predictors
        ''' were treated as categorical and which reference levels were used.
        ''' </summary>
        Public Sub SetPredictorCodingFootnotes(notes As IEnumerable(Of String))
            pPredictorCodingFootnotes.Clear()

            If notes Is Nothing Then Exit Sub

            Dim seen As New HashSet(Of String)(StringComparer.Ordinal)
            For Each note As String In notes
                Dim s As String = If(note, String.Empty).Trim()
                If s = String.Empty Then Continue For
                If seen.Add(s) Then pPredictorCodingFootnotes.Add(s)
            Next
        End Sub

        ''' <summary>
        ''' Appends stored predictor-coding footnotes to a result table.
        ''' </summary>
        Private Sub AddPredictorCodingFootnotes(t As ResultTable)
            If t Is Nothing Then Exit Sub
            If pPredictorCodingFootnotes Is Nothing OrElse pPredictorCodingFootnotes.Count = 0 Then Exit Sub

            For Each note As String In pPredictorCodingFootnotes
                t.AddFootnote(note)
            Next
        End Sub

        '==========================
        ' Read-only accessors
        '==========================
        ''' <summary>Gets the fitted values ŷ for each observation after <see cref="Fit"/>.</summary>
        ''' <remarks>Computed as <c>ŷ = X β̂</c>.</remarks>
        Public ReadOnly Property Fitted() As Double()
            Get
                Return pFitted
            End Get
        End Property

        ''' <summary>Gets the raw residuals <c>e = y − ŷ</c> after <see cref="Fit"/>.</summary>
        Public ReadOnly Property Residuals() As Double()
            Get
                Return pResiduals
            End Get
        End Property

        ''' <summary>
        ''' Gets the estimated coefficient covariance matrix <c>Var(β̂)</c>.
        ''' </summary>
        ''' <remarks>
        ''' Computed as <c>MSE · (X'WX)^{-1}</c>, where <c>MSE = SSE/(n−p)</c>.
        ''' See also <see cref="MatrixDecompositionCore.InvertMatrix"/>.
        ''' </remarks>
        Public ReadOnly Property Covariance() As Double(,)
            Get
                If pCovariance Is Nothing AndAlso covarianceFactor IsNot Nothing Then
                    Dim ignored As Double() = Nothing
                    covarianceFactor.Inference(pDFResid, True, ignored, pCovariance)
                    covarianceFactor = Nothing
                End If
                Return pCovariance
            End Get
        End Property

        ''' <summary>Gets the overall ANOVA table (Model/Residuals/Total) as a <see cref="ResultTable"/>.</summary>
        ''' <remarks>
        ''' The overall F-test uses <see cref="Distributions.F_RT"/>. For intercept-only models, df_model = 0 and F is undefined.
        ''' </remarks>
        Public ReadOnly Property AnovaOverall_toPrint() As ResultTable
            Get
                Return pAnovaOverall
            End Get
        End Property

        ''' <summary>Gets the Type I (sequential) term-wise ANOVA table as a <see cref="ResultTable"/>.</summary>
        ''' <remarks>
        ''' Requires term definitions supplied to <see cref="Fit"/> via <c>customTermGroups</c>, or defaults to one term per predictor column.
        ''' </remarks>
        Public ReadOnly Property AnovaTypeI_toPrint() As ResultTable
            Get
                Return pAnovaTypeI
            End Get
        End Property

        ''' <summary>Gets the Type III (partial) term-wise ANOVA table as a <see cref="ResultTable"/>.</summary>
        ''' <remarks>
        ''' Type III tests each term by comparing the full model to a reduced model with that term removed.
        ''' </remarks>
        Public ReadOnly Property AnovaTypeIII_toPrint() As ResultTable
            Get
                Return pAnovaTypeIII
            End Get
        End Property

        ''' <summary>Gets the variance inflation factor (VIF) table as a <see cref="ResultTable"/>.</summary>
        ''' <remarks>
        ''' VIFs are computed from the diagonal of the inverse weighted correlation matrix among predictors (excluding intercept).
        ''' The table also reports each predictor's partial correlation with the response, adjusted for the remaining predictors.
        ''' </remarks>
        Public ReadOnly Property VIF_toPrint() As ResultTable
            Get
                Return pVIF
            End Get
        End Property

        ''' <summary>
        ''' Gets a combined residual diagnostics table suitable for printing/export (raw residuals, leverage, standardized residuals,
        ''' Cook's distance, and jackknife residuals).
        ''' </summary>
        ''' <returns>
        ''' A 2D object array as returned by <see cref="ResultTable.returnSelf"/>, containing headers and data.
        ''' </returns>
        ''' <remarks>
        ''' This table is built using <see cref="ResultTable"/> formatting helpers such as
        ''' <see cref="ResultTable.SetBody"/>, <see cref="ResultTable.AddHeaderTopRow"/>, and
        ''' <see cref="ResultTable.AddHeaderLeftRow"/>.
        ''' </remarks>
        Public ReadOnly Property AllResiduals_toPrint() As Object(,)
            Get
                If pResiduals Is Nothing Then Return Nothing
                Dim t As New ResultTable
                Dim body(n - 1, 5) As Object
                For i As Integer = 0 To n - 1
                    body(i, 0) = pFitted(i)
                    body(i, 1) = pResiduals(i)
                    body(i, 2) = If(pLeverage Is Nothing, Nothing, pLeverage(i))
                    body(i, 3) = If(pStdResidual Is Nothing, Nothing, pStdResidual(i))
                    body(i, 4) = If(pCooksD Is Nothing, Nothing, pCooksD(i))
                    body(i, 5) = If(pJackknifeResidual Is Nothing, Nothing, pJackknifeResidual(i))
                Next
                t.SetBody(body)
                t.AddHeaderTopRow({"Fitted", "Residual", "Leverage", "Std. Residual", "Cook's D", "Jackknife Residual"})
                Return t.returnSelf()
            End Get
        End Property

        ''' <summary>
        ''' Returns a set of standard output tables for the fitted model (coefficients, model diagnostics, ANOVA, VIF/partial correlations, and residual diagnostics).
        ''' </summary>
        ''' <returns>A list of <see cref="ResultTable"/> objects, in a presentation-friendly order.</returns>
        ''' <remarks>
        ''' This method mirrors the project pattern used by the GLM implementation: it returns preformatted tables intended for UI/reporting.
        ''' Coefficient and model-diagnostic tables are provided by <see cref="LMresult"/>.
        ''' </remarks>
        Public Function wrapResults() As List(Of ResultTable)

            If results Is Nothing Then CoreServices.Errors.LogAndThrow(New InvalidOperationException("Model is not fitted."))

            Dim out As New List(Of ResultTable)

            Dim tCoef As ResultTable = If(CoefficientCovariance = LinearModelCovariance.ModelBased,
                                          results.CoeffsT_toPrint, RobustCoefficientTable())
            tCoef.AddPvalueToFormat(4)
            AddPredictorCodingFootnotes(tCoef)
            out.Add(tCoef)

            Dim tDiag As ResultTable = results.getModelDiagnasticTable_toPrint()
            out.Add(tDiag)

            If pAnovaOverall IsNot Nothing Then
                AddPredictorCodingFootnotes(pAnovaOverall)
                out.Add(pAnovaOverall)
            End If

            If pAnovaTypeI IsNot Nothing Then
                AddPredictorCodingFootnotes(pAnovaTypeI)
                out.Add(pAnovaTypeI)
            End If

            If pAnovaTypeIII IsNot Nothing Then
                AddPredictorCodingFootnotes(pAnovaTypeIII)
                out.Add(pAnovaTypeIII)
            End If

            If pVIF IsNot Nothing Then
                AddPredictorCodingFootnotes(pVIF)
                out.Add(pVIF)
            End If

            'Return covariance
            If Me.bReturnCov Then
                Dim t As New ResultTable
                If CoefficientCovariance = LinearModelCovariance.ModelBased Then
                    t.SetBody(pCovariance)
                Else
                    Dim displayed(p - 1, p - 1) As Object
                    For row = 0 To p - 1
                        For col = 0 To p - 1
                            If LinearModelWeightedDesign.Finite(pCovariance(row, col)) Then displayed(row, col) = pCovariance(row, col)
                        Next
                    Next
                    t.SetBody(displayed)
                    If robustDiagnostic IsNot Nothing Then t.AddFootnote(robustDiagnostic)
                End If
                Dim vars = Me.pVarNames
                If Me.pIncludeIntercept Then vars = {"Intercept"}.Concat(Me.pVarNames).ToArray()

                Dim h(vars.Length) As String
                h(0) = If(CoefficientCovariance = LinearModelCovariance.ModelBased,
                          "Covariance MatrixType of Parameters", CoefficientCovariance.ToString() & " coefficient covariance")
                t.AddHeaderTopRow(h)
                t.AddHeaderTopRow(vars)
                t.AddHeaderLeftRow(vars)
                AddPredictorCodingFootnotes(t)
                out.Add(t)
            End If

            Return out
        End Function

        ''' <summary>
        ''' Tests each fitted term after all terms except its strict supersets. Both
        ''' nested models omit those supersets and use the full fit's residual mean square.
        ''' </summary>
        Public Function MarginalTermAnova(containingColumns As IReadOnlyDictionary(Of String, Integer())) As ResultTable
            If results Is Nothing Then Throw New InvalidOperationException("Model is not fitted.")
            Dim keys = containingColumns.Keys.ToArray()
            Dim labels = keys.Concat({"Residuals"}).ToArray()
            Dim body(keys.Length, 4) As Object
            Dim allColumns = Enumerable.Range(0, p).ToArray()
            For index As Integer = 0 To keys.Length - 1
                Dim term = keys(index)
                Dim tested = termGroups(term)
                Dim large = allColumns.Except(containingColumns(term)).ToArray()
                Dim small = large.Except(tested).ToArray()
                Dim sseLarge = SSEForColumns(large)
                Dim sseSmall = SSEForColumns(small)
                Dim values = TermInference(sseSmall, sseLarge, large.Length - small.Length)
                For col As Integer = 0 To 4
                    body(index, col) = values(col)
                Next
            Next
            body(keys.Length, 0) = pDFResid
            body(keys.Length, 1) = pSSE
            body(keys.Length, 2) = pMSE
            Dim table As New ResultTable
            table.AddTitle("ANOVA (TypeII)")
            table.AddHeaderTopRow({"df", "SS", "MS", "F", "p"})
            table.AddHeaderLeftRow(labels)
            table.SetBody(body)
            table.AddPvalueToFormat(5)
            AddPredictorCodingFootnotes(table)
            Return table
        End Function

        ''' <summary>
        ''' Fits the linear model using OLS/WLS and computes coefficients, inference, diagnostics, ANOVA tables, and VIFs.
        ''' </summary>
        ''' <param name="includeIntercept">
        ''' When <c>True</c>, an intercept column of ones is prepended to the design matrix.
        ''' </param>
        ''' <param name="customTermGroups">
        ''' Optional mapping from term name to design-matrix column indices (0-based indices in the <em>final</em> <c>X</c> used for fitting,
        ''' i.e., after adding the intercept when <paramref name="includeIntercept"/> is <c>True</c>).
        ''' This mapping controls term-wise ANOVA tables (Type I/III).
        ''' If omitted, each predictor column is treated as its own term (and the intercept, if present, is treated separately).
        ''' </param>
        ''' <param name="computeTermAnova">
        ''' Controls whether and which term-wise ANOVA table to compute.
        ''' Set to <see cref="TermSumOfSquaresType.TypeIII"/> (default) or <see cref="TermSumOfSquaresType.TypeI"/>.
        ''' If you do not need term-wise ANOVA, you may skip it by not reading the corresponding output properties.
        ''' </param>
        ''' <remarks>
        ''' <para><b>Estimation</b></para>
        ''' <para>
        ''' The fitted coefficients solve:
        ''' <c>β̂ = argmin_β Σ_i w_i (y_i − x_i'β)^2</c>.
        ''' A column-scaled, pivoted Householder factorization solves the weighted design.
        ''' </para>
        ''' <para><b>Sums of squares</b></para>
        ''' <para>
        ''' Residual (error) sum of squares:
        ''' <c>SSE = Σ_i w_i e_i^2</c>, where <c>e_i = y_i − ŷ_i</c>.
        ''' </para>
        ''' <para>
        ''' Total sum of squares:
        ''' if an intercept is included, <c>SST = Σ_i w_i (y_i − ȳ_w)^2</c> where <c>ȳ_w</c> is the weighted mean;
        ''' otherwise, the uncentered definition is used: <c>SST = Σ_i w_i y_i^2</c>.
        ''' </para>
        ''' <para>
        ''' Regression sum of squares: <c>SSR = SST − SSE</c>.
        ''' </para>
        ''' <para><b>Overall ANOVA / F test</b></para>
        ''' <para>
        ''' Degrees of freedom: <c>df_resid = n − p</c>, <c>df_model = p−1</c> when an intercept is present (else <c>df_model = p</c>).
        ''' Mean squares: <c>MSE = SSE/df_resid</c>, <c>MSR = SSR/df_model</c>.
        ''' Overall F statistic: <c>F = MSR/MSE</c> with p-value <c>F_RT(F; df_model, df_resid)</c>.
        ''' For intercept-only models, <c>df_model = 0</c> and the F-test is not defined (reported as NaN/blank).
        ''' </para>
        ''' <para><b>Coefficient inference</b></para>
        ''' <para>
        ''' <c>Var(β̂) = MSE · (X'WX)^{-1}</c>. Standard errors are <c>SE_j = sqrt(Var(β̂)_{jj})</c>.
        ''' T-statistics: <c>t_j = β̂_j / SE_j</c>.
        ''' Two-sided p-values: <c>p_j = 2·(1 − T_CDF(|t_j|; df_resid))</c>.
        ''' Confidence intervals: <c>β̂_j ± t_{1−α/2, df_resid}·SE_j</c>.
        ''' See <see cref="Distributions.T_CDF"/> and <see cref="Distributions.T_Inv"/>.
        ''' </para>
        ''' <para><b>Diagnostics</b></para>
        ''' <para>
        ''' Leverage (hat diagonal) for WLS:
        ''' <c>h_ii = w_i · x_i' (X'WX)^{-1} x_i</c>.
        ''' Standardized residuals:
        ''' <c>r_i = sqrt(w_i)·e_i / sqrt(MSE·(1 − h_ii))</c>.
        ''' Jackknife (deleted/PRESS) residuals:
        ''' <c>e_(i) = e_i / (1 − h_ii)</c>.
        ''' Cook's distance (WLS analogue as implemented):
        ''' <c>D_i = (w_i e_i^2 / (p·MSE)) · (h_ii / (1−h_ii)^2)</c>.
        ''' </para>
        ''' <para><b>Information criteria</b></para>
        ''' <para>
        ''' Gaussian log-likelihood with ML variance <c>σ̂² = SSE/n</c>:
        ''' <c>logLik = −(n/2)[log(2πσ̂²)+1]</c>.
        ''' Then <c>AIC = −2·logLik + 2p</c> and <c>BIC = −2·logLik + log(n)·p</c>.
        ''' Some software reports <c>n·log(SSE/n)+2p</c>, which differs only by an additive constant.
        ''' </para>
        ''' <para><b>VIF</b></para>
        ''' <para>
        ''' Variance inflation factors are computed from the inverse of the weighted predictor correlation matrix (excluding the intercept):
        ''' <c>VIF_j = (R^{-1})_{jj}</c>. Triangular solves compute this diagonal from the weighted QR factorization.
        ''' If the correlation matrix is singular or not positive definite, VIFs are reported as <c>+∞</c>.
        ''' The same output table also reports coefficient-level partial correlations, computed as
        ''' <c>r_partial,j = t_j / sqrt(t_j² + df_resid)</c>.
        ''' </para>
        ''' </remarks>
        ''' <seealso cref="Data"/>
        ''' <seealso cref="AnovaOverall_toPrint"/>
        ''' <seealso cref="AnovaTypeI_toPrint"/>
        ''' <seealso cref="AnovaTypeIII_toPrint"/>
        ''' <seealso cref="VIF_toPrint"/>
        ''' <seealso cref="AllResiduals_toPrint"/>
        Public Sub Fit(Optional includeIntercept As Boolean = True,
                   Optional customTermGroups As Dictionary(Of String, Integer()) = Nothing,
                   Optional computeTermAnova As TermSumOfSquaresType = TermSumOfSquaresType.TypeIII)
            FitCore(includeIntercept, customTermGroups, computeTermAnova, pointsOnly:=False)
        End Sub

        Public Function FitForEvaluation(includeIntercept As Boolean) As RegressionFitEvaluation
            FitCore(includeIntercept, Nothing, CType(0, TermSumOfSquaresType), pointsOnly:=False, evaluationOnly:=True)
            Return FitEvaluation
        End Function

        Public ReadOnly Property FitEvaluation As RegressionFitEvaluation
            Get
                Return fitStatistics
            End Get
        End Property

        Private fitStatistics As RegressionFitEvaluation

        Private Sub FitCore(includeIntercept As Boolean, customTermGroups As Dictionary(Of String, Integer()),
                            computeTermAnova As TermSumOfSquaresType, pointsOnly As Boolean,
                            Optional evaluationOnly As Boolean = False)
            fitStatistics = Nothing
            pCovariance = Nothing
            covarianceFactor = Nothing
            pFitted = Nothing
            pResiduals = Nothing
            results = Nothing
            robustDiagnostic = Nothing
            Dim checkCancellation = pointsOnly OrElse evaluationOnly OrElse EnableCancellationCheckpoints OrElse
                                    CoefficientCovariance <> LinearModelCovariance.ModelBased
            If checkCancellation Then CoreServices.Regression.ThrowIfCancellationRequested()
            If Not [Enum].IsDefined(GetType(LinearModelCovariance), CoefficientCovariance) Then
                Throw New ArgumentOutOfRangeException(NameOf(CoefficientCovariance))
            End If


            If pData Is Nothing Then CoreServices.Errors.LogAndThrow(New InvalidOperationException("Call Data(...) first."))
            If Not pointsOnly AndAlso Not evaluationOnly Then CoreServices.Logger.Debug("LinearModel.Fit start.")

            Dim lastCol As Integer = pData.GetUpperBound(1)  '0 means only Y column
            If lastCol < 0 Then CoreServices.Errors.LogAndThrow(New ArgumentException("Data matrix must contain at least one column (Y)."))
            Dim pPredictors As Integer = lastCol '0.. => number of predictor columns (since col0 is Y)
            Me.pIncludeIntercept = includeIntercept

            'y
            ReDim y(n - 1)
            For i As Integer = 0 To n - 1
                y(i) = pData(i, 0)
            Next

            'weights
            w = CType(pWeights.Clone(), Double())
            For i As Integer = 0 To n - 1
                If Double.IsNaN(w(i)) OrElse Double.IsInfinity(w(i)) OrElse w(i) <= 0 Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Invalid weight at row {i}: {w(i)}. Weights must be finite and > 0."))
                End If
            Next

            'X
            Me.p = pPredictors + If(includeIntercept, 1, 0)
            ReDim X(n - 1, p - 1)

            Dim colOffset As Integer = 0
            If includeIntercept Then
                For i As Integer = 0 To n - 1 : X(i, 0) = 1.0 : Next
                colOffset = 1
            End If

            For j As Integer = 0 To pPredictors - 1
                For i As Integer = 0 To n - 1
                    X(i, j + colOffset) = pData(i, j + 1)
                Next
            Next

            If Not pointsOnly AndAlso Not evaluationOnly Then
                termGroups = BuildDefaultTermGroups(includeIntercept, pPredictors, customTermGroups)
            End If

            Dim dfResid As Integer = n - p
            If p = 0 Then Throw New InvalidOperationException("The linear-model design has no columns.")
            If dfResid <= 0 Then CoreServices.Errors.LogAndThrow(New InvalidOperationException("Insufficient degrees of freedom: n - p <= 0."))

            Dim powers As New Dictionary(Of Integer, LinearModelPolynomialColumn)
            For Each power In polynomialColumns
                If power Is Nothing OrElse power.PredictorIndex < 0 OrElse power.PredictorIndex >= pPredictors OrElse
                    power.RowCount <> n Then Throw New ArgumentException("Invalid authored polynomial column.")
                powers.Add(power.PredictorIndex + colOffset, power)
            Next
            weightedDesign = New LinearModelWeightedDesign(X, y, w, powers)
            Dim factor As New LinearModelQr(weightedDesign, Enumerable.Range(0, p).ToArray(), includeIntercept,
                                            checkHostCancellation:=checkCancellation)
            Dim total As LinearModelNumber = 0.0R
            If Not pointsOnly Then
                normalizedResidualSum = factor.ResidualSum
                total = weightedDesign.NullSumOfSquares(includeIntercept)
                Dim logScale = 2.0R * Math.Log(weightedDesign.ResponseScale)
                fitStatistics = RegressionFitEvaluation.Gaussian(n, p, Math.Log(normalizedResidualSum.Value) + logScale,
                    Math.Log(total.Value) + logScale, Math.Log(weightedDesign.WeightScale), w)
                If evaluationOnly Then Return
            End If

            fittedCoefficients = factor.Coefficients()
            Dim beta = fittedCoefficients.Select(Function(value) value.Value).ToArray()
            Dim weightedResidual = factor.ResidualVector()
            ReDim pFitted(n - 1), pResiduals(n - 1)
            For i As Integer = 0 To n - 1
                Dim er = weightedResidual(i) / weightedDesign.RootWeights(i) * weightedDesign.ResponseScale
                pResiduals(i) = er.Value
                pFitted(i) = (New LinearModelNumber(y(i)) - er).Value
            Next

            If pointsOnly Then Return

            Dim explained = NestedDifference(total, normalizedResidualSum)
            normalizedMse = normalizedResidualSum / CDbl(dfResid)
            Dim sse = weightedDesign.SumOfSquares(normalizedResidualSum)
            Dim sst = weightedDesign.SumOfSquares(total)
            Dim ssr = weightedDesign.SumOfSquares(explained)
            Dim dfModel As Integer = If(includeIntercept, p - 1, p)
            Dim dfTotal As Integer = If(includeIntercept, n - 1, n)
            Dim mse = weightedDesign.SumOfSquares(normalizedMse)
            Dim rmse = Math.Sqrt(mse)
            Dim r2 As Double = If(total.Value > 0, (explained / total).Value, 0.0R)
            Dim adjR2 As Double = If(dfTotal > 0, 1.0R - (1.0R - r2) * (dfTotal / dfResid), Double.NaN)

            Me.pSSE = sse : Me.pSST = sst : Me.pSSR = ssr
            Me.pMSE = mse : Me.pRMSE = rmse
            Me.pRSquared = r2 : Me.pAdjRSquared = adjR2
            Me.pDFModel = dfModel : Me.pDFResid = dfResid : Me.pDFTotal = dfTotal

            Dim se As Double() = Nothing
            Dim robust = CoefficientCovariance <> LinearModelCovariance.ModelBased
            factor.Inference(dfResid, bReturnCov AndAlso Not robust, se, pCovariance)
            covarianceFactor = If(bComputeResiduals AndAlso Not bReturnCov AndAlso Not robust, factor, Nothing)
            Dim selectedSe = se
            Dim hats As Double() = Nothing
            Dim complements As LinearModelNumber() = Nothing
            If robust Then
                Dim exact = total.Value <= 0.0R OrElse (normalizedResidualSum / total).Value < 2.0E-28R
                robustDiagnostic = factor.RobustInference(CoefficientCovariance, weightedResidual, dfResid, exact,
                    pRowNums, bReturnCov, selectedSe, pCovariance, hats, complements)
            End If

            Dim fStat = FStatistic(explained, dfModel)
            Dim pStat = If(dfModel > 0, Global.BESHStatNG.Core.distributions.F_RT(fStat, dfModel, dfResid), Double.NaN)

            'Gaussian LL/AIC/BIC (common convention)
            ' Keep the historical coefficient-only report penalty. Use FitEvaluation for
            ' the precision-weighted likelihood with an estimated variance parameter.
            Dim logVariance = fitStatistics.LogResidualSum + Math.Log(weightedDesign.WeightScale) - Math.Log(n)
            Dim ll = If(Double.IsInfinity(logVariance), Double.NaN, -0.5R * n * (Math.Log(2.0R * Math.PI) + 1.0R + logVariance))
            Dim aic As Double = -2.0 * ll + 2.0 * p
            Dim bic As Double = -2.0 * ll + Math.Log(n) * p

            Me.pLogLik = ll : Me.pAIC = aic : Me.pBIC = bic

            pLeverage = Nothing : pStdResidual = Nothing : pCooksD = Nothing : pJackknifeResidual = Nothing
            If bComputeResiduals Then ComputeDiagnostics(factor, weightedResidual, hats, complements)

            '==== Build ResultTables ====
            pAnovaOverall = BuildOverallAnovaTable(ssr, sse, sst, dfModel, dfResid, dfTotal, mse, fStat, pStat)
            pVIF = ComputeVIFTable_toPrint(factor, includeIntercept, beta, se, dfResid)

            'Optional term ANOVA (Type I and Type III only)
            If computeTermAnova = TermSumOfSquaresType.TypeI Then
                pAnovaTypeI = BuildTermAnova_toPrint(TermSumOfSquaresType.TypeI, includeIntercept)
            Else
                pAnovaTypeI = Nothing
            End If
            If computeTermAnova = TermSumOfSquaresType.TypeIII Then
                pAnovaTypeIII = BuildTermAnova_toPrint(TermSumOfSquaresType.TypeIII, includeIntercept)
            Else
                pAnovaTypeIII = Nothing
            End If

            '==== Populate LMresult (coefficients + model summary) ====
            Dim predictorNamesOnly As String() = BuildPredictorNames(pPredictors) 'no intercept
            Me.results = New LMresult With {
                .alpha = Me.Alpha,
                .bIntercept = includeIntercept,
                .varNames = predictorNamesOnly,
                .n = n,
                .dfResid = dfResid,
                .Coeffs_est = beta,
                .Coeffs_SEsT = selectedSe,
                .Coeffs_SEs = selectedSe}

            results.ModelTableTopRow = {"Linear Model", "", "df", "p-value"}
            results.ModelTableLabels = {
            "# observations",
            "Parameters (p)",
            "DF model",
            "DF residual",
            "R²",
            "Adj. R²",
            "Overall F",
            "Log Likelihood",
            "AIC",
            "BIC"}

            results.ModelTableVals = New Object(,) {
            {n, "", ""},
            {p, "", ""},
            {dfModel, "", ""},
            {dfResid, "", ""},
            {r2, "", ""},
            {adjR2, "", ""},
            {fStat, $"{dfModel}, {dfResid}", pStat},
            {ll, "", ""},
            {aic, p, ""},
            {bic, p, ""}}
            CoreServices.Logger.Debug("LinearModel.Fit completed.")
        End Sub

        ''' <summary>
        ''' Builds the overall (model/residual/total) ANOVA table for the fitted model.
        ''' </summary>
        ''' <param name="ssr">Model (regression) sum of squares, <c>SSR = SST − SSE</c>.</param>
        ''' <param name="sse">Residual (error) sum of squares, <c>SSE = Σ wᵢ (yᵢ − ŷᵢ)²</c>.</param>
        ''' <param name="sst">
        ''' Total sum of squares. If an intercept is included, <c>SST = Σ wᵢ (yᵢ − ȳ_w)²</c> with weighted mean
        ''' <c>ȳ_w = (Σ wᵢ yᵢ)/(Σ wᵢ)</c>. Without intercept, an uncentered total <c>SST = Σ wᵢ yᵢ²</c> is used.
        ''' </param>
        ''' <param name="dfModel">Model degrees of freedom (<c>p − 1</c> with intercept, otherwise <c>p</c>).</param>
        ''' <param name="dfResid">Residual degrees of freedom <c>n − p</c>.</param>
        ''' <param name="dfTotal">Total degrees of freedom (typically <c>n − 1</c> with intercept).</param>
        ''' <param name="mse">Mean squared error, <c>MSE = SSE / dfResid</c>.</param>
        ''' <param name="fStat">Overall F statistic, <c>F = (SSR/dfModel) / MSE</c> (undefined when <c>dfModel = 0</c>).</param>
        ''' <param name="pStat">Overall model p-value computed from <see cref="Distributions.F_RT"/>.</param>
        ''' <returns>A <see cref="ResultTable"/> containing the overall ANOVA decomposition and F-test.</returns>
        ''' <remarks>
        ''' <para>
        ''' This is the standard Gaussian linear-model ANOVA decomposition adapted to WLS by using the weighted sums of squares.
        ''' For an intercept-only model, <paramref name="dfModel"/> is zero and the model F-test is not defined; the table still
        ''' reports SSE/MSE and the total sum of squares.
        ''' </para>
        ''' </remarks>
        Private Function BuildOverallAnovaTable(ssr As Double, sse As Double, sst As Double,
                                           dfModel As Integer, dfResid As Integer, dfTotal As Integer,
                                           mse As Double, fStat As Double, pStat As Double) As ResultTable

            Dim t As New ResultTable
            t.AddTitle("ANOVA (Overall fit)")
            t.AddHeaderTopRow({"SS", "df", "MS", "F", "p"})

            Dim left() As String = {"Model", "Residuals", "Total"}
            t.AddHeaderLeftRow(left)

            Dim body(2, 4) As Object

            Dim msr As Object = If(dfModel > 0, ssr / dfModel, Nothing)

            body(0, 0) = ssr
            body(0, 1) = dfModel
            body(0, 2) = msr
            body(0, 3) = fStat
            body(0, 4) = pStat

            body(1, 0) = sse
            body(1, 1) = dfResid
            body(1, 2) = mse
            body(1, 3) = Nothing
            body(1, 4) = Nothing

            body(2, 0) = sst
            body(2, 1) = dfTotal
            body(2, 2) = Nothing
            body(2, 3) = Nothing
            body(2, 4) = Nothing

            t.SetBody(body)
            t.AddPvalueToFormat(5)
            Return t
        End Function

        ''' <summary>
        ''' Creates a default mapping from term names to design-matrix column indices.
        ''' </summary>
        ''' <param name="includeIntercept">Whether the design matrix includes an intercept column at index 0.</param>
        ''' <param name="pPredictors">Number of predictor columns supplied by the caller (excluding the response column).</param>
        ''' <param name="custom">
        ''' Optional custom mapping. When provided, it is cloned and returned directly; otherwise a default mapping is built
        ''' where each predictor column is treated as its own term.
        ''' </param>
        ''' <returns>
        ''' A dictionary where keys are term names and values are arrays of column indices into <c>X</c> (after intercept insertion).
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Term groups are used only for term-wise ANOVA (Type I/III) and allow multi-column terms, e.g. dummy-coded factors or
        ''' precomputed interaction blocks.
        ''' </para>
        ''' </remarks>
        Private Function BuildDefaultTermGroups(includeIntercept As Boolean,
                                           pPredictors As Integer,
                                           custom As Dictionary(Of String, Integer())) As Dictionary(Of String, Integer())

            If custom IsNot Nothing Then Return New Dictionary(Of String, Integer())(custom)

            Dim groups As New Dictionary(Of String, Integer())()
            Dim colOffset As Integer = If(includeIntercept, 1, 0)

            If includeIntercept Then groups("Intercept") = New Integer() {0}

            Dim namesOK As Boolean = (pVarNames IsNot Nothing AndAlso pVarNames.Length = pPredictors)
            For j As Integer = 0 To pPredictors - 1
                Dim nm As String = If(namesOK, pVarNames(j), $"X{j + 1}")
                groups(nm) = New Integer() {j + colOffset}
            Next

            Return groups
        End Function

        ''' <summary>
        ''' Builds the list of predictor (parameter) names in the same order as the predictor columns in the input matrix.
        ''' </summary>
        ''' <param name="pPredictors">Number of predictor columns in the input data (excluding the response column).</param>
        ''' <returns>
        ''' An array of predictor names. If <c>pVarNames</c> is not set or has an unexpected length, generic names (<c>X1</c>, <c>X2</c>, …)
        ''' are returned.
        ''' </returns>
        ''' <remarks>
        ''' This helper is used to populate <see cref="LMresult.varNames"/> so that coefficient tables are labeled consistently.
        ''' </remarks>
        Private Function BuildPredictorNames(pPredictors As Integer) As String()
            Dim out As New List(Of String)()
            Dim namesOK As Boolean = (pVarNames IsNot Nothing AndAlso pVarNames.Length = pPredictors)
            For j As Integer = 0 To pPredictors - 1
                out.Add(If(namesOK, pVarNames(j), $"X{j + 1}"))
            Next
            Return out.ToArray()
        End Function


        ''' <summary>
        ''' Builds a term-wise ANOVA table (Type I or Type III) by refitting reduced models and comparing residual sums of squares.
        ''' </summary>
        ''' <param name="ssType">The sums-of-squares convention (Type I sequential or Type III partial).</param>
        ''' <param name="includeIntercept">Whether the fitted design matrix includes an intercept column.</param>
        ''' <param name="mseFull">Full-model mean squared error <c>MSE = SSE/(n − p)</c>.</param>
        ''' <param name="dfResidFull">Full-model residual degrees of freedom <c>n − p</c>.</param>
        ''' <returns>A <see cref="ResultTable"/> with per-term df, SS, MS, F and p-values.</returns>
        ''' <remarks>
        ''' <para>
        ''' Each term corresponds to a set of columns in <c>X</c> as specified by <c>termGroups</c>.
        ''' For each term, a reduced model is formed by including/excluding columns:
        ''' </para>
        ''' <list type="bullet">
        '''   <item>
        '''     <description><b>Type I:</b> terms are added sequentially; SS for a term is <c>SSE(previous) − SSE(new)</c>.</description>
        '''   </item>
        '''   <item>
        '''     <description><b>Type III:</b> each term is tested by dropping its columns from the full model; SS is <c>SSE(reduced) − SSE(full)</c>.</description>
        '''   </item>
        ''' </list>
        ''' <para>
        ''' Reduced models factor subsets of the same accepted weighted design.
        ''' F-tests use <see cref="Distributions.F_RT"/>.
        ''' </para>
        ''' </remarks>
        Private Function BuildTermAnova_toPrint(ssType As TermSumOfSquaresType, includeIntercept As Boolean) As ResultTable

            Dim termKeys As List(Of String) = termGroups.Keys.
            Where(Function(k) Not String.Equals(k, "Intercept", StringComparison.OrdinalIgnoreCase)).ToList()

            Dim t As New ResultTable
            t.AddTitle($"ANOVA ({ssType})")
            t.AddHeaderTopRow({"df", "SS", "MS", "F", "p"})

            Dim rows As New List(Of String)()
            Dim vals As New List(Of Object())()

            Select Case ssType

                Case TermSumOfSquaresType.TypeI
                    Dim includedCols As New List(Of Integer)
                    If includeIntercept Then includedCols.Add(0)

                    Dim ssePrev = SSEForColumns(includedCols.ToArray())
                    Dim dfPrev As Integer = includedCols.Count

                    For Each term As String In termKeys
                        Dim colsThis As Integer() = termGroups(term)
                        Dim newCols As New List(Of Integer)(includedCols)
                        newCols.AddRange(colsThis.Where(Function(c) Not newCols.Contains(c)))

                        Dim sseNew = SSEForColumns(newCols.ToArray())
                        Dim dfNew As Integer = newCols.Count

                        rows.Add(term)
                        vals.Add(TermInference(ssePrev, sseNew, dfNew - dfPrev))

                        includedCols = newCols
                        ssePrev = sseNew
                        dfPrev = dfNew
                    Next

                Case TermSumOfSquaresType.TypeIII
                    Dim fullCols As Integer() = Enumerable.Range(0, p).ToArray()

                    For Each term As String In termKeys
                        Dim dropCols As Integer() = termGroups(term)
                        Dim keepCols As Integer() = fullCols.Where(Function(c) Not dropCols.Contains(c)).ToArray()

                        rows.Add(term)
                        vals.Add(TermInference(SSEForColumns(keepCols), normalizedResidualSum, dropCols.Length))
                    Next

                Case Else
                    CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(ssType)))
            End Select

            'Add residual row
            rows.Add("Residuals")
            vals.Add(New Object() {pDFResid, pSSE, pMSE, Nothing, Nothing})

            t.AddHeaderLeftRow(rows.ToArray())

            Dim body(rows.Count - 1, 4) As Object
            For i As Integer = 0 To rows.Count - 1
                Dim r = vals(i)
                For j As Integer = 0 To 4
                    body(i, j) = r(j)
                Next
            Next

            t.SetBody(body)
            t.AddPvalueToFormat(5)
            Return t
        End Function

        ''' <summary>Prepares the sequential term table using the retained full model and residual mean square.</summary>
        Public Function SequentialTermAnova() As ResultTable
            If results Is Nothing Then Throw New InvalidOperationException("Model is not fitted.")
            Return If(pAnovaTypeI, BuildTermAnova_toPrint(TermSumOfSquaresType.TypeI, pIncludeIntercept))
        End Function

        Private Function SSEForColumns(columns As Integer()) As LinearModelNumber
            If columns.Length = p Then Return normalizedResidualSum
            Dim hasIntercept = pIncludeIntercept AndAlso columns.Contains(0)
            If columns.Length = If(hasIntercept, 1, 0) Then Return weightedDesign.NullSumOfSquares(hasIntercept)
            Return New LinearModelQr(weightedDesign, columns, hasIntercept).ResidualSum
        End Function

        Private Shared Function NestedDifference(largerResidual As LinearModelNumber, smallerResidual As LinearModelNumber) As LinearModelNumber
            Dim change = largerResidual - smallerResidual
            ' A theoretically nonnegative difference may be negative within the
            ' error of a two-component projection. Material negatives stay invalid.
            If change.Value < 0.0R AndAlso -change.Value <= 1.0E-28R * Math.Max(largerResidual.Value, smallerResidual.Value) Then
                Return 0.0R
            End If
            Return change
        End Function

        Private Function FStatistic(normalizedSS As LinearModelNumber, df As Integer) As Double
            If df <= 0 OrElse normalizedSS.Value < 0.0R OrElse normalizedMse.Value <= 0.0R Then Return Double.NaN
            Return ((normalizedSS / CDbl(df)) / normalizedMse).Value
        End Function

        Private Function TermInference(smallerModel As LinearModelNumber, largerModel As LinearModelNumber, df As Integer) As Object()
            Dim change = NestedDifference(smallerModel, largerModel)
            Dim ss = weightedDesign.SumOfSquares(change)
            If df <= 0 OrElse change.Value < 0.0R OrElse Not LinearModelWeightedDesign.Finite(ss) Then
                Return New Object(4) {}
            End If
            Dim statistic = FStatistic(change, df)
            Dim probability = Global.BESHStatNG.Core.distributions.F_RT(statistic, df, pDFResid)
            Return {df, ss, ss / df, statistic, probability}
        End Function

        Private Sub ComputeDiagnostics(factor As LinearModelQr, weightedResidual As LinearModelNumber(),
                                       hats As Double(), complement As LinearModelNumber())
            pLeverage = hats
            If pLeverage Is Nothing Then factor.Leverage(pLeverage, complement)
            ReDim pStdResidual(n - 1), pCooksD(n - 1), pJackknifeResidual(n - 1)
            For i As Integer = 0 To n - 1
                pStdResidual(i) = Double.NaN
                pCooksD(i) = Double.NaN
                pJackknifeResidual(i) = Double.NaN
                If complement(i).Value = 0.0R Then Continue For
                pJackknifeResidual(i) = ((weightedResidual(i) / weightedDesign.RootWeights(i)) /
                    complement(i) * weightedDesign.ResponseScale).Value
                If normalizedMse.Value <= 0.0R Then Continue For
                Dim standardized = weightedResidual(i) / LinearModelNumber.Sqrt(normalizedMse * complement(i))
                pStdResidual(i) = standardized.Value
                pCooksD(i) = (standardized * standardized * pLeverage(i) / (complement(i) * CDbl(p))).Value
            Next
        End Sub

        ''' <summary>
        ''' Computes variance inflation factors (VIF) and coefficient-level partial correlations for each predictor (excluding the intercept) and returns them as a <see cref="ResultTable"/>.
        ''' </summary>
        ''' <param name="Xfull">Full design matrix (including intercept if present).</param>
        ''' <param name="wvec">Weights vector.</param>
        ''' <param name="includeIntercept">If <c>True</c>, the first column is treated as intercept and excluded from VIF computations.</param>
        ''' <param name="beta">Estimated coefficient vector in the same column order as <paramref name="Xfull"/>.</param>
        ''' <param name="se">Coefficient standard errors in the same column order as <paramref name="Xfull"/>.</param>
        ''' <param name="dfResid">Residual degrees of freedom used for the coefficient t-tests.</param>
        ''' <returns>A <see cref="ResultTable"/> with one VIF and partial-correlation value per predictor column.</returns>
        ''' <remarks>
        ''' <para>
        ''' This implementation computes the (weighted) predictor correlation matrix <c>R</c> (excluding the intercept) and returns
        ''' <c>VIF_j = (R^{-1})_{jj}</c>.
        ''' Weighted covariance is computed using the weighted mean and
        ''' <c>Cov(a,b) = Σ w_i (a_i − ā_w)(b_i − b̄_w) / (Σ w_i − 1)</c>.
        ''' The correlation matrix is formed by normalizing covariances by standard deviations. The inverse is obtained via
        ''' <see cref="MatrixDecompositionCore.InvertMatrix"/> with Cholesky ("CHOL").
        ''' </para>
        ''' <para>
        ''' If the predictor correlation matrix is singular or not positive definite (perfect/multi-collinearity), the inversion may fail.
        ''' In that case the calling code may choose to report infinite/undefined VIFs.
        ''' Partial correlations are computed from each coefficient t-statistic as
        ''' <c>r_partial,j = t_j / sqrt(t_j² + df_resid)</c>, preserving the sign of the fitted coefficient.
        ''' </para>
        ''' </remarks>
        Private Function ComputeVIFTable_toPrint(factor As LinearModelQr, includeIntercept As Boolean, beta() As Double, se() As Double, dfResid As Double) As ResultTable
            Dim table As New ResultTable
            table.AddTitle("VIF")
            Dim first = If(includeIntercept, 1, 0), count = p - first
            If count <= 0 Then Return table
            Dim vif As Double()
            Try
                ' VIF convention uses centered predictors even in a model without an intercept.
                If Not includeIntercept Then factor = New LinearModelQr(weightedDesign.Centered(), Enumerable.Range(0, p).ToArray())
                vif = factor.VarianceInflation(first)
            Catch ex As InvalidOperationException
                vif = Enumerable.Repeat(Double.PositiveInfinity, count).ToArray()
            End Try
            Dim names = BuildPredictorNames(count)
            Dim body(count - 1, 1) As Object
            For j As Integer = 0 To count - 1
                body(j, 0) = vif(j)
                body(j, 1) = PartialCorrelationFromCoefficient(beta, se, j + first, dfResid)
            Next
            table.AddHeaderTopRow({"VIF", "Partial r"})
            table.AddHeaderLeftRow(names)
            table.SetBody(body)
            Return table
        End Function

        ''' <summary>
        ''' Computes the coefficient-level partial correlation for one model term from its t-statistic.
        ''' </summary>
        ''' <remarks>
        ''' For a single-parameter coefficient test in a linear model, the signed partial correlation is
        ''' <c>r_partial = t / sqrt(t² + df_resid)</c>. This is equivalent to the signed square root of
        ''' the partial R² for adding that predictor after the remaining predictors are already in the model.
        ''' </remarks>
        Private Shared Function PartialCorrelationFromCoefficient(beta() As Double, se() As Double, coefIndex As Integer, dfResid As Double) As Double
            If beta Is Nothing OrElse se Is Nothing Then Return Double.NaN
            If coefIndex < 0 OrElse coefIndex > beta.Length - 1 OrElse coefIndex > se.Length - 1 Then Return Double.NaN
            If Double.IsNaN(dfResid) OrElse Double.IsInfinity(dfResid) OrElse dfResid <= 0.0 Then Return Double.NaN

            Dim estimate As Double = beta(coefIndex)
            Dim stdErr As Double = se(coefIndex)
            Dim tStat As Double

            If Double.IsNaN(estimate) OrElse Double.IsNaN(stdErr) Then Return Double.NaN
            If Double.IsInfinity(estimate) OrElse Double.IsInfinity(stdErr) Then Return Double.NaN

            If stdErr = 0.0 Then
                If estimate > 0.0 Then
                    tStat = Double.PositiveInfinity
                ElseIf estimate < 0.0 Then
                    tStat = Double.NegativeInfinity
                Else
                    Return Double.NaN
                End If
            Else
                tStat = estimate / stdErr
            End If

            Return PartialCorrelationFromT(tStat, dfResid)
        End Function

        ''' <summary>
        ''' Converts a coefficient t-statistic to the corresponding signed partial correlation.
        ''' </summary>
        Private Shared Function PartialCorrelationFromT(tStat As Double, dfResid As Double) As Double
            If Double.IsNaN(tStat) OrElse Double.IsNaN(dfResid) OrElse dfResid <= 0.0 Then Return Double.NaN
            If Double.IsPositiveInfinity(tStat) Then Return 1.0
            If Double.IsNegativeInfinity(tStat) Then Return -1.0
            If Double.IsInfinity(tStat) Then Return Double.NaN
            If tStat = 0.0 Then Return 0.0

            Dim absT As Double = Math.Abs(tStat)
            Dim sign As Double = If(tStat < 0.0, -1.0, 1.0)
            Return sign / Math.Sqrt(1.0 + (dfResid / (absT * absT)))
        End Function

        ''' <summary>Evaluates a completed model on an already expanded predictor matrix.</summary>
        Public Function PredictExpanded(predictors(,) As Double, authoredPowers As IEnumerable(Of LinearModelPolynomialColumn),
                                        Optional offset As Double() = Nothing) As Double()
            If results Is Nothing Then Throw New InvalidOperationException("Model is not fitted.")
            Dim first = If(pIncludeIntercept, 1, 0)
            Dim count = predictors.GetLength(0)
            If predictors.GetLength(1) + first <> p OrElse (offset IsNot Nothing AndAlso offset.Length <> count) Then
                Throw New ArgumentException("Prediction inputs do not match the fitted model.")
            End If
            Dim powers = If(authoredPowers, Enumerable.Empty(Of LinearModelPolynomialColumn)()).ToDictionary(Function(term) term.PredictorIndex)
            Dim prediction(count - 1) As Double
            For row As Integer = 0 To count - 1
                Dim value As LinearModelNumber = If(first = 1, fittedCoefficients(0), New LinearModelNumber(0.0R))
                For col As Integer = 0 To predictors.GetLength(1) - 1
                    Dim term As LinearModelPolynomialColumn = Nothing
                    Dim x As LinearModelNumber = predictors(row, col)
                    If Not LinearModelWeightedDesign.Finite(x.Value) Then Throw New ArgumentException("Prediction inputs must be finite.")
                    If powers.TryGetValue(col, term) Then
                        x = term.Evaluate(row)
                        If x.Value <> predictors(row, col) Then Throw New ArgumentException("A prediction polynomial does not match the expanded column.")
                    End If
                    value += x * fittedCoefficients(col + first)
                Next
                If offset IsNot Nothing Then value += offset(row)
                prediction(row) = value.Value
            Next
            Return prediction
        End Function



    End Class
End Namespace
