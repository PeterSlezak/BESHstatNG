Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Numerics
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.Matrix

Namespace Multivariate

    ''' <summary>
    ''' Performs Simple Correspondence Analysis (CA) on a two-way contingency table and
    ''' Multiple Correspondence Analysis (MCA) on multivariate categorical data.
    ''' </summary>
    ''' <remarks>
    ''' <para><b>What this class does</b></para>
    ''' <para>
    ''' After loading data via <see cref="data"/> (CA) or <see cref="DataMultiple"/> (MCA),
    ''' call <see cref="Calculate"/> to compute factor scores (principal coordinates), inertias (eigenvalues),
    ''' and standard CA/MCA diagnostics (chi-square distances, cos², contributions, angles, quality).
    ''' </para>
    '''
    ''' <para><b>Mathematics — Simple CA</b></para>
    ''' <para>
    ''' Let <c>N</c> be an <c>R×C</c> contingency table of counts and <c>n = Σᵢⱼ Nᵢⱼ</c>.
    ''' Define proportions <c>P = N / n</c>, row masses <c>rᵢ = Σⱼ Pᵢⱼ</c>, and column masses
    ''' <c>cⱼ = Σᵢ Pᵢⱼ</c>. The independence model is <c>r cᵀ</c>. This implementation uses the
    ''' centered, standardized residual matrix:
    ''' </para>
    ''' <code>
    ''' S = D_r^{-1/2} (P − r cᵀ) D_c^{-1/2}
    ''' </code>
    ''' <para>
    ''' with <c>D_r = diag(r)</c>, <c>D_c = diag(c)</c>. An SVD <c>S = U diag(σ) Vᵀ</c> yields
    ''' singular values <c>σₖ</c> and axes. Principal inertias (eigenvalues) are <c>λₖ = σₖ²</c>.
    ''' Principal coordinates are:
    ''' </para>
    ''' <code>
    ''' F = D_r^{-1/2} U diag(σ)   (rows)
    ''' G = D_c^{-1/2} V diag(σ)   (columns)
    ''' </code>
    '''
    ''' <para><b>Mathematics — MCA in this implementation</b></para>
    ''' <para>
    ''' MCA starts from raw categorical observations (N individuals, Q variables). Internally, the class constructs:
    ''' </para>
    ''' <list type="bullet">
    '''   <item><description><b>Indicator/design matrix</b> <c>Z</c> (size <c>N×K</c>) where K is the total number of categories across all variables; each individual has one active category per variable.</description></item>
    '''   <item><description><b>Burt table</b> <c>B = Zᵀ Z</c> (size <c>K×K</c>) for compact presentation of all pairwise cross-tabs.</description></item>
    ''' </list>
    ''' <para>
    ''' The default computation path is CA on the indicator matrix <c>Z</c>.
    ''' (Many R implementations compute from the Burt table for efficiency and then report “indicator” inertias; see below.)
    ''' </para>
    '''
    ''' <para><b>Axis sign</b></para>
    ''' <para>
    ''' Each CA/MCA axis is defined up to a sign: if (<c>F</c>, <c>G</c>) is a solution, then
    ''' (−<c>F</c>, −<c>G</c>) is also a solution with identical inertias, distances, cos² and contributions.
    ''' Therefore factor signs may differ from other software or from earlier runs.
    ''' </para>
    '''
    ''' <para><b>Comparison with R (practical expectations)</b></para>
    ''' <list type="bullet">
    '''   <item><description><c>MASS::corresp</c> performs CA and explicitly notes that axis signs may vary by platform.</description></item>
    '''   <item><description><c>ca::mjca</c> computes MCA from an eigen-decomposition of the Burt matrix; it offers <c>lambda="indicator"</c> (indicator inertias), <c>"Burt"</c>, <c>"adjusted"</c>, <c>"JCA"</c> variants.</description></item>
    '''   <item><description><c>FactoMineR::MCA</c> supports indicator- and Burt-based strategies and often treats missing values as an additional category level.</description></item>
    ''' </list>
    ''' <para>
    ''' This class’ CA formulation (centered residual matrix + SVD) matches standard textbook CA.
    ''' For MCA, it currently follows the indicator-matrix route (conceptually closest to <c>mjca(..., lambda="indicator")</c>),
    ''' while still building a Burt table for reporting.
    ''' </para>
    '''
    ''' <para><b>Implementation notes</b></para>
    ''' <list type="bullet">
    '''   <item><description><b>Axis indexing:</b> factor arrays are zero-based (Factor 1 = index 0).</description></item>
    '''   <item><description><b>Sorting:</b> axes are sorted by descending singular value (thus descending eigenvalue/inertia).</description></item>
    '''   <item><description><b>Excel plotting:</b> Excel chart rendering is implemented by graphics.CorrespondenceAnalysisPlotExcel in the Excel front-end layer.</description></item>
    '''   <item><description><b>Helper dependencies:</b> this class uses Core matrix decomposition/arithmetic utilities, the portable array helpers, and Core logging.</description></item>
    ''' </list>
    ''' </remarks>
    Public Class CA
        'Simple and Multiple Correspondence analysis class

        ' Preserve the established basis for small repeated-root displays. Use the
        ' reduced decompositions when the dense factorization would dominate the fit.
        Private Const ReducedFitWorkThreshold As Long = 8L * 1024L * 1024L

        Private pData(,) As Integer 'Input contingency table. When Multiple CA then it is the Design MatrixType
        Private pDataMultiple(,) As String 'Input Raw data for Multiple Correspondence Analysis. We need to create Burt table out of it first
        Private pVarNames() As String 'variable names. Used only for Multiple CA
        Private pVarNamesToPresent() As String
        Private pRowNames() As String
        Private pColNames() As String
        Private pR As Integer 'Number of rows
        Private pC As Integer 'number of columns
        Private pDim As Integer 'number of eigenvalues dimensions
        Private pEigenvalues() As Double
        Private pResolvedFactorCount As Integer?
        Private pRowTot() As Double
        Private pColTot() As Double
        Private pRowFactors(,) As Double
        Private pColFactors(,) As Double
        Private pRowDistance() As Double
        Private pColDistance() As Double
        Private pRowInertia() As Double
        Private pColInertia() As Double
        Private pRowCorr(,) As Double
        Private pColCorr(,) As Double
        Private pRowContribution(,) As Double
        Private pColContribution(,) As Double
        Private pColContributionSigned(,) As Double
        Private pRowAngle(,) As Double
        Private pColAngle(,) As Double
        Private pRowEigencontrib(,) As Double
        Private pColEigencontrib(,) As Double
        Private pRowQuality() As Double
        Private pColQuality() As Double
        Private pbMultiple As Boolean
        Private pCrossTab As New List(Of Dictionary(Of String, Integer)) 'Used for MCA - freqID outputs of all input variables
        Private pDesignMatrix(,) As Integer
        'Global category index for each individual and variable: [ind, var] -> globalCatIdx
        Private pIndCatIdx(,) As Integer

        Private pBurtTable(,) As Integer
        Private pCatTots() As Integer
        Private pLevels As New List(Of String()) ' ordered category levels per variable

        ''' <summary>
        ''' Loads a contingency table for Simple Correspondence Analysis (CA).
        ''' </summary>
        ''' <param name="x">
        ''' Contingency table of non-negative counts (<c>R×C</c>). Each element represents the count for a
        ''' row category i and column category j.
        ''' </param>
        ''' <param name="rows">
        ''' Optional row labels. If <c>Nothing</c>, default labels (<c>"Row 1"</c>, <c>"Row 2"</c>, ...) are generated.
        ''' </param>
        ''' <param name="cols">
        ''' Optional column labels. If <c>Nothing</c>, default labels (<c>"Col 1"</c>, <c>"Col 2"</c>, ...) are generated.
        ''' </param>
        ''' <remarks>
        ''' <para>
        ''' This method sets the internal count matrix (<c>pData</c>) and initializes dimensions (<c>pR</c>, <c>pC</c>, <c>pDim</c>).
        ''' It does not run CA; call <see cref="Calculate"/> afterwards.
        ''' </para>
        ''' <para>
        ''' <b>Validation:</b> this method assumes counts are non-negative and that the table total is &gt; 0.
        ''' </para>
        ''' </remarks>
        Public Sub data(x(,) As Integer, Optional rows() As String = Nothing, Optional cols() As String = Nothing)

            ClearFit()
            pData = x
            pbMultiple = False
            pR = pData.GetUpperBound(0) + 1
            pC = pData.GetUpperBound(1) + 1
            pDim = Math.Min(pR, pC) - 2

            If rows Is Nothing Then
                ReDim pRowNames(pR - 1)
                For i As Integer = 1 To pR : pRowNames(i - 1) = "Row " & Convert.ToString(i, Globalization.CultureInfo.CurrentCulture) : Next i
            Else
                pRowNames = rows
                If pRowNames.Length <> pR Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Number of Contingency table rows and Row labels don't match!"))
                End If
            End If

            If cols Is Nothing Then
                ReDim pColNames(pC - 1)
                For i As Integer = 1 To pC : pColNames(i - 1) = "Col " & Convert.ToString(i, Globalization.CultureInfo.CurrentCulture) : Next i
            Else
                pColNames = cols
                If pColNames.Length <> pC Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Number of Contingency table columns And Column labels don't match!"))
                End If
            End If
        End Sub

        ''' <summary>
        ''' Loads multivariate categorical observations and prepares MCA inputs.
        ''' </summary>
        ''' <param name="x">
        ''' Categorical data matrix of size <c>N×Q</c> (N individuals/records, Q variables).
        ''' </param>
        ''' <param name="strVarnames">
        ''' Names of the Q variables. Used for Burt-table block headers and for presentation.
        ''' </param>
        ''' <remarks>
        ''' <para>
        ''' This method performs the preprocessing required for MCA:
        ''' </para>
        ''' <list type="number">
        '''   <item><description><see cref="CreateCrossTab"/>: determine unique category levels and their order per variable.</description></item>
        '''   <item><description><see cref="CreateBurtTable"/>: build the Burt table <c>B = ZᵀZ</c> for reporting/diagnostics.</description></item>
        '''   <item><description><see cref="CreateDesignMatrix"/>: build the indicator matrix <c>Z</c> used by the default computation path.</description></item>
        ''' </list>
        ''' <para>
        ''' After this method, call <see cref="Calculate"/> to compute MCA results (CA on <c>Z</c>).
        ''' </para>
        ''' <para>
        ''' <b>Missing values:</b> values are trimmed; <c>Nothing</c> becomes <c>""</c>. If you want explicit missing categories,
        ''' recode missing values to a sentinel category (e.g., "(Missing)") before calling this method.
        ''' </para>
        ''' </remarks>
        Public Sub DataMultiple(x(,) As String, strVarnames() As String)
            DataMultiple(x, strVarnames, CancellationToken.None)
        End Sub

        Public Sub DataMultiple(x(,) As String, strVarnames() As String, cancellation As CancellationToken,
                                Optional maximumIndicatorPositions As Integer = Integer.MaxValue,
                                Optional maximumBurtPositions As Integer = Integer.MaxValue)
            ClearFit()
            pData = Nothing
            pDesignMatrix = Nothing
            pBurtTable = Nothing
            pRowNames = Nothing
            pColNames = Nothing
            pVarNamesToPresent = Nothing
            cancellation.ThrowIfCancellationRequested()
            pbMultiple = True
            pDataMultiple = x
            pVarNames = strVarnames

            Try
                CreateCrossTab(cancellation, maximumIndicatorPositions, maximumBurtPositions)
                CreateDesignMatrix(cancellation)
                CreateBurtTable(cancellation)
                cancellation.ThrowIfCancellationRequested()
                pData = pDesignMatrix
                pR = pDesignMatrix.GetUpperBound(0) + 1
                pC = pDesignMatrix.GetUpperBound(1) + 1
            Catch
                pDesignMatrix = Nothing
                pBurtTable = Nothing
                pRowNames = Nothing
                pColNames = Nothing
                pVarNamesToPresent = Nothing
                Throw
            Finally
                pDataMultiple = Nothing
                pIndCatIdx = Nothing
                pCrossTab.Clear()
                pLevels.Clear()
            End Try
        End Sub

        'Get Values
        ''' <summary>Gets the Burt table <c>B</c> (MCA only).</summary>
        ''' <remarks>
        ''' <para>Size: <c>K×K</c> where K is the total number of category levels across all variables.</para>
        ''' <para>Diagonal blocks contain per-variable category frequencies; off-diagonals are pairwise cross-tabs.</para>
        ''' </remarks>
        ReadOnly Property BurtTable() As Integer(,)
            Get
                Return pBurtTable
            End Get
        End Property

        ''' <summary>Gets the indicator/design matrix <c>Z</c> used for MCA computation.</summary>
        ''' <remarks>
        ''' <para>Size: <c>N×K</c> (N individuals, K categories). Each row has one active category per variable.</para>
        ''' <para>Built by <see cref="CreateDesignMatrix"/> and stored as <c>Integer(,)</c> with entries 0/1.</para>
        ''' </remarks>
        ReadOnly Property DesignMatrix() As Integer(,)
            Get
                Return pDesignMatrix
            End Get
        End Property

        ''' <summary>Gets variable names aligned with the stacked category list for Burt-table presentation.</summary>
        ''' <remarks>
        ''' Each category row/column can be associated back to its originating variable using this expanded name array.
        ''' </remarks>
        ReadOnly Property BurtVarNames() As String()
            Get
                Return pVarNamesToPresent
            End Get
        End Property

        ''' <summary>Gets labels for columns (CA columns or MCA categories).</summary>
        ReadOnly Property ColumNames() As String()
            Get
                Return pColNames
            End Get
        End Property

        ''' <summary>Gets labels for rows (CA rows or MCA individuals).</summary>
        Public Function CategoryVariableIndices() As Integer()
            If Not pbMultiple OrElse pBurtTable Is Nothing Then Return Array.Empty(Of Integer)()
            Dim result(pCatTots.Last() - 1) As Integer
            Dim category As Integer = 0
            For variable = 0 To pCatTots.Length - 1
                While category < pCatTots(variable)
                    result(category) = variable
                    category += 1
                End While
            Next
            Return result
        End Function

        Public Shared Function NormalizeCategory(value As String) As String
            Return If(value, String.Empty).Trim()
        End Function

        ReadOnly Property rowNames() As String()
            Get
                Return pRowNames
            End Get
        End Property

        ''' <summary>Gets whether this object represents a multiple correspondence analysis.</summary>
        Public ReadOnly Property IsMultiple As Boolean
            Get
                Return pbMultiple
            End Get
        End Property

        ''' <summary>Gets the number of factor axes currently available.</summary>
        Public ReadOnly Property FactorCount As Integer
            Get
                If pRowFactors Is Nothing Then Return 0
                Return pRowFactors.GetUpperBound(1) + 1
            End Get
        End Property

        ''' <summary>Gets the number of stored directions resolved by the exact-margin fit.</summary>
        Public ReadOnly Property ResolvedFactorCount As Integer
            Get
                Return pResolvedFactorCount.GetValueOrDefault()
            End Get
        End Property

        Friend ReadOnly Property HasResolvedRank As Boolean
            Get
                Return pResolvedFactorCount.HasValue
            End Get
        End Property

        ''' <summary>Gets principal inertias (eigenvalues) for each axis, sorted descending.</summary>
        ''' <remarks>
        ''' <para>Computed as <c>λₖ = σₖ²</c>, where <c>σₖ</c> are singular values of the standardized residual matrix.</para>
        ''' <para>Total inertia is <c>Σₖ λₖ</c>, equal to the chi-square statistic divided by the grand total.</para>
        ''' </remarks>
        ReadOnly Property Eigenvalues() As Double()
            Get
                Return pEigenvalues
            End Get
        End Property

        ''' <summary>Gets percent and cumulative percent inertia per axis.</summary>
        ''' <remarks>
        ''' <para>Column 0: <c>100·λₖ/Σλ</c>. Column 1: cumulative sum of Column 0.</para>
        ''' </remarks>
        ReadOnly Property Percents() As Double(,)
            Get
                Dim tmp(pDim, 1) As Double
                Dim tot As Double = pEigenvalues.Sum()
                For i As Integer = 0 To pDim
                    tmp(i, 0) = 100.0 * (pEigenvalues(i) / tot)

                    If i = 0 Then
                        tmp(i, 1) = tmp(i, 0)
                    Else
                        tmp(i, 1) = tmp(i - 1, 1) + tmp(i, 0)
                    End If
                Next
                Return tmp
            End Get
        End Property

        ''' <summary>Gets row masses <c>r</c> (row marginal proportions).</summary>
        ''' <remarks>For CA, <c>rᵢ = Σⱼ Pᵢⱼ</c>.</remarks>
        ReadOnly Property RowMass() As Double()
            Get
                Return pRowTot
            End Get
        End Property

        ''' <summary>Gets column masses <c>c</c> (column marginal proportions).</summary>
        ''' <remarks>For CA, <c>cⱼ = Σᵢ Pᵢⱼ</c>.</remarks>
        ReadOnly Property ColMass() As Double()
            Get
                Return pColTot
            End Get
        End Property

        ''' <summary>Gets principal row coordinates (factor scores) for an axis.</summary>
        ''' <param name="id">Axis index (0-based). If <c>-1</c>, returns Factor 1 (axis 0).</param>
        ''' <returns>Vector of coordinates aligned to <see cref="rowNames"/>.</returns>
        ''' <remarks>
        ''' Principal coordinates are computed as <c>F = D_r^{-1/2} U diag(σ)</c>. Axis signs are arbitrary.
        ''' </remarks>
        ReadOnly Property RowFactors(Optional id As Integer = -1) As Double()
            Get
                If id = -1 Then
                    Return ArrayUtilities.GetColumn(pRowFactors, 0)
                Else
                    Return ArrayUtilities.GetColumn(pRowFactors, id)
                End If
            End Get
        End Property

        ''' <summary>Gets principal column coordinates (factor scores) for an axis.</summary>
        ''' <param name="id">Axis index (0-based). If <c>-1</c>, returns Factor 1 (axis 0).</param>
        ''' <returns>Vector of coordinates aligned to <see cref="ColumNames"/>.</returns>
        ''' <remarks>
        ''' Principal coordinates are computed as <c>G = D_c^{-1/2} V diag(σ)</c>. Axis signs are arbitrary.
        ''' </remarks>
        ReadOnly Property ColFactors(Optional id As Integer = -1) As Double()
            Get
                If id = -1 Then
                    Return ArrayUtilities.GetColumn(pColFactors, 0)
                Else
                    Return ArrayUtilities.GetColumn(pColFactors, id)
                End If
            End Get
        End Property

        ''' <summary>Gets chi-square distances of rows to the centroid.</summary>
        ''' <remarks>
        ''' Distance is computed from row profiles. Rows with larger distances are further from independence.
        ''' </remarks>
        ReadOnly Property RowDistance() As Double()
            Get
                Return pRowDistance
            End Get
        End Property

        ''' <summary>Gets chi-square distances of columns to the centroid.</summary>
        ReadOnly Property ColDistance() As Double()
            Get
                Return pColDistance
            End Get
        End Property

        ''' <summary>Gets row inertias (mass × distance).</summary>
        ''' <remarks>Row inertia: <c>Iᵢ = rᵢ · dᵢ²</c>.</remarks>
        ReadOnly Property RowInertia() As Double()
            Get
                Return pRowInertia
            End Get
        End Property

        ''' <summary>Gets column inertias (mass × distance).</summary>
        ''' <remarks>Column inertia: <c>Iⱼ = cⱼ · dⱼ²</c>.</remarks>
        ReadOnly Property ColInertia() As Double()
            Get
                Return pColInertia
            End Get
        End Property

        ''' <summary>Gets row quality of representation (sum of cos² over computed axes).</summary>
        ReadOnly Property RowQuality() As Double()
            Get
                Return pRowQuality
            End Get
        End Property

        ''' <summary>Gets column quality of representation (sum of cos² over computed axes).</summary>
        ReadOnly Property ColQuality() As Double()
            Get
                Return pColQuality
            End Get
        End Property

        ''' <summary>Gets row cos² (squared correlations) with an axis.</summary>
        ''' <param name="id">Axis index (0-based). If <c>-1</c>, returns cos² for Factor 1.</param>
        ''' <remarks>
        ''' <para><c>cos²ᵢₖ = fᵢₖ² / dᵢ²</c>.</para>
        ''' </remarks>
        ReadOnly Property RowCorr(Optional id As Integer = -1) As Double()
            Get
                If id = -1 Then
                    Return ArrayUtilities.GetColumn(pRowCorr, 0)
                Else
                    Return ArrayUtilities.GetColumn(pRowCorr, id)
                End If
            End Get
        End Property

        ''' <summary>Gets column cos² (squared correlations) with an axis.</summary>
        ''' <param name="id">Axis index (0-based). If <c>-1</c>, returns cos² for Factor 1.</param>
        ReadOnly Property ColCorr(Optional id As Integer = -1) As Double()
            Get
                If id = -1 Then
                    Return ArrayUtilities.GetColumn(pColCorr, 0)
                Else
                    Return ArrayUtilities.GetColumn(pColCorr, id)
                End If
            End Get
        End Property

        ''' <summary>Gets row contributions to an axis.</summary>
        ''' <param name="id">Axis index (0-based). If <c>-1</c>, returns contributions for Factor 1.</param>
        ''' <remarks>
        ''' <para><c>ctrᵢₖ = rᵢ fᵢₖ² / λₖ</c>.</para>
        ''' </remarks>
        ReadOnly Property RowContribution(Optional id As Integer = -1) As Double()
            Get
                If id = -1 Then
                    Return ArrayUtilities.GetColumn(pRowContribution, 0)
                Else
                    Return ArrayUtilities.GetColumn(pRowContribution, id)
                End If
            End Get
        End Property

        ''' <summary>Gets signed column contributions to an axis.</summary>
        ''' <param name="id">Axis index (0-based). If <c>-1</c>, returns signed contributions for Factor 1.</param>
        ''' <remarks>
        ''' Magnitude equals the standard contribution; sign equals the sign of the column coordinate on that axis.
        ''' </remarks>
        ReadOnly Property ColContributionSigned(Optional id As Integer = -1) As Double()
            Get
                If id = -1 Then
                    Return ArrayUtilities.GetColumn(pColContributionSigned, 0)
                Else
                    Return ArrayUtilities.GetColumn(pColContributionSigned, id)
                End If
            End Get
        End Property

        ''' <summary>Gets column contributions to an axis.</summary>
        ''' <param name="id">Axis index (0-based). If <c>-1</c>, returns contributions for Factor 1.</param>
        ''' <remarks><para><c>ctrⱼₖ = cⱼ gⱼₖ² / λₖ</c>.</para></remarks>
        ReadOnly Property ColContribution(Optional id As Integer = -1) As Double()
            Get
                If id = -1 Then
                    Return ArrayUtilities.GetColumn(pColContribution, 0)
                Else
                    Return ArrayUtilities.GetColumn(pColContribution, id)
                End If
            End Get
        End Property

        ''' <summary>Gets row angles (degrees) to an axis.</summary>
        ''' <param name="id">Axis index (0-based). If <c>-1</c>, returns angles for Factor 1.</param>
        ''' <remarks>Angle is <c>acos(sqrt(cos²))</c> expressed in degrees.</remarks>
        ReadOnly Property RowAngle(Optional id As Integer = -1) As Double()
            Get
                If id = -1 Then
                    Return ArrayUtilities.GetColumn(pRowAngle, 0)
                Else
                    Return ArrayUtilities.GetColumn(pRowAngle, id)
                End If
            End Get
        End Property

        ''' <summary>Gets column angles (degrees) to an axis.</summary>
        ''' <param name="id">Axis index (0-based). If <c>-1</c>, returns angles for Factor 1.</param>
        ReadOnly Property ColAngle(Optional id As Integer = -1) As Double()
            Get
                If id = -1 Then
                    Return ArrayUtilities.GetColumn(pColAngle, 0)
                Else
                    Return ArrayUtilities.GetColumn(pColAngle, id)
                End If
            End Get
        End Property

        ''' <summary>Gets row eigenvalue-scaled contributions (ctr × λ) for an axis.</summary>
        ''' <param name="id">Axis index (0-based). If <c>-1</c>, returns values for Factor 1.</param>
        ReadOnly Property RowEigenvalueContrib(Optional id As Integer = -1) As Double()
            Get
                If id = -1 Then
                    Return ArrayUtilities.GetColumn(pRowEigencontrib, 0)
                Else
                    Return ArrayUtilities.GetColumn(pRowEigencontrib, id)
                End If
            End Get
        End Property

        ''' <summary>Gets column eigenvalue-scaled contributions (ctr × λ) for an axis.</summary>
        ''' <param name="id">Axis index (0-based). If <c>-1</c>, returns values for Factor 1.</param>
        ReadOnly Property ColEigenvalueContrib(Optional id As Integer = -1) As Double()
            Get
                If id = -1 Then
                    Return ArrayUtilities.GetColumn(pColEigencontrib, 0)
                Else
                    Return ArrayUtilities.GetColumn(pColEigencontrib, id)
                End If
            End Get
        End Property

        ''' <summary>
        ''' Produces presentation-ready result tables for the current analysis.
        ''' </summary>
        ''' <returns>
        ''' A list of <see cref="ResultTable"/> objects containing:
        ''' <list type="bullet">
        '''   <item><description>Eigenvalues / percent inertia / cumulative inertia</description></item>
        '''   <item><description>Principal coordinates (row and column/category factor scores)</description></item>
        '''   <item><description>Per-axis diagnostics for all available axes: factor scores, cos², contributions, angles, and axis-inertia contributions</description></item>
        '''   <item><description>Optional MCA tables such as the Burt table</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' Call <see cref="Calculate"/> before calling this method.
        ''' The returned <see cref="ResultTable"/> objects are designed to be stacked/merged and exported (e.g., to Excel).
        ''' </para>
        ''' <para>
        ''' <b>Axis indexing:</b> table headings are human-readable (“Axis 1”, “Axis 2”, …) while internal arrays remain 0-based
        ''' (Factor 1 = index 0, Factor 2 = index 1, etc.).
        ''' </para>
        ''' <para>
        ''' <b>Terminology:</b> the diagnostic column labeled <c>Cos²</c> contains squared cosines, not raw correlations.
        ''' The column labeled <c>Axis Inertia Contribution</c> contains contribution × eigenvalue for the current axis.
        ''' </para>
        ''' </remarks>
        Public Function wrapResults() As List(Of ResultTable)
            Return EnumerateResultTables().ToList()
        End Function

        Friend Iterator Function EnumerateResultTables() As IEnumerable(Of ResultTable)
            Dim t = New ResultTable
            Dim axesAvail As Integer = Me.Eigenvalues.GetUpperBound(0) + 1
            Dim percentages = Me.Percents

            If Me.pbMultiple Then
                'Burt table
                t.AddTitle("Burt Table")
                t.AddHeaderTopRow(New String() {"Variable", ""}.Concat(Me.BurtVarNames).ToArray())
                t.AddHeaderTopRow(New String() {"", "Category"}.Concat(Me.rowNames).ToArray())
                t.AddHeaderLeftRow(Me.BurtVarNames)
                t.AddHeaderLeftRow(Me.rowNames)
                t.SetBody(Me.BurtTable)
                Yield t

                'Eigenvalues
                t = New ResultTable
                t.AddHeaderTopRow({"Factor #", "Axis Inertia Contribution", "Percent", "Percent Cumulative"})
                Dim o(Me.Eigenvalues.GetUpperBound(0), 3) As Object
                For i = 0 To Me.Eigenvalues.GetUpperBound(0)
                    o(i, 0) = i + 1
                    o(i, 1) = Me.Eigenvalues(i)
                    o(i, 2) = percentages(i, 0)
                    o(i, 3) = percentages(i, 1)
                Next
                t.AddTitle("Axis Inertia Contribution")
                t.SetBody(o)
                Yield t

                'Principal Coordinates for Columns/Rows
                t = New ResultTable
                t.AddTitle("Principal Coordinates for Columns/Rows")
                t.AddHeaderLeftRow(Me.BurtVarNames)
                t.AddHeaderLeftRow(Me.rowNames)
                t.AddHeaderTopRow({"Variable", "Category", "Quality", "Mass", "Distance", "Inertia"})
                Dim tmp(Me.pC - 1, 3) As Object
                For i = 0 To Me.pC - 1
                    tmp(i, 0) = Me.ColQuality(i)
                    tmp(i, 1) = Me.ColMass(i)
                    tmp(i, 2) = Me.ColDistance(i)
                    tmp(i, 3) = Me.ColInertia(i)
                Next
                t.SetBody(tmp)
                Yield t

                'Axis diagnostics for categories / columns
                For axisIdx As Integer = 0 To axesAvail - 1
                    t = New ResultTable
                    t.AddTitle("Axis " & Convert.ToString(axisIdx + 1, Globalization.CultureInfo.CurrentCulture))
                    t.AddHeaderLeftRow(Me.BurtVarNames)
                    t.AddHeaderLeftRow(Me.rowNames)
                    t.AddHeaderTopRow({"Variable", "Category", "Factor", "Cos²", "Contribution", "Angle", "Axis Inertia Contribution"})

                    Dim tmpAxis = AxisTable(Me.ColFactors(axisIdx), Me.ColCorr(axisIdx), Me.ColContribution(axisIdx),
                        Me.ColAngle(axisIdx), Me.ColEigenvalueContrib(axisIdx))

                    t.SetBody(tmpAxis)
                    Yield t
                Next

            Else

                'Eigenvalues
                t.AddHeaderTopRow({"Factor #", "Axis Inertia Contribution", "Percent", "Percent Cumulative"})
                Dim o(Me.Eigenvalues.GetUpperBound(0), 3) As Object
                For i = 0 To Me.Eigenvalues.GetUpperBound(0)
                    o(i, 0) = i + 1
                    o(i, 1) = Me.Eigenvalues(i)
                    o(i, 2) = percentages(i, 0)
                    o(i, 3) = percentages(i, 1)
                Next
                t.AddTitle("Axis Inertia Contribution")
                t.SetBody(o)
                Yield t

                'Principal Coordinates for Rows
                t = New ResultTable
                t.AddTitle("Principal Coordinates for Rows")
                t.AddHeaderLeftRow(Me.rowNames)
                t.AddHeaderTopRow({"Row Name", "Quality", "Mass", "Distance", "Inertia"})
                Dim tmp(Me.pR - 1, 3) As Object
                For i = 0 To Me.pR - 1
                    tmp(i, 0) = Me.RowQuality(i)
                    tmp(i, 1) = Me.RowMass(i)
                    tmp(i, 2) = Me.RowDistance(i)
                    tmp(i, 3) = Me.RowInertia(i)
                Next
                t.SetBody(tmp)
                Yield t

                'Axis diagnostics for rows
                For axisIdx As Integer = 0 To axesAvail - 1
                    t = New ResultTable
                    t.AddTitle("Axis " & Convert.ToString(axisIdx + 1, Globalization.CultureInfo.CurrentCulture))
                    t.AddHeaderLeftRow(Me.rowNames)
                    t.AddHeaderTopRow({"Row Name", "Factor", "Cos²", "Contribution", "Angle", "Axis Inertia Contribution"})

                    Dim tmpAxis = AxisTable(Me.RowFactors(axisIdx), Me.RowCorr(axisIdx), Me.RowContribution(axisIdx),
                        Me.RowAngle(axisIdx), Me.RowEigenvalueContrib(axisIdx))

                    t.SetBody(tmpAxis)
                    Yield t
                Next

                'Principal Coordinates for Columns
                t = New ResultTable
                t.AddTitle("Principal Coordinates for Columns")
                t.AddHeaderLeftRow(Me.ColumNames)
                t.AddHeaderTopRow({"Column Name", "Quality", "Mass", "Distance", "Inertia"})
                Dim tmp4(Me.pC - 1, 3) As Object
                For i = 0 To Me.pC - 1
                    tmp4(i, 0) = Me.ColQuality(i)
                    tmp4(i, 1) = Me.ColMass(i)
                    tmp4(i, 2) = Me.ColDistance(i)
                    tmp4(i, 3) = Me.ColInertia(i)
                Next
                t.SetBody(tmp4)
                Yield t

                'Axis diagnostics for columns
                For axisIdx As Integer = 0 To axesAvail - 1
                    t = New ResultTable
                    t.AddTitle("Axis " & Convert.ToString(axisIdx + 1, Globalization.CultureInfo.CurrentCulture))
                    t.AddHeaderLeftRow(Me.ColumNames)
                    t.AddHeaderTopRow({"Column Name", "Factor", "Cos²", "Contribution", "Angle", "Axis Inertia Contribution"})

                    Dim tmpAxis = AxisTable(Me.ColFactors(axisIdx), Me.ColCorr(axisIdx), Me.ColContribution(axisIdx),
                        Me.ColAngle(axisIdx), Me.ColEigenvalueContrib(axisIdx))

                    t.SetBody(tmpAxis)
                    Yield t
                Next
            End If
        End Function

        Private Shared Function AxisTable(factors As Double(), corr As Double(), contributions As Double(),
                                          angles As Double(), inertiaContributions As Double()) As Object(,)
            Dim cells(factors.Length - 1, 4) As Object
            For i = 0 To factors.Length - 1
                cells(i, 0) = factors(i)
                cells(i, 1) = corr(i)
                cells(i, 2) = contributions(i)
                cells(i, 3) = angles(i)
                cells(i, 4) = inertiaContributions(i)
            Next
            Return cells
        End Function

        ''' <summary>
        ''' Computes CA/MCA factors, inertias, and diagnostics for the currently loaded data.
        ''' </summary>
        ''' <remarks>
        ''' <para><b>Computation steps</b></para>
        ''' <list type="number">
        '''   <item><description>Compute proportions <c>P = N / ΣN</c> from the current count matrix (<c>pData</c>).</description></item>
        '''   <item><description>Compute masses <c>r</c> and <c>c</c> (row/column marginals).</description></item>
        '''   <item><description>Center against independence and standardize: <c>S = D_r^{-1/2}(P - r cᵀ)D_c^{-1/2}</c>.</description></item>
        '''   <item><description>SVD: <c>S = U diag(σ) Vᵀ</c>, sorted in descending <c>σ</c>.</description></item>
        '''   <item><description>Coordinates: <c>F = D_r^{-1/2}U diag(σ)</c>, <c>G = D_c^{-1/2}V diag(σ)</c>.</description></item>
        '''   <item><description>Eigenvalues: <c>λₖ = σₖ²</c>. Percent inertia is <c>100·λₖ/Σλ</c>.</description></item>
        '''   <item><description>Distances (chi-square): based on deviations of row/column profiles from the marginals.</description></item>
        '''   <item><description>Diagnostics:
        '''     <list type="bullet">
        '''       <item><description><b>Cos²</b> (a.k.a. squared correlations): <c>cos²ᵢₖ = fᵢₖ² / dᵢ²</c></description></item>
        '''       <item><description><b>Contributions</b>: <c>ctrᵢₖ = rᵢ fᵢₖ² / λₖ</c> (analogous for columns)</description></item>
        '''       <item><description><b>Angles</b>: <c>acos(sqrt(cos²))</c> in degrees</description></item>
        '''       <item><description><b>Quality</b>: sum of cos² over the displayed low-dimensional map (Axis 1 + Axis 2 where available)</description></item>
        '''     </list>
        '''   </description></item>
        ''' </list>
        '''
        ''' <para><b>Axis indexing</b></para>
        ''' <para>
        ''' Internally, axes are 0-based: Factor 1 is index 0, Factor 2 is index 1, etc.
        ''' Public accessors such as <see cref="RowFactors"/> and <see cref="ColFactors"/> follow the same convention.
        ''' </para>
        '''
        ''' <para><b>Numerical notes</b></para>
        ''' <list type="bullet">
        '''   <item><description>Zero or extremely small masses (rare categories) can cause unstable scaling via <c>D^{-1/2}</c>.</description></item>
        '''   <item><description>Axis signs are arbitrary (see class remarks). A sign flip does not change any squared diagnostic.</description></item>
        ''' </list>
        ''' </remarks>
        ''' <exception cref="InvalidOperationException">
        ''' Thrown if there are not enough dimensions to compute at least one axis.
        ''' </exception>
        Public Sub Calculate()
            Calculate(CancellationToken.None, exactMargins:=False)
        End Sub

        ''' <summary>Fits the indicator/contingency model with exact integer marginal residuals
        ''' before standardizing in floating point.</summary>
        Public Sub CalculatePortable(cancellation As CancellationToken)
            Calculate(cancellation, exactMargins:=True)
        End Sub

        Friend Sub CalculatePortable(cancellation As CancellationToken, progress As Action(Of Integer))
            Calculate(cancellation, exactMargins:=True, progress:=progress)
        End Sub

        Private Sub Calculate(cancellation As CancellationToken, exactMargins As Boolean,
                              Optional progress As Action(Of Integer) = Nothing)
            ClearFit()
            Try
                Fit(cancellation, exactMargins, progress)
            Catch
                ClearFit()
                Throw
            End Try
        End Sub

        Private Sub ClearFit()
            pEigenvalues = Nothing
            pResolvedFactorCount = Nothing
            pRowFactors = Nothing
            pColFactors = Nothing
            pRowTot = Nothing
            pColTot = Nothing
            pRowDistance = Nothing
            pColDistance = Nothing
            pRowInertia = Nothing
            pColInertia = Nothing
            pRowCorr = Nothing
            pColCorr = Nothing
            pRowQuality = Nothing
            pColQuality = Nothing
            pRowContribution = Nothing
            pColContribution = Nothing
            pColContributionSigned = Nothing
            pRowAngle = Nothing
            pColAngle = Nothing
            pRowEigencontrib = Nothing
            pColEigencontrib = Nothing
        End Sub

        Private Shared Function Nonfinite(value As Double) As Boolean
            Return Double.IsNaN(value) OrElse Double.IsInfinity(value)
        End Function

        Private Shared Function ResidualNumerator(count As Integer, total As Long, rowTotal As Long, columnTotal As Long) As Double
            ' All factors are nonnegative and no factor exceeds the grand total.
            ' Subtract the products in the same integer arithmetic before rounding.
            If total <= Integer.MaxValue Then Return CDbl(CLng(count) * total - rowTotal * columnTotal)
            Return CDbl(New BigInteger(count) * total - New BigInteger(rowTotal) * columnTotal)
        End Function

        Private Sub Fit(cancellation As CancellationToken, exactMargins As Boolean, progress As Action(Of Integer))
            cancellation.ThrowIfCancellationRequested()
            If pData Is Nothing Then Throw New InvalidOperationException("Load correspondence data before calculation.")
            ' Compute all available CA/MCA axes internally.
            Dim axesToCompute As Integer = pDim + 1

            ' For the overview "Quality" field, keep the traditional interpretation:
            ' quality of representation in the displayed low-dimensional map.
            ' In practice this means Axis 1 + Axis 2 when available.
            Dim axesForDisplayedQuality As Integer = Math.Min(2, axesToCompute)

            If axesToCompute < 1 Then
                CoreServices.Errors.LogAndThrow(New InvalidOperationException("Not enough dimensions for correspondence analysis."))
            End If

            Dim useReducedFit = exactMargins AndAlso CDbl(pR) * pC * pC >= ReducedFitWorkThreshold
            If useReducedFit AndAlso pbMultiple AndAlso pCatTots.Length = 1 AndAlso TryFitSingleVariable(cancellation, progress) Then
                cancellation.ThrowIfCancellationRequested()
                CompleteDiagnostics(axesToCompute, Math.Min(axesForDisplayedQuality, pResolvedFactorCount.Value), cancellation, progress)
                Return
            End If

            Dim prop(,) As Double = Nothing
            Dim rowScale(pR - 1) As Double, columnScale(pC - 1) As Double
            ReDim pRowTot(pR - 1), pColTot(pC - 1)
            Dim rowCounts As Long() = Nothing, columnCounts As Long() = Nothing
            Dim total As Long
            If exactMargins Then
                ReDim rowCounts(pR - 1), columnCounts(pC - 1)
                For i = 0 To pR - 1
                    cancellation.ThrowIfCancellationRequested()
                    For j = 0 To pC - 1
                        Dim count = pData(i, j)
                        If count < 0 Then Throw New ArgumentException("Correspondence counts cannot be negative.")
                        rowCounts(i) += count
                        columnCounts(j) += count
                        total += count
                    Next
                    ReportWork(progress, i + 1, pR, 0, 12)
                Next
                If rowCounts.Any(Function(n) n = 0) OrElse columnCounts.Any(Function(n) n = 0) Then
                    Throw New ArgumentException("Correspondence analysis requires positive row and column margins.")
                End If
                For i = 0 To pR - 1
                    pRowTot(i) = rowCounts(i) / CDbl(total)
                Next
                For j = 0 To pC - 1
                    pColTot(j) = columnCounts(j) / CDbl(total)
                Next
            Else
                ReDim prop(pR - 1, pC - 1)
                Dim tot As Double = Sum2D(pData)
                For i = 0 To pR - 1
                    cancellation.ThrowIfCancellationRequested()
                    For j = 0 To pC - 1
                        prop(i, j) = pData(i, j) / tot
                        pRowTot(i) += prop(i, j)
                        pColTot(j) += prop(i, j)
                    Next
                Next
            End If

            For i As Integer = 0 To pR - 1
                rowScale(i) = 1.0 / Math.Sqrt(pRowTot(i))
            Next
            For j As Integer = 0 To pC - 1
                columnScale(j) = 1.0 / Math.Sqrt(pColTot(j))
            Next

            ' Legacy callers could send invalid margins. Keep the dense IEEE evaluation
            ' for those inputs so their existing failure behavior remains at the same boundary.
            Dim nonfiniteScale = rowScale.Any(AddressOf Nonfinite) OrElse columnScale.Any(AddressOf Nonfinite)
            Dim rowDiagonal(,) As Double = Nothing, columnDiagonal(,) As Double = Nothing
            If nonfiniteScale Then
                rowDiagonal = MatrixDecompositionCore.DiagonalMatrixFromVector(rowScale)
                columnDiagonal = MatrixDecompositionCore.DiagonalMatrixFromVector(columnScale)
            End If
            Dim scaledMat(pR - 1, pC - 1) As Double
            For i As Integer = 0 To pR - 1
                cancellation.ThrowIfCancellationRequested()
                For j As Integer = 0 To pC - 1
                    If exactMargins Then
                        Dim numerator = ResidualNumerator(pData(i, j), total, rowCounts(i), columnCounts(j))
                        scaledMat(i, j) = numerator / (CDbl(total) * Math.Sqrt(CDbl(rowCounts(i)) * columnCounts(j)))
                    Else
                        Dim residual = prop(i, j) - (pRowTot(i) * pColTot(j))
                        scaledMat(i, j) = If(nonfiniteScale, residual, rowScale(i) * residual * columnScale(j))
                    End If
                Next
                ReportWork(progress, i + 1, pR, 12, 12)
            Next
            If nonfiniteScale Then
                scaledMat = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Multiply(rowDiagonal, scaledMat), columnDiagonal)
            End If

            'Do the SVD
            'Given a matrix a(1:m,1:n), this routine computes its singular value decomposition, A = U * W * V ^t .
            'The matrix U replaces A on output. The diagonal matrix of singular values W is output as a vector w(1:n).
            'The matrix V (not the transpose V T ) is output as V(1:n,1:n).

            'Do the computation for Rows ------------------------------------------------------------------
            Dim representatives As Integer() = Nothing, groupByRow As Integer() = Nothing
            Dim groupCounts As Integer() = Nothing
            Dim fitMatrix = scaledMat
            If useReducedFit AndAlso Not pbMultiple AndAlso pR > pC AndAlso
                TryGroupCountRows(representatives, groupByRow, groupCounts, cancellation) Then
                ReDim fitMatrix(representatives.Length - 1, pC - 1)
                For group = 0 To representatives.Length - 1
                    cancellation.ThrowIfCancellationRequested()
                    ' The weighted representative contributes the same outer product
                    ' to S-transpose * S as all identical standardized rows.
                    Dim scale = Math.Sqrt(groupCounts(group))
                    For j = 0 To pC - 1
                        fitMatrix(group, j) = scale * scaledMat(representatives(group), j)
                    Next
                Next
            End If
            progress?.Invoke(32)
            Dim svdProgress As Action(Of Integer) = Nothing
            If progress IsNot Nothing Then svdProgress = Sub(value) progress(32 + value)
            Dim svd = MatrixDecompositionCore.DecomposeSvd(fitMatrix, cancellation, svdProgress)

            'We need to reorder Factor based on the Eigenvalues (largest -> smallest)
            Dim Ordr(svd.SingularValues.Length - 1) As Integer
            For k As Integer = 0 To Ordr.Length - 1
                Ordr(k) = k
            Next

            Dim Wtemp() As Double = CType(svd.SingularValues.Clone(), Double())
            Array.Sort(Wtemp, Ordr)   'ascending
            Array.Reverse(Wtemp)      'descending
            Array.Reverse(Ordr)

            If exactMargins Then
                Dim rankTolerance = Math.Max(pR, pC) * 2.2204460492503131E-16R * Wtemp(0)
                Dim resolved = 0
                While resolved < axesToCompute AndAlso Wtemp(resolved) > rankTolerance
                    resolved += 1
                End While
                pResolvedFactorCount = resolved
                axesForDisplayedQuality = Math.Min(axesForDisplayedQuality, resolved)
                If representatives IsNot Nothing Then
                    ' A reduced matrix has no additional resolved vectors. Retain the
                    ' existing output shape with exact zero inertia on its null axes.
                    For k = resolved To pDim
                        Wtemp(k) = 0.0R
                    Next
                End If
            End If

            Dim legacyFactors(,) As Double = Nothing
            If nonfiniteScale Then
                legacyFactors = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Multiply(rowDiagonal, svd.U), svd.SingularValueMatrix)
            End If
            '0-based axes: axis 0 stored in column 0
            ReDim pRowFactors(pR - 1, pDim)
            For k As Integer = 0 To pDim
                cancellation.ThrowIfCancellationRequested()
                Dim vectorIndex = Ordr(k)
                If exactMargins AndAlso Wtemp(k) = 0.0R Then Continue For
                If representatives IsNot Nothing Then
                    Dim coordinates(representatives.Length - 1) As Double
                    For group = 0 To representatives.Length - 1
                        Dim row = representatives(group)
                        Dim score As Double = 0.0R
                        For j = 0 To pC - 1
                            score += scaledMat(row, j) * svd.V(j, vectorIndex)
                        Next
                        coordinates(group) = If(score = 0.0R, 0.0R, rowScale(row) * score)
                    Next
                    For row = 0 To pR - 1
                        pRowFactors(row, k) = coordinates(groupByRow(row))
                    Next
                Else
                    For r As Integer = 0 To pR - 1
                        If exactMargins Then
                            ' Project onto the fitted right singular direction using S·V = U·Σ.
                            ' This keeps both populations paired even when the iterative left
                            ' accumulation loses the corresponding vector for an exact tie.
                            Dim coordinate As Double = 0.0R
                            For j = 0 To pC - 1
                                coordinate += scaledMat(r, j) * svd.V(j, vectorIndex)
                            Next
                            pRowFactors(r, k) = rowScale(r) * coordinate
                        Else
                            pRowFactors(r, k) = If(nonfiniteScale, legacyFactors(r, vectorIndex), rowScale(r) * svd.U(r, vectorIndex) * Wtemp(k))
                        End If
                        If pRowFactors(r, k) = 0.0R Then pRowFactors(r, k) = 0.0R
                    Next
                End If
                ReportWork(progress, k + 1, If(representatives Is Nothing, axesToCompute, pResolvedFactorCount.Value), 64, 15)
            Next
            progress?.Invoke(80)

            'Get Eigenvalues (standard CA on the centered matrix): eigenvalue_k = singularValue_k^2
            ReDim pEigenvalues(pDim)
            For k As Integer = 0 To pDim
                pEigenvalues(k) = Wtemp(k) * Wtemp(k)
            Next


            'Do the computation for Columns ---------------------------------------------------------------
            If nonfiniteScale Then
                legacyFactors = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Multiply(columnDiagonal, svd.V), svd.SingularValueMatrix)
            End If
            'ReDim factors the same way as rows: axis 0 stored in column 0
            ReDim pColFactors(pC - 1, pDim)
            For k As Integer = 0 To pDim
                For j As Integer = 0 To pC - 1
                    pColFactors(j, k) = If(nonfiniteScale, legacyFactors(j, Ordr(k)), columnScale(j) * svd.V(j, Ordr(k)) * Wtemp(k))
                    If pColFactors(j, k) = 0.0R Then pColFactors(j, k) = 0.0R
                Next
            Next


            'Compute Distance
            ReDim pRowDistance(pR - 1)
            For i As Integer = 0 To pR - 1
                cancellation.ThrowIfCancellationRequested()
                For j As Integer = 0 To pC - 1
                    If exactMargins Then
                        pRowDistance(i) += scaledMat(i, j) ^ 2 / pRowTot(i)
                    Else
                        pRowDistance(i) += (1.0 / pColTot(j)) * (prop(i, j) / pRowTot(i) - pColTot(j)) ^ 2
                    End If
                Next
            Next
            'Compute Distance
            ReDim pColDistance(pC - 1)
            For i As Integer = 0 To pC - 1
                cancellation.ThrowIfCancellationRequested()
                For j As Integer = 0 To pR - 1
                    If exactMargins Then
                        pColDistance(i) += scaledMat(j, i) ^ 2 / pColTot(i)
                    Else
                        pColDistance(i) += (1.0 / pRowTot(j)) * (prop(j, i) / pColTot(i) - pRowTot(j)) ^ 2
                    End If
                Next
            Next

            progress?.Invoke(88)
            CompleteDiagnostics(axesToCompute, axesForDisplayedQuality, cancellation, progress)
        End Sub

        Private Shared Sub ReportWork(progress As Action(Of Integer), completed As Integer, total As Integer,
                                      fromPercent As Integer, span As Integer)
            If progress Is Nothing Then Return
            Dim current = CInt((CLng(completed) * span) \ total)
            If current > (CLng(completed - 1) * span) \ total Then progress(fromPercent + current)
        End Sub

        Private Function TryFitSingleVariable(cancellation As CancellationToken, progress As Action(Of Integer)) As Boolean
            Dim rowCategory(pR - 1) As Integer, counts(pC - 1) As Integer
            ' The public indicator getter exposes the actual matrix. Verify that each
            ' row is still one-hot before substituting the closed-form decomposition.
            For row = 0 To pR - 1
                cancellation.ThrowIfCancellationRequested()
                Dim category = -1
                For column = 0 To pC - 1
                    Dim entry = pData(row, column)
                    If entry = 0 Then Continue For
                    If entry <> 1 OrElse category >= 0 Then Return False
                    category = column
                Next
                If category < 0 Then Return False
                rowCategory(row) = category
                counts(category) += 1
            Next
            If counts.Any(Function(count) count = 0) Then Return False
            progress?.Invoke(24)

            ReDim pEigenvalues(pDim), pColFactors(pC - 1, pDim), pColDistance(pC - 1), pColTot(pC - 1)
            ReDim pRowFactors(pR - 1, pDim), pRowDistance(pR - 1), pRowTot(pR - 1)
            For category = 0 To pC - 1
                pColTot(category) = counts(category) / CDbl(pR)
                pColDistance(category) = (pR - counts(category)) / CDbl(counts(category))
            Next

            ' For one variable, the standardized indicator cross-product is the
            ' projector I - sqrt(c)*sqrt(c)^T. The nonconstant axes have unit
            ' inertia. Weighted Helmert contrasts give a deterministic basis
            ' orthonormal in c, in the established category order.
            Dim prefixCount = counts(0)
            For axis = 0 To pC - 2
                cancellation.ThrowIfCancellationRequested()
                Dim nextCount = counts(axis + 1)
                Dim mergedCount = prefixCount + nextCount
                Dim left = Math.Sqrt(CDbl(pR) * nextCount / (CDbl(prefixCount) * mergedCount))
                For category = 0 To axis
                    pColFactors(category, axis) = left
                Next
                pColFactors(axis + 1, axis) = -Math.Sqrt(CDbl(pR) * prefixCount / (CDbl(nextCount) * mergedCount))
                pEigenvalues(axis) = 1.0R
                prefixCount = mergedCount
                ReportWork(progress, axis + 1, pC - 1, 24, 40)
            Next
            pResolvedFactorCount = pC - 1

            ' Each observation has its active category's coordinates and distance.
            ' Keep the original N-by-K diagnostic shapes and explicit null axis.
            For row = 0 To pR - 1
                cancellation.ThrowIfCancellationRequested()
                Dim active = rowCategory(row)
                pRowTot(row) = 1.0R / pR
                pRowDistance(row) = pColDistance(active)
                For axis = 0 To pDim
                    pRowFactors(row, axis) = pColFactors(active, axis)
                Next
                ReportWork(progress, row + 1, pR, 64, 24)
            Next
            Return True
        End Function

        Private Function TryGroupCountRows(ByRef representatives As Integer(), ByRef groups As Integer(),
                                           ByRef groupCounts As Integer(), cancellation As CancellationToken) As Boolean
            ' Attempt this only when profile compression can make the decomposition
            ' substantially smaller. Hash matches are confirmed against every count.
            Dim maximumGroups = Math.Min(pR \ 2, pC \ 2)
            Dim candidates As New Dictionary(Of Integer, List(Of Integer))
            Dim firstRows As New List(Of Integer), counts As New List(Of Integer)
            Dim rowGroups(pR - 1) As Integer
            For row = 0 To pR - 1
                cancellation.ThrowIfCancellationRequested()
                Dim fingerprint As Long = 0L
                For column = 0 To pC - 1
                    fingerprint = (31L * fingerprint + pData(row, column)) And Integer.MaxValue
                Next
                Dim bucket As List(Of Integer) = Nothing
                If Not candidates.TryGetValue(CInt(fingerprint), bucket) Then
                    bucket = New List(Of Integer)
                    candidates.Add(CInt(fingerprint), bucket)
                End If
                Dim matched = -1
                For Each group In bucket
                    Dim column = 0
                    While column < pC AndAlso pData(row, column) = pData(firstRows(group), column)
                        column += 1
                    End While
                    If column = pC Then
                        matched = group
                        Exit For
                    End If
                Next
                If matched = -1 Then
                    If firstRows.Count = maximumGroups Then Return False
                    matched = firstRows.Count
                    firstRows.Add(row)
                    counts.Add(0)
                    bucket.Add(matched)
                End If
                rowGroups(row) = matched
                counts(matched) += 1
            Next
            representatives = firstRows.ToArray()
            groups = rowGroups
            groupCounts = counts.ToArray()
            Return True
        End Function

        Private Sub CompleteDiagnostics(axesToCompute As Integer, axesForDisplayedQuality As Integer,
                                        cancellation As CancellationToken, progress As Action(Of Integer))
            ReDim pRowInertia(pR - 1), pRowCorr(pR - 1, axesToCompute - 1), pRowQuality(pR - 1), pRowContribution(pR - 1, axesToCompute - 1)
            ReDim pRowAngle(pR - 1, axesToCompute - 1), pRowEigencontrib(pR - 1, axesToCompute - 1)
            ReDim pColInertia(pC - 1), pColCorr(pC - 1, axesToCompute - 1), pColQuality(pC - 1), pColContribution(pC - 1, axesToCompute - 1)
            ReDim pColAngle(pC - 1, axesToCompute - 1), pColEigencontrib(pC - 1, axesToCompute - 1), pColContributionSigned(pC - 1, axesToCompute - 1)
            'Compute Inertia

            ' Compute per-axis row diagnostics directly from the stored row factors.
            ' Do not call the RowContribution property here, because that property is only
            ' a public accessor over pRowContribution after the arrays have already been built.
            Dim totInertia As Double
            For i As Integer = 0 To pR - 1
                cancellation.ThrowIfCancellationRequested()
                pRowInertia(i) = pRowTot(i) * pRowDistance(i)
                totInertia += pRowInertia(i)
                For j As Integer = 0 To axesToCompute - 1
                    Dim f As Double = pRowFactors(i, j)
                    Dim corr As Double
                    pRowAngle(i, j) = CorrAndAngleFromFactorAndDistance(f, pRowDistance(i), corr)
                    pRowCorr(i, j) = corr

                    ' Row contribution on axis j:  ctr_ij = rowMass_i * factor_ij^2 / eigenvalue_j
                    If pEigenvalues(j) > 0 Then
                        pRowContribution(i, j) = pRowTot(i) * f * f / pEigenvalues(j)
                    Else
                        pRowContribution(i, j) = 0
                    End If

                    ' Overview quality should reflect the displayed 2D map, not the full solution.
                    If j < axesForDisplayedQuality Then pRowQuality(i) += corr
                    pRowEigencontrib(i, j) = pRowContribution(i, j) * pEigenvalues(j)
                Next
                ReportWork(progress, i + 1, pR, 88, 8)
            Next

            For i As Integer = 0 To pR - 1
                pRowInertia(i) /= totInertia
            Next


            'Compute Inertia
            ' Compute per-axis column diagnostics directly from the stored column factors.
            ' Do not call the ColContribution property here, because that property is only
            ' a public accessor over pColContribution after the arrays have already been built.
            totInertia = 0
            For i As Integer = 0 To pC - 1
                cancellation.ThrowIfCancellationRequested()
                pColInertia(i) = pColTot(i) * pColDistance(i)
                totInertia += pColInertia(i)
                For j As Integer = 0 To axesToCompute - 1
                    Dim f As Double = pColFactors(i, j)
                    Dim corr As Double

                    pColAngle(i, j) = CorrAndAngleFromFactorAndDistance(f, pColDistance(i), corr)
                    pColCorr(i, j) = corr

                    ' Column contribution on axis j: ctr_ij = colMass_i * factor_ij^2 / eigenvalue_j
                    If pEigenvalues(j) > 0 Then
                        pColContribution(i, j) = pColTot(i) * f * f / pEigenvalues(j)
                    Else
                        pColContribution(i, j) = 0
                    End If

                    ' Signed contribution keeps the contribution magnitude and the sign of the factor.
                    If f < 0 Then
                        pColContributionSigned(i, j) = -pColContribution(i, j)
                    Else
                        pColContributionSigned(i, j) = pColContribution(i, j)
                    End If

                    ' Overview quality should reflect the displayed 2D map, not the full solution.
                    If j < axesForDisplayedQuality Then pColQuality(i) += corr
                    pColEigencontrib(i, j) = pColContribution(i, j) * pEigenvalues(j)
                Next
                ReportWork(progress, i + 1, pC, 96, 3)
            Next


            For i As Integer = 0 To pC - 1
                pColInertia(i) /= totInertia
            Next
            cancellation.ThrowIfCancellationRequested()
            progress?.Invoke(100)
        End Sub

        ''' <summary>
        ''' Creates the MCA indicator (design) matrix <c>Z</c> using one-hot encoding.
        ''' </summary>
        ''' <remarks>
        ''' <para>
        ''' Produces a 0/1 matrix of size <c>N×K</c> where K is the total number of categories across variables.
        ''' Columns are grouped by variable, and category order within each variable is the deterministic order built by
        ''' <see cref="CreateCrossTab"/> (stored in <c>pLevels</c>).
        ''' </para>
        ''' <para><b>Correctness constraints</b></para>
        ''' <list type="bullet">
        '''   <item><description>Each row should contain exactly Q ones (one active category per variable) if there are no missing values.</description></item>
        '''   <item><description>Global column indices are computed using cumulative offsets (<c>pCatTots</c>).</description></item>
        ''' </list>
        ''' <para><b>Performance note</b></para>
        ''' <para>
        ''' The indicator matrix is typically very sparse. For very large N, consider computing MCA from the Burt table
        ''' and projecting individuals (common in R packages) to avoid materializing <c>Z</c>.
        ''' </para>
        ''' </remarks>
        ''' <exception cref="ArgumentException">
        ''' Thrown if an observed category value is not present in the level map for its variable.
        ''' </exception>
        Private Sub CreateDesignMatrix(cancellation As CancellationToken)
            Dim r As Integer = pDataMultiple.GetUpperBound(0) + 1 ' records
            Dim p As Integer = pDataMultiple.GetUpperBound(1) + 1 ' variables

            If pLevels Is Nothing OrElse pLevels.Count <> p Then
                Throw New InvalidOperationException("CreateDesignMatrix: category levels were not built correctly.")
            End If

            Dim totalCats As Integer = pCatTots(p - 1)
            ReDim pDesignMatrix(r - 1, totalCats - 1)
            ReDim pIndCatIdx(r - 1, p - 1)

            ' Build per-variable map: category -> local index
            Dim arDic As New List(Of Dictionary(Of String, Integer))(p)
            For varIdx As Integer = 0 To p - 1
                Dim dic As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
                Dim levels = pLevels(varIdx)
                For j As Integer = 0 To levels.Length - 1
                    dic(levels(j)) = j
                Next
                arDic.Add(dic)
            Next

            ' Fill design matrix and cache each row/variable global category index
            For i As Integer = 0 To r - 1
                cancellation.ThrowIfCancellationRequested()
                For varIdx As Integer = 0 To p - 1
                    Dim raw = NormalizeCategory(pDataMultiple(i, varIdx))

                    Dim localIdx As Integer
                    If Not arDic(varIdx).TryGetValue(raw, localIdx) Then
                        Throw New ArgumentException($"Unknown category '{raw}' in row {i}, variable '{pVarNames(varIdx)}'.")
                    End If

                    Dim globalIdx As Integer = If(varIdx = 0, localIdx, pCatTots(varIdx - 1) + localIdx)

                    pDesignMatrix(i, globalIdx) = 1
                    pIndCatIdx(i, varIdx) = globalIdx
                Next
            Next
        End Sub

        ''' <summary>
        ''' Computes per-variable category frequencies and a deterministic level ordering (MCA preprocessing).
        ''' </summary>
        ''' <remarks>
        ''' <para>
        ''' For each variable column in <c>pDataMultiple</c>, values are trimmed and grouped to produce
        ''' a frequency dictionary (<c>pCrossTab</c>). The ordered unique values are stored in <c>pLevels</c>.
        ''' </para>
        ''' <para>
        ''' The cumulative category offsets <c>pCatTots</c> are computed so that variable blocks can be addressed
        ''' in the design matrix and Burt table.
        ''' </para>
        ''' </remarks>
        Private Sub CreateCrossTab(cancellation As CancellationToken, maximumIndicatorPositions As Integer,
                                   maximumBurtPositions As Integer)
            Dim p As Integer = pVarNames.GetUpperBound(0) + 1 ' number of variables
            ReDim pCatTots(p - 1)
            Dim rows = pDataMultiple.GetLength(0)
            pR = 0

            For varIdx As Integer = 0 To p - 1
                cancellation.ThrowIfCancellationRequested()
                Dim frequencies As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
                For i As Integer = 0 To rows - 1
                    If (i And 255) = 0 Then cancellation.ThrowIfCancellationRequested()
                    Dim category = NormalizeCategory(pDataMultiple(i, varIdx))
                    Dim frequency As Integer
                    If frequencies.TryGetValue(category, frequency) Then
                        frequencies(category) = frequency + 1
                    Else
                        Dim needed = CLng(pR) + frequencies.Count + 1
                        If needed * needed > maximumBurtPositions OrElse rows * needed > maximumIndicatorPositions Then
                            Throw New ArgumentException("The complete indicator or Burt table exceeds the dense correspondence capacity.")
                        End If
                        frequencies.Add(category, 1)
                    End If
                Next

                'stable order (important for consistent Burt/DesignMatrix/labels)
                Dim levels() As String = frequencies.Keys.OrderBy(Function(s) s).ToArray()

                pCrossTab.Add(frequencies)
                pLevels.Add(levels)

                If varIdx = 0 Then
                    pCatTots(varIdx) = levels.Length
                Else
                    pCatTots(varIdx) = pCatTots(varIdx - 1) + levels.Length
                End If

                pR += levels.Length
            Next

            pC = pR
            pDim = pR - 1

            pRowNames = pLevels.SelectMany(Function(levels) levels).ToArray()
            pColNames = pRowNames
        End Sub

        ''' <summary>
        ''' Builds the Burt table <c>B</c> (MCA summary of all pairwise cross-tabulations).
        ''' </summary>
        ''' <remarks>
        ''' <para>
        ''' The Burt table is a symmetric <c>K×K</c> matrix where each diagonal block contains univariate category
        ''' counts for a variable, and each off-diagonal block contains the contingency table between two variables’ categories.
        ''' </para>
        ''' <para>
        ''' Current implementation fills off-diagonal blocks. With one pass over rows using global category index per variable.
        ''' </para>
        ''' </remarks>
        Private Sub CreateBurtTable(cancellation As CancellationToken)

            Dim p As Integer = pLevels.Count            ' number of variables
            Dim n As Integer = pDataMultiple.GetUpperBound(0) + 1

            ReDim pVarNamesToPresent(pR - 1)
            ReDim pBurtTable(pR - 1, pC - 1) ' square matrix

            ' Fill diagonal counts and expanded variable-name presentation vector
            Dim globalIdx As Integer = 0
            For varIdx As Integer = 0 To p - 1
                For Each key In pLevels(varIdx)
                    pBurtTable(globalIdx, globalIdx) = pCrossTab(varIdx)(key)
                    pVarNamesToPresent(globalIdx) = pVarNames(varIdx)
                    globalIdx += 1
                Next
            Next

            ' Fill off-diagonal blocks in one pass over observations
            For i As Integer = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                For varA As Integer = 0 To p - 1
                    Dim idxA As Integer = pIndCatIdx(i, varA)
                    For varB As Integer = varA + 1 To p - 1
                        Dim idxB As Integer = pIndCatIdx(i, varB)
                        pBurtTable(idxA, idxB) += 1
                        pBurtTable(idxB, idxA) += 1
                    Next
                Next
            Next
        End Sub

        ''' <summary>
        ''' Builds a label vector for plotting, optionally splitting labels across lines.
        ''' </summary>
        ''' <param name="bRow">If true, uses <see cref="rowNames"/>; otherwise uses <see cref="ColumNames"/>.</param>
        ''' <param name="splitChar">Character(s) used to split labels (e.g., <c>vbNewLine</c>).</param>
        ''' <returns>Label array aligned with the plotted point set.</returns>
        Public Function PlotLabels(bRow As Boolean, splitChar As String) As String()

            Dim CatNames() As String, Xlabels() As String

            If bRow Then CatNames = pRowNames Else CatNames = pColNames

            If pbMultiple Then
                ReDim Xlabels(pVarNamesToPresent.GetUpperBound(0))
            Else
                ReDim Xlabels(CatNames.GetUpperBound(0))
            End If

            For i As Integer = 0 To Xlabels.GetUpperBound(0)
                If pbMultiple Then
                    Xlabels(i) = pVarNamesToPresent(i) & ":" & splitChar & CatNames(i)
                Else
                    Xlabels(i) = CatNames(i)
                End If
            Next
            Return Xlabels
        End Function

        ''' <summary>
        ''' Computes the squared cosine (cos²) and the angular representation of a point on a given CA/MCA axis,
        ''' using the point’s factor coordinate and its chi-square distance to the origin.
        ''' </summary>
        ''' <param name="f">
        ''' The factor coordinate of the point on a single axis (e.g., a principal coordinate on axis <c>j</c>).
        ''' In this implementation the factor coordinate is taken from <c>pRowFactors(*, j+1)</c> /
        ''' <c>pColFactors(*, j+1)</c> where axis 1 is stored in column 1.
        ''' </param>
        ''' <param name="dist">
        ''' The (squared) chi-square distance of the point to the origin used by the class (e.g., <c>pRowDistance(i)</c> or
        ''' <c>pColDistance(i)</c>). In standard CA, the distance relates to the profile deviation from independence:
        ''' <para/>
        ''' <c>d_i^2 = Σ_k ( (p_{ik}/r_i - c_k)^2 / c_k )</c> for rows (analogous for columns).
        ''' <para/>
        ''' This class stores a distance-like scalar that is consistent with the internal coordinate scaling and is used
        ''' to compute cos² as <c>cos² = f² / dist</c>.
        ''' </param>
        ''' <param name="corr">
        ''' Output parameter that receives the squared cosine (cos²), sometimes called "quality of representation"
        ''' on this axis. For a point with factor coordinate <c>f</c> and distance <c>dist</c>:
        ''' <para/>
        ''' <c>corr = cos² = f² / dist</c>.
        ''' <para/>
        ''' For numerical stability, <c>corr</c> is clamped to the interval [0,1].
        ''' </param>
        ''' <returns>
        ''' The angle (in degrees) between the point and the axis in the CA/MCA factor space, computed as:
        ''' <para/>
        ''' <c>angle = acos(sqrt(corr)) * 180 / π</c>.
        ''' <para/>
        ''' Special cases:
        ''' <list type="bullet">
        ''' <item>
        ''' <description>
        ''' If <paramref name="dist"/> is zero or non-finite (NaN/∞), the point is effectively at the origin for the
        ''' purposes of cos²/angle. In that case this function defines <paramref name="corr"/> = 0 and returns 0°.
        ''' </description>
        ''' </item>
        ''' <item>
        ''' <description>
        ''' If floating-point rounding produces a slightly out-of-range cos² (e.g., 1.0000000002), the value is clamped
        ''' into [0,1] so that <c>sqrt</c> and <c>acos</c> remain in-domain and never return NaN.
        ''' </description>
        ''' </item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' <b>Mathematical context (CA/MCA).</b>
        ''' In correspondence analysis, the squared cosine of a point on an axis measures the proportion of the point’s
        ''' squared distance to the origin that is explained by that axis. It is commonly used as a quality-of-display measure:
        ''' <c>cos²_{i,j} = (coord_{i,j}²) / (d_i²)</c>.
        ''' </para>
        ''' <para>
        ''' <b>Why this helper exists.</b>
        ''' The raw formula can produce NaN in practice when:
        ''' <list type="bullet">
        ''' <item><description><paramref name="dist"/> is exactly 0 (point at the origin) leading to division by zero.</description></item>
        ''' <item><description><paramref name="dist"/> is extremely small causing overflow/∞.</description></item>
        ''' <item><description>Rounding produces a cos² slightly outside [0,1], making <c>acos(sqrt(cos²))</c> invalid.</description></item>
        ''' </list>
        ''' This method enforces a deterministic, non-NaN output by applying explicit guards and clamping.
        ''' </para>
        ''' <para>
        ''' <b>Implementation note.</b>
        ''' This helper is typically called inside the row/column loops in <c>Calculate()</c> to populate
        ''' <c>pRowCorr</c>/<c>pColCorr</c> and <c>pRowAngle</c>/<c>pColAngle</c>.
        ''' The returned <paramref name="corr"/> value is a cos² (squared cosine), not a raw correlation coefficient.
        ''' </para>
        ''' </remarks>
        Private Shared Function CorrAndAngleFromFactorAndDistance(f As Double, dist As Double, ByRef corr As Double) As Double
            ' Returns angle in degrees. Sets corr = cos².
            ' If dist is 0 (point at origin), define corr=0 and angle=0.
            If dist <= 0 OrElse Double.IsNaN(dist) OrElse Double.IsInfinity(dist) Then
                corr = 0.0
                Return 0.0
            End If

            corr = (f * f) / dist

            ' Clamp due to floating point error (avoid sqrt/acos domain issues)
            If Double.IsNaN(corr) OrElse Double.IsInfinity(corr) Then corr = 0.0
            If corr < 0.0 Then corr = 0.0
            If corr > 1.0 Then corr = 1.0

            Return 180.0 * Math.Acos(Math.Sqrt(corr)) / Math.PI
        End Function
    End Class
End Namespace
