Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.Matrix

Namespace Multivariate

    ''' <summary>
    ''' Specifies whether factor analysis is performed on a correlation matrix or on a covariance matrix.
    ''' </summary>
    Public Enum FactorAnalysisMatrixType
        ''' <summary>
        ''' Standardizes variables to unit variance and analyzes their correlation matrix.
        ''' </summary>
        Correlation = 0

        ''' <summary>
        ''' Centers variables but keeps their original scale and analyzes the covariance matrix.
        ''' </summary>
        Covariance = 1
    End Enum

    ''' <summary>
    ''' Specifies how rows containing missing or non-finite values are handled before factor extraction.
    ''' </summary>
    Public Enum FactorAnalysisMissingValuePolicy
        ''' <summary>
        ''' Stops the analysis as soon as a missing or non-finite value is encountered.
        ''' </summary>
        ErrorOnMissing = 0

        ''' <summary>
        ''' Removes any row containing at least one missing or non-finite value before fitting the model.
        ''' </summary>
        ListwiseDeletion = 1
    End Enum

    ''' <summary>
    ''' Specifies the common-factor extraction algorithm.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' The implementation supports the major extraction families typically offered by standard statistical software
    ''' for exploratory factor analysis on continuous numeric data.
    ''' </para>
    ''' <list type="bullet">
    '''   <item><description><see cref="PrincipalComponents"/> computes component-style loadings from the full analysis matrix.</description></item>
    '''   <item><description><see cref="PrincipalAxis"/> performs iterative principal-axis factoring using reduced diagonals.</description></item>
    '''   <item><description><see cref="MaximumLikelihood"/> estimates uniquenesses by maximizing the Gaussian common-factor likelihood.</description></item>
    '''   <item><description><see cref="GeneralizedLeastSquares"/> minimizes a weighted residual criterion for the common-factor model.</description></item>
    '''   <item><description><see cref="Image"/> extracts factors from the image-correlation structure implied by the inverse correlation matrix.</description></item>
    '''   <item><description><see cref="Alpha"/> performs alpha factoring using iterative communality updates on the correlation scale.</description></item>
    ''' </list>
    ''' </remarks>
    Public Enum FactorAnalysisExtractionMethod
        ''' <summary>
        ''' Extracts factors/components directly from the full analysis matrix using its leading eigenpairs.
        ''' </summary>
        PrincipalComponents = 0

        ''' <summary>
        ''' Performs iterative principal-axis factoring using communalities on the reduced diagonal.
        ''' </summary>
        PrincipalAxis = 1

        ''' <summary>
        ''' Performs maximum-likelihood common-factor extraction.
        ''' </summary>
        MaximumLikelihood = 2

        ''' <summary>
        ''' Performs generalized-least-squares common-factor extraction.
        ''' </summary>
        GeneralizedLeastSquares = 3

        ''' <summary>
        ''' Performs image factor analysis using the image-correlation matrix.
        ''' </summary>
        Image = 4

        ''' <summary>
        ''' Performs alpha factor extraction.
        ''' </summary>
        Alpha = 5
    End Enum

    ''' <summary>
    ''' Specifies how the number of extracted factors is chosen.
    ''' </summary>
    Public Enum FactorAnalysisRetentionMethod
        ''' <summary>
        ''' Uses the exact number supplied through the retention parameter.
        ''' </summary>
        Fixed = 0

        ''' <summary>
        ''' Retains factors whose initial eigenvalue is greater than or equal to the supplied cutoff.
        ''' </summary>
        Eigenvalue = 1

        ''' <summary>
        ''' Retains the smallest number of factors whose cumulative initial variance explained reaches the supplied percentage.
        ''' </summary>
        Variance = 2
    End Enum

    ''' <summary>
    ''' Specifies how starting communalities are initialized for principal-axis factoring.
    ''' </summary>
    Public Enum FactorAnalysisCommunalityInitialization
        ''' <summary>
        ''' Uses squared multiple correlations as the starting communalities.
        ''' </summary>
        SquaredMultipleCorrelation = 0

        ''' <summary>
        ''' Uses the full variable variance on the working analysis scale as the starting communality.
        ''' </summary>
        One = 1
    End Enum

    ''' <summary>
    ''' Specifies the post-extraction rotation applied to the unrotated loading matrix.
    ''' </summary>
    Public Enum FactorAnalysisRotationMethod
        ''' <summary>
        ''' Leaves the factor solution unrotated.
        ''' </summary>
        None = 0

        ''' <summary>
        ''' Applies orthogonal varimax rotation.
        ''' </summary>
        Varimax = 1

        ''' <summary>
        ''' Applies orthogonal quartimax rotation.
        ''' </summary>
        Quartimax = 2

        ''' <summary>
        ''' Applies orthogonal equamax rotation.
        ''' </summary>
        Equamax = 3

        ''' <summary>
        ''' Applies oblique promax rotation after an initial varimax rotation.
        ''' </summary>
        Promax = 4
    End Enum

    ''' <summary>
    ''' Specifies how factor scores are estimated from the fitted factor model.
    ''' </summary>
    Public Enum FactorAnalysisScoreMethod
        ''' <summary>
        ''' Does not compute factor-score coefficients or observation-level factor scores.
        ''' </summary>
        None = 0

        ''' <summary>
        ''' Computes Thomson regression factor scores.
        ''' </summary>
        Regression = 1

        ''' <summary>
        ''' Computes Bartlett weighted least-squares factor scores.
        ''' </summary>
        Bartlett = 2
    End Enum

    ''' <summary>
    ''' Performs exploratory factor analysis on a rectangular numeric data matrix.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' This class is designed to fit into the existing BESH-Stat-NG multivariate stack in the same spirit as
    ''' <see cref="PCA"/> and the clustering classes. It focuses on reusable analysis machinery rather than UI code.
    ''' </para>
    ''' <para>
    ''' End-to-end workflow:
    ''' </para>
    ''' <list type="number">
    '''   <item><description>Provide the raw matrix and row/column labels through <see cref="dataInputs(Double(,), Integer(), String(), String)"/>.</description></item>
    '''   <item><description>Configure extraction, retention, rotation, scoring, and missing-data behavior through <see cref="settingsInputs(Integer, Double, FactorAnalysisMatrixType, FactorAnalysisExtractionMethod, FactorAnalysisRetentionMethod, Double, FactorAnalysisRotationMethod, FactorAnalysisScoreMethod, FactorAnalysisCommunalityInitialization, FactorAnalysisMissingValuePolicy, Boolean, Double)"/>.</description></item>
    '''   <item><description>Run <see cref="Calculate"/>.</description></item>
    '''   <item><description>Consume the structured tabular output through <see cref="wrapResults"/> or use the exposed read-only properties directly.</description></item>
    ''' </list>
    ''' <para>
    ''' Mathematical conventions used by the implementation:
    ''' </para>
    ''' <list type="bullet">
    '''   <item><description>Rows are observations, columns are variables.</description></item>
    '''   <item><description>The working analysis matrix is either the sample correlation matrix or the sample covariance matrix.</description></item>
    '''   <item><description>Principal-axis factoring iteratively replaces the diagonal by communalities until convergence.</description></item>
    '''   <item><description>Orthogonal rotations preserve factor independence; promax returns both a pattern matrix and a factor-correlation matrix.</description></item>
    '''   <item><description>Reproduced matrices are formed as <c>Λ Φ Λ' + Ψ</c>, where <c>Λ</c> is the pattern matrix, <c>Φ</c> is the factor-correlation matrix, and <c>Ψ</c> is the diagonal uniqueness matrix.</description></item>
    ''' </list>
    ''' </remarks>
    Public Class FactorAnalysis

        ''' <summary>
        ''' Holds the outcome of a loading-rotation routine.
        ''' </summary>
        ''' <remarks>
        ''' The container carries the rotated pattern and structure matrices together with the
        ''' factor-correlation matrix, the accumulated transformation matrix, and convergence metadata.
        ''' </remarks>
        Private Class FactorRotationResult
            Public Loadings(,) As Double
            Public StructureMatrix(,) As Double
            Public Phi(,) As Double
            Public Transform(,) As Double
            Public Iterations As Integer
            Public Converged As Boolean
            Public Label As String
        End Class

        Private pData(,) As Double
        Private pRowNums() As Integer
        Private pVarNames() As String
        Private pAnalysisLabel As String

        Private pAnalysisData(,) As Double
        Private pAnalysisRowNums() As Integer
        Private pCenteredData(,) As Double
        Private pStandardizedData(,) As Double

        Private pn As Integer
        Private pp As Integer
        Private pRemovedRowCount As Integer

        Private pMatrixType As FactorAnalysisMatrixType = FactorAnalysisMatrixType.Correlation
        Private pExtractionMethod As FactorAnalysisExtractionMethod = FactorAnalysisExtractionMethod.PrincipalAxis
        Private pRetentionMethod As FactorAnalysisRetentionMethod = FactorAnalysisRetentionMethod.Fixed
        Private pRetentionValue As Double = 1.0
        Private pRotationMethod As FactorAnalysisRotationMethod = FactorAnalysisRotationMethod.None
        Private pScoreMethod As FactorAnalysisScoreMethod = FactorAnalysisScoreMethod.Regression
        Private pCommunalityInitialization As FactorAnalysisCommunalityInitialization = FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation
        Private pMissingValuePolicy As FactorAnalysisMissingValuePolicy = FactorAnalysisMissingValuePolicy.ErrorOnMissing
        Private pUseKaiserNormalization As Boolean = True
        Private pPromaxPower As Double = 4.0
        Private pMaxiter As Integer = 250
        Private pEps As Double = 0.000001

        Private pWorkingMatrix(,) As Double
        Private pCorrelationMatrix(,) As Double
        Private pInitialEigenvalues() As Double
        Private pInitialEigenvectors(,) As Double
        Private pExtractionEigenvalues() As Double
        Private pUnrotatedLoadings(,) As Double
        Private pPatternMatrix(,) As Double
        Private pStructureMatrix(,) As Double
        Private pPhi(,) As Double
        Private pRotationTransform(,) As Double
        Private pCommunalities() As Double
        Private pInitialCommunalities() As Double
        Public ReadOnly Property GeneralizedLeastSquaresDiagnostics As JointCovarianceGls.FitDiagnostics
            Get
                Return If(pGlsDiagnostics Is Nothing, Nothing, New JointCovarianceGls.FitDiagnostics(pGlsDiagnostics))
            End Get
        End Property

        Private pGlsDiagnostics As JointCovarianceGls.FitResult
        Private pUniquenesses() As Double
        Private pCommonVarianceMatrix(,) As Double
        Private pReproducedMatrix(,) As Double
        Private pResidualMatrix(,) As Double
        Private pScoreCoefficientMatrix(,) As Double
        Private pScores(,) As Double
        Private pNoFactors As Integer
        Private pIterationsUsed As Integer
        Private pConverged As Boolean
        Private pRotationConverged As Boolean
        Private pRotationIterations As Integer

        Private pKmoOverall As Double
        Private pKmoPerVariable() As Double
        Private pAntiImageCorrelation(,) As Double
        Private pBartlettChiSquare As Double
        Private pBartlettDf As Integer
        Private pBartlettPValue As Double
        Private pDeterminantCorrelation As Double
        Private pFactorability As FactorabilityDiagnostics
        Private pRmsr As Double
        Private pRotationLabel As String

        ''' <summary>
        ''' Stores the raw data matrix and labels that will be used when the analysis is run.
        ''' </summary>
        ''' <param name="arData">Numeric input matrix with observations in rows and variables in columns.</param>
        ''' <param name="arRowIds">Optional observation identifiers used in score tables. If missing or inconsistent, sequential identifiers are generated.</param>
        ''' <param name="arVarNames">Variable names corresponding to the matrix columns.</param>
        ''' <param name="strAnalysisLabel">Optional descriptive label echoed in output titles.</param>
        Public Sub dataInputs(arData(,) As Double,
                              arRowIds() As Integer,
                              arVarNames() As String,
                              Optional strAnalysisLabel As String = "")
            pData = arData
            pRowNums = arRowIds
            pVarNames = arVarNames
            pAnalysisLabel = strAnalysisLabel
        End Sub

        ''' <summary>
        ''' Configures how the factor analysis is fitted.
        ''' </summary>
        ''' <param name="maximumIteration">Maximum number of iterations used by extraction and rotation routines.</param>
        ''' <param name="dEps">Convergence tolerance used by iterative procedures.</param>
        ''' <param name="analyzedMatrixType">Determines whether the analysis is based on a correlation or covariance matrix.</param>
        ''' <param name="extractionMethod">Common-factor extraction algorithm.</param>
        ''' <param name="retentionMethod">Rule used to determine how many factors are retained.</param>
        ''' <param name="retentionValue">Parameter attached to the retention rule. It represents a count, an eigenvalue cutoff, or a target cumulative percent depending on <paramref name="retentionMethod"/>.</param>
        ''' <param name="rotationMethod">Post-extraction rotation applied to the loading matrix.</param>
        ''' <param name="scoreMethod">Factor-score estimator used for observation-level scores.</param>
        ''' <param name="communalityInitialization">Starting communality rule used by principal-axis factoring.</param>
        ''' <param name="missingValuePolicy">Policy used when missing or non-finite values are found in the raw matrix.</param>
        ''' <param name="useKaiserNormalization">If <c>True</c>, Kaiser row normalization is applied before orthomax-family rotations.</param>
        ''' <param name="promaxPower">Power used when constructing the promax target matrix. Standard software often defaults to 4.</param>
        Public Sub settingsInputs(Optional maximumIteration As Integer = 250,
                                  Optional dEps As Double = 0.000001,
                                  Optional analyzedMatrixType As FactorAnalysisMatrixType = FactorAnalysisMatrixType.Correlation,
                                  Optional extractionMethod As FactorAnalysisExtractionMethod = FactorAnalysisExtractionMethod.PrincipalAxis,
                                  Optional retentionMethod As FactorAnalysisRetentionMethod = FactorAnalysisRetentionMethod.Fixed,
                                  Optional retentionValue As Double = 1.0,
                                  Optional rotationMethod As FactorAnalysisRotationMethod = FactorAnalysisRotationMethod.None,
                                  Optional scoreMethod As FactorAnalysisScoreMethod = FactorAnalysisScoreMethod.Regression,
                                  Optional communalityInitialization As FactorAnalysisCommunalityInitialization = FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation,
                                  Optional missingValuePolicy As FactorAnalysisMissingValuePolicy = FactorAnalysisMissingValuePolicy.ErrorOnMissing,
                                  Optional useKaiserNormalization As Boolean = True,
                                  Optional promaxPower As Double = 4.0)

            pMaxiter = maximumIteration
            pEps = dEps
            pMatrixType = analyzedMatrixType
            pExtractionMethod = extractionMethod
            pRetentionMethod = retentionMethod
            pRetentionValue = retentionValue
            pRotationMethod = rotationMethod
            pScoreMethod = scoreMethod
            pCommunalityInitialization = communalityInitialization
            pMissingValuePolicy = missingValuePolicy
            pUseKaiserNormalization = useKaiserNormalization
            pPromaxPower = promaxPower
        End Sub

        ''' <summary>
        ''' Gets the numeric data matrix actually analyzed after missing-value handling.
        ''' </summary>
        Public ReadOnly Property AnalysisData() As Double(,)
            Get
                Return pAnalysisData
            End Get
        End Property

        ''' <summary>
        ''' Gets the observation identifiers corresponding to <see cref="AnalysisData"/>.
        ''' </summary>
        Public ReadOnly Property AnalysisRowIds() As Integer()
            Get
                Return pAnalysisRowNums
            End Get
        End Property

        ''' <summary>
        ''' Gets the centered analysis matrix used when the model is fitted on covariances.
        ''' </summary>
        Public ReadOnly Property CenteredData() As Double(,)
            Get
                Return pCenteredData
            End Get
        End Property

        ''' <summary>
        ''' Gets the standardized analysis matrix used when the model is fitted on correlations.
        ''' </summary>
        Public ReadOnly Property StandardizedData() As Double(,)
            Get
                Return pStandardizedData
            End Get
        End Property

        ''' <summary>
        ''' Gets the working correlation/covariance matrix that is factor-analyzed.
        ''' </summary>
        Public ReadOnly Property WorkingMatrix() As Double(,)
            Get
                Return pWorkingMatrix
            End Get
        End Property

        ''' <summary>
        ''' Gets the sample correlation matrix of the cleaned dataset.
        ''' </summary>
        ''' <remarks>
        ''' This matrix is always computed because several factorability diagnostics are defined on correlations,
        ''' even when extraction is performed on a covariance matrix.
        ''' </remarks>
        Public ReadOnly Property CorrelationMatrix() As Double(,)
            Get
                Return pCorrelationMatrix
            End Get
        End Property

        ''' <summary>
        ''' Gets the initial eigenvalues of the full working analysis matrix, sorted descending.
        ''' </summary>
        Public ReadOnly Property InitialEigenvalues() As Double()
            Get
                Return pInitialEigenvalues
            End Get
        End Property

        ''' <summary>
        ''' Gets the initial eigenvectors of the full working analysis matrix, ordered to match <see cref="InitialEigenvalues"/>.
        ''' </summary>
        Public ReadOnly Property InitialEigenvectors() As Double(,)
            Get
                Return pInitialEigenvectors
            End Get
        End Property

        ''' <summary>
        ''' Gets the unrotated loading matrix for the retained factors.
        ''' </summary>
        Public ReadOnly Property UnrotatedLoadings() As Double(,)
            Get
                Return pUnrotatedLoadings
            End Get
        End Property

        ''' <summary>
        ''' Gets the final factor-pattern matrix after the requested rotation.
        ''' </summary>
        Public ReadOnly Property PatternMatrix() As Double(,)
            Get
                Return pPatternMatrix
            End Get
        End Property

        ''' <summary>
        ''' Gets the final factor-structure matrix.
        ''' </summary>
        ''' <remarks>
        ''' For orthogonal solutions the structure matrix is identical to the pattern matrix.
        ''' For oblique promax solutions it equals <c>Pattern × Phi</c>.
        ''' </remarks>
        Public ReadOnly Property StructureMatrix() As Double(,)
            Get
                Return pStructureMatrix
            End Get
        End Property

        ''' <summary>
        ''' Gets the factor-correlation matrix Φ.
        ''' </summary>
        Public ReadOnly Property FactorCorrelationMatrix() As Double(,)
            Get
                Return pPhi
            End Get
        End Property

        ''' <summary>
        ''' Gets the linear transformation that maps the unrotated loadings to the final pattern matrix.
        ''' </summary>
        Public ReadOnly Property RotationTransform() As Double(,)
            Get
                Return pRotationTransform
            End Get
        End Property

        ''' <summary>
        ''' Gets the final communality estimates for each variable on the working analysis scale.
        ''' </summary>
        Public ReadOnly Property Communalities() As Double()
            Get
                Return pCommunalities
            End Get
        End Property

        ''' <summary>
        ''' Gets the starting communality values used by the extraction step.
        ''' </summary>
        Public ReadOnly Property InitialCommunalities() As Double()
            Get
                Return pInitialCommunalities
            End Get
        End Property

        ''' <summary>
        ''' Gets the final uniqueness estimates for each variable on the working analysis scale.
        ''' </summary>
        Public ReadOnly Property Uniquenesses() As Double()
            Get
                Return pUniquenesses
            End Get
        End Property

        ''' <summary>
        ''' Gets the common-variance matrix <c>Λ Φ Λ'</c>.
        ''' </summary>
        Public ReadOnly Property CommonVarianceMatrix() As Double(,)
            Get
                Return pCommonVarianceMatrix
            End Get
        End Property

        ''' <summary>
        ''' Gets the model-implied reproduced matrix <c>Λ Φ Λ' + Ψ</c>.
        ''' </summary>
        Public ReadOnly Property ReproducedMatrix() As Double(,)
            Get
                Return pReproducedMatrix
            End Get
        End Property

        ''' <summary>
        ''' Gets the residual matrix equal to observed working matrix minus reproduced matrix.
        ''' </summary>
        Public ReadOnly Property ResidualMatrix() As Double(,)
            Get
                Return pResidualMatrix
            End Get
        End Property

        ''' <summary>
        ''' Gets the factor-score coefficient matrix.
        ''' </summary>
        ''' <remarks>
        ''' If factor scores are disabled, this property remains <c>Nothing</c>.
        ''' </remarks>
        Public ReadOnly Property ScoreCoefficientMatrix() As Double(,)
            Get
                Return pScoreCoefficientMatrix
            End Get
        End Property

        ''' <summary>
        ''' Gets the observation-level factor scores.
        ''' </summary>
        Public ReadOnly Property Scores() As Double(,)
            Get
                Return pScores
            End Get
        End Property

        ''' <summary>
        ''' Gets the number of retained factors.
        ''' </summary>
        Public ReadOnly Property NumberOfFactors() As Integer
            Get
                Return pNoFactors
            End Get
        End Property

        ''' <summary>
        ''' Gets the extraction sum of squares for the retained factors.
        ''' </summary>
        Public ReadOnly Property ExtractionSumsOfSquares() As Double()
            Get
                Return pExtractionEigenvalues
            End Get
        End Property

        ''' <summary>
        ''' Gets the total number of rows removed by the missing-data policy.
        ''' </summary>
        Public ReadOnly Property RemovedRowCount() As Integer
            Get
                Return pRemovedRowCount
            End Get
        End Property

        ''' <summary>
        ''' Gets the maximum absolute off-diagonal residual root mean square (RMSR) summary of model misfit.
        ''' </summary>
        Public ReadOnly Property RMSR() As Double
            Get
                Return pRmsr
            End Get
        End Property

        ''' <summary>
        ''' Gets the overall Kaiser-Meyer-Olkin sampling adequacy statistic.
        ''' </summary>
        Public ReadOnly Property KmoOverall() As Double
            Get
                Return pKmoOverall
            End Get
        End Property

        ''' <summary>
        ''' Gets variable-wise KMO / MSA values.
        ''' </summary>
        Public ReadOnly Property KmoPerVariable() As Double()
            Get
                Return pKmoPerVariable
            End Get
        End Property

        ''' <summary>
        ''' Gets the anti-image correlation matrix derived from the inverse correlation matrix.
        ''' </summary>
        Public ReadOnly Property AntiImageCorrelationMatrix() As Double(,)
            Get
                Return pAntiImageCorrelation
            End Get
        End Property

        ''' <summary>
        ''' Gets Bartlett's test statistic for the null hypothesis that the correlation matrix is the identity matrix.
        ''' </summary>
        Public ReadOnly Property BartlettChiSquare() As Double
            Get
                Return pBartlettChiSquare
            End Get
        End Property

        ''' <summary>
        ''' Gets the degrees of freedom used by Bartlett's sphericity test.
        ''' </summary>
        Public ReadOnly Property BartlettDegreesOfFreedom() As Integer
            Get
                Return pBartlettDf
            End Get
        End Property

        ''' <summary>
        ''' Gets the upper-tail p-value for Bartlett's sphericity test.
        ''' </summary>
        Public ReadOnly Property BartlettPValue() As Double
            Get
                Return pBartlettPValue
            End Get
        End Property

        ''' <summary>
        ''' Gets the determinant of the cleaned-data correlation matrix.
        ''' </summary>
        Public ReadOnly Property DeterminantCorrelation() As Double
            Get
                Return pDeterminantCorrelation
            End Get
        End Property

        ''' <summary>
        ''' Gets a flag indicating whether the extraction step converged.
        ''' </summary>
        Public ReadOnly Property ExtractionConverged() As Boolean
            Get
                Return pConverged
            End Get
        End Property

        ''' <summary>
        ''' Gets a flag indicating whether the rotation step converged.
        ''' </summary>
        Public ReadOnly Property RotationConverged() As Boolean
            Get
                Return pRotationConverged
            End Get
        End Property

        ''' <summary>
        ''' Gets the number of extraction iterations used.
        ''' </summary>
        Public ReadOnly Property ExtractionIterations() As Integer
            Get
                Return pIterationsUsed
            End Get
        End Property

        ''' <summary>
        ''' Gets the number of rotation iterations used.
        ''' </summary>
        Public ReadOnly Property RotationIterations() As Integer
            Get
                Return pRotationIterations
            End Get
        End Property

        ''' <summary>
        ''' Gets display names for the retained factors.
        ''' </summary>
        ''' <param name="prefix">Optional factor-name prefix.</param>
        Public Function FactorNames(Optional prefix As String = "Factor ") As String()
            If pNoFactors <= 0 Then Return New String() {}
            Dim out(pNoFactors - 1) As String
            For i As Integer = 0 To pNoFactors - 1
                out(i) = prefix & Convert.ToString(i + 1)
            Next
            Return out
        End Function

        ''' <summary>
        ''' Gets the variable names used by the factor-analysis model.
        ''' </summary>
        Public ReadOnly Property VariableNames() As String()
            Get
                Return pVarNames
            End Get
        End Property

        Public ReadOnly Property VariableCount() As Integer
            Get
                Return pp
            End Get
        End Property

        ''' <summary>
        ''' Returns the per-factor contributions that sum to each variable communality.
        ''' </summary>
        ''' <remarks>
        ''' For orthogonal solutions this reduces to squared loadings. For oblique solutions it uses the
        ''' element-wise product of the pattern and structure matrices so that the row sums equal the extracted communalities.
        ''' </remarks>
        Public Function CommunalityContributionsByFactor() As Double(,)
            If pPatternMatrix Is Nothing OrElse pStructureMatrix Is Nothing Then Return Nothing

            Dim out(pPatternMatrix.GetLength(0) - 1, pPatternMatrix.GetLength(1) - 1) As Double
            For i As Integer = 0 To pPatternMatrix.GetLength(0) - 1
                For j As Integer = 0 To pPatternMatrix.GetLength(1) - 1
                    out(i, j) = pPatternMatrix(i, j) * pStructureMatrix(i, j)
                Next
            Next
            Return out
        End Function

        ''' <summary>
        ''' Fits the configured exploratory factor model.
        ''' </summary>
        ''' <remarks>
        ''' <para>
        ''' This method validates inputs, handles missing data, builds centered and standardized working representations,
        ''' computes factorability diagnostics, determines the number of factors, extracts the unrotated solution,
        ''' applies the requested rotation, reconstructs the reproduced matrix, derives residuals, and optionally
        ''' computes factor-score coefficients and scores.
        ''' </para>
        ''' </remarks>
        Public Sub Calculate()
            CalculateCore(False, CancellationToken.None, Nothing)
        End Sub

        Friend Sub CalculatePortable(cancellation As CancellationToken, qualifyAllocation As Action(Of Integer))
            CalculateCore(True, cancellation, qualifyAllocation)
        End Sub

        Friend ReadOnly Property NumericalRank As Integer
            Get
                Return pNumericalRank
            End Get
        End Property

        Friend ReadOnly Property RuleSelectedFactors As Integer
            Get
                Return pRuleSelectedFactors
            End Get
        End Property

        Friend ReadOnly Property ExtractionTermination As String
            Get
                If pGlsDiagnostics IsNot Nothing Then Return pGlsDiagnostics.Termination
                Return pExtractionTermination
            End Get
        End Property

        Friend ReadOnly Property RotationTermination As String
            Get
                If pRotationMethod = FactorAnalysisRotationMethod.None Then Return "NOT_REQUESTED"
                If pNoFactors = 1 Then Return "ONE_FACTOR"
                Return If(pRotationConverged, "TOLERANCE_MET", "ITERATION_LIMIT")
            End Get
        End Property

        Friend ReadOnly Property AppliedRotationLabel As String
            Get
                Return pRotationLabel
            End Get
        End Property

        Friend Function ReportRotationLabel(requested As String) As String
            Return If(RotationTermination = "ONE_FACTOR", requested & " requested. One retained factor bypassed rotation.", requested)
        End Function

        Friend ReadOnly Property ScoresUnavailable As Boolean
            Get
                Return pScoreMethod <> FactorAnalysisScoreMethod.None AndAlso pScores Is Nothing
            End Get
        End Property

        Friend ReadOnly Property ScoreAvailabilityCode As String
            Get
                Return If(pRegressionScoreFailure Is Nothing, Nothing, "factor.regression-scores-" & pRegressionScoreFailure)
            End Get
        End Property

        Friend ReadOnly Property ScoreAvailabilityReason As String
            Get
                Select Case pRegressionScoreFailure
                    Case "domain" : Return "Regression scores are unavailable because the working matrix is outside the finite symmetric positive-semidefinite domain."
                    Case "decomposition" : Return "Regression scores are unavailable because the working matrix decomposition could not be resolved."
                    Case "rhs" : Return "Regression scores are unavailable because the fitted structure is outside the resolved range of the working matrix."
                    Case "residual" : Return "Regression scores are unavailable because the coefficients failed the equation or minimum-norm checks."
                    Case "nonfinite" : Return "Regression scores are unavailable because the coefficients or scores could not be represented as finite numbers."
                    Case Else : Return Nothing
                End Select
            End Get
        End Property

        Friend ReadOnly Property InitialSpectrumMagnitudeCount As Integer
            Get
                If pInitialEigenvalues Is Nothing OrElse pInitialEigenvalues(0) <= 0.0 Then Return 0
                Dim leading = pInitialEigenvalues(0)
                Dim threshold = RelativeResolution()
                Return pInitialEigenvalues.Count(Function(value) value / leading > threshold)
            End Get
        End Property

        Friend Function ReportScoreLabel(requested As String) As String
            Return If(ScoreAvailabilityReason Is Nothing, requested, requested & ". " & ScoreAvailabilityReason)
        End Function

        Friend ReadOnly Property ImpliedCommonCovariance As Double(,)
            Get
                Return If(pUnboundedCommonCovariance, pCommonVarianceMatrix)
            End Get
        End Property

        Friend Function IsNumericallyResolvedFactor(factor As Integer) As Boolean
            If factor < 0 OrElse factor >= pNoFactors Then Return False
            Dim largest = 0.0
            For i = 0 To pp - 1
                largest = Math.Max(largest, Math.Abs(pPatternMatrix(i, factor)))
            Next
            Return largest / Math.Sqrt(pInitialEigenvalues(0)) > Math.Sqrt(RelativeResolution())
        End Function

        Private pNumericalRank As Integer
        Private pRuleSelectedFactors As Integer
        Private pExtractionTermination As String
        Private pPortableFit As Boolean
        Private pUnboundedCommonCovariance(,) As Double
        Private pRegressionScoreFailure As String

        Private Sub CalculateCore(qualify As Boolean, cancellation As CancellationToken, qualifyAllocation As Action(Of Integer))
            ClearFitResults()
            cancellation.ThrowIfCancellationRequested()
            pPortableFit = qualify
            ValidateSettings()
            PrepareAnalysisDataset(cancellation)
            BuildWorkingRepresentations(cancellation)
            If qualify AndAlso (Not HasFiniteValues(pWorkingMatrix) OrElse Double.IsInfinity(TotalVariance(pWorkingMatrix))) Then
                Throw New ArgumentException("The working matrix is not representable.")
            End If
            Dim workingSystem = QualifyWorkingRank(cancellation)
            ComputeInitialEigenpairs(cancellation)
            DetermineNumberOfFactors(workingSystem, cancellation)
            If qualify Then
                QualifyInitialDirections(cancellation)
                qualifyAllocation(pNoFactors)
            End If
            ComputeFactorabilityDiagnostics(cancellation)
            cancellation.ThrowIfCancellationRequested()
            ExtractFactors(cancellation)
            If qualify AndAlso Not HasFiniteValues(pUnrotatedLoadings) Then
                Throw New ArgumentException("The extracted loadings are not representable.")
            End If
            RotateFactors(cancellation)
            If qualify AndAlso (Not HasFiniteValues(pPatternMatrix) OrElse Not HasFiniteValues(pStructureMatrix) OrElse
                                Not HasFiniteValues(pPhi) OrElse Not HasFiniteValues(pRotationTransform)) Then
                Throw New ArgumentException("The rotated loadings or transformation are not representable.")
            End If
            BuildModelMatrices()
            If qualify AndAlso (Not HasFiniteValues(pReproducedMatrix) OrElse Not HasFiniteValues(pResidualMatrix)) Then
                Throw New ArgumentException("The reproduced or residual matrix is not representable.")
            End If
            cancellation.ThrowIfCancellationRequested()
            ComputeFactorScores(workingSystem, qualify, cancellation)
            cancellation.ThrowIfCancellationRequested()
        End Sub

        Private Sub ClearFitResults()
            pAnalysisData = Nothing
            pAnalysisRowNums = Nothing
            pCenteredData = Nothing
            pStandardizedData = Nothing
            pn = 0
            pp = 0
            pRemovedRowCount = 0
            pNumericalRank = 0
            pRuleSelectedFactors = 0
            pNoFactors = 0
            pWorkingMatrix = Nothing
            pCorrelationMatrix = Nothing
            pInitialEigenvalues = Nothing
            pInitialEigenvectors = Nothing
            pExtractionEigenvalues = Nothing
            pUnrotatedLoadings = Nothing
            pPatternMatrix = Nothing
            pStructureMatrix = Nothing
            pPhi = Nothing
            pRotationTransform = Nothing
            pCommunalities = Nothing
            pInitialCommunalities = Nothing
            pUniquenesses = Nothing
            pUnboundedCommonCovariance = Nothing
            pCommonVarianceMatrix = Nothing
            pReproducedMatrix = Nothing
            pResidualMatrix = Nothing
            pScoreCoefficientMatrix = Nothing
            pScores = Nothing
            pRegressionScoreFailure = Nothing
            pGlsDiagnostics = Nothing
            pFactorability = Nothing
            pKmoOverall = Double.NaN
            pKmoPerVariable = Nothing
            pAntiImageCorrelation = Nothing
            pBartlettChiSquare = Double.NaN
            pBartlettDf = 0
            pBartlettPValue = Double.NaN
            pDeterminantCorrelation = Double.NaN
            pRmsr = Double.NaN
            pIterationsUsed = 0
            pRotationIterations = 0
            pConverged = False
            pRotationConverged = False
            pRotationLabel = Nothing
            pExtractionTermination = Nothing
        End Sub

        Private Function QualifyWorkingRank(cancellation As CancellationToken) As FactorRegressionSystem
            Dim system As FactorRegressionSystem = Nothing
            Dim reason As String = Nothing
            If Not FactorRegressionSystem.TryCreate(pWorkingMatrix, cancellation, system, reason) Then
                Throw New FactorWorkingRankException(If(reason = "domain",
                    "Working-matrix rank could not be established in the finite symmetric positive-semidefinite domain.",
                    "Working-matrix rank could not be established because its decomposition did not resolve."))
            End If
            If system.Rank > Math.Min(pp, pn - 1) Then
                Throw New FactorWorkingRankException("The qualified matrix rank conflicts with the number of retained centered observations.")
            End If
            pNumericalRank = system.Rank
            Return system
        End Function

        Private Shared Function HasFiniteValues(values(,) As Double) As Boolean
            For Each value As Double In values
                If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Return False
            Next
            Return True
        End Function

        Private Sub QualifyInitialDirections(cancellation As CancellationToken)
            Dim largest = pInitialEigenvalues(0)
            If largest <= 0.0 OrElse Double.IsNaN(largest) OrElse Double.IsInfinity(largest) Then
                Throw New ArgumentException("The working matrix has no finite, positive spectrum.")
            End If
            Dim relativeResolution = Me.RelativeResolution()
            ' EigenJk works with singular values. On this positive semidefinite sample
            ' matrix, verify that the retained directions also resolve the eigenproblem.
            ' A trailing direction can have a tiny singular value without a sufficiently
            ' accurate normalized vector. It does not participate in this extraction.
            Dim tolerance = Math.Max(relativeResolution, Math.Min(pEps, 0.000001))
            For factor = 0 To pNoFactors - 1
                cancellation.ThrowIfCancellationRequested()
                For i = 0 To pp - 1
                    Dim residual = -pInitialEigenvalues(factor) / largest * pInitialEigenvectors(i, factor)
                    For j = 0 To pp - 1
                        residual += pWorkingMatrix(i, j) / largest * pInitialEigenvectors(j, factor)
                    Next
                    If Double.IsNaN(residual) OrElse Math.Abs(residual) > tolerance Then
                        Throw New ArgumentException("The initial spectrum did not resolve at the selected iteration limit and tolerance.")
                    End If
                Next
            Next
        End Sub

        Private Function RelativeResolution() As Double
            Return 64.0 * pp * 2.2204460492503131E-16
        End Function

        ''' <summary>
        ''' Wraps the current analysis into report-oriented result tables suitable for the existing output pipeline.
        ''' </summary>
        ''' <returns>A list of <see cref="ResultTable"/> objects containing diagnostics, loadings, matrices, and optional scores.</returns>
        Public Function wrapResults() As List(Of ResultTable)
            If pResidualMatrix Is Nothing Then Throw New InvalidOperationException("Run a successful factor analysis before requesting its report.")
            Dim out As New List(Of ResultTable)
            Dim t As ResultTable
            Dim factorNames() As String = Me.FactorNames()
            Dim titleSuffix As String = If(String.IsNullOrWhiteSpace(pAnalysisLabel), "", $" - {pAnalysisLabel}")

            ' Summary
            t = New ResultTable
            t.AddTitle($"Factor Analysis Summary{titleSuffix}")
            t.AddHeaderTopRow({"Statistic", "Value"})
            Dim summary(15, 1) As Object
            summary(0, 0) = "Analysis matrix"
            summary(0, 1) = pMatrixType.ToString()
            summary(1, 0) = "Extraction method"
            summary(1, 1) = pExtractionMethod.ToString()
            summary(2, 0) = "Rotation method"
            summary(2, 1) = ReportRotationLabel(pRotationMethod.ToString())
            summary(3, 0) = "Score method"
            summary(3, 1) = ReportScoreLabel(pScoreMethod.ToString())
            summary(4, 0) = "Rows analyzed"
            summary(4, 1) = pn
            summary(5, 0) = "Rows removed"
            summary(5, 1) = pRemovedRowCount
            summary(6, 0) = "Variables"
            summary(6, 1) = pp
            summary(7, 0) = "Retained factors"
            summary(7, 1) = pNoFactors
            summary(8, 0) = "Extraction converged"
            summary(8, 1) = pConverged
            summary(9, 0) = "Extraction iterations"
            summary(9, 1) = pIterationsUsed
            summary(10, 0) = "Rotation converged"
            summary(10, 1) = pRotationConverged
            summary(11, 0) = "Rotation iterations"
            summary(11, 1) = pRotationIterations
            summary(12, 0) = "Overall KMO"
            summary(12, 1) = FactorabilityDiagnostics.ReportValue(pKmoOverall)
            summary(13, 0) = "Bartlett Chi-square"
            summary(13, 1) = FactorabilityDiagnostics.ReportValue(pBartlettChiSquare)
            summary(14, 0) = "Bartlett p-value"
            summary(14, 1) = FactorabilityDiagnostics.ReportValue(pBartlettPValue)
            summary(15, 0) = "RMSR"
            summary(15, 1) = pRmsr
            If pGlsDiagnostics IsNot Nothing Then
                Dim extended(25, 1) As Object
                Array.Copy(summary, extended, summary.Length)
                summary = extended
                summary(16, 0) = "GLS criterion"
                summary(16, 1) = "0.5 trace(S^-1 (S-Sigma) S^-1 (S-Sigma)); Sigma=Lambda Lambda' + diag(psi)"
                summary(17, 0) = "GLS objective"
                summary(17, 1) = pGlsDiagnostics.Objective
                summary(18, 0) = "GLS projected gradient (relative uniqueness)"
                summary(18, 1) = pGlsDiagnostics.ProjectedGradient
                summary(19, 0) = "GLS termination"
                summary(19, 1) = pGlsDiagnostics.Termination
                summary(9, 0) = "GLS total iterations across all starts"
                summary(20, 0) = "GLS starts / iteration cap per start"
                summary(20, 1) = pGlsDiagnostics.StartsAttempted.ToString() & " / " & pGlsDiagnostics.MaximumIterationsPerStart.ToString()
                summary(21, 0) = "GLS requested / effective projected-gradient tolerance"
                summary(21, 1) = pGlsDiagnostics.RequestedTolerance.ToString("R") & " / " & pGlsDiagnostics.EffectiveTolerance.ToString("R")
                summary(22, 0) = "GLS minimum uniqueness"
                summary(22, 1) = "1e-8 times each sample variance; no upper bound"
                summary(23, 0) = "GLS nominal model degrees of freedom"
                summary(23, 1) = pGlsDiagnostics.NominalModelDegreesOfFreedom
                summary(24, 0) = "GLS identification"
                summary(24, 1) = pGlsDiagnostics.Identification
                summary(25, 0) = "GLS curvature / numerical domain"
                summary(25, 1) = "Signed profile Hessian on free and weakly active uniqueness coordinates; sample condition <=1e12. Local check only, no global minimum certificate."
            End If
            t.SetBody(summary)
            t.AddPvalueCellToFormat(15, 2)
            out.Add(t)

            ' Working matrix
            t = New ResultTable
            t.AddTitle(If(pMatrixType = FactorAnalysisMatrixType.Correlation, "Correlation Matrix", "Covariance Matrix"))
            t.AddHeaderTopRow(pVarNames)
            t.AddHeaderLeftRow(pVarNames)
            t.SetBody(pWorkingMatrix)
            out.Add(t)

            ' Factorability diagnostics
            t = New ResultTable
            t.AddTitle("Factorability Diagnostics")
            t.AddHeaderTopRow({"Statistic", "Value"})
            Dim factDiag(4, 1) As Object
            factDiag(0, 0) = "Determinant of correlation matrix"
            factDiag(0, 1) = FactorabilityDiagnostics.ReportValue(pDeterminantCorrelation)
            factDiag(1, 0) = "Overall KMO"
            factDiag(1, 1) = FactorabilityDiagnostics.ReportValue(pKmoOverall)
            factDiag(2, 0) = "Bartlett Chi-square"
            factDiag(2, 1) = FactorabilityDiagnostics.ReportValue(pBartlettChiSquare)
            factDiag(3, 0) = "Bartlett df"
            factDiag(3, 1) = pBartlettDf
            factDiag(4, 0) = "Bartlett p-value"
            factDiag(4, 1) = FactorabilityDiagnostics.ReportValue(pBartlettPValue)
            t.SetBody(factDiag)
            t.AddPvalueCellToFormat(5, 2)
            out.Add(t)

            ' MSA / anti-image diagonal table
            t = New ResultTable
            t.AddTitle("KMO / Measure of Sampling Adequacy by Variable")
            t.AddHeaderTopRow({"Variable", "MSA"})
            Dim msa(pp - 1, 1) As Object
            For i As Integer = 0 To pp - 1
                msa(i, 0) = pVarNames(i)
                msa(i, 1) = FactorabilityDiagnostics.ReportValue(pKmoPerVariable(i))
            Next
            t.SetBody(msa)
            out.Add(t)

            ' Anti-image
            t = New ResultTable
            t.AddTitle("Anti-Image Correlation Matrix")
            t.AddHeaderTopRow(pVarNames)
            t.AddHeaderLeftRow(pVarNames)
            t.SetBody(pFactorability.ReportAntiImage())
            out.Add(t)

            ' Variance explained
            t = New ResultTable
            t.AddTitle("Variance Explained")
            t.AddHeaderTopRow({"Factor #", "Initial Eigenvalue", "Initial %", "Initial Cumulative %", "Extraction SS Loadings", "Extraction %", "Extraction Cumulative %", "Rotation SS Loadings", "Rotation %", "Rotation Cumulative %"})
            Dim initPct() As Double = PercentOfTotal(pInitialEigenvalues, TotalVariance(pWorkingMatrix))
            Dim initCum() As Double = Cumulative(initPct)
            Dim extractionSs() As Double = ColumnSumsOfSquares(pUnrotatedLoadings, pUnrotatedLoadings)
            Dim extractionPct() As Double = PercentOfTotal(extractionSs, TotalVariance(pWorkingMatrix))
            Dim extractionCum() As Double = Cumulative(extractionPct)
            Dim rotatedSs() As Double = ColumnSumsOfSquares(pPatternMatrix, pStructureMatrix)
            Dim rotatedPct() As Double = PercentOfTotal(rotatedSs, TotalVariance(pWorkingMatrix))
            Dim rotatedCum() As Double = Cumulative(rotatedPct)
            Dim varianceTable(Math.Max(pp, pNoFactors) - 1, 9) As Object
            For i As Integer = 0 To varianceTable.GetUpperBound(0)
                varianceTable(i, 0) = i + 1
                If i < pInitialEigenvalues.Length Then
                    varianceTable(i, 1) = pInitialEigenvalues(i)
                    varianceTable(i, 2) = initPct(i)
                    varianceTable(i, 3) = initCum(i)
                End If
                If i < pNoFactors Then
                    varianceTable(i, 4) = extractionSs(i)
                    varianceTable(i, 5) = extractionPct(i)
                    varianceTable(i, 6) = extractionCum(i)
                    varianceTable(i, 7) = rotatedSs(i)
                    varianceTable(i, 8) = rotatedPct(i)
                    varianceTable(i, 9) = rotatedCum(i)
                End If
            Next
            t.SetBody(varianceTable)
            out.Add(t)

            ' Communalities
            t = New ResultTable
            t.AddTitle("Communalities")
            Dim factorContributionHeader As New List(Of String)
            factorContributionHeader.Add("Variable")
            factorContributionHeader.Add("Initial")
            For Each fname As String In factorNames
                factorContributionHeader.Add($"{fname} Contribution")
            Next
            factorContributionHeader.Add("Extracted")
            factorContributionHeader.Add("Uniqueness")
            t.AddHeaderTopRow(factorContributionHeader.ToArray())
            Dim factorContrib(,) As Double = Me.CommunalityContributionsByFactor()
            Dim comm(pp - 1, pNoFactors + 3) As Object
            For i As Integer = 0 To pp - 1
                comm(i, 0) = pVarNames(i)
                comm(i, 1) = pInitialCommunalities(i)
                For j As Integer = 0 To pNoFactors - 1
                    comm(i, j + 2) = factorContrib(i, j)
                Next
                comm(i, pNoFactors + 2) = pCommunalities(i)
                comm(i, pNoFactors + 3) = pUniquenesses(i)
            Next
            t.SetBody(comm)
            out.Add(t)

            ' Unrotated loadings
            t = New ResultTable
            t.AddTitle("Unrotated Loadings")
            t.AddHeaderTopRow(Enumerable.Concat(New String() {"Variable"}, factorNames).ToArray())
            Dim unl(pp - 1, pNoFactors) As Object
            For i As Integer = 0 To pp - 1
                unl(i, 0) = pVarNames(i)
                For j As Integer = 0 To pNoFactors - 1
                    unl(i, j + 1) = pUnrotatedLoadings(i, j)
                Next
            Next
            t.SetBody(unl)
            out.Add(t)

            ' Pattern matrix
            t = New ResultTable
            t.AddTitle($"Rotated Pattern Matrix ({pRotationLabel})")
            t.AddHeaderTopRow(Enumerable.Concat(New String() {"Variable"}, factorNames).ToArray())
            Dim pat(pp - 1, pNoFactors) As Object
            For i As Integer = 0 To pp - 1
                pat(i, 0) = pVarNames(i)
                For j As Integer = 0 To pNoFactors - 1
                    pat(i, j + 1) = pPatternMatrix(i, j)
                Next
            Next
            t.SetBody(pat)
            out.Add(t)

            ' Structure matrix (only distinct for oblique rotation, but emitting it consistently simplifies downstream UI wiring)
            t = New ResultTable
            t.AddTitle($"Structure Matrix ({pRotationLabel})")
            t.AddHeaderTopRow(Enumerable.Concat(New String() {"Variable"}, factorNames).ToArray())
            Dim structTbl(pp - 1, pNoFactors) As Object
            For i As Integer = 0 To pp - 1
                structTbl(i, 0) = pVarNames(i)
                For j As Integer = 0 To pNoFactors - 1
                    structTbl(i, j + 1) = pStructureMatrix(i, j)
                Next
            Next
            t.SetBody(structTbl)
            out.Add(t)

            ' Factor correlation matrix
            t = New ResultTable
            t.AddTitle("Factor Correlation Matrix")
            t.AddHeaderTopRow(factorNames)
            t.AddHeaderLeftRow(factorNames)
            t.SetBody(pPhi)
            out.Add(t)

            ' Rotation transform
            t = New ResultTable
            t.AddTitle("Rotation Transformation Matrix")
            t.AddHeaderTopRow(factorNames)
            t.AddHeaderLeftRow(factorNames)
            t.SetBody(pRotationTransform)
            out.Add(t)

            ' Score coefficients
            If pScoreCoefficientMatrix IsNot Nothing Then
                t = New ResultTable
                t.AddTitle($"Factor Score Coefficients ({pScoreMethod})")
                t.AddHeaderTopRow(factorNames)
                t.AddHeaderLeftRow(pVarNames)
                t.SetBody(pScoreCoefficientMatrix)
                out.Add(t)
            End If

            ' Scores
            If pScores IsNot Nothing Then
                t = New ResultTable
                t.AddTitle($"Factor Scores ({pScoreMethod})")
                t.AddHeaderTopRow(Enumerable.Concat(New String() {"Observation"}, factorNames).ToArray())
                Dim scoreTbl(pn - 1, pNoFactors) As Object
                For i As Integer = 0 To pn - 1
                    scoreTbl(i, 0) = pAnalysisRowNums(i)
                    For j As Integer = 0 To pNoFactors - 1
                        scoreTbl(i, j + 1) = pScores(i, j)
                    Next
                Next
                t.SetBody(scoreTbl)
                out.Add(t)
            End If

            ' Reproduced matrix
            t = New ResultTable
            t.AddTitle("Reproduced Matrix")
            t.AddHeaderTopRow(pVarNames)
            t.AddHeaderLeftRow(pVarNames)
            t.SetBody(pReproducedMatrix)
            out.Add(t)

            ' Residual matrix
            t = New ResultTable
            t.AddTitle("Residual Matrix")
            t.AddHeaderTopRow(pVarNames)
            t.AddHeaderLeftRow(pVarNames)
            t.SetBody(pResidualMatrix)
            out.Add(t)

            Return out
        End Function

        ''' <summary>
        ''' Validates that the supplied inputs and configuration are internally consistent before fitting begins.
        ''' </summary>
        Private Sub ValidateSettings()
            If pData Is Nothing Then CoreServices.Errors.LogAndThrow(New InvalidOperationException("No input data supplied to FactorAnalysis.dataInputs."))
            If pVarNames Is Nothing Then CoreServices.Errors.LogAndThrow(New InvalidOperationException("No variable names supplied to FactorAnalysis.dataInputs."))
            If pData.GetLength(1) <> pVarNames.Length Then CoreServices.Errors.LogAndThrow(New ArgumentException("The number of variable names must match the number of columns in the input matrix."))
            If pMaxiter < 1 Then CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(pMaxiter), "maximumIteration must be >= 1."))
            If pEps <= 0 Then CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(pEps), "dEps must be > 0."))
            If pPromaxPower <= 1.0 Then CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(pPromaxPower), "promaxPower must be > 1."))
        End Sub

        ''' <summary>
        ''' Applies the missing-value policy and constructs the cleaned numeric matrix that will actually be analyzed.
        ''' </summary>
        ''' <remarks>
        ''' Row identifiers are carried forward so that downstream score tables stay aligned with the surviving cases.
        ''' </remarks>
        Private Sub PrepareAnalysisDataset(cancellation As CancellationToken)
            Dim nRaw As Integer = pData.GetLength(0)
            Dim pRaw As Integer = pData.GetLength(1)
            Dim rowIds() As Integer = PrepareRowIds(nRaw)
            Dim keptRows As New List(Of Integer)

            For i As Integer = 0 To nRaw - 1
                cancellation.ThrowIfCancellationRequested()
                Dim rowHasMissing As Boolean = False
                For j As Integer = 0 To pRaw - 1
                    Dim v As Double = pData(i, j)
                    If Double.IsNaN(v) OrElse Double.IsInfinity(v) Then
                        rowHasMissing = True
                        Exit For
                    End If
                Next

                If rowHasMissing Then
                    If pMissingValuePolicy = FactorAnalysisMissingValuePolicy.ErrorOnMissing Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException($"Missing or non-finite value detected in row {i + 1}."))
                    End If
                Else
                    keptRows.Add(i)
                End If
            Next

            If keptRows.Count = 0 Then CoreServices.Errors.LogAndThrow(New ArgumentException("No complete rows remain after applying the missing-value policy."))
            If keptRows.Count < 3 Then CoreServices.Errors.LogAndThrow(New ArgumentException("Factor analysis requires at least three complete observations."))

            ReDim pAnalysisData(keptRows.Count - 1, pRaw - 1)
            ReDim pAnalysisRowNums(keptRows.Count - 1)
            For i As Integer = 0 To keptRows.Count - 1
                Dim srcRow As Integer = keptRows(i)
                pAnalysisRowNums(i) = rowIds(srcRow)
                For j As Integer = 0 To pRaw - 1
                    pAnalysisData(i, j) = pData(srcRow, j)
                Next
            Next

            pRemovedRowCount = nRaw - keptRows.Count
            pn = keptRows.Count
            pp = pRaw
        End Sub

        ''' <summary>
        ''' Normalizes the observation identifiers used by the analysis tables.
        ''' </summary>
        ''' <param name="nRows">Number of rows in the raw input matrix.</param>
        ''' <returns>The supplied identifiers when valid; otherwise a sequential 1-based identifier vector.</returns>
        Private Function PrepareRowIds(nRows As Integer) As Integer()
            Dim out(nRows - 1) As Integer
            If pRowNums IsNot Nothing AndAlso pRowNums.Length = nRows Then
                For i As Integer = 0 To nRows - 1
                    out(i) = pRowNums(i)
                Next
            Else
                For i As Integer = 0 To nRows - 1
                    out(i) = i + 1
                Next
            End If
            Return out
        End Function

        ''' <summary>
        ''' Builds centered and standardized versions of the cleaned data and derives the working analysis matrix.
        ''' </summary>
        ''' <remarks>
        ''' The correlation matrix is always computed because several diagnostics are defined on correlations even
        ''' when the extraction itself is requested on the covariance scale.
        ''' </remarks>
        Private Sub BuildWorkingRepresentations(cancellation As CancellationToken)
            ReDim pCenteredData(pn - 1, pp - 1)
            ReDim pStandardizedData(pn - 1, pp - 1)

            For j As Integer = 0 To pp - 1
                cancellation.ThrowIfCancellationRequested()
                Dim col() As Double = ArrayUtilities.GetColumn(pAnalysisData, j)
                Dim centered() As Double = MultivariateShared.Center(col)
                Dim standardized() As Double = MultivariateShared.Standardize(col)
                For i As Integer = 0 To pn - 1
                    pCenteredData(i, j) = centered(i)
                    pStandardizedData(i, j) = standardized(i)
                Next
            Next

            pCorrelationMatrix = MatrixStatisticsCore.SampleCovariance(pStandardizedData)
            If pMatrixType = FactorAnalysisMatrixType.Correlation Then
                pWorkingMatrix = DirectCast(pCorrelationMatrix.Clone(), Double(,))
            Else
                pWorkingMatrix = MatrixStatisticsCore.SampleCovariance(pCenteredData)
            End If
        End Sub

        ''' <summary>
        ''' Computes correlation-based factorability diagnostics such as KMO, anti-image correlations, and Bartlett's test.
        ''' </summary>
        Private Sub ComputeFactorabilityDiagnostics(cancellation As CancellationToken)
            pFactorability = FactorabilityDiagnostics.Compute(pCorrelationMatrix, pn, cancellation)
            pKmoOverall = pFactorability.Kmo
            pKmoPerVariable = pFactorability.Msa
            pAntiImageCorrelation = pFactorability.AntiImage
            pBartlettChiSquare = pFactorability.BartlettStatistic
            pBartlettDf = pFactorability.NominalDegreesOfFreedom
            pBartlettPValue = pFactorability.BartlettProbability
            pDeterminantCorrelation = pFactorability.Determinant
        End Sub

        Friend ReadOnly Property Factorability As FactorabilityDiagnostics
            Get
                Return pFactorability
            End Get
        End Property

        ''' <summary>
        ''' Eigen-decomposes the full working analysis matrix and stores the eigenpairs in descending order.
        ''' </summary>
        Private Sub ComputeInitialEigenpairs(cancellation As CancellationToken)
            Dim raw = MatrixStatisticsCore.EigenJk(pWorkingMatrix, pMaxiter, pEps, cancellation)

            Dim sorted = MultivariateShared.SortEigenpairsDescending(raw.Eigenvalues, raw.Eigenvectors)
            pInitialEigenvalues = sorted.Item1
            pInitialEigenvectors = sorted.Item2
        End Sub

        ''' <summary>
        ''' Applies the configured retention rule to determine how many factors are extracted.
        ''' </summary>
        Private Sub DetermineNumberOfFactors(workingSystem As FactorRegressionSystem, cancellation As CancellationToken)
            Dim selected As Integer
            Select Case pRetentionMethod
                Case FactorAnalysisRetentionMethod.Fixed
                    selected = Convert.ToInt32(Math.Round(pRetentionValue))

                Case FactorAnalysisRetentionMethod.Eigenvalue
                    selected = pInitialEigenvalues.TakeWhile(Function(x) x >= pRetentionValue).Count()

                Case FactorAnalysisRetentionMethod.Variance
                    selected = workingSystem.CumulativeVarianceCount(pRetentionValue, pInitialEigenvalues, pInitialEigenvectors, cancellation)
            End Select

            pRuleSelectedFactors = selected
            Dim requested = Math.Max(1, selected)
            If requested > pNumericalRank Then Throw New FactorRetentionRankException(requested, pNumericalRank)
            pNoFactors = requested
        End Sub

        ''' <summary>
        ''' Dispatches to the requested extraction routine and stores the unrotated solution.
        ''' </summary>
        Private Sub ExtractFactors(cancellation As CancellationToken)
            Select Case pExtractionMethod
                Case FactorAnalysisExtractionMethod.PrincipalComponents
                    pInitialCommunalities = MultivariateShared.DiagonalValues(pWorkingMatrix)
                    pUnrotatedLoadings = MultivariateShared.BuildLoadingsFromEigenpairs(pInitialEigenvalues, pInitialEigenvectors, pNoFactors)
                    pExtractionEigenvalues = ColumnSumsOfSquares(pUnrotatedLoadings, pUnrotatedLoadings)
                    pIterationsUsed = 1
                    pConverged = True
                    pExtractionTermination = "CLOSED_FORM"

                Case FactorAnalysisExtractionMethod.PrincipalAxis
                    ExtractPrincipalAxisFactors(cancellation)

                Case FactorAnalysisExtractionMethod.MaximumLikelihood,
                     FactorAnalysisExtractionMethod.GeneralizedLeastSquares,
                     FactorAnalysisExtractionMethod.Image,
                     FactorAnalysisExtractionMethod.Alpha
                    ExtractAdvancedFactorsInternal(cancellation)

                Case Else
                    CoreServices.Errors.LogAndThrow(New NotSupportedException($"Unsupported extraction method: {pExtractionMethod}."))
            End Select
        End Sub

        ''' <summary>
        ''' Dispatches to the advanced extraction helper embedded in this source file and copies its results into the
        ''' state fields used by the rest of the factor-analysis workflow.
        ''' </summary>
        Private Sub ExtractAdvancedFactorsInternal(cancellation As CancellationToken)
            Dim helperMethod As AdvancedFactorExtractionFamily
            Select Case pExtractionMethod
                Case FactorAnalysisExtractionMethod.MaximumLikelihood
                    helperMethod = AdvancedFactorExtractionFamily.MaximumLikelihood
                Case FactorAnalysisExtractionMethod.GeneralizedLeastSquares
                    helperMethod = AdvancedFactorExtractionFamily.GeneralizedLeastSquares
                Case FactorAnalysisExtractionMethod.Image
                    helperMethod = AdvancedFactorExtractionFamily.Image
                Case FactorAnalysisExtractionMethod.Alpha
                    helperMethod = AdvancedFactorExtractionFamily.Alpha
                Case Else
                    CoreServices.Errors.LogAndThrow(New InvalidOperationException($"Unsupported advanced extraction method: {pExtractionMethod}."))
                    Exit Sub
            End Select

            Dim initialCommunalities() As Double = Nothing
            If pExtractionMethod <> FactorAnalysisExtractionMethod.Image Then
                initialCommunalities = BuildInitialCommunalityVector(MultivariateShared.DiagonalValues(pWorkingMatrix), cancellation)
            End If

            Dim adv = FactorAnalysisAdvancedExtraction.ExtractAdvancedFactors(
                analysisMatrix:=pWorkingMatrix,
                correlationMatrix:=pCorrelationMatrix,
                numberOfFactors:=pNoFactors,
                method:=helperMethod,
                initialCommunalities:=initialCommunalities,
                maxIterations:=pMaxiter,
                epsilon:=pEps,
                cancellation:=cancellation,
                includeMatrixInError:=Not pPortableFit)

            pInitialCommunalities = If(adv.InitialCommunalities Is Nothing, Nothing, CType(adv.InitialCommunalities.Clone(), Double()))
            pUnrotatedLoadings = DirectCast(adv.Loadings.Clone(), Double(,))
            pExtractionEigenvalues = If(adv.ExtractionEigenvalues Is Nothing, Nothing, CType(adv.ExtractionEigenvalues.Clone(), Double()))
            pIterationsUsed = adv.Iterations
            pConverged = adv.Converged
            pExtractionTermination = adv.Termination
            pGlsDiagnostics = adv.GlsDiagnostics
        End Sub

        ''' <summary>
        ''' Performs iterative principal-axis factoring by repeatedly replacing the diagonal with updated communalities.
        ''' </summary>
        ''' <remarks>
        ''' At each iteration the reduced matrix is eigen-decomposed, factor loadings are rebuilt from the leading
        ''' eigenpairs, and communalities are updated from the row-wise sums of squared loadings.
        ''' </remarks>
        Private Sub ExtractPrincipalAxisFactors(cancellation As CancellationToken)
            Dim targetDiag() As Double = MultivariateShared.DiagonalValues(pWorkingMatrix)
            Dim h2() As Double = BuildInitialCommunalityVector(targetDiag, cancellation)
            pInitialCommunalities = CType(h2.Clone(), Double())
            Dim loadings(,) As Double = Nothing
            Dim iter As Integer
            Dim converged As Boolean = False

            For iter = 1 To pMaxiter
                cancellation.ThrowIfCancellationRequested()
                Dim reduced(,) As Double = DirectCast(pWorkingMatrix.Clone(), Double(,))
                For i As Integer = 0 To pp - 1
                    reduced(i, i) = h2(i)
                Next

                loadings = FactorSignedSpectrum.PositiveLoadings(reduced, pNoFactors, cancellation)
                Dim newH2() As Double = RowSumsOfSquares(loadings)
                For i As Integer = 0 To pp - 1
                    newH2(i) = MultivariateShared.Clamp(newH2(i), 0.0, Math.Max(0.0, targetDiag(i) - pEps))
                Next

                Dim delta As Double = MultivariateShared.MaxAbsDifference(h2, newH2)
                h2 = newH2
                If delta <= pEps Then
                    converged = True
                    Exit For
                End If
            Next

            pUnrotatedLoadings = loadings
            pExtractionEigenvalues = ColumnSumsOfSquares(loadings, loadings)
            pIterationsUsed = Math.Min(iter, pMaxiter)
            pConverged = converged
            pExtractionTermination = If(converged, "TOLERANCE_MET", "ITERATION_LIMIT")

            If Not converged Then
                CoreServices.Log("Principal-axis factoring did not meet the convergence tolerance before the maximum iteration count.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
            End If
        End Sub

        ''' <summary>
        ''' Creates the starting communality vector used by principal-axis factoring.
        ''' </summary>
        ''' <param name="targetDiag">Diagonal variances of the working analysis matrix.</param>
        ''' <returns>A vector of starting communalities on the same scale as the working matrix diagonal.</returns>
        Private Function BuildInitialCommunalityVector(targetDiag() As Double, cancellation As CancellationToken) As Double()
            If pCommunalityInitialization = FactorAnalysisCommunalityInitialization.One Then
                Return CType(targetDiag.Clone(), Double())
            End If
            Return FactorSmc.InitialCommunalities(pCorrelationMatrix, targetDiag, cancellation)
        End Function

        ''' <summary>
        ''' Applies the requested post-extraction rotation and stores the final pattern/structure representation.
        ''' </summary>
        Private Sub RotateFactors(cancellation As CancellationToken)
            Dim rotation As FactorRotationResult
            If Not [Enum].IsDefined(GetType(FactorAnalysisRotationMethod), pRotationMethod) Then
                CoreServices.Errors.LogAndThrow(New NotSupportedException($"Unsupported rotation method: {pRotationMethod}."))
                Return
            End If
            If pNoFactors = 1 OrElse pRotationMethod = FactorAnalysisRotationMethod.None Then
                rotation = New FactorRotationResult With {
                    .Loadings = DirectCast(pUnrotatedLoadings.Clone(), Double(,)),
                    .StructureMatrix = DirectCast(pUnrotatedLoadings.Clone(), Double(,)),
                    .Phi = MatrixArithmeticCore.IdentityMatrix(pNoFactors - 1),
                    .Transform = MatrixArithmeticCore.IdentityMatrix(pNoFactors - 1),
                    .Iterations = 0,
                    .Converged = True,
                    .Label = "None"
                }
            Else
                Select Case pRotationMethod
                    Case FactorAnalysisRotationMethod.Varimax
                        rotation = OrthomaxRotate(pUnrotatedLoadings, 1.0, "Varimax", cancellation)
                    Case FactorAnalysisRotationMethod.Quartimax
                        rotation = OrthomaxRotate(pUnrotatedLoadings, 0.0, "Quartimax", cancellation)
                    Case FactorAnalysisRotationMethod.Equamax
                        rotation = OrthomaxRotate(pUnrotatedLoadings, pNoFactors / 2.0, "Equamax", cancellation)
                    Case Else
                        rotation = PromaxRotate(pUnrotatedLoadings, cancellation)
                End Select
            End If

            pPatternMatrix = rotation.Loadings
            pStructureMatrix = rotation.StructureMatrix
            pPhi = rotation.Phi
            pRotationTransform = rotation.Transform
            pRotationIterations = rotation.Iterations
            pRotationConverged = rotation.Converged
            pRotationLabel = rotation.Label
        End Sub

        ''' <summary>
        ''' Applies an orthomax-family rotation to an unrotated loading matrix.
        ''' </summary>
        ''' <param name="loadings">Unrotated loading matrix.</param>
        ''' <param name="gamma">Orthomax family parameter. Common values are 0 for quartimax and 1 for varimax.</param>
        ''' <param name="label">Human-readable name stored alongside the rotation result.</param>
        ''' <returns>A fully populated <see cref="FactorRotationResult"/> describing the rotated orthogonal solution.</returns>
        Private Function OrthomaxRotate(loadings(,) As Double, gamma As Double, label As String,
                                        cancellation As CancellationToken) As FactorRotationResult
            Dim m As Integer = loadings.GetLength(1)
            Dim p As Integer = loadings.GetLength(0)
            Dim rot(m - 1, m - 1) As Double
            For i As Integer = 0 To m - 1
                rot(i, i) = 1.0
            Next

            If Not HasFiniteValues(loadings) Then Throw New FactorRotationDomainException("The loadings are not finite.")
            Dim work = If(pUseKaiserNormalization, KaiserNormalize(loadings), UnitScale(loadings))
            Dim gammaPerRow = gamma / p
            Const roundoff As Double = 64.0 * 2.2204460492503131E-16

            Dim converged As Boolean = False
            Dim iter As Integer
            For iter = 1 To pMaxiter
                cancellation.ThrowIfCancellationRequested()
                Dim maxAngle As Double = 0.0
                For j As Integer = 0 To m - 2
                    For k As Integer = j + 1 To m - 1
                        Dim sumU As Double = 0.0
                        Dim sumV As Double = 0.0
                        Dim sumUUminusVV As Double = 0.0
                        Dim sumUV As Double = 0.0
                        Dim pairMagnitude As Double = 0.0

                        For i As Integer = 0 To p - 1
                            Dim x = work(i, j), y = work(i, k)
                            Dim u = x * x - y * y, v = 2.0 * x * y
                            sumU += u
                            sumV += v
                            sumUUminusVV += u * u - v * v
                            sumUV += u * v
                            pairMagnitude += u * u + v * v
                        Next

                        ' The varying part of Q is (c cos(4 angle) + d sin(4 angle)) / 4.
                        Dim c As Double = sumUUminusVV - gammaPerRow * (sumU * sumU - sumV * sumV)
                        Dim d As Double = 2.0 * (sumUV - gammaPerRow * sumU * sumV)
                        If Math.Max(Math.Abs(c), Math.Abs(d)) <= roundoff * (1.0 + gamma) * pairMagnitude Then Continue For
                        Dim angle As Double = 0.25 * Math.Atan2(d, c)
                        maxAngle = Math.Max(maxAngle, Math.Abs(angle))

                        If Math.Abs(angle) > 0.0 Then
                            ApplyOrthogonalPairRotation(work, j, k, angle)
                            ApplyOrthogonalPairRotation(rot, j, k, angle)
                        End If
                    Next
                Next

                If maxAngle <= pEps Then
                    converged = True
                    Exit For
                End If
            Next

            ' Applying the recorded rotation on the original rows restores their
            ' Kaiser lengths or the common working scale without rounding a norm twice.
            Dim finalLoadings = MatrixArithmeticCore.Multiply(loadings, rot)
            If Not HasFiniteValues(finalLoadings) Then Throw New FactorRotationDomainException("The rotated loadings are not finite.")
            Dim struct(,) As Double = DirectCast(finalLoadings.Clone(), Double(,))
            Return New FactorRotationResult With {
                .Loadings = finalLoadings,
                .StructureMatrix = struct,
                .Phi = MatrixArithmeticCore.IdentityMatrix(m - 1),
                .Transform = rot,
                .Iterations = Math.Min(iter, pMaxiter),
                .Converged = converged,
                .Label = label
            }
        End Function

        ''' <summary>
        ''' Applies promax rotation by first obtaining a varimax solution and then fitting an oblique target transformation.
        ''' </summary>
        ''' <param name="loadings">Unrotated loading matrix.</param>
        ''' <returns>A rotation result containing the oblique pattern matrix, structure matrix, factor correlations, and transformation matrix.</returns>
        Private Function PromaxRotate(loadings(,) As Double, cancellation As CancellationToken) As FactorRotationResult
            If Double.IsNaN(pPromaxPower) OrElse Double.IsInfinity(pPromaxPower) Then
                Throw New FactorRotationDomainException("Promax power must be finite.")
            End If
            Dim orth As FactorRotationResult = OrthomaxRotate(loadings, 1.0, "Varimax", cancellation)
            Dim a = UnitScale(orth.Loadings)
            Dim p As Integer = a.GetLength(0)
            Dim m As Integer = a.GetLength(1)

            Dim target(p - 1, m - 1) As Double
            For j As Integer = 0 To m - 1
                cancellation.ThrowIfCancellationRequested()
                Dim maximum As Double = 0.0
                For i As Integer = 0 To p - 1
                    maximum = Math.Max(maximum, Math.Abs(a(i, j)))
                Next
                If maximum = 0.0 Then Throw New FactorRotationDomainException("A Promax target column has no resolved loadings.")
                For i As Integer = 0 To p - 1
                    ' A positive target-column scale cancels in factor normalization.
                    ' Powers of [0,1] cannot overflow and at least one entry has unit magnitude.
                    Dim value = a(i, j) / maximum
                    target(i, j) = Math.Sign(value) * Math.Pow(Math.Abs(value), pPromaxPower)
                Next
            Next

            Dim design = QualifiedPromaxQr(a, "The Promax loading basis is rank-deficient or ill-conditioned.", cancellation)
            Dim coefficients = MatrixDecompositionCore.SolveQr(design, target)
            Dim residual = MatrixArithmeticCore.Subtract(MatrixArithmeticCore.Multiply(a, coefficients), target)
            Dim projectedResidual = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Transpose(design.Q), residual)
            Dim lsScale = MatrixInfinityNorm(a) * MatrixInfinityNorm(coefficients) + MatrixInfinityNorm(target)
            If Not HasFiniteValues(projectedResidual) OrElse MatrixInfinityNorm(projectedResidual) > RelativeResolution() * lsScale Then
                Throw New FactorRotationDomainException("The Promax least-squares target did not resolve.")
            End If

            Dim transform = UnitScale(coefficients)
            Dim inverse = MatrixDecompositionCore.SolveQr(
                QualifiedPromaxQr(transform, "The Promax transformation is rank-deficient or ill-conditioned.", cancellation),
                MatrixArithmeticCore.IdentityMatrix(m - 1))

            ' Row norms of T^-1 give the factor standard deviations. Apply the
            ' same reciprocal changes to the inverse rows and transformation columns.
            For i As Integer = 0 To m - 1
                Dim lengthSquared As Double = 0.0
                For j As Integer = 0 To m - 1
                    lengthSquared += inverse(i, j) * inverse(i, j)
                Next
                Dim length = Math.Sqrt(lengthSquared)
                If length <= 0.0 OrElse Double.IsNaN(length) OrElse Double.IsInfinity(length) Then
                    Throw New FactorRotationDomainException("The Promax factor scale could not be resolved.")
                End If
                For j As Integer = 0 To m - 1
                    transform(j, i) *= length
                    inverse(i, j) /= length
                Next
            Next

            Dim phi = MatrixArithmeticCore.Multiply(inverse, MatrixArithmeticCore.Transpose(inverse))
            Dim identity = MatrixArithmeticCore.IdentityMatrix(m - 1)
            Dim inverseError = MatrixArithmeticCore.Subtract(MatrixArithmeticCore.Multiply(inverse, transform), identity)
            If Not HasFiniteValues(phi) OrElse Not HasFiniteValues(inverseError) OrElse
               MatrixInfinityNorm(inverseError) > Math.Sqrt(RelativeResolution()) Then
                Throw New FactorRotationDomainException("The normalized Promax transformation did not resolve.")
            End If
            For i As Integer = 0 To m - 1
                If Math.Abs(phi(i, i) - 1.0) > RelativeResolution() Then
                    Throw New FactorRotationDomainException("The Promax factor correlations could not be standardized.")
                End If
            Next
            Dim fault As Integer
            Dim lower = MatrixFactorizationCore.Cholesky(phi, fault, errorRaise:=False)
            If fault <> 0 OrElse Not HasFiniteValues(lower) Then
                Throw New FactorRotationDomainException("The Promax factor correlations are not positive definite.")
            End If
            Dim totalTransform = MatrixArithmeticCore.Multiply(orth.Transform, transform)
            Dim pattern = MatrixArithmeticCore.Multiply(loadings, totalTransform)
            Dim struct = MatrixArithmeticCore.Multiply(pattern, phi)
            If Not HasFiniteValues(pattern) OrElse Not HasFiniteValues(struct) Then
                Throw New FactorRotationDomainException("The Promax loadings exceed the representable scale.")
            End If

            Return New FactorRotationResult With {
                .Loadings = pattern,
                .StructureMatrix = struct,
                .Phi = phi,
                .Transform = totalTransform,
                .Iterations = orth.Iterations + 1,
                .Converged = orth.Converged,
                .Label = "Promax"
            }
        End Function

        Private Function QualifiedPromaxQr(matrix(,) As Double, failure As String,
                                           cancellation As CancellationToken) As MatrixDecompositionCore.QrResult
            cancellation.ThrowIfCancellationRequested()
            If Not HasFiniteValues(matrix) Then Throw New FactorRotationDomainException(failure)
            Dim qr = MatrixDecompositionCore.DecomposeQr(matrix, RelativeResolution())
            Dim maximum = MatrixInfinityNorm(qr.R)
            Dim dimension = qr.R.GetUpperBound(0)
            If maximum <= 0.0 Then Throw New FactorRotationDomainException(failure)
            For i As Integer = 0 To dimension
                If Math.Abs(qr.R(i, i)) <= maximum * RelativeResolution() Then
                    Throw New FactorRotationDomainException(failure)
                End If
            Next
            Dim identity = MatrixArithmeticCore.IdentityMatrix(dimension)
            Dim inverse = MatrixDecompositionCore.SolveQr(New MatrixDecompositionCore.QrResult With {.Q = identity, .R = qr.R}, identity)
            ' Forming a correlation from the inverse can square the condition
            ' number. Require that its reciprocal remains above roundoff.
            If Not HasFiniteValues(inverse) OrElse maximum * MatrixInfinityNorm(inverse) >= 1.0 / Math.Sqrt(RelativeResolution()) Then
                Throw New FactorRotationDomainException(failure)
            End If
            Return qr
        End Function

        Private Shared Function MatrixInfinityNorm(matrix(,) As Double) As Double
            Dim maximum As Double = 0.0
            For i As Integer = 0 To matrix.GetUpperBound(0)
                Dim rowSum As Double = 0.0
                For j As Integer = 0 To matrix.GetUpperBound(1)
                    rowSum += Math.Abs(matrix(i, j))
                Next
                maximum = Math.Max(maximum, rowSum)
            Next
            Return maximum
        End Function

        Private Shared Function UnitScale(matrix(,) As Double) As Double(,)
            Dim maximum As Double = 0.0
            For Each value As Double In matrix
                maximum = Math.Max(maximum, Math.Abs(value))
            Next
            Dim scaled = DirectCast(matrix.Clone(), Double(,))
            If maximum = 0.0 Then Return scaled
            For i As Integer = 0 To scaled.GetUpperBound(0)
                For j As Integer = 0 To scaled.GetUpperBound(1)
                    scaled(i, j) /= maximum
                Next
            Next
            Return scaled
        End Function

        ''' <summary>
        ''' Reconstructs the common, reproduced, and residual matrices implied by the fitted factor model.
        ''' </summary>
        Private Sub BuildModelMatrices()
            pCommonVarianceMatrix = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Multiply(pPatternMatrix, pPhi), MatrixArithmeticCore.Transpose(pPatternMatrix))
            ReDim pCommunalities(pp - 1)
            ReDim pUniquenesses(pp - 1)
            For i As Integer = 0 To pp - 1
                If pGlsDiagnostics IsNot Nothing Then
                    pCommunalities(i) = pCommonVarianceMatrix(i, i)
                    pUniquenesses(i) = pGlsDiagnostics.Uniquenesses(i)
                Else
                    pCommunalities(i) = MultivariateShared.Clamp(pCommonVarianceMatrix(i, i), 0.0, pWorkingMatrix(i, i))
                    If pUnboundedCommonCovariance Is Nothing AndAlso
                       pCommunalities(i) <> pCommonVarianceMatrix(i, i) Then
                        pUnboundedCommonCovariance = DirectCast(pCommonVarianceMatrix.Clone(), Double(,))
                    End If
                    pCommonVarianceMatrix(i, i) = pCommunalities(i)
                    pUniquenesses(i) = Math.Max(0.0, pWorkingMatrix(i, i) - pCommunalities(i))
                End If
            Next

            pReproducedMatrix = DirectCast(pCommonVarianceMatrix.Clone(), Double(,))
            For i As Integer = 0 To pp - 1
                pReproducedMatrix(i, i) += pUniquenesses(i)
            Next
            pResidualMatrix = MatrixArithmeticCore.Subtract(pWorkingMatrix, pReproducedMatrix)
            pRmsr = ComputeRmsrOffDiagonal(pResidualMatrix)
        End Sub

        ''' <summary>
        ''' Computes factor-score coefficients and observation-level scores using the requested scoring rule.
        ''' </summary>
        Private Sub ComputeFactorScores(workingSystem As FactorRegressionSystem, qualify As Boolean,
                                        cancellation As CancellationToken)
            If pScoreMethod = FactorAnalysisScoreMethod.None Then Exit Sub
            Dim scoreInput = If(pMatrixType = FactorAnalysisMatrixType.Correlation, pStandardizedData, pCenteredData)
            If pScoreMethod = FactorAnalysisScoreMethod.Regression Then
                ComputeRegressionScores(workingSystem, scoreInput, cancellation)
                Return
            End If

            Dim psiInv(pp - 1, pp - 1) As Double
            For i As Integer = 0 To pp - 1
                psiInv(i, i) = 1.0 / Math.Max(pUniquenesses(i), pEps)
            Next

            Select Case pScoreMethod
                Case FactorAnalysisScoreMethod.Bartlett
                    Dim ptPsiInv As Double(,) = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Transpose(pPatternMatrix), psiInv)
                    Dim mid As Double(,) = MatrixArithmeticCore.Multiply(ptPsiInv, pPatternMatrix)
                    If qualify Then
                        If Not HasFiniteValues(mid) Then Return
                        For factor = 0 To pNoFactors - 1
                            If Not IsNumericallyResolvedFactor(factor) Then Return
                        Next
                        Dim fault As Integer
                        Dim lower = MatrixFactorizationCore.Cholesky(mid, fault, errorRaise:=False)
                        If fault <> 0 OrElse Not HasFiniteValues(lower) Then Return
                        Dim relativePivot = Math.Sqrt(RelativeResolution())
                        For factor = 0 To pNoFactors - 1
                            If lower(factor, factor) / Math.Sqrt(mid(factor, factor)) <= relativePivot Then Return
                        Next
                    End If
                    pScoreCoefficientMatrix = MatrixArithmeticCore.Multiply(psiInv, MatrixArithmeticCore.Multiply(pPatternMatrix, ModelInverse(mid)))

                Case Else
                    CoreServices.Errors.LogAndThrow(New NotSupportedException($"Unsupported factor score method: {pScoreMethod}."))
            End Select

            pScores = MatrixArithmeticCore.Multiply(scoreInput, pScoreCoefficientMatrix)
            If qualify AndAlso (Not HasFiniteValues(pScoreCoefficientMatrix) OrElse Not HasFiniteValues(pScores)) Then
                pScoreCoefficientMatrix = Nothing
                pScores = Nothing
            End If
        End Sub

        Private Sub ComputeRegressionScores(system As FactorRegressionSystem, scoreInput(,) As Double,
                                            cancellation As CancellationToken)
            Dim coefficients(,) As Double = Nothing
            If Not system.TrySolve(pStructureMatrix, cancellation, coefficients, pRegressionScoreFailure) Then Return

            Dim values(scoreInput.GetUpperBound(0), coefficients.GetUpperBound(1)) As Double
            For row = 0 To values.GetUpperBound(0)
                cancellation.ThrowIfCancellationRequested()
                For factor = 0 To values.GetUpperBound(1)
                    Dim score As Double = 0.0
                    For variable = 0 To scoreInput.GetUpperBound(1)
                        score += scoreInput(row, variable) * coefficients(variable, factor)
                    Next
                    If Double.IsNaN(score) OrElse Double.IsInfinity(score) Then
                        pRegressionScoreFailure = "nonfinite"
                        Return
                    End If
                    values(row, factor) = score
                Next
            Next
            pScoreCoefficientMatrix = coefficients
            pScores = values
        End Sub

        Private Function ModelInverse(matrix(,) As Double) As Double(,)
            Return MultivariateShared.SafeInverse(matrix, includeMatrixInError:=Not pPortableFit)
        End Function

        ''' <summary>
        ''' Computes factor-wise sums of squares from a pattern/structure representation.
        ''' </summary>
        ''' <param name="pattern">Pattern matrix.</param>
        ''' <param name="struct">Structure matrix.</param>
        ''' <returns>A vector of factor-wise sums of squares.</returns>
        Private Function ColumnSumsOfSquares(pattern(,) As Double, struct(,) As Double) As Double()
            Dim out(pattern.GetLength(1) - 1) As Double
            For j As Integer = 0 To pattern.GetLength(1) - 1
                Dim s As Double = 0.0
                For i As Integer = 0 To pattern.GetLength(0) - 1
                    s += pattern(i, j) * struct(i, j)
                Next
                out(j) = s
            Next
            Return out
        End Function

        ''' <summary>
        ''' Expresses a vector of values as percentages of a supplied total.
        ''' </summary>
        ''' <param name="values">Values to rescale.</param>
        ''' <param name="total">Denominator used for the percentage calculation.</param>
        ''' <returns>A percentage vector.</returns>
        Private Function PercentOfTotal(values() As Double, total As Double) As Double()
            Dim out(values.Length - 1) As Double
            If total <= 0.0 Then Return out
            For i As Integer = 0 To values.Length - 1
                out(i) = 100.0 * values(i) / total
            Next
            Return out
        End Function

        ''' <summary>
        ''' Computes the cumulative running totals of a numeric vector.
        ''' </summary>
        ''' <param name="values">Input vector.</param>
        ''' <returns>Cumulative sums with the same length as <paramref name="values"/>.</returns>
        Private Function Cumulative(values() As Double) As Double()
            Dim out(values.Length - 1) As Double
            Dim s As Double = 0.0
            For i As Integer = 0 To values.Length - 1
                s += values(i)
                out(i) = s
            Next
            Return out
        End Function

        ''' <summary>
        ''' Computes total variance as the trace of the working analysis matrix.
        ''' </summary>
        ''' <param name="mat">Square covariance or correlation matrix.</param>
        ''' <returns>The sum of diagonal entries.</returns>
        Private Function TotalVariance(mat(,) As Double) As Double
            Dim s As Double = 0.0
            For i As Integer = 0 To Math.Min(mat.GetLength(0), mat.GetLength(1)) - 1
                s += mat(i, i)
            Next
            Return s
        End Function

        ''' <summary>
        ''' Applies a planar orthogonal rotation to two selected columns of a matrix.
        ''' </summary>
        ''' <param name="mat">Matrix whose columns are rotated in place.</param>
        ''' <param name="col1">Index of the first column.</param>
        ''' <param name="col2">Index of the second column.</param>
        ''' <param name="angle">Rotation angle in radians.</param>
        Private Sub ApplyOrthogonalPairRotation(ByRef mat(,) As Double, col1 As Integer, col2 As Integer, angle As Double)
            Dim c As Double = Math.Cos(angle)
            Dim s As Double = Math.Sin(angle)
            For i As Integer = 0 To mat.GetLength(0) - 1
                Dim x As Double = mat(i, col1)
                Dim y As Double = mat(i, col2)
                mat(i, col1) = x * c + y * s
                mat(i, col2) = -x * s + y * c
            Next
        End Sub

        ''' <summary>
        ''' Applies Kaiser row normalization to a loading matrix.
        ''' </summary>
        ''' <param name="loadings">Input loading matrix.</param>
        ''' <returns>The normalized loading matrix.</returns>
        Private Shared Function KaiserNormalize(loadings(,) As Double) As Double(,)
            Dim p As Integer = loadings.GetLength(0)
            Dim m As Integer = loadings.GetLength(1)
            Dim out(p - 1, m - 1) As Double
            For i As Integer = 0 To p - 1
                Dim maximum As Double = 0.0
                For j As Integer = 0 To m - 1
                    maximum = Math.Max(maximum, Math.Abs(loadings(i, j)))
                Next
                If maximum = 0.0 Then Continue For
                Dim scaledSquares As Double = 0.0
                For j As Integer = 0 To m - 1
                    out(i, j) = loadings(i, j) / maximum
                    scaledSquares += out(i, j) * out(i, j)
                Next
                Dim scaledLength = Math.Sqrt(scaledSquares)
                For j As Integer = 0 To m - 1
                    out(i, j) /= scaledLength
                Next
            Next
            Return out
        End Function

        ''' <summary>
        ''' Computes the root mean square of the off-diagonal entries of a residual matrix.
        ''' </summary>
        ''' <param name="mat">Residual matrix.</param>
        ''' <returns>The off-diagonal RMSR value.</returns>
        Private Function ComputeRmsrOffDiagonal(mat(,) As Double) As Double
            Dim s As Double = 0.0
            Dim nOff As Integer = 0
            For i As Integer = 0 To mat.GetLength(0) - 1
                For j As Integer = 0 To mat.GetLength(1) - 1
                    If i <> j Then
                        s += mat(i, j) * mat(i, j)
                        nOff += 1
                    End If
                Next
            Next
            If nOff = 0 Then Return 0.0
            Return Math.Sqrt(s / nOff)
        End Function

    End Class

    Friend NotInheritable Class FactorRetentionRankException
        Inherits ArgumentException

        Friend Sub New(selectedCount As Integer, workingRank As Integer)
            MyBase.New($"The selected factors exceed the numerical rank of the working matrix. Selected: {selectedCount}. Rank: {workingRank}.")
            Me.SelectedCount = selectedCount
            Me.WorkingRank = workingRank
        End Sub

        Friend ReadOnly Property SelectedCount As Integer
        Friend ReadOnly Property WorkingRank As Integer
    End Class

    Friend NotInheritable Class FactorVarianceRetentionException
        Inherits ArgumentException

        Friend Sub New()
            MyBase.New("The working spectrum could not resolve the requested cumulative variance retention.")
        End Sub
    End Class

    Friend NotInheritable Class FactorWorkingRankException
        Inherits ArgumentException

        Friend Sub New(message As String)
            MyBase.New(message)
        End Sub
    End Class

    Friend NotInheritable Class FactorRotationDomainException
        Inherits ArgumentException

        Friend Sub New(message As String)
            MyBase.New(message)
        End Sub
    End Class

    ''' <summary>
    ''' Enumerates the additional exploratory-factor-extraction families implemented by
    ''' <see cref="FactorAnalysisAdvancedExtraction"/>.
    ''' </summary>
    Public Enum AdvancedFactorExtractionFamily
        ''' <summary>
        ''' Maximum-likelihood common-factor extraction based on optimization of the unique variances.
        ''' </summary>
        MaximumLikelihood = 0

        ''' <summary>
        ''' Generalized-least-squares extraction based on weighted residual minimization.
        ''' </summary>
        GeneralizedLeastSquares = 1

        ''' <summary>
        ''' Image factoring based on the image-correlation matrix implied by the inverse correlation matrix.
        ''' </summary>
        Image = 2

        ''' <summary>
        ''' Alpha factoring based on iterative re-estimation of communalities on the correlation scale.
        ''' </summary>
        Alpha = 3
    End Enum

    ''' <summary>
    ''' Stores the result of one advanced extraction run.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' The object is intentionally lightweight so it can be copied into the existing
    ''' <c>FactorAnalysis</c> workflow with minimal changes.
    ''' </para>
    ''' <para>
    ''' Typical integration points in the current factor-analysis class are:
    ''' </para>
    ''' <list type="bullet">
    '''   <item><description><c>InitialCommunalities</c> -> <c>pInitialCommunalities</c></description></item>
    '''   <item><description><c>Loadings</c> -> <c>pUnrotatedLoadings</c></description></item>
    '''   <item><description><c>ExtractionEigenvalues</c> -> <c>pExtractionEigenvalues</c></description></item>
    '''   <item><description><c>Iterations</c> -> <c>pIterationsUsed</c></description></item>
    '''   <item><description><c>Converged</c> -> <c>pConverged</c></description></item>
    ''' </list>
    ''' </remarks>
    Public Class AdvancedFactorExtractionResult

        ''' <summary>
        ''' Gets or sets the family used to obtain the solution.
        ''' </summary>
        Public Property Method As AdvancedFactorExtractionFamily

        ''' <summary>
        ''' Gets or sets a human-readable method label.
        ''' </summary>
        Public Property MethodLabel As String

        Public Property GlsDiagnostics As JointCovarianceGls.FitResult

        ''' <summary>
        ''' Gets or sets the unrotated loading matrix on the metric of the supplied analysis matrix.
        ''' </summary>
        Public Property Loadings As Double(,)

        ''' <summary>
        ''' Gets or sets the factor-wise sums of squares derived from the loading matrix.
        ''' </summary>
        Public Property ExtractionEigenvalues As Double()

        ''' <summary>
        ''' Gets or sets the starting communalities used by the extraction routine.
        ''' </summary>
        Public Property InitialCommunalities As Double()

        ''' <summary>
        ''' Gets or sets the final communalities reproduced by the extracted loading matrix.
        ''' </summary>
        Public Property Communalities As Double()

        ''' <summary>
        ''' Gets or sets the final uniqueness estimates on the metric of the supplied analysis matrix.
        ''' </summary>
        Public Property Uniquenesses As Double()

        ''' <summary>
        ''' Gets or sets the optimizer objective value, when the extraction method is formulated as an optimization problem.
        ''' </summary>
        Public Property ObjectiveValue As Double

        ''' <summary>
        ''' Gets or sets the number of iterations used by the extraction routine.
        ''' </summary>
        Public Property Iterations As Integer

        ''' <summary>
        ''' Gets or sets a value indicating whether the iterative procedure satisfied the requested convergence criterion.
        ''' </summary>
        Public Property Converged As Boolean
        Friend Property Termination As String

        ''' <summary>
        ''' Gets or sets the correlation-scale working matrix that was directly factored by the method.
        ''' </summary>
        Public Property CorrelationScaleWorkingMatrix As Double(,)

        ''' <summary>
        ''' Gets or sets the metric-scale working matrix that was directly factored by the method.
        ''' </summary>
        Public Property MetricScaleWorkingMatrix As Double(,)

    End Class

    ''' <summary>
    ''' Provides reusable extraction engines for maximum-likelihood, generalized-least-squares,
    ''' image, and alpha factor analysis.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' The existing <c>FactorAnalysis</c> class already handles data preparation, rotation, scoring,
    ''' diagnostics, and result wrapping. This module focuses only on the extraction step so it can be
    ''' dropped into that workflow without duplicating the surrounding machinery.
    ''' </para>
    ''' <para>
    ''' Design choices used here:
    ''' </para>
    ''' <list type="bullet">
    '''   <item><description>Maximum-likelihood extraction follows the classic uniqueness optimization used by <c>factanal</c> and related implementations.</description></item>
    '''   <item><description>Generalized-least-squares extraction minimizes the normal-theory joint covariance criterion including uniqueness; it does not use psych's distinct GLS profile.</description></item>
    '''   <item><description>Image and alpha factoring are implemented on the correlation scale and are then rescaled back to the metric of the supplied analysis matrix.</description></item>
    '''   <item><description>All methods rely only on the matrix algebra already present in the project.</description></item>
    ''' </list>
    ''' </remarks>
    Public Module FactorAnalysisAdvancedExtraction

        ''' <summary>
        ''' Stores the internal state returned by the generic uniqueness optimizer.
        ''' </summary>
        Private Class OptimizationState
            Public Psi() As Double
            Public ObjectiveValue As Double
            Public Iterations As Integer
            Public Converged As Boolean
            Public Termination As String
        End Class

        ''' <summary>
        ''' Runs one of the advanced extraction families and returns a standardized extraction result object.
        ''' </summary>
        ''' <param name="analysisMatrix">
        ''' Square covariance or correlation matrix on the user-selected analysis metric.
        ''' This matrix defines the scale of the returned loadings, communalities, and uniquenesses.
        ''' </param>
        ''' <param name="correlationMatrix">
        ''' Correlation matrix associated with <paramref name="analysisMatrix"/>.
        ''' It is used for squared-multiple-correlation starts and for the image/alpha families.
        ''' </param>
        ''' <param name="numberOfFactors">Requested number of common factors.</param>
        ''' <param name="method">Advanced extraction family to run.</param>
        ''' <param name="initialCommunalities">
        ''' Optional starting communalities on the metric of <paramref name="analysisMatrix"/>.
        ''' When omitted, squared-multiple-correlation starts are used and scaled to the matrix diagonal.
        ''' </param>
        ''' <param name="maxIterations">Maximum number of optimizer or communality-update iterations.</param>
        ''' <param name="epsilon">Absolute convergence tolerance.</param>
        ''' <returns>A fully populated extraction-result object.</returns>
        Public Function ExtractAdvancedFactors(analysisMatrix(,) As Double,
                                               correlationMatrix(,) As Double,
                                               numberOfFactors As Integer,
                                               method As AdvancedFactorExtractionFamily,
                                               Optional initialCommunalities() As Double = Nothing,
                                               Optional maxIterations As Integer = 250,
                                               Optional epsilon As Double = 0.000001) As AdvancedFactorExtractionResult
            Return ExtractAdvancedFactors(analysisMatrix, correlationMatrix, numberOfFactors, method,
                                          initialCommunalities, maxIterations, epsilon, CancellationToken.None, includeMatrixInError:=True)
        End Function

        Friend Function ExtractAdvancedFactors(analysisMatrix(,) As Double, correlationMatrix(,) As Double,
                                               numberOfFactors As Integer, method As AdvancedFactorExtractionFamily,
                                               initialCommunalities() As Double, maxIterations As Integer,
                                               epsilon As Double, cancellation As CancellationToken,
                                               includeMatrixInError As Boolean) As AdvancedFactorExtractionResult
            cancellation.ThrowIfCancellationRequested()
            ValidateCommonInputs(analysisMatrix, correlationMatrix, numberOfFactors, maxIterations, epsilon)

            Select Case method
                Case AdvancedFactorExtractionFamily.MaximumLikelihood
                    Return ExtractMaximumLikelihoodFactors(analysisMatrix, correlationMatrix, numberOfFactors, initialCommunalities, maxIterations, epsilon, cancellation)

                Case AdvancedFactorExtractionFamily.GeneralizedLeastSquares
                    Return ExtractGeneralizedLeastSquaresFactors(analysisMatrix, correlationMatrix, numberOfFactors, initialCommunalities, maxIterations, epsilon, cancellation)

                Case AdvancedFactorExtractionFamily.Image
                    Return ExtractImageFactors(analysisMatrix, correlationMatrix, numberOfFactors, initialCommunalities, maxIterations, epsilon,
                                               includeMatrixInError)

                Case AdvancedFactorExtractionFamily.Alpha
                    Return ExtractAlphaFactors(analysisMatrix, correlationMatrix, numberOfFactors, initialCommunalities, maxIterations, epsilon, cancellation)

                Case Else
                    CoreServices.Errors.LogAndThrow(New NotSupportedException($"Unsupported advanced extraction family: {method}."))
                    Return Nothing
            End Select
        End Function

        ''' <summary>
        ''' Performs maximum-likelihood common-factor extraction.
        ''' </summary>
        ''' <param name="analysisMatrix">Square covariance or correlation matrix on the target metric.</param>
        ''' <param name="correlationMatrix">Correlation matrix associated with <paramref name="analysisMatrix"/>.</param>
        ''' <param name="numberOfFactors">Requested number of common factors.</param>
        ''' <param name="initialCommunalities">Optional starting communalities on the target metric.</param>
        ''' <param name="maxIterations">Maximum number of uniqueness-optimization iterations.</param>
        ''' <param name="epsilon">Absolute convergence tolerance for the projected-gradient optimizer.</param>
        ''' <returns>An extraction result containing the unrotated ML loading matrix and related quantities.</returns>
        Public Function ExtractMaximumLikelihoodFactors(analysisMatrix(,) As Double,
                                                        correlationMatrix(,) As Double,
                                                        numberOfFactors As Integer,
                                                        Optional initialCommunalities() As Double = Nothing,
                                                        Optional maxIterations As Integer = 250,
                                                        Optional epsilon As Double = 0.000001) As AdvancedFactorExtractionResult
            Return ExtractMaximumLikelihoodFactors(analysisMatrix, correlationMatrix, numberOfFactors, initialCommunalities,
                                                   maxIterations, epsilon, CancellationToken.None)
        End Function

        Private Function ExtractMaximumLikelihoodFactors(analysisMatrix(,) As Double, correlationMatrix(,) As Double,
                                                         numberOfFactors As Integer, initialCommunalities() As Double,
                                                         maxIterations As Integer, epsilon As Double,
                                                         cancellation As CancellationToken) As AdvancedFactorExtractionResult
            ValidateCommonInputs(analysisMatrix, correlationMatrix, numberOfFactors, maxIterations, epsilon)

            Dim diagS() As Double = MultivariateShared.DiagonalValues(analysisMatrix)
            Dim h2Start() As Double = GetStartingCommunalities(analysisMatrix, correlationMatrix, initialCommunalities, cancellation)
            Dim psiStart() As Double = BuildUniquenessVector(diagS, h2Start, epsilon)
            Dim lower() As Double = BuildLowerUniquenessBounds(diagS, epsilon)
            Dim upper() As Double = BuildUpperUniquenessBounds(diagS, epsilon)

            Dim opt = OptimizeUniqueVariances(psiStart,
                                              lower,
                                              upper,
                                              Function(psi) MaximumLikelihoodObjective(psi, analysisMatrix, numberOfFactors),
                                              Function(psi) MaximumLikelihoodGradient(psi, analysisMatrix, numberOfFactors),
                                              maxIterations,
                                              epsilon,
                                              cancellation)

            Dim loadings(,) As Double = BuildMaximumLikelihoodLoadings(opt.Psi, analysisMatrix, numberOfFactors)
            Dim communalities() As Double = RowSumsOfSquares(loadings)
            communalities = ClampCommunalities(communalities, diagS, epsilon)

            Dim result As New AdvancedFactorExtractionResult With {
                .Method = AdvancedFactorExtractionFamily.MaximumLikelihood,
                .MethodLabel = "Maximum Likelihood",
                .Loadings = loadings,
                .ExtractionEigenvalues = ColumnSumsOfSquares(loadings),
                .InitialCommunalities = h2Start,
                .Communalities = communalities,
                .Uniquenesses = BuildUniquenessVector(diagS, communalities, epsilon),
                .ObjectiveValue = opt.ObjectiveValue,
                .Iterations = opt.Iterations,
                .Converged = opt.Converged,
                .Termination = opt.Termination,
                .CorrelationScaleWorkingMatrix = DirectCast(correlationMatrix.Clone(), Double(,)),
                .MetricScaleWorkingMatrix = DirectCast(analysisMatrix.Clone(), Double(,))
            }

            If Not result.Converged Then
                CoreServices.Log("Maximum-likelihood factor extraction did not satisfy the convergence tolerance before the iteration limit.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
            End If

            Return result
        End Function

        ''' <summary>
        ''' Performs generalized-least-squares common-factor extraction.
        ''' </summary>
        ''' <param name="analysisMatrix">Square covariance or correlation matrix on the target metric.</param>
        ''' <param name="correlationMatrix">Correlation matrix associated with <paramref name="analysisMatrix"/>.</param>
        ''' <param name="numberOfFactors">Requested number of common factors.</param>
        ''' <param name="initialCommunalities">Optional starting communalities on the target metric.</param>
        ''' <param name="maxIterations">Maximum number of uniqueness-optimization iterations.</param>
        ''' <param name="epsilon">Absolute convergence tolerance for the projected-gradient optimizer.</param>
        ''' <returns>An extraction result containing the unrotated GLS loading matrix and related quantities.</returns>
        Public Function ExtractGeneralizedLeastSquaresFactors(analysisMatrix(,) As Double,
                                                              correlationMatrix(,) As Double,
                                                              numberOfFactors As Integer,
                                                              Optional initialCommunalities() As Double = Nothing,
                                                              Optional maxIterations As Integer = 250,
                                                              Optional epsilon As Double = 0.000001) As AdvancedFactorExtractionResult
            Return ExtractGeneralizedLeastSquaresFactors(analysisMatrix, correlationMatrix, numberOfFactors, initialCommunalities,
                                                         maxIterations, epsilon, CancellationToken.None)
        End Function

        Private Function ExtractGeneralizedLeastSquaresFactors(analysisMatrix(,) As Double, correlationMatrix(,) As Double,
                                                               numberOfFactors As Integer, initialCommunalities() As Double,
                                                               maxIterations As Integer, epsilon As Double,
                                                               cancellation As CancellationToken) As AdvancedFactorExtractionResult
            ValidateCommonInputs(analysisMatrix, correlationMatrix, numberOfFactors, maxIterations, epsilon)

            Dim diagS() As Double = MultivariateShared.DiagonalValues(analysisMatrix)
            Dim h2Start() As Double = GetStartingCommunalities(analysisMatrix, correlationMatrix, initialCommunalities, cancellation)
            Dim psiStart() As Double = BuildUniquenessVector(diagS, h2Start, epsilon)
            Dim fit = JointCovarianceGls.Fit(analysisMatrix, numberOfFactors, psiStart, maxIterations, epsilon, cancellation)
            Dim result As New AdvancedFactorExtractionResult With {
                .Method = AdvancedFactorExtractionFamily.GeneralizedLeastSquares,
                .MethodLabel = "Normal-theory joint covariance GLS",
                .Loadings = fit.Loadings,
                .ExtractionEigenvalues = ColumnSumsOfSquares(fit.Loadings),
                .InitialCommunalities = h2Start,
                .Communalities = RowSumsOfSquares(fit.Loadings),
                .Uniquenesses = fit.Uniquenesses,
                .ObjectiveValue = fit.Objective,
                .Iterations = fit.Iterations,
                .Converged = fit.Converged,
                .GlsDiagnostics = fit,
                .CorrelationScaleWorkingMatrix = DirectCast(correlationMatrix.Clone(), Double(,)),
                .MetricScaleWorkingMatrix = DirectCast(analysisMatrix.Clone(), Double(,))
            }
            Return result
        End Function

        ''' <summary>
        ''' Performs image factor analysis on the image-correlation matrix implied by the inverse correlation matrix.
        ''' </summary>
        ''' <param name="analysisMatrix">Square covariance or correlation matrix on the target metric.</param>
        ''' <param name="correlationMatrix">Correlation matrix associated with <paramref name="analysisMatrix"/>.</param>
        ''' <param name="numberOfFactors">Requested number of common factors.</param>
        ''' <param name="initialCommunalities">
        ''' Optional starting communalities on the target metric. They are recorded in the result object but are not required by the image-factor extraction itself.
        ''' </param>
        ''' <param name="maxIterations">
        ''' Present for API symmetry with the other extraction engines. The image-factor implementation itself is non-iterative.
        ''' </param>
        ''' <param name="epsilon">Small positive constant used for numerical safeguards.</param>
        ''' <returns>An extraction result containing the unrotated image-factor loading matrix and related quantities.</returns>
        Public Function ExtractImageFactors(analysisMatrix(,) As Double,
                                            correlationMatrix(,) As Double,
                                            numberOfFactors As Integer,
                                            Optional initialCommunalities() As Double = Nothing,
                                            Optional maxIterations As Integer = 250,
                                            Optional epsilon As Double = 0.000001) As AdvancedFactorExtractionResult
            Return ExtractImageFactors(analysisMatrix, correlationMatrix, numberOfFactors, initialCommunalities,
                                       maxIterations, epsilon, includeMatrixInError:=True)
        End Function

        Private Function ExtractImageFactors(analysisMatrix(,) As Double, correlationMatrix(,) As Double,
                                             numberOfFactors As Integer, initialCommunalities() As Double,
                                             maxIterations As Integer, epsilon As Double,
                                             includeMatrixInError As Boolean) As AdvancedFactorExtractionResult
            ValidateCommonInputs(analysisMatrix, correlationMatrix, numberOfFactors, maxIterations, epsilon)
            ImageDomainPolicyV1.Validate(analysisMatrix, correlationMatrix)

            Dim diagS() As Double = MultivariateShared.DiagonalValues(analysisMatrix)

            Dim invR(,) As Double
            Try
                invR = MatrixDecompositionCore.InvertMatrix(correlationMatrix, "CHOL", allowPseudoinverse:=False,
                                                            includeMatrixInError:=includeMatrixInError)
            Catch ex As ApplicationException
                Throw New ImageDomainExceptionV1("UNCERTIFIED_INVERSE")
            End Try
            ImageDomainPolicyV1.ValidateInverse(correlationMatrix, invR)
            Dim h2Start(diagS.Length - 1) As Double
            If initialCommunalities IsNot Nothing Then
                h2Start = GetStartingCommunalities(analysisMatrix, correlationMatrix, initialCommunalities)
            Else
                For i As Integer = 0 To diagS.Length - 1
                    h2Start(i) = MultivariateShared.Clamp(1 - 1 / invR(i, i), 0, 0.999999) * diagS(i)
                Next
            End If
            Dim u2(invR.GetLength(0) - 1) As Double
            For i As Integer = 0 To u2.Length - 1
                u2(i) = 1.0 / invR(i, i)
            Next

            Dim antiImageCov(,) As Double = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Multiply(MultivariateShared.DiagonalMatrix(u2), invR), MultivariateShared.DiagonalMatrix(u2))
            Dim imageCov(,) As Double = DirectCast(correlationMatrix.Clone(), Double(,))
            For i As Integer = 0 To imageCov.GetLength(0) - 1
                For j As Integer = 0 To imageCov.GetLength(1) - 1
                    imageCov(i, j) += antiImageCov(i, j)
                    If i = j Then imageCov(i, j) -= 2.0 * u2(i)
                Next
            Next

            ImageDomainPolicyV1.ValidateProjectedCovariance(imageCov)
            Dim imageCorr(imageCov.GetLength(0) - 1, imageCov.GetLength(1) - 1) As Double
            For i As Integer = 0 To imageCov.GetLength(0) - 1
                For j As Integer = 0 To imageCov.GetLength(1) - 1
                    imageCorr(i, j) = imageCov(i, j) / (Math.Sqrt(imageCov(i, i)) * Math.Sqrt(imageCov(j, j)))
                Next
                imageCorr(i, i) = 1.0
            Next
            Dim sorted = SortedEigen(imageCorr)
            Dim loadCorr(,) As Double = MultivariateShared.BuildLoadingsFromEigenpairs(sorted.Item1, sorted.Item2, numberOfFactors)
            Dim loadings(,) As Double = RescaleLoadingsToMetric(loadCorr, diagS)

            Dim communalitiesCorr() As Double = RowSumsOfSquares(loadCorr)
            communalitiesCorr = ClampCommunalities(communalitiesCorr, Enumerable.Repeat(1.0, communalitiesCorr.Length).ToArray(), epsilon)
            Dim communalities() As Double = ScaleVectorByDiagonal(communalitiesCorr, diagS)

            Dim result As New AdvancedFactorExtractionResult With {
                .Method = AdvancedFactorExtractionFamily.Image,
                .MethodLabel = "Image Factoring",
                .Loadings = loadings,
                .ExtractionEigenvalues = ColumnSumsOfSquares(loadings),
                .InitialCommunalities = h2Start,
                .Communalities = communalities,
                .Uniquenesses = BuildUniquenessVector(diagS, communalities, epsilon),
                .ObjectiveValue = 0.0,
                .Iterations = 1,
                .Converged = True,
                .Termination = "CLOSED_FORM",
                .CorrelationScaleWorkingMatrix = imageCorr,
                .MetricScaleWorkingMatrix = RescaleCovarianceLikeMatrix(imageCov, diagS)
            }

            Return result
        End Function

        ''' <summary>
        ''' Performs alpha factor extraction by iteratively updating communalities on the correlation scale.
        ''' </summary>
        ''' <param name="analysisMatrix">Square covariance or correlation matrix on the target metric.</param>
        ''' <param name="correlationMatrix">Correlation matrix associated with <paramref name="analysisMatrix"/>.</param>
        ''' <param name="numberOfFactors">Requested number of common factors.</param>
        ''' <param name="initialCommunalities">Optional starting communalities on the target metric.</param>
        ''' <param name="maxIterations">Maximum number of communality-update iterations.</param>
        ''' <param name="epsilon">Absolute convergence tolerance for the communality updates.</param>
        ''' <returns>An extraction result containing the unrotated alpha-factor loading matrix and related quantities.</returns>
        Public Function ExtractAlphaFactors(analysisMatrix(,) As Double,
                                            correlationMatrix(,) As Double,
                                            numberOfFactors As Integer,
                                            Optional initialCommunalities() As Double = Nothing,
                                            Optional maxIterations As Integer = 250,
                                            Optional epsilon As Double = 0.000001) As AdvancedFactorExtractionResult
            Return ExtractAlphaFactors(analysisMatrix, correlationMatrix, numberOfFactors, initialCommunalities,
                                       maxIterations, epsilon, CancellationToken.None)
        End Function

        Private Function ExtractAlphaFactors(analysisMatrix(,) As Double, correlationMatrix(,) As Double,
                                             numberOfFactors As Integer, initialCommunalities() As Double,
                                             maxIterations As Integer, epsilon As Double,
                                             cancellation As CancellationToken) As AdvancedFactorExtractionResult
            ValidateCommonInputs(analysisMatrix, correlationMatrix, numberOfFactors, maxIterations, epsilon)

            Dim diagS() As Double = MultivariateShared.DiagonalValues(analysisMatrix)
            Dim initialMetric() As Double = GetStartingCommunalities(analysisMatrix, correlationMatrix, initialCommunalities, cancellation)
            Dim h2() As Double = ConvertCommunalitiesToCorrelationScale(initialMetric, diagS, epsilon)
            Dim h2Start() As Double = CType(initialMetric.Clone(), Double())

            Dim loadCorr(,) As Double = Nothing
            Dim lastWorking(,) As Double = Nothing
            Dim iter As Integer
            Dim converged As Boolean = False

            For iter = 1 To maxIterations
                cancellation.ThrowIfCancellationRequested()
                Dim reduced(,) As Double = DirectCast(correlationMatrix.Clone(), Double(,))
                For i As Integer = 0 To reduced.GetLength(0) - 1
                    reduced(i, i) = h2(i)
                Next

                Dim working(,) As Double = CovarianceToCorrelation(reduced, epsilon)
                Dim provisional(,) As Double = FactorSignedSpectrum.PositiveLoadings(working, numberOfFactors, cancellation)
                Dim model(,) As Double = MatrixArithmeticCore.Multiply(provisional, MatrixArithmeticCore.Transpose(provisional))
                Dim newH2(h2.Length - 1) As Double

                For i As Integer = 0 To h2.Length - 1
                    newH2(i) = MultivariateShared.Clamp(h2(i) * model(i, i), 0.0, 0.999999)
                Next

                lastWorking = working
                loadCorr = provisional

                If MultivariateShared.MaxAbsDifference(h2, newH2) <= epsilon Then
                    h2 = newH2
                    converged = True
                    Exit For
                End If

                h2 = newH2
            Next

            If loadCorr Is Nothing Then
                CoreServices.Errors.LogAndThrow(New InvalidOperationException("Alpha factor extraction did not produce a loading matrix."))
            End If

            Dim sqrtH2() As Double = h2.Select(Function(x) Math.Sqrt(Math.Max(x, 0.0))).ToArray()
            loadCorr = MatrixArithmeticCore.Multiply(MultivariateShared.DiagonalMatrix(sqrtH2), loadCorr)

            Dim communalitiesCorr() As Double = RowSumsOfSquares(loadCorr)
            communalitiesCorr = ClampCommunalities(communalitiesCorr, Enumerable.Repeat(1.0, communalitiesCorr.Length).ToArray(), epsilon)
            Dim communalities() As Double = ScaleVectorByDiagonal(communalitiesCorr, diagS)
            Dim loadings(,) As Double = RescaleLoadingsToMetric(loadCorr, diagS)

            Dim result As New AdvancedFactorExtractionResult With {
                .Method = AdvancedFactorExtractionFamily.Alpha,
                .MethodLabel = "Alpha Factoring",
                .Loadings = loadings,
                .ExtractionEigenvalues = ColumnSumsOfSquares(loadings),
                .InitialCommunalities = h2Start,
                .Communalities = communalities,
                .Uniquenesses = BuildUniquenessVector(diagS, communalities, epsilon),
                .ObjectiveValue = 0.0,
                .Iterations = Math.Min(iter, maxIterations),
                .Converged = converged,
                .Termination = If(converged, "TOLERANCE_MET", "ITERATION_LIMIT"),
                .CorrelationScaleWorkingMatrix = If(lastWorking Is Nothing, DirectCast(correlationMatrix.Clone(), Double(,)), lastWorking),
                .MetricScaleWorkingMatrix = DirectCast(analysisMatrix.Clone(), Double(,))
            }

            If Not result.Converged Then
                CoreServices.Log("Alpha factor extraction did not satisfy the convergence tolerance before the iteration limit.", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
            End If

            Return result
        End Function

        ''' <summary>
        ''' Computes default starting communalities from squared multiple correlations and scales them to the metric of the supplied analysis matrix.
        ''' </summary>
        ''' <param name="analysisMatrix">Square covariance or correlation matrix on the target metric.</param>
        ''' <param name="correlationMatrix">Correlation matrix associated with <paramref name="analysisMatrix"/>.</param>
        ''' <param name="userSuppliedCommunalities">Optional user-supplied communalities on the target metric.</param>
        ''' <returns>A communality vector on the target metric.</returns>
        Public Function GetStartingCommunalities(analysisMatrix(,) As Double,
                                                 correlationMatrix(,) As Double,
                                                 Optional userSuppliedCommunalities() As Double = Nothing) As Double()
            Return GetStartingCommunalities(analysisMatrix, correlationMatrix, userSuppliedCommunalities, CancellationToken.None)
        End Function

        Private Function GetStartingCommunalities(analysisMatrix(,) As Double, correlationMatrix(,) As Double,
                                                  userSuppliedCommunalities() As Double,
                                                  cancellation As CancellationToken) As Double()
            cancellation.ThrowIfCancellationRequested()
            Dim diagS() As Double = MultivariateShared.DiagonalValues(analysisMatrix)
            If userSuppliedCommunalities IsNot Nothing Then
                If userSuppliedCommunalities.Length <> diagS.Length Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("The supplied communality vector length does not match the matrix dimension."))
                End If
                Return ClampCommunalities(CType(userSuppliedCommunalities.Clone(), Double()), diagS, 0.000001)
            End If

            Return FactorSmc.InitialCommunalities(correlationMatrix, diagS, cancellation)
        End Function

        ''' <summary>
        ''' Validates the common matrix and tuning parameters used by all advanced extraction methods.
        ''' </summary>
        Private Sub ValidateCommonInputs(analysisMatrix(,) As Double,
                                         correlationMatrix(,) As Double,
                                         numberOfFactors As Integer,
                                         maxIterations As Integer,
                                         epsilon As Double)

            ValidateSquareMatrix(analysisMatrix, NameOf(analysisMatrix))
            ValidateSquareMatrix(correlationMatrix, NameOf(correlationMatrix))

            If analysisMatrix.GetLength(0) <> correlationMatrix.GetLength(0) Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("The analysis matrix and correlation matrix must have the same order."))
            End If

            If numberOfFactors < 1 OrElse numberOfFactors > analysisMatrix.GetLength(0) Then
                CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(numberOfFactors), "The requested number of factors must be between 1 and the number of variables."))
            End If

            If maxIterations < 1 Then
                CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(maxIterations), "The maximum number of iterations must be at least 1."))
            End If

            If epsilon <= 0.0 OrElse Double.IsNaN(epsilon) OrElse Double.IsInfinity(epsilon) Then
                CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(epsilon), "The convergence tolerance must be a finite positive number."))
            End If
        End Sub

        ''' <summary>
        ''' Validates that a matrix is square and finite.
        ''' </summary>
        Private Sub ValidateSquareMatrix(mat(,) As Double, paramName As String)
            If mat Is Nothing Then
                CoreServices.Errors.LogAndThrow(New ArgumentNullException(paramName))
            End If

            If mat.GetLength(0) <> mat.GetLength(1) Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("The supplied matrix must be square.", paramName))
            End If

            For i As Integer = 0 To mat.GetLength(0) - 1
                For j As Integer = 0 To mat.GetLength(1) - 1
                    If Double.IsNaN(mat(i, j)) OrElse Double.IsInfinity(mat(i, j)) Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException("The supplied matrix contains a missing or non-finite value.", paramName))
                    End If
                Next
            Next
        End Sub

        ''' <summary>
        ''' Builds maximum-likelihood loadings for a fixed uniqueness vector.
        ''' </summary>
        Private Function BuildMaximumLikelihoodLoadings(psi() As Double, s(,) As Double, q As Integer) As Double(,)
            Dim sc(psi.Length - 1, psi.Length - 1) As Double
            Dim sqrtPsi(psi.Length - 1) As Double
            For i As Integer = 0 To psi.Length - 1
                sc(i, i) = 1.0 / Math.Sqrt(Math.Max(psi(i), 0.0000000001))
                sqrtPsi(i) = Math.Sqrt(Math.Max(psi(i), 0.0))
            Next

            Dim sStar(,) As Double = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Multiply(sc, s), sc)
            Dim sorted = SortedEigen(sStar)
            Dim nVar As Integer = s.GetLength(0)
            Dim loadingScale(q - 1, q - 1) As Double
            Dim left(nVar - 1, q - 1) As Double

            For j As Integer = 0 To q - 1
                loadingScale(j, j) = Math.Sqrt(Math.Max(sorted.Item1(j) - 1.0, 0.0))
                For i As Integer = 0 To nVar - 1
                    left(i, j) = sorted.Item2(i, j)
                Next
            Next

            Return MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Multiply(MultivariateShared.DiagonalMatrix(sqrtPsi), left), loadingScale)
        End Function

        ''' <summary>
        ''' Builds loadings from the reduced matrix used by least-squares-type factor extraction methods.
        ''' </summary>
        Private Function BuildReducedMatrixLoadings(psi() As Double, s(,) As Double, q As Integer) As Double(,)
            Dim reduced(,) As Double = DirectCast(s.Clone(), Double(,))
            For i As Integer = 0 To reduced.GetLength(0) - 1
                reduced(i, i) -= psi(i)
            Next

            Dim sorted = SortedEigen(reduced)
            Return MultivariateShared.BuildLoadingsFromEigenpairs(sorted.Item1, sorted.Item2, q)
        End Function

        ''' <summary>
        ''' Evaluates the negative log-likelihood discrepancy used by maximum-likelihood factor analysis.
        ''' </summary>
        Private Function MaximumLikelihoodObjective(psi() As Double, s(,) As Double, q As Integer) As Double
            Dim sc(psi.Length - 1, psi.Length - 1) As Double
            For i As Integer = 0 To psi.Length - 1
                sc(i, i) = 1.0 / Math.Sqrt(Math.Max(psi(i), 0.0000000001))
            Next

            Dim sStar(,) As Double = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Multiply(sc, s), sc)
            Dim eig = SortedEigen(sStar).Item1

            Dim total As Double = 0.0
            For i As Integer = q To eig.Length - 1
                Dim e As Double = Math.Max(eig(i), 0.0000000001)
                total += Math.Log(e) - e
            Next

            Return -total - q + s.GetLength(0)
        End Function

        ''' <summary>
        ''' Evaluates the generalized-least-squares residual criterion used by the GLS extraction engine.
        ''' </summary>
        Private Function GeneralizedLeastSquaresObjective(psi() As Double, s(,) As Double, sInv(,) As Double, q As Integer) As Double
            Dim loadings(,) As Double = BuildReducedMatrixLoadings(psi, s, q)
            Dim model(,) As Double = MatrixArithmeticCore.Multiply(loadings, MatrixArithmeticCore.Transpose(loadings))
            Dim residual(s.GetLength(0) - 1, s.GetLength(1) - 1) As Double

            For i As Integer = 0 To s.GetLength(0) - 1
                For j As Integer = 0 To s.GetLength(1) - 1
                    residual(i, j) = s(i, j) - model(i, j)
                Next
            Next

            Dim weighted(,) As Double = MatrixArithmeticCore.Multiply(sInv, residual)
            Return SumSquares(weighted)
        End Function

        ''' <summary>
        ''' Computes the analytic gradient of the ML discrepancy with respect to the uniqueness vector.
        ''' </summary>
        Private Function MaximumLikelihoodGradient(psi() As Double, s(,) As Double, q As Integer) As Double()
            Dim loadings(,) As Double = BuildMaximumLikelihoodLoadings(psi, s, q)
            Dim model(,) As Double = MatrixArithmeticCore.Multiply(loadings, MatrixArithmeticCore.Transpose(loadings))
            Dim out(psi.Length - 1) As Double

            For i As Integer = 0 To psi.Length - 1
                out(i) = (model(i, i) + psi(i) - s(i, i)) / Math.Max(psi(i) * psi(i), 0.0000000001)
            Next

            Return out
        End Function

        ''' <summary>
        ''' Optimizes the unique variances under simple box constraints using projected gradient descent with backtracking.
        ''' </summary>
        Private Function OptimizeUniqueVariances(startPsi() As Double,
                                                 lower() As Double,
                                                 upper() As Double,
                                                 objective As Func(Of Double(), Double),
                                                 gradient As Func(Of Double(), Double()),
                                                 maxIterations As Integer,
                                                 epsilon As Double,
                                                 cancellation As CancellationToken) As OptimizationState

            Dim psi() As Double = ClampVector(CType(startPsi.Clone(), Double()), lower, upper)
            Dim f As Double = objective(psi)
            Dim stepSize As Double = 1.0

            For iter As Integer = 1 To maxIterations
                cancellation.ThrowIfCancellationRequested()
                Dim g() As Double = gradient(psi)
                If g Is Nothing OrElse g.Length <> psi.Length OrElse g.Any(Function(x) Double.IsNaN(x) OrElse Double.IsInfinity(x)) Then
                    g = NumericalGradient(objective, psi, epsilon)
                End If

                Dim gradInf As Double = MaxAbs(g)
                If gradInf <= epsilon Then
                    Return New OptimizationState With {.Psi = psi, .ObjectiveValue = f, .Iterations = iter, .Converged = True,
                                                       .Termination = "TOLERANCE_MET"}
                End If

                Dim grad2 As Double = MatrixArithmeticCore.DotProduct(g, g)
                Dim alpha As Double = stepSize
                Dim improved As Boolean = False
                Dim bestPsi() As Double = psi
                Dim bestF As Double = f

                For bt As Integer = 1 To 35
                    cancellation.ThrowIfCancellationRequested()
                    Dim candidate(psi.Length - 1) As Double
                    For i As Integer = 0 To psi.Length - 1
                        candidate(i) = psi(i) - alpha * g(i)
                    Next
                    candidate = ClampVector(candidate, lower, upper)

                    Dim candF As Double = objective(candidate)
                    If candF < bestF - 0.0001 * alpha * grad2 OrElse candF < bestF Then
                        bestPsi = candidate
                        bestF = candF
                        improved = True
                        Exit For
                    End If

                    alpha *= 0.5
                Next

                If Not improved Then
                    Return New OptimizationState With {.Psi = psi, .ObjectiveValue = f, .Iterations = iter, .Converged = False,
                                                       .Termination = "FAILED_BACKTRACKING"}
                End If

                psi = bestPsi
                f = bestF
                stepSize = Math.Min(alpha * 1.5, 1.0)
            Next

            Return New OptimizationState With {.Psi = psi, .ObjectiveValue = f, .Iterations = maxIterations, .Converged = False,
                                               .Termination = "ITERATION_LIMIT"}
        End Function

        ''' <summary>
        ''' Computes a simple central-difference numerical gradient.
        ''' </summary>
        Private Function NumericalGradient(objective As Func(Of Double(), Double), point() As Double, epsilon As Double) As Double()
            Dim out(point.Length - 1) As Double
            For i As Integer = 0 To point.Length - 1
                Dim h As Double = Math.Max(0.0001, Math.Abs(point(i)) * 0.0001)
                h = Math.Max(h, epsilon * 10.0)

                Dim plus() As Double = CType(point.Clone(), Double())
                Dim minus() As Double = CType(point.Clone(), Double())
                plus(i) += h
                minus(i) = Math.Max(minus(i) - h, epsilon * 0.1)

                Dim fp As Double = objective(plus)
                Dim fm As Double = objective(minus)
                out(i) = (fp - fm) / Math.Max(plus(i) - minus(i), 0.0000000001)
            Next
            Return out
        End Function

        ''' <summary>
        ''' Sorts an eigen decomposition in descending eigenvalue order.
        ''' </summary>
        Private Function SortedEigen(mat(,) As Double) As Tuple(Of Double(), Double(,))
            Dim raw = MatrixStatisticsCore.EigenJk(mat, 250, 0.000000001)

            Dim sorted = MultivariateShared.SortEigenpairsDescending(raw.Eigenvalues, raw.Eigenvectors)
            Return Tuple.Create(sorted.Item1, sorted.Item2)
        End Function

        ''' <summary>
        ''' Converts a covariance-like matrix into a correlation matrix.
        ''' </summary>
        Private Function CovarianceToCorrelation(mat(,) As Double, epsilon As Double) As Double(,)
            Dim n As Integer = mat.GetLength(0)
            Dim out(n - 1, n - 1) As Double
            Dim sds(n - 1) As Double

            For i As Integer = 0 To n - 1
                sds(i) = Math.Sqrt(Math.Max(mat(i, i), epsilon))
            Next

            For i As Integer = 0 To n - 1
                For j As Integer = 0 To n - 1
                    out(i, j) = mat(i, j) / Math.Max(sds(i) * sds(j), epsilon)
                Next
                out(i, i) = 1.0
            Next

            Return out
        End Function

        ''' <summary>
        ''' Rescales a correlation-scale loading matrix back to the metric of the supplied analysis-matrix diagonal.
        ''' </summary>
        Private Function RescaleLoadingsToMetric(loadingsCorr(,) As Double, diagMetric() As Double) As Double(,)
            Dim out(loadingsCorr.GetLength(0) - 1, loadingsCorr.GetLength(1) - 1) As Double
            For i As Integer = 0 To loadingsCorr.GetLength(0) - 1
                Dim sd As Double = Math.Sqrt(Math.Max(diagMetric(i), 0.0))
                For j As Integer = 0 To loadingsCorr.GetLength(1) - 1
                    out(i, j) = loadingsCorr(i, j) * sd
                Next
            Next
            Return out
        End Function

        ''' <summary>
        ''' Rescales a correlation-scale covariance-like matrix to the metric implied by the target diagonal.
        ''' </summary>
        Private Function RescaleCovarianceLikeMatrix(matCorrScale(,) As Double, diagMetric() As Double) As Double(,)
            Dim out(matCorrScale.GetLength(0) - 1, matCorrScale.GetLength(1) - 1) As Double
            For i As Integer = 0 To matCorrScale.GetLength(0) - 1
                Dim sdi As Double = Math.Sqrt(Math.Max(diagMetric(i), 0.0))
                For j As Integer = 0 To matCorrScale.GetLength(1) - 1
                    Dim sdj As Double = Math.Sqrt(Math.Max(diagMetric(j), 0.0))
                    out(i, j) = matCorrScale(i, j) * sdi * sdj
                Next
            Next
            Return out
        End Function

        ''' <summary>
        ''' Converts metric-scale communalities to the correlation scale.
        ''' </summary>
        Private Function ConvertCommunalitiesToCorrelationScale(metricCommunalities() As Double, diagMetric() As Double, epsilon As Double) As Double()
            Dim out(metricCommunalities.Length - 1) As Double
            For i As Integer = 0 To out.Length - 1
                out(i) = MultivariateShared.Clamp(metricCommunalities(i) / Math.Max(diagMetric(i), epsilon), 0.0, 0.999999)
            Next
            Return out
        End Function

        ''' <summary>
        ''' Scales correlation-scale communalities back to the target metric diagonal.
        ''' </summary>
        Private Function ScaleVectorByDiagonal(values() As Double, diagMetric() As Double) As Double()
            Dim out(values.Length - 1) As Double
            For i As Integer = 0 To out.Length - 1
                out(i) = values(i) * diagMetric(i)
            Next
            Return out
        End Function

        ''' <summary>
        ''' Computes row-wise sums of squares of a loading matrix.
        ''' </summary>
        Friend Function RowSumsOfSquares(loadings(,) As Double) As Double()
            Dim out(loadings.GetLength(0) - 1) As Double
            For i As Integer = 0 To loadings.GetLength(0) - 1
                Dim s As Double = 0.0
                For j As Integer = 0 To loadings.GetLength(1) - 1
                    s += loadings(i, j) * loadings(i, j)
                Next
                out(i) = s
            Next
            Return out
        End Function

        ''' <summary>
        ''' Computes factor-wise sums of squares of a loading matrix.
        ''' </summary>
        Private Function ColumnSumsOfSquares(loadings(,) As Double) As Double()
            Dim out(loadings.GetLength(1) - 1) As Double
            For j As Integer = 0 To loadings.GetLength(1) - 1
                Dim s As Double = 0.0
                For i As Integer = 0 To loadings.GetLength(0) - 1
                    s += loadings(i, j) * loadings(i, j)
                Next
                out(j) = s
            Next
            Return out
        End Function

        ''' <summary>
        ''' Clamps communalities to the legal diagonal range of the target metric.
        ''' </summary>
        Private Function ClampCommunalities(values() As Double, diagS() As Double, epsilon As Double) As Double()
            Dim out(values.Length - 1) As Double
            For i As Integer = 0 To values.Length - 1
                out(i) = MultivariateShared.Clamp(values(i), 0.0, Math.Max(0.0, diagS(i) - epsilon))
            Next
            Return out
        End Function

        ''' <summary>
        ''' Builds uniquenesses as diagonal minus communalities.
        ''' </summary>
        Private Function BuildUniquenessVector(diagS() As Double, communalities() As Double, epsilon As Double) As Double()
            Dim out(diagS.Length - 1) As Double
            For i As Integer = 0 To diagS.Length - 1
                out(i) = MultivariateShared.Clamp(diagS(i) - communalities(i), epsilon, diagS(i))
            Next
            Return out
        End Function

        ''' <summary>
        ''' Builds lower bounds for uniqueness optimization.
        ''' </summary>
        Private Function BuildLowerUniquenessBounds(diagS() As Double, epsilon As Double) As Double()
            Dim out(diagS.Length - 1) As Double
            For i As Integer = 0 To diagS.Length - 1
                out(i) = Math.Max(epsilon * 0.1, diagS(i) * 0.000001)
            Next
            Return out
        End Function

        ''' <summary>
        ''' Builds upper bounds for uniqueness optimization.
        ''' </summary>
        Private Function BuildUpperUniquenessBounds(diagS() As Double, epsilon As Double) As Double()
            Dim out(diagS.Length - 1) As Double
            For i As Integer = 0 To diagS.Length - 1
                out(i) = Math.Max(diagS(i) - Math.Max(epsilon * 0.1, diagS(i) * 0.000001), Math.Max(epsilon, diagS(i) * 0.5))
            Next
            Return out
        End Function

        ''' <summary>
        ''' Clamps each component of a vector to a corresponding interval.
        ''' </summary>
        Private Function ClampVector(values() As Double, lower() As Double, upper() As Double) As Double()
            Dim out(values.Length - 1) As Double
            For i As Integer = 0 To values.Length - 1
                out(i) = MultivariateShared.Clamp(values(i), lower(i), upper(i))
            Next
            Return out
        End Function

        ''' <summary>
        ''' Computes the maximum absolute element in a vector.
        ''' </summary>
        Private Function MaxAbs(values() As Double) As Double
            Dim out As Double = 0.0
            For i As Integer = 0 To values.Length - 1
                out = Math.Max(out, Math.Abs(values(i)))
            Next
            Return out
        End Function

        ''' <summary>
        ''' Computes the sum of squared matrix elements.
        ''' </summary>
        Private Function SumSquares(mat(,) As Double) As Double
            Dim out As Double = 0.0
            For i As Integer = 0 To mat.GetLength(0) - 1
                For j As Integer = 0 To mat.GetLength(1) - 1
                    out += mat(i, j) * mat(i, j)
                Next
            Next
            Return out
        End Function

    End Module

End Namespace
