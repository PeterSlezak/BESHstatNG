Option Explicit On
Option Strict On
Option Infer On
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.Multivariate

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Core.CausalInference
Imports BESHStatNG.Excel.Common.UdfScalarUtilitiesOptions


    Public NotInheritable Class AssumptionsUDFsOptions
        Private Sub New()
        End Sub

        ''' <summary>
        ''' Initialize caller outputs before acquiring host text. Parsing uses
        ''' local outputs so an invalid/throwing conversion retains any changes
        ''' the caller's reader made to its original ByRef storage.
        ''' </summary>
        Public Shared Function TryParseLeveneCenterFromReader(readText As Func(Of String), ByRef useMedian As Boolean, ByRef title As String) As Boolean
            useMedian = False
            title = "Levene Test"

            Dim text As String = readText()
            Dim parsedMedian As Boolean = False
            Dim parsedTitle As String = Nothing
            If Not TryParseLeveneCenter(text, parsedMedian, parsedTitle) Then Return False
            useMedian = parsedMedian
            title = parsedTitle
            Return True
        End Function

        Public Shared Function TryParseLeveneCenter(arg As String, ByRef useMedian As Boolean, ByRef title As String) As Boolean
            useMedian = False
            title = "Levene Test"

            Dim s As String = NormalizeText(arg)
            If LegacyUdfText.EqualText(s, "") OrElse LegacyUdfText.EqualText(s, "MEAN") OrElse LegacyUdfText.EqualText(s, "LEVENE") OrElse LegacyUdfText.EqualText(s, "CLASSICAL") Then
                useMedian = False
                title = "Levene Test"
                Return True
            End If

            Select Case LegacyUdfText.CaseToken(s, New String() {"MEDIAN", "BROWN-FORSYTHE", "BROWNFORSYTHE", "BF"})
                Case "MEDIAN", "BROWN-FORSYTHE", "BROWNFORSYTHE", "BF"
                    useMedian = True
                    title = "Brown-Forsythe Test"
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Public Shared Function TryParseSymmetryMethod(arg As String, ByRef methodInternal As String, ByRef title As String) As Boolean
            Dim s As String = NormalizeText(arg)
            If LegacyUdfText.EqualText(s, "") OrElse LegacyUdfText.EqualText(s, "MGG") OrElse LegacyUdfText.EqualText(s, "MIAO-GEL-GASTWIRTH") OrElse LegacyUdfText.EqualText(s, "MIAO") Then
                methodInternal = "Miao-Gel-Gastwirth"
                title = "Miao-Gel-Gastwirth Symmetry Test"
                Return True
            End If

            Select Case LegacyUdfText.CaseToken(s, New String() {"CM", "CABILIO-MASARO", "CABILIO", "MASARO"})
                Case "CM", "CABILIO-MASARO", "CABILIO", "MASARO"
                    methodInternal = "Cabilio-Masaro"
                    title = "Cabilio-Masaro Symmetry Test"
                    Return True
                Case Else
                    Return False
            End Select
        End Function
    End Class

    Public NotInheritable Class MultivariateAnalysisUDFsOptions
        Private Sub New()
        End Sub

        Public Shared Function ParsePcaMatrixType(v As String) As String
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "CORRELATION", "CORR", "STANDARDIZED", "STANDARDISED", "COVARIANCE", "COV", "RAW", "ORIGINAL"})
                Case "", "CORRELATION", "CORR", "STANDARDIZED", "STANDARDISED"
                    Return "Correlation"
                Case "COVARIANCE", "COV", "RAW", "ORIGINAL"
                    Return "Covariance"
                Case Else
                    Throw New ArgumentException("matrixType must be either correlation or covariance.")
            End Select
        End Function

        Public Shared Function ParsePcaRetentionMethod(v As String) As String
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "EIGENVALUE", "KAISER", "MINEIGEN", "FIXED", "COUNT", "NUMBER", "VARIANCE", "PERCENT", "PCT", "CUMULATIVE"})
                Case "", "EIGENVALUE", "KAISER", "MINEIGEN"
                    Return "Eigenvalue"
                Case "FIXED", "COUNT", "NUMBER"
                    Return "Fixed"
                Case "VARIANCE", "PERCENT", "PCT", "CUMULATIVE"
                    Return "Variance"
                Case Else
                    Throw New ArgumentException("retentionMethod must be eigenvalue, fixed, or variance.")
            End Select
        End Function

        Public Shared Function ParseFaMatrixType(v As String) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisMatrixType
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "CORRELATION", "CORR", "STANDARDIZED", "STANDARDISED", "COVARIANCE", "COV", "RAW", "ORIGINAL"})
                Case "", "CORRELATION", "CORR", "STANDARDIZED", "STANDARDISED"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisMatrixType.Correlation
                Case "COVARIANCE", "COV", "RAW", "ORIGINAL"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisMatrixType.Covariance
                Case Else
                    Throw New ArgumentException("matrixType must be either correlation or covariance.")
            End Select
        End Function

        Public Shared Function ParseFaExtractionMethod(v As String) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "PRINCIPALAXIS", "PAF", "PRINCIPALFACTOR", "PRINCIPALAXISFACTORING", "PRINCIPALCOMPONENTS", "PC", "PCA", "COMPONENTS", "MAXIMUMLIKELIHOOD", "ML", "GENERALIZEDLEASTSQUARES", "GLS", "IMAGE", "ALPHA"})
                Case "", "PRINCIPALAXIS", "PAF", "PRINCIPALFACTOR", "PRINCIPALAXISFACTORING"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.PrincipalAxis
                Case "PRINCIPALCOMPONENTS", "PC", "PCA", "COMPONENTS"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.PrincipalComponents
                Case "MAXIMUMLIKELIHOOD", "ML"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.MaximumLikelihood
                Case "GENERALIZEDLEASTSQUARES", "GLS"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.GeneralizedLeastSquares
                Case "IMAGE"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.Image
                Case "ALPHA"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.Alpha
                Case Else
                    Throw New ArgumentException("extractionMethod must be principalaxis, principalcomponents, ml, gls, image, or alpha.")
            End Select
        End Function

        Public Shared Function ParseFaRetentionMethod(v As String) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisRetentionMethod
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "EIGENVALUE", "KAISER", "MINEIGEN", "FIXED", "COUNT", "NUMBER", "VARIANCE", "PERCENT", "PCT", "CUMULATIVE"})
                Case "", "EIGENVALUE", "KAISER", "MINEIGEN"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRetentionMethod.Eigenvalue
                Case "FIXED", "COUNT", "NUMBER"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRetentionMethod.Fixed
                Case "VARIANCE", "PERCENT", "PCT", "CUMULATIVE"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRetentionMethod.Variance
                Case Else
                    Throw New ArgumentException("retentionMethod must be fixed, eigenvalue, or variance.")
            End Select
        End Function

        Public Shared Function ParseFaRotationMethod(v As String) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "NONE", "UNROTATED", "VARIMAX", "QUARTIMAX", "EQUAMAX", "PROMAX"})
                Case "", "NONE", "UNROTATED"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.None
                Case "VARIMAX"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.Varimax
                Case "QUARTIMAX"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.Quartimax
                Case "EQUAMAX"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.Equamax
                Case "PROMAX"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.Promax
                Case Else
                    Throw New ArgumentException("rotationMethod must be none, varimax, quartimax, equamax, or promax.")
            End Select
        End Function

        Public Shared Function ParseFaScoreMethod(v As String) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisScoreMethod
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "REGRESSION", "THOMSON", "NONE", "BARTLETT"})
                Case "", "REGRESSION", "THOMSON"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisScoreMethod.Regression
                Case "NONE"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisScoreMethod.None
                Case "BARTLETT"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisScoreMethod.Bartlett
                Case Else
                    Throw New ArgumentException("scoreMethod must be regression, bartlett, or none.")
            End Select
        End Function

        Public Shared Function ParseFaCommunalityInitialization(v As String) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisCommunalityInitialization
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "SMC", "SQUAREDMULTIPLECORRELATION", "SQUAREDMULTIPLECORRELATIONS", "ONE", "UNIT", "ONES"})
                Case "", "SMC", "SQUAREDMULTIPLECORRELATION", "SQUAREDMULTIPLECORRELATIONS"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation
                Case "ONE", "UNIT", "ONES"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisCommunalityInitialization.One
                Case Else
                    Throw New ArgumentException("communalityInitialization must be smc or one.")
            End Select
        End Function

        Public Shared Function ParseFaMissingPolicy(v As String) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisMissingValuePolicy
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "ERROR", "ERRORONMISSING", "STOP", "LISTWISE", "LISTWISEDELETION", "DELETE", "DROP"})
                Case "", "ERROR", "ERRORONMISSING", "STOP"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisMissingValuePolicy.ErrorOnMissing
                Case "LISTWISE", "LISTWISEDELETION", "DELETE", "DROP"
                    Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisMissingValuePolicy.ListwiseDeletion
                Case Else
                    Throw New ArgumentException("missingValuePolicy must be error or listwise.")
            End Select
        End Function

        Public Shared Function ParseClusterStandardizationMode(v As String) As Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "NONE", "RAW", "ORIGINAL", "ZSCORES", "ZSCORE", "STANDARDIZE", "STANDARDISE", "STANDARDIZED", "STANDARDISED", "RANGE01", "RANGE0TO1", "ZEROONE", "RANGEZEROTOONE", "MINMAX", "UNITINTERVAL"})
                Case "", "NONE", "RAW", "ORIGINAL"
                    Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.None
                Case "ZSCORES", "ZSCORE", "STANDARDIZE", "STANDARDISE", "STANDARDIZED", "STANDARDISED"
                    Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.ZScores
                Case "RANGE01", "RANGE0TO1", "ZEROONE", "RANGEZEROTOONE", "MINMAX", "UNITINTERVAL"
                    Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.RangeZeroToOne
                Case Else
                    Throw New ArgumentException("standardization must be none, zscores, or range01.")
            End Select
        End Function

        Public Shared Function ParseClusterMissingValuePolicy(v As String) As Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "ERROR", "ERRORONMISSING", "STOP", "LISTWISE", "LISTWISEDELETION", "DELETE", "DROP"})
                Case "", "ERROR", "ERRORONMISSING", "STOP"
                    Return Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy.ErrorOnMissing
                Case "LISTWISE", "LISTWISEDELETION", "DELETE", "DROP"
                    Return Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy.ListwiseDeletion
                Case Else
                    Throw New ArgumentException("missingValuePolicy must be error or listwise.")
            End Select
        End Function

        Public Shared Function ParseKMeansInitialization(v As String) As Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "KMEANSPLUSPLUS", "KMEANS++", "PLUSPLUS", "KPP", "FORGY", "RANDOMOBSERVATIONS", "RANDOMPARTITION", "PARTITION", "USERSPECIFIED", "USERSPECIFIEDCENTERS", "CENTERS", "STARTINGCENTERS"})
                Case "", "KMEANSPLUSPLUS", "KMEANS++", "PLUSPLUS", "KPP"
                    Return Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod.KMeansPlusPlus
                Case "FORGY", "RANDOMOBSERVATIONS"
                    Return Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod.Forgy
                Case "RANDOMPARTITION", "PARTITION"
                    Return Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod.RandomPartition
                Case "USERSPECIFIED", "USERSPECIFIEDCENTERS", "CENTERS", "STARTINGCENTERS"
                    Return Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod.UserSpecifiedCenters
                Case Else
                    Throw New ArgumentException("initializationMethod must be kmeans++, forgy, randompartition, or userspecified.")
            End Select
        End Function

        Public Shared Function ParseKMeansDistanceMetric(v As String) As Global.BESHStatNG.Core.Multivariate.KMeansDistanceMetric
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "SQUAREDEUCLIDEAN", "SQEUCLIDEAN", "SQUARED", "EUCLIDEAN"})
                Case "", "SQUAREDEUCLIDEAN", "SQEUCLIDEAN", "SQUARED"
                    Return Global.BESHStatNG.Core.Multivariate.KMeansDistanceMetric.SquaredEuclidean
                Case "EUCLIDEAN"
                    Return Global.BESHStatNG.Core.Multivariate.KMeansDistanceMetric.Euclidean
                Case Else
                    Throw New ArgumentException("distanceMetric must be squaredeuclidean or euclidean.")
            End Select
        End Function

        Public Shared Function ParseEmptyClusterHandling(v As String) As Global.BESHStatNG.Core.Multivariate.EmptyClusterHandlingStrategy
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "FARTHESTOBSERVATION", "FARTHEST", "RANDOMOBSERVATION", "RANDOM", "KEEPPREVIOUSCENTER", "KEEP", "PREVIOUS"})
                Case "", "FARTHESTOBSERVATION", "FARTHEST"
                    Return Global.BESHStatNG.Core.Multivariate.EmptyClusterHandlingStrategy.FarthestObservation
                Case "RANDOMOBSERVATION", "RANDOM"
                    Return Global.BESHStatNG.Core.Multivariate.EmptyClusterHandlingStrategy.RandomObservation
                Case "KEEPPREVIOUSCENTER", "KEEP", "PREVIOUS"
                    Return Global.BESHStatNG.Core.Multivariate.EmptyClusterHandlingStrategy.KeepPreviousCenter
                Case Else
                    Throw New ArgumentException("emptyClusterHandling must be farthestobservation, randomobservation, or keeppreviouscenter.")
            End Select
        End Function

        Public Shared Function ParseHierarchicalLinkage(v As String) As Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "WARD", "WARDS", "WARDMINIMUMVARIANCE", "SINGLE", "SINGLELINKAGE", "COMPLETE", "COMPLETELINKAGE", "AVERAGE", "AVERAGELINKAGE", "UPGMA", "WEIGHTEDAVERAGE", "WEIGHTED", "WPGMA", "CENTROID", "UPGMC", "MEDIAN", "WPGMC"})
                Case "", "WARD", "WARDS", "WARDMINIMUMVARIANCE"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.Ward
                Case "SINGLE", "SINGLELINKAGE"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.SingleLinkage
                Case "COMPLETE", "COMPLETELINKAGE"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.Complete
                Case "AVERAGE", "AVERAGELINKAGE", "UPGMA"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.Average
                Case "WEIGHTEDAVERAGE", "WEIGHTED", "WPGMA"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.WeightedAverage
                Case "CENTROID", "UPGMC"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.Centroid
                Case "MEDIAN", "WPGMC"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.Median
                Case Else
                    Throw New ArgumentException("linkage must be ward, single, complete, average, weightedaverage, centroid, or median.")
            End Select
        End Function

        Public Shared Function ParseHierarchicalDistanceMetric(v As String) As Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "SQUAREDEUCLIDEAN", "SQEUCLIDEAN", "SQUARED", "EUCLIDEAN", "MANHATTAN", "CITYBLOCK", "CHEBYSHEV", "MAXIMUM", "MINKOWSKI", "COSINE", "CORRELATION", "PEARSON"})
                Case "", "SQUAREDEUCLIDEAN", "SQEUCLIDEAN", "SQUARED"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.SquaredEuclidean
                Case "EUCLIDEAN"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Euclidean
                Case "MANHATTAN", "CITYBLOCK"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Manhattan
                Case "CHEBYSHEV", "MAXIMUM"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Chebyshev
                Case "MINKOWSKI"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Minkowski
                Case "COSINE"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Cosine
                Case "CORRELATION", "PEARSON"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Correlation
                Case Else
                    Throw New ArgumentException("distanceMetric must be squaredeuclidean, euclidean, manhattan, chebyshev, minkowski, cosine, or correlation.")
            End Select
        End Function

        Public Shared Function ParseHierarchicalMembershipDisplayMode(v As String) As Global.BESHStatNG.Core.Multivariate.HierarchicalMembershipDisplayMode
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "CLUSTERS", "COUNT", "K", "BYCLUSTERCOUNT", "HEIGHT", "CUTHEIGHT", "BYHEIGHT"})
                Case "", "CLUSTERS", "COUNT", "K", "BYCLUSTERCOUNT"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalMembershipDisplayMode.ByClusterCount
                Case "HEIGHT", "CUTHEIGHT", "BYHEIGHT"
                    Return Global.BESHStatNG.Core.Multivariate.HierarchicalMembershipDisplayMode.ByHeight
                Case Else
                    Throw New ArgumentException("mode must be clusters/count or height.")
            End Select
        End Function

        Public Shared Function ParseOutputScaleUseOriginal(v As String) As Boolean
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "ORIGINAL", "RAW", "WORKING", "STANDARDIZED", "STANDARDISED", "ANALYSIS"})
                Case "", "ORIGINAL", "RAW"
                    Return True
                Case "WORKING", "STANDARDIZED", "STANDARDISED", "ANALYSIS"
                    Return False
                Case Else
                    Throw New ArgumentException("scale must be original or working.")
            End Select
        End Function

        Public Shared Function ParseDiscriminantMethod(v As String) As Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysisMethod
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "LINEAR", "LDA", "QUADRATIC", "QDA"})
                Case "", "LINEAR", "LDA"
                    Return Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysisMethod.Linear
                Case "QUADRATIC", "QDA"
                    Return Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysisMethod.Quadratic
                Case Else
                    Throw New ArgumentException("method must be linear or quadratic.")
            End Select
        End Function

        Public Shared Function ParseDiscriminantPriorMode(v As String) As Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "PROPORTIONAL", "PROPORTIONALTOGROUPSIZES", "PROPORTIONALTOGROUPSIZE", "OBSERVED", "DEFAULT", "EQUAL", "UNIFORM", "USER", "USERSPECIFIED", "CUSTOM"})
                Case "", "PROPORTIONAL", "PROPORTIONALTOGROUPSIZES", "PROPORTIONALTOGROUPSIZE", "OBSERVED", "DEFAULT"
                    Return Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode.ProportionalToGroupSizes
                Case "EQUAL", "UNIFORM"
                    Return Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode.Equal
                Case "USER", "USERSPECIFIED", "CUSTOM"
                    Return Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode.UserSpecified
                Case Else
                    Throw New ArgumentException("priorMode must be proportional, equal, or user.")
            End Select
        End Function

        Public Shared Function ParseDiscriminantValidationMode(v As String) As Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode
            Dim token As String = NormalizeToken(v)
            Select Case LegacyUdfText.CaseToken(token, New String() {"", "NONE", "APPARENT", "RESUBSTITUTION", "LEAVEONEOUT", "LOO", "JACKKNIFE", "KFOLD", "K-FOLD", "CV", "CROSSVALIDATION", "HOLDOUT", "TEST", "TRAINTEST", "SPLIT"})
                Case "", "NONE", "APPARENT", "RESUBSTITUTION"
                    Return Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode.None
                Case "LEAVEONEOUT", "LOO", "JACKKNIFE"
                    Return Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode.LeaveOneOut
                Case "KFOLD", "K-FOLD", "CV", "CROSSVALIDATION"
                    Return Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode.KFold
                Case "HOLDOUT", "TEST", "TRAINTEST", "SPLIT"
                    Return Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode.Holdout
                Case Else
                    Throw New ArgumentException("validationMode must be none, leaveoneout, kfold, or holdout.")
            End Select
        End Function
    End Class

    Public NotInheritable Class ParametricUDFsOptions
        Private Sub New()
        End Sub

        Public Shared Function ParseEqualVarianceMode(arg As String, defaultEqual As Boolean) As Boolean
            Dim s As String = NormalizeToken(arg)
            If LegacyUdfText.EqualText(s, "") Then Return defaultEqual
            Select Case LegacyUdfText.CaseToken(s, New String() {"WELCH", "UNEQUAL", "ASSUMEUNEQUAL", "ASSUME-UNEQUAL", "EQUAL", "POOLED", "STUDENT", "ASSUMEEQUAL", "ASSUME-EQUAL"})
                Case "WELCH", "UNEQUAL", "ASSUMEUNEQUAL", "ASSUME-UNEQUAL"
                    Return False
                Case "EQUAL", "POOLED", "STUDENT", "ASSUMEEQUAL", "ASSUME-EQUAL"
                    Return True
                Case Else
                    Throw New ArgumentException("Unsupported variance method. Use welch or equal/pooled/student.")
            End Select
        End Function
    End Class

    Public NotInheritable Class PropensityScoreUDFsOptions
        Private Sub New()
        End Sub

        Public Shared Function ParseRunMethod(value As String, defaultValue As PsmBackendRunMethod) As PsmBackendRunMethod
            Dim s As String = NormalizeOptionKey(value)
            Select Case LegacyUdfText.CaseToken(s, New String() {"matching", "nearest", "nearestneighbor", "nn", "standardnearestneighbor", "weighting", "weights", "iptw", "overlap", "weightingonly", "subclassification", "subclass", "strata", "standardsubclassification", "optimal", "optimalpair", "optimalpairmatching", "cem", "coarsenedexact", "coarsenedexactmatching"})
                Case "matching", "nearest", "nearestneighbor", "nn", "standardnearestneighbor"
                    Return PsmBackendRunMethod.StandardNearestNeighbor
                Case "weighting", "weights", "iptw", "overlap", "weightingonly"
                    Return PsmBackendRunMethod.WeightingOnly
                Case "subclassification", "subclass", "strata", "standardsubclassification"
                    Return PsmBackendRunMethod.StandardSubclassification
                Case "optimal", "optimalpair", "optimalpairmatching"
                    Return PsmBackendRunMethod.OptimalPairMatching
                Case "cem", "coarsenedexact", "coarsenedexactmatching"
                    Return PsmBackendRunMethod.CoarsenedExactMatching
                Case Else
                    Return defaultValue
            End Select
        End Function

        Public Shared Function ParseScoreMethod(value As String, defaultValue As PsmScoreMethod) As PsmScoreMethod
            Dim s As String = NormalizeOptionKey(value)
            Select Case LegacyUdfText.CaseToken(s, New String() {"supplied", "existing", "score", "propensityscore", "logit", "logistic", "logisticregression", "glm"})
                Case "supplied", "existing", "score", "propensityscore"
                    Return PsmScoreMethod.Supplied
                Case "logit", "logistic", "logisticregression", "glm"
                    Return PsmScoreMethod.LogisticRegression
                Case Else
                    Return defaultValue
            End Select
        End Function

        Public Shared Function ParseDistance(value As String, defaultValue As PsmDistanceMetric) As PsmDistanceMetric
            Dim s As String = NormalizeOptionKey(value)
            Select Case LegacyUdfText.CaseToken(s, New String() {"ps", "propensity", "propensityscore", "logit", "logitps", "logitpropensity", "logitpropensityscore", "mahalanobis", "mahalanobiswithpropensitycaliper", "mahalanobiswithpscaliper", "mahalanobiswithinpropensitycaliper"})
                Case "ps", "propensity", "propensityscore"
                    Return PsmDistanceMetric.PropensityScore
                Case "logit", "logitps", "logitpropensity", "logitpropensityscore"
                    Return PsmDistanceMetric.LogitPropensityScore
                Case "mahalanobis"
                    Return PsmDistanceMetric.Mahalanobis
                Case "mahalanobiswithpropensitycaliper", "mahalanobiswithpscaliper", "mahalanobiswithinpropensitycaliper"
                    Return PsmDistanceMetric.MahalanobisWithinPropensityCaliper
                Case Else
                    Return defaultValue
            End Select
        End Function

        Public Shared Function ParseCaliperScale(value As String, defaultValue As PsmCaliperScale) As PsmCaliperScale
            Dim s As String = NormalizeOptionKey(value)
            Select Case LegacyUdfText.CaseToken(s, New String() {"none", "no", "false", "0", "raw", "ps", "rawps", "rawpropensity", "rawpropensityscore", "sd", "sdps", "standardized", "standardizedps", "standardizedpropensityscore", "logit", "logitps", "logitpropensityscore", "sdlogit", "standardizedlogit", "standardizedlogitpropensityscore"})
                Case "none", "no", "false", "0"
                    Return PsmCaliperScale.None
                Case "raw", "ps", "rawps", "rawpropensity", "rawpropensityscore"
                    Return PsmCaliperScale.RawPropensityScore
                Case "sd", "sdps", "standardized", "standardizedps", "standardizedpropensityscore"
                    Return PsmCaliperScale.StandardizedPropensityScore
                Case "logit", "logitps", "logitpropensityscore"
                    Return PsmCaliperScale.LogitPropensityScore
                Case "sdlogit", "standardizedlogit", "standardizedlogitpropensityscore"
                    Return PsmCaliperScale.StandardizedLogitPropensityScore
                Case Else
                    Return defaultValue
            End Select
        End Function

        Public Shared Function ParseOrder(value As String, defaultValue As PsmMatchingOrder) As PsmMatchingOrder
            Dim s As String = NormalizeOptionKey(value)
            Select Case LegacyUdfText.CaseToken(s, New String() {"asinput", "input", "original", "ascending", "psascending", "propensityascending", "descending", "psdescending", "propensitydescending", "random", "hardest", "hardestfirst", "bestfirst"})
                Case "asinput", "input", "original"
                    Return PsmMatchingOrder.AsInput
                Case "ascending", "psascending", "propensityascending"
                    Return PsmMatchingOrder.PropensityAscending
                Case "descending", "psdescending", "propensitydescending"
                    Return PsmMatchingOrder.PropensityDescending
                Case "random"
                    Return PsmMatchingOrder.Random
                Case "hardest", "hardestfirst", "bestfirst"
                    Return PsmMatchingOrder.HardestFirst
                Case Else
                    Return defaultValue
            End Select
        End Function

        Public Shared Function ParseSupport(value As String, defaultValue As PsmCommonSupportMode) As PsmCommonSupportMode
            Dim s As String = NormalizeOptionKey(value)
            Select Case LegacyUdfText.CaseToken(s, New String() {"none", "no", "false", "0", "overlap", "minmax", "dropoutsideoverlaprange", "treated", "dropoutsidetreated", "dropcontrolsoutsidetreatedrange", "control", "controls", "dropoutsidcontrol", "droptreatedoutsidecontrolrange"})
                Case "none", "no", "false", "0"
                    Return PsmCommonSupportMode.None
                Case "overlap", "minmax", "dropoutsideoverlaprange"
                    Return PsmCommonSupportMode.DropOutsideOverlapRange
                Case "treated", "dropoutsidetreated", "dropcontrolsoutsidetreatedrange"
                    Return PsmCommonSupportMode.DropControlsOutsideTreatedRange
                Case "control", "controls", "dropoutsidcontrol", "droptreatedoutsidecontrolrange"
                    Return PsmCommonSupportMode.DropTreatedOutsideControlRange
                Case Else
                    Return defaultValue
            End Select
        End Function

        Public Shared Function ParseBoolean(value As String, defaultValue As Boolean) As Boolean
            If String.IsNullOrWhiteSpace(value) Then Return defaultValue
            Select Case LegacyUdfText.CaseToken(value.Trim().ToLowerInvariant(), New String() {"true", "t", "yes", "y", "1", "on", "false", "f", "no", "n", "0", "off"})
                Case "true", "t", "yes", "y", "1", "on"
                    Return True
                Case "false", "f", "no", "n", "0", "off"
                    Return False
                Case Else
                    Return defaultValue
            End Select
        End Function

        Public Shared Function ParseInteger(value As String, defaultValue As Integer) As Integer
            Dim parsed As Integer
            If Integer.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, parsed) Then Return parsed
            Return defaultValue
        End Function

        Public Shared Function ParseDouble(value As String, defaultValue As Double) As Double
            Dim parsed As Double
            If Double.TryParse(value, NumberStyles.Float Or NumberStyles.AllowThousands, CultureInfo.InvariantCulture, parsed) Then Return parsed
            If Double.TryParse(value, NumberStyles.Float Or NumberStyles.AllowThousands, CultureInfo.CurrentCulture, parsed) Then Return parsed
            Return defaultValue
        End Function

        Public Shared Function NormalizeOptionKey(value As String) As String
            If value Is Nothing Then Return String.Empty
            Dim chars As New List(Of Char)()
            For Each ch As Char In value.Trim().ToLowerInvariant()
                If Char.IsLetterOrDigit(ch) Then chars.Add(ch)
            Next
            Return New String(chars.ToArray())
        End Function
    End Class

    Public NotInheritable Class CoxUDFsOptions
        Private Sub New()
        End Sub

        Public Shared Function ParseResidualType(v As String) As ResidualType
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return ResidualType.Martingale
            Select Case LegacyUdfText.CaseToken(s.Trim().ToLowerInvariant(), New String() {"martingale", "deviance", "schoenfeld", "dfbeta"})
                Case "martingale" : Return ResidualType.Martingale
                Case "deviance" : Return ResidualType.Deviance
                Case "schoenfeld" : Return ResidualType.Schoenfeld
                Case "dfbeta" : Return ResidualType.Dfbeta
                Case Else : Return ResidualType.Martingale
            End Select
        End Function
    End Class

    Public NotInheritable Class GEEUDFsOptions
        Private Sub New()
        End Sub

        Public Shared Function ParseGeeLsmEstimateScale(v As String) As Boolean
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return False
            Select Case LegacyUdfText.CaseToken(NormalizeKey(s), New String() {"response", "mean", "probability", "mu"})
                Case "response", "mean", "probability", "mu"
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Public Shared Function ParseGeeCovarianceName(v As String) As String
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return "Independence"

            Select Case LegacyUdfText.CaseToken(NormalizeKey(s), New String() {"independence", "independent", "id", "identity", "exchangeable", "exchangable", "compoundsymmetry", "cs", "exch", "exchangeablecs", "compoundsymmetrycs", "autoregressive", "ar1", "ar", "autoregressivear1", "ar1autoregressive", "toeplitz", "toep", "toeplitztoep", "toeptoeplitz", "stationary", "stationarymdependent", "unstructured", "un", "uns", "unstructuredun"})
                Case "independence", "independent", "id", "identity"
                    Return "Independence"
                Case "exchangeable", "exchangable", "compoundsymmetry", "cs", "exch", "exchangeablecs", "compoundsymmetrycs"
                    Return "Exchangable"
                Case "autoregressive", "ar1", "ar", "autoregressivear1", "ar1autoregressive"
                    Return "Autoregressive"
                Case "toeplitz", "toep", "toeplitztoep", "toeptoeplitz", "stationary", "stationarymdependent"
                    Return "Toeplitz"
                Case "unstructured", "un", "uns", "unstructuredun"
                    Return "Unstructured"
                Case Else
                    Return Nothing
            End Select
        End Function

        Public Shared Function ParseGeeStandardErrorType(v As String) As String
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return "Robust"

            Select Case LegacyUdfText.CaseToken(NormalizeKey(s), New String() {"robust", "sandwich", "empirical", "naive", "modelbased", "model", "biasreduced", "biascorrected", "biascorr", "manclderouen"})
                Case "robust", "sandwich", "empirical"
                    Return "Robust"
                Case "naive", "modelbased", "model"
                    Return "Naive"
                Case "biasreduced", "biascorrected", "biascorr", "manclderouen"
                    Return "Bias Reduced"
                Case Else
                    Return Nothing
            End Select
        End Function

        Public Shared Function ParseGeeResidualType(v As String) As String
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return "all"

            Select Case LegacyUdfText.CaseToken(NormalizeKey(s), New String() {"all", "raw", "response", "deviance", "dev", "pearson", "stdpearson", "standardizedpearson", "scaledpearson", "stddeviance", "standardizeddeviance", "scaleddeviance", "working", "work"})
                Case "all"
                    Return "all"
                Case "raw", "response"
                    Return "raw"
                Case "deviance", "dev"
                    Return "deviance"
                Case "pearson"
                    Return "pearson"
                Case "stdpearson", "standardizedpearson", "scaledpearson"
                    Return "stdpearson"
                Case "stddeviance", "standardizeddeviance", "scaleddeviance"
                    Return "stddeviance"
                Case "working", "work"
                    Return "working"
                Case Else
                    Return "all"
            End Select
        End Function
    End Class

    Public NotInheritable Class GLMUDFsOptions
        Private Sub New()
        End Sub

        Public Shared Function ParseGlmResidualType(v As String) As String
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return "all"

            Select Case LegacyUdfText.CaseToken(NormalizeKey(s), New String() {"all", "raw", "response", "deviance", "dev", "pearson", "stdpearson", "standardizedpearson", "stddeviance", "standardizeddeviance", "leverage", "hat", "cook", "cooksdistance", "cookdistance"})
                Case "all"
                    Return "all"
                Case "raw", "response"
                    Return "raw"
                Case "deviance", "dev"
                    Return "deviance"
                Case "pearson"
                    Return "pearson"
                Case "stdpearson", "standardizedpearson"
                    Return "stdpearson"
                Case "stddeviance", "standardizeddeviance"
                    Return "stddeviance"
                Case "leverage", "hat"
                    Return "leverage"
                Case "cook", "cooksdistance", "cookdistance"
                    Return "cook"
                Case Else
                    Return "all"
            End Select
        End Function
    End Class

    Public NotInheritable Class LinearModelUDFsOptions
        Private Sub New()
        End Sub

        Public Shared Function ParseLmAnovaScope(v As String) As String
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return "overall"

            Select Case LegacyUdfText.CaseToken(s.Trim().ToLowerInvariant(), New String() {"type1", "typei", "i", "seq", "sequential", "type3", "typeiii", "iii", "partial"})
                Case "type1", "typei", "i", "seq", "sequential"
                    Return "type1"
                Case "type3", "typeiii", "iii", "partial"
                    Return "type3"
                Case Else
                    Return "overall"
            End Select
        End Function

        Public Shared Function ParseLmResidualType(v As String) As String
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return "all"

            Select Case LegacyUdfText.CaseToken(s.Trim().ToLowerInvariant(), New String() {"fitted", "fit", "mean", "pred", "prediction", "residual", "resid", "raw", "leverage", "hat", "stdresid", "standardized", "standardizedresidual", "std", "studentized", "cooksd", "cook", "cooks", "cooksdistance", "jackknife", "press", "deleted"})
                Case "fitted", "fit", "mean", "pred", "prediction"
                    Return "fitted"
                Case "residual", "resid", "raw"
                    Return "residual"
                Case "leverage", "hat"
                    Return "leverage"
                Case "stdresid", "standardized", "standardizedresidual", "std", "studentized"
                    Return "stdresid"
                Case "cooksd", "cook", "cooks", "cooksdistance"
                    Return "cooksd"
                Case "jackknife", "press", "deleted"
                    Return "jackknife"
                Case Else
                    Return "all"
            End Select
        End Function
    End Class

    Public NotInheritable Class MixedModelUDFsOptions
        Private Sub New()
        End Sub

        Public Shared Function NormalizeDesignColumnName(s As String) As String
            If s Is Nothing Then Return String.Empty
            Return New String(s.Trim().ToLowerInvariant().Where(Function(ch) Char.IsLetterOrDigit(ch)).ToArray())
        End Function
    End Class

    Public NotInheritable Class MultinomialLogitUDFsOptions
        Private Sub New()
        End Sub

        Public Shared Function ParseMultinomialResidualType(v As String) As String
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return "all"

            Select Case LegacyUdfText.CaseToken(s.Trim().ToLowerInvariant(), New String() {"all", "observed", "fittedmean", "mean", "fittedmeans", "prob", "probability", "probabilities", "fittedprob", "fittedprobability", "response", "raw", "pearson", "stdpearson", "standardizedpearson", "deviance", "dev", "stddeviance", "standardizeddeviance", "leverage", "hat"})
                Case "all"
                    Return "all"
                Case "observed"
                    Return "observed"
                Case "fittedmean", "mean", "fittedmeans"
                    Return "fittedmean"
                Case "prob", "probability", "probabilities", "fittedprob", "fittedprobability"
                    Return "prob"
                Case "response", "raw"
                    Return "response"
                Case "pearson"
                    Return "pearson"
                Case "stdpearson", "standardizedpearson"
                    Return "stdpearson"
                Case "deviance", "dev"
                    Return "deviance"
                Case "stddeviance", "standardizeddeviance"
                    Return "stddeviance"
                Case "leverage", "hat"
                    Return "leverage"
                Case Else
                    Return "all"
            End Select
        End Function
    End Class

    Public NotInheritable Class OrdinalLogitUDFsOptions
        Private Sub New()
        End Sub

        Public Shared Function ParseOrdinalResidualType(v As String) As String
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return "all"

            Select Case LegacyUdfText.CaseToken(s.Trim().ToLowerInvariant(), New String() {"all", "fittedmean", "mean", "fittedmeans", "prob", "probability", "probabilities", "fittedprob", "fittedprobability", "response", "raw", "pearson", "stdpearson", "standardizedpearson", "deviance", "dev", "stddeviance", "standardizeddeviance", "leverage", "hat"})
                Case "all"
                    Return "all"
                Case "fittedmean", "mean", "fittedmeans"
                    Return "fittedmean"
                Case "prob", "probability", "probabilities", "fittedprob", "fittedprobability"
                    Return "prob"
                Case "response", "raw"
                    Return "response"
                Case "pearson"
                    Return "pearson"
                Case "stdpearson", "standardizedpearson"
                    Return "stdpearson"
                Case "deviance", "dev"
                    Return "deviance"
                Case "stddeviance", "standardizeddeviance"
                    Return "stddeviance"
                Case "leverage", "hat"
                    Return "leverage"
                Case Else
                    Return "all"
            End Select
        End Function
    End Class

    Public NotInheritable Class ZIPUDFsOptions
        Private Sub New()
        End Sub

        Public Shared Function ParseZipComponent(v As String) As String
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return "all"

            Select Case LegacyUdfText.CaseToken(NormalizeKey(s), New String() {"all", "count", "poisson", "countpart", "poissonpart", "zero", "logistic", "zeropart", "inflation", "zeroinflation"})
                Case "all"
                    Return "all"
                Case "count", "poisson", "countpart", "poissonpart"
                    Return "count"
                Case "zero", "logistic", "zeropart", "inflation", "zeroinflation"
                    Return "zero"
                Case Else
                    Return Nothing
            End Select
        End Function

        Public Shared Function ParseZipResidualType(v As String) As String
            Dim s As String = v
            If String.IsNullOrWhiteSpace(s) Then Return "all"

            Select Case LegacyUdfText.CaseToken(NormalizeKey(s), New String() {"all", "raw", "response", "pearson"})
                Case "all"
                    Return "all"
                Case "raw", "response"
                    Return "raw"
                Case "pearson"
                    Return "pearson"
                Case Else
                    Return "all"
            End Select
        End Function
    End Class

    Public NotInheritable Class SampleSizeUDFsOptions
        Private Sub New()
        End Sub
        Private Const HypothesisSuperiority As String = "superiority"
        Private Const HypothesisNonInferiority As String = "noninferiority"
        Private Const HypothesisEquivalence As String = "equivalence"

        Public Shared Function ResolveSampleSizeHypothesisType(value As String) As String
            Dim s As String = value
            If String.IsNullOrWhiteSpace(s) Then Return HypothesisSuperiority

            Select Case LegacyUdfText.CaseToken(s.Trim().ToLowerInvariant(), New String() {"superiority", "superior", "sup", "noninferiority", "non-inferiority", "noninferior", "non-inferior", "ni", "equivalence", "equivalent", "equiv", "eq"})
                Case "superiority", "superior", "sup"
                    Return HypothesisSuperiority
                Case "noninferiority", "non-inferiority", "noninferior", "non-inferior", "ni"
                    Return HypothesisNonInferiority
                Case "equivalence", "equivalent", "equiv", "eq"
                    Return HypothesisEquivalence
                Case Else
                    Return Nothing
            End Select
        End Function
    End Class

    Public NotInheritable Class UdfDataImportOptions
        Private Sub New()
        End Sub

        Public Shared Function GetCoxTieMethod(arg As String, defaultValue As TieMethod) As TieMethod
            Dim s As String = arg
            If String.IsNullOrWhiteSpace(s) Then Return defaultValue

            Select Case LegacyUdfText.CaseToken(s.Trim().ToLowerInvariant(), New String() {"breslow", "efron", "exact"})
                Case "breslow"
                    Return TieMethod.Breslow
                Case "efron"
                    Return TieMethod.Efron
                Case "exact"
                    Return TieMethod.Exact
                Case Else
                    Return defaultValue
            End Select
        End Function

        Public Shared Function ParseAgreementCiMethod(arg As String, defaultValue As Global.BESHStatNG.Core.Agreement.AgreementCiMethod) As Global.BESHStatNG.Core.Agreement.AgreementCiMethod
            Dim s As String = NormalizeToken(arg)
            If LegacyUdfText.EqualText(s, "") Then Return defaultValue
            Select Case LegacyUdfText.CaseToken(s, New String() {"ANALYTICAL", "ANALYTIC", "JACKKNIFE", "JACK", "BOOTSTRAP", "PERCENTILE", "BOOTSTRAPPERCENTILE", "BOOTSTRAP_PERCENTILE", "BCA", "BOOTSTRAPBCA", "BOOTSTRAP_BCA"})
                Case "ANALYTICAL", "ANALYTIC"
                    Return Global.BESHStatNG.Core.Agreement.AgreementCiMethod.Analytical
                Case "JACKKNIFE", "JACK"
                    Return Global.BESHStatNG.Core.Agreement.AgreementCiMethod.Jackknife
                Case "BOOTSTRAP", "PERCENTILE", "BOOTSTRAPPERCENTILE", "BOOTSTRAP_PERCENTILE"
                    Return Global.BESHStatNG.Core.Agreement.AgreementCiMethod.BootstrapPercentile
                Case "BCA", "BOOTSTRAPBCA", "BOOTSTRAP_BCA"
                    Return Global.BESHStatNG.Core.Agreement.AgreementCiMethod.BootstrapBCa
                Case Else
                    Throw New ArgumentException("Unsupported ciMethod. Use analytical, jackknife, bootstrap, or bca.")
            End Select
        End Function

        Public Shared Function ParseBlandAltmanMode(arg As String, defaultValue As Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode) As Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode
            Dim s As String = NormalizeToken(arg)
            If LegacyUdfText.EqualText(s, "") Then Return defaultValue
            Select Case LegacyUdfText.CaseToken(s, New String() {"AUTO", "SIMPLE", "PAIRS", "SIMPLEPAIRS", "REPEATED", "REPEATEDBYSUBJECT", "SUBJECT"})
                Case "AUTO"
                    Return Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode.Auto
                Case "SIMPLE", "PAIRS", "SIMPLEPAIRS"
                    Return Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode.SimplePairs
                Case "REPEATED", "REPEATEDBYSUBJECT", "SUBJECT"
                    Return Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode.RepeatedBySubject
                Case Else
                    Throw New ArgumentException("Unsupported Bland–Altman mode. Use auto, simple, or repeated.")
            End Select
        End Function

        Public Shared Function ParseBlandAltmanScale(arg As String, defaultValue As Global.BESHStatNG.Core.Agreement.BlandAltmanScale) As Global.BESHStatNG.Core.Agreement.BlandAltmanScale
            Dim s As String = NormalizeToken(arg)
            If LegacyUdfText.EqualText(s, "") Then Return defaultValue
            Select Case LegacyUdfText.CaseToken(s, New String() {"RAW", "RAWDIFFERENCE", "DIFF", "DIFFERENCE", "MEANPCT", "PERCENTOFMEAN", "PCTMEAN", "PERCENTMEAN", "REFPCT", "PERCENTOFREFERENCE", "PCTREF", "PERCENTREF", "REFERENCE", "TESTPCT", "PERCENTOFTEST", "PCTTEST", "PERCENTTEST", "LOGRATIO", "LOG", "RATIO"})
                Case "RAW", "RAWDIFFERENCE", "DIFF", "DIFFERENCE"
                    Return Global.BESHStatNG.Core.Agreement.BlandAltmanScale.RawDifference
                Case "MEANPCT", "PERCENTOFMEAN", "PCTMEAN", "PERCENTMEAN"
                    Return Global.BESHStatNG.Core.Agreement.BlandAltmanScale.PercentOfMean
                Case "REFPCT", "PERCENTOFREFERENCE", "PCTREF", "PERCENTREF", "REFERENCE"
                    Return Global.BESHStatNG.Core.Agreement.BlandAltmanScale.PercentOfReference
                Case "TESTPCT", "PERCENTOFTEST", "PCTTEST", "PERCENTTEST"
                    Return Global.BESHStatNG.Core.Agreement.BlandAltmanScale.PercentOfTest
                Case "LOGRATIO", "LOG", "RATIO"
                    Return Global.BESHStatNG.Core.Agreement.BlandAltmanScale.LogRatio
                Case Else
                    Throw New ArgumentException("Unsupported Bland–Altman scale.")
            End Select
        End Function

        Public Shared Function ParseBlandAltmanXAxisMode(arg As String, defaultValue As Global.BESHStatNG.Core.Agreement.BlandAltmanXAxisMode) As Global.BESHStatNG.Core.Agreement.BlandAltmanXAxisMode
            Dim s As String = NormalizeToken(arg)
            If LegacyUdfText.EqualText(s, "") Then Return defaultValue
            Select Case LegacyUdfText.CaseToken(s, New String() {"MEAN", "MEANOFMETHODS", "REFERENCE", "REF", "X", "TEST", "Y"})
                Case "MEAN", "MEANOFMETHODS"
                    Return Global.BESHStatNG.Core.Agreement.BlandAltmanXAxisMode.MeanOfMethods
                Case "REFERENCE", "REF", "X"
                    Return Global.BESHStatNG.Core.Agreement.BlandAltmanXAxisMode.ReferenceMethod
                Case "TEST", "Y"
                    Return Global.BESHStatNG.Core.Agreement.BlandAltmanXAxisMode.TestMethod
                Case Else
                    Throw New ArgumentException("Unsupported Bland–Altman xAxis.")
            End Select
        End Function

        Public Shared Function ParseBlandAltmanPlotMode(arg As String, defaultValue As Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanPlotMode) As Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanPlotMode
            Dim s As String = NormalizeToken(arg)
            If LegacyUdfText.EqualText(s, "") Then Return defaultValue
            Select Case LegacyUdfText.CaseToken(s, New String() {"ALL", "OBS", "ALLOBSERVATIONS", "MEANS", "SUBJECTMEANS", "MEANSONLY", "BOTH", "ALLANDMEANS", "ALLOBSERVATIONSANDSUBJECTMEANS"})
                Case "ALL", "OBS", "ALLOBSERVATIONS"
                    Return Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanPlotMode.AllObservations
                Case "MEANS", "SUBJECTMEANS", "MEANSONLY"
                    Return Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanPlotMode.SubjectMeansOnly
                Case "BOTH", "ALLANDMEANS", "ALLOBSERVATIONSANDSUBJECTMEANS"
                    Return Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanPlotMode.AllObservationsAndSubjectMeans
                Case Else
                    Throw New ArgumentException("Unsupported Bland–Altman plotMode.")
            End Select
        End Function

        Public Shared Function ParseKappaWeighting(arg As String, defaultValue As Global.BESHStatNG.Core.Agreement.KappaWeightingScheme) As Global.BESHStatNG.Core.Agreement.KappaWeightingScheme
            Dim s As String = NormalizeToken(arg)
            If LegacyUdfText.EqualText(s, "") Then Return defaultValue
            Select Case LegacyUdfText.CaseToken(s, New String() {"UNWEIGHTED", "COHEN", "NONE", "LINEAR", "QUADRATIC", "CICCHETTI", "CICCHETTIALLISON", "CA", "FLEISS", "FLEISSCOHEN", "FC", "CUSTOM"})
                Case "UNWEIGHTED", "COHEN", "NONE"
                    Return Global.BESHStatNG.Core.Agreement.KappaWeightingScheme.Unweighted
                Case "LINEAR"
                    Return Global.BESHStatNG.Core.Agreement.KappaWeightingScheme.Linear
                Case "QUADRATIC"
                    Return Global.BESHStatNG.Core.Agreement.KappaWeightingScheme.Quadratic
                Case "CICCHETTI", "CICCHETTIALLISON", "CA"
                    Return Global.BESHStatNG.Core.Agreement.KappaWeightingScheme.CicchettiAllison
                Case "FLEISS", "FLEISSCOHEN", "FC"
                    Return Global.BESHStatNG.Core.Agreement.KappaWeightingScheme.FleissCohen
                Case "CUSTOM"
                    Return Global.BESHStatNG.Core.Agreement.KappaWeightingScheme.Custom
                Case Else
                    Throw New ArgumentException("Unsupported kappa weighting scheme.")
            End Select
        End Function

        Public Shared Function ParseDemingVarianceModel(arg As String, defaultValue As Global.BESHStatNG.Core.Agreement.DemingVarianceModel) As Global.BESHStatNG.Core.Agreement.DemingVarianceModel
            Dim s As String = NormalizeToken(arg)
            If LegacyUdfText.EqualText(s, "") Then Return defaultValue
            Select Case LegacyUdfText.CaseToken(s, New String() {"LAMBDA", "CONSTANTLAMBDA", "CONSTANT", "POINTWISE", "KNOWNPOINTWISESD", "SD", "POINTWISESD", "CV", "CONSTANTCV"})
                Case "LAMBDA", "CONSTANTLAMBDA", "CONSTANT"
                    Return Global.BESHStatNG.Core.Agreement.DemingVarianceModel.ConstantLambda
                Case "POINTWISE", "KNOWNPOINTWISESD", "SD", "POINTWISESD"
                    Return Global.BESHStatNG.Core.Agreement.DemingVarianceModel.KnownPointwiseSD
                Case "CV", "CONSTANTCV"
                    Return Global.BESHStatNG.Core.Agreement.DemingVarianceModel.ConstantCV
                Case Else
                    Throw New ArgumentException("Unsupported Deming varianceModel.")
            End Select
        End Function

        Public Shared Function ParseIccModel(arg As String, defaultValue As String) As String
            Dim s As String = NormalizeToken(arg)
            If LegacyUdfText.EqualText(s, "") Then Return defaultValue
            Select Case LegacyUdfText.CaseToken(s, New String() {"ICC11", "11", "ICC1K", "1K", "ICC21", "21", "ICC2K", "2K", "ICC31", "31", "ICC3K", "3K"})
                Case "ICC11", "11"
                    Return "ICC11"
                Case "ICC1K", "1K"
                    Return "ICC1K"
                Case "ICC21", "21"
                    Return "ICC21"
                Case "ICC2K", "2K"
                    Return "ICC2K"
                Case "ICC31", "31"
                    Return "ICC31"
                Case "ICC3K", "3K"
                    Return "ICC3K"
                Case Else
                    Throw New ArgumentException("Unsupported ICC model. Use ICC11, ICC1K, ICC21, ICC2K, ICC31, or ICC3K.")
            End Select
        End Function

        Public Shared Function GetFormulaAddressingMode(arg As String, defaultMode As String) As String
            Dim s As String = arg
            If String.IsNullOrWhiteSpace(s) Then Return defaultMode

            Select Case LegacyUdfText.CaseToken(s.Trim().ToLowerInvariant(), New String() {"relative", "rel", "x", "absolute", "abs", "worksheet", "names", "name", "quoted", "variables", "varnames"})
                Case "relative", "rel", "x"
                    Return "relative"
                Case "absolute", "abs", "worksheet"
                    Return "absolute"
                Case "names", "name", "quoted", "variables", "varnames"
                    Return "names"
                Case Else
                    Return defaultMode
            End Select
        End Function

        Public Shared Function NormalizeOptionKey(value As String) As String
            If value Is Nothing Then Return String.Empty

            Return value.Trim().ToLowerInvariant().Replace(" ", String.Empty).Replace("-", String.Empty).Replace("_", String.Empty)
        End Function

        Public Shared Function GetHistogramBinRule(arg As String) As String
            Dim token As String = NormalizeOptionKey(arg)
            If String.IsNullOrWhiteSpace(token) Then Return "(Sturges)"

            Select Case LegacyUdfText.CaseToken(token, New String() {"sturges", "sturge", "doane", "doan", "scott", "freedmandiaconis", "fd"})
                Case "sturges", "sturge"
                    Return "(Sturges)"
                Case "doane", "doan"
                    Return "(Doane)"
                Case "scott"
                    Return "(Scott)"
                Case "freedmandiaconis", "fd"
                    Return "(Freedman-Diaconis)"
                Case Else
                    Return "(Sturges)"
            End Select
        End Function

        Public Shared Function ParseRocDirection(direction As String) As Boolean
            Dim token As String = NormalizeOptionKey(direction)
            If String.IsNullOrWhiteSpace(token) Then Return False
            Return (LegacyUdfText.EqualText(token, "lower") OrElse LegacyUdfText.EqualText(token, "low") OrElse LegacyUdfText.EqualText(token, "smaller") OrElse LegacyUdfText.EqualText(token, "decreasing"))
        End Function

        Public Shared Function GetRegressionFamilyCode(arg As String) As String
            Dim s As String = arg
            If String.IsNullOrWhiteSpace(s) Then Return "Gaussian"

            Select Case LegacyUdfText.CaseToken(NormalizeRegressionOptionKey(s), New String() {"binomial", "binary", "logistic", "poisson", "count", "negativebinomial", "negativebinom", "negativebin", "negbin", "nb", "nb2", "gaussian", "normal", "gamma"})
                Case "binomial", "binary", "logistic"
                    Return "Binomial"
                Case "poisson", "count"
                    Return "Poisson"
                Case "negativebinomial", "negativebinom", "negativebin", "negbin", "nb", "nb2"
                    Return "NegativeBinomial"
                Case "gaussian", "normal"
                    Return "Gaussian"
                Case "gamma"
                    Return "Gamma"
                Case Else
                    Return Nothing
            End Select
        End Function

        Public Shared Function GetRegressionLinkName(arg As String, familyDisplayName As String) As String
            Dim s As String = arg
            If String.IsNullOrWhiteSpace(s) Then
                Return Global.BESHStatNG.Core.regression.GetCanonicalLinkFromDisplayName(familyDisplayName)
            End If

            Select Case LegacyUdfText.CaseToken(NormalizeRegressionOptionKey(s), New String() {"logit", "probit", "log", "identity", "id", "sqrt", "squareroot", "inverse", "reciprocal", "power"})
                Case "logit"
                    Return "Logit"
                Case "probit"
                    Return "Probit"
                Case "log"
                    Return "Log"
                Case "identity", "id"
                    Return "Identity"
                Case "sqrt", "squareroot"
                    Return "Sqrt"
                Case "inverse", "reciprocal"
                    Return "Inverse"
                Case "power"
                    Return "Power"
                Case Else
                    Return Nothing
            End Select
        End Function

        Public Shared Function NormalizeRegressionOptionKey(value As String) As String
            If value Is Nothing Then Return String.Empty

            Dim chars As New List(Of Char)()
            For Each ch As Char In value.Trim().ToLowerInvariant()
                If Char.IsLetterOrDigit(ch) Then chars.Add(ch)
            Next

            Return New String(chars.ToArray())
        End Function
    End Class

    Public NotInheritable Class UdfOutputTablesOptions
        Private Sub New()
        End Sub

        Public Shared Function NormalizeResultTableTitle(title As String) As String
            If title Is Nothing Then Return String.Empty
            Return New String(title.Trim().ToUpperInvariant().Where(Function(ch) Char.IsLetterOrDigit(ch)).ToArray())
        End Function
    End Class

    Public NotInheritable Class UdfScalarUtilitiesOptions
        Private Sub New()
        End Sub

        Public Shared Function NormalizeMatchToken(value As String, Optional toUpper As Boolean = True, Optional removeUnderscore As Boolean = False) As String
            If value Is Nothing Then Return String.Empty

            Dim normalized As String = value.Trim()
            normalized = If(toUpper, normalized.ToUpperInvariant(), normalized.ToLowerInvariant())
            normalized = normalized.Replace(" ", String.Empty).Replace("-", String.Empty)
            If removeUnderscore Then normalized = normalized.Replace("_", String.Empty)
            Return normalized
        End Function

        Public Shared Function NormalizeText(v As String) As String
            Return NormalizeMatchToken(v, toUpper:=True, removeUnderscore:=False)
        End Function

        Public Shared Function NormalizeToken(arg As String) As String
            Return NormalizeMatchToken(arg, toUpper:=True, removeUnderscore:=False)
        End Function

        Public Shared Function NormalizeKey(value As String) As String
            Return NormalizeMatchToken(value, toUpper:=False, removeUnderscore:=True)
        End Function

        Public Shared Function NormalizeMixedModelOptionToken(arg As String) As String
            Dim raw As String = arg
            If String.IsNullOrWhiteSpace(raw) Then Return String.Empty
            Return New String(raw.Trim().ToUpperInvariant().Where(Function(ch) Char.IsLetterOrDigit(ch)).ToArray())
        End Function

        Public Shared Function ParseMixedModelFitMethodStrict(arg As String, analysisLabel As String) As Global.BESHStatNG.Core.regression.MixedModelFitMethod
            Dim token As String = NormalizeMixedModelOptionToken(arg)
            If LegacyUdfText.EqualText(token, String.Empty) OrElse LegacyUdfText.EqualText(token, "REML") OrElse LegacyUdfText.EqualText(token, "RESTRICTEDML") OrElse LegacyUdfText.EqualText(token, "RESTRICTEDMAXIMUMLIKELIHOOD") Then
                Return Global.BESHStatNG.Core.regression.MixedModelFitMethod.REML
            End If
            If LegacyUdfText.EqualText(token, "ML") OrElse LegacyUdfText.EqualText(token, "MAXIMUMLIKELIHOOD") Then Return Global.BESHStatNG.Core.regression.MixedModelFitMethod.ML

            Throw New ArgumentException("Unsupported " & analysisLabel & " fitMethod. Use REML or ML.")
        End Function

        Public Shared Function ParseMixedModelInferenceMethodStrict(arg As String, analysisLabel As String) As Global.BESHStatNG.Core.regression.MixedModelFixedInferenceMethod
            Dim token As String = NormalizeMixedModelOptionToken(arg)
            If LegacyUdfText.EqualText(token, String.Empty) OrElse LegacyUdfText.EqualText(token, "KR") OrElse LegacyUdfText.EqualText(token, "KENWARDROGER") OrElse LegacyUdfText.EqualText(token, "KENWARDROGERDF") OrElse LegacyUdfText.EqualText(token, "KENWARDROGERF") Then
                Return Global.BESHStatNG.Core.regression.MixedModelFixedInferenceMethod.KenwardRoger
            End If
            If LegacyUdfText.EqualText(token, "SAT") OrElse LegacyUdfText.EqualText(token, "SATTERTHWAITE") OrElse LegacyUdfText.EqualText(token, "SATTERTHWAITEDF") Then Return Global.BESHStatNG.Core.regression.MixedModelFixedInferenceMethod.Satterthwaite
            If LegacyUdfText.EqualText(token, "BW") OrElse LegacyUdfText.EqualText(token, "BETWEENWITHIN") OrElse LegacyUdfText.EqualText(token, "BETWEENWITHINDF") Then Return Global.BESHStatNG.Core.regression.MixedModelFixedInferenceMethod.BetweenWithin
            If LegacyUdfText.EqualText(token, "RESID") OrElse LegacyUdfText.EqualText(token, "RESIDUAL") OrElse LegacyUdfText.EqualText(token, "RESIDUALDF") Then Return Global.BESHStatNG.Core.regression.MixedModelFixedInferenceMethod.ResidualDF
            If LegacyUdfText.EqualText(token, "WALD") OrElse LegacyUdfText.EqualText(token, "NORMAL") OrElse LegacyUdfText.EqualText(token, "WALDNORMAL") OrElse LegacyUdfText.EqualText(token, "Z") OrElse LegacyUdfText.EqualText(token, "LARGESAMPLENORMAL") Then Return Global.BESHStatNG.Core.regression.MixedModelFixedInferenceMethod.WaldNormal

            Throw New ArgumentException("Unsupported " & analysisLabel & " inference method. Use KR, Satterthwaite, BetweenWithin, ResidualDF, or Wald.")
        End Function

        Public Shared Function ParseMixedModelCovarianceOptimizerModeStrict(arg As String, analysisLabel As String) As Global.BESHStatNG.Core.regression.MixedModelCovarianceOptimizerMode
            Dim token As String = NormalizeMixedModelOptionToken(arg)
            If LegacyUdfText.EqualText(token, String.Empty) OrElse LegacyUdfText.EqualText(token, "AI") OrElse LegacyUdfText.EqualText(token, "AIREML") OrElse LegacyUdfText.EqualText(token, "AVERAGEINFORMATION") OrElse
               LegacyUdfText.EqualText(token, "AVERAGEINFORMATIONREML") OrElse LegacyUdfText.EqualText(token, "FISHER") OrElse LegacyUdfText.EqualText(token, "FISHERSCORING") OrElse
               LegacyUdfText.EqualText(token, "FISHERSCORE") OrElse LegacyUdfText.EqualText(token, "SAS") OrElse LegacyUdfText.EqualText(token, "PROCMIXED") OrElse LegacyUdfText.EqualText(token, "PROCMIXEDSTYLE") OrElse
               LegacyUdfText.EqualText(token, "AIFISHERSCORINGDEFAULT") Then
                Return Global.BESHStatNG.Core.regression.MixedModelCovarianceOptimizerMode.AverageInformationReml
            End If

            If LegacyUdfText.EqualText(token, "BFGS") OrElse LegacyUdfText.EqualText(token, "PROJECTEDBFGS") OrElse LegacyUdfText.EqualText(token, "PROJECTEDBFGSAUTO") OrElse
               LegacyUdfText.EqualText(token, "BFGSAUTOGRADIENT") OrElse LegacyUdfText.EqualText(token, "PROJECTEDBFGSAUTOGRADIENT") Then
                Return Global.BESHStatNG.Core.regression.MixedModelCovarianceOptimizerMode.ProjectedBfgs
            End If

            If LegacyUdfText.EqualText(token, "BFGSANALYTIC") OrElse LegacyUdfText.EqualText(token, "PROJECTEDBFGSANALYTIC") OrElse
               LegacyUdfText.EqualText(token, "PROJECTEDBFGSANALYTICGRADIENT") OrElse LegacyUdfText.EqualText(token, "ANALYTICBFGS") Then
                Return Global.BESHStatNG.Core.regression.MixedModelCovarianceOptimizerMode.ProjectedBfgsAnalyticGradient
            End If

            If LegacyUdfText.EqualText(token, "BFGSNUMERICAL") OrElse LegacyUdfText.EqualText(token, "PROJECTEDBFGSNUMERICAL") OrElse
               LegacyUdfText.EqualText(token, "BFGSFINITE") OrElse LegacyUdfText.EqualText(token, "BFGSFINITEDIFFERENCE") OrElse LegacyUdfText.EqualText(token, "NUMERICALBFGS") Then
                Return Global.BESHStatNG.Core.regression.MixedModelCovarianceOptimizerMode.ProjectedBfgs
            End If

            Throw New ArgumentException("Unsupported " & analysisLabel & " covOptimizerMode. Use AI, AverageInformation, FisherScoring, SAS, BFGS, BFGS_ANALYTIC, or BFGS_NUMERICAL.")
        End Function

        Public Shared Function ParseMixedModelCovarianceGradientModeStrict(arg As String, analysisLabel As String) As Global.BESHStatNG.Core.regression.MixedModelCovarianceGradientMode
            Dim token As String = NormalizeMixedModelOptionToken(arg)
            If LegacyUdfText.EqualText(token, String.Empty) OrElse LegacyUdfText.EqualText(token, "AUTO") OrElse LegacyUdfText.EqualText(token, "AUTOMATIC") OrElse LegacyUdfText.EqualText(token, "AUTOANALYTICWHEREAVAILABLE") Then
                Return Global.BESHStatNG.Core.regression.MixedModelCovarianceGradientMode.Auto
            End If
            If LegacyUdfText.EqualText(token, "ANALYTIC") OrElse LegacyUdfText.EqualText(token, "ANALYTICSCORE") OrElse LegacyUdfText.EqualText(token, "SCORE") Then
                Return Global.BESHStatNG.Core.regression.MixedModelCovarianceGradientMode.AnalyticScore
            End If
            If LegacyUdfText.EqualText(token, "ANALYTICVALIDATION") OrElse LegacyUdfText.EqualText(token, "ANALYTICSCOREVALIDATION") OrElse LegacyUdfText.EqualText(token, "ANALYTICWITHVALIDATION") OrElse
               LegacyUdfText.EqualText(token, "VALIDATE") OrElse LegacyUdfText.EqualText(token, "VALIDATION") OrElse LegacyUdfText.EqualText(token, "ANALYTICSCOREFINITEDIFFERENCEVALIDATION") OrElse
               LegacyUdfText.EqualText(token, "ANALYTICSCOREWITHFINITEDIFFERENCEVALIDATION") Then
                Return Global.BESHStatNG.Core.regression.MixedModelCovarianceGradientMode.AnalyticScoreWithFiniteDifferenceValidation
            End If
            If LegacyUdfText.EqualText(token, "NUMERICAL") OrElse LegacyUdfText.EqualText(token, "FINITE") OrElse LegacyUdfText.EqualText(token, "FINITEDIFFERENCE") OrElse
               LegacyUdfText.EqualText(token, "FD") OrElse LegacyUdfText.EqualText(token, "NUMERICALFINITEDIFFERENCE") Then
                Return Global.BESHStatNG.Core.regression.MixedModelCovarianceGradientMode.NumericalFiniteDifference
            End If

            Throw New ArgumentException("Unsupported " & analysisLabel & " covGradientMode. Use Auto, Analytic, AnalyticValidation, Validate, Numerical, or FiniteDifference.")
        End Function

        Public Shared Sub ApplyMixedModelOptimizerShortcutToGradient(optimizerArg As String,
                                                             ByRef gradientMode As Global.BESHStatNG.Core.regression.MixedModelCovarianceGradientMode)
            Dim token As String = NormalizeMixedModelOptionToken(optimizerArg)
            If LegacyUdfText.EqualText(token, "BFGSANALYTIC") OrElse LegacyUdfText.EqualText(token, "PROJECTEDBFGSANALYTIC") OrElse
               LegacyUdfText.EqualText(token, "PROJECTEDBFGSANALYTICGRADIENT") OrElse LegacyUdfText.EqualText(token, "ANALYTICBFGS") Then
                gradientMode = Global.BESHStatNG.Core.regression.MixedModelCovarianceGradientMode.AnalyticScore
            ElseIf LegacyUdfText.EqualText(token, "BFGSNUMERICAL") OrElse LegacyUdfText.EqualText(token, "PROJECTEDBFGSNUMERICAL") OrElse
                   LegacyUdfText.EqualText(token, "BFGSFINITE") OrElse LegacyUdfText.EqualText(token, "BFGSFINITEDIFFERENCE") OrElse LegacyUdfText.EqualText(token, "NUMERICALBFGS") Then
                gradientMode = Global.BESHStatNG.Core.regression.MixedModelCovarianceGradientMode.NumericalFiniteDifference
            End If
        End Sub

        Public Shared Function NormalizeMixedModelResidualCovarianceName(arg As String, defaultValue As String) As String
            Dim canonical As String = Nothing
            If TryClassifyMixedModelResidualCovarianceName(arg, defaultValue, canonical) Then Return canonical
            Return arg
        End Function

        Public Shared Function TryClassifyMixedModelResidualCovarianceName(arg As String, defaultValue As String, ByRef canonical As String) As Boolean
            Dim token As String = NormalizeMixedModelOptionToken(arg)
            If LegacyUdfText.EqualText(token, String.Empty) Then
                canonical = defaultValue
                Return True
            End If
            If LegacyUdfText.EqualText(token, "ID") OrElse LegacyUdfText.EqualText(token, "IDENTITY") OrElse LegacyUdfText.EqualText(token, "INDEPENDENCE") Then
                canonical = "Identity"
                Return True
            End If
            If LegacyUdfText.EqualText(token, "DIAG") OrElse LegacyUdfText.EqualText(token, "DIAGONAL") OrElse LegacyUdfText.EqualText(token, "DIAGONALHETEROGENEOUS") OrElse LegacyUdfText.EqualText(token, "HETEROGENEOUSDIAGONAL") Then
                canonical = "Diagonal"
                Return True
            End If
            If LegacyUdfText.EqualText(token, "CS") OrElse LegacyUdfText.EqualText(token, "COMPOUNDSYMMETRY") OrElse LegacyUdfText.EqualText(token, "EXCHANGEABLE") Then
                canonical = "CS"
                Return True
            End If
            If LegacyUdfText.EqualText(token, "HCS") OrElse LegacyUdfText.EqualText(token, "CSH") OrElse LegacyUdfText.EqualText(token, "HETEROGENEOUSCS") OrElse LegacyUdfText.EqualText(token, "HETEROGENEOUSCOMPOUNDSYMMETRY") Then
                canonical = "Heterogeneous CS"
                Return True
            End If
            If LegacyUdfText.EqualText(token, "AR1") OrElse LegacyUdfText.EqualText(token, "AR") OrElse LegacyUdfText.EqualText(token, "AUTOREGRESSIVE") Then
                canonical = "AR(1)"
                Return True
            End If
            If LegacyUdfText.EqualText(token, "HAR1") OrElse LegacyUdfText.EqualText(token, "HAR") OrElse LegacyUdfText.EqualText(token, "ARH1") OrElse LegacyUdfText.EqualText(token, "ARH") OrElse LegacyUdfText.EqualText(token, "HETEROGENEOUSAR1") OrElse LegacyUdfText.EqualText(token, "HETEROGENEOUSAR") OrElse LegacyUdfText.EqualText(token, "HETEROGENEOUSAUTOREGRESSIVE") Then
                canonical = "Heterogeneous AR(1)"
                Return True
            End If
            If LegacyUdfText.EqualText(token, "TOEP") OrElse LegacyUdfText.EqualText(token, "TOEPLITZ") Then
                canonical = "Toeplitz (TOEP)"
                Return True
            End If
            If LegacyUdfText.EqualText(token, "TOEPH") OrElse LegacyUdfText.EqualText(token, "TOEPHETEROGENEOUS") OrElse LegacyUdfText.EqualText(token, "HETEROGENEOUSTOEP") OrElse LegacyUdfText.EqualText(token, "HETEROGENEOUSTOEPLITZ") OrElse LegacyUdfText.EqualText(token, "TOEPLITZHETEROGENEOUS") Then
                canonical = "Heterogeneous Toeplitz (TOEPH)"
                Return True
            End If
            If LegacyUdfText.EqualText(token, "UN") OrElse LegacyUdfText.EqualText(token, "UNSTRUCTURED") Then
                canonical = "UN"
                Return True
            End If

            canonical = Nothing
            Return False
        End Function
    End Class
