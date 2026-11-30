Option Explicit On
Option Strict On
Imports BESHStatNG.Core.Multivariate
Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core, BESHStatNG

' Source-derived prechange selection; control reads only replaced by explicit parameters.
Public NotInheritable Class LegacyMultivariateSelectionSelection
    Public Shared Function GetSelectedKMeansInitialization(index As Integer) As Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod
        Select Case index
            Case 1
                Return Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod.Forgy
            Case 2
                Return Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod.RandomPartition
            Case 3
                Return Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod.UserSpecifiedCenters
            Case Else
                Return Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod.KMeansPlusPlus
        End Select
    End Function

    Public Shared Function GetSelectedKMeansDistanceMetric(index As Integer) As Global.BESHStatNG.Core.Multivariate.KMeansDistanceMetric
        If index = 1 Then
            Return Global.BESHStatNG.Core.Multivariate.KMeansDistanceMetric.Euclidean
        End If
        Return Global.BESHStatNG.Core.Multivariate.KMeansDistanceMetric.SquaredEuclidean
    End Function

    Public Shared Function GetSelectedKMeansStandardization(index As Integer) As Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode
        Select Case index
            Case 1
                Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.ZScores
            Case 2
                Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.RangeZeroToOne
            Case Else
                Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.None
        End Select
    End Function

    Public Shared Function GetSelectedKMeansMissingPolicy(index As Integer) As Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy
        If index = 1 Then
            Return Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy.ListwiseDeletion
        End If
        Return Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy.ErrorOnMissing
    End Function

    Public Shared Function GetSelectedKMeansEmptyClusterHandling(index As Integer) As Global.BESHStatNG.Core.Multivariate.EmptyClusterHandlingStrategy
        Select Case index
            Case 1
                Return Global.BESHStatNG.Core.Multivariate.EmptyClusterHandlingStrategy.RandomObservation
            Case 2
                Return Global.BESHStatNG.Core.Multivariate.EmptyClusterHandlingStrategy.KeepPreviousCenter
            Case Else
                Return Global.BESHStatNG.Core.Multivariate.EmptyClusterHandlingStrategy.FarthestObservation
        End Select
    End Function

    Public Shared Function GetSelectedHierarchicalLinkage(index As Integer) As Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod
        Select Case index
            Case 1
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.Complete
            Case 2
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.Average
            Case 3
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.WeightedAverage
            Case 4
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.SingleLinkage
            Case 5
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.Centroid
            Case 6
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.Median
            Case Else
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod.Ward
        End Select
    End Function

    Public Shared Function GetSelectedHierarchicalDistanceMetric(index As Integer) As Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric
        Select Case index
            Case 1
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Euclidean
            Case 2
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Manhattan
            Case 3
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Chebyshev
            Case 4
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Minkowski
            Case 5
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Cosine
            Case 6
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Correlation
            Case Else
                Return Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.SquaredEuclidean
        End Select
    End Function

    Public Shared Function GetSelectedHierarchicalStandardization(index As Integer) As Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode
        Select Case index
            Case 1
                Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.ZScores
            Case 2
                Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.RangeZeroToOne
            Case Else
                Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.None
        End Select
    End Function

    Public Shared Function GetSelectedHierarchicalMissingPolicy(index As Integer) As Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy
        If index = 1 Then
            Return Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy.ListwiseDeletion
        End If
        Return Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy.ErrorOnMissing
    End Function

    Public Shared Function GetSelectedHierarchicalDendrogramHeightMode(index As Integer) As Global.BESHStatNG.Core.Multivariate.DendrogramHeightMode
        If index = 1 Then
            Return Global.BESHStatNG.Core.Multivariate.DendrogramHeightMode.StepLevels
        End If
        Return Global.BESHStatNG.Core.Multivariate.DendrogramHeightMode.MergeDistance
    End Function

    Public Shared Function GetSelectedHierarchicalDendrogramOrientation(index As Integer) As Global.BESHStatNG.Core.Multivariate.DendrogramOrientation
        Select Case index
            Case 1
                Return Global.BESHStatNG.Core.Multivariate.DendrogramOrientation.Bottom
            Case 2
                Return Global.BESHStatNG.Core.Multivariate.DendrogramOrientation.Left
            Case 3
                Return Global.BESHStatNG.Core.Multivariate.DendrogramOrientation.Right
            Case Else
                Return Global.BESHStatNG.Core.Multivariate.DendrogramOrientation.Top
        End Select
    End Function

    Public Shared Function GetSelectedHierarchicalDendrogramLabelMode(index As Integer) As Global.BESHStatNG.Core.Multivariate.DendrogramLabelMode
        Select Case index
            Case 1
                Return Global.BESHStatNG.Core.Multivariate.DendrogramLabelMode.AxisTitle
            Case 2
                Return Global.BESHStatNG.Core.Multivariate.DendrogramLabelMode.None
            Case Else
                Return Global.BESHStatNG.Core.Multivariate.DendrogramLabelMode.DataLabels
        End Select
    End Function

    Public Shared Function GetSelectedFAExtractionMethod(index As Integer) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod
        Select Case index
            Case 1
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.PrincipalAxis
            Case 2
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.MaximumLikelihood ' MaximumLikelihood after enum extension
            Case 3
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.GeneralizedLeastSquares ' GeneralizedLeastSquares after enum extension
            Case 4
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.Image ' Image after enum extension
            Case 5
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.Alpha ' Alpha after enum extension
            Case Else
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.PrincipalComponents
        End Select
    End Function

    Public Shared Function GetSelectedFARotationMethod(index As Integer) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod
        Select Case index
            Case 1
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.Varimax
            Case 2
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.Quartimax
            Case 3
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.Equamax
            Case 4
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.Promax
            Case Else
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.None
        End Select
    End Function

    Public Shared Function GetSelectedFAScoreMethod(index As Integer) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisScoreMethod
        Select Case index
            Case 1
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisScoreMethod.Regression
            Case 2
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisScoreMethod.Bartlett
            Case Else
                Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisScoreMethod.None
        End Select
    End Function

    Public Shared Function GetSelectedFACommunalityInitialization(index As Integer) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisCommunalityInitialization
        If index = 1 Then
            Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisCommunalityInitialization.One
        End If
        Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation
    End Function

    Public Shared Function GetSelectedFAMissingPolicy(index As Integer) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisMissingValuePolicy
        If index = 1 Then
            Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisMissingValuePolicy.ListwiseDeletion
        End If
        Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisMissingValuePolicy.ErrorOnMissing
    End Function

    Public Shared Function GetSelectedFAMatrixType(covariance As Boolean) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisMatrixType
        If covariance Then
            Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisMatrixType.Covariance
        End If
        Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisMatrixType.Correlation
    End Function

    Public Shared Function GetSelectedHierarchicalMembershipMode(byHeight As Boolean) As Global.BESHStatNG.Core.Multivariate.HierarchicalMembershipDisplayMode
        If byHeight Then
            Return Global.BESHStatNG.Core.Multivariate.HierarchicalMembershipDisplayMode.ByHeight
        End If
        Return Global.BESHStatNG.Core.Multivariate.HierarchicalMembershipDisplayMode.ByClusterCount
    End Function

    Public Shared Function GetSelectedFARetentionMethod(eigen As Boolean, variance As Boolean) As Global.BESHStatNG.Core.Multivariate.FactorAnalysisRetentionMethod
        If eigen Then
            Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRetentionMethod.Eigenvalue
        End If
        If variance Then
            Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRetentionMethod.Variance
        End If
        Return Global.BESHStatNG.Core.Multivariate.FactorAnalysisRetentionMethod.Fixed
    End Function

    Public Shared Function GetSelectedDiscriminantMethod(txt As String) As Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysisMethod
        If txt.IndexOf("quadratic", StringComparison.OrdinalIgnoreCase) >= 0 OrElse txt.IndexOf("qda", StringComparison.OrdinalIgnoreCase) >= 0 Then
            Return Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysisMethod.Quadratic
        End If
        Return Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysisMethod.Linear
    End Function

    Public Shared Function GetSelectedDiscriminantMissingPolicy(txt As String) As Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy
        If txt.IndexOf("listwise", StringComparison.OrdinalIgnoreCase) >= 0 Then
            Return Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy.ListwiseDeletion
        End If
        Return Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy.ErrorOnMissing
    End Function

    Public Shared Function GetSelectedDiscriminantStandardization(txt As String) As Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode
        If txt.IndexOf("z", StringComparison.OrdinalIgnoreCase) >= 0 Then
            Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.ZScores
        End If
        If txt.IndexOf("range", StringComparison.OrdinalIgnoreCase) >= 0 OrElse txt.IndexOf("0 to 1", StringComparison.OrdinalIgnoreCase) >= 0 Then
            Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.RangeZeroToOne
        End If
        Return Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.None
    End Function

    Public Shared Function GetSelectedDiscriminantPriorMode(txt As String) As Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode

        If txt.IndexOf("user", StringComparison.OrdinalIgnoreCase) >= 0 Then
            Return Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode.UserSpecified
        End If
        If txt.IndexOf("equal", StringComparison.OrdinalIgnoreCase) >= 0 Then
            Return Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode.Equal
        End If
        Return Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode.ProportionalToGroupSizes
    End Function

    Public Shared Function GetSelectedDiscriminantValidationMode(txt As String) As Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode

        If txt.IndexOf("leave", StringComparison.OrdinalIgnoreCase) >= 0 Then
            Return Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode.LeaveOneOut
        End If
        If txt.IndexOf("k-fold", StringComparison.OrdinalIgnoreCase) >= 0 OrElse txt.IndexOf("k fold", StringComparison.OrdinalIgnoreCase) >= 0 OrElse txt.IndexOf("kfold", StringComparison.OrdinalIgnoreCase) >= 0 Then
            Return Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode.KFold
        End If
        If txt.IndexOf("holdout", StringComparison.OrdinalIgnoreCase) >= 0 Then
            Return Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode.Holdout
        End If
        Return Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode.None
    End Function

    Public Shared Sub ParsePriors(txt As String, ByRef categoryLabels() As Object, ByRef priorProbabilities() As Double)
        If txt.Trim() = String.Empty Then
            Throw New ArgumentException("User-specified priors were selected, but no prior definitions were supplied. Use the format GroupA=0.4; GroupB=0.6 or place each definition on a new line.")
        End If

        Dim normalized As String = txt.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)
        Dim chunks() As String = normalized.Split(New String() {vbLf, ";"}, StringSplitOptions.RemoveEmptyEntries)

        Dim labelList As New List(Of Object)
        Dim valueList As New List(Of Double)

        For Each rawChunk As String In chunks
            Dim chunk As String = rawChunk.Trim()
            If chunk = String.Empty Then Continue For

            Dim splitPos As Integer = chunk.IndexOf("="c)
            If splitPos < 0 Then splitPos = chunk.IndexOf(":"c)
            If splitPos <= 0 OrElse splitPos >= chunk.Length - 1 Then
                Throw New ArgumentException("Each user prior must be written as label=probability (for example: GroupA=0.4). Separate multiple definitions with semicolons or new lines.")
            End If

            Dim label As String = chunk.Substring(0, splitPos).Trim()
            Dim valueText As String = chunk.Substring(splitPos + 1).Trim()

            If label = String.Empty Then
                Throw New ArgumentException("Each user prior must include a non-empty group label.")
            End If

            Dim p As Double
            If Not Double.TryParse(valueText,
                               System.Globalization.NumberStyles.Float Or System.Globalization.NumberStyles.AllowThousands,
                               System.Globalization.CultureInfo.CurrentCulture,
                               p) Then
                If Not Double.TryParse(valueText,
                                   System.Globalization.NumberStyles.Float Or System.Globalization.NumberStyles.AllowThousands,
                                   System.Globalization.CultureInfo.InvariantCulture,
                                   p) Then
                    Throw New ArgumentException("Could not parse the user-specified prior probability '" & valueText & "'.")
                End If
            End If

            labelList.Add(label)
            valueList.Add(p)
        Next

        If labelList.Count = 0 Then
            Throw New ArgumentException("No valid user-specified priors were found.")
        End If

        categoryLabels = labelList.ToArray()
        priorProbabilities = valueList.ToArray()
    End Sub
End Class
