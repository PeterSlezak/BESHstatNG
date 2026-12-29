Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.Matrix

Namespace Multivariate

    ''' <summary>
    ''' Specifies whether a common pooled covariance matrix or group-specific covariance matrices are used.
    ''' </summary>
    Public Enum DiscriminantAnalysisMethod
        ''' <summary>
        ''' Linear discriminant analysis using a common pooled within-group covariance matrix.
        ''' </summary>
        Linear = 0

        ''' <summary>
        ''' Quadratic discriminant analysis using a separate covariance matrix for each group.
        ''' </summary>
        Quadratic = 1
    End Enum

    Friend NotInheritable Class DiscriminantTrainingSplitException
        Inherits ArgumentException

        Friend Sub New(message As String, mode As DiscriminantValidationMode, split As Integer, classOrdinal As Integer, seed As Integer?)
            MyBase.New(message)
            ValidationMode = mode
            SplitOrdinal = split
            Me.ClassOrdinal = classOrdinal
            EffectiveSeed = seed
        End Sub

        Friend ReadOnly Property ValidationMode As DiscriminantValidationMode
        Friend ReadOnly Property SplitOrdinal As Integer
        Friend ReadOnly Property ClassOrdinal As Integer
        Friend ReadOnly Property EffectiveSeed As Integer?
    End Class

    Friend NotInheritable Class DiscriminantNumericalException
        Inherits ArithmeticException

        Friend Sub New(message As String)
            MyBase.New(message)
        End Sub
    End Class

    ''' <summary>
    ''' Specifies how prior group probabilities are determined.
    ''' </summary>
    Public Enum DiscriminantPriorMode
        ''' <summary>
        ''' Set priors proportional to the observed training-group sizes.
        ''' </summary>
        ProportionalToGroupSizes = 0

        ''' <summary>
        ''' Give every group the same prior probability.
        ''' </summary>
        Equal = 1

        ''' <summary>
        ''' Use user-specified prior probabilities supplied through <see cref="DiscriminantAnalysis.priorInputs(Object(), Double())"/>.
        ''' </summary>
        UserSpecified = 2
    End Enum

    ''' <summary>
    ''' Specifies the optional validation strategy applied after the model is fitted.
    ''' </summary>
    Public Enum DiscriminantValidationMode
        ''' <summary>
        ''' Do not run an extra validation pass beyond the apparent (resubstitution) classification table.
        ''' </summary>
        None = 0

        ''' <summary>
        ''' Perform exact leave-one-out cross-validation.
        ''' </summary>
        LeaveOneOut = 1

        ''' <summary>
        ''' Perform stratified or unstratified k-fold cross-validation.
        ''' </summary>
        KFold = 2

        ''' <summary>
        ''' Perform a single train/test holdout split.
        ''' </summary>
        Holdout = 3
    End Enum

    ''' <summary>
    ''' Stores the prepared active analysis dataset after preprocessing.
    ''' </summary>
    Public Class DiscriminantPreparedData
        Public Property WorkingData As Double(,)
        Public Property ActiveOriginalData As Double(,)
        Public Property ActiveGroupLabels As String()
        Public Property ActiveRowLabels As String()
        Public Property ActiveOriginalIndices As Integer()
        Public Property RemovedOriginalIndices As Integer()
        Public Property RemovedRowLabels As String()
        Public Property VariableNames As String()
        Public Property ColumnLocations As Double()
        Public Property ColumnScales As Double()
        Public Property Standardization As ClusterStandardizationMode
    End Class

    ''' <summary>
    ''' Stores group-level summaries for a fitted discriminant-analysis model.
    ''' </summary>
    Public Class DiscriminantGroupStatistics
        Public Property GroupLabel As String
        Public Property Count As Integer
        Public Property PriorProbability As Double
        Public Property MeanOriginal As Double()
        Public Property MeanWorking As Double()
        Public Property CovarianceWorking As Double(,)
        Public Property InverseCovarianceWorking As Double(,)
        Public Property LogDeterminantWorking As Double
        Public Property RegularizationUsed As Double
    End Class

    ''' <summary>
    ''' Stores an observed-versus-predicted classification table and related diagnostics.
    ''' </summary>
    Public Class DiscriminantConfusionMatrix
        Public Property ClassLabels As String()
        Public Property Counts As Double(,)
        Public Property RowTotals As Double()
        Public Property ColumnTotals As Double()
        Public Property OverallAccuracy As Double
        Public Property OverallAccuracyPct As Double
        Public Property RecallPct As Double()
        Public Property PrecisionPct As Double()

        Public Function ToObjectTable() As Object(,)
            If ClassLabels Is Nothing OrElse Counts Is Nothing Then Return Nothing

            Dim g As Integer = ClassLabels.Length
            Dim out(g + 2, g + 3) As Object
            out(0, 0) = "Observed"
            For j As Integer = 0 To g - 1
                out(0, j + 1) = ClassLabels(j)
            Next
            out(0, g + 1) = "Row Total"
            out(0, g + 2) = "Recall %"
            out(0, g + 3) = String.Empty

            For i As Integer = 0 To g - 1
                out(i + 1, 0) = ClassLabels(i)
                For j As Integer = 0 To g - 1
                    out(i + 1, j + 1) = Counts(i, j)
                Next
                out(i + 1, g + 1) = RowTotals(i)
                out(i + 1, g + 2) = RecallPct(i)
                out(i + 1, g + 3) = String.Empty
            Next

            out(g + 1, 0) = "Column Total"
            For j As Integer = 0 To g - 1
                out(g + 1, j + 1) = ColumnTotals(j)
            Next
            out(g + 1, g + 1) = RowTotals.Sum()
            out(g + 1, g + 2) = String.Empty
            out(g + 1, g + 3) = String.Empty

            out(g + 2, 0) = "Precision %"
            For j As Integer = 0 To g - 1
                out(g + 2, j + 1) = PrecisionPct(j)
            Next
            out(g + 2, g + 1) = String.Empty
            out(g + 2, g + 2) = "Overall %"
            out(g + 2, g + 3) = OverallAccuracyPct

            Return out
        End Function
    End Class

    ''' <summary>
    ''' Stores row-level classification results for either the training data or a validation split.
    ''' </summary>
    Public Class DiscriminantPredictionResult
        Public Property ValidationMode As DiscriminantValidationMode = DiscriminantValidationMode.None
        Public Property RowIndices As Integer()
        Public Property RowLabels As String()
        Public Property ActualGroupLabels As String()
        Public Property PredictedGroupLabels As String()
        Public Property AssignedPosteriorProbability As Double()
        Public Property PosteriorProbabilities As Double(,)
        Public Property RawScores As Double(,)
        Public Property SquaredDistances As Double(,)
        Public Property CorrectClassification As Boolean()
        Public Property FoldAssignments As Integer()
        Public Property Confusion As DiscriminantConfusionMatrix

        Public Function ToCasewiseTable(classLabels() As String,
                                        Optional maxRows As Integer = -1) As Object(,)
            Return ToCasewiseTablePortable(classLabels, CancellationToken.None, maxRows)
        End Function

        Friend Function ToCasewiseTablePortable(classLabels() As String, cancellation As CancellationToken,
                                                Optional maxRows As Integer = -1) As Object(,)
            cancellation.ThrowIfCancellationRequested()
            If PredictedGroupLabels Is Nothing Then Return Nothing

            Dim n As Integer = PredictedGroupLabels.Length
            If maxRows > 0 Then n = Math.Min(n, maxRows)

            Dim g As Integer = If(classLabels Is Nothing, 0, classLabels.Length)
            Dim out(n, 4 + g + g) As Object
            out(0, 0) = "Row"
            out(0, 1) = "Label"
            out(0, 2) = "Actual"
            out(0, 3) = "Predicted"
            out(0, 4) = "Assigned Posterior"
            For j As Integer = 0 To g - 1
                out(0, 5 + j) = $"Posterior[{classLabels(j)}]"
            Next
            For j As Integer = 0 To g - 1
                out(0, 5 + g + j) = $"Distance2[{classLabels(j)}]"
            Next

            For i As Integer = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                out(i + 1, 0) = If(RowIndices Is Nothing, i + 1, RowIndices(i))
                out(i + 1, 1) = If(RowLabels Is Nothing, String.Empty, RowLabels(i))
                out(i + 1, 2) = If(ActualGroupLabels Is Nothing, String.Empty, ActualGroupLabels(i))
                out(i + 1, 3) = PredictedGroupLabels(i)
                out(i + 1, 4) = If(AssignedPosteriorProbability Is Nothing, Double.NaN, AssignedPosteriorProbability(i))
                For j As Integer = 0 To g - 1
                    If PosteriorProbabilities IsNot Nothing Then out(i + 1, 5 + j) = PosteriorProbabilities(i, j)
                    If SquaredDistances IsNot Nothing Then out(i + 1, 5 + g + j) = SquaredDistances(i, j)
                Next
            Next

            Return out
        End Function
    End Class

    ''' <summary>
    ''' Fits classical linear and quadratic discriminant-analysis models, performs casewise classification,
    ''' and optionally runs common validation strategies such as leave-one-out, k-fold, and holdout validation.
    ''' </summary>
    Public Class DiscriminantAnalysis

        Private pRawData(,) As Double
        Private pRawGroupLabels() As Object
        Private pRowLabels() As String
        Private pVarNames() As String

        Private pMethod As DiscriminantAnalysisMethod = DiscriminantAnalysisMethod.Linear
        Private pStandardization As ClusterStandardizationMode = ClusterStandardizationMode.None
        Private pMissingPolicy As ClusterMissingValuePolicy = ClusterMissingValuePolicy.ErrorOnMissing
        Private pPriorMode As DiscriminantPriorMode = DiscriminantPriorMode.ProportionalToGroupSizes
        Private pUserPriorLabels() As String
        Private pUserPriorValues() As Double
        Private pValidationMode As DiscriminantValidationMode = DiscriminantValidationMode.None
        Private pValidationFolds As Integer = 5
        Private pHoldoutFraction As Double = 0.3
        Private pValidationStratified As Boolean = True
        Private pRandomSeed As Integer = Integer.MinValue
        Private pCovarianceRegularization As Double = 0.00000001

        Private pPrepared As DiscriminantPreparedData
        Private pGroupStats As List(Of DiscriminantGroupStatistics)
        Private pGroupLabels() As String
        Private pOverallMeanWorking() As Double
        Private pPooledCovarianceWorking(,) As Double
        Private pPooledCholesky(,) As Double
        Private pGroupCholesky As List(Of Double(,))
        Private pPooledRegularization As Double
        Private pLinearCoefficientsWorking(,) As Double
        Private pLinearConstantsWorking() As Double
        Private pLinearCoefficientsOriginal(,) As Double
        Private pLinearConstantsOriginal() As Double
        Private pCanonicalEigenvalues() As Double
        Private pCanonicalCorrelations() As Double
        Private pCanonicalProportions() As Double
        Private pCanonicalWilksLambda() As Double
        Private pCanonicalCoefficients(,) As Double
        Private pCanonicalScores(,) As Double
        Private pCanonicalGroupCentroids(,) As Double
        Private pTrainingClassification As DiscriminantPredictionResult
        Private pValidationClassification As DiscriminantPredictionResult
        Private pRandomSeedUsed As Integer?
        Private pValidationMaximumRidge As Double?
        Friend Property UseClassOrdinalsInDiagnostics As Boolean

        Private Function DiagnosticGroup(label As String) As String
            If Not UseClassOrdinalsInDiagnostics Then Return "'" & label & "'"
            Dim ordinal = Array.IndexOf(pGroupLabels, label) + 1
            Return ordinal.ToString(CultureInfo.InvariantCulture)
        End Function

        Public Sub dataInputs(arData(,) As Double,
                              groupLabels() As Object,
                              Optional arRowLabels() As String = Nothing,
                              Optional arVarNames() As String = Nothing)
            pRawData = arData
            pRawGroupLabels = groupLabels
            pRowLabels = arRowLabels
            pVarNames = arVarNames
        End Sub

        Public Sub settingsInputs(Optional method As DiscriminantAnalysisMethod = DiscriminantAnalysisMethod.Linear,
                                  Optional standardization As ClusterStandardizationMode = ClusterStandardizationMode.None,
                                  Optional missingPolicy As ClusterMissingValuePolicy = ClusterMissingValuePolicy.ErrorOnMissing,
                                  Optional priorMode As DiscriminantPriorMode = DiscriminantPriorMode.ProportionalToGroupSizes,
                                  Optional covarianceRegularization As Double = 0.00000001)
            pMethod = method
            pStandardization = standardization
            pMissingPolicy = missingPolicy
            pPriorMode = priorMode
            pCovarianceRegularization = Math.Max(0.0, covarianceRegularization)
        End Sub

        Public Sub priorInputs(categoryLabels() As Object, priorProbabilities() As Double)
            If categoryLabels Is Nothing OrElse priorProbabilities Is Nothing Then
                CoreServices.Errors.LogAndThrow(New ArgumentNullException("User priors require both category labels And probabilities."))
            End If
            If categoryLabels.Length <> priorProbabilities.Length Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("The user-prior label And probability arrays must have the same length."))
            End If
            ReDim pUserPriorLabels(categoryLabels.Length - 1)
            ReDim pUserPriorValues(priorProbabilities.Length - 1)
            For i As Integer = 0 To categoryLabels.Length - 1
                pUserPriorLabels(i) = NormalizeGroupLabel(categoryLabels(i))
                pUserPriorValues(i) = priorProbabilities(i)
            Next
            pPriorMode = DiscriminantPriorMode.UserSpecified
        End Sub

        Public Sub validationInputs(Optional mode As DiscriminantValidationMode = DiscriminantValidationMode.None,
                                    Optional numberOfFolds As Integer = 5,
                                    Optional holdoutFraction As Double = 0.3,
                                    Optional randomSeed As Integer = Integer.MinValue,
                                    Optional stratified As Boolean = True)
            pValidationMode = mode
            pValidationFolds = Math.Max(2, numberOfFolds)
            pHoldoutFraction = holdoutFraction
            pRandomSeed = randomSeed
            pValidationStratified = stratified
        End Sub

        Public ReadOnly Property PreparedData As DiscriminantPreparedData
            Get
                Return pPrepared
            End Get
        End Property

        Public ReadOnly Property GroupStatistics As List(Of DiscriminantGroupStatistics)
            Get
                Return pGroupStats
            End Get
        End Property

        Public ReadOnly Property GroupLabels As String()
            Get
                Return pGroupLabels
            End Get
        End Property

        Public ReadOnly Property TrainingClassification As DiscriminantPredictionResult
            Get
                Return pTrainingClassification
            End Get
        End Property

        Public ReadOnly Property ValidationClassification As DiscriminantPredictionResult
            Get
                Return pValidationClassification
            End Get
        End Property

        Public ReadOnly Property CanonicalEigenvalues As Double()
            Get
                Return pCanonicalEigenvalues
            End Get
        End Property

        Friend ReadOnly Property CanonicalScores As Double(,)
            Get
                Return pCanonicalScores
            End Get
        End Property

        Friend ReadOnly Property EffectiveValidationSeed As Integer?
            Get
                Return pRandomSeedUsed
            End Get
        End Property

        Friend ReadOnly Property PooledRegularizationUsed As Double?
            Get
                Return If(pPooledCovarianceWorking Is Nothing, Nothing, CType(pPooledRegularization, Double?))
            End Get
        End Property

        Friend ReadOnly Property ValidationMaximumRegularizationUsed As Double?
            Get
                Return pValidationMaximumRidge
            End Get
        End Property

        Public Sub Fit()
            FitPortable(CancellationToken.None)
        End Sub

        Friend Sub FitPortable(cancellation As CancellationToken)
            FitCore(cancellation, buildTrainingResults:=True)
        End Sub

        Private Sub FitCore(cancellation As CancellationToken, buildTrainingResults As Boolean)
            ClearFittedResults()
            Try
                cancellation.ThrowIfCancellationRequested()
                ValidateInputs()
                pPrepared = PrepareData(pRawData, pRawGroupLabels, pRowLabels, pVarNames, pStandardization, pMissingPolicy, cancellation)
                FitFromPreparedData(pPrepared, buildTrainingResults, cancellation)
                If buildTrainingResults Then
                    pTrainingClassification = PredictInternal(pPrepared.ActiveOriginalData, pPrepared.ActiveRowLabels,
                                                              pPrepared.ActiveOriginalIndices, pPrepared.ActiveGroupLabels,
                                                              DiscriminantValidationMode.None, Nothing, cancellation)
                    pValidationClassification = RunValidation(cancellation)
                End If
                cancellation.ThrowIfCancellationRequested()
            Catch
                ClearFittedResults()
                Throw
            End Try
        End Sub

        Private Sub ClearFittedResults()
            pPrepared = Nothing
            pGroupStats = Nothing
            pGroupLabels = Nothing
            pPooledCovarianceWorking = Nothing
            pPooledCholesky = Nothing
            pGroupCholesky = Nothing
            pLinearCoefficientsWorking = Nothing
            pLinearConstantsWorking = Nothing
            pLinearCoefficientsOriginal = Nothing
            pLinearConstantsOriginal = Nothing
            pCanonicalEigenvalues = Nothing
            pCanonicalCorrelations = Nothing
            pCanonicalProportions = Nothing
            pCanonicalWilksLambda = Nothing
            pCanonicalCoefficients = Nothing
            pCanonicalScores = Nothing
            pCanonicalGroupCentroids = Nothing
            pTrainingClassification = Nothing
            pValidationClassification = Nothing
            pRandomSeedUsed = Nothing
            pValidationMaximumRidge = Nothing
        End Sub

        Public Function Predict(newData(,) As Double,
                                Optional rowLabels() As String = Nothing) As String()
            Dim details = PredictDetailed(newData, rowLabels)
            Return details.PredictedGroupLabels
        End Function

        Public Function PredictDetailed(newData(,) As Double,
                                        Optional rowLabels() As String = Nothing,
                                        Optional actualGroupLabels As Object() = Nothing) As DiscriminantPredictionResult
            MultivariateInputHelpers.ValidateRectangularData(newData, nullParamName:=NameOf(newData),
                                                             rankMessage:="The data matrix must be two-dimensional.",
                                                             emptyMessage:="The data matrix must contain at least one row And one column.")

            If pPrepared Is Nothing OrElse pGroupStats Is Nothing Then
                CoreServices.Errors.LogAndThrow(New InvalidOperationException("Model Is Not fitted."))
            End If

            Dim actualLabels() As String = Nothing
            If actualGroupLabels IsNot Nothing Then
                ReDim actualLabels(actualGroupLabels.Length - 1)
                For i As Integer = 0 To actualGroupLabels.Length - 1
                    actualLabels(i) = NormalizeGroupLabel(actualGroupLabels(i))
                Next
            End If

            Return PredictInternal(newData,
                                   MultivariateInputHelpers.NormalizeRowLabels(rowLabels, newData.GetUpperBound(0) + 1, defaultPrefix:="Row", allowDefaultOnLengthMismatch:=True),
                                   Enumerable.Range(1, newData.GetUpperBound(0) + 1).ToArray(),
                                   actualLabels,
                                   DiscriminantValidationMode.None,
                                   Nothing)
        End Function

        Public Function wrapResults() As List(Of ResultTable)
            Return WrapResultsPortable(CancellationToken.None)
        End Function

        Friend Function WrapResultsPortable(cancellation As CancellationToken) As List(Of ResultTable)
            cancellation.ThrowIfCancellationRequested()
            If pPrepared Is Nothing OrElse pGroupStats Is Nothing Then
                CoreServices.Errors.LogAndThrow(New InvalidOperationException("Model Is Not fitted."))
            End If

            Dim out As New List(Of ResultTable)
            Dim t As ResultTable

            t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Discriminant Analysis Settings", BuildSettingsTable())
            If pMethod = DiscriminantAnalysisMethod.Linear Then
                t.AddFootnote("Linear discriminant analysis uses a common pooled within-group covariance matrix.")
            Else
                t.AddFootnote("Quadratic discriminant analysis uses a separate covariance matrix for each group.")
            End If
            out.Add(t)

            t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Group Summary", BuildGroupSummaryTable())
            out.Add(t)

            t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Group Means (Original Scale)", BuildGroupMeansTable(False))
            out.Add(t)

            If pPrepared.Standardization <> ClusterStandardizationMode.None Then
                t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Group Means (Working Analysis Scale)", BuildGroupMeansTable(True))
                out.Add(t)

                t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Preprocessing Constants", BuildPreprocessingTable())
                out.Add(t)
            End If

            If pMethod = DiscriminantAnalysisMethod.Linear Then
                t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Pooled Covariance Matrix (Working Scale)", BuildCovarianceTable(pPooledCovarianceWorking))
                out.Add(t)

                t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Linear Classification Functions (Original Input Scale)", BuildLinearFunctionTable())
                t.AddFootnote("Expanded scores use Constant[g] + sum_j Coef[j,g] * x_j. Use model predictions for decisions when expanded scores round together.")
                out.Add(t)

                If pCanonicalEigenvalues IsNot Nothing AndAlso pCanonicalEigenvalues.Length > 0 Then
                    t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Canonical Discriminant Functions Summary", BuildCanonicalSummaryTable())
                    out.Add(t)

                    t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Canonical Coefficients (Working Scale)", BuildCanonicalCoefficientTable())
                    out.Add(t)

                    t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Group Centroids in Canonical Space", BuildCanonicalCentroidTable())
                    out.Add(t)
                End If
            Else
                For Each gs In pGroupStats
                    cancellation.ThrowIfCancellationRequested()
                    t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix($"Within-Group Covariance Matrix [{gs.GroupLabel}] (Working Scale)", BuildCovarianceTable(gs.CovarianceWorking))
                    out.Add(t)
                Next
            End If

            t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Training Classification Matrix (Resubstitution)", pTrainingClassification.Confusion.ToObjectTable())
            out.Add(t)

            t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Training Casewise Classification", pTrainingClassification.ToCasewiseTablePortable(pGroupLabels, cancellation))
            out.Add(t)

            If pValidationClassification IsNot Nothing Then
                Dim validationTitle As String = "Validation Classification Matrix"
                Select Case pValidationClassification.ValidationMode
                    Case DiscriminantValidationMode.LeaveOneOut
                        validationTitle = "Validation Classification Matrix (Leave-One-Out)"
                    Case DiscriminantValidationMode.KFold
                        validationTitle = $"Validation Classification Matrix ({pValidationFolds}-Fold)"
                    Case DiscriminantValidationMode.Holdout
                        validationTitle = "Validation Classification Matrix (Holdout)"
                End Select

                t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix(validationTitle, pValidationClassification.Confusion.ToObjectTable())
                out.Add(t)

                t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Validation Casewise Classification", pValidationClassification.ToCasewiseTablePortable(pGroupLabels, cancellation))
                out.Add(t)
            End If

            Dim removedTable = BuildRemovedRowsTable(cancellation)
            If removedTable IsNot Nothing Then
                t = ClusterAnalysisHelpers.BuildResultTableFromObjectMatrix("Rows Removed by Missing-Value Policy", removedTable)
                out.Add(t)
            End If

            cancellation.ThrowIfCancellationRequested()
            Return out
        End Function

        Private Sub ValidateInputs()
            If pRawData Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException("Input predictor data were Not supplied."))
            If pRawGroupLabels Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException("The grouping variable was Not supplied."))
            MultivariateInputHelpers.ValidateRectangularData(pRawData, nullParamName:=NameOf(pRawData), rankMessage:="The data matrix must be two-dimensional.", emptyMessage:="The data matrix must contain at least one row And one column.")
            Dim n As Integer = pRawData.GetUpperBound(0) + 1
            If pRawGroupLabels.Length <> n Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("The grouping variable length must match the number of data rows."))
            End If
            RequireFinite(pCovarianceRegularization)
        End Sub

        Private Sub FitFromPreparedData(prepared As DiscriminantPreparedData, buildTrainingResults As Boolean, cancellation As CancellationToken)
            Dim working As Double(,) = prepared.WorkingData
            Dim original As Double(,) = prepared.ActiveOriginalData
            Dim n As Integer = working.GetUpperBound(0) + 1
            Dim p As Integer = working.GetUpperBound(1) + 1

            Dim groupIndexByLabel As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
            Dim labels As New List(Of String)
            Dim groupRows As New List(Of List(Of Integer))
            For i As Integer = 0 To prepared.ActiveGroupLabels.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim lbl As String = prepared.ActiveGroupLabels(i)
                If Not groupIndexByLabel.ContainsKey(lbl) Then
                    groupIndexByLabel(lbl) = labels.Count
                    labels.Add(lbl)
                    groupRows.Add(New List(Of Integer))
                End If
                groupRows(groupIndexByLabel(lbl)).Add(i)
            Next

            pGroupLabels = labels.ToArray()
            Dim g As Integer = pGroupLabels.Length
            If g < 2 Then CoreServices.Errors.LogAndThrow(New ArgumentException("Discriminant analysis requires at least two groups."))
            If n <= g Then CoreServices.Errors.LogAndThrow(New ArgumentException("The number of complete observations must exceed the number of groups."))

            pGroupStats = New List(Of DiscriminantGroupStatistics)
            If pMethod = DiscriminantAnalysisMethod.Quadratic Then pGroupCholesky = New List(Of Double(,))
            If buildTrainingResults AndAlso pMethod = DiscriminantAnalysisMethod.Linear Then
                pOverallMeanWorking = ColumnMeans(working, cancellation)
            End If

            Dim counts(g - 1) As Integer
            For i As Integer = 0 To g - 1
                counts(i) = groupRows(i).Count
                If counts(i) < 2 Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException($"Group {DiagnosticGroup(pGroupLabels(i))} must contain at least two complete observations."))
                End If
            Next

            Dim priors() As Double = ResolvePriors(pGroupLabels, counts)
            Dim pooledNumerator(p - 1, p - 1) As Double
            Dim pooledDf As Double = 0.0

            For groupIdx As Integer = 0 To g - 1
                cancellation.ThrowIfCancellationRequested()
                Dim rowIds = groupRows(groupIdx).ToArray()
                Dim groupWorking = ExtractRows(working, rowIds, cancellation)
                Dim cov As Double(,) = MatrixStatisticsCore.SampleCovariance(groupWorking)
                RequireFinite(cov)
                Dim meanWorking() As Double = ColumnMeans(groupWorking, cancellation)

                Dim gs As New DiscriminantGroupStatistics
                gs.GroupLabel = pGroupLabels(groupIdx)
                gs.Count = counts(groupIdx)
                gs.PriorProbability = priors(groupIdx)
                gs.MeanWorking = meanWorking
                If buildTrainingResults Then gs.MeanOriginal = ColumnMeans(ExtractRows(original, rowIds, cancellation), cancellation)
                If buildTrainingResults OrElse pMethod = DiscriminantAnalysisMethod.Quadratic Then
                    Dim regularized = RegularizeSymmetricMatrix(cov, pCovarianceRegularization, cancellation)
                    gs.CovarianceWorking = regularized.Matrix
                    If buildTrainingResults Then
                        gs.InverseCovarianceWorking = MatrixFactorizationCore.CholeskyInverse(regularized.Lower)
                        RequireFinite(gs.InverseCovarianceWorking)
                    End If
                    gs.LogDeterminantWorking = regularized.LogDeterminant
                    gs.RegularizationUsed = regularized.RidgeUsed
                    If pMethod = DiscriminantAnalysisMethod.Quadratic Then pGroupCholesky.Add(regularized.Lower)
                End If
                pGroupStats.Add(gs)

                If pMethod = DiscriminantAnalysisMethod.Linear Then
                    AddScaledMatrixInPlace(pooledNumerator, cov, counts(groupIdx) - 1)
                    pooledDf += counts(groupIdx) - 1
                End If
            Next

            If pMethod = DiscriminantAnalysisMethod.Linear Then
                If pooledDf <= 0 Then CoreServices.Errors.LogAndThrow(New ArgumentException("The pooled within-group degrees of freedom must be positive for linear discriminant analysis."))
                pPooledCovarianceWorking = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(pooledNumerator, 1.0 / pooledDf)
                Dim pooledPrepared = RegularizeSymmetricMatrix(pPooledCovarianceWorking, pCovarianceRegularization, cancellation)
                pPooledCovarianceWorking = pooledPrepared.Matrix
                pPooledCholesky = pooledPrepared.Lower
                pPooledRegularization = pooledPrepared.RidgeUsed
                ComputeLinearFunctions(prepared, buildTrainingResults, cancellation)
                If buildTrainingResults Then ComputeCanonicalFunctions(prepared, pooledPrepared.Spectrum, pooledDf, groupRows, cancellation)
            End If
        End Sub

        Private Sub ComputeLinearFunctions(prepared As DiscriminantPreparedData, buildOriginalFunctions As Boolean,
                                           cancellation As CancellationToken)
            Dim p As Integer = prepared.WorkingData.GetUpperBound(1) + 1
            Dim g As Integer = pGroupStats.Count
            ReDim pLinearCoefficientsWorking(p - 1, g - 1)
            ReDim pLinearConstantsWorking(g - 1)
            If buildOriginalFunctions Then
                ReDim pLinearCoefficientsOriginal(p - 1, g - 1)
                ReDim pLinearConstantsOriginal(g - 1)
            End If

            For groupIdx As Integer = 0 To g - 1
                cancellation.ThrowIfCancellationRequested()
                Dim mu() As Double = pGroupStats(groupIdx).MeanWorking
                Dim coeffWorking() As Double = MatrixFactorizationCore.CholeskySolve(pPooledCholesky, mu)
                Dim constantWorking As Double = -0.5 * MatrixArithmeticCore.DotProduct(mu, coeffWorking) + Math.Log(pGroupStats(groupIdx).PriorProbability)
                RequireFinite(constantWorking)
                pLinearConstantsWorking(groupIdx) = constantWorking

                Dim adjustment As Double = 0.0
                For j As Integer = 0 To p - 1
                    RequireFinite(coeffWorking(j))
                    pLinearCoefficientsWorking(j, groupIdx) = coeffWorking(j)
                    If buildOriginalFunctions Then
                        Dim originalCoefficient = coeffWorking(j) / prepared.ColumnScales(j)
                        RequireFinite(originalCoefficient)
                        pLinearCoefficientsOriginal(j, groupIdx) = originalCoefficient
                        adjustment += originalCoefficient * prepared.ColumnLocations(j)
                    End If
                Next
                If buildOriginalFunctions Then
                    pLinearConstantsOriginal(groupIdx) = constantWorking - adjustment
                    RequireFinite(pLinearConstantsOriginal(groupIdx))
                End If
            Next
        End Sub

        Private Sub ComputeCanonicalFunctions(prepared As DiscriminantPreparedData, pooledSpectrum As Tuple(Of Double(), Double(,)),
                                              withinDegreesOfFreedom As Double, groupRows As List(Of List(Of Integer)),
                                              cancellation As CancellationToken)
            Dim p As Integer = prepared.WorkingData.GetUpperBound(1) + 1
            Dim g As Integer = pGroupStats.Count
            Dim n As Integer = prepared.WorkingData.GetUpperBound(0) + 1
            Dim nRoots As Integer = Math.Min(p, g - 1)
            Dim between(p - 1, p - 1) As Double
            ' Match H/(n-G) to the fitted pooled covariance. Its qualified
            ' spectrum includes any effective ridge, so the within scatter is
            ' E + (n-G) * effective ridge * I for a regularized fit.
            For Each gs In pGroupStats
                cancellation.ThrowIfCancellationRequested()
                Dim delta() As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(gs.MeanWorking, pOverallMeanWorking)
                Dim outer = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.OuterProduct(delta, delta)
                AddScaledMatrixInPlace(between, outer, gs.Count / withinDegreesOfFreedom)
            Next

            Dim invSqrtW(p - 1, p - 1) As Double
            For k As Integer = 0 To p - 1
                cancellation.ThrowIfCancellationRequested()
                Dim w As Double = 1.0 / Math.Sqrt(pooledSpectrum.Item1(k))
                For i As Integer = 0 To p - 1
                    For j As Integer = 0 To p - 1
                        invSqrtW(i, j) += pooledSpectrum.Item2(i, k) * w * pooledSpectrum.Item2(j, k)
                    Next
                Next
            Next

            Dim tmp = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(invSqrtW, between)
            Dim a = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(tmp, invSqrtW)
            a = Symmetrize(a)

            Dim resolution As Double
            Dim sortedA = ResolveSpectrum(a, cancellation, resolution)
            If sortedA.Item1.Last() < -Math.Max(1.0E-10, resolution) Then
                Throw New DiscriminantNumericalException("The canonical between-group spectrum could not be resolved.")
            End If

            Dim positiveRoots As New List(Of Integer)
            For i As Integer = 0 To sortedA.Item1.Length - 1
                If sortedA.Item1(i) > Math.Max(1.0E-10, resolution) Then positiveRoots.Add(i)
                If positiveRoots.Count = nRoots Then Exit For
            Next

            If positiveRoots.Count = 0 Then Return

            nRoots = positiveRoots.Count
            ReDim pCanonicalEigenvalues(nRoots - 1)
            ReDim pCanonicalCorrelations(nRoots - 1)
            ReDim pCanonicalProportions(nRoots - 1)
            ReDim pCanonicalWilksLambda(nRoots - 1)
            ReDim pCanonicalCoefficients(p - 1, nRoots - 1)

            Dim largestRoot As Double = sortedA.Item1(0)
            Dim totalRelativeEigenvalue As Double = 0.0
            For root As Integer = 0 To nRoots - 1
                pCanonicalEigenvalues(root) = sortedA.Item1(positiveRoots(root))
                totalRelativeEigenvalue += pCanonicalEigenvalues(root) / largestRoot
            Next

            For root As Integer = 0 To nRoots - 1
                cancellation.ThrowIfCancellationRequested()
                Dim idx As Integer = positiveRoots(root)
                Dim v(p - 1, 0) As Double
                For i As Integer = 0 To p - 1
                    v(i, 0) = sortedA.Item2(i, idx)
                Next
                Dim coeff = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(invSqrtW, v)
                For i As Integer = 0 To p - 1
                    pCanonicalCoefficients(i, root) = coeff(i, 0)
                Next
                pCanonicalCorrelations(root) = Math.Sqrt(pCanonicalEigenvalues(root) / (1.0 + pCanonicalEigenvalues(root)))
                pCanonicalProportions(root) = (pCanonicalEigenvalues(root) / largestRoot) / totalRelativeEigenvalue
            Next

            For root As Integer = 0 To nRoots - 1
                Dim wilks As Double = 1.0
                For j As Integer = root To nRoots - 1
                    wilks *= 1.0 / (1.0 + pCanonicalEigenvalues(j))
                Next
                pCanonicalWilksLambda(root) = wilks
            Next

            ReDim pCanonicalScores(n - 1, nRoots - 1)
            For i As Integer = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                For root As Integer = 0 To nRoots - 1
                    For j As Integer = 0 To p - 1
                        pCanonicalScores(i, root) += prepared.WorkingData(i, j) * pCanonicalCoefficients(j, root)
                    Next
                    RequireFinite(pCanonicalScores(i, root))
                Next
            Next
            ReDim pCanonicalGroupCentroids(g - 1, nRoots - 1)
            For groupIdx As Integer = 0 To g - 1
                cancellation.ThrowIfCancellationRequested()
                Dim rows = groupRows(groupIdx)
                For root As Integer = 0 To nRoots - 1
                    Dim s As Double = 0.0
                    For Each r In rows
                        s += pCanonicalScores(r, root)
                    Next
                    pCanonicalGroupCentroids(groupIdx, root) = s / Math.Max(rows.Count, 1)
                    RequireFinite(pCanonicalGroupCentroids(groupIdx, root))
                Next
            Next

            For root As Integer = 0 To nRoots - 1
                Dim bestValue As Double = 0.0
                Dim bestGroup As Integer = 0
                For groupIdx As Integer = 0 To g - 1
                    If Math.Abs(pCanonicalGroupCentroids(groupIdx, root)) > Math.Abs(bestValue) Then
                        bestValue = pCanonicalGroupCentroids(groupIdx, root)
                        bestGroup = groupIdx
                    End If
                Next
                If pCanonicalGroupCentroids(bestGroup, root) < 0.0 Then
                    For i As Integer = 0 To p - 1
                        pCanonicalCoefficients(i, root) *= -1.0
                    Next
                    For i As Integer = 0 To pCanonicalScores.GetUpperBound(0)
                        pCanonicalScores(i, root) *= -1.0
                    Next
                    For groupIdx As Integer = 0 To g - 1
                        pCanonicalGroupCentroids(groupIdx, root) *= -1.0
                    Next
                End If
            Next
        End Sub

        Private Function PredictInternal(newData(,) As Double,
                                         rowLabels() As String,
                                         rowIndices() As Integer,
                                         actualLabels() As String,
                                         validationMode As DiscriminantValidationMode,
                                         foldAssignments() As Integer,
                                         Optional cancellation As CancellationToken = Nothing,
                                         Optional reportingClasses() As String = Nothing,
                                         Optional buildConfusionMatrix As Boolean = True) As DiscriminantPredictionResult
            MultivariateInputHelpers.ValidateRectangularData(newData, nullParamName:=NameOf(newData), rankMessage:="The data matrix must be two-dimensional.", emptyMessage:="The data matrix must contain at least one row and one column.")
            Dim n As Integer = newData.GetUpperBound(0) + 1
            Dim p As Integer = newData.GetUpperBound(1) + 1
            If p <> pPrepared.ActiveOriginalData.GetUpperBound(1) + 1 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("The supplied prediction data do not have the expected number of variables."))
            End If
            If actualLabels IsNot Nothing AndAlso actualLabels.Length <> n Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("The actual-group label array must match the number of prediction rows."))
            End If

            Dim working As Double(,) = TransformExternalData(newData, pPrepared, cancellation)
            Dim g As Integer = pGroupStats.Count
            If reportingClasses Is Nothing Then reportingClasses = pGroupLabels
            Dim reportingColumns = MapReportedClassColumns(reportingClasses)
            Dim predicted(n - 1) As String
            Dim assignedPosterior(n - 1) As Double
            Dim scores(n - 1, g - 1) As Double
            Dim distances(n - 1, g - 1) As Double
            Dim posterior(n - 1, g - 1) As Double
            Dim correct() As Boolean = Nothing
            If actualLabels IsNot Nothing Then ReDim correct(n - 1)
            Dim delta(p - 1) As Double
            Dim forward(p - 1) As Double
            Dim linearLogits As Double() = Nothing
            ' Cache mean-difference solves for a single reference in this call.
            Dim cachedReference As Integer = -1
            Dim directions As Double()() = Nothing
            If pMethod = DiscriminantAnalysisMethod.Linear Then
                ReDim linearLogits(g - 1)
                ReDim directions(g - 1)
            End If
            Dim logPriors = pGroupStats.Select(Function(group) Math.Log(group.PriorProbability)).ToArray()

            For i As Integer = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                Dim x() As Double = GetMatrixRow(working, i)
                Dim raw(g - 1) As Double
                Dim d2(g - 1) As Double
                Dim referenceIndex As Integer = 0
                For groupIdx As Integer = 0 To g - 1
                    Dim gs = pGroupStats(groupIdx)
                    For j As Integer = 0 To p - 1
                        delta(j) = x(j) - gs.MeanWorking(j)
                    Next
                    If linearLogits IsNot Nothing Then
                        d2(groupIdx) = SquaredDistance(delta, pPooledCholesky, forward)
                        If d2(groupIdx) < d2(referenceIndex) Then referenceIndex = groupIdx
                        Dim linear As Double = 0.0
                        For j As Integer = 0 To p - 1
                            linear += x(j) * pLinearCoefficientsWorking(j, groupIdx)
                        Next
                        raw(groupIdx) = linear + pLinearConstantsWorking(groupIdx)
                    Else
                        d2(groupIdx) = SquaredDistance(delta, pGroupCholesky(groupIdx), forward)
                        raw(groupIdx) = -0.5 * gs.LogDeterminantWorking - 0.5 * d2(groupIdx) + logPriors(groupIdx)
                    End If
                    RequireFinite(raw(groupIdx))
                Next

                If linearLogits IsNot Nothing Then
                    ' Squared distances give a starting reference. Direct pair
                    ' contrasts can still distinguish classes when these round together.
                    For groupIdx As Integer = 0 To g - 1
                        cancellation.ThrowIfCancellationRequested()
                        If CenteredLinearContrast(x, groupIdx, referenceIndex, cachedReference, directions, delta) > 0.0 Then
                            referenceIndex = groupIdx
                        End If
                    Next
                    For groupIdx As Integer = 0 To g - 1
                        cancellation.ThrowIfCancellationRequested()
                        linearLogits(groupIdx) = logPriors(groupIdx) +
                            CenteredLinearContrast(x, groupIdx, referenceIndex, cachedReference, directions, delta)
                        RequireFinite(linearLogits(groupIdx))
                    Next
                End If
                Dim probs() As Double = Softmax(If(linearLogits, raw))
                ' Exact LDA ties are decided on the logits, in the fitted model's
                ' local order before scores are mapped to the parent columns.
                Dim bestIdx As Integer = ArgMax(If(linearLogits, probs))
                predicted(i) = pGroupLabels(bestIdx)
                assignedPosterior(i) = probs(bestIdx)
                If actualLabels IsNot Nothing Then correct(i) = String.Equals(actualLabels(i), predicted(i), StringComparison.Ordinal)
                For j As Integer = 0 To g - 1
                    Dim column = reportingColumns(j)
                    scores(i, column) = raw(j)
                    distances(i, column) = d2(j)
                    posterior(i, column) = probs(j)
                Next
            Next

            Dim result As New DiscriminantPredictionResult
            result.ValidationMode = validationMode
            result.RowLabels = rowLabels
            result.RowIndices = rowIndices
            result.ActualGroupLabels = actualLabels
            result.PredictedGroupLabels = predicted
            result.AssignedPosteriorProbability = assignedPosterior
            result.PosteriorProbabilities = posterior
            result.RawScores = scores
            result.SquaredDistances = distances
            result.CorrectClassification = correct
            result.FoldAssignments = foldAssignments
            If actualLabels IsNot Nothing AndAlso buildConfusionMatrix Then
                result.Confusion = BuildConfusion(actualLabels, predicted, reportingClasses, cancellation)
            End If
            Return result
        End Function

        Private Function CenteredLinearContrast(x() As Double, classIndex As Integer, referenceIndex As Integer,
                                                ByRef cachedReference As Integer, directions()() As Double,
                                                difference() As Double) As Double
            If classIndex = referenceIndex Then Return 0.0
            If cachedReference <> referenceIndex Then
                Array.Clear(directions, 0, directions.Length)
                cachedReference = referenceIndex
            End If
            Dim mean = pGroupStats(classIndex).MeanWorking
            Dim origin = pGroupStats(referenceIndex).MeanWorking
            Dim direction = directions(classIndex)
            If direction Is Nothing Then
                For j As Integer = 0 To x.Length - 1
                    difference(j) = mean(j) - origin(j)
                    RequireFinite(difference(j))
                Next
                direction = MatrixFactorizationCore.CholeskySolve(pPooledCholesky, difference)
                directions(classIndex) = direction
            End If
            Dim contrast As Double = 0.0
            For j As Integer = 0 To x.Length - 1
                contrast += ((x(j) - origin(j)) - 0.5 * (mean(j) - origin(j))) * direction(j)
            Next
            RequireFinite(contrast)
            Return contrast
        End Function

        Private Function MapReportedClassColumns(reportingClasses() As String) As Integer()
            Dim indices As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
            For j As Integer = 0 To reportingClasses.Length - 1
                If indices.ContainsKey(reportingClasses(j)) Then Throw New InvalidOperationException("The validation class mapping is ambiguous.")
                indices.Add(reportingClasses(j), j)
            Next
            If reportingClasses.Length <> pGroupLabels.Length Then Throw New InvalidOperationException("The validation class mapping is incomplete.")
            Dim mapped(pGroupLabels.Length - 1) As Integer
            For j As Integer = 0 To pGroupLabels.Length - 1
                If Not indices.TryGetValue(pGroupLabels(j), mapped(j)) Then Throw New InvalidOperationException("The validation class mapping is incomplete.")
            Next
            Return mapped
        End Function

        Private Shared Function SquaredDistance(delta() As Double, lower(,) As Double, forward() As Double) As Double
            ' ||L^-1 (x - mean)||² for covariance L Lᵀ. The same factor gives the
            ' inverse/linear solve and log determinant, without a cancelling quadratic form.
            Dim distance As Double = 0.0
            For i As Integer = 0 To delta.Length - 1
                Dim value = delta(i)
                For j As Integer = 0 To i - 1
                    value -= lower(i, j) * forward(j)
                Next
                forward(i) = value / lower(i, i)
                distance += forward(i) * forward(i)
            Next
            RequireFinite(distance)
            Return distance
        End Function

        Private Function RunValidation(cancellation As CancellationToken) As DiscriminantPredictionResult
            Select Case pValidationMode
                Case DiscriminantValidationMode.LeaveOneOut
                    Dim countsByGroup = CountByLabel(pPrepared.ActiveGroupLabels)
                    For Each lbl In pGroupLabels
                        If countsByGroup(lbl) < 3 Then
                            CoreServices.Errors.LogAndThrow(New ArgumentException($"Leave-one-out validation requires at least three complete observations in group {DiagnosticGroup(lbl)}."))
                        End If
                    Next
                    Dim n = pPrepared.ActiveGroupLabels.Length
                    Return RunCrossValidation(Enumerable.Range(1, n).ToArray(), n, cancellation)
                Case DiscriminantValidationMode.KFold
                    Dim folds = BuildFoldAssignments(pPrepared.ActiveGroupLabels, pValidationFolds, pValidationStratified, cancellation)
                    Return RunCrossValidation(folds, pValidationFolds, cancellation)
                Case DiscriminantValidationMode.Holdout
                    Return RunHoldoutValidation(cancellation)
                Case Else
                    Return Nothing
            End Select
        End Function

        Private Function RunCrossValidation(foldAssignments() As Integer, foldCount As Integer,
                                            cancellation As CancellationToken) As DiscriminantPredictionResult
            Dim n As Integer = pPrepared.ActiveOriginalData.GetUpperBound(0) + 1
            Dim actual = CType(pPrepared.ActiveGroupLabels.Clone(), String())
            Dim predicted(n - 1) As String
            Dim assignedPosterior(n - 1) As Double
            Dim g As Integer = pGroupLabels.Length
            Dim posterior(n - 1, g - 1) As Double
            Dim scores(n - 1, g - 1) As Double
            Dim distances(n - 1, g - 1) As Double

            For fold As Integer = 1 To foldCount
                cancellation.ThrowIfCancellationRequested()
                Dim foldi As Integer = fold
                Dim testRows = Enumerable.Range(0, n).Where(Function(i) foldAssignments(i) = foldi).ToArray()
                If testRows.Length = 0 Then Continue For
                Dim trainRows = Enumerable.Range(0, n).Where(Function(i) foldAssignments(i) <> foldi).ToArray()
                Dim pred = PredictSplit(trainRows, testRows, Nothing, cancellation)
                For localIdx As Integer = 0 To testRows.Length - 1
                    Dim rowIdx As Integer = testRows(localIdx)
                    predicted(rowIdx) = pred.PredictedGroupLabels(localIdx)
                    assignedPosterior(rowIdx) = pred.AssignedPosteriorProbability(localIdx)
                    For j As Integer = 0 To g - 1
                        posterior(rowIdx, j) = pred.PosteriorProbabilities(localIdx, j)
                        scores(rowIdx, j) = pred.RawScores(localIdx, j)
                        distances(rowIdx, j) = pred.SquaredDistances(localIdx, j)
                    Next
                Next
            Next

            Dim result As New DiscriminantPredictionResult
            result.ValidationMode = pValidationMode
            result.RowIndices = CType(pPrepared.ActiveOriginalIndices.Clone(), Integer())
            result.RowLabels = CType(pPrepared.ActiveRowLabels.Clone(), String())
            result.ActualGroupLabels = actual
            result.PredictedGroupLabels = predicted
            result.AssignedPosteriorProbability = assignedPosterior
            result.PosteriorProbabilities = posterior
            result.RawScores = scores
            result.SquaredDistances = distances
            result.FoldAssignments = foldAssignments
            ReDim result.CorrectClassification(n - 1)
            For i As Integer = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                result.CorrectClassification(i) = String.Equals(actual(i), predicted(i), StringComparison.Ordinal)
            Next
            result.Confusion = BuildConfusion(actual, predicted, pGroupLabels, cancellation)
            Return result
        End Function

        Private Function RunHoldoutValidation(cancellation As CancellationToken) As DiscriminantPredictionResult
            Dim n As Integer = pPrepared.ActiveOriginalData.GetUpperBound(0) + 1
            If pHoldoutFraction <= 0.0 OrElse pHoldoutFraction >= 1.0 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("Holdout validation requires a fraction strictly between 0 and 1."))
            End If

            Dim rng As Random = CreateRandomForValidation()
            Dim allGroups = CType(pPrepared.ActiveGroupLabels.Clone(), String())
            Dim testRows As New List(Of Integer)
            Dim trainRows As New List(Of Integer)

            If pValidationStratified Then
                For Each lbl In pGroupLabels
                    cancellation.ThrowIfCancellationRequested()
                    Dim rows = RowsForGroup(allGroups, lbl)
                    ShuffleInPlace(rows, rng, cancellation)
                    Dim nTest As Integer = Math.Max(1, Convert.ToInt32(Math.Round(rows.Count * pHoldoutFraction)))
                    nTest = Math.Min(nTest, rows.Count - 2)
                    If nTest <= 0 Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException($"Group {DiagnosticGroup(lbl)} does not have enough rows for the requested holdout validation."))
                    End If
                    testRows.AddRange(rows.Take(nTest))
                    trainRows.AddRange(rows.Skip(nTest))
                Next
            Else
                Dim all = Enumerable.Range(0, n).ToList()
                ShuffleInPlace(all, rng, cancellation)
                Dim nTest As Integer = Math.Max(1, Convert.ToInt32(Math.Round(n * pHoldoutFraction)))
                testRows.AddRange(all.Take(nTest))
                trainRows.AddRange(all.Skip(nTest))
            End If

            Dim trainArray = trainRows.OrderBy(Function(x) x).ToArray()
            Dim testArray = testRows.OrderBy(Function(x) x).ToArray()
            Dim trainCounts = CountByLabel(ExtractRows(allGroups, trainArray))
            For classIndex As Integer = 0 To pGroupLabels.Length - 1
                Dim lbl = pGroupLabels(classIndex)
                If Not trainCounts.ContainsKey(lbl) OrElse trainCounts(lbl) < 2 Then
                    Throw New DiscriminantTrainingSplitException($"The requested holdout split leaves fewer than two training observations in group {DiagnosticGroup(lbl)}.",
                                                                 pValidationMode, 1, classIndex + 1, pRandomSeedUsed)
                End If
            Next

            Return PredictSplit(trainArray, testArray, Enumerable.Repeat(1, testArray.Length).ToArray(), cancellation)
        End Function

        Private Function PredictSplit(trainRows() As Integer, testRows() As Integer, folds() As Integer,
                                      cancellation As CancellationToken) As DiscriminantPredictionResult
            Dim model As New DiscriminantAnalysis With {.UseClassOrdinalsInDiagnostics = UseClassOrdinalsInDiagnostics}
            model.dataInputs(ExtractRows(pPrepared.ActiveOriginalData, trainRows, cancellation),
                             ExtractObjects(pPrepared.ActiveGroupLabels, trainRows),
                             ExtractRows(pPrepared.ActiveRowLabels, trainRows),
                             CType(pPrepared.VariableNames.Clone(), String()))
            model.settingsInputs(pMethod, pStandardization, ClusterMissingValuePolicy.ErrorOnMissing, pPriorMode, pCovarianceRegularization)
            If pPriorMode = DiscriminantPriorMode.UserSpecified Then
                model.priorInputs(ConvertStringsToObjects(pUserPriorLabels), pUserPriorValues)
            End If
            model.validationInputs(DiscriminantValidationMode.None)
            model.FitCore(cancellation, buildTrainingResults:=False)
            Dim splitRidge As Double = If(pMethod = DiscriminantAnalysisMethod.Linear, model.pPooledRegularization,
                                          model.pGroupStats.Max(Function(group) group.RegularizationUsed))
            pValidationMaximumRidge = Math.Max(pValidationMaximumRidge.GetValueOrDefault(), splitRidge)
            Return model.PredictInternal(ExtractRows(pPrepared.ActiveOriginalData, testRows, cancellation),
                                         ExtractRows(pPrepared.ActiveRowLabels, testRows),
                                         ExtractRows(pPrepared.ActiveOriginalIndices, testRows),
                                         ExtractRows(pPrepared.ActiveGroupLabels, testRows),
                                         pValidationMode, folds, cancellation, pGroupLabels,
                                         buildConfusionMatrix:=folds IsNot Nothing)
        End Function

        Private Function BuildSettingsTable() As Object(,)
            Dim out(1, 12) As Object
            out(0, 0) = "Method"
            out(0, 1) = "Validation"
            out(0, 2) = "ValidationParameter"
            out(0, 3) = "StratifiedValidation"
            out(0, 4) = "Standardization"
            out(0, 5) = "MissingValuePolicy"
            out(0, 6) = "PriorMode"
            out(0, 7) = "ActiveObservations"
            out(0, 8) = "RemovedObservations"
            out(0, 9) = "Variables"
            out(0, 10) = "Groups"
            out(0, 11) = "CovarianceRegularization"
            out(0, 12) = "RandomSeed"

            out(1, 0) = pMethod.ToString()
            out(1, 1) = pValidationMode.ToString()
            Select Case pValidationMode
                Case DiscriminantValidationMode.KFold
                    out(1, 2) = pValidationFolds
                Case DiscriminantValidationMode.Holdout
                    out(1, 2) = pHoldoutFraction
                Case Else
                    out(1, 2) = String.Empty
            End Select
            out(1, 3) = If(pValidationMode = DiscriminantValidationMode.KFold OrElse pValidationMode = DiscriminantValidationMode.Holdout,
                           CType(pValidationStratified, Object), String.Empty)
            out(1, 4) = pPrepared.Standardization.ToString()
            out(1, 5) = pMissingPolicy.ToString()
            out(1, 6) = pPriorMode.ToString()
            out(1, 7) = pPrepared.ActiveGroupLabels.Length
            out(1, 8) = If(pPrepared.RemovedOriginalIndices Is Nothing, 0, pPrepared.RemovedOriginalIndices.Length)
            out(1, 9) = pPrepared.VariableNames.Length
            out(1, 10) = pGroupLabels.Length
            out(1, 11) = pCovarianceRegularization
            out(1, 12) = If(pRandomSeedUsed.HasValue, CType(pRandomSeedUsed.GetValueOrDefault(), Object), String.Empty)
            Return out
        End Function

        Private Function BuildGroupSummaryTable() As Object(,)
            Dim out(pGroupStats.Count, 5) As Object
            out(0, 0) = "Group"
            out(0, 1) = "Count"
            out(0, 2) = "Prior"
            out(0, 3) = "LogDet(Cov)"
            out(0, 4) = "RegularizationUsed"
            out(0, 5) = "PctOfActive"

            Dim n As Double = pPrepared.ActiveGroupLabels.Length
            For i As Integer = 0 To pGroupStats.Count - 1
                out(i + 1, 0) = pGroupStats(i).GroupLabel
                out(i + 1, 1) = pGroupStats(i).Count
                out(i + 1, 2) = pGroupStats(i).PriorProbability
                out(i + 1, 3) = pGroupStats(i).LogDeterminantWorking
                out(i + 1, 4) = pGroupStats(i).RegularizationUsed
                out(i + 1, 5) = 100.0 * pGroupStats(i).Count / Math.Max(n, 1.0)
            Next

            Return out
        End Function

        Private Function BuildGroupMeansTable(useWorkingScale As Boolean) As Object(,)
            Dim p As Integer = pPrepared.VariableNames.Length
            Dim out(pGroupStats.Count, p) As Object
            out(0, 0) = "Group"
            For j As Integer = 0 To p - 1
                out(0, j + 1) = pPrepared.VariableNames(j)
            Next
            For i As Integer = 0 To pGroupStats.Count - 1
                out(i + 1, 0) = pGroupStats(i).GroupLabel
                Dim means() As Double = If(useWorkingScale, pGroupStats(i).MeanWorking, pGroupStats(i).MeanOriginal)
                For j As Integer = 0 To p - 1
                    out(i + 1, j + 1) = means(j)
                Next
            Next
            Return out
        End Function

        Private Function BuildPreprocessingTable() As Object(,)
            Dim p As Integer = pPrepared.VariableNames.Length
            Dim out(p, 2) As Object
            out(0, 0) = "Variable"
            out(0, 1) = "Location"
            out(0, 2) = "Scale"
            For j As Integer = 0 To p - 1
                out(j + 1, 0) = pPrepared.VariableNames(j)
                out(j + 1, 1) = pPrepared.ColumnLocations(j)
                out(j + 1, 2) = pPrepared.ColumnScales(j)
            Next
            Return out
        End Function

        Private Function BuildCovarianceTable(cov(,) As Double) As Object(,)
            Dim p As Integer = cov.GetUpperBound(0) + 1
            Dim out(p, p) As Object
            out(0, 0) = "Variable"
            For j As Integer = 0 To p - 1
                out(0, j + 1) = pPrepared.VariableNames(j)
            Next
            For i As Integer = 0 To p - 1
                out(i + 1, 0) = pPrepared.VariableNames(i)
                For j As Integer = 0 To p - 1
                    out(i + 1, j + 1) = cov(i, j)
                Next
            Next
            Return out
        End Function

        Private Function BuildLinearFunctionTable() As Object(,)
            Dim p As Integer = pPrepared.VariableNames.Length
            Dim g As Integer = pGroupLabels.Length
            Dim out(p + 1, g) As Object
            out(0, 0) = "Term"
            For j As Integer = 0 To g - 1
                out(0, j + 1) = pGroupLabels(j)
            Next
            out(1, 0) = "Constant"
            For j As Integer = 0 To g - 1
                out(1, j + 1) = pLinearConstantsOriginal(j)
            Next
            For i As Integer = 0 To p - 1
                out(i + 2, 0) = pPrepared.VariableNames(i)
                For j As Integer = 0 To g - 1
                    out(i + 2, j + 1) = pLinearCoefficientsOriginal(i, j)
                Next
            Next
            Return out
        End Function

        Private Function BuildCanonicalSummaryTable() As Object(,)
            Dim m As Integer = pCanonicalEigenvalues.Length
            Dim out(m, 4) As Object
            out(0, 0) = "Function"
            out(0, 1) = "Eigenvalue"
            out(0, 2) = "CanonicalCorrelation"
            out(0, 3) = "Proportion"
            out(0, 4) = "WilksLambda(step-down)"
            For i As Integer = 0 To m - 1
                out(i + 1, 0) = $"Function {i + 1}"
                out(i + 1, 1) = pCanonicalEigenvalues(i)
                out(i + 1, 2) = pCanonicalCorrelations(i)
                out(i + 1, 3) = pCanonicalProportions(i)
                out(i + 1, 4) = pCanonicalWilksLambda(i)
            Next
            Return out
        End Function

        Private Function BuildCanonicalCoefficientTable() As Object(,)
            Dim p As Integer = pPrepared.VariableNames.Length
            Dim m As Integer = pCanonicalEigenvalues.Length
            Dim out(p, m) As Object
            out(0, 0) = "Variable"
            For j As Integer = 0 To m - 1
                out(0, j + 1) = $"Function {j + 1}"
            Next
            For i As Integer = 0 To p - 1
                out(i + 1, 0) = pPrepared.VariableNames(i)
                For j As Integer = 0 To m - 1
                    out(i + 1, j + 1) = pCanonicalCoefficients(i, j)
                Next
            Next
            Return out
        End Function

        Private Function BuildCanonicalCentroidTable() As Object(,)
            Dim g As Integer = pGroupLabels.Length
            Dim m As Integer = pCanonicalEigenvalues.Length
            Dim out(g, m) As Object
            out(0, 0) = "Group"
            For j As Integer = 0 To m - 1
                out(0, j + 1) = $"Function {j + 1}"
            Next
            For i As Integer = 0 To g - 1
                out(i + 1, 0) = pGroupLabels(i)
                For j As Integer = 0 To m - 1
                    out(i + 1, j + 1) = pCanonicalGroupCentroids(i, j)
                Next
            Next
            Return out
        End Function

        Private Function BuildRemovedRowsTable(cancellation As CancellationToken) As Object(,)
            If pPrepared.RemovedOriginalIndices Is Nothing OrElse pPrepared.RemovedOriginalIndices.Length = 0 Then Return Nothing
            Dim out(pPrepared.RemovedOriginalIndices.Length, 1) As Object
            out(0, 0) = "OriginalRow"
            out(0, 1) = "Label"
            For i As Integer = 0 To pPrepared.RemovedOriginalIndices.Length - 1
                cancellation.ThrowIfCancellationRequested()
                out(i + 1, 0) = pPrepared.RemovedOriginalIndices(i)
                out(i + 1, 1) = pPrepared.RemovedRowLabels(i)
            Next
            Return out
        End Function

        Private Function PrepareData(data(,) As Double,
                                     groupLabels() As Object,
                                     rowLabels() As String,
                                     varNames() As String,
                                     standardization As ClusterStandardizationMode,
                                     missingPolicy As ClusterMissingValuePolicy, cancellation As CancellationToken) As DiscriminantPreparedData
            MultivariateInputHelpers.ValidateRectangularData(data, nullParamName:=NameOf(data), rankMessage:="The data matrix must be two-dimensional.", emptyMessage:="The data matrix must contain at least one row And one column.")
            Dim n As Integer = data.GetUpperBound(0) + 1
            Dim p As Integer = data.GetUpperBound(1) + 1
            Dim finalRowLabels() As String = MultivariateInputHelpers.NormalizeRowLabels(rowLabels, n, defaultPrefix:="Row", allowDefaultOnLengthMismatch:=True)
            Dim finalVarNames() As String = MultivariateInputHelpers.NormalizeVarNames(varNames, p, defaultPrefix:="X", allowDefaultOnLengthMismatch:=True)


            Dim keepRow(n - 1) As Boolean
            Dim removedIndices As New List(Of Integer)
            Dim removedLabels As New List(Of String)
            Dim activeCount As Integer = 0

            For i As Integer = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                Dim hasMissing As Boolean = False
                For j As Integer = 0 To p - 1
                    If Double.IsNaN(data(i, j)) OrElse Double.IsInfinity(data(i, j)) Then
                        hasMissing = True
                        Exit For
                    End If
                Next
                Dim groupLabel As String = NormalizeGroupLabel(groupLabels(i))
                If groupLabel.Length = 0 Then hasMissing = True

                If hasMissing Then
                    If missingPolicy = ClusterMissingValuePolicy.ErrorOnMissing Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException($"Missing Or non-finite value found in row {i + 1}."))
                    End If
                    keepRow(i) = False
                    removedIndices.Add(i + 1)
                    removedLabels.Add(finalRowLabels(i))
                Else
                    keepRow(i) = True
                    activeCount += 1
                End If
            Next

            If activeCount = 0 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("No complete observations remain after preprocessing."))
            End If

            Dim activeOriginalData(activeCount - 1, p - 1) As Double
            Dim workingData(activeCount - 1, p - 1) As Double
            Dim activeGroups(activeCount - 1) As String
            Dim activeLabels(activeCount - 1) As String
            Dim activeIndices(activeCount - 1) As Integer
            Dim rowOut As Integer = 0

            For i As Integer = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                If Not keepRow(i) Then Continue For
                activeGroups(rowOut) = NormalizeGroupLabel(groupLabels(i))
                activeLabels(rowOut) = finalRowLabels(i)
                activeIndices(rowOut) = i + 1
                For j As Integer = 0 To p - 1
                    activeOriginalData(rowOut, j) = data(i, j)
                Next
                rowOut += 1
            Next

            Dim locations(p - 1) As Double
            Dim scales(p - 1) As Double
            ComputeStandardizationParameters(activeOriginalData, standardization, locations, scales, cancellation)
            For i As Integer = 0 To activeCount - 1
                cancellation.ThrowIfCancellationRequested()
                For j As Integer = 0 To p - 1
                    workingData(i, j) = TransformValue(activeOriginalData(i, j), standardization, locations(j), scales(j))
                    RequireFinite(workingData(i, j))
                Next
            Next

            Dim prepared As New DiscriminantPreparedData
            prepared.WorkingData = workingData
            prepared.ActiveOriginalData = activeOriginalData
            prepared.ActiveGroupLabels = activeGroups
            prepared.ActiveRowLabels = activeLabels
            prepared.ActiveOriginalIndices = activeIndices
            prepared.RemovedOriginalIndices = removedIndices.ToArray()
            prepared.RemovedRowLabels = removedLabels.ToArray()
            prepared.VariableNames = finalVarNames
            prepared.ColumnLocations = locations
            prepared.ColumnScales = scales
            prepared.Standardization = standardization
            Return prepared
        End Function

        Private Function ResolvePriors(groupLabels() As String, counts() As Integer) As Double()
            Dim g As Integer = groupLabels.Length
            Dim priors(g - 1) As Double
            Select Case pPriorMode
                Case DiscriminantPriorMode.ProportionalToGroupSizes
                    Dim total As Double = counts.Sum()
                    For i As Integer = 0 To g - 1
                        priors(i) = counts(i) / total
                    Next
                Case DiscriminantPriorMode.Equal
                    For i As Integer = 0 To g - 1
                        priors(i) = 1.0 / g
                    Next
                Case DiscriminantPriorMode.UserSpecified
                    If pUserPriorLabels Is Nothing OrElse pUserPriorValues Is Nothing Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException("User-specified priors were requested but no prior values were supplied."))
                    End If
                    Dim priorMap As New Dictionary(Of String, Double)(StringComparer.Ordinal)
                    For i As Integer = 0 To pUserPriorLabels.Length - 1
                        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(pUserPriorValues(i)) OrElse pUserPriorValues(i) <= 0 Then
                            CoreServices.Errors.LogAndThrow(New ArgumentException("All user-specified prior probabilities must be finite and positive."))
                        End If
                        priorMap(pUserPriorLabels(i)) = pUserPriorValues(i)
                    Next
                    For i As Integer = 0 To g - 1
                        If Not priorMap.ContainsKey(groupLabels(i)) Then
                            CoreServices.Errors.LogAndThrow(New ArgumentException($"No user prior was supplied for group {DiagnosticGroup(groupLabels(i))}."))
                        End If
                        priors(i) = priorMap(groupLabels(i))
                    Next
                    Try
                        Return NormalizeUserPriorWeights(priors)
                    Catch ex As ArgumentException
                        CoreServices.Errors.LogAndThrow(ex)
                    End Try
            End Select
            Return priors
        End Function

        ''' <summary>Normalize positive weights using the same finite-sum and representability rules as the fitted model.</summary>
        Public Shared Function NormalizeUserPriorWeights(weights() As Double) As Double()
            If weights Is Nothing OrElse weights.Any(Function(weight) Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(weight) OrElse weight <= 0.0) Then
                Throw New ArgumentException("All user-specified prior probabilities must be finite and positive.")
            End If
            Dim total As Double = weights.Sum()
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(total) OrElse total <= 0 Then
                Throw New ArgumentException("The user-specified priors must sum to a finite positive value.")
            End If
            Dim normalized(weights.Length - 1) As Double
            For i As Integer = 0 To weights.Length - 1
                normalized(i) = weights(i) / total
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(normalized(i)) OrElse normalized(i) <= 0.0 Then
                    Throw New ArgumentException("Normalized user priors must be representable finite positive probabilities.")
                End If
            Next
            Return normalized
        End Function

        Private Function BuildConfusion(actual() As String,
                                        predicted() As String,
                                        classLabels() As String, cancellation As CancellationToken) As DiscriminantConfusionMatrix
            Dim g As Integer = classLabels.Length
            Dim counts(g - 1, g - 1) As Double
            Dim indexOf As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
            For i As Integer = 0 To g - 1
                indexOf(classLabels(i)) = i
            Next
            For i As Integer = 0 To actual.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim obs As Integer = indexOf(actual(i))
                Dim pred As Integer = indexOf(predicted(i))
                counts(obs, pred) += 1.0
            Next

            Dim rowTotals(g - 1) As Double
            Dim colTotals(g - 1) As Double
            Dim recall(g - 1) As Double
            Dim precision(g - 1) As Double
            Dim total As Double = 0.0
            Dim diag As Double = 0.0
            For i As Integer = 0 To g - 1
                cancellation.ThrowIfCancellationRequested()
                For j As Integer = 0 To g - 1
                    rowTotals(i) += counts(i, j)
                    colTotals(j) += counts(i, j)
                    total += counts(i, j)
                    If i = j Then diag += counts(i, j)
                Next
            Next
            For i As Integer = 0 To g - 1
                recall(i) = If(rowTotals(i) > 0, 100.0 * counts(i, i) / rowTotals(i), Double.NaN)
                precision(i) = If(colTotals(i) > 0, 100.0 * counts(i, i) / colTotals(i), Double.NaN)
            Next

            Dim result As New DiscriminantConfusionMatrix
            result.ClassLabels = CType(classLabels.Clone(), String())
            result.Counts = counts
            result.RowTotals = rowTotals
            result.ColumnTotals = colTotals
            result.RecallPct = recall
            result.PrecisionPct = precision
            result.OverallAccuracy = If(total > 0.0, diag / total, Double.NaN)
            result.OverallAccuracyPct = 100.0 * result.OverallAccuracy
            Return result
        End Function

        Private Function BuildFoldAssignments(actual() As String,
                                              k As Integer,
                                              stratified As Boolean, cancellation As CancellationToken) As Integer()
            Dim n As Integer = actual.Length
            Dim folds(n - 1) As Integer
            Dim rng As Random = CreateRandomForValidation()

            If stratified Then
                For Each lbl In pGroupLabels
                    cancellation.ThrowIfCancellationRequested()
                    Dim rows = RowsForGroup(actual, lbl)
                    If rows.Count < k Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException($"{k}-fold validation requires at least {k} complete observations in group {DiagnosticGroup(lbl)}."))
                    End If
                    ShuffleInPlace(rows, rng, cancellation)
                    For i As Integer = 0 To rows.Count - 1
                        folds(rows(i)) = (i Mod k) + 1
                    Next
                Next
            Else
                Dim rows = Enumerable.Range(0, n).ToList()
                ShuffleInPlace(rows, rng, cancellation)
                For i As Integer = 0 To n - 1
                    folds(rows(i)) = (i Mod k) + 1
                Next
            End If

            For fold As Integer = 1 To k
                cancellation.ThrowIfCancellationRequested()
                Dim foldi As Integer = fold
                Dim trainRows = Enumerable.Range(0, n).Where(Function(i) folds(i) <> foldi).ToArray()
                Dim trainCounts = CountByLabel(ExtractRows(actual, trainRows))
                For classIndex As Integer = 0 To pGroupLabels.Length - 1
                    Dim lbl = pGroupLabels(classIndex)
                    If Not trainCounts.ContainsKey(lbl) OrElse trainCounts(lbl) < 2 Then
                        Throw New DiscriminantTrainingSplitException($"The requested validation split leaves fewer than two training observations in group {DiagnosticGroup(lbl)}.",
                                                                     pValidationMode, fold, classIndex + 1, pRandomSeedUsed)
                    End If
                Next
            Next
            Return folds
        End Function

        Private Function TransformExternalData(data(,) As Double, prepared As DiscriminantPreparedData,
                                               cancellation As CancellationToken) As Double(,)
            MultivariateInputHelpers.ValidateRectangularData(data, nullParamName:=NameOf(data), rankMessage:="The data matrix must be two-dimensional.", emptyMessage:="The data matrix must contain at least one row and one column.")
            Dim n As Integer = data.GetUpperBound(0) + 1
            Dim p As Integer = data.GetUpperBound(1) + 1
            Dim out(n - 1, p - 1) As Double
            For i As Integer = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                For j As Integer = 0 To p - 1
                    If Double.IsNaN(data(i, j)) OrElse Double.IsInfinity(data(i, j)) Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException($"Missing Or non-finite value found in prediction row {i + 1}."))
                    End If
                    out(i, j) = TransformValue(data(i, j), prepared.Standardization, prepared.ColumnLocations(j), prepared.ColumnScales(j))
                    RequireFinite(out(i, j))
                Next
            Next
            Return out
        End Function

        Private Function CreateRandomForValidation() As Random
            Dim seed As Integer = pRandomSeed
            If seed = Integer.MinValue Then
                seed = Environment.TickCount Xor Guid.NewGuid().GetHashCode()
                If seed = Integer.MinValue Then seed = Integer.MaxValue
            End If
            pRandomSeedUsed = seed
            Return New Random(seed)
        End Function

        Private Function CountByLabel(labels() As String) As Dictionary(Of String, Integer)
            Dim out As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
            For Each lbl In labels
                If Not out.ContainsKey(lbl) Then out(lbl) = 0
                out(lbl) += 1
            Next
            Return out
        End Function

        Private Function RegularizeSymmetricMatrix(mat(,) As Double,
                                                   baseRidge As Double,
                                                   cancellation As CancellationToken) As RegularizedMatrixInfo
            Dim p As Integer = mat.GetUpperBound(0) + 1
            Dim averageDiagonal As Double = 0.0
            For i As Integer = 0 To p - 1
                averageDiagonal += Math.Abs(mat(i, i)) / p
            Next
            Dim unitRidge As Double = Math.Max(1.0E-12, averageDiagonal * 1.0E-12)
            Dim ridge As Double = If(baseRidge = 0.0, unitRidge, baseRidge)

            ' Keep the established zero-first and decade ridge candidates. Even the
            ' last candidate must have a resolved positive spectrum and factorization.
            For attempt As Integer = 0 To 11
                cancellation.ThrowIfCancellationRequested()
                Dim actualRidge = If(attempt = 0 AndAlso baseRidge = 0.0, 0.0, If(attempt = 11, Math.Max(ridge, unitRidge), ridge))
                Dim candidate = Symmetrize(AddDiagonalRidge(mat, actualRidge))
                Dim resolution As Double
                Dim spectrum = ResolveSpectrum(candidate, cancellation, resolution)
                If spectrum.Item1(p - 1) > Math.Max(1.0E-12, resolution) Then
                    Dim fault As Integer = 0
                    Dim lower = MatrixFactorizationCore.Cholesky(candidate, fault, errorRaise:=False, includeMatrixInError:=False)
                    If fault = 0 Then
                        RequireFinite(lower)
                        Dim logdet As Double = 0.0
                        For i As Integer = 0 To p - 1
                            logdet += 2.0 * Math.Log(lower(i, i))
                        Next
                        RequireFinite(logdet)
                        Return New RegularizedMatrixInfo With {.Matrix = candidate, .Lower = lower, .Spectrum = spectrum,
                                                              .LogDeterminant = logdet, .RidgeUsed = actualRidge}
                    End If
                End If
                ridge *= 10.0
            Next
            Throw New DiscriminantNumericalException("The covariance remained numerically unresolved after regularization.")
        End Function

        Private Shared Function ResolveSpectrum(matrix(,) As Double, cancellation As CancellationToken,
                                                ByRef resolution As Double) As Tuple(Of Double(), Double(,))
            RequireFinite(matrix)
            Dim magnitude As Double = 0.0
            For Each value As Double In matrix
                magnitude = Math.Max(magnitude, Math.Abs(value))
            Next
            Dim scaled = If(magnitude = 0.0, matrix, MatrixArithmeticCore.Divide(matrix, magnitude))
            Dim spectral As Tuple(Of Double(), Double(,))
            Dim residual As Double
            Try
                spectral = JointCovarianceGls.SignedEigen(scaled, residual, cancellation)
            Catch ex As ArithmeticException
                Throw New DiscriminantNumericalException("A discriminant eigensystem could not be resolved.")
            End Try
            Dim count = spectral.Item1.Length
            Dim maximum = Math.Max(Math.Abs(spectral.Item1(0)), Math.Abs(spectral.Item1(count - 1)))
            Const MachineEpsilon As Double = 2.2204460492503131E-16
            resolution = Math.Max(64.0 * count * MachineEpsilon * maximum, 2.0 * count * residual) * magnitude
            RequireFinite(resolution)
            For i As Integer = 0 To count - 1
                spectral.Item1(i) *= magnitude
                RequireFinite(spectral.Item1(i))
            Next
            Return spectral
        End Function

        Private Shared Sub RequireFinite(value As Double)
            If Not IsFinite(value) Then Throw New DiscriminantNumericalException("Discriminant fitting or prediction exceeded finite numerical limits.")
        End Sub

        Private Shared Sub RequireFinite(values(,) As Double)
            For Each value As Double In values
                RequireFinite(value)
            Next
        End Sub

        Public Shared Function NormalizeGroupLabel(value As Object) As String
            If value Is Nothing Then Return String.Empty
            Dim s As String = Convert.ToString(value, CultureInfo.InvariantCulture)
            If s Is Nothing Then Return String.Empty
            Return s.Trim()
        End Function

        Private Sub ComputeStandardizationParameters(data(,) As Double, mode As ClusterStandardizationMode,
                                                     ByRef locations() As Double, ByRef scales() As Double,
                                                     cancellation As CancellationToken)
            Dim p As Integer = data.GetUpperBound(1) + 1
            For j As Integer = 0 To p - 1
                cancellation.ThrowIfCancellationRequested()
                Select Case mode
                    Case ClusterStandardizationMode.None
                        locations(j) = 0.0
                        scales(j) = 1.0
                    Case ClusterStandardizationMode.ZScores
                        Dim col = ArrayUtilities.GetColumn(data, j)
                        locations(j) = col.Average()
                        RequireFinite(locations(j))
                        scales(j) = stDev(col)
                        If scales(j) <= 0.0 OrElse Double.IsNaN(scales(j)) OrElse Double.IsInfinity(scales(j)) Then
                            CoreServices.Errors.LogAndThrow(New ArgumentException($"Variable '{j + 1}' cannot be standardized because its sample standard deviation is zero or invalid."))
                        End If
                    Case ClusterStandardizationMode.RangeZeroToOne
                        Dim col = ArrayUtilities.GetColumn(data, j)
                        locations(j) = col.Min()
                        scales(j) = col.Max() - col.Min()
                        If scales(j) <= 0.0 OrElse Double.IsNaN(scales(j)) OrElse Double.IsInfinity(scales(j)) Then
                            CoreServices.Errors.LogAndThrow(New ArgumentException($"Variable '{j + 1}' cannot be range-standardized because its observed range is zero or invalid."))
                        End If
                    Case Else
                        CoreServices.Errors.LogAndThrow(New ArgumentException("Unsupported standardization mode."))
                End Select
            Next
        End Sub

        Private Function TransformValue(x As Double, mode As ClusterStandardizationMode, location As Double, scale As Double) As Double
            Select Case mode
                Case ClusterStandardizationMode.None
                    Return x
                Case Else
                    Return (x - location) / scale
            End Select
        End Function

        Private Function ColumnMeans(data(,) As Double, cancellation As CancellationToken) As Double()
            Dim n As Integer = data.GetUpperBound(0) + 1
            Dim p As Integer = data.GetUpperBound(1) + 1
            Dim out(p - 1) As Double
            For j As Integer = 0 To p - 1
                cancellation.ThrowIfCancellationRequested()
                Dim s As Double = 0.0
                For i As Integer = 0 To n - 1
                    s += data(i, j)
                Next
                out(j) = s / n
                RequireFinite(out(j))
            Next
            Return out
        End Function

        Private Function ExtractRows(data(,) As Double, rows() As Integer, cancellation As CancellationToken) As Double(,)
            Dim p As Integer = data.GetUpperBound(1) + 1
            Dim out(rows.Length - 1, p - 1) As Double
            For i As Integer = 0 To rows.Length - 1
                cancellation.ThrowIfCancellationRequested()
                For j As Integer = 0 To p - 1
                    out(i, j) = data(rows(i), j)
                Next
            Next
            Return out
        End Function

        Private Function ExtractRows(values() As String, rows() As Integer) As String()
            Dim out(rows.Length - 1) As String
            For i As Integer = 0 To rows.Length - 1
                out(i) = values(rows(i))
            Next
            Return out
        End Function

        Private Function ExtractRows(values() As Integer, rows() As Integer) As Integer()
            Dim out(rows.Length - 1) As Integer
            For i As Integer = 0 To rows.Length - 1
                out(i) = values(rows(i))
            Next
            Return out
        End Function

        Private Function ExtractObjects(values() As String, rows() As Integer) As Object()
            Dim out(rows.Length - 1) As Object
            For i As Integer = 0 To rows.Length - 1
                out(i) = values(rows(i))
            Next
            Return out
        End Function

        Private Function ConvertStringsToObjects(values() As String) As Object()
            Dim out(values.Length - 1) As Object
            For i As Integer = 0 To values.Length - 1
                out(i) = values(i)
            Next
            Return out
        End Function

        Private Function RowsForGroup(labels() As String, groupLabel As String) As List(Of Integer)
            Dim out As New List(Of Integer)
            For i As Integer = 0 To labels.Length - 1
                If String.Equals(labels(i), groupLabel, StringComparison.Ordinal) Then out.Add(i)
            Next
            Return out
        End Function

        Private Function Softmax(values() As Double) As Double()
            Dim maxv As Double = values.Max()
            Dim out(values.Length - 1) As Double
            Dim s As Double = 0.0
            For i As Integer = 0 To values.Length - 1
                out(i) = Math.Exp(values(i) - maxv)
                s += out(i)
            Next
            ' The finite maximum contributes exp(0) = 1, so at least one term survives.
            For i As Integer = 0 To values.Length - 1
                out(i) /= s
            Next
            Return out
        End Function

        Private Function ArgMax(values() As Double) As Integer
            Dim idx As Integer = 0
            Dim best As Double = values(0)
            For i As Integer = 1 To values.Length - 1
                If values(i) > best Then
                    best = values(i)
                    idx = i
                End If
            Next
            Return idx
        End Function

        Private Shared Function GetMatrixRow(mat(,) As Double, rowIndex As Integer) As Double()
            Dim colCount As Integer = mat.GetLength(1)
            Dim result(colCount - 1) As Double
            For col As Integer = 0 To colCount - 1
                result(col) = mat(rowIndex, col)
            Next
            Return result
        End Function

        Friend Shared Function MatVec(mat(,) As Double, v() As Double) As Double()
            Dim n As Integer = mat.GetUpperBound(0) + 1
            Dim p As Integer = mat.GetUpperBound(1) + 1
            Dim out(n - 1) As Double
            For i As Integer = 0 To n - 1
                Dim s As Double = 0.0
                For j As Integer = 0 To p - 1
                    s += mat(i, j) * v(j)
                Next
                out(i) = s
            Next
            Return out
        End Function

        Private Function Symmetrize(mat(,) As Double) As Double(,)
            Dim p As Integer = mat.GetUpperBound(0) + 1
            Dim out(p - 1, p - 1) As Double
            For i As Integer = 0 To p - 1
                For j As Integer = 0 To p - 1
                    out(i, j) = If(mat(i, j) = mat(j, i), mat(i, j), 0.5 * mat(i, j) + 0.5 * mat(j, i))
                Next
            Next
            Return out
        End Function

        Private Function AddDiagonalRidge(mat(,) As Double, ridge As Double) As Double(,)
            Dim p As Integer = mat.GetUpperBound(0) + 1
            Dim out(p - 1, p - 1) As Double
            For i As Integer = 0 To p - 1
                For j As Integer = 0 To p - 1
                    out(i, j) = mat(i, j)
                Next
                out(i, i) += ridge
            Next
            Return out
        End Function

        Private Sub AddScaledMatrixInPlace(ByRef target(,) As Double, addend(,) As Double, scale As Double)
            Dim n As Integer = target.GetUpperBound(0) + 1
            Dim p As Integer = target.GetUpperBound(1) + 1
            For i As Integer = 0 To n - 1
                For j As Integer = 0 To p - 1
                    target(i, j) += scale * addend(i, j)
                Next
            Next
        End Sub

        Private Sub ShuffleInPlace(Of T)(items As IList(Of T), rng As Random, cancellation As CancellationToken)
            For i As Integer = items.Count - 1 To 1 Step -1
                cancellation.ThrowIfCancellationRequested()
                Dim j As Integer = rng.Next(i + 1)
                Dim tmp As T = items(i)
                items(i) = items(j)
                items(j) = tmp
            Next
        End Sub

        Private Class RegularizedMatrixInfo
            Public Property Matrix As Double(,)
            Public Property Lower As Double(,)
            Public Property Spectrum As Tuple(Of Double(), Double(,))
            Public Property LogDeterminant As Double
            Public Property RidgeUsed As Double
        End Class

    End Class

End Namespace
