Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Numerics
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.Resampling

Namespace Agreement

    ''' <summary>
    ''' Computes Cohen's kappa and weighted kappa for paired categorical or ordinal ratings.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' This class implements a native agreement-analysis workflow for two raters, methods, or scoring systems
    ''' that classify the same items into a common set of categories.
    ''' </para>
    ''' <para>
    ''' Supported weighting schemes are:
    ''' </para>
    ''' <list type="bullet">
    '''   <item><description>unweighted Cohen's kappa</description></item>
    '''   <item><description>linear weighted kappa</description></item>
    '''   <item><description>quadratic weighted kappa</description></item>
    '''   <item><description>Cicchetti–Allison weights (implemented as linear weights for ordered categories)</description></item>
    '''   <item><description>Fleiss–Cohen weights (implemented as quadratic weights for ordered categories)</description></item>
    '''   <item><description>custom user-supplied weights</description></item>
    ''' </list>
    ''' <para>
    ''' The class accepts either paired raw ratings or a pre-aggregated square confusion matrix.
    ''' For paired raw ratings, non-missing paired observations are filtered by pairwise complete-case logic.
    ''' </para>
    ''' <para>
    ''' Weighted kappa is computed as:
    ''' </para>
    ''' <para>
    ''' <c>κ_w = (P_o(w) − P_e(w)) / (1 − P_e(w))</c>
    ''' </para>
    ''' <para>
    ''' where <c>P_o(w)</c> is the observed weighted agreement and <c>P_e(w)</c> is the expected weighted agreement
    ''' under independence of the two raters. The same expression reduces to ordinary Cohen's kappa when the
    ''' weight matrix contains 1 on the diagonal and 0 off the diagonal.
    ''' </para>
    ''' <para>
    ''' The analytical standard error is obtained from a first-order delta-method approximation on the multinomial
    ''' cell probabilities. This provides a practical general-purpose approximation for weighted as well as
    ''' unweighted kappa in the first version.
    ''' </para>
    ''' <para>
    ''' Bootstrap percentile and BCa confidence intervals are supported for paired raw ratings, and also for square
    ''' contingency tables when all counts are non-negative integers so that the table can be expanded into item-level
    ''' pairs internally.
    ''' </para>
    ''' </remarks>
    Public Class WeightedKappaAgreement

        Private ReadOnly pRater1Raw As Object()
        Private ReadOnly pRater2Raw As Object()
        Private ReadOnly pVarR1 As String
        Private ReadOnly pVarR2 As String

        Private ReadOnly pInputTable As Double(,)
        Private ReadOnly pInputLabels As Object()
        Private ReadOnly pConstructedFromTable As Boolean

        Private pOptions As KappaOptions
        Private pResult As KappaResult
        Private pIsFitted As Boolean = False
        Private pDroppedPairCount As Integer = 0
        Private pSampleSize As Integer = 0
        Private pComputationNotes As New List(Of String)
        Private pBootstrapRunInfo As ResamplingRunInfo = Nothing
        Private pJackknifeRunInfo As ResamplingRunInfo = Nothing
        Private pIntervalUnavailableReason As String

        Friend ReadOnly Property FittedIntervalUnavailableReason As String
            Get
                Return If(pIsFitted, pIntervalUnavailableReason, Nothing)
            End Get
        End Property

        Friend ReadOnly Property FittedBootstrapSeed As Integer?
            Get
                If Not pIsFitted OrElse pBootstrapRunInfo Is Nothing OrElse pBootstrapRunInfo.SeedUsed = Integer.MinValue Then Return Nothing
                Return pBootstrapRunInfo.SeedUsed
            End Get
        End Property

        Friend Function FittedNotes() As String
            If Not pIsFitted Then Throw New InvalidOperationException("Weighted kappa has not completed.")
            Return String.Join(" ", pComputationNotes)
        End Function

        ''' <summary>
        ''' Initializes a new weighted-kappa analysis object from paired raw ratings.
        ''' </summary>
        ''' <param name="r1">
        ''' Ratings from the first rater, method, or classification system.
        ''' </param>
        ''' <param name="r2">
        ''' Ratings from the second rater, method, or classification system.
        ''' </param>
        ''' <param name="varR1">
        ''' Display label for the first rating source.
        ''' </param>
        ''' <param name="varR2">
        ''' Display label for the second rating source.
        ''' </param>
        ''' <param name="opts">
        ''' Optional kappa-analysis options. If <c>Nothing</c>, a new <see cref="KappaOptions"/> instance is used.
        ''' </param>
        ''' <remarks>
        ''' <para>
        ''' The paired-rating constructor is the preferred entry point because it preserves the item-level data and
        ''' therefore supports bootstrap confidence intervals directly.
        ''' </para>
        ''' </remarks>
        Public Sub New(r1 As Object(),
                       r2 As Object(),
                       varR1 As String,
                       varR2 As String,
                       Optional opts As KappaOptions = Nothing)

            If r1 Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(r1)))
            If r2 Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(r2)))
            If r1.Length <> r2.Length Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("The two rating arrays must have the same length."))
            End If
            If r1.Length < 2 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("At least two paired observations are required for kappa analysis."))
            End If

            Me.pRater1Raw = DirectCast(r1.Clone(), Object())
            Me.pRater2Raw = DirectCast(r2.Clone(), Object())
            Me.pVarR1 = If(String.IsNullOrWhiteSpace(varR1), "Rater 1", varR1.Trim())
            Me.pVarR2 = If(String.IsNullOrWhiteSpace(varR2), "Rater 2", varR2.Trim())
            Me.pOptions = If(opts, New KappaOptions())
            Me.pConstructedFromTable = False

            ValidateOptions(Me.pOptions)
        End Sub

        ''' <summary>
        ''' Initializes a new weighted-kappa analysis object from a square confusion matrix.
        ''' </summary>
        ''' <param name="table">
        ''' A square matrix of non-negative cell counts whose rows correspond to categories of the first rater and
        ''' whose columns correspond to categories of the second rater.
        ''' </param>
        ''' <param name="categoryLabels">
        ''' Labels of the categories corresponding to the rows and columns of <paramref name="table"/>.
        ''' </param>
        ''' <param name="opts">
        ''' Optional kappa-analysis options. If <c>Nothing</c>, a new <see cref="KappaOptions"/> instance is used.
        ''' </param>
        ''' <remarks>
        ''' <para>
        ''' The table constructor is useful when only an aggregated confusion matrix is available. Analytical standard
        ''' errors are always available. Bootstrap confidence intervals are available only when all table entries are
        ''' non-negative integers so that the table can be expanded into item-level pairs internally.
        ''' </para>
        ''' </remarks>
        Public Sub New(table As Double(,), categoryLabels As Object(), Optional opts As KappaOptions = Nothing)
            If table Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(table)))
            If categoryLabels Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(categoryLabels)))
            If table.GetLength(0) <> table.GetLength(1) Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("The confusion matrix for weighted kappa must be square."))
            End If
            If table.GetLength(0) <> categoryLabels.Length Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("The number of category labels must match the dimension of the square confusion matrix."))
            End If
            If table.GetLength(0) < 2 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("At least two categories are required for kappa analysis."))
            End If

            For i As Integer = 0 To table.GetLength(0) - 1
                For j As Integer = 0 To table.GetLength(1) - 1
                    If Double.IsNaN(table(i, j)) OrElse Double.IsInfinity(table(i, j)) OrElse table(i, j) < 0.0 Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException("The confusion matrix must contain only finite non-negative counts."))
                    End If
                Next
            Next

            Me.pInputTable = DirectCast(table.Clone(), Double(,))
            Me.pInputLabels = DirectCast(categoryLabels.Clone(), Object())
            Me.pVarR1 = "Rater 1"
            Me.pVarR2 = "Rater 2"
            Me.pOptions = If(opts, New KappaOptions())
            Me.pConstructedFromTable = True

            ValidateOptions(Me.pOptions)
        End Sub

        ''' <summary>
        ''' Gets or sets the kappa-analysis options used by the class.
        ''' </summary>
        ''' <remarks>
        ''' <para>
        ''' Replacing the options invalidates any previously fitted result. The analysis will be recomputed the next
        ''' time <see cref="Fit"/> is called.
        ''' </para>
        ''' </remarks>
        Public Property Options As KappaOptions
            Get
                Return Me.pOptions
            End Get
            Set(value As KappaOptions)
                If value Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(value)))
                ValidateOptions(value)
                Me.pOptions = value
                Me.pIsFitted = False
                Me.pResult = Nothing
            End Set
        End Property

        ''' <summary>
        ''' Gets the fitted weighted-kappa result.
        ''' </summary>
        ''' <returns>
        ''' The current <see cref="KappaResult"/> instance if the analysis has been fitted; otherwise <c>Nothing</c>.
        ''' </returns>
        Public ReadOnly Property Result As KappaResult
            Get
                Return Me.pResult
            End Get
        End Property

        Friend Function PairInput() As (Reference As Object(), Test As Object(), ReferenceName As String, TestName As String)
            If pConstructedFromTable Then Throw New InvalidOperationException("The owning kappa model was not created from paired ratings.")
            Return (DirectCast(pRater1Raw.Clone(), Object()), DirectCast(pRater2Raw.Clone(), Object()), pVarR1, pVarR2)
        End Function

        ''' <summary>
        ''' Fits the weighted-kappa model and returns the agreement result.
        ''' </summary>
        ''' <returns>
        ''' A populated <see cref="KappaResult"/> containing the kappa estimate, confidence interval, test summary,
        ''' observed agreement, expected agreement, the confusion matrix, and the weight matrix used in the analysis.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' The fit process performs these steps:
        ''' </para>
        ''' <list type="number">
        '''   <item><description>validate the options and the input structure</description></item>
        '''   <item><description>build or validate the square confusion matrix and category order</description></item>
        '''   <item><description>construct the requested weight matrix</description></item>
        '''   <item><description>compute weighted observed and expected agreement and the corresponding kappa coefficient</description></item>
        '''   <item><description>compute a confidence interval using the configured method</description></item>
        '''   <item><description>compute an approximate z-test for <c>H0: κ = 0</c></description></item>
        ''' </list>
        ''' </remarks>
        Public Function Fit(Optional progress As IProgressReporter = Nothing,
                            Optional randomSeed As Integer = Integer.MinValue) As KappaResult
            If Me.pIsFitted AndAlso Me.pResult IsNot Nothing Then Return Me.pResult

            ValidateOptions(Me.pOptions)
            Me.pComputationNotes.Clear()
            Me.pBootstrapRunInfo = Nothing
            Me.pJackknifeRunInfo = Nothing
            Me.pIntervalUnavailableReason = Nothing

            Dim labels As Object()
            Dim table As Double(,)
            If Me.pConstructedFromTable Then
                labels = DirectCast(Me.pInputLabels.Clone(), Object())
                table = DirectCast(Me.pInputTable.Clone(), Double(,))
                If Me.pOptions.Categories IsNot Nothing AndAlso Me.pOptions.Categories.Length > 0 Then
                    Me.pComputationNotes.Add("Explicit category labels supplied to the table constructor take precedence over KappaOptions.Categories.")
                End If
            Else
                Dim built = BuildConfusionMatrixFromPairs(Me.pRater1Raw, Me.pRater2Raw, Me.pOptions.Categories)
                labels = built.Labels
                table = built.Table
                Me.pDroppedPairCount = built.DroppedCount
            End If

            Dim n As Double = StatFunc.Sum2D(table)
            If n <= 0.0 Then
                CoreServices.Errors.LogAndThrow(New InvalidOperationException("The confusion matrix contains no observations."))
            End If
            Me.pSampleSize = Convert.ToInt32(Math.Round(n))

            Dim weights = BuildWeightMatrix(table.GetLength(0), Me.pOptions)
            Dim metrics = ComputeKappaMetrics(table, weights)

            Dim ci As ConfidenceIntervalResult
            Select Case pOptions.CiMethod
                Case AgreementCiMethod.BootstrapPercentile, AgreementCiMethod.BootstrapBCa
                    ci = FitBootstrapInterval(table, labels, weights, metrics.Kappa, progress, randomSeed)
                Case AgreementCiMethod.Jackknife
                    ci = FitJackknifeInterval(table, labels, weights, metrics.Kappa, progress)
                Case Else
                    ci = ComputeAnalyticalConfidenceInterval(table, weights, metrics.Kappa, pOptions)
            End Select
            If pIntervalUnavailableReason IsNot Nothing Then pComputationNotes.Add(pIntervalUnavailableReason)

            Dim seForTest As Double = ci.StdErr
            If (Not IsFinite(seForTest) OrElse seForTest <= 0.0) AndAlso pOptions.CiMethod <> AgreementCiMethod.Analytical Then
                seForTest = ComputeAnalyticalStandardError(table, weights)
                If IsFinite(seForTest) AndAlso seForTest > 0.0 Then
                    pComputationNotes.Add("The Wald test uses the analytical delta-method standard error because the selected interval did not supply a positive standard error.")
                End If
            End If
            Dim ht = ComputeHypothesisTest(metrics.Kappa, seForTest)
            If Not String.IsNullOrEmpty(ht.strSpecialInformation) Then pComputationNotes.Add(ht.strSpecialInformation)

            If Me.pConstructedFromTable Then
                Me.pDroppedPairCount = 0
            End If

            If Me.pConstructedFromTable AndAlso Me.pBootstrapRunInfo IsNot Nothing Then
                Me.pComputationNotes.Add("Bootstrap resamples use paired observations expanded from the contingency table.")
            End If
            If Me.pConstructedFromTable AndAlso Me.pJackknifeRunInfo IsNot Nothing Then
                Me.pComputationNotes.Add("Jackknife omissions use paired observations represented by the contingency table.")
            End If

            If Me.pBootstrapRunInfo IsNot Nothing Then
                If Me.pBootstrapRunInfo.Notes IsNot Nothing Then
                    For Each note As String In Me.pBootstrapRunInfo.Notes
                        If Not String.IsNullOrWhiteSpace(note) Then Me.pComputationNotes.Add(note)
                    Next
                End If
                Me.pComputationNotes.Add($"Bootstrap seed = {Me.pBootstrapRunInfo.SeedUsed}.")
                Me.pComputationNotes.Add($"Bootstrap replicates used = {Me.pBootstrapRunInfo.ReplicatesUsed} of {Me.pBootstrapRunInfo.ReplicatesRequested}.")
            End If
            If Me.pJackknifeRunInfo IsNot Nothing Then
                If Me.pJackknifeRunInfo.Notes IsNot Nothing Then
                    For Each note As String In Me.pJackknifeRunInfo.Notes
                        If Not String.IsNullOrWhiteSpace(note) Then Me.pComputationNotes.Add(note)
                    Next
                End If
                Me.pComputationNotes.Add($"Jackknife replicates used = {Me.pJackknifeRunInfo.ReplicatesUsed} of {Me.pJackknifeRunInfo.ReplicatesRequested}.")
            End If

            Me.pResult = New KappaResult With {
                .KappaCI = ci,
                .ObservedAgreement = metrics.UnweightedObservedAgreement,
                .ExpectedAgreement = metrics.UnweightedExpectedAgreement,
                .WeightedObservedAgreement = metrics.WeightedObservedAgreement,
                .WeightedExpectedAgreement = metrics.WeightedExpectedAgreement,
                .HypothesisTest = ht,
                .Categories = labels,
                .ConfusionMatrix = table,
                .WeightMatrix = weights
            }

            If progress IsNot Nothing Then progress.Report(100)

            Me.pIsFitted = True
            Return Me.pResult
        End Function


        ''' <summary>
        ''' Creates formatted result tables suitable for worksheet or report output.
        ''' </summary>
        ''' <returns>
        ''' A list of <see cref="ResultTable"/> objects summarizing the weighted-kappa analysis.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' If the object has not been fitted yet, <see cref="Fit"/> is called automatically.
        ''' </para>
        ''' </remarks>
        Public Function wrapResults() As List(Of ResultTable)
            If Not Me.pIsFitted OrElse Me.pResult Is Nothing Then Me.Fit()

            Dim out As New List(Of ResultTable), categoryHeaders As String()

            Dim t As New ResultTable
            t.AddTitle("Weighted Kappa Agreement")
            Dim summaryRows = {{"Source 1", Me.pVarR1},
                                {"Source 2", Me.pVarR2},
                                {"Number of categories", Me.pResult.Categories.Length},
                                {"Number of observations", Me.pSampleSize},
                                {"Dropped missing pairs", Me.pDroppedPairCount},
                                {"Weighting scheme", Me.pOptions.Weighting.ToString()}}
            t.SetBody(summaryRows)
            out.Add(t)

            t = New ResultTable
            t.AddTitle("Kappa Summary")
            t.AddHeaderLeftRow({"Kappa", "Observed agreement", "Expected agreement", "Weighted observed agreement", "Weighted expected agreement"})
            t.AddHeaderTopRow({"Estimate", Me.pResult.KappaCI.CIlabel, "Meaning"})
            t.SetBody(New Object(,) {
                {Me.pResult.KappaCI.Estimate, Me.pResult.KappaCI.strConfidenceInterval(CIformat.LL_to_UL), "Chance-corrected agreement under the selected weighting scheme."},
                {Me.pResult.ObservedAgreement, "", "Unweighted observed agreement proportion."},
                {Me.pResult.ExpectedAgreement, "", "Unweighted expected agreement under independence."},
                {Me.pResult.WeightedObservedAgreement, "", "Observed weighted agreement proportion."},
                {Me.pResult.WeightedExpectedAgreement, "", "Expected weighted agreement under independence."}
            })
            out.Add(t)

            t = New ResultTable
            t.AddTitle("Hypothesis Test")
            t.AddHeaderTopRow({"z statistic", "Two-sided p-value", "Meaning"})
            t.SetBody({
                {Me.pResult.HypothesisTest.TestStatistics1, Me.pResult.HypothesisTest.Pvalue, "Approximate test of H0: kappa = 0."}
            })
            t.AddPvalueToFormat(2)
            out.Add(t)

            t = New ResultTable
            t.AddTitle("Confusion Matrix")
            categoryHeaders = ConvertCategoriesToStrings(Me.pResult.Categories)
            t.AddHeaderLeftRow(categoryHeaders)
            t.AddHeaderTopRow(categoryHeaders)
            t.SetBody(Me.pResult.ConfusionMatrix)
            out.Add(t)

            If Me.pResult.WeightMatrix.GetLength(0) <= 10 Then
                t = New ResultTable
                t.AddTitle("Weight Matrix")
                t.AddHeaderLeftRow(categoryHeaders)
                t.AddHeaderTopRow(categoryHeaders)
                t.SetBody(Me.pResult.WeightMatrix)
                out.Add(t)
            End If

            If Me.pComputationNotes.Count > 0 Then
                t = New ResultTable
                t.AddTitle("Notes")
                Dim body(Me.pComputationNotes.Count - 1, 0) As Object
                For i As Integer = 0 To Me.pComputationNotes.Count - 1
                    body(i, 0) = Me.pComputationNotes(i)
                Next
                t.SetBody(body)
                out.Add(t)
            End If

            Return out
        End Function

        Private Sub ValidateOptions(opts As KappaOptions)
            If opts Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(opts)))
            If Double.IsNaN(opts.Alpha) OrElse opts.Alpha <= 0.0 OrElse opts.Alpha >= 1.0 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("Alpha must be strictly between 0 and 1."))
            End If
            If opts.BootstrapReplicates < 200 Then
                opts.BootstrapReplicates = Math.Max(200, opts.BootstrapReplicates)
            End If
            If opts.Weighting = KappaWeightingScheme.Custom Then
                If opts.CustomWeights Is Nothing Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Custom weights were requested, but KappaOptions.CustomWeights is Nothing."))
                End If
                If opts.CustomWeights.GetLength(0) <> opts.CustomWeights.GetLength(1) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("The custom weight matrix must be square."))
                End If
            End If
        End Sub

        Private Function BuildConfusionMatrixFromPairs(r1 As Object(), r2 As Object(), explicitCategories As Object()) As (Table As Double(,), Labels As Object(), DroppedCount As Integer)
            Dim pairs As New List(Of Tuple(Of Object, Object))
            Dim dropped As Integer = 0

            For i As Integer = 0 To r1.Length - 1
                If IsMissingCategoryValue(r1(i)) OrElse IsMissingCategoryValue(r2(i)) Then
                    dropped += 1
                Else
                    pairs.Add(Tuple.Create(NormalizeCategoryValue(r1(i)), NormalizeCategoryValue(r2(i))))
                End If
            Next

            If pairs.Count < 2 Then
                CoreServices.Errors.LogAndThrow(New InvalidOperationException("Fewer than two complete rating pairs remain after filtering missing observations."))
            End If

            Dim labels As Object()
            Dim keyToIndex As Dictionary(Of String, Integer)
            If explicitCategories IsNot Nothing AndAlso explicitCategories.Length > 0 Then
                labels = DirectCast(explicitCategories.Clone(), Object())
                keyToIndex = BuildCategoryIndex(labels)
            Else
                Dim encountered As New List(Of Object)
                Dim seen As New HashSet(Of String)(StringComparer.Ordinal)
                For Each pr As Tuple(Of Object, Object) In pairs
                    Dim k1 = CategoryKey(pr.Item1)
                    If Not seen.Contains(k1) Then
                        encountered.Add(pr.Item1)
                        seen.Add(k1)
                    End If
                    Dim k2 = CategoryKey(pr.Item2)
                    If Not seen.Contains(k2) Then
                        encountered.Add(pr.Item2)
                        seen.Add(k2)
                    End If
                Next
                labels = encountered.ToArray()
                keyToIndex = BuildCategoryIndex(labels)
            End If

            If labels.Length < 2 Then
                CoreServices.Errors.LogAndThrow(New InvalidOperationException("At least two categories are required for kappa analysis."))
            End If

            Dim table(labels.Length - 1, labels.Length - 1) As Double
            For Each pr As Tuple(Of Object, Object) In pairs
                Dim k1 = CategoryKey(pr.Item1)
                Dim k2 = CategoryKey(pr.Item2)
                If Not keyToIndex.ContainsKey(k1) OrElse Not keyToIndex.ContainsKey(k2) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Observed categories are not fully covered by the category order supplied in KappaOptions.Categories."))
                End If
                table(keyToIndex(k1), keyToIndex(k2)) += 1.0
            Next

            Return (table, labels, dropped)
        End Function

        Private Function BuildCategoryIndex(labels As Object()) As Dictionary(Of String, Integer)
            Dim dict As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
            For i As Integer = 0 To labels.Length - 1
                If IsMissingCategoryValue(labels(i)) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Category labels must not contain missing values."))
                End If
                Dim normalized = NormalizeCategoryValue(labels(i))
                Dim key = CategoryKey(normalized)
                If dict.ContainsKey(key) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("Category labels must be unique after normalization to string keys."))
                End If
                labels(i) = normalized
                dict.Add(key, i)
            Next
            Return dict
        End Function

        Private Function IsMissingCategoryValue(value As Object) As Boolean
            If value Is Nothing OrElse Convert.IsDBNull(value) Then Return True
            If TypeOf value Is String Then Return String.IsNullOrWhiteSpace(Convert.ToString(value, Globalization.CultureInfo.CurrentCulture))
            If TypeOf value Is Double Then Return Double.IsNaN(Convert.ToDouble(value)) OrElse Double.IsInfinity(Convert.ToDouble(value))
            If TypeOf value Is Single Then Return Single.IsNaN(Convert.ToSingle(value)) OrElse Single.IsInfinity(Convert.ToSingle(value))
            Return False
        End Function

        Friend Shared Function NormalizeCategoryValue(value As Object) As Object
            If TypeOf value Is String Then Return Convert.ToString(value, Globalization.CultureInfo.CurrentCulture).Trim()
            Return value
        End Function

        Friend Shared Function CategoryKey(value As Object) As String
            If TypeOf value Is Double Then Return Convert.ToDouble(value).ToString("R", Globalization.CultureInfo.InvariantCulture)
            If TypeOf value Is Single Then Return Convert.ToSingle(value).ToString("R", Globalization.CultureInfo.InvariantCulture)
            If TypeOf value Is IFormattable Then
                Return DirectCast(value, IFormattable).ToString(Nothing, Globalization.CultureInfo.InvariantCulture)
            End If
            Return Convert.ToString(value, Globalization.CultureInfo.InvariantCulture)
        End Function

        Private Function BuildWeightMatrix(k As Integer, opts As KappaOptions) As Double(,)
            Dim w(k - 1, k - 1) As Double
            If k = 1 Then
                w(0, 0) = 1.0
                Return w
            End If

            Select Case opts.Weighting
                Case KappaWeightingScheme.Unweighted
                    For i As Integer = 0 To k - 1
                        For j As Integer = 0 To k - 1
                            w(i, j) = If(i = j, 1.0, 0.0)
                        Next
                    Next

                Case KappaWeightingScheme.Linear, KappaWeightingScheme.CicchettiAllison
                    For i As Integer = 0 To k - 1
                        For j As Integer = 0 To k - 1
                            w(i, j) = 1.0 - (Math.Abs(i - j) / Convert.ToDouble(k - 1))
                        Next
                    Next

                Case KappaWeightingScheme.Quadratic, KappaWeightingScheme.FleissCohen
                    For i As Integer = 0 To k - 1
                        For j As Integer = 0 To k - 1
                            Dim d As Double = Math.Abs(i - j) / Convert.ToDouble(k - 1)
                            w(i, j) = 1.0 - d * d
                        Next
                    Next

                Case KappaWeightingScheme.Custom
                    If opts.CustomWeights.GetLength(0) <> k OrElse opts.CustomWeights.GetLength(1) <> k Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException("The custom weight matrix dimension must match the number of categories."))
                    End If
                    w = DirectCast(opts.CustomWeights.Clone(), Double(,))

                Case Else
                    CoreServices.Errors.LogAndThrow(New NotSupportedException("Unsupported weighting scheme."))
            End Select

            For i As Integer = 0 To k - 1
                For j As Integer = 0 To k - 1
                    If Double.IsNaN(w(i, j)) OrElse Double.IsInfinity(w(i, j)) Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException("The weight matrix must contain only finite values."))
                    End If
                Next
            Next
            Return w
        End Function

        Private Function ComputeKappaMetrics(table As Double(,), weights As Double(,),
                                             Optional allowUndefined As Boolean = False) As (Kappa As Double, WeightedObservedAgreement As Double, WeightedExpectedAgreement As Double, UnweightedObservedAgreement As Double, UnweightedExpectedAgreement As Double)
            Dim k As Integer = table.GetLength(0)
            Dim n As Double = StatFunc.Sum2D(table)
            Dim probs = MatrixToProbabilities(table, n)
            Dim row = RowMarginals(probs)
            Dim col = ColumnMarginals(probs)

            Dim poW As Double = 0.0
            Dim peW As Double = 0.0
            Dim po As Double = 0.0
            Dim pe As Double = 0.0
            For i As Integer = 0 To k - 1
                po += probs(i, i)
                pe += row(i) * col(i)
                For j As Integer = 0 To k - 1
                    poW += weights(i, j) * probs(i, j)
                    peW += weights(i, j) * row(i) * col(j)
                Next
            Next

            If Math.Abs(1.0 - peW) < 0.000000000001 Then
                If allowUndefined Then Return (Double.NaN, poW, peW, po, pe)
                CoreServices.Errors.LogAndThrow(New InvalidOperationException("Weighted expected agreement is equal to 1, so kappa is not estimable."))
            End If

            Dim kappa As Double = (poW - peW) / (1.0 - peW)
            Return (kappa, poW, peW, po, pe)
        End Function

        Private Function ComputeAnalyticalConfidenceInterval(table As Double(,), weights As Double(,), kappa As Double, opts As KappaOptions) As ConfidenceIntervalResult
            Dim se As Double = ComputeAnalyticalStandardError(table, weights)
            If Not IsFinite(se) Then
                pIntervalUnavailableReason = "Analytical confidence interval is unavailable because the multinomial standard error is undefined."
                Return UnavailableInterval(kappa)
            End If
            Dim z As Double = Global.BESHStatNG.Core.distributions.ZCritTwoSided(opts.Alpha)
            Dim lower = kappa - z * se
            Dim upper = kappa + z * se
            If opts.Weighting <> KappaWeightingScheme.Custom Then
                lower = Math.Max(-1.0, lower)
                upper = Math.Min(1.0, upper)
            End If
            Return New ConfidenceIntervalResult With {
                    .alpha = opts.Alpha,
                    .Estimate = kappa,
                    .StdErr = se,
                    .LowerLimit = lower,
                    .UpperLimit = upper
                }
        End Function

        Private Function ComputeAnalyticalStandardError(table As Double(,), weights As Double(,)) As Double
            Dim n = StatFunc.Sum2D(table)
            If n <= 1.0 Then Return Double.NaN

            Dim k = table.GetLength(0)
            Dim originRow = 0, originColumn = 0
            Dim hasOrigin = False
            Dim isIntegral = True
            For i = 0 To k - 1
                For j = 0 To k - 1
                    isIntegral = isIntegral AndAlso table(i, j) = Math.Truncate(table(i, j))
                    If Not hasOrigin AndAlso table(i, j) > 0.0 Then
                        originRow = i
                        originColumn = j
                        hasOrigin = True
                    End If
                Next
            Next

            Dim differences(k - 1, k - 1) As Double
            If isIntegral AndAlso pOptions.Weighting <> KappaWeightingScheme.Custom Then
                Dim moments = CalculateStandardMoments(table)
                Dim origin = moments.InfluenceNumerator(originRow, originColumn)
                For i = 0 To k - 1
                    For j = 0 To k - 1
                        If table(i, j) = 0.0 Then Continue For
                        Dim exactDifference = moments.InfluenceNumerator(i, j) - origin
                        differences(i, j) = CDbl(exactDifference * moments.SampleSize * moments.SampleSize) /
                            CDbl(moments.ExpectedGap * moments.ExpectedGap)
                    Next
                Next
            Else
                ' The multinomial derivative is w/(1-Pe) + (Po-1) dPe/(1-Pe)^2.
                ' Differences from an occupied cell remove the common location before centering.
                Dim probabilities = MatrixToProbabilities(table, n)
                Dim rows = RowMarginals(probabilities), columns = ColumnMarginals(probabilities)
                Dim rowSensitivity(k - 1) As Double, columnSensitivity(k - 1) As Double
                Dim observedGap = 0.0
                For i = 0 To k - 1
                    For j = 0 To k - 1
                        Dim gap = 1.0 - weights(i, j)
                        observedGap -= gap * probabilities(i, j)
                        rowSensitivity(i) += gap * columns(j)
                        columnSensitivity(j) += gap * rows(i)
                    Next
                Next
                Dim expectedGap = 0.0
                For i = 0 To k - 1
                    expectedGap += rows(i) * rowSensitivity(i)
                Next
                Dim slope = observedGap / expectedGap
                For i = 0 To k - 1
                    For j = 0 To k - 1
                        If table(i, j) = 0.0 Then Continue For
                        Dim marginDifference = (rowSensitivity(i) - rowSensitivity(originRow)) +
                            (columnSensitivity(j) - columnSensitivity(originColumn))
                        differences(i, j) = ((weights(i, j) - weights(originRow, originColumn)) - slope * marginDifference) / expectedGap
                    Next
                Next
            End If

            Dim scale = 0.0
            For Each difference As Double In differences
                scale = Math.Max(scale, Math.Abs(difference))
            Next
            If scale = 0.0 Then Return 0.0
            If Not IsFinite(scale) Then Return Double.NaN

            Dim center = 0.0
            For i = 0 To k - 1
                For j = 0 To k - 1
                    center += (table(i, j) / n) * (differences(i, j) / scale)
                Next
            Next
            Dim dispersion = 0.0
            For i = 0 To k - 1
                For j = 0 To k - 1
                    Dim centered = differences(i, j) / scale - center
                    dispersion += (table(i, j) / n) * centered * centered
                Next
            Next
            Return scale * Math.Sqrt(dispersion / n)
        End Function

        Private Structure StandardCountMoments
            Public SampleSize As BigInteger
            Public ObservedGap As BigInteger
            Public ExpectedGap As BigInteger
            Public WeightDenominator As Long
            Public RowSensitivity As BigInteger()
            Public ColumnSensitivity As BigInteger()
            Public Weighting As KappaWeightingScheme

            Public Function InfluenceNumerator(row As Integer, column As Integer) As BigInteger
                Return StandardWeightNumerator(row, column, WeightDenominator, Weighting) * ExpectedGap +
                    ObservedGap * (RowSensitivity(row) + ColumnSensitivity(column))
            End Function

            Public Function KappaRatio() As (Numerator As BigInteger, Denominator As BigInteger)
                Return (ExpectedGap + SampleSize * ObservedGap, ExpectedGap)
            End Function
        End Structure

        Private Function CalculateStandardMoments(table As Double(,)) As StandardCountMoments
            Dim k = table.GetLength(0)
            Dim distance As Long = k - 1
            Dim denominator As Long = 1
            Select Case pOptions.Weighting
                Case KappaWeightingScheme.Linear, KappaWeightingScheme.CicchettiAllison
                    denominator = distance
                Case KappaWeightingScheme.Quadratic, KappaWeightingScheme.FleissCohen
                    denominator = distance * distance
            End Select

            Dim rows(k - 1) As BigInteger, columns(k - 1) As BigInteger
            Dim observed = BigInteger.Zero
            Dim n = BigInteger.Zero
            For i = 0 To k - 1
                For j = 0 To k - 1
                    If table(i, j) = 0.0 Then Continue For
                    Dim count = New BigInteger(table(i, j))
                    observed += StandardWeightNumerator(i, j, denominator, pOptions.Weighting) * count
                    rows(i) += count
                    columns(j) += count
                    n += count
                Next
            Next
            Dim rowSensitivity(k - 1) As BigInteger, columnSensitivity(k - 1) As BigInteger
            Dim expected = BigInteger.Zero
            For i = 0 To k - 1
                For j = 0 To k - 1
                    Dim weight = StandardWeightNumerator(i, j, denominator, pOptions.Weighting)
                    rowSensitivity(i) += weight * columns(j)
                    columnSensitivity(j) += weight * rows(i)
                Next
                expected += rows(i) * rowSensitivity(i)
            Next
            Return New StandardCountMoments With {
                .SampleSize = n, .ObservedGap = observed - denominator * n, .ExpectedGap = denominator * n * n - expected,
                .WeightDenominator = denominator, .RowSensitivity = rowSensitivity, .ColumnSensitivity = columnSensitivity,
                .Weighting = pOptions.Weighting
            }
        End Function

        Private Shared Function StandardWeightNumerator(row As Integer, column As Integer, denominator As Long, scheme As KappaWeightingScheme) As Long
            Dim distance As Long = Math.Abs(row - column)
            Select Case scheme
                Case KappaWeightingScheme.Unweighted
                    Return If(distance = 0, 1L, 0L)
                Case KappaWeightingScheme.Linear, KappaWeightingScheme.CicchettiAllison
                    Return denominator - distance
                Case Else
                    Return denominator - distance * distance
            End Select
        End Function

        Private Function FitJackknifeInterval(table As Double(,), labels As Object(), weights As Double(,),
                                              observedKappa As Double, progress As IProgressReporter) As ConfidenceIntervalResult
            Dim counts = RoundedPairCounts(table)
            If counts Is Nothing Then
                pComputationNotes.Add("Fractional counts cannot be expanded to pairs for the jackknife. The analytical delta-method interval was used instead.")
                Return ComputeAnalyticalConfidenceInterval(table, weights, observedKappa, pOptions)
            End If

            Dim count = CInt(StatFunc.Sum2D(counts))
            If count < 3 Then
                pComputationNotes.Add("Fewer than three pairs are available for the jackknife. The analytical delta-method interval was used instead.")
                Return ComputeAnalyticalConfidenceInterval(table, weights, observedKappa, pOptions)
            End If

            BuildCategoryIndex(DirectCast(labels.Clone(), Object()))
            Dim omissions = JackknifeKappaChanges(counts, weights, observedKappa, progress)
            If pJackknifeRunInfo.FailedReplicates > 0 Then
                pIntervalUnavailableReason = "Jackknife confidence interval and standard error are unavailable because at least one required leave-one-out kappa is undefined. Select the analytical interval."
                Return UnavailableInterval(observedKappa)
            End If

            pComputationNotes.Add("Confidence interval method = Jackknife.")
            ' Center before averaging so identical binary64 changes have
            ' exactly zero spread, even when their shared value is not dyadic.
            Dim origin = omissions(0)
            Dim centered = Array.ConvertAll(omissions, Function(value) value - origin)
            Dim se = ResamplingJackknife.JackknifeStandardError(centered)
            Dim critical = Global.BESHStatNG.Core.distributions.T_Inv(1.0 - pOptions.Alpha / 2.0, count - 1)
            Return New ConfidenceIntervalResult With {
                .alpha = pOptions.Alpha, .Estimate = observedKappa, .StdErr = se,
                .LowerLimit = observedKappa - critical * se, .UpperLimit = observedKappa + critical * se
            }
        End Function

        Private Function FitBootstrapInterval(table As Double(,), labels As Object(), weights As Double(,),
                                              observedKappa As Double, progress As IProgressReporter,
                                              randomSeed As Integer) As ConfidenceIntervalResult
            Dim bca = pOptions.CiMethod = AgreementCiMethod.BootstrapBCa
            Dim pairs = ExpandTableToPairs(table, labels)
            If pairs Is Nothing OrElse pairs.Item1.Length < 2 Then
                If Not bca Then
                    CoreServices.Errors.LogAndThrow(New InvalidOperationException("Bootstrap confidence interval requires paired item-level data or an integer-valued contingency table that can be expanded to pairs."))
                End If
                pIntervalUnavailableReason = "BCa confidence interval is unavailable without at least two complete pairs or an integer-valued table. Select the analytical interval."
                Return UnavailableInterval(observedKappa)
            End If

            Dim opts As New BootstrapOptions With {
                .Alpha = pOptions.Alpha, .Replicates = pOptions.BootstrapReplicates, .RandomSeed = randomSeed
            }
            Dim context = ResamplingBootstrap.CreateBootstrapContext(opts, If(bca, "Weighted kappa bootstrap BCa", "Weighted kappa bootstrap"))
            Dim attempts = context.Info.ReplicatesRequested
            Dim values As New List(Of Double)(attempts)
            Dim observedCounts = BuildConfusionMatrixFromPairs(pairs.Item1, pairs.Item2, labels).Table
            Dim exactRanks = bca AndAlso pOptions.Weighting <> KappaWeightingScheme.Custom
            Dim observedRatio As (Numerator As BigInteger, Denominator As BigInteger)
            If exactRanks Then observedRatio = CalculateStandardMoments(observedCounts).KappaRatio()
            Dim resamplingPoint = ComputeKappaMetrics(observedCounts, weights).Kappa
            Dim less = 0, tied = 0, completed = 0
            If progress IsNot Nothing Then progress.Report(0)
            For Each indices In ResamplingBootstrap.BootstrapIndices(pairs.Item1.Length, attempts, context.Rng)
                Dim resampled = ResamplingBootstrap.TakeByIndices(Of Object, Object)(pairs.Item1, pairs.Item2, indices)
                Dim built = BuildConfusionMatrixFromPairs(resampled.Values1, resampled.Values2, labels)
                Dim value = ComputeKappaMetrics(built.Table, weights, allowUndefined:=True).Kappa
                If IsFinite(value) Then
                    values.Add(value)
                    If bca Then
                        Dim comparison = value.CompareTo(resamplingPoint)
                        If exactRanks Then
                            Dim ratio = CalculateStandardMoments(built.Table).KappaRatio()
                            comparison = (ratio.Numerator * observedRatio.Denominator).CompareTo(observedRatio.Numerator * ratio.Denominator)
                        End If
                        If comparison < 0 Then less += 1
                        If comparison = 0 Then tied += 1
                    End If
                End If
                completed += 1
                ReportResamplingProgress(progress, completed, attempts)
            Next
            pBootstrapRunInfo = context.Info
            ResamplingCore.CompleteRunInfo(pBootstrapRunInfo, values.Count, completed - values.Count)
            ResamplingCore.AppendNote(pBootstrapRunInfo, $"Bootstrap attempts = {completed}; undefined draws = {pBootstrapRunInfo.FailedReplicates}.")
            If values.Count = 0 Then
                If Not bca Then CoreServices.Errors.LogAndThrow(New InvalidOperationException("Too few successful bootstrap replicates were obtained (0 < 1)."))
                pIntervalUnavailableReason = "BCa confidence interval is unavailable because no bootstrap draw has an estimable kappa. Select the analytical interval."
                Return UnavailableInterval(observedKappa)
            End If

            Dim bootstrap As New ScalarResamplingResult With {
                .ObservedStatistic = observedKappa, .RunInfo = pBootstrapRunInfo,
                .ResampledStatistics = values.ToArray(), .StatisticLabel = "Weighted kappa"
            }
            If Not bca Then
                pComputationNotes.Add("Confidence interval method = Bootstrap percentile.")
                Return bootstrap.ToPercentileConfidenceInterval(pOptions.Alpha)
            End If

            Dim se = If(values.Count > 1, bootstrap.StdDevResampledStatistic(), Double.NaN)
            ' The jackknife shares the resampling table and categories and does not advance the bootstrap RNG.
            Dim omissions = JackknifeKappaChanges(observedCounts, weights, resamplingPoint, Nothing)
            pComputationNotes.Add($"BCa bootstrap ranks below estimate = {less}; tied with estimate = {tied}.")
            If pJackknifeRunInfo.FailedReplicates > 0 Then
                pIntervalUnavailableReason = "BCa confidence interval is unavailable because at least one required leave-one-out kappa is undefined. Select the analytical or bootstrap percentile interval."
                Return UnavailableInterval(observedKappa, se)
            End If
            If less = 0 OrElse less = values.Count Then
                pIntervalUnavailableReason = "BCa confidence interval is unavailable because the strict bootstrap bias correction is undefined. Select the analytical or bootstrap percentile interval."
                Return UnavailableInterval(observedKappa, se)
            End If

            Dim lowerOmission = omissions.Min()
            Dim spread = omissions.Max() - lowerOmission
            If Not IsFinite(spread) OrElse spread <= 0.0 Then
                pIntervalUnavailableReason = "BCa confidence interval is unavailable because the leave-one-out estimates do not identify acceleration. Select the analytical or bootstrap percentile interval."
                Return UnavailableInterval(observedKappa, se)
            End If
            Dim scaled = Array.ConvertAll(omissions, Function(value) (value - lowerOmission) / spread)
            Dim acceleration = ResamplingResults.ComputeBcaAcceleration(scaled)
            Dim bias = Global.BESHStatNG.Core.distributions.NormSInv(less / CDbl(values.Count))
            Dim lowerZ = bias + Global.BESHStatNG.Core.distributions.NormSInv(pOptions.Alpha / 2.0)
            Dim upperZ = bias + Global.BESHStatNG.Core.distributions.NormSInv(1.0 - pOptions.Alpha / 2.0)
            If Not IsFinite(bias) OrElse Not IsFinite(acceleration) OrElse
                1.0 - acceleration * lowerZ <= 0.0 OrElse 1.0 - acceleration * upperZ <= 0.0 Then
                pIntervalUnavailableReason = "BCa confidence interval is unavailable because the adjusted quantiles are undefined. Select the analytical or bootstrap percentile interval."
                Return UnavailableInterval(observedKappa, se)
            End If
            Dim lower = AdjustedBcaProbability(bias, acceleration, lowerZ)
            Dim upper = AdjustedBcaProbability(bias, acceleration, upperZ)
            Dim sorted = bootstrap.SortedResampledStatistics()
            pComputationNotes.Add("Confidence interval method = Bootstrap BCa.")
            Return bootstrap.ToConfidenceIntervalResult(pOptions.Alpha,
                ResamplingResults.QuantileSorted(sorted, lower), ResamplingResults.QuantileSorted(sorted, upper), se)
        End Function

        Private Shared Function AdjustedBcaProbability(bias As Double, acceleration As Double, score As Double) As Double
            Dim adjusted = bias + score / (1.0 - acceleration * score)
            Dim tail = AgreementHelpers.TwoSidedNormalProbability(adjusted) / 2.0
            Return If(adjusted < 0.0, tail, 1.0 - tail)
        End Function

        Private Function JackknifeKappaChanges(counts As Double(,), weights As Double(,), observed As Double,
                                               progress As IProgressReporter) As Double()
            Dim n = CInt(StatFunc.Sum2D(counts))
            Dim changes As New List(Of Double)(n)
            Dim failed = 0, completed = 0
            Dim exact = pOptions.Weighting <> KappaWeightingScheme.Custom
            Dim observedRatio As (Numerator As BigInteger, Denominator As BigInteger)
            If exact Then observedRatio = CalculateStandardMoments(counts).KappaRatio()
            pJackknifeRunInfo = ResamplingCore.CreateRunInfo("Weighted kappa jackknife", n, Integer.MinValue, pOptions.Alpha)
            If progress IsNot Nothing Then progress.Report(0)
            ' Items in the same confusion cell give identical omissions. Count each omitted item.
            For i = 0 To counts.GetLength(0) - 1
                For j = 0 To counts.GetLength(1) - 1
                    Dim multiplicity = CInt(counts(i, j))
                    If multiplicity = 0 Then Continue For

                    counts(i, j) -= 1.0
                    Dim value = If(n >= 3, ComputeKappaMetrics(counts, weights, allowUndefined:=True).Kappa, Double.NaN)
                    If IsFinite(value) Then
                        Dim change = value - observed
                        If exact Then
                            Dim ratio = CalculateStandardMoments(counts).KappaRatio()
                            change = CDbl(ratio.Numerator * observedRatio.Denominator - observedRatio.Numerator * ratio.Denominator) /
                                CDbl(ratio.Denominator * observedRatio.Denominator)
                        End If
                        For item = 1 To multiplicity
                            changes.Add(change)
                        Next
                    Else
                        failed += multiplicity
                    End If
                    counts(i, j) += 1.0
                    completed += multiplicity
                    ReportResamplingProgress(progress, completed, n)
                Next
            Next
            ResamplingCore.CompleteRunInfo(pJackknifeRunInfo, changes.Count, failed)
            ResamplingCore.AppendNote(pJackknifeRunInfo, $"Jackknife omissions attempted = {completed}; undefined omissions = {failed}.")
            Return changes.ToArray()
        End Function

        Private Function UnavailableInterval(observedKappa As Double, Optional se As Double = Double.NaN) As ConfidenceIntervalResult
            Return New ConfidenceIntervalResult With {.Estimate = observedKappa, .alpha = pOptions.Alpha, .StdErr = se,
                .LowerLimit = Double.NaN, .UpperLimit = Double.NaN}
        End Function

        Private Shared Sub ReportResamplingProgress(progress As IProgressReporter, completed As Integer, total As Integer)
            If progress IsNot Nothing Then progress.Report(CInt(Math.Round(100.0 * completed / total)))
        End Sub

        Private Shared Function RoundedPairCounts(table As Double(,)) As Double(,)
            Dim counts(table.GetLength(0) - 1, table.GetLength(1) - 1) As Double
            For i = 0 To table.GetLength(0) - 1
                For j = 0 To table.GetLength(1) - 1
                    Dim rounded = Math.Round(table(i, j))
                    If Math.Abs(table(i, j) - rounded) > 0.000000001 Then Return Nothing
                    counts(i, j) = rounded
                Next
            Next
            Return counts
        End Function

        Private Function ExpandTableToPairs(table As Double(,), labels As Object()) As Tuple(Of Object(), Object())
            Dim n As Integer = Convert.ToInt32(Math.Round(StatFunc.Sum2D(table)))
            If n <= 0 Then Return Nothing

            For i As Integer = 0 To table.GetLength(0) - 1
                For j As Integer = 0 To table.GetLength(1) - 1
                    Dim rounded As Double = Math.Round(table(i, j))
                    If Math.Abs(table(i, j) - rounded) > 0.000000001 Then Return Nothing
                Next
            Next

            Dim r1 As New List(Of Object)(n)
            Dim r2 As New List(Of Object)(n)
            For i As Integer = 0 To table.GetLength(0) - 1
                For j As Integer = 0 To table.GetLength(1) - 1
                    Dim count As Integer = Convert.ToInt32(Math.Round(table(i, j)))
                    For c As Integer = 1 To count
                        r1.Add(labels(i))
                        r2.Add(labels(j))
                    Next
                Next
            Next

            Return Tuple.Create(r1.ToArray(), r2.ToArray())
        End Function

        Private Function ComputeHypothesisTest(kappa As Double, se As Double) As TestResult
            Dim out As New TestResult
            If Not IsFinite(se) OrElse se <= 0.0 Then
                out.TestStatistics1 = Double.NaN
                out.Pvalue = Double.NaN
                out.strSpecialInformation = If(se = 0.0,
                    "The approximate Wald test is unavailable because the kappa standard error is zero.",
                    "The approximate Wald test is unavailable because the kappa standard error is undefined.")
                Return out
            End If

            Dim z As Double = kappa / se
            out.TestStatistics1 = If(IsFinite(z), z, Double.NaN)
            out.Pvalue = If(IsFinite(z), AgreementHelpers.TwoSidedNormalProbability(z), Double.NaN)
            If Not IsFinite(z) Then out.strSpecialInformation = "The approximate Wald test is unavailable because the z statistic is not finite."
            Return out
        End Function

        Private Shared Function IsFinite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        Private Function MatrixToProbabilities(table As Double(,), n As Double) As Double(,)
            Return Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(table, Convert.ToDouble(n))
        End Function

        Private Function RowMarginals(probs As Double(,)) As Double()
            Dim k As Integer = probs.GetLength(0)
            Dim out(k - 1) As Double
            For i As Integer = 0 To k - 1
                For j As Integer = 0 To k - 1
                    out(i) += probs(i, j)
                Next
            Next
            Return out
        End Function

        Private Function ColumnMarginals(probs As Double(,)) As Double()
            Dim k As Integer = probs.GetLength(0)
            Dim out(k - 1) As Double
            For j As Integer = 0 To k - 1
                For i As Integer = 0 To k - 1
                    out(j) += probs(i, j)
                Next
            Next
            Return out
        End Function

        Private Shared Function ConvertCategoriesToStrings(categories As Object()) As String()
            If categories Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(categories)))

            Dim headers(categories.Length - 1) As String
            For i As Integer = 0 To categories.Length - 1
                Dim value As Object = categories(i)
                If value Is Nothing OrElse Convert.IsDBNull(value) Then
                    headers(i) = String.Empty
                ElseIf TypeOf value Is IFormattable Then
                    headers(i) = DirectCast(value, IFormattable).ToString(Nothing, Globalization.CultureInfo.InvariantCulture)
                Else
                    headers(i) = Convert.ToString(value, Globalization.CultureInfo.InvariantCulture)
                End If
            Next
            Return headers
        End Function

    End Class

End Namespace
