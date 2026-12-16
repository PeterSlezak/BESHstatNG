Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.Resampling

Namespace Agreement

    ''' <summary>
    ''' Fits classical and generalized weighted Deming regression for method-comparison studies.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' This class unifies the legacy constant-λ Deming workflow and the newer generalized weighted workflow in one
    ''' back-end object so the front end can call a single implementation.
    ''' </para>
    ''' <para>
    ''' Supported variance models are:
    ''' </para>
    ''' <list type="bullet">
    '''   <item><description><see cref="DemingVarianceModel.ConstantLambda"/>: classical Deming regression with a constant error ratio λ = σx² / σy².</description></item>
    '''   <item><description><see cref="DemingVarianceModel.KnownPointwiseSD"/>: weighted Deming/York-style regression using per-observation standard deviations for both methods.</description></item>
    '''   <item><description><see cref="DemingVarianceModel.ConstantCV"/>: weighted Deming regression under constant coefficients of variation for both methods.</description></item>
    ''' </list>
    ''' <para>
    ''' For the classical constant-λ model with intercept, this class preserves the legacy Deming point estimate,
    ''' closed-form analytical confidence interval, MCR/Linnet analytical interval, and jackknife interval behavior.
    ''' For generalized weighted models it uses a York-style iterative fit and supports jackknife and percentile-bootstrap
    ''' confidence intervals in this first implementation.
    ''' </para>
    ''' </remarks>
    Public Class WeightedDemingRegression

        Private Const DEFAULT_MAX_ITER As Integer = 200
        Private Const DEFAULT_TOLERANCE As Double = 0.000000000001
        Private Const DEFAULT_SD_FLOOR As Double = 0.000000000001

        Private ReadOnly pRawReference As Double()
        Private ReadOnly pRawTest As Double()
        Private ReadOnly pVarX As String
        Private ReadOnly pVarY As String

        Private pOptions As DemingOptions
        Private pResult As MethodComparisonFitResult = Nothing
        Private pInterceptSE As Double = Double.NaN
        Private pSlopeSE As Double = Double.NaN
        Private pCItype As String = String.Empty
        Private pBootstrapDiagnostics As DemingResamplingDiagnostics
        Private pIntervalUnavailableReason As String
        Private pJackknifeRunInfo As ResamplingRunInfo = Nothing
        Friend Property FitCancellation As Threading.CancellationToken

        Friend ReadOnly Property FittedBootstrapSeed As Integer?
            Get
                If Not pIsFitted OrElse pBootstrapDiagnostics Is Nothing Then Return Nothing
                Return pBootstrapDiagnostics.SeedUsed
            End Get
        End Property
        Friend ReadOnly Property FittedResamplingDiagnostics As DemingResamplingDiagnostics
            Get
                Return If(pIsFitted, pBootstrapDiagnostics, Nothing)
            End Get
        End Property

        Friend ReadOnly Property IntervalUnavailableReason As String
            Get
                Return If(pIsFitted, pIntervalUnavailableReason, Nothing)
            End Get
        End Property

        Private pFilteredReference As Double() = Nothing
        Private pFilteredTest As Double() = Nothing
        Private pKeptPairIndices As Integer() = Nothing
        Private pDroppedPairCount As Integer = 0
        Private pIsFitted As Boolean = False
        Private ReadOnly pComputationNotes As New List(Of String)

        ''' <summary>
        ''' Initializes a new weighted/generalized Deming-regression object.
        ''' </summary>
        ''' <param name="dataX">Numeric measurements from the reference method.</param>
        ''' <param name="dataY">Numeric measurements from the test method.</param>
        ''' <param name="varX">Display label for the reference method.</param>
        ''' <param name="varY">Display label for the test method.</param>
        ''' <param name="opts">
        ''' Optional Deming options. If <c>Nothing</c>, a default <see cref="DemingOptions"/> instance is created.
        ''' </param>
        ''' <remarks>
        ''' The constructor validates only the basic paired-array structure. Pairwise finite-case filtering and
        ''' variance-model-specific validation are performed during fitting.
        ''' </remarks>
        Public Sub New(dataX As Double(),
                       dataY As Double(),
                       varX As String,
                       varY As String,
                       Optional opts As DemingOptions = Nothing)

            If dataX Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(dataX)))
            If dataY Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(dataY)))
            If dataX.Length <> dataY.Length Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("Reference and test arrays must have the same length."))
            End If
            If dataX.Length < 3 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("At least 3 paired observations are required for Deming regression."))
            End If

            Me.pRawReference = DirectCast(dataX.Clone(), Double())
            Me.pRawTest = DirectCast(dataY.Clone(), Double())
            Me.pVarX = If(String.IsNullOrWhiteSpace(varX), "Reference", varX.Trim())
            Me.pVarY = If(String.IsNullOrWhiteSpace(varY), "Test", varY.Trim())
            Me.pOptions = If(opts, New DemingOptions())
            ValidateOptions(Me.pOptions)
        End Sub

        ''' <summary>
        ''' Gets or sets the option object controlling the weighted Deming fit.
        ''' </summary>
        ''' <remarks>
        ''' Assigning a new options object invalidates any previously fitted result.
        ''' </remarks>
        Public Property Options As DemingOptions
            Get
                Return Me.pOptions
            End Get
            Set(value As DemingOptions)
                If value Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(value)))
                ValidateOptions(value)
                Me.pOptions = value
                InvalidateFit()
            End Set
        End Property

        ''' <summary>
        ''' Gets or sets the two-sided significance level used to build reported confidence intervals.
        ''' </summary>
        ''' <remarks>
        ''' This legacy-style alias maps directly to <see cref="DemingOptions.Alpha"/>.
        ''' </remarks>
        Public Property alpha As Double
            Get
                Return Me.pOptions.Alpha
            End Get
            Set(value As Double)
                Me.pOptions.Alpha = value
                ValidateOptions(Me.pOptions)
                InvalidateFit()
            End Set
        End Property

        ''' <summary>
        ''' Gets or sets the constant Deming error ratio λ = σx² / σy².
        ''' </summary>
        ''' <remarks>
        ''' Setting this property forces <see cref="DemingOptions.VarianceModel"/> to
        ''' <see cref="DemingVarianceModel.ConstantLambda"/>.
        ''' </remarks>
        Public Property Lambda As Double
            Get
                Return Me.pOptions.Lambda
            End Get
            Set(value As Double)
                Me.pOptions.Lambda = value
                Me.pOptions.VarianceModel = DemingVarianceModel.ConstantLambda
                ValidateOptions(Me.pOptions)
                InvalidateFit()
            End Set
        End Property

        ''' <summary>
        ''' Gets the most recently fitted result object.
        ''' </summary>
        Public ReadOnly Property Result As MethodComparisonFitResult
            Get
                Return Me.pResult
            End Get
        End Property

        Friend Function PairInput() As (Reference As Double(), Test As Double(), ReferenceName As String, TestName As String)
            Return (DirectCast(pRawReference.Clone(), Double()), DirectCast(pRawTest.Clone(), Double()), pVarX, pVarY)
        End Function

        ''' <summary>
        ''' Gets the most recently computed confidence interval for the intercept.
        ''' </summary>
        Public ReadOnly Property InterceptCI As ConfidenceIntervalResult
            Get
                Return If(Me.pResult Is Nothing, Nothing, Me.pResult.InterceptCI)
            End Get
        End Property

        ''' <summary>
        ''' Gets the most recently computed confidence interval for the slope.
        ''' </summary>
        Public ReadOnly Property SlopeCI As ConfidenceIntervalResult
            Get
                Return If(Me.pResult Is Nothing, Nothing, Me.pResult.SlopeCI)
            End Get
        End Property

        ''' <summary>
        ''' Gets the most recently computed standard error of the intercept.
        ''' </summary>
        Public ReadOnly Property InterceptSE As Double
            Get
                Return Me.pInterceptSE
            End Get
        End Property

        ''' <summary>
        ''' Gets the most recently computed standard error of the slope.
        ''' </summary>
        Public ReadOnly Property SlopeSE As Double
            Get
                Return Me.pSlopeSE
            End Get
        End Property

        ''' <summary>
        ''' Computes the Deming point estimate only.
        ''' </summary>
        ''' <returns>
        ''' A tuple containing the fitted intercept and slope.
        ''' </returns>
        Public Function FitPointEstimate() As (Intercept As Double, Slope As Double)
            PrepareFilteredData()
            Dim sd = BuildObservationStandardDeviationsForCurrentData()
            Return ComputeWeightedDemingPointEstimate(Me.pFilteredReference, Me.pFilteredTest, sd.SDx, sd.SDy, Me.pOptions)
        End Function

        ''' <summary>Completes the existing point estimator for a caller withholding unsupported uncertainty.</summary>
        Friend Sub FitPointForInspection(reason As String)
            FitCancellation.ThrowIfCancellationRequested()
            ResetNotes()
            Dim estimate = FitPointEstimate()
            pCItype = "Unavailable"
            pComputationNotes.Add(reason)
            FinalizeFitResult(New MethodComparisonFitResult With {
                .InterceptCI = PointInterval(estimate.Intercept),
                .SlopeCI = PointInterval(estimate.Slope),
                .ResidualSD = ComputeOrthogonalResidualSD(pFilteredReference, pFilteredTest, estimate.Intercept, estimate.Slope)})
        End Sub

        Private Function PointInterval(estimate As Double) As ConfidenceIntervalResult
            Return New ConfidenceIntervalResult With {.Estimate = estimate, .alpha = pOptions.Alpha,
                .LowerLimit = Double.NaN, .UpperLimit = Double.NaN, .StdErr = Double.NaN}
        End Function

        ''' <summary>
        ''' Fits weighted/generalized Deming regression using the confidence-interval method configured in <see cref="Options"/>.
        ''' </summary>
        ''' <returns>
        ''' A populated <see cref="MethodComparisonFitResult"/> instance.
        ''' </returns>
        Public Function Fit(Optional progress As IProgressReporter = Nothing,
                            Optional randomSeed As Integer = Integer.MinValue) As MethodComparisonFitResult
            If Me.pIsFitted AndAlso Me.pResult IsNot Nothing Then Return Me.pResult

            PrepareFilteredData()
            ValidateOptions(Me.pOptions)
            ResetNotes()

            Dim sd = BuildObservationStandardDeviationsForCurrentData()
            Dim interceptRoundoffScale As Double
            Dim pointFit = ComputeWeightedDemingPointEstimate(Me.pFilteredReference, Me.pFilteredTest, sd.SDx, sd.SDy, Me.pOptions, interceptRoundoffScale)
            Dim res As MethodComparisonFitResult

            Select Case Me.pOptions.CiMethod
                Case AgreementCiMethod.Analytical
                    res = FitAnalyticalCore(Me.pFilteredReference, Me.pFilteredTest, sd.SDx, sd.SDy, pointFit)
                Case AgreementCiMethod.Jackknife
                    res = FitJackknifeCore(Me.pFilteredReference, Me.pFilteredTest, sd.SDx, sd.SDy, pointFit)
                Case AgreementCiMethod.BootstrapPercentile, AgreementCiMethod.BootstrapBCa
                    res = FitBootstrapCore(Me.pFilteredReference, Me.pFilteredTest, sd.SDx, sd.SDy, pointFit, interceptRoundoffScale, progress, randomSeed)
                Case Else
                    CoreServices.Errors.LogAndThrow(New NotSupportedException($"Unsupported CI method: {Me.pOptions.CiMethod}."))
                    Return Nothing
            End Select

            Return FinalizeFitResult(res)
        End Function

        ''' <summary>
        ''' Fits Deming regression and returns jackknife confidence intervals.
        ''' </summary>
        ''' <param name="dfForTCrit">
        ''' Optional degrees of freedom used for the t critical value. If omitted, <c>n - 2</c> is used.
        ''' </param>
        ''' <returns>
        ''' A tuple containing the intercept and slope confidence intervals.
        ''' </returns>
        Public Overloads Function FitJackknifeCI(Optional dfForTCrit As Integer? = Nothing) As (InterceptCI As ConfidenceIntervalResult, SlopeCI As ConfidenceIntervalResult)
            PrepareFilteredData()
            ValidateOptions(Me.pOptions)
            ResetNotes()

            Dim sd = BuildObservationStandardDeviationsForCurrentData()
            Dim pointFit = ComputeWeightedDemingPointEstimate(Me.pFilteredReference, Me.pFilteredTest, sd.SDx, sd.SDy, Me.pOptions)
            Dim res = FitJackknifeCore(Me.pFilteredReference, Me.pFilteredTest, sd.SDx, sd.SDy, pointFit, dfForTCrit)
            FinalizeFitResult(res)
            Return (res.InterceptCI, res.SlopeCI)
        End Function

        ''' <summary>
        ''' Computes classical closed-form analytical confidence intervals for constant-λ Deming regression.
        ''' </summary>
        ''' <returns>
        ''' A tuple containing the intercept and slope confidence intervals.
        ''' </returns>
        ''' <remarks>
        ''' For generalized weighted variance models the implementation falls back to the jackknife engine and records that choice in the notes.
        ''' </remarks>
        Public Function DemingAnalyticalCI() As (InterceptCI As ConfidenceIntervalResult, SlopeCI As ConfidenceIntervalResult)
            PrepareFilteredData()
            ValidateOptions(Me.pOptions)
            ResetNotes()

            Dim sd = BuildObservationStandardDeviationsForCurrentData()
            Dim pointFit = ComputeWeightedDemingPointEstimate(Me.pFilteredReference, Me.pFilteredTest, sd.SDx, sd.SDy, Me.pOptions)
            Dim res = FitAnalyticalCore(Me.pFilteredReference, Me.pFilteredTest, sd.SDx, sd.SDy, pointFit)
            FinalizeFitResult(res)
            Return (res.InterceptCI, res.SlopeCI)
        End Function

        ''' <summary>
        ''' Computes MCR/Linnet analytical confidence intervals for constant-λ Deming regression.
        ''' </summary>
        ''' <returns>
        ''' A tuple containing the intercept and slope confidence intervals.
        ''' </returns>
        ''' <remarks>
        ''' For generalized weighted variance models the implementation falls back to the jackknife engine and records that choice in the notes.
        ''' </remarks>
        Public Function DemingAnalyticalCI_MCR() As (InterceptCI As ConfidenceIntervalResult, SlopeCI As ConfidenceIntervalResult)
            PrepareFilteredData()
            ValidateOptions(Me.pOptions)
            ResetNotes()

            Dim sd = BuildObservationStandardDeviationsForCurrentData()
            Dim pointFit = ComputeWeightedDemingPointEstimate(Me.pFilteredReference, Me.pFilteredTest, sd.SDx, sd.SDy, Me.pOptions)
            Dim res = FitAnalyticalMcrCore(Me.pFilteredReference, Me.pFilteredTest, sd.SDx, sd.SDy, pointFit)
            FinalizeFitResult(res)
            Return (res.InterceptCI, res.SlopeCI)
        End Function

        ''' <summary>
        ''' Builds formatted result tables for worksheet output.
        ''' </summary>
        ''' <returns>
        ''' A list of <see cref="ResultTable"/> instances summarizing the fitted Deming analysis.
        ''' </returns>
        Public Function wrapResults() As List(Of ResultTable)
            If Not Me.pIsFitted OrElse Me.pResult Is Nothing Then Me.Fit()

            Dim out As New List(Of ResultTable)

            Dim t As New ResultTable
            t.AddTitle("Method Comparison Regression")
            Dim tmp = {{"Reference method", Me.pVarX},
                        {"Test method", Me.pVarY},
                        {"Number of valid data pairs", Me.pFilteredReference.Length},
                        {"Dropped non-finite pairs", Me.pDroppedPairCount},
                        {"Variance model", Me.pOptions.VarianceModel.ToString()},
                        {"Fit intercept", Me.pOptions.FitIntercept},
                        {"CI method", Me.pOptions.CiMethod.ToString()}}

            Select Case Me.pOptions.VarianceModel
                Case DemingVarianceModel.ConstantLambda
                    tmp = AppendRows(tmp, {{"Error ratio (λ = σx² / σy²)", Me.pOptions.Lambda}})

                Case DemingVarianceModel.ConstantCV
                    tmp = AppendRows(tmp,
                                                       {{"Reference CV", Me.pOptions.CVx},
                                                        {"Test CV", Me.pOptions.CVy}})

                Case DemingVarianceModel.KnownPointwiseSD
                    tmp = AppendRows(tmp, {{"Pointwise SD model", "Provided per observation"}})

            End Select
            t.SetBody(tmp)
            out.Add(t)

            t = New ResultTable
            t.AddTitle(Me.pResult.MethodName)
            t.SetBody({
                {Me.pResult.SlopeCI.Estimate, Me.pResult.SlopeCI.strConfidenceInterval(CIformat.LL_to_UL), "Proportional differences"},
                {Me.pResult.InterceptCI.Estimate, Me.pResult.InterceptCI.strConfidenceInterval(CIformat.LL_to_UL), If(pOptions.FitIntercept, "Systematic differences", "Fixed at zero")}
            })
            t.AddHeaderLeftRow({"Slope", "Intercept"})
            t.AddHeaderTopRow({"Estimate", Me.pResult.SlopeCI.CIlabel, "Meaning"})
            If Not String.IsNullOrWhiteSpace(Me.pCItype) Then t.AddFootnote($"SE/CI type = {Me.pCItype}")
            If Not String.IsNullOrWhiteSpace(Me.pResult.Notes) Then t.AddFootnote(Me.pResult.Notes)
            out.Add(t)

            t = New ResultTable
            t.AddTitle("Fit Diagnostics")
            t.SetBody({
                {"Orthogonal residual SD", Me.pResult.ResidualSD}
            })
            out.Add(t)

            Return out
        End Function

        ''' <summary>
        ''' Adds a scatter plot with fitted regression line and identity line to the supplied worksheet.
        ''' </summary>
        ''' <param name="ws">Target Excel worksheet.</param>
        Friend Function GetPlotData() As DemingPlotData
            If Not Me.pIsFitted OrElse Me.pResult Is Nothing Then Me.Fit()
            Return GetFittedPlotData()
        End Function

        Friend Function GetFittedPlotData() As DemingPlotData
            If Not pIsFitted OrElse pResult Is Nothing Then Throw New InvalidOperationException("Deming regression has not completed.")

            Return New DemingPlotData With {
                 .XValues = DirectCast(Me.pFilteredReference.Clone(), Double()),
                 .YValues = DirectCast(Me.pFilteredTest.Clone(), Double()),
                 .XName = Me.pVarX,
                 .YName = Me.pVarY,
                 .Title = Me.BuildMethodName(),
                 .MinX = Me.pFilteredReference.Min(),
                 .MaxX = Me.pFilteredReference.Max(),
                 .Intercept = Me.pResult.InterceptCI.Estimate,
                 .Slope = Me.pResult.SlopeCI.Estimate
            }
        End Function

        ''' <summary>
        ''' Computes York-style weighted errors-in-variables coefficients from paired data and observation-level standard deviations.
        ''' </summary>
        ''' <param name="x">Reference-method measurements.</param>
        ''' <param name="y">Test-method measurements.</param>
        ''' <param name="sdX">Observation-level standard deviations for the reference method.</param>
        ''' <param name="sdY">Observation-level standard deviations for the test method.</param>
        ''' <param name="fitIntercept">If <c>True</c>, fit <c>y = a + b x</c>; otherwise fit through the origin.</param>
        ''' <param name="maxIterations">Maximum number of fixed-point iterations.</param>
        ''' <param name="tolerance">Relative tolerance used for slope convergence.</param>
        ''' <returns>
        ''' A tuple containing the fitted intercept and slope.
        ''' </returns>
        Friend Shared Function ComputeYorkWeightedCoefficients(x As Double(),
                                                               y As Double(),
                                                               sdX As Double(),
                                                               sdY As Double(),
                                                               Optional fitIntercept As Boolean = True,
                                                               Optional maxIterations As Integer = DEFAULT_MAX_ITER,
                                                               Optional tolerance As Double = DEFAULT_TOLERANCE,
                                                               Optional cancellation As Threading.CancellationToken = Nothing,
                                                               Optional ByRef interceptRoundoffScale As Double = 0.0R) As (Intercept As Double, Slope As Double)
            ValidateCoreInputs(x, y, sdX, sdY)
            interceptRoundoffScale = 0.0R
            If Not fitIntercept Then Return (0.0R, DemingOriginObjective.Slope(x, y, sdX, sdY, cancellation))

            Dim wx(x.Length - 1) As Double
            Dim wy(y.Length - 1) As Double
            For i As Integer = 0 To x.Length - 1
                wx(i) = 1.0 / (sdX(i) * sdX(i))
                wy(i) = 1.0 / (sdY(i) * sdY(i))
            Next

            Dim slope As Double = InitialSlopeGuess(x, y)
            If Double.IsNaN(slope) OrElse Double.IsInfinity(slope) Then slope = 1.0

            For iter As Integer = 1 To maxIterations
                cancellation.ThrowIfCancellationRequested()
                Dim w(x.Length - 1) As Double
                For i As Integer = 0 To x.Length - 1
                    Dim denom As Double = wx(i) + (slope * slope * wy(i))
                    If denom <= 0.0 OrElse Double.IsNaN(denom) OrElse Double.IsInfinity(denom) Then
                        CoreServices.Errors.LogAndThrow(New InvalidOperationException("Invalid York weight denominator encountered."))
                    End If
                    w(i) = (wx(i) * wy(i)) / denom
                Next

                Dim xBar As Double = WeightedMean(x, w)
                Dim yBar As Double = WeightedMean(y, w)
                Dim num As Double = 0.0
                Dim den As Double = 0.0
                For i As Integer = 0 To x.Length - 1
                    Dim ui As Double = x(i) - xBar
                    Dim vi As Double = y(i) - yBar
                    Dim betaI As Double = w(i) * (ui / wy(i) + slope * vi / wx(i))
                    num += w(i) * betaI * vi
                    den += w(i) * betaI * ui
                Next
                If den = 0.0 Then CoreServices.Errors.LogAndThrow(New InvalidOperationException("The generalized Deming slope is undefined because the York denominator is zero."))
                Dim slopeNew = num / den

                If Math.Abs(slopeNew - slope) <= tolerance * Math.Max(1.0, Math.Abs(slopeNew)) Then
                    slope = slopeNew
                    Exit For
                End If
                slope = slopeNew

                If iter = maxIterations Then
                    CoreServices.Errors.LogAndThrow(New InvalidOperationException("York weighted Deming iteration did not converge within the configured iteration limit."))
                End If
            Next

            Dim finalWeights(x.Length - 1) As Double
            For i As Integer = 0 To x.Length - 1
                Dim wxi As Double = 1.0 / (sdX(i) * sdX(i))
                Dim wyi As Double = 1.0 / (sdY(i) * sdY(i))
                finalWeights(i) = (wxi * wyi) / (wxi + slope * slope * wyi)
            Next
            Dim testCenter = WeightedMean(y, finalWeights)
            Dim referenceAtCenter = slope * WeightedMean(x, finalWeights)
            interceptRoundoffScale = Math.Max(Math.Abs(testCenter), Math.Abs(referenceAtCenter))
            Return (testCenter - referenceAtCenter, slope)
        End Function

        ''' <summary>
        ''' Builds observation-level standard-deviation arrays implied by the configured variance model.
        ''' </summary>
        ''' <param name="x">Reference-method measurements after finite-pair filtering.</param>
        ''' <param name="y">Test-method measurements after finite-pair filtering.</param>
        ''' <param name="opts">Deming options describing the variance model.</param>
        ''' <returns>
        ''' A tuple containing standard-deviation arrays for the x and y methods.
        ''' </returns>
        Friend Shared Function BuildObservationStandardDeviations(x As Double(),
                                                                  y As Double(),
                                                                  opts As DemingOptions) As (SDx As Double(), SDy As Double())
            If x Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(x)))
            If y Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(y)))
            If opts Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(opts)))
            If x.Length <> y.Length Then CoreServices.Errors.LogAndThrow(New ArgumentException("x and y must have the same length."))

            Dim n As Integer = x.Length
            Dim sx(n - 1) As Double
            Dim sy(n - 1) As Double

            Select Case opts.VarianceModel
                Case DemingVarianceModel.ConstantLambda
                    If opts.Lambda <= 0.0 OrElse Double.IsNaN(opts.Lambda) OrElse Double.IsInfinity(opts.Lambda) Then
                        CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(opts.Lambda), "Lambda must be finite and > 0."))
                    End If
                    Dim sdXConst As Double = Math.Sqrt(opts.Lambda)
                    For i As Integer = 0 To n - 1
                        sx(i) = sdXConst
                        sy(i) = 1.0
                    Next

                Case DemingVarianceModel.KnownPointwiseSD
                    If opts.SDx Is Nothing OrElse opts.SDy Is Nothing Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException("KnownPointwiseSD requires both SDx and SDy arrays."))
                    End If
                    If opts.SDx.Length <> n OrElse opts.SDy.Length <> n Then
                        CoreServices.Errors.LogAndThrow(New ArgumentException("SDx and SDy must have the same length as x and y."))
                    End If
                    For i As Integer = 0 To n - 1
                        sx(i) = SanitizeStandardDeviation(opts.SDx(i))
                        sy(i) = SanitizeStandardDeviation(opts.SDy(i))
                    Next

                Case DemingVarianceModel.ConstantCV
                    If opts.CVx <= 0.0 OrElse Double.IsNaN(opts.CVx) OrElse Double.IsInfinity(opts.CVx) Then
                        CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(opts.CVx), "CVx must be finite and > 0 for ConstantCV."))
                    End If
                    If opts.CVy <= 0.0 OrElse Double.IsNaN(opts.CVy) OrElse Double.IsInfinity(opts.CVy) Then
                        CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(opts.CVy), "CVy must be finite and > 0 for ConstantCV."))
                    End If
                    For i As Integer = 0 To n - 1
                        sx(i) = Math.Max(Math.Abs(x(i)) * opts.CVx, DEFAULT_SD_FLOOR)
                        sy(i) = Math.Max(Math.Abs(y(i)) * opts.CVy, DEFAULT_SD_FLOOR)
                    Next

                Case Else
                    CoreServices.Errors.LogAndThrow(New NotSupportedException($"Unsupported variance model: {opts.VarianceModel}."))
            End Select

            Return (sx, sy)
        End Function

        Private Function FitAnalyticalCore(x As Double(),
                                           y As Double(),
                                           sdX As Double(),
                                           sdY As Double(),
                                           pointFit As (Intercept As Double, Slope As Double)) As MethodComparisonFitResult
            If Me.pOptions.VarianceModel = DemingVarianceModel.ConstantLambda AndAlso Me.pOptions.FitIntercept Then
                Return FitClassicalAnalyticalClosedFormCore(x, y, pointFit)
            End If

            Me.pComputationNotes.Add("Exact analytical CIs are not yet implemented for the selected generalized variance model; jackknife CI was used instead.")
            Return FitJackknifeCore(x, y, sdX, sdY, pointFit)
        End Function

        Private Function FitAnalyticalMcrCore(x As Double(),
                                              y As Double(),
                                              sdX As Double(),
                                              sdY As Double(),
                                              pointFit As (Intercept As Double, Slope As Double)) As MethodComparisonFitResult
            If Me.pOptions.VarianceModel = DemingVarianceModel.ConstantLambda AndAlso Me.pOptions.FitIntercept Then
                Return FitClassicalAnalyticalMcrCore(x, y, pointFit)
            End If

            Me.pComputationNotes.Add("Linnet/MCR analytical CIs are not yet implemented for the selected generalized variance model; jackknife CI was used instead.")
            Return FitJackknifeCore(x, y, sdX, sdY, pointFit)
        End Function

        Private Function FitJackknifeCore(x As Double(),
                                          y As Double(),
                                          sdXin As Double(),
                                          sdYin As Double(),
                                          pointFit As (Intercept As Double, Slope As Double),
                                          Optional dfForTCrit As Integer? = Nothing) As MethodComparisonFitResult
            Dim jk As VectorResamplingResult = JackknifeDemingResamplingResult(x, y, sdXin, sdYin)
            Me.pJackknifeRunInfo = jk.RunInfo

            Dim jackIntercept As Double() = jk.GetParameterReplicates(0)
            Dim jackSlope As Double() = jk.GetParameterReplicates(1)
            Dim seIntercept As Double = ResamplingJackknife.JackknifeStandardError(jackIntercept)
            Dim seSlope As Double = ResamplingJackknife.JackknifeStandardError(jackSlope)
            Dim df As Integer = If(dfForTCrit.HasValue, dfForTCrit.Value, x.Length - If(pOptions.FitIntercept, 2, 1))
            If df < 1 Then df = 1
            Dim tCrit As Double = Global.BESHStatNG.Core.distributions.T_Inv(1.0 - Me.pOptions.Alpha / 2.0, df)

            Dim interceptCI As New ConfidenceIntervalResult With {
                .Estimate = pointFit.Intercept,
                .alpha = Me.pOptions.Alpha,
                .StdErr = seIntercept,
                .LowerLimit = pointFit.Intercept - tCrit * seIntercept,
                .UpperLimit = pointFit.Intercept + tCrit * seIntercept
            }
            Dim slopeCI As New ConfidenceIntervalResult With {
                .Estimate = pointFit.Slope,
                .alpha = Me.pOptions.Alpha,
                .StdErr = seSlope,
                .LowerLimit = pointFit.Slope - tCrit * seSlope,
                .UpperLimit = pointFit.Slope + tCrit * seSlope
            }

            Me.pInterceptSE = seIntercept
            Me.pSlopeSE = seSlope
            Me.pCItype = "Jackknife"

            Return New MethodComparisonFitResult With {
                .InterceptCI = interceptCI,
                .SlopeCI = slopeCI,
                .MethodName = BuildMethodName(),
                .ResidualSD = ComputeOrthogonalResidualSD(x, y, pointFit.Intercept, pointFit.Slope)
            }
        End Function

        Private Function FitBootstrapCore(x As Double(), y As Double(), sdX As Double(), sdY As Double(),
                                          pointFit As (Intercept As Double, Slope As Double),
                                          observedInterceptRoundoffScale As Double,
                                          Optional progress As IProgressReporter = Nothing,
                                          Optional randomSeed As Integer = Integer.MinValue) As MethodComparisonFitResult
            Dim requested = pOptions.BootstrapReplicates
            Dim n = x.Length
            Dim bootIntercept As New List(Of Double)(requested)
            Dim bootSlope As New List(Of Double)(requested)
            Dim random = CoreServices.AnalysisDefaults.CreateRandomWithResolvedSeed(randomSeed)
            Dim attemptX(n - 1) As Double, attemptY(n - 1) As Double, attemptSdX(n - 1) As Double, attemptSdY(n - 1) As Double
            Dim bca = pOptions.CiMethod = AgreementCiMethod.BootstrapBCa
            Dim interceptRoundoffScales As New List(Of Double)(If(bca AndAlso pOptions.FitIntercept, requested, 0))
            Dim membership = If(bca, BootstrapMembership(x, y, sdX, sdY), Nothing)
            Dim drawCounts = If(bca, New Integer(membership.Counts.Length - 1) {}, Nothing)
            If progress IsNot Nothing Then progress.Report(0)

            For draw = 1 To requested
                FitCancellation.ThrowIfCancellationRequested()
                If bca Then Array.Clear(drawCounts, 0, drawCounts.Length)
                For i = 0 To n - 1
                    Dim index = random.Rng.Next(0, n)
                    attemptX(i) = x(index)
                    attemptY(i) = y(index)
                    attemptSdX(i) = sdX(index)
                    attemptSdY(i) = sdY(index)
                    If bca Then drawCounts(membership.Groups(index)) += 1
                Next
                'Identical paired multisets have exactly the observed coefficients. Preserve
                'that identity so BCa's strict-less rank is independent of summation order.
                Dim drawInterceptScale = observedInterceptRoundoffScale
                Dim estimate = If(bca AndAlso drawCounts.SequenceEqual(membership.Counts),
                    CType(pointFit, (Intercept As Double, Slope As Double)?),
                    TryResample(attemptX, attemptY, attemptSdX, attemptSdY, drawInterceptScale))
                If estimate.HasValue Then
                    bootIntercept.Add(estimate.Value.Intercept)
                    bootSlope.Add(estimate.Value.Slope)
                    If bca AndAlso pOptions.FitIntercept Then interceptRoundoffScales.Add(drawInterceptScale)
                End If
                If progress IsNot Nothing Then progress.Report(Convert.ToInt32(Math.Round(100.0R * draw / requested)))
            Next

            pCItype = If(bca, "Bootstrap BCa", "Bootstrap percentile")
            If bca Then pComputationNotes.Add("SE / CI type = Bootstrap BCa.")
            Dim reason As String = Nothing
            Dim jackknifeAttempted = 0, jackknifeUsable = 0
            Dim slope As ConfidenceIntervalResult = Nothing, intercept As ConfidenceIntervalResult = PointInterval(0.0R)
            If Not DemingResamplingDiagnostics.MeetsBootstrapThreshold(bootSlope.Count, requested) Then
                reason = "The bootstrap requires at least 200 usable draws and at least 90% usable draws. Increase the requested count or review the fitted design."
            ElseIf bca Then
                Dim jackIntercept As New List(Of Double)(n)
                Dim jackSlope As New List(Of Double)(n)
                For i = 0 To n - 1
                    FitCancellation.ThrowIfCancellationRequested()
                    Dim estimate = TryResample(ExcludeIndex(x, i), ExcludeIndex(y, i), ExcludeIndex(sdX, i), ExcludeIndex(sdY, i))
                    If estimate.HasValue Then
                        jackIntercept.Add(estimate.Value.Intercept)
                        jackSlope.Add(estimate.Value.Slope)
                    End If
                Next
                jackknifeAttempted = n
                jackknifeUsable = jackSlope.Count
                If jackknifeUsable = jackknifeAttempted Then
                    slope = BcaConfidenceInterval(pointFit.Slope, bootSlope.ToArray(), jackSlope.ToArray(), pOptions.Alpha)
                    If pOptions.FitIntercept Then intercept = BcaConfidenceInterval(pointFit.Intercept, bootIntercept.ToArray(),
                        jackIntercept.ToArray(), pOptions.Alpha, observedInterceptRoundoffScale, interceptRoundoffScales.ToArray())
                End If
                If jackknifeUsable <> jackknifeAttempted OrElse slope Is Nothing OrElse intercept Is Nothing Then
                    reason = "BCa requires every leave-one-out fit and finite bias correction, acceleration and adjusted probabilities. Choose percentile intervals or review the fitted design."
                End If
            Else
                slope = BootstrapPercentile(pointFit.Slope, bootSlope)
                If pOptions.FitIntercept Then intercept = BootstrapPercentile(pointFit.Intercept, bootIntercept)
                If Not IntervalFinite(slope) OrElse (pOptions.FitIntercept AndAlso Not IntervalFinite(intercept)) Then
                    reason = "The percentile interval or standard error exceeds the finite numeric range."
                End If
            End If

            pBootstrapDiagnostics = New DemingResamplingDiagnostics(requested, requested, bootSlope.Count, random.SeedUsed,
                jackknifeAttempted, jackknifeUsable, reason)
            pComputationNotes.Add($"Resampling seed = {random.SeedUsed}.")
            pComputationNotes.Add($"Bootstrap draws requested = {requested}; attempted = {requested}; usable = {bootSlope.Count}; rejected = {requested - bootSlope.Count}.")
            If jackknifeAttempted > 0 Then pComputationNotes.Add($"BCa jackknife fits used = {jackknifeUsable} / {jackknifeAttempted}.")
            If reason IsNot Nothing Then Return WithoutUncertainty(x, y, pointFit, reason)
            Return FitWithIntervals(x, y, intercept, slope)
        End Function

        Private Shared Function BootstrapMembership(x As Double(), y As Double(), sdX As Double(), sdY As Double()) As (Groups As Integer(), Counts As Integer())
            Dim groupOf As New Dictionary(Of (Double, Double, Double, Double), Integer)
            Dim groups(x.Length - 1) As Integer
            Dim counts As New List(Of Integer)
            For index = 0 To x.Length - 1
                Dim key = (x(index), y(index), sdX(index), sdY(index))
                Dim group As Integer
                If Not groupOf.TryGetValue(key, group) Then
                    group = counts.Count
                    groupOf.Add(key, group)
                    counts.Add(0)
                End If
                groups(index) = group
                counts(group) += 1
            Next
            Return (groups, counts.ToArray())
        End Function

        Private Function BootstrapPercentile(estimate As Double, draws As List(Of Double)) As ConfidenceIntervalResult
            Dim resampling As New ScalarResamplingResult With {.ObservedStatistic = estimate, .ResampledStatistics = draws.ToArray()}
            Return resampling.ToPercentileConfidenceInterval(pOptions.Alpha)
        End Function

        Private Function TryResample(x As Double(), y As Double(), sdX As Double(), sdY As Double(),
                                     Optional ByRef interceptRoundoffScale As Double = 0.0R) As (Intercept As Double, Slope As Double)?
            Try
                Dim estimate = ComputeWeightedDemingPointEstimate(x, y, sdX, sdY, pOptions, interceptRoundoffScale)
                If DemingPrincipalDirection.Finite(estimate.Intercept) AndAlso DemingPrincipalDirection.Finite(estimate.Slope) Then Return estimate
            Catch ex As InvalidOperationException When IsScientificFitFailure(ex)
                Return Nothing
            End Try
            Return Nothing
        End Function

        Private Shared Function IsScientificFitFailure(errorValue As InvalidOperationException) As Boolean
            Select Case errorValue.Message
                Case DemingPrincipalDirection.UndefinedDirection, DemingOriginObjective.UndefinedMinimum, DemingOriginObjective.SearchFailure,
                    "Invalid York weight denominator encountered.",
                    "The generalized Deming slope is undefined because the York denominator is zero.",
                    "York weighted Deming iteration did not converge within the configured iteration limit.",
                    "Weighted mean is undefined because the total weight is zero."
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Private Function WithoutUncertainty(x As Double(), y As Double(), estimate As (Intercept As Double, Slope As Double),
                                            reason As String) As MethodComparisonFitResult
            pIntervalUnavailableReason = reason
            pComputationNotes.Add(reason)
            Return FitWithIntervals(x, y, PointInterval(estimate.Intercept), PointInterval(estimate.Slope))
        End Function

        Private Function FitWithIntervals(x As Double(), y As Double(), intercept As ConfidenceIntervalResult,
                                          slope As ConfidenceIntervalResult) As MethodComparisonFitResult
            Return New MethodComparisonFitResult With {.InterceptCI = intercept, .SlopeCI = slope,
                .MethodName = BuildMethodName(), .ResidualSD = ComputeOrthogonalResidualSD(x, y, intercept.Estimate, slope.Estimate)}
        End Function

        Private Shared Function IntervalFinite(value As ConfidenceIntervalResult) As Boolean
            Return value IsNot Nothing AndAlso DemingPrincipalDirection.Finite(value.StdErr) AndAlso
                DemingPrincipalDirection.Finite(value.LowerLimit) AndAlso DemingPrincipalDirection.Finite(value.UpperLimit) AndAlso
                value.LowerLimit <= value.UpperLimit
        End Function

        Private Shared Function BcaConfidenceInterval(estimate As Double,
                                              bootstrapEstimates As Double(),
                                              jackknifeEstimates As Double(),
                                              alpha As Double,
                                              Optional observedRoundoffScale As Double = 0.0R,
                                              Optional drawRoundoffScales As Double() = Nothing) As ConfidenceIntervalResult
            Dim sorted = DirectCast(bootstrapEstimates.Clone(), Double())
            Array.Sort(sorted)

            Dim z0 As Double = ComputeBcaBiasCorrectionZ0(estimate, bootstrapEstimates, observedRoundoffScale, drawRoundoffScales)
            Dim a As Double = ComputeBcaAcceleration(jackknifeEstimates)
            If Not DemingPrincipalDirection.Finite(z0) OrElse Not DemingPrincipalDirection.Finite(a) Then Return Nothing
            Dim lowerP As Double = ComputeBcaAdjustedProbability(alpha / 2.0, z0, a)
            Dim upperP As Double = ComputeBcaAdjustedProbability(1.0 - alpha / 2.0, z0, a)
            If Not DemingPrincipalDirection.Finite(lowerP) OrElse Not DemingPrincipalDirection.Finite(upperP) OrElse
                lowerP < 0.0R OrElse upperP > 1.0R OrElse lowerP >= upperP Then Return Nothing
            Dim lower As Double = QuantileSorted(sorted, lowerP)
            Dim upper As Double = QuantileSorted(sorted, upperP)
            Dim se As Double = StatFunc.stDev(sorted)

            Dim interval As New ConfidenceIntervalResult With {.Estimate = estimate, .alpha = alpha,
                .StdErr = se, .LowerLimit = lower, .UpperLimit = upper}
            Return If(IntervalFinite(interval), interval, Nothing)
        End Function

        Private Shared Function ComputeBcaBiasCorrectionZ0(observedEstimate As Double,
                                                          bootstrapEstimates As Double(), observedRoundoffScale As Double,
                                                          drawRoundoffScales As Double()) As Double
            Dim countLess As Integer = 0
            For i As Integer = 0 To bootstrapEstimates.Length - 1
                Dim arithmeticScale = If(drawRoundoffScales Is Nothing, observedRoundoffScale, Math.Max(observedRoundoffScale, drawRoundoffScales(i)))
                If BcaEstimateIsBelow(bootstrapEstimates(i), observedEstimate, arithmeticScale) Then countLess += 1
            Next
            If countLess = 0 OrElse countLess = bootstrapEstimates.Length Then Return Double.NaN
            Dim p As Double = countLess / CDbl(bootstrapEstimates.Length)
            Return Global.BESHStatNG.Core.distributions.NormSInv(p)
        End Function

        Private Const BcaRelativeRoundoff As Double = 3.5527136788005009E-15

        Friend Shared Function BcaEstimateIsBelow(bootstrapEstimate As Double, observedEstimate As Double,
                                                  Optional arithmeticScale As Double = 0.0R) As Boolean
            If bootstrapEstimate >= observedEstimate Then Return False
            'Distinct sample multisets can identify the same coefficient. Roundoff of up to
            '16 machine epsilons on the coefficient's arithmetic scale does not move a tie below it.
            'For the intercept, the two centering operands also account for their cancellation.
            Dim scale = Math.Max(arithmeticScale, Math.Max(Math.Abs(bootstrapEstimate), Math.Abs(observedEstimate)))
            Return (observedEstimate - bootstrapEstimate) / scale > BcaRelativeRoundoff
        End Function

        Private Shared Function ComputeBcaAcceleration(jackknifeEstimates As Double()) As Double
            If jackknifeEstimates Is Nothing OrElse jackknifeEstimates.Length < 2 Then Return Double.NaN

            Dim centered = DemingPrincipalDirection.CenteredAxis(jackknifeEstimates, center:=True)
            'A few ulps of solver noise on an exact line cannot identify acceleration.
            Dim largest = jackknifeEstimates.Max(Function(value) Math.Abs(value))
            If centered.Scale = 0.0R OrElse centered.Scale <= largest * BcaRelativeRoundoff Then Return Double.NaN
            Dim num As Double = 0.0
            Dim denBase As Double = 0.0

            For i As Integer = 0 To jackknifeEstimates.Length - 1
                Dim d As Double = -centered.Values(i)
                num += d * d * d
                denBase += d * d
            Next

            If denBase <= 0.0 Then Return Double.NaN
            Dim den As Double = 6.0 * Math.Pow(denBase, 1.5)
            If den = 0.0 OrElse Not DemingPrincipalDirection.Finite(den) Then Return Double.NaN
            Return num / den
        End Function

        Private Shared Function ComputeBcaAdjustedProbability(tailProbability As Double,
                                                      z0 As Double,
                                                      acceleration As Double) As Double
            If tailProbability <= 0.0R OrElse tailProbability >= 1.0R Then Return Double.NaN
            Dim zAlpha As Double = Global.BESHStatNG.Core.distributions.NormSInv(tailProbability)
            Dim denom As Double = 1.0 - acceleration * (z0 + zAlpha)
            If denom <= 0.0R Then Return Double.NaN

            Dim adjustedZ As Double = z0 + (z0 + zAlpha) / denom
            If Not DemingPrincipalDirection.Finite(adjustedZ) Then Return Double.NaN
            Return Global.BESHStatNG.Core.distributions.PNorm(adjustedZ)
        End Function

        Private Function FitClassicalAnalyticalClosedFormCore(x As Double(), y As Double(),
                                                               estimate As (Intercept As Double, Slope As Double)) As MethodComparisonFitResult
            pCItype = "Analytical (closed form / linearization)"
            Dim n = x.Length
            Dim xAxis = DemingPrincipalDirection.CenteredAxis(x, center:=True)
            Dim yAxis = DemingPrincipalDirection.CenteredAxis(y, center:=True)
            Dim normalization = DemingPrincipalDirection.Hypot(1.0R / Math.Sqrt(pOptions.Lambda), estimate.Slope)
            Dim slopeWeight = (estimate.Slope / normalization) / normalization
            Dim column(n - 1) As Double
            Dim residualNorm = 0.0R
            For index = 0 To n - 1
                Dim dx = xAxis.Values(index) * xAxis.Scale, dy = yAxis.Values(index) * yAxis.Scale
                Dim residual = dy - estimate.Slope * dx
                residualNorm = DemingPrincipalDirection.Hypot(residualNorm, residual)
                column(index) = dx + slopeWeight * residual
            Next

            'Center the Jacobian's slope column against the constant column. Their
            'orthogonal norms replace subtraction of large products in the information matrix.
            Dim basis = DemingPrincipalDirection.CenteredAxis(column, center:=True)
            Dim centeredNorm = basis.Scale * Math.Sqrt(basis.Values.Sum(Function(value) value * value))
            If centeredNorm <= 0.0R OrElse Not DemingPrincipalDirection.Finite(centeredNorm) Then
                Return WithoutUncertainty(x, y, estimate, "The centered analytical information matrix does not identify finite coefficient uncertainty.")
            End If
            Dim residualSD = residualNorm / Math.Sqrt(n - 2)
            Dim seSlope = residualSD / centeredNorm
            Dim seIntercept = DemingPrincipalDirection.Hypot(residualSD / Math.Sqrt(n), (xAxis.Mean + basis.Mean) * seSlope)
            Dim tCrit = Global.BESHStatNG.Core.distributions.T_Inv(1.0R - pOptions.Alpha / 2.0R, n - 2)
            Dim intercept = TInterval(estimate.Intercept, seIntercept, tCrit)
            Dim slope = TInterval(estimate.Slope, seSlope, tCrit)
            If Not IntervalFinite(intercept) OrElse Not IntervalFinite(slope) Then
                Return WithoutUncertainty(x, y, estimate, "The analytical coefficient interval exceeds the finite numeric range.")
            End If
            Return FitWithIntervals(x, y, intercept, slope)
        End Function

        Private Function TInterval(estimate As Double, standardError As Double, critical As Double) As ConfidenceIntervalResult
            Return New ConfidenceIntervalResult With {.Estimate = estimate, .alpha = pOptions.Alpha,
                .StdErr = standardError, .LowerLimit = estimate - critical * standardError,
                .UpperLimit = estimate + critical * standardError}
        End Function

        Private Function FitClassicalAnalyticalMcrCore(x As Double(), y As Double(),
            fit As (Intercept As Double, Slope As Double)) As MethodComparisonFitResult
            Dim n As Integer = x.Length
            If n < 3 Then CoreServices.Errors.LogAndThrow(New ArgumentException("Deming analytical CI requires at least 3 observations (df = n-2)."))

            Dim b0 As Double = fit.Intercept
            Dim b1 As Double = fit.Slope
            Dim jackB0(n - 1) As Double
            Dim jackB1(n - 1) As Double

            For i As Integer = 0 To n - 1
                FitCancellation.ThrowIfCancellationRequested()
                Dim xLOO = ExcludeIndex(x, i)
                Dim yLOO = ExcludeIndex(y, i)
                Try
                    Dim fitI = DemingPrincipalDirection.ClassicalCoefficients(xLOO, yLOO, pOptions.Lambda, fitIntercept:=True)
                    jackB0(i) = fitI.Intercept
                    jackB1(i) = fitI.Slope
                Catch ex As InvalidOperationException When IsScientificFitFailure(ex)
                    Return WithoutUncertainty(x, y, fit, "A required Linnet leave-one-out fit has no finite principal slope.")
                End Try
            Next

            Dim pvB0(n - 1) As Double
            Dim pvB1(n - 1) As Double
            For i As Integer = 0 To n - 1
                pvB0(i) = n * b0 - (n - 1) * jackB0(i)
                pvB1(i) = n * b1 - (n - 1) * jackB1(i)
            Next

            Dim seB0 As Double = StatFunc.stDev(pvB0) / Math.Sqrt(n)
            Dim seB1 As Double = StatFunc.stDev(pvB1) / Math.Sqrt(n)
            Dim tCrit As Double = Global.BESHStatNG.Core.distributions.T_Inv(1.0 - Me.pOptions.Alpha / 2.0, Math.Max(1, n - 2))

            Dim interceptCI As New ConfidenceIntervalResult With {
                .Estimate = b0,
                .alpha = Me.pOptions.Alpha,
                .StdErr = seB0,
                .LowerLimit = b0 - tCrit * seB0,
                .UpperLimit = b0 + tCrit * seB0
            }
            Dim slopeCI As New ConfidenceIntervalResult With {
                .Estimate = b1,
                .alpha = Me.pOptions.Alpha,
                .StdErr = seB1,
                .LowerLimit = b1 - tCrit * seB1,
                .UpperLimit = b1 + tCrit * seB1
            }

            Me.pInterceptSE = seB0
            Me.pSlopeSE = seB1
            Me.pCItype = "Analytical – Linnet (jackknife pseudo-values)"
            Return New MethodComparisonFitResult With {
                .InterceptCI = interceptCI,
                .SlopeCI = slopeCI,
                .MethodName = BuildMethodName(),
                .ResidualSD = ComputeOrthogonalResidualSD(x, y, b0, b1)
            }
        End Function

        Private Function ComputeWeightedDemingPointEstimate(x As Double(),
                                                            y As Double(),
                                                            sdX As Double(),
                                                            sdY As Double(),
                                                            opts As DemingOptions,
                                                            Optional ByRef interceptRoundoffScale As Double = 0.0R) As (Intercept As Double, Slope As Double)
            If opts Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(opts)))

            If opts.VarianceModel = DemingVarianceModel.ConstantLambda Then
                Return DemingPrincipalDirection.ClassicalCoefficients(x, y, opts.Lambda, opts.FitIntercept, interceptRoundoffScale)
            End If

            Return ComputeYorkWeightedCoefficients(x, y, sdX, sdY, opts.FitIntercept, cancellation:=FitCancellation,
                interceptRoundoffScale:=interceptRoundoffScale)
        End Function

        Private Function FinalizeFitResult(res As MethodComparisonFitResult) As MethodComparisonFitResult
            AppendResamplingRunInfoNotes(Me.pJackknifeRunInfo)
            If Not pOptions.FitIntercept Then res.InterceptCI = PointInterval(0.0R)
            pInterceptSE = res.InterceptCI.StdErr
            pSlopeSE = res.SlopeCI.StdErr
            res.MethodName = BuildMethodName()
            res.Notes = String.Join(Environment.NewLine, Me.pComputationNotes)
            Me.pResult = res
            Me.pIsFitted = True
            Return res
        End Function

        Private Sub InvalidateFit()
            Me.pResult = Nothing
            Me.pIsFitted = False
            Me.pInterceptSE = Double.NaN
            Me.pSlopeSE = Double.NaN
            Me.pCItype = String.Empty
            pBootstrapDiagnostics = Nothing
            pIntervalUnavailableReason = Nothing
            Me.pJackknifeRunInfo = Nothing
        End Sub

        Private Sub ResetNotes()
            Me.pComputationNotes.Clear()
            pBootstrapDiagnostics = Nothing
            pIntervalUnavailableReason = Nothing
            Me.pJackknifeRunInfo = Nothing
            If Me.pDroppedPairCount > 0 Then
                Me.pComputationNotes.Add($"Dropped {Me.pDroppedPairCount} non-finite pair(s) by pairwise complete-case filtering.")
            End If
        End Sub

        Private Sub AppendResamplingRunInfoNotes(info As ResamplingRunInfo)
            If info Is Nothing Then Exit Sub

            If info.SeedUsed <> Integer.MinValue Then
                Me.pComputationNotes.Add($"Resampling seed = {info.SeedUsed}.")
            End If
            If info.ReplicatesRequested > 0 Then
                Me.pComputationNotes.Add($"Resamples used = {info.ReplicatesUsed} / {info.ReplicatesRequested}.")
            End If
            If info.FailedReplicates > 0 Then
                Me.pComputationNotes.Add($"Failed/discarded resamples = {info.FailedReplicates}.")
            End If
            If info.Notes IsNot Nothing Then
                For Each note As String In info.Notes
                    If Not String.IsNullOrWhiteSpace(note) Then Me.pComputationNotes.Add(note)
                Next
            End If
        End Sub



        Private Function JackknifeDemingResamplingResult(x As Double(),
                                                 y As Double(),
                                                 sdXin As Double(),
                                                 sdYin As Double()) As VectorResamplingResult
            Dim jkOpts As New JackknifeOptions With {.Alpha = Me.pOptions.Alpha}

            Dim progressCallback As Action(Of Integer, Integer) = Nothing
            If FitCancellation.CanBeCanceled Then progressCallback = Sub(attempted, requested) FitCancellation.ThrowIfCancellationRequested()
            Dim result As VectorResamplingResult = ResamplingJackknifeRunner.RunVectorJackknife(
                    x.Length,
                    Function(idx As Integer())
                        Dim xx As Double() = ResamplingBootstrap.TakeByIndices(x, idx)
                        Dim yy As Double() = ResamplingBootstrap.TakeByIndices(y, idx)
                        Dim sdx As Double() = ResamplingBootstrap.TakeByIndices(sdXin, idx)
                        Dim sdy As Double() = ResamplingBootstrap.TakeByIndices(sdYin, idx)
                        Dim fitI = ComputeWeightedDemingPointEstimate(xx, yy, sdx, sdy, Me.pOptions)
                        Return New Double() {fitI.Intercept, fitI.Slope}
                    End Function,
                    jkOpts,
                    New String() {"Intercept", "Slope"},
                    BuildMethodName() & " jackknife",
                    2, progressCallback)

            ResamplingCore.AppendNote(result.RunInfo, "Jackknife CIs use leave-one-pair-out resampling.")
            Return result
        End Function

        Private Function BuildObservationStandardDeviationsForCurrentData() As (SDx As Double(), SDy As Double())
            If Me.pFilteredReference Is Nothing OrElse Me.pFilteredTest Is Nothing Then PrepareFilteredData()
            If Me.pOptions.VarianceModel <> DemingVarianceModel.KnownPointwiseSD Then
                Return BuildObservationStandardDeviations(Me.pFilteredReference, Me.pFilteredTest, Me.pOptions)
            End If

            If Me.pOptions.SDx Is Nothing OrElse Me.pOptions.SDy Is Nothing Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("KnownPointwiseSD requires both SDx and SDy arrays."))
            End If
            If Me.pKeptPairIndices Is Nothing Then
                CoreServices.Errors.LogAndThrow(New InvalidOperationException("Internal kept-pair index map is not available."))
            End If
            If Me.pOptions.SDx.Length <> Me.pRawReference.Length OrElse Me.pOptions.SDy.Length <> Me.pRawReference.Length Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("For KnownPointwiseSD, SDx and SDy must match the original unfiltered data length."))
            End If

            Dim n As Integer = Me.pKeptPairIndices.Length
            Dim sx(n - 1) As Double
            Dim sy(n - 1) As Double
            For i As Integer = 0 To n - 1
                Dim idx As Integer = Me.pKeptPairIndices(i)
                sx(i) = SanitizeStandardDeviation(Me.pOptions.SDx(idx))
                sy(i) = SanitizeStandardDeviation(Me.pOptions.SDy(idx))
            Next
            Return (sx, sy)
        End Function



        Private Sub PrepareFilteredData()
            Dim filtered = AgreementHelpers.FilterFinitePairsWithIndices(Me.pRawReference, Me.pRawTest)
            Me.pFilteredReference = filtered.Reference
            Me.pFilteredTest = filtered.Test
            Me.pKeptPairIndices = filtered.KeptIndices
            Me.pDroppedPairCount = filtered.DroppedCount
            If Me.pFilteredReference.Length < 3 Then
                CoreServices.Errors.LogAndThrow(New InvalidOperationException("Fewer than 3 finite paired observations remain after filtering."))
            End If
        End Sub

        Private Shared Sub ValidateOptions(opts As DemingOptions)
            If opts Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(opts)))
            If Double.IsNaN(opts.Alpha) OrElse Double.IsInfinity(opts.Alpha) OrElse opts.Alpha <= 0.0 OrElse opts.Alpha >= 1.0 Then
                CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(opts.Alpha), "Alpha must be in (0,1)."))
            End If
            If (opts.CiMethod = AgreementCiMethod.BootstrapPercentile OrElse opts.CiMethod = AgreementCiMethod.BootstrapBCa) AndAlso opts.BootstrapReplicates < 200 Then
                CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(opts.BootstrapReplicates), "Request at least 200 bootstrap replicates before running Deming regression."))
            End If
            If opts.VarianceModel = DemingVarianceModel.ConstantLambda Then
                If opts.Lambda <= 0.0 OrElse Double.IsNaN(opts.Lambda) OrElse Double.IsInfinity(opts.Lambda) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(opts.Lambda), "Lambda must be finite and > 0."))
                End If
            End If
        End Sub

        Private Shared Sub ValidateCoreInputs(x As Double(), y As Double(), sdX As Double(), sdY As Double())
            If x Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(x)))
            If y Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(y)))
            If sdX Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(sdX)))
            If sdY Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(sdY)))
            If x.Length <> y.Length OrElse x.Length <> sdX.Length OrElse x.Length <> sdY.Length Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("All arrays must have the same length."))
            End If
            If x.Length < 2 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("At least 2 paired observations are required."))
            End If
            For i As Integer = 0 To sdX.Length - 1
                If sdX(i) <= 0.0 OrElse Double.IsNaN(sdX(i)) OrElse Double.IsInfinity(sdX(i)) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("All SDx values must be finite and > 0."))
                End If
                If sdY(i) <= 0.0 OrElse Double.IsNaN(sdY(i)) OrElse Double.IsInfinity(sdY(i)) Then
                    CoreServices.Errors.LogAndThrow(New ArgumentException("All SDy values must be finite and > 0."))
                End If
            Next
        End Sub

        Private Shared Function InitialSlopeGuess(x As Double(), y As Double()) As Double
            Dim xBar As Double = x.Average()
            Dim yBar As Double = y.Average()
            Dim sxx As Double = 0.0
            Dim sxy As Double = 0.0
            For i As Integer = 0 To x.Length - 1
                Dim dx As Double = x(i) - xBar
                Dim dy As Double = y(i) - yBar
                sxx += dx * dx
                sxy += dx * dy
            Next
            If sxx = 0.0 Then Return Double.NaN
            Return sxy / sxx
        End Function

        Private Shared Function WeightedMean(values As Double(), weights As Double()) As Double
            Dim sw As Double = 0.0
            Dim swx As Double = 0.0
            For i As Integer = 0 To values.Length - 1
                sw += weights(i)
                swx += weights(i) * values(i)
            Next
            If sw = 0.0 Then CoreServices.Errors.LogAndThrow(New InvalidOperationException("Weighted mean is undefined because the total weight is zero."))
            Return swx / sw
        End Function

        Private Shared Function SanitizeStandardDeviation(sd As Double) As Double
            If Double.IsNaN(sd) OrElse Double.IsInfinity(sd) OrElse sd <= 0.0 Then
                CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(sd), "Standard deviations must be finite and > 0."))
            End If
            Return Math.Max(sd, DEFAULT_SD_FLOOR)
        End Function

        Private Function ComputeOrthogonalResidualSD(x As Double(), y As Double(), intercept As Double, slope As Double) As Double
            Dim denominator = Math.Max(1, x.Length - If(pOptions.FitIntercept, 2, 1))
            Dim norm = DemingPrincipalDirection.Hypot(1.0R, slope)
            Dim sumNorm = 0.0R
            For index = 0 To x.Length - 1
                Dim residual = y(index) - intercept - slope * x(index)
                Dim standardized = If(DemingPrincipalDirection.Finite(residual), residual / norm,
                    y(index) / norm - intercept / norm - (slope / norm) * x(index))
                sumNorm = DemingPrincipalDirection.Hypot(sumNorm, standardized)
            Next
            Return sumNorm / Math.Sqrt(denominator)
        End Function

        Private Shared Function AppendRows(top(,) As Object, bottom(,) As Object) As Object(,)
            If top Is Nothing Then Return bottom
            If bottom Is Nothing Then Return top
            If top.GetLength(1) <> bottom.GetLength(1) Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("Arrays must have the same number of columns."))
            End If

            Dim rowsTop As Integer = top.GetLength(0)
            Dim rowsBottom As Integer = bottom.GetLength(0)
            Dim cols As Integer = top.GetLength(1)
            Dim output(rowsTop + rowsBottom - 1, cols - 1) As Object

            For r As Integer = 0 To rowsTop - 1
                For c As Integer = 0 To cols - 1
                    output(r, c) = top(r, c)
                Next
            Next
            For r As Integer = 0 To rowsBottom - 1
                For c As Integer = 0 To cols - 1
                    output(rowsTop + r, c) = bottom(r, c)
                Next
            Next

            Return output
        End Function

        Private Function BuildMethodName() As String
            Select Case Me.pOptions.VarianceModel
                Case DemingVarianceModel.ConstantLambda
                    Return If(Me.pOptions.FitIntercept, "Weighted Deming Regression (constant λ)", "Weighted Deming Regression Through Origin (constant λ)")
                Case DemingVarianceModel.KnownPointwiseSD
                    Return If(Me.pOptions.FitIntercept, "Weighted Deming Regression (known pointwise SD)", "Weighted Deming Regression Through Origin (known pointwise SD)")
                Case DemingVarianceModel.ConstantCV
                    Return If(Me.pOptions.FitIntercept, "Weighted Deming Regression (constant CV)", "Weighted Deming Regression Through Origin (constant CV)")
                Case Else
                    Return "Weighted Deming Regression"
            End Select
        End Function
    End Class

End Namespace
