Option Explicit On
Option Strict On

Imports System.Diagnostics
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

''' <summary>
''' NB9 nonshipping bounded weighted NB2 log-link profile estimator and per-query terminal packet.
''' </summary>
''' <remarks>
''' Conditional mean optimization uses a converged GLM initialization followed by safeguarded observed-Newton polishing.
''' Dispersion uses finite log-alpha scanning and sign-bracketed score refinement, explicit joint score and curvature checks.
''' A qualified finite-interior local candidate does not establish a global MLE or finite-sample inference coverage.
''' Exact unsupported/boundary/resource domains are unavailable; source application requires a separate owner choice.
''' </remarks>
Public Class GLM_NB
    Inherits GLM

    Public Overrides Function GetPriorWeightReportV1(meaning As Global.BESHStatNG.Core.Reporting.WeightMeaningV1) As Global.BESHStatNG.Core.Reporting.PriorWeightReportV1
        If Not pNbPrivateWorker Then Return GetCompletedConsumerCandidate().CreatePriorWeightReport(meaning)
        Dim r As Global.BESHStatNG.Core.Reporting.PriorWeightReportV1 = Global.BESHStatNG.Core.Reporting.PriorWeightReportV1.Create(If(pNBglm, Me), If(pNBglm Is Nothing, Me.pFamily, pNBglm.pFamily), meaning, True, Me.Converged)
        If r.Status = "AVAILABLE_AT_ACTUAL_FIT" Then
            r.LogLikelihood = pNb9WeightedLogLikelihood
            r.DispersionEstimator = "FROZEN_NB9_V7_BOUNDED_LOCAL_PROFILE"
            r.Regularity = "FINITE_INTERIOR_LOCAL_CANDIDATE; NO_GLOBAL_MLE_CLAIM"
            r.LRStatus = "UNAVAILABLE_NULL_DISPERSION_NOT_REFITTED"
            If meaning = Global.BESHStatNG.Core.Reporting.WeightMeaningV1.Frequency Then
                r.AIC = -2.0 * r.LogLikelihood + 2.0 * (Me.p + 1)
                r.AICStatus = "EXPLICIT_FREQUENCY_LIKELIHOOD_LOCAL_FIT_CRITERION"
            Else
                r.AIC = Double.NaN
                r.AICStatus = "UNAVAILABLE_ARBITRARY_POWER_WEIGHT_SAMPLING_INTERPRETATION"
            End If
        End If
        Return r
    End Function

    Public Overrides Function GetBoundaryInferenceV1() As Global.BESHStatNG.Core.Reporting.BoundaryInferenceV1
        If Not pNbPrivateWorker Then Return GetCompletedConsumerCandidate().CreateBoundaryInferenceReport()
        Return Global.BESHStatNG.Core.Reporting.BoundaryInferenceV1.Create(If(pNBglm, Me), If(pNBglm Is Nothing, Me.pFamily, pNBglm.pFamily), True, Me.Converged)
    End Function

    Private pLastIterDispersionChange As Double
    Private pNBglm As GLM = Nothing

    ''' <summary>
    ''' Initializes a Negative Binomial GLM with the specified link function.
    ''' </summary>
    ''' <param name="l">Link function for the mean model (commonly log link).</param>
    ''' <remarks>
    ''' Internally sets the family to <c>regression.NegativeBinomial</c>.
    ''' </remarks>
    Public Sub New(l As Global.BESHStatNG.Core.regression.Link)
        MyBase.New(New Global.BESHStatNG.Core.regression.NegativeBinomial, l)
    End Sub

    ''' <summary>
    ''' Returns the Negative Binomial dispersion parameter <c>alpha</c> (where <c>alpha = 1/theta</c>).
    ''' </summary>
    ''' <remarks>
    ''' In NB2 form: <c>Var(Y|μ) = μ + alpha·μ²</c> (typical convention).
    ''' The exact variance form depends on your <c>regression.NegativeBinomial</c> implementation.
    ''' </remarks>
    Public ReadOnly Property NBalpha() As Double
        'negative binomial dispersion parameter (1 / theta)
        Get
            If Not pNbPrivateWorker Then Return ReadTerminalCandidate().Alpha
            Return Me.pNBglm.pFamily.pdAlpha
        End Get
    End Property

    ''' <summary>
    ''' AIC for Negative Binomial GLM counting the dispersion parameter as an additional fitted parameter.
    ''' </summary>
    ''' <remarks>
    ''' Computed as:
    ''' <para><c>AIC = −2·LL + 2·(p + 1)</c></para>
    ''' where <c>LL</c> is sum(w log full NB2 mass) for positive unit weights and <c>p</c> is the number of mean parameters.
    ''' </remarks>
    Public Overrides ReadOnly Property AIC() As Double
        'here we have number of parameters + 1 because of the alpha (NB dispersion) parameter estimation
        Get
            If Not pNbPrivateWorker Then Return ReadTerminalCandidate().IcA
            Return GetJointInferenceCandidate().AIC
        End Get
    End Property

    ''' <summary>
    ''' BIC for Negative Binomial GLM counting the dispersion parameter as an additional fitted parameter.
    ''' </summary>
    ''' <remarks>
    ''' Computed as:
    ''' <para><c>BIC = −2·LL + log(n)·(p + 1)</c></para>
    ''' </remarks>
    Public Overrides ReadOnly Property BIC() As Double
        'here we have number of parameters + 1 because of the alpha (NB dispersion) parameter estimation
        Get
            If Not pNbPrivateWorker Then Return ReadTerminalCandidate().IcB
            Return GetJointInferenceCandidate().BIC
        End Get
    End Property

    ''' <summary>
    ''' Unavailable: a justified NB2 small-sample likelihood correction is not established.
    ''' </summary>
    ''' <remarks>
    ''' Always returns NaN; no effective sample size is inferred from arbitrary weights.
    ''' </remarks>
    Public Overrides ReadOnly Property AICc() As Double
        'here we have number of parameters + 1 because of the alpha (NB dispersion) parameter estimation
        Get
            If Not pNbPrivateWorker Then Return ReadTerminalCandidate().IcAc
            Return Double.NaN
        End Get
    End Property

    ''' <summary>
    ''' Returns residual diagnostics from the internally fitted NB GLM.
    ''' </summary>
    ''' <remarks>
    ''' This override forces residual computation on the internal GLM instance and returns its <see cref="GLM.AllResiduals"/>.
    ''' </remarks>
    Public Overrides ReadOnly Property AllResiduals() As Object(,)
        Get
            If Not pNbPrivateWorker Then Return CloneObjectTableCandidate(ReadTerminalCandidate().ResidualTable)
            Me.pNBglm.bComputeResiduals = True
            Me.pNBglm.Residuals()
            Return Me.pNBglm.AllResiduals()
        End Get
    End Property

    ' New profile estimator methods and bounded policy are defined below.
    ' ISOLATED POLICY: neither failed refits nor callback failures expose a committed terminal state.
    ' Exact finite request domain: weighted intercept-only binary observations
    ' with a common finite offset, log link, n2..4096, W>0 and weighted count>0.
    ' Equal offsets are absorbed by the intercept. With W=sum(w), m=sum(w*y),
    ' mu=m/W, profile derivative is W/alpha^2*(log(1+alpha*mu)-alpha*mu)<0.
    ' Also covers constant positive integer counts c1..4096: mu=c, and
    ' theta score W*(sum(j=0..c-1)1/(theta+j)-log(1+c/theta))>0
    ' by the strictly decreasing left Riemann sum versus its integral.
    Private Function IsCertifiedInterceptBoundaryCandidate(intercept As Integer) As Boolean
        If Me.pLink Is Nothing OrElse Me.pLink.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Log) Then Return False
        If intercept <> 1 OrElse Me.pData Is Nothing OrElse Me.pData.GetLength(1) <> 1 Then Return False
        Dim count As Integer = Me.pData.GetLength(0)
        If count < 2 OrElse count > 4096 Then Return False
        If Me.pWeights Is Nothing OrElse Me.pWeights.Length <> count Then Return False
        If Me.pOffset Is Nothing OrElse Me.pOffset.Length <> count Then Return False
        Dim commonOffset As Double = Me.pOffset(0)
        If Double.IsNaN(commonOffset) OrElse Double.IsInfinity(commonOffset) Then Return False
        Dim totalWeight As Double = 0.0, positiveWeight As Double = 0.0
        Dim firstCount As Double = Me.pData(0, 0)
        Dim constantPositiveInteger As Boolean = Not Double.IsNaN(firstCount) AndAlso
            Not Double.IsInfinity(firstCount) AndAlso firstCount >= 1.0 AndAlso
            firstCount <= 4096.0 AndAlso Math.Floor(firstCount) = firstCount
        Dim binary As Boolean = True
        For i As Integer = 0 To count - 1
            Dim wi As Double = Me.pWeights(i), value As Double = Me.pData(i, 0)
            If Double.IsNaN(wi) OrElse Double.IsInfinity(wi) OrElse wi < 0.0 Then Return False
            If Me.pOffset(i) <> commonOffset Then Return False
            If value <> 0.0 AndAlso value <> 1.0 Then binary = False
            If value <> firstCount Then constantPositiveInteger = False
            totalWeight += wi
            If value = 1.0 Then positiveWeight += wi
        Next
        Return totalWeight > 0.0 AndAlso Not Double.IsInfinity(totalWeight) AndAlso
               ((binary AndAlso positiveWeight > 0.0 AndAlso Not Double.IsInfinity(positiveWeight)) OrElse constantPositiveInteger)
    End Function

    Private Sub InvalidateTerminalStateCandidate()
        Me.results = Nothing
        Me.pNBglm = Nothing
        Me.y = Nothing
        Me.x = Nothing
        Me.mu = Nothing
        Me.pLin_pred = Nothing
        Me.pFinalWeights = Nothing
        Me.pVarCovar = Nothing
        Me.pbVarCovarComputed = False
        Me.pRaw_res = Nothing
        Me.pDeviance_res = Nothing
        Me.pPearsChisq_res = Nothing
        Me.pStPearsChisq_res = Nothing
        Me.pStDeviance_res = Nothing
        Me.pLeverage = Nothing
        Me.pCookDistance = Nothing
        Me.pbConverged = False
        Me.pBoundaryReportV1 = Nothing
        Me.pFamily.pdAlpha = Double.NaN
        Me.pNullDeviance = Double.NaN
        Me.pFinalDeviance = Double.NaN
        Me.pNullLogLikelihood = Double.NaN
        Me.pLastIterLLchange = Double.NaN
        Me.pLastIterDispersionChange = Double.NaN
        Me.pNb9TotalWeight = Double.NaN
        Me.pNb9WeightedLogLikelihood = Double.NaN
        Me.pNb9PhysicalAlphaScore = Double.NaN
        Me.pNb9MaximumJointScore = Double.NaN
        Me.pNb9MinimumCorrelationPivot = Double.NaN
        Me.pNb9Trace = Nothing
        Me.pNb9Evaluations = 0
        Me.pItInfo = Nothing
        Me.CompTime = Double.NaN
    End Sub

    Private Sub FitPrivateWorkerCandidate(intercept As Integer,
                             Optional bStartParams As Boolean = False,
                             Optional progress As IProgressReporter = Nothing, Optional evaluationOnly As Boolean = False)
        InvalidateTerminalStateCandidate()
        Me.strError = String.Empty
        Try
        Dim stopwatch As Stopwatch = Stopwatch.StartNew()
        Me.pbIntercept = intercept = 1
        Me.p = pData.GetLength(1) - 1 + intercept
        Me.n = pData.GetLength(0)
        NegativeBinomialValidateRequest(intercept)
        If IsCertifiedInterceptBoundaryCandidate(intercept) Then Throw New InvalidOperationException("NB9 exact certified intercept profile has no finite positive-alpha MLE; unavailable.")
        Dim selected As NegativeBinomialProfilePoint = NegativeBinomialSelect(intercept, bStartParams, progress)
        Me.pNBglm = selected.Mean
        Me.pbConverged = True
        If evaluationOnly Then Return
        Me.pIRLSiterations = pNb9Evaluations
        Me.pLastIterDispersionChange = pNb9MaximumJointScore
        ReDim pItInfo(p + 2, 0)
        For j As Integer = 0 To p - 1 : pItInfo(j, 0) = pNBglm.results.Coeffs_est(j) : Next
        pItInfo(p, 0) = selected.Alpha
        pItInfo(p + 1, 0) = pNBglm.LogLikelihoodUnscaled
        pItInfo(p + 2, 0) = pNb9MaximumJointScore
        stopwatch.Stop()
        Me.CompTime = stopwatch.Elapsed.TotalSeconds
        If progress IsNot Nothing Then progress.Report(100, "NB9 finite-interior local profile candidate finalizing; no global-MLE claim.")

        'Fit model coefficient estimates, standard errors, pZ and Chi2
        'statistics, and upper and lower confidence intervals for parameters
        Me.y = DirectCast(pNBglm.y.Clone(), Double())
        Me.x = DirectCast(pNBglm.x.Clone(), Double(,))
        Me.pFamily.pdAlpha = pNBglm.pFamily.pdAlpha
        Me.results = pNBglm.results
        Me.pNullDeviance = pNBglm.pNullDeviance
        Me.pFinalDeviance = pNBglm.pFinalDeviance
        Me.pLin_pred = pNBglm.pLin_pred
        Me.mu = pNBglm.mu
        Me.pFinalWeights = Me.pNBglm.pFinalWeights
        If Me.bReturnCov Then
            Me.pVarCovar = Me.pNBglm.computeVarCovar()
            Me.pbVarCovarComputed = True
        End If

        'If bComputeResiduals Then pNBglm.Residuals() 'Compute residuals if requested

        Me.results.ModelTableLabels = {"Family", "Link Function", "Null deviance", "Residual deviance", "Weighted log likelihood (sum w log full NB2 mass)",
                "# observations", "Legacy fixed-alpha unweighted deviance difference (LR inference unavailable)", "Legacy unweighted deviance goodness of fit",
                "Legacy Pearson diagnostic", "Legacy unweighted pseudo R²", "AIC (unit positive weights only)", "AICc unavailable (NB2 correction unestablished)", "BIC (unit positive weights only)", "Scale", "Dispersion", "Variance function V(u)=",
                "NB9 profile evaluations", "NB9 maximum normalized joint score", "NB9 qualified local candidate?", "Coefficient uncertainty convention", "Joint inference and dispersion uncertainty"}
        Me.results.ModelTableVals = {{pNBglm.pFamily.ToString(), "", ""},
                                     {pNBglm.pLink.ToString(), "", ""},
                                     {pNBglm.pNullDeviance, "", ""},
                                     {pNBglm.pFinalDeviance, "", ""},
                                     {pNb9WeightedLogLikelihood, "", ""},
                                     {Me.n, "", ""},
                                     {pNBglm.DevianceG2chisq, pNBglm.DevianceG2df, Double.NaN},
                                     {pNBglm.DevianceGOFchisq, pNBglm.DFresid, Double.NaN},
                                     {pNBglm.PearsonGOFchisq, pNBglm.DFresid, Double.NaN},
                                     {pNBglm.PseudoR2, "", ""},
                                     {Me.AIC, Me.p + 1, ""},
                                     {Me.AICc, Me.p + 1, ""},
                                     {Me.BIC, Me.p + 1, ""},
                                     {pNBglm.ScaleSECoef, "", ""},
                                     {pNBglm.DispestionParameterPhi, "", ""},
                                     {$"u+({Convert.ToSingle(pNBglm.pFamily.pdAlpha)})u^2", "", ""},
                                     {Me.pIRLSiterations, "", ""},
                                     {pLastIterDispersionChange, "", ""},
                                     {Me.pbConverged.ToString(), "", ""},
                                     {"Conditional expected Fisher; alpha plug-in; weight-model calibration unqualified", "", ""},
                                     {"See INFERENCE_V1 joint observed-information report; no boundary inference", "", ""}}
        FinalizeNbInferenceV1()
        Catch
            InvalidateTerminalStateCandidate()
            Throw
        End Try
    End Sub
    ' NONSHIPPING NB8: atomicity is per selected GLM_NB getter invocation.
    ' Inherited public fields and nonselected report helpers retain their legacy
    ' contracts. Base request/selected-query calls enter these same owning hooks.
    ' No fit callback runs under pNbRequestLock.
    Private ReadOnly pNbRequestLock As New Object()
    Private pNbFitBusy As Integer
    Private pNbAvailability As String = "NOT_FITTED"
    Public ReadOnly Property FitAvailabilityCandidate As String
        Get
            If System.Threading.Volatile.Read(pNbFitBusy) <> 0 Then Return "IN_PROGRESS"
            Return System.Threading.Volatile.Read(pNbAvailability)
        End Get
    End Property
    Private pNbPrivateWorker As Boolean
    Private pNbRequestedOffsetPresent As Boolean
    Private pNbTerminal As NbTerminalCandidate

    Private NotInheritable Class NbTerminalCandidate
        Public ReadOnly ResidualTable As Object(,)
        Public ReadOnly RequestedOffsetPresent As Boolean
        Public ReadOnly ConsumerState As NbConsumerStateCandidate
        Public ReadOnly Responses As Double()
        Public ReadOnly Weights As Double()
        Public ReadOnly Means As Double()
        Public ReadOnly Design As Double(,)
        Public ReadOnly Predictor As Double()
        Public ReadOnly Covariance As Double(,)
        Public ReadOnly Alpha As Double
        Public ReadOnly IcA As Double
        Public ReadOnly IcB As Double
        Public ReadOnly IcAc As Double
        Public ReadOnly LL As Double
        Public ReadOnly LLUnscaled As Double
        Public ReadOnly Degrees As Integer

        Public Sub New(worker As GLM_NB)
            If Not worker.pbConverged OrElse worker.results Is Nothing OrElse worker.pNBglm Is Nothing Then
                Throw New InvalidOperationException("NB8 worker did not complete; terminal publication unavailable.")
            End If
            ' All possibly throwing lazy numerical work precedes publication.
            ResidualTable = CloneObjectTableCandidate(worker.AllResiduals)
            RequestedOffsetPresent = worker.pNbRequestedOffsetPresent
            ConsumerState = New NbConsumerStateCandidate(worker, ResidualTable)
            Responses = CloneVectorCandidate(worker.y)
            Weights = CloneVectorCandidate(worker.pWeights)
            Means = CloneVectorCandidate(worker.mu)
            Design = CloneMatrixCandidate(worker.x)
            Predictor = DirectCast(worker.pNBglm.LinPred.Clone(), Double())
            Covariance = CloneMatrixCandidate(worker.pNBglm.VarCovar)
            Alpha = worker.pNBglm.pFamily.pdAlpha
            LL = worker.pNb9WeightedLogLikelihood
            LLUnscaled = worker.pNBglm.LogLikelihoodUnscaled
            Dim inference As Nb2InferenceCandidate = worker.GetJointInferenceCandidate()
            IcA = inference.AIC
            IcB = inference.BIC
            IcAc = Double.NaN
            Degrees = worker.pNBglm.DFresid
        End Sub
    End Class

    Private Shared Function CloneVectorCandidate(value As Double()) As Double()
        Return If(value Is Nothing, Nothing, DirectCast(value.Clone(), Double()))
    End Function

    Private Shared Function CloneMatrixCandidate(value As Double(,)) As Double(,)
        Return If(value Is Nothing, Nothing, DirectCast(value.Clone(), Double(,)))
    End Function

    Private Shared Function CloneObjectTableCandidate(value As Object(,)) As Object(,)
        If value Is Nothing Then Return Nothing
        Dim result As Object(,) = DirectCast(value.Clone(), Object(,))
        For i As Integer = 0 To result.GetLength(0) - 1
            For j As Integer = 0 To result.GetLength(1) - 1
                If TypeOf result(i, j) Is Array Then Throw New InvalidOperationException("NB8 terminal table contains an unsupported mutable nested array.")
            Next
        Next
        Return result
    End Function

    Private Shared Function CloneResultCandidate(value As LMresult) As LMresult
        If value Is Nothing Then Return Nothing
        Return New LMresult With {
            .alpha = value.alpha, .Coeffs_est = CloneVectorCandidate(value.Coeffs_est),
            .Coeffs_SEs = CloneVectorCandidate(value.Coeffs_SEs), .Coeffs_SEsT = CloneVectorCandidate(value.Coeffs_SEsT),
            .n = value.n, .dfResid = value.dfResid, .bIntercept = value.bIntercept,
            .varNames = If(value.varNames Is Nothing, Nothing, DirectCast(value.varNames.Clone(), String())),
            .ModelTableVals = CloneObjectTableCandidate(value.ModelTableVals),
            .ModelTableLabels = If(value.ModelTableLabels Is Nothing, Nothing, DirectCast(value.ModelTableLabels.Clone(), String())),
            .ModelTableTopRow = If(value.ModelTableTopRow Is Nothing, Nothing, DirectCast(value.ModelTableTopRow.Clone(), String()))}
    End Function

    Private Shared Function CloneLinkCandidate(value As Global.BESHStatNG.Core.regression.Link) As Global.BESHStatNG.Core.regression.Link
        If value Is Nothing Then Throw New ArgumentNullException(NameOf(value))
        Dim t As Type = value.GetType()
        If t Is GetType(Global.BESHStatNG.Core.regression.Log) Then Return New Global.BESHStatNG.Core.regression.Log()
        If t Is GetType(Global.BESHStatNG.Core.regression.Identity) Then Return New Global.BESHStatNG.Core.regression.Identity()
        If t Is GetType(Global.BESHStatNG.Core.regression.Logit) Then Return New Global.BESHStatNG.Core.regression.Logit()
        If t Is GetType(Global.BESHStatNG.Core.regression.Probit) Then Return New Global.BESHStatNG.Core.regression.Probit()
        If t Is GetType(Global.BESHStatNG.Core.regression.Inverse) Then Return New Global.BESHStatNG.Core.regression.Inverse()
        If t Is GetType(Global.BESHStatNG.Core.regression.Sqrt) Then Return New Global.BESHStatNG.Core.regression.Sqrt()
        If t Is GetType(Global.BESHStatNG.Core.regression.Power) Then Return New Global.BESHStatNG.Core.regression.Power(DirectCast(value, Global.BESHStatNG.Core.regression.Power).pwr)
        Throw New NotSupportedException("NB8 request snapshot supports exact built-in link types only; custom mutable links require a separate policy.")
    End Function

    Private Function ReadTerminalCandidate() As NbTerminalCandidate
        If System.Threading.Volatile.Read(pNbFitBusy) <> 0 Then
            Throw New InvalidOperationException("NB8 selected query unavailable while a fit is in progress.")
        End If
        Dim terminal As NbTerminalCandidate = System.Threading.Volatile.Read(pNbTerminal)
        If terminal Is Nothing Then Throw New InvalidOperationException("NB8 selected query requires a successfully published terminal fit.")
        Return terminal
    End Function

    Private Sub RejectRequestMutationWhileBusyCandidate()
        If System.Threading.Volatile.Read(pNbFitBusy) <> 0 Then
            Throw New InvalidOperationException("NB8 request update rejected while a fit is in progress; active request unchanged.")
        End If
    End Sub

    Public Shadows Sub data(x(,) As Double, Optional RowNums() As Integer = Nothing,
                            Optional Offset() As Double = Nothing, Optional Weights() As Double = Nothing)
        SetDataCore(x, RowNums, Offset, Weights)
    End Sub

    Protected Overrides Sub SetDataCore(x(,) As Double, Optional RowNums() As Integer = Nothing, Optional Offset() As Double = Nothing, Optional Weights() As Double = Nothing)
        SyncLock pNbRequestLock
            RejectRequestMutationWhileBusyCandidate()
            If x Is Nothing Then Throw New ArgumentNullException(NameOf(x))
            Dim d As Double(,) = CloneMatrixCandidate(x)
            Dim rows As Integer() = If(RowNums Is Nothing, Nothing, DirectCast(RowNums.Clone(), Integer()))
            Dim offs As Double() = CloneVectorCandidate(Offset)
            Dim ws As Double() = CloneVectorCandidate(Weights)
            MyBase.SetDataCore(d, rows, offs, ws)
            pNbRequestedOffsetPresent = Offset IsNot Nothing
        End SyncLock
    End Sub

    Public Shadows Sub settingInputs(dAlpha As Double, lMaxiter As Integer, dEps As Double)
        SetFitControlsCore(dAlpha, lMaxiter, dEps)
    End Sub

    Protected Overrides Sub SetFitControlsCore(dAlpha As Double, lMaxiter As Integer, dEps As Double)
        SyncLock pNbRequestLock
            RejectRequestMutationWhileBusyCandidate()
            MyBase.SetFitControlsCore(dAlpha, lMaxiter, dEps)
        End SyncLock
    End Sub

    Public Shadows Sub setVarNames(names() As String)
        SetVariableNamesCore(names)
    End Sub

    Protected Overrides Sub SetVariableNamesCore(names() As String)
        SyncLock pNbRequestLock
            RejectRequestMutationWhileBusyCandidate()
            MyBase.SetVariableNamesCore(If(names Is Nothing, Nothing, DirectCast(names.Clone(), String())))
        End SyncLock
    End Sub

    Private Function CreateWorkerCandidate() As GLM_NB
        SyncLock pNbRequestLock
            If pData Is Nothing Then Throw New InvalidOperationException("NB8 fit request has no data.")
            Dim worker As New GLM_NB(CloneLinkCandidate(pLink))
            worker.pNbPrivateWorker = True
            worker.data(CloneMatrixCandidate(pData), If(pRowNums Is Nothing, Nothing, DirectCast(pRowNums.Clone(), Integer())),
                        If(pNbRequestedOffsetPresent, CloneVectorCandidate(pOffset), Nothing), If(pbWeigts, CloneVectorCandidate(pWeights), Nothing))
            worker.setVarNames(If(pVarNames Is Nothing, Nothing, DirectCast(pVarNames.Clone(), String())))
            worker.settingInputs(pAlpha, pMaxiter, pEps)
            worker.startParams = CloneVectorCandidate(startParams)
            worker.bComputeResiduals = bComputeResiduals
            worker.bReturnCov = bReturnCov
            worker.bIterationDetails = bIterationDetails
            worker.bHosmerLemeshow = bHosmerLemeshow
            worker.WlsRidgePenalty = WlsRidgePenalty
            worker.WlsRidgeExcludeIntercept = WlsRidgeExcludeIntercept
            worker.pInnerLoopMaxIter = pInnerLoopMaxIter
            worker.pScaleEstimation = pScaleEstimation
            Return worker
        End SyncLock
    End Function

    ' Compatibility mirrors are published before the selected immutable terminal.
    ' They intentionally do not claim atomicity through inherited GLM fields or
    ' nonselected diagnostic helpers. Selected base getters dispatch to the packet.
    ' Every mutable numeric mirror is a separate clone.
    ' Requested vector presence is metadata, distinct from numerical any-nonzero pbOffset.
    ' The worker captures the request bit; a completed outer accessor captures its packet.
    Friend ReadOnly Property RequestedOffsetPresentCandidate As Boolean
        Get
            If pNbPrivateWorker Then Return pNbRequestedOffsetPresent
            Return ReadTerminalCandidate().RequestedOffsetPresent
        End Get
    End Property

    Private Sub CopyCompatibilityMirrorsCandidate(worker As GLM_NB)
        Me.pNBglm = worker.pNBglm
        Me.results = CloneResultCandidate(worker.results)
        Me.y = CloneVectorCandidate(worker.y)
        Me.x = CloneMatrixCandidate(worker.x)
        Me.mu = CloneVectorCandidate(worker.mu)
        Me.pLin_pred = CloneMatrixCandidate(worker.pLin_pred)
        Me.pFinalWeights = CloneVectorCandidate(worker.pFinalWeights)
        Me.pVarCovar = CloneMatrixCandidate(worker.pNBglm.VarCovar)
        Me.pbVarCovarComputed = True
        Me.pFamily = New Global.BESHStatNG.Core.regression.NegativeBinomial()
        Me.pFamily.pdAlpha = worker.pFamily.pdAlpha
        Me.pNullDeviance = worker.pNullDeviance
        Me.pFinalDeviance = worker.pFinalDeviance
        Me.pNullLogLikelihood = worker.pNullLogLikelihood
        Me.pLastIterLLchange = worker.pLastIterLLchange
        Me.pLastIterDispersionChange = worker.pLastIterDispersionChange
        Me.pNb9TotalWeight = worker.pNb9TotalWeight
        Me.pNb9WeightedLogLikelihood = worker.pNb9WeightedLogLikelihood
        Me.pNb9PhysicalAlphaScore = worker.pNb9PhysicalAlphaScore
        Me.pNb9MaximumJointScore = worker.pNb9MaximumJointScore
        Me.pNb9MinimumCorrelationPivot = worker.pNb9MinimumCorrelationPivot
        Me.pNb9Trace = CloneMatrixCandidate(worker.pNb9Trace)
        Me.pNb9Evaluations = worker.pNb9Evaluations
        Me.pItInfo = CloneMatrixCandidate(worker.pItInfo)
        Me.pIRLSiterations = worker.pIRLSiterations
        Me.p = worker.p : Me.n = worker.n : Me.pbIntercept = worker.pbIntercept
        Me.pBoundaryReportV1 = worker.pBoundaryReportV1
        Me.strError = worker.strError : Me.CompTime = worker.CompTime
        Me.pbConverged = worker.pbConverged
    End Sub

    Public Shadows ReadOnly Property ObservedResponses As Double()
        Get
            Return ReadObservedResponsesCore()
        End Get
    End Property

    Protected Overrides Function ReadObservedResponsesCore() As Double()
            If pNbPrivateWorker Then Return MyBase.ReadObservedResponsesCore()
            Return CloneVectorCandidate(ReadTerminalCandidate().Responses)
    End Function

    Public Shadows ReadOnly Property ObservationWeights As Double()
        Get
            Return ReadObservationWeightsCore()
        End Get
    End Property

    Protected Overrides Function ReadObservationWeightsCore() As Double()
            If pNbPrivateWorker Then Return MyBase.ReadObservationWeightsCore()
            Return CloneVectorCandidate(ReadTerminalCandidate().Weights)
    End Function

    Public Shadows ReadOnly Property PredictedResponses As Double()
        Get
            Return ReadPredictedResponsesCore()
        End Get
    End Property

    Protected Overrides Function ReadPredictedResponsesCore() As Double()
            If pNbPrivateWorker Then Return MyBase.ReadPredictedResponsesCore()
            Return CloneVectorCandidate(ReadTerminalCandidate().Means)
    End Function

    Public Shadows ReadOnly Property Xdata As Double(,)
        Get
            Return ReadDesignCore()
        End Get
    End Property

    Protected Overrides Function ReadDesignCore() As Double(,)
            If pNbPrivateWorker Then Return MyBase.ReadDesignCore()
            Return CloneMatrixCandidate(ReadTerminalCandidate().Design)
    End Function

    Public Shadows ReadOnly Property LinPred As Double()
        Get
            Return ReadLinearPredictorCore()
        End Get
    End Property

    Protected Overrides Function ReadLinearPredictorCore() As Double()
            If pNbPrivateWorker Then Return MyBase.ReadLinearPredictorCore()
            Return CloneVectorCandidate(ReadTerminalCandidate().Predictor)
    End Function

    Public Shadows ReadOnly Property VarCovar As Double(,)
        Get
            Return ReadCovarianceCore()
        End Get
    End Property

    Protected Overrides Function ReadCovarianceCore() As Double(,)
            If pNbPrivateWorker Then Return MyBase.ReadCovarianceCore()
            Return CloneMatrixCandidate(ReadTerminalCandidate().Covariance)
    End Function

    Public Shadows Function FitForEvaluation(includeIntercept As Boolean) As RegressionFitEvaluation
        Dim worker = CreateWorkerCandidate()
        Dim observations = worker.pData.GetLength(0)
        If worker.pWeights.Any(Function(value) value <> 1.0R) Then
            Return RegressionFitEvaluation.Unavailable(observations, "NB2 selection requires unit weights.")
        End If
        worker.profileEvaluationOnly = True
        worker.FitPrivateWorkerCandidate(If(includeIntercept, 1, 0), evaluationOnly:=True)
        CoreServices.Regression.ThrowIfCancellationRequested()
        If Not worker.pbConverged OrElse Not NumericGuards.IsFinite(worker.pNb9WeightedLogLikelihood) Then
            Return RegressionFitEvaluation.Unavailable(observations, "The NB2 joint profile is unavailable.")
        End If
        Return New RegressionFitEvaluation(observations, worker.p, worker.p + 1, worker.pNb9WeightedLogLikelihood)
    End Function

    Public Function GetSelectionEvaluation() As RegressionFitEvaluation
        If Not Converged Then Return RegressionFitEvaluation.Unavailable(0, FitAvailabilityCandidate)
        Dim state = ReadTerminalCandidate()
        Dim observations = If(state.Means Is Nothing, 0, state.Means.Length)
        If Not Converged OrElse Not NumericGuards.IsFinite(state.IcA) OrElse Not NumericGuards.IsFinite(state.LL) Then
            Return RegressionFitEvaluation.Unavailable(observations, "NB2 requires a qualified interior joint fit and unit weights. " & FitAvailabilityCandidate)
        End If
        Dim rank = observations - state.Degrees
        Return New RegressionFitEvaluation(observations, rank, rank + 1, state.LL)
    End Function

    Public Shadows ReadOnly Property LogLikelihood As Double
        Get
            Return ReadLogLikelihoodCore()
        End Get
    End Property

    Protected Overrides Function ReadLogLikelihoodCore() As Double
            If pNbPrivateWorker Then Return pNb9WeightedLogLikelihood
            Return ReadTerminalCandidate().LL
    End Function

    Public Shadows ReadOnly Property LogLikelihoodUnscaled As Double
        Get
            Return ReadUnscaledLogLikelihoodCore()
        End Get
    End Property

    Protected Overrides Function ReadUnscaledLogLikelihoodCore() As Double
            If pNbPrivateWorker Then Return MyBase.ReadUnscaledLogLikelihoodCore()
            Return ReadTerminalCandidate().LLUnscaled
    End Function

    Public Shadows ReadOnly Property DFresid As Integer
        Get
            Return ReadResidualDegreesCore()
        End Get
    End Property

    Protected Overrides Function ReadResidualDegreesCore() As Integer
            If pNbPrivateWorker Then Return MyBase.ReadResidualDegreesCore()
            Return ReadTerminalCandidate().Degrees
    End Function

    Public Shadows ReadOnly Property Converged As Boolean
        Get
            Return ReadConvergedCore()
        End Get
    End Property

    Protected Overrides Function ReadConvergedCore() As Boolean
            If pNbPrivateWorker Then Return MyBase.ReadConvergedCore()
            Return System.Threading.Volatile.Read(pNbFitBusy) = 0 AndAlso System.Threading.Volatile.Read(pNbTerminal) IsNot Nothing
    End Function

    Public Overrides Sub Fit(intercept As Integer, Optional bStartParams As Boolean = False,
                             Optional progress As IProgressReporter = Nothing)
        If System.Threading.Interlocked.CompareExchange(pNbFitBusy, 1, 0) <> 0 Then
            Throw New InvalidOperationException("NB8 overlapping or reentrant Fit rejected before mutation.")
        End If
        Dim accepted As Boolean = False, certifiedBoundary As Boolean = False, terminalInterruption As Boolean = False
        Try
            Dim worker As GLM_NB = CreateWorkerCandidate()
            worker.n = worker.pData.GetLength(0)
            worker.p = worker.pData.GetLength(1) - 1 + intercept
            worker.NegativeBinomialValidateRequest(intercept)
            If bStartParams Then
                If worker.startParams Is Nothing OrElse worker.startParams.Length <> worker.p Then Throw New ArgumentException("NB2 starting coefficient dimension must match the accepted design.")
                For Each value As Double In worker.startParams
                    If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Throw New ArgumentException("NB2 starting coefficients must be finite.")
                Next
            End If
            certifiedBoundary = worker.IsCertifiedInterceptBoundaryCandidate(intercept)
            accepted = True
            System.Threading.Volatile.Write(pNbTerminal, Nothing)
            InvalidateTerminalStateCandidate()
            worker.FitPrivateWorkerCandidate(intercept, bStartParams, progress)
            Dim terminal As New NbTerminalCandidate(worker)
            CoreServices.Regression.ThrowIfCancellationRequested("NB8 calculation cancelled before terminal publication.")
            If CoreServices.Regression.IsInterruptionRequested() Then
                terminalInterruption = True
                Throw New InvalidOperationException("NB8 calculation interrupted before terminal publication; terminal fit unavailable.")
            End If
            CopyCompatibilityMirrorsCandidate(worker)
            System.Threading.Volatile.Write(pNbTerminal, terminal)
            System.Threading.Volatile.Write(pNbAvailability, "FINITE_POSITIVE_LOCAL_ESTIMATE_AVAILABLE")
        Catch ex As Exception
            If accepted Then
                System.Threading.Volatile.Write(pNbAvailability, If(certifiedBoundary, "DEMONSTRATED_POISSON_BOUNDARY_NO_FINITE_POSITIVE_ESTIMATE", If(IsDeclaredInterruptionCandidate(ex, terminalInterruption), "INTERRUPTED_ACCEPTED_FIT", "FINITE_POSITIVE_ESTIMATE_UNAVAILABLE")))
                InvalidateTerminalStateCandidate()
                System.Threading.Volatile.Write(pNbTerminal, Nothing)
            End If
            Throw
        Finally
            System.Threading.Interlocked.Exchange(pNbFitBusy, 0)
        End Try
    End Sub

    Private Shared Function IsDeclaredInterruptionCandidate(ex As Exception, terminalInterruption As Boolean) As Boolean
        If TypeOf ex Is OperationCanceledException OrElse terminalInterruption Then Return True
        Dim origin As Reflection.MethodBase = ex.TargetSite
        Return TypeOf ex Is InvalidOperationException AndAlso
            String.Equals(ex.Message, "NB9 profile interrupted; terminal result unavailable.", StringComparison.Ordinal) AndAlso
            origin IsNot Nothing AndAlso origin.DeclaringType Is GetType(GLM_NB) AndAlso
            String.Equals(origin.Name, "NegativeBinomialEvaluate", StringComparison.Ordinal)
    End Function

    ' NONSHIPPING NB9 bounded local-profile estimator. No global-MLE claim.
    Private Const NegativeBinomialMinimumAlpha As Double = 0.00000001
    Private Const NegativeBinomialMaximumAlpha As Double = 10000.0
    Private Const NegativeBinomialBetaScoreTolerance As Double = 0.0000000001
    Private Const NegativeBinomialAlphaScoreTolerance As Double = 0.000000000001
    Private Const NegativeBinomialPhysicalAlphaScoreTolerance As Double = 0.000000001
    Private Const NegativeBinomialMaximumEvaluations As Integer = 256
    Private profileEvaluationOnly As Boolean
    Private pNb9TotalWeight As Double
    Private pNb9WeightedLogLikelihood As Double
    Private pNb9PhysicalAlphaScore As Double
    Private pNb9MaximumJointScore As Double
    Private pNb9MinimumCorrelationPivot As Double
    Private pNb9Trace As Double(,)
    Private pNb9Evaluations As Integer

    Private NotInheritable Class NegativeBinomialProfilePoint
        Public Alpha As Double
        Public Objective As Double
        Public AlphaScore As Double
        Public BetaScore As Double
        Public NormalizedAlphaScore As Double
        Public Mean As GLM
    End Class

    Private Shared Function NegativeBinomialFinite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared Function NegativeBinomialLog1p(value As Double) As Double
        Dim rounded As Double = 1.0 + value
        If rounded = 1.0 Then Return value
        Return Math.Log(rounded) - ((rounded - 1.0) - value) / rounded
    End Function

    Private Shared Sub NegativeBinomialAdd(ByRef sum As Double, ByRef correction As Double, value As Double)
        Dim adjusted As Double = value - correction, updated As Double = sum + adjusted
        correction = (updated - sum) - adjusted : sum = updated
    End Sub

    ' B(t)=[log1p(t)-t/(1+t)]/t^2; C(t)=B'(t).
    ' For t<=1/8 the 32-term tails are below the displayed analytical geometric bounds.
    Private Shared Sub NegativeBinomialRatios(t As Double, ByRef b As Double, ByRef c As Double)
        If t <= 0.125 Then
            b = 0.0 : c = 0.0
            Dim bc As Double = 0.0, cc As Double = 0.0, power As Double = 1.0
            For k As Integer = 0 To 31
                Dim sign As Double = If(k Mod 2 = 0, 1.0, -1.0)
                NegativeBinomialAdd(b, bc, sign * (k + 1.0) / (k + 2.0) * power)
                If k > 0 Then NegativeBinomialAdd(c, cc, sign * k * (k + 1.0) / (k + 2.0) * If(t = 0.0, If(k = 1, 1.0, 0.0), power / t))
                power *= t
            Next
        Else
            Dim remainder As Double = NegativeBinomialLog1p(t) - t / (1.0 + t)
            b = remainder / (t * t)
            c = 1.0 / (t * (1.0 + t) * (1.0 + t)) - 2.0 * remainder / (t * t * t)
        End If
    End Sub

    Private Sub NegativeBinomialValidateRequest(intercept As Integer)
        If pLink Is Nothing OrElse pLink.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.Log) Then Throw New NotSupportedException("NB9 bounded estimator requires the exact Log link type.")
        If intercept <> 0 AndAlso intercept <> 1 Then Throw New ArgumentOutOfRangeException(NameOf(intercept))
        If n < 2 OrElse n > 1024 OrElse p < 1 OrElse p > 16 OrElse n <= p Then Throw New InvalidOperationException("NB9 bounded estimator requires 2..1024 rows, 1..16 parameters and n>p.")
        If pMaxiter < 8 OrElse Not NegativeBinomialFinite(pEps) OrElse pEps <= 0.0 OrElse Not NegativeBinomialFinite(pAlpha) OrElse pAlpha <= 0.0 OrElse pAlpha >= 1.0 Then Throw New InvalidOperationException("NB9 fit controls are outside the explicit candidate domain.")
        If pWeights Is Nothing OrElse pWeights.Length <> n OrElse pOffset Is Nothing OrElse pOffset.Length <> n Then Throw New InvalidOperationException("NB9 requires matched weight and offset arrays.")
        Dim countWork As Double = 0.0, total As Double = 0.0, correction As Double = 0.0
        For i As Integer = 0 To n - 1
            Dim response As Double = pData(i, 0), wi As Double = pWeights(i)
            If Not NegativeBinomialFinite(response) OrElse response < 0.0 OrElse response > 4096.0 OrElse response <> Math.Floor(response) Then Throw New InvalidOperationException("NB9 finite-product reference domain requires integer counts 0..4096, including zero-weight rows.")
            If Not NegativeBinomialFinite(wi) OrElse wi < 0.0 OrElse Not NegativeBinomialFinite(pOffset(i)) Then Throw New InvalidOperationException("NB9 requires finite nonnegative weights and finite offsets.")
            countWork += response
            If countWork > 65536.0 Then Throw New InvalidOperationException("NB9 total finite-count work cap exceeded.")
            NegativeBinomialAdd(total, correction, wi)
            For j As Integer = 0 To pData.GetLength(1) - 1
                If Not NegativeBinomialFinite(pData(i, j)) Then Throw New InvalidOperationException("NB9 requires finite input cells.")
            Next
        Next
        If Not NegativeBinomialFinite(total) OrElse total <= 0.0 Then Throw New InvalidOperationException("NB9 requires finite positive total weight.")
        pNb9TotalWeight = total
    End Sub

    Private Function NegativeBinomialBetaScore(model As GLM, alpha As Double) As Double
        Dim maximum As Double = 0.0
        For j As Integer = 0 To p - 1
            Dim score As Double = 0.0, norm As Double = 0.0, sc As Double = 0.0, nc As Double = 0.0
            For i As Integer = 0 To n - 1
                Dim wi As Double = pWeights(i) / pNb9TotalWeight, xx As Double = model.x(i, j)
                NegativeBinomialAdd(score, sc, wi * xx * (model.y(i) - model.mu(i)) / (1.0 + alpha * model.mu(i)))
                NegativeBinomialAdd(norm, nc, wi * Math.Abs(xx) * Math.Max(1.0, model.y(i)))
            Next
            If norm <= 0.0 OrElse Not NegativeBinomialFinite(score) OrElse Not NegativeBinomialFinite(norm) Then Return Double.PositiveInfinity
            maximum = Math.Max(maximum, Math.Abs(score) / norm)
        Next
        Return maximum
    End Function

    Private Function NegativeBinomialAlphaScore(model As GLM, alpha As Double) As Double
        Dim score As Double = 0.0, correction As Double = 0.0
        For i As Integer = 0 To n - 1
            Dim wi As Double = pWeights(i) / pNb9TotalWeight
            If wi = 0.0 Then Continue For
            Dim yy As Double = model.y(i), mm As Double = model.mu(i), term As Double
            If alpha = 0.0 Then
                term = 0.5 * ((yy - mm) * (yy - mm) - yy)
            Else
                Dim scaled As Double = 0.0, information As Double = 0.0
                If Global.BESHStatNG.Core.regression.NegativeBinomial.TryNearPoissonThetaScaled(yy, mm, 1.0 / alpha, scaled, information) Then
                    term = -scaled
                Else
                    Dim first As Double = 0.0, fc As Double = 0.0
                    For j As Integer = 1 To Convert.ToInt32(yy) - 1 : NegativeBinomialAdd(first, fc, j / (1.0 + j * alpha)) : Next
                    Dim b As Double, c As Double : NegativeBinomialRatios(alpha * mm, b, c)
                    term = first + mm * mm * b - yy * mm / (1.0 + alpha * mm)
                End If
            End If
            NegativeBinomialAdd(score, correction, wi * term)
        Next
        Return score
    End Function

    Private Function NegativeBinomialAlphaNorm() As Double
        Dim total As Double = 0.0, correction As Double = 0.0
        For i As Integer = 0 To n - 1 : NegativeBinomialAdd(total, correction, pWeights(i) / pNb9TotalWeight * Math.Max(1.0, pData(i, 0)) ^ 2) : Next
        Return total
    End Function

    Private Function NegativeBinomialEvaluate(alpha As Double, intercept As Integer, starts As Double(),
                                 trace As List(Of Double()), progress As IProgressReporter) As NegativeBinomialProfilePoint
        CoreServices.Regression.ThrowIfCancellationRequested("NB9 profile evaluation cancelled.")
        If CoreServices.Regression.IsInterruptionRequested() Then Throw New InvalidOperationException("NB9 profile interrupted; terminal result unavailable.")
        pNb9Evaluations += 1
        If pNb9Evaluations > NegativeBinomialMaximumEvaluations Then Throw New InvalidOperationException("NB9 profile evaluation budget exhausted.")
        Dim family As Global.BESHStatNG.Core.regression.Family = If(alpha = 0.0, DirectCast(New Global.BESHStatNG.Core.regression.Poisson(), Global.BESHStatNG.Core.regression.Family), New Global.BESHStatNG.Core.regression.NegativeBinomial(alpha))
        Dim model As New GLM(family, New Global.BESHStatNG.Core.regression.Log())
        model.data(pData, pRowNums, If(pbOffset, pOffset, Nothing), pWeights)
        model.setVarNames(pVarNames)
        Dim innerTolerance As Double = Math.Max(0.000000000001, Math.Min(0.00000001, pEps)) * pNb9TotalWeight
        If Not NegativeBinomialFinite(innerTolerance) OrElse innerTolerance <= 0.0 Then Throw New InvalidOperationException("NB9 scaled inner tolerance unavailable.")
        model.startParams = CloneVectorCandidate(starts)
        model.settingInputs(pAlpha, pMaxiter, innerTolerance)
        If profileEvaluationOnly Then
            model.Estimate(intercept, starts IsNot Nothing)
        Else
            model.Fit(intercept, starts IsNot Nothing)
        End If
        If Not model.Converged OrElse model.results Is Nothing OrElse model.mu Is Nothing Then Throw New InvalidOperationException("NB9 initial conditional mean fit failed; grid incomplete at alpha=" & alpha.ToString("R", System.Globalization.CultureInfo.InvariantCulture))
        NegativeBinomialPolishMean(model, alpha)
        Dim betaScore As Double = NegativeBinomialBetaScore(model, alpha)
        Dim objective As Double = 0.0, compensation As Double = 0.0
        For i As Integer = 0 To n - 1
            If Not NegativeBinomialFinite(model.mu(i)) OrElse model.mu(i) <= 0.0 Then Throw New InvalidOperationException("NB9 fitted mean is outside the finite positive domain.")
            If pWeights(i) = 0.0 Then Continue For
            NegativeBinomialAdd(objective, compensation, pWeights(i) / pNb9TotalWeight * family.loglike_obs(model.y(i), model.mu(i), 1.0))
        Next
        Dim alphaScore As Double = NegativeBinomialAlphaScore(model, alpha), scaledAlpha As Double = Math.Abs(alphaScore) * Math.Max(1.0, alpha) / NegativeBinomialAlphaNorm()
        If Not NegativeBinomialFinite(objective) OrElse Not NegativeBinomialFinite(alphaScore) Then Throw New InvalidOperationException("NB9 objective/score unavailable.")
        Dim row(p + 5) As Double
        For j As Integer = 0 To p - 1 : row(j) = model.results.Coeffs_est(j) : Next
        row(p) = alpha : row(p + 1) = objective : row(p + 2) = alphaScore : row(p + 3) = scaledAlpha : row(p + 4) = betaScore : row(p + 5) = pNb9Evaluations
        trace.Add(row)
        If progress IsNot Nothing Then progress.Report(Math.Min(99, pNb9Evaluations), "NB9 bounded profile evaluation " & pNb9Evaluations.ToString(System.Globalization.CultureInfo.InvariantCulture))
        Return New NegativeBinomialProfilePoint With {.Alpha = alpha, .Objective = objective, .AlphaScore = alphaScore, .BetaScore = betaScore, .NormalizedAlphaScore = scaledAlpha, .Mean = model}
    End Function

    Private Function NegativeBinomialRefine(low As NegativeBinomialProfilePoint, high As NegativeBinomialProfilePoint, intercept As Integer,
                               starts As Double(), trace As List(Of Double()), progress As IProgressReporter) As NegativeBinomialProfilePoint
        Dim best As NegativeBinomialProfilePoint = If(low.NormalizedAlphaScore < high.NormalizedAlphaScore, low, high)
        Dim lowInterpolation As Double = low.AlphaScore, highInterpolation As Double = high.AlphaScore
        Dim lastUpdatedSide As Integer = 0
        For iteration As Integer = 1 To Math.Min(128, pMaxiter)
            If NegativeBinomialAlphaQualified(best) Then Return best
            Dim lo As Double = Math.Log(low.Alpha), hi As Double = Math.Log(high.Alpha)
            Dim trial As Double = (lo * highInterpolation - hi * lowInterpolation) / (highInterpolation - lowInterpolation)
            If Not NegativeBinomialFinite(trial) OrElse trial <= lo OrElse trial >= hi Then trial = 0.5 * (lo + hi)
            Dim point As NegativeBinomialProfilePoint = NegativeBinomialEvaluate(Math.Exp(trial), intercept, starts, trace, progress)
            If point.NormalizedAlphaScore < best.NormalizedAlphaScore Then best = point
            ' Illinois interpolation weights improve an unchanged-endpoint stall.
            ' Stored actual scores/signs are never rescaled or used as new evidence.
            If point.AlphaScore > 0.0 Then
                low = point : lowInterpolation = point.AlphaScore
                highInterpolation = If(lastUpdatedSide = 1, highInterpolation * 0.5, high.AlphaScore)
                lastUpdatedSide = 1
            Else
                high = point : highInterpolation = point.AlphaScore
                lowInterpolation = If(lastUpdatedSide = -1, lowInterpolation * 0.5, low.AlphaScore)
                lastUpdatedSide = -1
            End If
        Next
        If Not NegativeBinomialAlphaQualified(best) Then Throw New InvalidOperationException("NB9 profile score refinement budget exhausted.")
        Return best
    End Function

    Private Function NegativeBinomialObservedPositive(point As NegativeBinomialProfilePoint, ByRef minimumPivot As Double) As Boolean
        Dim model As GLM = point.Mean, alpha As Double = point.Alpha
        Dim information(p, p) As Double
        For i As Integer = 0 To n - 1
            Dim wi As Double = pWeights(i) / pNb9TotalWeight, yy As Double = model.y(i), mm As Double = model.mu(i), denom As Double = 1.0 + alpha * mm
            If wi = 0.0 Then Continue For
            For j As Integer = 0 To p - 1
                For k As Integer = 0 To p - 1 : information(j, k) += wi * model.x(i, j) * model.x(i, k) * mm * (1.0 + alpha * yy) / (denom * denom) : Next
                Dim cross As Double = wi * model.x(i, j) * mm * (yy - mm) / (denom * denom)
                information(j, p) += cross : information(p, j) += cross
            Next
            Dim sum As Double = 0.0, correction As Double = 0.0
            For j As Integer = 1 To Convert.ToInt32(yy) - 1 : NegativeBinomialAdd(sum, correction, (j / (1.0 + j * alpha)) ^ 2) : Next
            Dim b As Double, c As Double : NegativeBinomialRatios(alpha * mm, b, c)
            information(p, p) += wi * (sum - mm ^ 3 * c - yy * mm * mm / (denom * denom))
        Next
        Dim normalized(p, p) As Double
        For j As Integer = 0 To p
            If Not NegativeBinomialFinite(information(j, j)) OrElse information(j, j) <= 0.0 Then Return False
            For k As Integer = 0 To p
                If information(k, k) <= 0.0 OrElse Not NegativeBinomialFinite(information(k, k)) Then Return False
                normalized(j, k) = information(j, k) / Math.Sqrt(information(j, j) * information(k, k))
            Next
        Next
        Dim fault As Integer = 0
        Dim chol As Double(,) = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(normalized, fault, False)
        If fault <> 0 Then Return False
        minimumPivot = 1.0
        For j As Integer = 0 To p : minimumPivot = Math.Min(minimumPivot, chol(j, j) * chol(j, j)) : Next
        Return minimumPivot > 0.0000000001
    End Function

    Private Function NegativeBinomialSelect(intercept As Integer, bStartParams As Boolean, progress As IProgressReporter) As NegativeBinomialProfilePoint
        Dim trace As New List(Of Double()), points As New List(Of NegativeBinomialProfilePoint)(), candidates As New List(Of NegativeBinomialProfilePoint)()
        pNb9Evaluations = 0
        Dim poisson As NegativeBinomialProfilePoint = NegativeBinomialEvaluate(0.0, intercept, If(bStartParams, startParams, Nothing), trace, progress)
        Dim starts As Double() = CloneVectorCandidate(poisson.Mean.results.Coeffs_est)
        For grid As Integer = 0 To 24
            Dim alpha As Double = Math.Exp(Math.Log(NegativeBinomialMinimumAlpha) + grid * (Math.Log(NegativeBinomialMaximumAlpha) - Math.Log(NegativeBinomialMinimumAlpha)) / 24.0)
            points.Add(NegativeBinomialEvaluate(alpha, intercept, starts, trace, progress))
        Next
        For j As Integer = 0 To points.Count - 1
            If NegativeBinomialAlphaQualified(points(j)) Then candidates.Add(points(j))
            If j > 0 AndAlso points(j - 1).AlphaScore > 0.0 AndAlso points(j).AlphaScore < 0.0 Then candidates.Add(NegativeBinomialRefine(points(j - 1), points(j), intercept, starts, trace, progress))
        Next
        Dim best As NegativeBinomialProfilePoint = Nothing, pivot As Double = Double.NaN
        For Each point As NegativeBinomialProfilePoint In candidates
            Dim currentPivot As Double = Double.NaN
            If point.Alpha <= NegativeBinomialMinimumAlpha * 1.0001 OrElse point.Alpha >= NegativeBinomialMaximumAlpha / 1.0001 Then Continue For
            If point.BetaScore > NegativeBinomialBetaScoreTolerance OrElse Not NegativeBinomialAlphaQualified(point) OrElse Not NegativeBinomialObservedPositive(point, currentPivot) Then Continue For
            If best Is Nothing OrElse point.Objective > best.Objective Then best = point : pivot = currentPivot
        Next
        If best Is Nothing Then Throw New InvalidOperationException("NB9 found no qualified finite-interior local profile maximum; boundary/edge/unresolved domain unavailable.")
        Dim margin As Double = 0.00000000001 * (1.0 + Math.Abs(best.Objective))
        If best.Objective <= poisson.Objective + margin Then Throw New InvalidOperationException("NB9 finite-interior improvement over Poisson boundary was not established; unavailable.")
        For Each point As NegativeBinomialProfilePoint In points
            If point.Objective > best.Objective + margin Then Throw New InvalidOperationException("NB9 scanned profile point exceeds selected local candidate; unavailable.")
        Next
        For Each delta As Double In New Double() {-0.01, -0.001, 0.001, 0.01}
            Dim alpha As Double = best.Alpha * Math.Exp(delta)
            If alpha < NegativeBinomialMinimumAlpha OrElse alpha > NegativeBinomialMaximumAlpha Then Throw New InvalidOperationException("NB9 local no-improvement challenge crosses profile bounds.")
            Dim challenge As NegativeBinomialProfilePoint = NegativeBinomialEvaluate(alpha, intercept, starts, trace, progress)
            If challenge.Objective > best.Objective + margin Then Throw New InvalidOperationException("NB9 finite local profile challenge improves selected candidate; unavailable.")
        Next
        ReDim pNb9Trace(trace.Count - 1, p + 5)
        For i As Integer = 0 To trace.Count - 1 : For j As Integer = 0 To p + 5 : pNb9Trace(i, j) = trace(i)(j) : Next : Next
        pNb9WeightedLogLikelihood = best.Objective * pNb9TotalWeight
        pNb9PhysicalAlphaScore = Math.Abs(best.AlphaScore) * Math.Max(1.0, best.Alpha)
        pNb9MaximumJointScore = Math.Max(best.BetaScore, best.NormalizedAlphaScore)
        pNb9MinimumCorrelationPivot = pivot
        Return best
    End Function

    ' A converged legacy GLM supplies an initialization only. For fixed alpha
    ' the log-link NB mean objective is strictly concave on a full-rank finite
    ' weighted design. This bounded observed-Newton polish has its own score
    ' acceptance and does not accept an initially failed GLM fit.
    Private Sub NegativeBinomialPolishMean(model As GLM, alpha As Double)
        Dim beta As Double() = CloneVectorCandidate(model.results.Coeffs_est)
        Dim family As Global.BESHStatNG.Core.regression.Family = model.pFamily
        For iteration As Integer = 0 To 15
            Dim scoreNorm As Double = NegativeBinomialBetaScore(model, alpha)
            If scoreNorm <= 0.000000000001 Then Exit For
            Dim information(p - 1, p - 1) As Double, score(p - 1) As Double
            For i As Integer = 0 To n - 1
                Dim wi As Double = pWeights(i) / pNb9TotalWeight, mm As Double = model.mu(i), yy As Double = model.y(i)
                Dim denom As Double = 1.0 + alpha * mm
                For j As Integer = 0 To p - 1
                    score(j) += wi * model.x(i, j) * (yy - mm) / denom
                    For k As Integer = 0 To p - 1
                        information(j, k) += wi * model.x(i, j) * model.x(i, k) * mm * (1.0 + alpha * yy) / (denom * denom)
                    Next
                Next
            Next
            Dim fault As Integer = 0
            Dim chol As Double(,) = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(information, fault, False)
            If fault <> 0 Then Throw New InvalidOperationException("NB9 conditional mean Newton information is not positive definite.")
            Dim direction As Double() = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(chol, score)
            Dim currentObjective As Double = 0.0, correction As Double = 0.0, directional As Double = 0.0
            For i As Integer = 0 To n - 1
                If pWeights(i) > 0.0 Then NegativeBinomialAdd(currentObjective, correction, pWeights(i) / pNb9TotalWeight * family.loglike_obs(model.y(i), model.mu(i), 1.0))
            Next
            For j As Integer = 0 To p - 1 : directional += score(j) * direction(j) : Next
            If Not NegativeBinomialFinite(directional) OrElse directional < 0.0 Then Throw New InvalidOperationException("NB9 conditional mean Newton direction failed the ascent qualification.")
            Dim accepted As Boolean = False, stepSize As Double = 1.0
            For halving As Integer = 0 To 23
                Dim trialBeta(p - 1) As Double
                For j As Integer = 0 To p - 1 : trialBeta(j) = beta(j) + stepSize * direction(j) : Next
                Dim eta As Double(,) = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Add(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(model.x, trialBeta), model.pOffset)
                Dim trialMu(n - 1) As Double, objective As Double = 0.0, compensation As Double = 0.0, finite As Boolean = True
                For i As Integer = 0 To n - 1
                    trialMu(i) = Math.Exp(eta(i, 0))
                    If Not NegativeBinomialFinite(trialMu(i)) OrElse trialMu(i) <= 0.0 Then finite = False : Exit For
                    If pWeights(i) > 0.0 Then NegativeBinomialAdd(objective, compensation, pWeights(i) / pNb9TotalWeight * family.loglike_obs(model.y(i), trialMu(i), 1.0))
                Next
                Dim margin As Double = 0.00000000000001 * (1.0 + Math.Abs(currentObjective))
                If finite AndAlso NegativeBinomialFinite(objective) AndAlso objective >= currentObjective + 0.0001 * stepSize * directional - margin Then
                    beta = trialBeta : model.mu = trialMu : model.pLin_pred = eta
                    model.results.Coeffs_est = CloneVectorCandidate(beta)
                    accepted = True : Exit For
                End If
                stepSize *= 0.5
            Next
            If Not accepted Then Throw New InvalidOperationException("NB9 conditional mean Newton line-search budget exhausted.")
        Next
        If NegativeBinomialBetaScore(model, alpha) > NegativeBinomialBetaScoreTolerance Then Throw New InvalidOperationException("NB9 polished conditional mean score did not meet its explicit tolerance.")
        model.pFinalDeviance = family.Deviance(model.y, model.mu)
        ReDim model.pFinalWeights(n - 1)
        For i As Integer = 0 To n - 1
            model.pFinalWeights(i) = model.pWeights(i) / (model.pLink.deriv(model.mu(i)) ^ 2 * family.Variance(model.mu(i)))
        Next
        If profileEvaluationOnly Then Return
        Dim covariance As Double(,) = model.computeVarCovar(True)
        For j As Integer = 0 To p - 1
            model.results.Coeffs_SEs(j) = Math.Sqrt(covariance(j, j) * model.CoefficientInferenceScale())
            model.results.Coeffs_SEsT(j) = model.results.Coeffs_SEs(j)
        Next
    End Sub

    Private Shared Function NegativeBinomialAlphaQualified(point As NegativeBinomialProfilePoint) As Boolean
        Return point.NormalizedAlphaScore <= NegativeBinomialAlphaScoreTolerance AndAlso
               Math.Abs(point.AlphaScore) * Math.Max(1.0, point.Alpha) <= NegativeBinomialPhysicalAlphaScoreTolerance
    End Function

End Class
