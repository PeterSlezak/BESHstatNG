Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Numerics
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.Resampling

Namespace Agreement

    ''' <summary>
    ''' Implements ordinary or repeated-measures Bland–Altman agreement analysis for two paired measurement methods.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' When <see cref="BlandAltmanOptions.SubjectIds"/> is <c>Nothing</c>, the class performs the standard paired
    ''' Bland–Altman analysis.
    ''' </para>
    ''' <para>
    ''' When <see cref="BlandAltmanOptions.SubjectIds"/> is supplied, the class attempts a repeated-measures analysis
    ''' using the wide paired input format: one row per paired observation with aligned <c>SubjectID</c>,
    ''' <c>Reference</c>, and <c>Test</c> values.
    ''' </para>
    ''' <para>
    ''' In repeated-measures mode, the bias is still the overall mean of the transformed paired differences, while the
    ''' agreement limits are based on the pooled within-subject standard deviation of the differences:
    ''' </para>
    ''' <para>
    ''' <c>s_w² = ΣΣ(d_ij − d̄_i)² / Σ(n_i − 1)</c>
    ''' </para>
    ''' <para>
    ''' and the repeated-measures limits of agreement are reported as:
    ''' </para>
    ''' <para>
    ''' <c>bias ± 1.96 · s_w</c>
    ''' </para>
    ''' <para>
    ''' This provides a practical repeated-measures Bland–Altman implementation while preserving the existing
    ''' <see cref="BlandAltmanOptions"/> and <see cref="BlandAltmanResult"/> types already used by the project.
    ''' Additional repeated-measures details are exposed through the returned <see cref="BlandAltmanResult"/> object,
    ''' reporting tables, plotting fields, And the <see cref="BlandAltmanResult.Notes"/> field.
    ''' </para>
    ''' </remarks>
    Public Class BlandAltmanAgreement

        Private Const DefaultLoAMultiplier As Double = 1.96

        Private ReadOnly pVarX As String
        Private ReadOnly pVarY As String
        Private ReadOnly pReferenceData As Double()
        Private ReadOnly pTestData As Double()

        Private pOptions As BlandAltmanOptions
        Private pResult As BlandAltmanResult
        Private pIsFitted As Boolean = False
        Private pPlotXLabel As String = String.Empty
        Private pPlotYLabel As String = String.Empty
        Private pScaleNote As String = String.Empty
        Private pDroppedPairCount As Integer = 0

        Private pUsedRepeatedModel As Boolean = False
        Private pSubjectCount As Integer = 0
        Private pExcludedSubjectCount As Integer = 0
        Private pWithinSubjectSD As Double = Double.NaN
        Private pSubjectMeanPlotX As Double() = Nothing
        Private pSubjectMeanPlotY As Double() = Nothing
        Private pSubjectLabels As Object() = Nothing
        Private pFittedIndices As List(Of Integer)
        Private pRepeatedIndices As List(Of Integer)
        Private pSubjectMeanIndices As List(Of Integer())
        Friend Property RecordSourceMembership As Boolean
        Friend Property FitCancellation As Threading.CancellationToken

        Friend Function FittedSourceMembership() As (Observations As Integer(), RepeatedSD As Integer(), SubjectMeans As Integer()())
            If Not pIsFitted OrElse pFittedIndices Is Nothing Then Throw New InvalidOperationException("Fit source membership was not captured.")
            Return (pFittedIndices.ToArray(), pRepeatedIndices.ToArray(),
                pSubjectMeanIndices.Select(Function(indices) DirectCast(indices.Clone(), Integer())).ToArray())
        End Function

        Private pBootstrapRunInfo As ResamplingRunInfo = Nothing
        Private pJackknifeRunInfo As ResamplingRunInfo = Nothing
        Private pWithinOmissions As (Attempted As Integer, Used As Integer)?
        Private pTrendAnchor As (X As Double, Y As Double)?

        Friend ReadOnly Property FittedTrendAnchor As (X As Double, Y As Double)?
            Get
                Return If(pIsFitted, pTrendAnchor, Nothing)
            End Get
        End Property

        Friend ReadOnly Property FittedJackknifeCounts As (Attempted As Integer, Used As Integer)?
            Get
                If Not pIsFitted Then Return Nothing
                If pWithinOmissions.HasValue Then Return pWithinOmissions
                If pJackknifeRunInfo Is Nothing Then Return Nothing
                Return (pJackknifeRunInfo.ReplicatesUsed + pJackknifeRunInfo.FailedReplicates, pJackknifeRunInfo.ReplicatesUsed)
            End Get
        End Property

        Friend ReadOnly Property FittedBootstrapSeed As Integer?
            Get
                If Not pIsFitted OrElse pBootstrapRunInfo Is Nothing OrElse pBootstrapRunInfo.SeedUsed = Integer.MinValue Then Return Nothing
                Return pBootstrapRunInfo.SeedUsed
            End Get
        End Property

        ''' <summary>
        ''' Initializes a new Bland–Altman agreement-analysis object for two paired numeric variables.
        ''' </summary>
        ''' <param name="dataX">Numeric observations for the reference method.</param>
        ''' <param name="dataY">Numeric observations for the test method.</param>
        ''' <param name="varX">Display name for the reference method.</param>
        ''' <param name="varY">Display name for the test method.</param>
        ''' <param name="opts">Optional Bland–Altman configuration. If <c>Nothing</c>, a new <see cref="BlandAltmanOptions"/> instance is used.</param>
        Public Sub New(dataX As Double(),
                       dataY As Double(),
                       varX As String,
                       varY As String,
                       Optional opts As BlandAltmanOptions = Nothing)

            If dataX Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(dataX)))
            If dataY Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(dataY)))
            If dataX.Length <> dataY.Length Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("Reference and test arrays must have the same length."))
            End If
            If dataX.Length < 3 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("At least 3 paired observations are required for Bland–Altman analysis."))
            End If

            Me.pReferenceData = CType(dataX.Clone(), Double())
            Me.pTestData = CType(dataY.Clone(), Double())
            Me.pVarX = If(String.IsNullOrWhiteSpace(varX), "Reference", varX)
            Me.pVarY = If(String.IsNullOrWhiteSpace(varY), "Test", varY)
            Me.pOptions = NormalizeOptions(opts)
        End Sub

        ''' <summary>
        ''' Gets or sets the options currently used by the agreement object.
        ''' </summary>
        Public Property Options As BlandAltmanOptions
            Get
                Return pOptions
            End Get
            Set(value As BlandAltmanOptions)
                pOptions = NormalizeOptions(value)
                ResetFitState()
            End Set
        End Property

        ''' <summary>
        ''' Gets a value indicating whether the last successful fit used repeated-measures Bland–Altman logic.
        ''' </summary>
        Public ReadOnly Property UsedRepeatedModel As Boolean
            Get
                Return pUsedRepeatedModel
            End Get
        End Property

        ''' <summary>
        ''' Gets the number of distinct subjects used in the last repeated-measures fit.
        ''' </summary>
        Public ReadOnly Property SubjectCount As Integer
            Get
                Return pSubjectCount
            End Get
        End Property

        ''' <summary>
        ''' Gets the number of subjects excluded from repeated-measures variance estimation in the last fit.
        ''' </summary>
        Public ReadOnly Property ExcludedSubjectCount As Integer
            Get
                Return pExcludedSubjectCount
            End Get
        End Property

        ''' <summary>
        ''' Gets the pooled within-subject standard deviation used in the last repeated-measures fit.
        ''' </summary>
        Public ReadOnly Property WithinSubjectSD As Double
            Get
                Return pWithinSubjectSD
            End Get
        End Property

        ''' <summary>
        ''' Gets the last computed Bland–Altman result.
        ''' </summary>
        Public ReadOnly Property Result As BlandAltmanResult
            Get
                Return pResult
            End Get
        End Property

        ''' <summary>
        ''' Fits ordinary or repeated-measures Bland–Altman analysis and returns the computed result object.
        ''' </summary>
        ''' <returns>
        ''' A <see cref="BlandAltmanResult"/> containing the bias estimate, limits of agreement, confidence intervals,
        ''' plotting coordinates, and an optional proportional-bias test result.
        ''' </returns>
        ''' <remarks>
        ''' <para>
        ''' The analysis mode is controlled by <see cref="BlandAltmanOptions.Mode"/>:
        ''' </para>
        ''' <list type="bullet">
        '''   <item><description><see cref="RepeatedBlandAltmanMode.SimplePairs"/> always uses ordinary Bland–Altman.</description></item>
        '''   <item><description><see cref="RepeatedBlandAltmanMode.RepeatedBySubject"/> requires repeated-measures analysis using subject IDs.</description></item>
        '''   <item><description><see cref="RepeatedBlandAltmanMode.Auto"/> uses repeated-measures analysis when subject IDs are supplied, otherwise ordinary Bland–Altman.</description></item>
        ''' </list>
        ''' <para>
        ''' If repeated-measures requirements are not met, the method either falls back to ordinary Bland–Altman or throws,
        ''' depending on <see cref="BlandAltmanOptions.AllowFallbackToSimple"/>.
        ''' </para>
        ''' <para>
        ''' When repeated-measures analysis is active and a bootstrap confidence-interval method is requested,
        ''' this implementation uses a clustered bootstrap that resamples whole subjects with replacement rather than
        ''' individual rows, preserving within-subject dependence.
        ''' </para>
        ''' </remarks>
        Public Function Fit(Optional randomSeed As Integer = Integer.MinValue) As BlandAltmanResult
            FitCancellation.ThrowIfCancellationRequested()
            Dim opts As BlandAltmanOptions = NormalizeOptions(Me.Options)
            ValidateOptions(opts)
            ResetFitState()

            Dim requireSubjectIds As Boolean
            Select Case opts.Mode
                Case RepeatedBlandAltmanMode.RepeatedBySubject
                    requireSubjectIds = True
                Case RepeatedBlandAltmanMode.Auto
                    requireSubjectIds = (opts.SubjectIds IsNot Nothing)
                Case Else
                    requireSubjectIds = False
            End Select
            If opts.Mode = RepeatedBlandAltmanMode.RepeatedBySubject AndAlso opts.SubjectIds Is Nothing Then
                Throw New InvalidOperationException("Repeated Bland–Altman requires a usable subject ID range. Supply subject IDs or select Automatic or Simple.")
            End If

            pFittedIndices = If(RecordSourceMembership, New List(Of Integer), Nothing)
            pRepeatedIndices = If(RecordSourceMembership, New List(Of Integer), Nothing)
            pSubjectMeanIndices = If(RecordSourceMembership, New List(Of Integer()), Nothing)
            Dim filtered = FilterFinitePairsAndSubjects(pReferenceData, pTestData, opts.SubjectIds, requireSubjectIds, pFittedIndices)
            Dim x As Double() = filtered.Reference
            Dim y As Double() = filtered.Test
            Dim subjectIds As Object() = filtered.SubjectIds
            pDroppedPairCount = filtered.DroppedCount
            If requireSubjectIds AndAlso x.Length = 0 AndAlso
                Enumerable.Range(0, pReferenceData.Length).Any(Function(i) IsFinite(pReferenceData(i)) AndAlso IsFinite(pTestData(i))) Then
                Throw New InvalidOperationException("The selected subject ID range has no usable IDs on complete pairs. Supply aligned subject IDs or select Simple.")
            End If

            If x.Length < 3 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("Fewer than 3 complete finite pairs remain after filtering."))
            End If

            Dim transformed = TransformPairsForAnalysis(x, y, opts, pVarX, pVarY)
            pPlotXLabel = transformed.XAxisLabel
            pPlotYLabel = transformed.DifferenceLabel
            pScaleNote = transformed.ScaleNote

            Dim d As Double() = transformed.Differences
            Dim plotX As Double() = transformed.PlotX
            Dim n As Integer = d.Length
            Dim bias As Double = AgreementMean(d)
            Dim sdForLoA As Double
            Dim repeatedBetweenSubjectSD As Double = Double.NaN
            Dim repeatedSubjectMeanXAxis As Double() = Nothing
            Dim repeatedSubjectMeanDifferences As Double() = Nothing
            Dim repeatedSubjectObservationCounts As Integer() = Nothing

            Dim noteParts As New List(Of String)
            If Not String.IsNullOrWhiteSpace(pScaleNote) Then noteParts.Add(pScaleNote)
            noteParts.Add($"n = {n} complete finite pairs.")
            If pDroppedPairCount > 0 Then noteParts.Add($"Dropped {pDroppedPairCount} pair(s) with missing/non-finite values.")
            If opts.Mode = RepeatedBlandAltmanMode.Auto AndAlso opts.SubjectIds Is Nothing Then
                noteParts.Add("Automatic mode used ordinary Bland–Altman because no subject ID range was supplied.")
            End If

            Dim requestedRepeated As Boolean
            Select Case opts.Mode
                Case RepeatedBlandAltmanMode.SimplePairs
                    requestedRepeated = False
                Case RepeatedBlandAltmanMode.RepeatedBySubject
                    requestedRepeated = True
                Case Else
                    requestedRepeated = (subjectIds IsNot Nothing)
            End Select

            If requestedRepeated Then
                    Dim repeated = ComputeRepeatedStatistics(subjectIds, plotX, d, opts, pFittedIndices, pRepeatedIndices, pSubjectMeanIndices)

                    If repeated.UseRepeated Then
                        pUsedRepeatedModel = True
                        pWithinSubjectSD = repeated.WithinSubjectSD
                        pSubjectCount = repeated.SubjectCount
                        pExcludedSubjectCount = repeated.ExcludedSubjectCount
                        pSubjectMeanPlotX = repeated.SubjectMeanPlotX
                        pSubjectMeanPlotY = repeated.SubjectMeanPlotY
                        pSubjectLabels = repeated.SubjectLabels

                        sdForLoA = repeated.WithinSubjectSD
                        repeatedBetweenSubjectSD = repeated.BetweenSubjectSD
                        repeatedSubjectMeanXAxis = repeated.SubjectMeanXAxis
                        repeatedSubjectMeanDifferences = repeated.SubjectMeanDifferences
                        repeatedSubjectObservationCounts = repeated.SubjectObservationCounts

                        noteParts.Add($"Repeated-measures Bland–Altman used with {pSubjectCount} subject(s).")
                        noteParts.Add("Within-subject limits of agreement exclude between-subject variability and cannot establish agreement for a new subject.")
                        If pExcludedSubjectCount > 0 Then
                            noteParts.Add($"Excluded {pExcludedSubjectCount} subject(s) that did not meet the repeated-measures requirements.")
                        End If
                    Else
                        If opts.AllowFallbackToSimple Then
                            pUsedRepeatedModel = False
                            sdForLoA = AgreementSd(d)
                            noteParts.Add("Repeated-measures requirements were not met; ordinary Bland–Altman was used.")
                        Else
                            CoreServices.Errors.LogAndThrow(New InvalidOperationException(If(String.IsNullOrWhiteSpace(repeated.Note), "Repeated-measures requirements were not met.", repeated.Note)))
                            Return Nothing
                        End If
                    End If
            Else
                sdForLoA = AgreementSd(d)
                If subjectIds IsNot Nothing AndAlso opts.Mode = RepeatedBlandAltmanMode.SimplePairs Then
                    noteParts.Add("Subject IDs were supplied, but ordinary Bland–Altman was explicitly requested.")
                End If
            End If

            Dim biasCI As ConfidenceIntervalResult
            Dim loaCI As (Lower As ConfidenceIntervalResult, Upper As ConfidenceIntervalResult)

            If pUsedRepeatedModel Then
                Select Case opts.CiMethod
                    Case AgreementCiMethod.BootstrapPercentile, AgreementCiMethod.BootstrapBCa
                        Dim boot As VectorResamplingResult = RepeatedBootstrapBlandAltmanResamplingResult(subjectIds, plotX, d, bias, pWithinSubjectSD, opts, Nothing, randomSeed)
                        pBootstrapRunInfo = boot.RunInfo
                        If opts.CiMethod = AgreementCiMethod.BootstrapBCa Then
                            Dim jk = RepeatedSubjectOmissions(subjectIds, plotX, d, opts, noteParts)
                            biasCI = If(jk.Bias.Length = jk.Expected, boot.ToScalar(0).ToBcaConfidenceInterval(opts.Alpha, jk.Bias),
                                EstimateOnly(bias, opts.Alpha))
                            loaCI = UnavailableWithinLimits(bias, sdForLoA, opts.Alpha)
                            If jk.Lower.Length = jk.Expected Then loaCI.Lower = boot.ToScalar(1).ToBcaConfidenceInterval(opts.Alpha, jk.Lower)
                            If jk.Upper.Length = jk.Expected Then loaCI.Upper = boot.ToScalar(2).ToBcaConfidenceInterval(opts.Alpha, jk.Upper)
                        Else
                            biasCI = boot.ToScalar(0).ToPercentileConfidenceInterval(opts.Alpha)
                            loaCI = (boot.ToScalar(1).ToPercentileConfidenceInterval(opts.Alpha), boot.ToScalar(2).ToPercentileConfidenceInterval(opts.Alpha))
                        End If
                    Case AgreementCiMethod.Jackknife
                        Dim jk = RepeatedSubjectOmissions(subjectIds, plotX, d, opts, noteParts)
                        biasCI = If(jk.Bias.Length = jk.Expected, BuildJackknifeConfidenceInterval(bias, jk.Bias, opts.Alpha, opts.UseTDistribution),
                            EstimateOnly(bias, opts.Alpha))
                        loaCI = UnavailableWithinLimits(bias, sdForLoA, opts.Alpha)
                        If jk.Lower.Length = jk.Expected Then
                            loaCI.Lower = BuildJackknifeConfidenceInterval(loaCI.Lower.Estimate, jk.Lower, opts.Alpha, opts.UseTDistribution)
                        End If
                        If jk.Upper.Length = jk.Expected Then
                            loaCI.Upper = BuildJackknifeConfidenceInterval(loaCI.Upper.Estimate, jk.Upper, opts.Alpha, opts.UseTDistribution)
                        End If
                    Case Else
                        biasCI = ComputeClusterBiasConfidenceInterval(subjectIds, d, bias, opts, noteParts)
                        loaCI = UnavailableWithinLimits(bias, sdForLoA, opts.Alpha)
                        noteParts.Add("Analytical confidence intervals for within-subject limits are unavailable for this repeated design. Select an estimable whole-subject resampling interval to assess uncertainty in the limits.")
                End Select
            Else
                Select Case opts.CiMethod
                    Case AgreementCiMethod.BootstrapPercentile, AgreementCiMethod.BootstrapBCa
                        Dim boot As VectorResamplingResult = SimpleBootstrapBlandAltmanResamplingResult(d, bias, sdForLoA, opts, Nothing, randomSeed)
                        pBootstrapRunInfo = boot.RunInfo
                        If opts.CiMethod = AgreementCiMethod.BootstrapBCa Then
                            Dim jk As VectorResamplingResult = SimpleJackknifeBlandAltmanResamplingResult(d, bias, sdForLoA, opts)
                            pJackknifeRunInfo = jk.RunInfo
                            biasCI = boot.ToScalar(0).ToBcaConfidenceInterval(opts.Alpha, jk.ToScalar(0).ResampledStatistics)
                            loaCI = (boot.ToScalar(1).ToBcaConfidenceInterval(opts.Alpha, jk.ToScalar(1).ResampledStatistics),
                         boot.ToScalar(2).ToBcaConfidenceInterval(opts.Alpha, jk.ToScalar(2).ResampledStatistics))
                        Else
                            biasCI = boot.ToScalar(0).ToPercentileConfidenceInterval(opts.Alpha)
                            loaCI = (boot.ToScalar(1).ToPercentileConfidenceInterval(opts.Alpha), boot.ToScalar(2).ToPercentileConfidenceInterval(opts.Alpha))
                        End If
                    Case AgreementCiMethod.Jackknife
                        Dim jk As VectorResamplingResult = SimpleJackknifeBlandAltmanResamplingResult(d, bias, sdForLoA, opts)
                        pJackknifeRunInfo = jk.RunInfo
                        biasCI = BuildJackknifeConfidenceInterval(bias, jk.ToScalar(0).ResampledStatistics, opts.Alpha, opts.UseTDistribution)
                        loaCI = (BuildJackknifeConfidenceInterval(bias - DefaultLoAMultiplier * sdForLoA, jk.ToScalar(1).ResampledStatistics, opts.Alpha, opts.UseTDistribution),
                     BuildJackknifeConfidenceInterval(bias + DefaultLoAMultiplier * sdForLoA, jk.ToScalar(2).ResampledStatistics, opts.Alpha, opts.UseTDistribution))
                    Case Else
                        biasCI = ComputeBiasConfidenceInterval(d, bias, sdForLoA, opts)
                        loaCI = ComputeLimitsOfAgreementConfidenceIntervals(d, bias, sdForLoA, opts)
                End Select
            End If

            AppendResamplingRunInfoNotes(noteParts, pJackknifeRunInfo)
            AppendResamplingRunInfoNotes(noteParts, pBootstrapRunInfo)

            pResult = New BlandAltmanResult With {
                .UsedRepeatedModel = pUsedRepeatedModel,
                .ObservationCount = n,
                .BiasCI = biasCI,
                .LowerLoACI = loaCI.Lower,
                .UpperLoACI = loaCI.Upper,
                .SdDifference = sdForLoA,
                .RepeatabilityCoefficient = DefaultLoAMultiplier * sdForLoA,
                .WithinSubjectSD = If(pUsedRepeatedModel, pWithinSubjectSD, Double.NaN),
                .BetweenSubjectSD = If(pUsedRepeatedModel, repeatedBetweenSubjectSD, Double.NaN),
                .PlotX = CType(plotX.Clone(), Double()),
                .PlotY = CType(d.Clone(), Double()),
                .SubjectCount = If(pUsedRepeatedModel, pSubjectCount, 0),
                .ExcludedSubjectCount = If(pUsedRepeatedModel, pExcludedSubjectCount, 0),
                .SubjectMeanPlotX = repeatedSubjectMeanXAxis,
                .SubjectMeanPlotY = repeatedSubjectMeanDifferences,
                .SubjectObservationCounts = repeatedSubjectObservationCounts,
                .SubjectLabels = pSubjectLabels,
                .ProportionalBias = If(opts.CheckProportionalBias, ComputeProportionalBiasTrend(plotX, d, pUsedRepeatedModel, pTrendAnchor), Nothing),
                .MethodName = If(pUsedRepeatedModel, "Repeated-measures Bland–Altman agreement analysis", "Bland–Altman agreement analysis"),
                .Notes = String.Join(" ", noteParts.Where(Function(s) Not String.IsNullOrWhiteSpace(s)))
            }

            pIsFitted = True
            Return pResult
        End Function


        ''' <summary>
        ''' Wraps the fitted Bland–Altman output into report-ready <see cref="ResultTable"/> instances.
        ''' </summary>
        Public Function wrapResults() As List(Of ResultTable)
            If Not pIsFitted OrElse pResult Is Nothing Then Fit()

            Dim out As New List(Of ResultTable)()
            Dim ciLabel As String = If(pResult.BiasCI Is Nothing, "Confidence Interval", pResult.BiasCI.CIlabel)

            Dim tSummary As New ResultTable()
            tSummary.AddTitle("Method Comparison Summary")
            tSummary.SetBody(New Object(,) {{"Reference method", pVarX},
                                    {"Test method", pVarY},
                                    {"Complete finite pairs", pResult.ObservationCount.ToString(Globalization.CultureInfo.CurrentCulture)},
                                    {"Dropped non-finite pairs", pDroppedPairCount.ToString(Globalization.CultureInfo.CurrentCulture)},
                                    {"Requested mode", Me.Options.Mode.ToString()},
                                    {"Model used", If(pResult.UsedRepeatedModel, "Repeated Bland–Altman", "Simple Bland–Altman")},
                                    {"Scale", GetScaleDisplayText(Me.Options.Scale)},
                                    {"X-axis", GetXAxisDisplayText(Me.Options.XAxisMode)},
                                    {"CI method", GetCiMethodDisplayText(Me.Options.CiMethod)},
                                    {"Plot mode", Me.Options.PlotMode.ToString()},
                                    {"Proportional-bias trend", If(Not Me.Options.CheckProportionalBias, "Off", If(pResult.UsedRepeatedModel, "Descriptive", "Inferential"))}})

            If Not String.IsNullOrWhiteSpace(pScaleNote) Then tSummary.AddFootnote(pScaleNote)
            out.Add(tSummary)

            Dim tAgreement As New ResultTable()
            tAgreement.AddTitle("Bland–Altman Agreement")
            tAgreement.AddHeaderTopRow({"Estimate", ciLabel, "Interpretation"})
            tAgreement.AddHeaderLeftRow({"Bias", If(pResult.UsedRepeatedModel, "Lower within-subject LoA", "Lower LoA"),
                If(pResult.UsedRepeatedModel, "Upper within-subject LoA", "Upper LoA"), "SD(diff)", "Repeatability coefficient"})
            tAgreement.SetBody(New Object(,) {
                       {pResult.BiasCI.Estimate, AgreementIntervalText(pResult.BiasCI), "Average signed difference (test minus reference)."},
                       {pResult.LowerLoACI.Estimate, AgreementIntervalText(pResult.LowerLoACI), If(pResult.UsedRepeatedModel, "Lower within-subject limit of agreement.", "Lower limit of agreement.")},
                       {pResult.UpperLoACI.Estimate, AgreementIntervalText(pResult.UpperLoACI), If(pResult.UsedRepeatedModel, "Upper within-subject limit of agreement.", "Upper limit of agreement.")},
                       {pResult.SdDifference, "", If(pResult.UsedRepeatedModel, "Pooled within-subject SD of transformed paired differences.", "Sample SD of transformed paired differences.")},
                       {pResult.RepeatabilityCoefficient, "", "Half-width of the classical LoA band (1.96 × SD(diff))."}})

            If Not String.IsNullOrWhiteSpace(pResult.Notes) Then tAgreement.AddFootnote(pResult.Notes)
            out.Add(tAgreement)

            If pResult.UsedRepeatedModel Then
                Dim tRepeated As New ResultTable()
                tRepeated.AddTitle("Repeated-Measurements Summary")
                tRepeated.SetBody(New Object(,) {
                                    {"Subjects used for repeated model", pResult.SubjectCount},
                                    {"Subjects excluded", pResult.ExcludedSubjectCount},
                                    {"Within-subject SD(diff)", pResult.WithinSubjectSD},
                                    {"Between-subject SD(mean diff)", pResult.BetweenSubjectSD},
                                    {"Subject means available for plot", If(pResult.SubjectMeanPlotX Is Nothing, 0, pResult.SubjectMeanPlotX.Length)}})
                out.Add(tRepeated)

                If pResult.SubjectMeanDifferences IsNot Nothing AndAlso pResult.SubjectMeanDifferences.Length > 0 Then
                    Dim tSubjects As New ResultTable()
                    tSubjects.AddTitle("Subject-Level Summary")
                    tSubjects.AddHeaderTopRow({"Subject", "Pairs", "Subject mean X", "Subject mean diff"})
                    Dim n As Integer = pResult.SubjectMeanDifferences.Length
                    Dim body(n - 1, 3) As Object
                    For i As Integer = 0 To n - 1
                        body(i, 0) = pResult.SubjectLabels(i)
                        body(i, 1) = pResult.SubjectObservationCounts(i)
                        body(i, 2) = pResult.SubjectMeanXAxis(i)
                        body(i, 3) = pResult.SubjectMeanDifferences(i)
                    Next
                    tSubjects.SetBody(body)
                    out.Add(tSubjects)
                End If
            End If

            If pResult.ProportionalBias IsNot Nothing Then
                Dim tTrend As New ResultTable()
                If pResult.UsedRepeatedModel Then
                    tTrend.AddTitle("Proportional bias (descriptive)")
                    tTrend.SetBody(New Object(,) {
                        {"Slope", If(IsFinite(pResult.ProportionalBias.TestStatistics1), CObj(pResult.ProportionalBias.TestStatistics1), "Unavailable")},
                        {"Inference", "Unavailable for this repeated design."}})
                Else
                    tTrend.AddTitle("Proportional Bias Check")
                    tTrend.AddHeaderTopRow({"Value", "Meaning"})
                    tTrend.AddHeaderLeftRow({"Slope", "t statistic", "df", "Two-sided p-value"})
                    tTrend.SetBody(New Object(,) {
                           {pResult.ProportionalBias.TestStatistics1, "Slope from regression of differences on the selected x-axis quantity."},
                           {pResult.ProportionalBias.TestStatistics2, "Student-t statistic for the slope."},
                           {pResult.ProportionalBias.DF1, "Residual degrees of freedom for the trend model."},
                           {pResult.ProportionalBias.Pvalue, "Two-sided p-value for testing slope = 0."}})
                    tTrend.AddPvalueCellToFormat(4, 1)
                End If
                If Not String.IsNullOrWhiteSpace(pResult.ProportionalBias.strSpecialInformation) Then
                    tTrend.AddFootnote(pResult.ProportionalBias.strSpecialInformation)
                End If
                out.Add(tTrend)
            End If

            Return out
        End Function

        Private Shared Function AgreementIntervalText(interval As ConfidenceIntervalResult) As String
            Return If(IsFinite(interval.LowerLimit) AndAlso IsFinite(interval.UpperLimit),
                Agreement.FormatAgreementLimitPair(interval), "Unavailable")
        End Function

        ''' <summary> 
        ''' Adds a Bland–Altman plot to an Excel worksheet. 
        ''' </summary> 
        ''' <param name="ws">Target worksheet where the chart will be created.</param> 
        ''' <remarks> 
        ''' <para> 
        ''' The plot always includes the bias, lower limit of agreement, and upper limit of agreement reference lines. 
        ''' </para> 
        ''' <para> 
        ''' In repeated-measures mode, the displayed points are controlled by <see cref="RepeatedBlandAltmanPlotMode"/>: 
        ''' </para> 
        ''' <list type="bullet"> 
        ''' <item><description><see cref="RepeatedBlandAltmanPlotMode.AllObservations"/> shows all observations only</description></item> 
        ''' <item><description><see cref="RepeatedBlandAltmanPlotMode.SubjectMeansOnly"/> shows subject means only</description></item> 
        ''' <item><description><see cref="RepeatedBlandAltmanPlotMode.AllObservationsAndSubjectMeans"/> shows both</description></item> 
        ''' </list> 
        ''' </remarks> 
        Friend Function GetPlotData() As BlandAltmanPlotData
            If Not pIsFitted OrElse pResult Is Nothing Then Fit()
            Return GetFittedPlotData()
        End Function

        Friend Function GetFittedPlotData() As BlandAltmanPlotData
            If Not pIsFitted OrElse pResult Is Nothing Then Throw New InvalidOperationException("Bland-Altman has not completed.")

            Dim mainX As Double() = pResult.PlotX
            Dim mainY As Double() = pResult.PlotY
            Dim chartTitle As String = pResult.MethodName
            Dim subjectMeanX As Double() = Nothing
            Dim subjectMeanY As Double() = Nothing
            Dim showSubjectMeans As Boolean = False
            If pResult.UsedRepeatedModel Then chartTitle &= " – within-subject limits of agreement"

            If pResult.UsedRepeatedModel AndAlso Me.Options.PlotMode = RepeatedBlandAltmanPlotMode.SubjectMeansOnly AndAlso
                    pResult.SubjectMeanPlotX IsNot Nothing AndAlso pResult.SubjectMeanPlotY IsNot Nothing AndAlso pResult.SubjectMeanPlotX.Length > 0 Then
                mainX = pResult.SubjectMeanPlotX
                mainY = pResult.SubjectMeanPlotY
                chartTitle &= " (subject means)"
            ElseIf pResult.UsedRepeatedModel AndAlso Me.Options.PlotMode = RepeatedBlandAltmanPlotMode.AllObservationsAndSubjectMeans AndAlso
                    pResult.SubjectMeanPlotX IsNot Nothing AndAlso pResult.SubjectMeanPlotY IsNot Nothing AndAlso pResult.SubjectMeanPlotX.Length > 0 Then
                subjectMeanX = pResult.SubjectMeanPlotX
                subjectMeanY = pResult.SubjectMeanPlotY
                showSubjectMeans = True
            End If

            Return New BlandAltmanPlotData With {
                 .XValues = DirectCast(mainX.Clone(), Double()),
                 .YValues = DirectCast(mainY.Clone(), Double()),
                 .XLabel = pPlotXLabel,
                 .YLabel = pPlotYLabel,
                 .Title = chartTitle,
                 .Bias = pResult.BiasCI.Estimate,
                 .LowerLoA = pResult.LowerLoACI.Estimate,
                 .UpperLoA = pResult.UpperLoACI.Estimate,
                 .subjectMeanX = If(subjectMeanX Is Nothing, Nothing, DirectCast(subjectMeanX.Clone(), Double())),
                 .subjectMeanY = If(subjectMeanY Is Nothing, Nothing, DirectCast(subjectMeanY.Clone(), Double())),
                 .showSubjectMeans = showSubjectMeans
            }
        End Function

        ''' <summary>
        ''' Returns a normalized options instance, creating a new default object when needed.
        ''' </summary>
        Friend Shared Function NormalizeOptions(opts As BlandAltmanOptions) As BlandAltmanOptions
            If opts Is Nothing Then Return New BlandAltmanOptions()
            Return opts
        End Function

        ''' <summary>
        ''' Validates a <see cref="BlandAltmanOptions"/> object.
        ''' </summary>
        Friend Shared Sub ValidateOptions(opts As BlandAltmanOptions)
            If opts Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(opts)))
            If opts.Alpha <= 0.0 OrElse opts.Alpha >= 1.0 OrElse Double.IsNaN(opts.Alpha) Then
                CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(opts.Alpha), "Alpha must be in the open interval (0, 1)."))
            End If
            If (opts.CiMethod = AgreementCiMethod.BootstrapPercentile OrElse opts.CiMethod = AgreementCiMethod.BootstrapBCa) AndAlso opts.BootstrapReplicates < 200 Then
                CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(opts.BootstrapReplicates), "At least 200 bootstrap replicates are recommended for bootstrap confidence intervals."))
            End If
            If opts.SubjectIds IsNot Nothing AndAlso opts.SubjectIds.Length = 0 Then
                opts.SubjectIds = Nothing
            End If
        End Sub

        ''' <summary>
        ''' Filters paired observations by removing any pair containing a non-finite value and, when repeated analysis is actually being attempted, rows with missing subject identifiers.
        ''' </summary>
        ''' <param name="reference">Reference-method observations.</param>
        ''' <param name="test">Test-method observations.</param>
        ''' <param name="subjectIds">Optional subject identifiers aligned with the paired observations.</param>
        ''' <param name="requireSubjectIds">
        ''' If <c>True</c>, rows with missing subject IDs are removed; if <c>False</c>, subject IDs are passed through without affecting ordinary Bland–Altman row retention.
        ''' </param>
        Friend Shared Function FilterFinitePairsAndSubjects(reference As Double(),
                                                    test As Double(),
                                                    subjectIds As Object(),
                                                    requireSubjectIds As Boolean,
                                                    Optional retainedIndices As List(Of Integer) = Nothing) As (Reference As Double(), Test As Double(), SubjectIds As Object(), DroppedCount As Integer)
            If reference Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(reference)))
            If test Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(test)))
            If reference.Length <> test.Length Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("Reference and test arrays must have the same length."))
            End If
            If subjectIds IsNot Nothing AndAlso subjectIds.Length <> reference.Length Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("SubjectIds must have the same length as the paired measurements."))
            End If

            Dim xr As New List(Of Double)(reference.Length)
            Dim yt As New List(Of Double)(test.Length)
            Dim sid As List(Of Object) = If(subjectIds Is Nothing, Nothing, New List(Of Object)(reference.Length))
            Dim dropped As Integer = 0

            For i As Integer = 0 To reference.Length - 1
                Dim keep As Boolean = IsFinite(reference(i)) AndAlso IsFinite(test(i))
                If keep AndAlso requireSubjectIds Then
                    keep = (subjectIds IsNot Nothing AndAlso Not IsMissingSubjectId(subjectIds(i)))
                End If

                If keep Then
                    retainedIndices?.Add(i)
                    xr.Add(reference(i))
                    yt.Add(test(i))
                    If sid IsNot Nothing Then
                        sid.Add(If(IsMissingSubjectId(subjectIds(i)), Nothing, NormalizeSubjectId(subjectIds(i))))
                    End If
                Else
                    dropped += 1
                End If
            Next

            Return (xr.ToArray(), yt.ToArray(), If(sid Is Nothing, Nothing, sid.ToArray()), dropped)
        End Function

        ''' <summary>
        ''' Converts the paired measurements into the Bland–Altman analysis scale and plotting coordinates.
        ''' </summary>
        Friend Shared Function TransformPairsForAnalysis(reference As Double(),
                                                         test As Double(),
                                                         opts As BlandAltmanOptions,
                                                         referenceName As String,
                                                         testName As String) As (Differences As Double(), PlotX As Double(), XAxisLabel As String, DifferenceLabel As String, ScaleNote As String)
            If reference Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(reference)))
            If test Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(test)))
            If opts Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(opts)))
            If reference.Length <> test.Length Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("Reference and test arrays must have the same length."))
            End If

            Dim n As Integer = reference.Length
            Dim d(n - 1) As Double
            Dim plotX(n - 1) As Double
            Dim xLabel As String = GetXAxisLabel(referenceName, testName, opts.XAxisMode)
            Dim yLabel As String = String.Empty
            Dim scaleNote As String = String.Empty

            Select Case opts.Scale
                    Case BlandAltmanScale.RawDifference
                        yLabel = $"Difference ({testName} − {referenceName})"
                        scaleNote = $"Differences are analysed on the raw scale as {testName} − {referenceName}."

                    Case BlandAltmanScale.PercentOfMean
                        yLabel = $"Difference (%) relative to mean({referenceName},{testName})"
                        scaleNote = "Differences are expressed as 100 × (test − reference) / paired mean."

                    Case BlandAltmanScale.PercentOfReference
                        yLabel = $"Difference (%) relative to {referenceName}"
                        scaleNote = $"Differences are expressed as 100 × ({testName} − {referenceName}) / {referenceName}."

                    Case BlandAltmanScale.PercentOfTest
                        yLabel = $"Difference (%) relative to {testName}"
                        scaleNote = $"Differences are expressed as 100 × ({testName} − {referenceName}) / {testName}."

                    Case BlandAltmanScale.LogRatio
                        yLabel = $"Log ratio ln({testName}/{referenceName})"
                        scaleNote = "Differences are analysed on the natural-log ratio scale. Exponentiation converts estimates back to ratio form."

                    Case Else
                        CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(opts.Scale), "Unsupported Bland–Altman scale."))
            End Select
            For i As Integer = 0 To n - 1
                Dim errorMessage As String = Nothing
                If Not TryTransformPair(reference(i), test(i), opts, d(i), plotX(i), errorMessage) Then
                    Throw New InvalidOperationException($"Pair {i + 1}: {errorMessage}")
                End If
            Next

            Return (d, plotX, xLabel, yLabel, scaleNote)
        End Function

        Friend Shared Function TryTransformPair(x As Double, y As Double, opts As BlandAltmanOptions,
                                                ByRef difference As Double, ByRef plotX As Double, ByRef errorMessage As String) As Boolean
            plotX = ComputeXAxisValue(x, y, opts.XAxisMode)
            Dim raw = y - x
            Select Case opts.Scale
                Case BlandAltmanScale.RawDifference
                    difference = raw
                Case BlandAltmanScale.PercentOfMean
                    If x = -y Then
                        errorMessage = "Percent-of-mean Bland–Altman analysis is undefined when the paired mean equals zero."
                        Return False
                    End If
                    Dim total = x + y
                    If IsFinite(total) AndAlso Math.Abs(total) < 4.450147717014403E-308 Then
                        ' The exact mean may be below or between representable subnormals.
                        difference = PercentDifference(x, y, total, 200.0)
                    Else
                        difference = PercentDifference(x, y, StablePairMean(x, y), 100.0)
                    End If
                Case BlandAltmanScale.PercentOfReference, BlandAltmanScale.PercentOfTest
                    Dim denominator = If(opts.Scale = BlandAltmanScale.PercentOfReference, x, y)
                    If denominator = 0.0 Then
                        errorMessage = "The selected Bland–Altman percentage denominator is zero."
                        Return False
                    End If
                    difference = PercentDifference(x, y, denominator, 100.0)
                Case BlandAltmanScale.LogRatio
                    If x <= 0.0 OrElse y <= 0.0 Then
                        errorMessage = "Log-ratio Bland–Altman analysis requires strictly positive paired values."
                        Return False
                    End If
                    Dim ratio = y / x
                    If ratio < 2.2250738585072014E-308 OrElse Double.IsInfinity(ratio) Then
                        difference = Math.Log(y) - Math.Log(x)
                    ElseIf Math.Abs(raw) <= 0.01 * x Then
                        ' Correct rounding of 1 + delta before taking the logarithm.
                        Dim delta = raw / x
                        Dim rounded = 1.0 + delta
                        difference = If(rounded = 1.0, delta, Math.Log(rounded) * (delta / (rounded - 1.0)))
                    Else
                        difference = Math.Log(ratio)
                    End If
                Case Else
                    errorMessage = "Unsupported Bland–Altman scale."
                    Return False
            End Select
            If Not IsFinite(difference) OrElse Not IsFinite(plotX) Then
                errorMessage = "The transformed difference or horizontal coordinate exceeds the supported numeric range."
                Return False
            End If
            Return True
        End Function

        Private Shared Function PercentDifference(x As Double, y As Double, denominator As Double, multiplier As Double) As Double
            Dim raw = y - x
            Dim numerator = multiplier * raw
            If IsFinite(numerator) Then Return numerator / denominator
            If IsFinite(raw) Then Return (raw / denominator) * multiplier
            ' Only opposite-signed finite operands can overflow their difference.
            Return ((y * 0.5 - x * 0.5) / denominator) * (multiplier * 2.0)
        End Function

        Private Shared Function StablePairMean(x As Double, y As Double) As Double
            Dim sum = x + y
            Return If(IsFinite(sum), 0.5 * sum, 0.5 * x + 0.5 * y)
        End Function

        Friend Shared Function AgreementMean(values As Double()) As Double
            Dim mean = values.Average()
            If IsFinite(mean) Then Return mean
            Dim scale = values.Max(Function(value) Math.Abs(value))
            Return scale * values.Average(Function(value) value / scale)
        End Function

        Private Shared Function AgreementSd(values As Double()) As Double
            Dim sd = StatFunc.stDev(values)
            If IsFinite(sd) AndAlso (sd > 0.0 OrElse values.All(Function(value) value = values(0))) Then Return sd
            If values.Length < 2 Then Return sd
            Dim scale = values.Max(Function(value) Math.Abs(value))
            If scale = 0.0 Then Return 0.0
            Dim center = AgreementMean(values)
            Dim normalizedSum = values.Sum(Function(value)
                Dim distance = ScaledDeviation(value, center, scale)
                Return distance * distance
            End Function)
            Return scale * Math.Sqrt(normalizedSum / (values.Length - 1))
        End Function

        ''' <summary>
        ''' Computes the confidence interval for the Bland–Altman bias estimate.
        ''' </summary>
        Friend Shared Function ComputeBiasConfidenceInterval(differences As Double(),
                                                     bias As Double,
                                                     sdDiff As Double,
                                                     opts As BlandAltmanOptions) As ConfidenceIntervalResult
            Dim n As Integer = differences.Length
            Dim se As Double = sdDiff / Math.Sqrt(n)
            Dim crit As Double = If(opts.UseTDistribution,
                            Global.BESHStatNG.Core.distributions.T_Inv(1.0 - opts.Alpha / 2.0, n - 1),
                            Global.BESHStatNG.Core.distributions.NormSInv(1.0 - opts.Alpha / 2.0))

            Return New ConfidenceIntervalResult With {
                .Estimate = bias,
                .alpha = opts.Alpha,
                .StdErr = se,
                .LowerLimit = bias - crit * se,
                .UpperLimit = bias + crit * se
            }
        End Function

        Private Shared Function ComputeClusterBiasConfidenceInterval(subjectIds As Object(), differences As Double(),
                                                                     bias As Double, opts As BlandAltmanOptions,
                                                                     notes As List(Of String)) As ConfidenceIntervalResult
            Dim clusters = ResamplingBootstrap.BuildClusterIndexBlocks(subjectIds)
            Dim count = clusters.Count
            If count < 2 Then Return EstimateOnly(bias, opts.Alpha)

            ' The pair-weighted mean is a ratio of sums over independent subjects. Its
            ' cluster influence is the sum of residuals from that subject divided by n.
            Dim scale = differences.Max(Function(value) Math.Abs(value))
            Dim se = 0.0
            If scale > 0.0 Then
                Dim centeredBias = bias / scale
                Dim shares = clusters.Select(Function(indices)
                    Dim residualTotal = indices.Sum(Function(i) If(IsFinite(differences(i) - bias),
                                                                    (differences(i) - bias) / scale,
                                                                    differences(i) / scale - centeredBias))
                    Return residualTotal / differences.Length
                End Function).ToArray()
                se = scale * Math.Sqrt((count / (count - 1.0)) * shares.Sum(Function(share) share * share))
            End If
            Dim critical = If(opts.UseTDistribution,
                distributions.T_Inv(1.0 - opts.Alpha / 2.0, count - 1),
                distributions.NormSInv(1.0 - opts.Alpha / 2.0))
            Dim equalReplication = clusters.All(Function(indices) indices.Length = clusters(0).Length)
            Dim reference = If(opts.UseTDistribution, $"Student t reference with {count - 1} degrees of freedom.", "Normal reference.")
            notes.Add($"Analytical bias uses {count} independent contributing subjects, including any singleton with an admitted pair. " &
                If(equalReplication, "Equal replication reduces the SE to the sample SD of subject means divided by the square root of the subject count. ",
                    "Unequal replication uses a cluster sandwich SE for the pair-weighted target and approximate inference. ") & reference)
            If Not IsFinite(se) OrElse Not IsFinite(bias - critical * se) OrElse Not IsFinite(bias + critical * se) Then
                notes.Add("The analytical bias confidence interval exceeds the supported numeric range.")
                Return EstimateOnly(bias, opts.Alpha)
            End If
            Return New ConfidenceIntervalResult With {.Estimate = bias, .alpha = opts.Alpha, .StdErr = se,
                .LowerLimit = bias - critical * se, .UpperLimit = bias + critical * se}
        End Function

        Private Shared Function EstimateOnly(estimate As Double, alpha As Double) As ConfidenceIntervalResult
            Return New ConfidenceIntervalResult With {.Estimate = estimate, .alpha = alpha, .StdErr = Double.NaN,
                .LowerLimit = Double.NaN, .UpperLimit = Double.NaN}
        End Function

        Private Shared Function UnavailableWithinLimits(bias As Double, withinSD As Double, alpha As Double) As (Lower As ConfidenceIntervalResult, Upper As ConfidenceIntervalResult)
            Return (EstimateOnly(bias - DefaultLoAMultiplier * withinSD, alpha), EstimateOnly(bias + DefaultLoAMultiplier * withinSD, alpha))
        End Function

        ''' <summary>
        ''' Computes approximate confidence intervals for the lower and upper Bland–Altman limits of agreement.
        ''' </summary>
        Friend Shared Function ComputeLimitsOfAgreementConfidenceIntervals(differences As Double(),
                                                                   bias As Double,
                                                                   sdDiff As Double,
                                                                   opts As BlandAltmanOptions) As (Lower As ConfidenceIntervalResult, Upper As ConfidenceIntervalResult)
            Dim n As Integer = differences.Length
            Dim lowerEstimate As Double = bias - DefaultLoAMultiplier * sdDiff
            Dim upperEstimate As Double = bias + DefaultLoAMultiplier * sdDiff

            Dim seLoA As Double = sdDiff * Math.Sqrt((1.0 / n) + ((DefaultLoAMultiplier * DefaultLoAMultiplier) / (2.0 * (n - 1.0))))
            Dim crit As Double = If(opts.UseTDistribution,
                            Global.BESHStatNG.Core.distributions.T_Inv(1.0 - opts.Alpha / 2.0, n - 1),
                            Global.BESHStatNG.Core.distributions.NormSInv(1.0 - opts.Alpha / 2.0))

            Dim lower As New ConfidenceIntervalResult With {
                .Estimate = lowerEstimate,
                .alpha = opts.Alpha,
                .StdErr = seLoA,
                .LowerLimit = lowerEstimate - crit * seLoA,
                .UpperLimit = lowerEstimate + crit * seLoA
            }

            Dim upper As New ConfidenceIntervalResult With {
                .Estimate = upperEstimate,
                .alpha = opts.Alpha,
                .StdErr = seLoA,
                .LowerLimit = upperEstimate - crit * seLoA,
                .UpperLimit = upperEstimate + crit * seLoA
            }

            Return (lower, upper)
        End Function

        Private Shared Function BuildJackknifeConfidenceInterval(observedEstimate As Double,
                                                                 leaveOneOutEstimates As Double(),
                                                                 alpha As Double,
                                                                 useTDistribution As Boolean) As ConfidenceIntervalResult
            If leaveOneOutEstimates Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(leaveOneOutEstimates)))
            If leaveOneOutEstimates.Length < 2 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("At least two leave-one-out estimates are required for a jackknife confidence interval."))
            End If

            Dim n As Integer = leaveOneOutEstimates.Length
            Dim meanTheta As Double = leaveOneOutEstimates.Average()
            Dim ss As Double = 0.0
            For i As Integer = 0 To n - 1
                Dim d As Double = leaveOneOutEstimates(i) - meanTheta
                ss += d * d
            Next
            Dim se As Double = Math.Sqrt(((n - 1.0) / n) * ss)
            Dim crit As Double = If(useTDistribution,
                                    Global.BESHStatNG.Core.distributions.T_Inv(1.0 - alpha / 2.0, Math.Max(1, n - 1)),
                                    Global.BESHStatNG.Core.distributions.NormSInv(1.0 - alpha / 2.0))
            Return New ConfidenceIntervalResult With {
                .Estimate = observedEstimate,
                .alpha = alpha,
                .StdErr = se,
                .LowerLimit = observedEstimate - crit * se,
                .UpperLimit = observedEstimate + crit * se
            }
        End Function

        Friend Shared Function ComputeProportionalBiasTrend(plotX As Double(), differences As Double()) As TestResult
            Dim unusedAnchor As (X As Double, Y As Double)? = Nothing
            Return ComputeProportionalBiasTrend(plotX, differences, False, unusedAnchor)
        End Function

        Private Shared Function ComputeProportionalBiasTrend(plotX As Double(), differences As Double(),
                                                             descriptive As Boolean,
                                                             ByRef anchor As (X As Double, Y As Double)?) As TestResult
            If plotX Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(plotX)))
            If differences Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(differences)))
            If plotX.Length <> differences.Length Then CoreServices.Errors.LogAndThrow(New ArgumentException("plotX and differences must have the same length."))
            If plotX.Length < 3 Then CoreServices.Errors.LogAndThrow(New ArgumentException("At least 3 points are required for the proportional-bias trend check."))

            Dim n As Integer = plotX.Length
            Dim axisScale = plotX.Max(Function(value) Math.Abs(value))
            Dim differenceScale = differences.Max(Function(value) Math.Abs(value))
            If axisScale = 0.0 Then axisScale = 1.0
            If differenceScale = 0.0 Then differenceScale = 1.0
            ' Center relative to an observed origin so the mean can lie between
            ' adjacent representable axis values without rounding away that offset.
            Dim firstX = plotX(0), firstY = differences(0)
            Dim centeredX = plotX.Select(Function(value) ScaledDeviation(value, firstX, axisScale)).ToArray()
            Dim centeredY = differences.Select(Function(value) ScaledDeviation(value, firstY, differenceScale)).ToArray()
            Dim meanOffsetX = centeredX.Average(), meanOffsetY = centeredY.Average()
            Dim sxx As Double = 0.0
            Dim sxy As Double = 0.0
            For i As Integer = 0 To n - 1
                Dim dx = centeredX(i) - meanOffsetX
                Dim dy = centeredY(i) - meanOffsetY
                centeredX(i) = dx
                centeredY(i) = dy
                sxx += dx * dx
                sxy += dx * dy
            Next

            If sxx <= 0.0 Then
                Return New TestResult With {
                    .Pvalue = Double.NaN,
                    .TestStatistics1 = Double.NaN,
                    .TestStatistics2 = Double.NaN,
                    .DF1 = Double.NaN,
                    .strSpecialInformation = "Proportional-bias trend not computed because the x-axis values have zero variance."
                }
            End If

            Dim scaledSlope = sxy / sxx
            Dim slope = ScaledCoefficient(scaledSlope, differenceScale, axisScale)
            Dim fittedAtFirst = firstY + differenceScale * (meanOffsetY - scaledSlope * meanOffsetX)
            If IsFinite(slope) AndAlso IsFinite(fittedAtFirst) Then anchor = (firstX, fittedAtFirst)
            If descriptive OrElse Not IsFinite(slope) Then
                Return New TestResult With {.Pvalue = Double.NaN, .TestStatistics1 = If(IsFinite(slope), slope, Double.NaN),
                    .TestStatistics2 = Double.NaN, .DF1 = Double.NaN,
                    .strSpecialInformation = If(descriptive, "Descriptive OLS trend. Inference is unavailable for repeated observations.",
                        "The trend slope is outside the supported numeric range.")}
            End If
            Dim sse As Double = 0.0
            For i As Integer = 0 To n - 1
                Dim resid = centeredY(i) - scaledSlope * centeredX(i)
                sse += resid * resid
            Next

            Dim df As Integer = n - 2
            Dim mse As Double = sse / Math.Max(1, df)
            Dim scaledError = Math.Sqrt(mse / sxx)
            Const roundoff As Double = 1.4210854715202004E-14
            Dim fittedRange = Math.Abs(scaledSlope) * centeredX.Max(Function(value) Math.Abs(value))
            Dim nearExact = Math.Sqrt(mse) <= roundoff * Math.Max(1.0, fittedRange)
            Dim exact = nearExact AndAlso ExactCollinearity(plotX, differences)
            Dim tValue = If(scaledError > 0.0 AndAlso Not exact, scaledSlope / scaledError, Double.NaN)
            Dim pTwoSided = If(IsFinite(tValue), 2.0 * (1.0 - distributions.T_CDF(Math.Abs(tValue), df)), Double.NaN)

            Return New TestResult With {
                .Pvalue = pTwoSided,
                .TestStatistics1 = slope,
                .TestStatistics2 = tValue,
                .DF1 = df,
                .strSpecialInformation = If(IsFinite(tValue),
                    $"OLS trend of differences on the selected x-axis quantity. SE(slope) = {ScaledCoefficient(scaledError, differenceScale, axisScale)}.",
                    "OLS trend inference is unavailable because the residual variance is zero or the statistic is outside the supported numeric range.")
            }
        End Function

        Private Shared Function ExactCollinearity(x As Double(), y As Double()) As Boolean
            Dim second = Array.FindIndex(x, Function(value) value <> x(0))
            If second < 0 Then Return False
            ' Binary64 values are integers in units of 2^-1074. Cross-products of
            ' the integer differences distinguish an exact line from a near-exact one.
            Dim xOrigin = Binary64Integer(x(0)), yOrigin = Binary64Integer(y(0))
            Dim dx = Binary64Integer(x(second)) - xOrigin
            Dim dy = Binary64Integer(y(second)) - yOrigin
            For i = 1 To x.Length - 1
                If (Binary64Integer(x(i)) - xOrigin) * dy <> (Binary64Integer(y(i)) - yOrigin) * dx Then Return False
            Next
            Return True
        End Function

        Private Shared Function Binary64Integer(value As Double) As BigInteger
            Dim bits = BitConverter.DoubleToInt64Bits(value)
            Dim exponent = CInt((bits >> 52) And &H7FFL)
            Dim fraction = bits And &HFFFFFFFFFFFFFL
            Dim magnitude = If(exponent = 0, New BigInteger(fraction),
                New BigInteger(fraction Or &H10000000000000L) << (exponent - 1))
            Return If(bits < 0L, -magnitude, magnitude)
        End Function

        Private Shared Function ScaledDeviation(value As Double, center As Double, scale As Double) As Double
            Dim deviation = value - center
            Return If(IsFinite(deviation), deviation / scale, value / scale - center / scale)
        End Function

        Private Shared Function ScaledCoefficient(value As Double, numeratorScale As Double, denominatorScale As Double) As Double
            Dim product = value * numeratorScale
            If IsFinite(product) AndAlso (product <> 0.0 OrElse value = 0.0) Then Return product / denominatorScale
            Dim quotient = value / denominatorScale
            If IsFinite(quotient) AndAlso quotient <> 0.0 Then Return quotient * numeratorScale
            Return Math.Sign(value) * Math.Exp(Math.Log(Math.Abs(value)) + Math.Log(numeratorScale) - Math.Log(denominatorScale))
        End Function

        ''' <summary> 
        ''' Computes repeated-measures Bland–Altman summary statistics from subject-grouped paired observations. 
        ''' </summary> 
        ''' <param name="subjectIds">Subject identifiers aligned with <paramref name="plotX"/> and <paramref name="differences"/>.</param> 
        ''' <param name="plotX">The x-axis values used for plotting.</param> 
        ''' <param name="differences">The transformed paired differences.</param> 
        ''' <param name="opts">Bland–Altman options controlling repeated-measures eligibility and fallback behavior.</param> 
        ''' <returns> 
        ''' A tuple indicating whether repeated-measures analysis should be used, together with within-subject SD, 
        ''' subject summaries, and any explanatory note. 
        ''' </returns> 
        ''' <remarks> 
        ''' <para> 
        ''' Subjects are first grouped by identifier. A subject is eligible for repeated-measures variance estimation only if 
        ''' it has at least <see cref="BlandAltmanOptions.MinPairsPerSubject"/> usable pairs, with an enforced minimum of 2 
        ''' because within-subject variance cannot be estimated from a single observation. 
        ''' </para> 
        ''' <para> 
        ''' Subject means returned for plotting depend on <see cref="BlandAltmanOptions.ExcludeSingletonSubjects"/>: 
        ''' when <c>True</c>, only variance-eligible subjects are returned for subject-mean plotting; otherwise all subjects are returned. 
        ''' </para> 
        ''' </remarks> 
        Private Shared Function ComputeRepeatedStatistics(subjectIds As Object(),
                                                  plotX As Double(),
                                                  differences As Double(),
                                                  opts As BlandAltmanOptions,
                                                  Optional retainedIndices As List(Of Integer) = Nothing,
                                                  Optional repeatedIndices As List(Of Integer) = Nothing,
                                                  Optional plotMembership As List(Of Integer()) = Nothing) As (UseRepeated As Boolean,
                                                                                  WithinSubjectSD As Double,
                                                                                  BetweenSubjectSD As Double,
                                                                                  SubjectCount As Integer,
                                                                                  ExcludedSubjectCount As Integer,
                                                                                  SubjectMeanPlotX As Double(),
                                                                                  SubjectMeanPlotY As Double(),
                                                                                  SubjectLabels As Object(),
                                                                                  SubjectObservationCounts As Integer(),
                                                                                  SubjectMeanDifferences As Double(),
                                                                                  SubjectMeanXAxis As Double(),
                                                                                  Note As String)

            Dim groups As New Dictionary(Of String, SubjectAccumulator)(StringComparer.Ordinal)
            Dim membership As Dictionary(Of SubjectAccumulator, List(Of Integer)) = Nothing
            If retainedIndices IsNot Nothing Then membership = New Dictionary(Of SubjectAccumulator, List(Of Integer))
            For i As Integer = 0 To subjectIds.Length - 1
                Dim key As String = Convert.ToString(subjectIds(i), Globalization.CultureInfo.InvariantCulture)
                If Not groups.ContainsKey(key) Then
                    Dim accumulator As New SubjectAccumulator(subjectIds(i))
                    groups.Add(key, accumulator)
                    membership?.Add(accumulator, New List(Of Integer))
                End If
                groups(key).Add(plotX(i), differences(i))
                If membership IsNot Nothing Then membership(groups(key)).Add(retainedIndices(i))
            Next

            Dim minPairs As Integer = Math.Max(2, opts.MinPairsPerSubject)
            Dim minSubjects As Integer = Math.Max(2, opts.MinSubjects)
            Dim eligible As New List(Of SubjectAccumulator)
            Dim displaySubjects As New List(Of SubjectAccumulator)
            Dim excluded As Integer = 0

            For Each kv As KeyValuePair(Of String, SubjectAccumulator) In groups
                Dim subj As SubjectAccumulator = kv.Value
                Dim qualifies As Boolean = (subj.Count >= minPairs)

                If qualifies Then
                    eligible.Add(subj)
                Else
                    excluded += 1
                End If

                If opts.ExcludeSingletonSubjects Then
                    If qualifies Then displaySubjects.Add(subj)
                Else
                    displaySubjects.Add(subj)
                End If
            Next

            If eligible.Count < minSubjects Then
                Return (False, Double.NaN, Double.NaN,
                        eligible.Count,
                        excluded,
                        Nothing, Nothing, Nothing, Nothing, Nothing, Nothing,
                        $"Subject IDs were supplied, but fewer than {minSubjects} subject(s) had at least {minPairs} usable pair(s); ordinary Bland–Altman was used.")
            End If

            Dim ssWithin As Double = 0.0
            Dim dfWithin As Integer = 0
            Dim nonconstant As Boolean = False

            For Each s In eligible
                Dim meanD As Double = s.DifferenceMean
                For Each dVal As Double In s.Differences
                    nonconstant = nonconstant OrElse dVal <> s.Differences(0)
                    ssWithin += (dVal - meanD) * (dVal - meanD)
                Next
                dfWithin += s.Count - 1
            Next

            If dfWithin <= 0 Then
                Return (False, Double.NaN, Double.NaN,
                        eligible.Count,
                        excluded,
                        Nothing, Nothing, Nothing, Nothing, Nothing, Nothing,
                        "Repeated-measures variance could not be estimated; ordinary Bland–Altman was used.")
            End If

            Dim sw As Double = Math.Sqrt(ssWithin / dfWithin)
            If Not IsFinite(sw) OrElse (sw = 0.0 AndAlso nonconstant) Then
                Dim scale = eligible.Max(Function(subject) subject.Differences.Max(Function(value) Math.Abs(value)))
                If scale > 0.0 Then
                    Dim scaledSS = 0.0
                    For Each subject In eligible
                        Dim center = subject.DifferenceMean
                        For Each value In subject.Differences
                            Dim distance = ScaledDeviation(value, center, scale)
                            scaledSS += distance * distance
                        Next
                    Next
                    sw = scale * Math.Sqrt(scaledSS / dfWithin)
                End If
            End If
            Dim eligibleMeanDiffs As Double() = eligible.Select(Function(s) s.DifferenceMean).ToArray()
            Dim betweenSubjectSD As Double = If(eligibleMeanDiffs.Length >= 2, AgreementSd(eligibleMeanDiffs), Double.NaN)
            If membership IsNot Nothing Then repeatedIndices.AddRange(eligible.SelectMany(Function(subject) membership(subject)).OrderBy(Function(index) index))

            ' Only materialize subject-mean arrays when the selected plot mode can actually use them.
            If opts.PlotMode = RepeatedBlandAltmanPlotMode.AllObservations Then
                Return (True,
                        sw,
                        betweenSubjectSD,
                        eligible.Count,
                        excluded,
                        Nothing, Nothing, Nothing, Nothing, Nothing, Nothing,
                        String.Empty)
            End If

            Dim plotSubjects As List(Of SubjectAccumulator) = displaySubjects
            If membership IsNot Nothing Then plotMembership.AddRange(plotSubjects.Select(Function(subject) membership(subject).ToArray()))

            Dim subjectMeanPlotX As Double() = plotSubjects.Select(Function(s) s.XMean).ToArray()
            Dim subjectMeanPlotY As Double() = plotSubjects.Select(Function(s) s.DifferenceMean).ToArray()
            Dim subjectLabelsOut As Object() = plotSubjects.Select(Function(s) s.SubjectLabel).ToArray()
            Dim subjectObservationCounts As Integer() = plotSubjects.Select(Function(s) s.Count).ToArray()
            Dim subjectMeanDifferences As Double() = plotSubjects.Select(Function(s) s.DifferenceMean).ToArray()
            Dim subjectMeanXAxis As Double() = plotSubjects.Select(Function(s) s.XMean).ToArray()

            Return (True,
                    sw,
                    betweenSubjectSD,
                    eligible.Count,
                    excluded,
                    subjectMeanPlotX,
                    subjectMeanPlotY,
                    subjectLabelsOut,
                    subjectObservationCounts,
                    subjectMeanDifferences,
                    subjectMeanXAxis,
                    String.Empty)
        End Function

        Private Sub AppendResamplingRunInfoNotes(noteParts As List(Of String), info As ResamplingRunInfo)
            If noteParts Is Nothing OrElse info Is Nothing Then Exit Sub
            If info.SeedUsed <> Integer.MinValue Then noteParts.Add($"Resampling seed = {info.SeedUsed}.")
            If info.ReplicatesRequested > 0 Then noteParts.Add($"Resamples used = {info.ReplicatesUsed} / {info.ReplicatesRequested}.")
            If info.FailedReplicates > 0 Then noteParts.Add($"Failed/discarded resamples = {info.FailedReplicates}.")
            If info.Notes IsNot Nothing Then
                For Each s As String In info.Notes
                    If Not String.IsNullOrWhiteSpace(s) Then noteParts.Add(s.Trim())
                Next
            End If
        End Sub

        Private Function SimpleBootstrapBlandAltmanResamplingResult(differences As Double(),
                                                    observedBias As Double,
                                                    observedSd As Double,
                                                    opts As BlandAltmanOptions,
                                                    Optional progress As IProgressReporter = Nothing,
                                                    Optional randomSeed As Integer = Integer.MinValue) As VectorResamplingResult
            Dim bootOpts As New BootstrapOptions With {
                    .Alpha = opts.Alpha,
                    .Replicates = opts.BootstrapReplicates,
                    .RandomSeed = randomSeed,
                    .MaxFailures = Math.Max(1000, opts.BootstrapReplicates)
                }

            Dim progressCallback As Action(Of Integer, Integer) = CancellationProgress()
            If progress IsNot Nothing Then
                progress.Report(0)
                progressCallback = Sub(completed As Integer, total As Integer)
                                       Dim progressValue As Integer = Convert.ToInt32(Math.Min(100.0, Math.Round(100.0 * completed / Math.Max(1, total))))
                                       progress.Report(progressValue)
                                   End Sub
            End If

            Dim result As VectorResamplingResult = ResamplingBootstrapRunner.RunVectorBootstrap(
                differences.Length,
                Function(idx As Integer())
                    Dim sample As Double() = ResamplingBootstrap.TakeByIndices(differences, idx)
                    Dim meanB As Double = sample.Average()
                    Dim sdB As Double = StatFunc.stDev(sample)
                    Return New Double() {meanB, meanB - DefaultLoAMultiplier * sdB, meanB + DefaultLoAMultiplier * sdB}
                End Function,
                bootOpts,
                New String() {"Bias", "Lower LoA", "Upper LoA"},
                "Bland–Altman bootstrap",
                50,
                progressCallback)

            result.ObservedStatistics = New Double() {observedBias, observedBias - DefaultLoAMultiplier * observedSd, observedBias + DefaultLoAMultiplier * observedSd}
            Return result
        End Function

        Private Function SimpleJackknifeBlandAltmanResamplingResult(differences As Double(),
                                                            observedBias As Double,
                                                            observedSd As Double,
                                                            opts As BlandAltmanOptions) As VectorResamplingResult
            Dim jkOpts As New JackknifeOptions With {.Alpha = opts.Alpha}

            Dim result As VectorResamplingResult = ResamplingJackknifeRunner.RunVectorJackknife(
                differences.Length,
                Function(idx As Integer())
                    Dim sample As Double() = ResamplingBootstrap.TakeByIndices(differences, idx)
                    Dim meanJ As Double = sample.Average()
                    Dim sdJ As Double = StatFunc.stDev(sample)
                    Return New Double() {meanJ, meanJ - DefaultLoAMultiplier * sdJ, meanJ + DefaultLoAMultiplier * sdJ}
                End Function,
                jkOpts,
                New String() {"Bias", "Lower LoA", "Upper LoA"},
                "Bland–Altman jackknife",
                2, CancellationProgress())

            result.ObservedStatistics = New Double() {
                observedBias,
                observedBias - DefaultLoAMultiplier * observedSd,
                observedBias + DefaultLoAMultiplier * observedSd}

            ResamplingCore.AppendNote(result.RunInfo, "Jackknife CIs use leave-one-pair-out resampling.")
            Return result
        End Function

        Private Function RepeatedSubjectOmissions(subjectIds As Object(), plotX As Double(), differences As Double(),
                                                   opts As BlandAltmanOptions, notes As List(Of String)) As (Expected As Integer, Bias As Double(), Lower As Double(), Upper As Double())
            Dim blocks = ResamplingBootstrap.BuildClusterIndexBlocks(subjectIds)
            Dim bias As New List(Of Double)(blocks.Count)
            Dim lower As New List(Of Double)(blocks.Count)
            Dim upper As New List(Of Double)(blocks.Count)
            Dim failedRepeatDesign = 0
            Dim failedRange = 0
            For Each indices In ResamplingJackknife.ClusterLeaveOneOutIndices(blocks)
                FitCancellation.ThrowIfCancellationRequested()
                Dim remainingDifferences = ResamplingBootstrap.TakeByIndices(differences, indices)
                Dim estimate = AgreementMean(remainingDifferences)
                If IsFinite(estimate) Then bias.Add(estimate)
                Dim repeated = ComputeRepeatedStatistics(ResamplingBootstrap.TakeByIndices(subjectIds, indices),
                    ResamplingBootstrap.TakeByIndices(plotX, indices), remainingDifferences, opts)
                If Not repeated.UseRepeated Then
                    failedRepeatDesign += 1
                    Continue For
                End If
                Dim halfWidth = DefaultLoAMultiplier * repeated.WithinSubjectSD
                Dim lowerEstimate = estimate - halfWidth
                Dim upperEstimate = estimate + halfWidth
                If Not IsFinite(lowerEstimate) OrElse Not IsFinite(upperEstimate) Then failedRange += 1
                If IsFinite(lowerEstimate) Then lower.Add(lowerEstimate)
                If IsFinite(upperEstimate) Then upper.Add(upperEstimate)
            Next
            pWithinOmissions = (blocks.Count, Math.Min(lower.Count, upper.Count))
            notes.Add($"Whole-subject omissions expected {blocks.Count}. Bias: {bias.Count} successful, {blocks.Count - bias.Count} failed. " &
                If(lower.Count = upper.Count, $"Within-subject limits: {lower.Count} successful, {blocks.Count - lower.Count} failed.",
                   $"Lower within-subject limit: {lower.Count} successful, {blocks.Count - lower.Count} failed. " &
                   $"Upper within-subject limit: {upper.Count} successful, {blocks.Count - upper.Count} failed."))
            If failedRepeatDesign > 0 Then notes.Add($"{failedRepeatDesign} omission(s) left too few eligible subjects for within-subject limits. Limit inference requires every omission.")
            If failedRange > 0 Then notes.Add($"{failedRange} omission(s) produced limits outside the supported numeric range.")
            Return (blocks.Count, bias.ToArray(), lower.ToArray(), upper.ToArray())
        End Function

        Private Function RepeatedBootstrapBlandAltmanResamplingResult(subjectIds As Object(),
                                                      plotX As Double(),
                                                      differences As Double(),
                                                      observedBias As Double,
                                                      observedWithinSubjectSD As Double,
                                                      opts As BlandAltmanOptions,
                                                      Optional progress As IProgressReporter = Nothing,
                                                      Optional randomSeed As Integer = Integer.MinValue) As VectorResamplingResult
            Dim bootOpts As New BootstrapOptions With {
                    .Alpha = opts.Alpha,
                    .Replicates = opts.BootstrapReplicates,
                    .RandomSeed = randomSeed,
                    .MaxFailures = Math.Max(opts.BootstrapReplicates * 20, 1000)
                }
            Dim clusterBlocks As List(Of Integer()) = ResamplingBootstrap.BuildClusterIndexBlocks(subjectIds)
            Dim minSuccessful As Integer = Math.Max(100, Convert.ToInt32(Math.Ceiling(bootOpts.Replicates * 0.5)))

            Dim progressCallback As Action(Of Integer, Integer) = CancellationProgress()
            If progress IsNot Nothing Then
                progress.Report(0)
                progressCallback = Sub(completed As Integer, total As Integer)
                                       Dim progressValue As Integer = Convert.ToInt32(Math.Min(100.0, Math.Round(100.0 * completed / Math.Max(1, total))))
                                       progress.Report(progressValue)
                                   End Sub
            End If

            Dim result As VectorResamplingResult = ResamplingBootstrapRunner.RunVectorClusterBootstrap(
                clusterBlocks,
                Function(idx As Integer())
                    Dim boot = BuildSyntheticSubjectBootstrapSample(subjectIds, plotX, differences, idx, clusterBlocks)
                    Dim repeated = ComputeRepeatedStatistics(boot.SubjectIds, boot.PlotX, boot.Differences, opts)
                    If Not repeated.UseRepeated OrElse Double.IsNaN(repeated.WithinSubjectSD) OrElse repeated.WithinSubjectSD <= 0.0 Then
                        Throw New InvalidOperationException("Repeated-measures statistics could not be estimated for this clustered bootstrap replicate.")
                    End If
                    Dim biasB As Double = boot.Differences.Average()
                    Return New Double() {biasB, biasB - DefaultLoAMultiplier * repeated.WithinSubjectSD, biasB + DefaultLoAMultiplier * repeated.WithinSubjectSD}
                End Function,
                bootOpts,
                New String() {"Bias", "Lower LoA", "Upper LoA"},
                "Repeated Bland–Altman clustered bootstrap",
                minSuccessful,
                progressCallback)

            result.ObservedStatistics = New Double() {observedBias, observedBias - DefaultLoAMultiplier * observedWithinSubjectSD, observedBias + DefaultLoAMultiplier * observedWithinSubjectSD}
            ResamplingCore.AppendNote(result.RunInfo, "Repeated-measures bootstrap CIs use clustered resampling at the subject level.")

            Return result
        End Function

        Private Function CancellationProgress() As Action(Of Integer, Integer)
            If Not FitCancellation.CanBeCanceled Then Return Nothing
            Return Sub(attempted, requested) FitCancellation.ThrowIfCancellationRequested()
        End Function

        Private Shared Function BuildSyntheticSubjectBootstrapSample(subjectIds As Object(),
                                                                     plotX As Double(),
                                                                     differences As Double(),
                                                                     resampledIndices As Integer(),
                                                                     clusterBlocks As List(Of Integer())) As (SubjectIds As Object(), PlotX As Double(), Differences As Double())
            ValidateClusterBlocks(clusterBlocks)

            Dim blockLengthByRow As New Dictionary(Of Integer, Integer)()
            For Each block As Integer() In clusterBlocks
                If block Is Nothing OrElse block.Length = 0 Then
                    CoreServices.Errors.LogAndThrow(New InvalidOperationException("Cluster blocks must not contain empty blocks."))
                End If
                For Each rowIndex As Integer In block
                    blockLengthByRow(rowIndex) = block.Length
                Next
            Next

            Dim outIds As New List(Of Object)(resampledIndices.Length)
            Dim outX As New List(Of Double)(resampledIndices.Length)
            Dim outD As New List(Of Double)(resampledIndices.Length)
            Dim pos As Integer = 0
            Dim drawOrdinal As Integer = 0

            While pos < resampledIndices.Length
                Dim firstRow As Integer = resampledIndices(pos)
                If Not blockLengthByRow.ContainsKey(firstRow) Then
                    CoreServices.Errors.LogAndThrow(New InvalidOperationException("Resampled clustered bootstrap index does not map to a known source block."))
                End If

                Dim blockLength As Integer = blockLengthByRow(firstRow)
                If pos + blockLength > resampledIndices.Length Then
                    CoreServices.Errors.LogAndThrow(New InvalidOperationException("Clustered bootstrap sample ended inside a subject block; the sample cannot be reconstructed."))
                End If

                Dim baseKey As String = Convert.ToString(subjectIds(firstRow), Globalization.CultureInfo.InvariantCulture)
                Dim syntheticId As String = $"{baseKey}__bs{drawOrdinal}"

                For offset As Integer = 0 To blockLength - 1
                    Dim rowIndex As Integer = resampledIndices(pos + offset)
                    outIds.Add(syntheticId)
                    outX.Add(plotX(rowIndex))
                    outD.Add(differences(rowIndex))
                Next

                pos += blockLength
                drawOrdinal += 1
            End While

            Return (outIds.ToArray(), outX.ToArray(), outD.ToArray())
        End Function

        Private Shared Function IsMissingSubjectId(value As Object) As Boolean
            If value Is Nothing OrElse Convert.IsDBNull(value) Then Return True
            If TypeOf value Is String Then Return String.IsNullOrWhiteSpace(Convert.ToString(value, Globalization.CultureInfo.CurrentCulture))
            Return False
        End Function

        Private Shared Function NormalizeSubjectId(value As Object) As Object
            If TypeOf value Is String Then Return Convert.ToString(value, Globalization.CultureInfo.CurrentCulture).Trim()
            Return value
        End Function

        Private Shared Function ComputeXAxisValue(reference As Double,
                                                  test As Double,
                                                  mode As BlandAltmanXAxisMode) As Double
            Select Case mode
                Case BlandAltmanXAxisMode.MeanOfMethods : Return StablePairMean(reference, test)
                Case BlandAltmanXAxisMode.ReferenceMethod : Return reference
                Case BlandAltmanXAxisMode.TestMethod : Return test
                Case Else
                    CoreServices.Errors.LogAndThrow(New ArgumentOutOfRangeException(NameOf(mode), "Unsupported Bland–Altman x-axis mode."))
                    Return Double.NaN
            End Select
        End Function

        Private Shared Function GetXAxisLabel(referenceName As String,
                                              testName As String,
                                              mode As BlandAltmanXAxisMode) As String
            Select Case mode
                Case BlandAltmanXAxisMode.MeanOfMethods : Return $"Mean of methods ({referenceName}, {testName})"
                Case BlandAltmanXAxisMode.ReferenceMethod : Return referenceName
                Case BlandAltmanXAxisMode.TestMethod : Return testName
                Case Else : Return "Method average"
            End Select
        End Function

        Private Shared Function GetScaleDisplayText(scale As BlandAltmanScale) As String
            Select Case scale
                Case BlandAltmanScale.RawDifference : Return "Raw difference"
                Case BlandAltmanScale.PercentOfMean : Return "Percent of paired mean"
                Case BlandAltmanScale.PercentOfReference : Return "Percent of reference"
                Case BlandAltmanScale.PercentOfTest : Return "Percent of test"
                Case BlandAltmanScale.LogRatio : Return "Log ratio"
                Case Else : Return "Unknown"
            End Select
        End Function

        Private Shared Function GetXAxisDisplayText(mode As BlandAltmanXAxisMode) As String
            Select Case mode
                Case BlandAltmanXAxisMode.MeanOfMethods : Return "Mean of methods"
                Case BlandAltmanXAxisMode.ReferenceMethod : Return "Reference method"
                Case BlandAltmanXAxisMode.TestMethod : Return "Test method"
                Case Else : Return "Unknown"
            End Select
        End Function

        Private Shared Function GetCiMethodDisplayText(method As AgreementCiMethod) As String
            Select Case method
                Case AgreementCiMethod.Analytical : Return "Analytical"
                Case AgreementCiMethod.Jackknife : Return "Jackknife"
                Case AgreementCiMethod.BootstrapPercentile : Return "Bootstrap percentile"
                Case AgreementCiMethod.BootstrapBCa : Return "Bootstrap BCa"
                Case Else : Return "Unknown"
            End Select
        End Function

        Private Sub ResetFitState()
            pResult = Nothing
            pIsFitted = False
            pPlotXLabel = String.Empty
            pPlotYLabel = String.Empty
            pScaleNote = String.Empty
            pDroppedPairCount = 0
            pUsedRepeatedModel = False
            pSubjectCount = 0
            pExcludedSubjectCount = 0
            pWithinSubjectSD = Double.NaN
            pSubjectMeanPlotX = Nothing
            pSubjectMeanPlotY = Nothing
            pSubjectLabels = Nothing
            pBootstrapRunInfo = Nothing
            pJackknifeRunInfo = Nothing
            pWithinOmissions = Nothing
            pTrendAnchor = Nothing
        End Sub

        Private NotInheritable Class SubjectAccumulator
            Public ReadOnly SubjectLabel As Object
            Public ReadOnly XValues As New List(Of Double)
            Public ReadOnly Differences As New List(Of Double)

            Public Sub New(label As Object)
                SubjectLabel = label
            End Sub

            Public Sub Add(x As Double, d As Double)
                XValues.Add(x)
                Differences.Add(d)
            End Sub

            Public ReadOnly Property Count As Integer
                Get
                    Return Differences.Count
                End Get
            End Property

            Public ReadOnly Property XMean As Double
                Get
                    Return If(XValues.Count = 0, Double.NaN, AgreementMean(XValues.ToArray()))
                End Get
            End Property

            Public ReadOnly Property DifferenceMean As Double
                Get
                    Return If(Differences.Count = 0, Double.NaN, AgreementMean(Differences.ToArray()))
                End Get
            End Property
        End Class

    End Class

End Namespace
