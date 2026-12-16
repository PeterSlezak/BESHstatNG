Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.AppInfrastructure

''' <summary>Executes existing agreement owners over validated inputs. No registration or write permission is granted.</summary>
Public NotInheritable Class AgreementExecution
    Private Sub New()
    End Sub

    Public Shared Function PassingBablok(input As PreparedAgreementPairs, alpha As Double,
                                         Optional grouped As Boolean = False, Optional groupName As String = "",
                                         Optional cancellation As CancellationToken = Nothing) As AgreementPreparedReport
        cancellation.ThrowIfCancellationRequested()
        Dim values = NumericValues(input)
        CheckAlpha(alpha)
        If CLng(values.Reference.Length) * (values.Reference.Length - 1L) > Integer.MaxValue Then
            Throw New ArgumentException("The pairwise slope budget exceeds the owning Passing-Bablok capacity.", NameOf(input))
        End If
        Dim keys = If(grouped, KeyValues(input), Nothing)
        Dim model As New PassinbBablok(values.Reference, values.Test, input.ReferenceName, input.TestName, keys, groupName) With {.alpha = alpha}
        If grouped Then
            model.GroupedBlockPassingBablok()
        Else
            model.PassingBablokCI()
        End If
        cancellation.ThrowIfCancellationRequested()
        Return PassingBablokReport(input, model)
    End Function

    Friend Shared Function PassingBablokReport(input As PreparedAgreementPairs, model As PassinbBablok) As AgreementPreparedReport
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        Dim completed = model.GetCompletedFit()
        Dim payload = AgreementPlotPayload.PassingBablok(completed, input)
        Dim settings As New AgreementFitSettings(AgreementMethod.PassingBablok, completed.Alpha,
            If(completed.Grouped, "Cross-group slopes", "Simple Passing-Bablok"), grouped:=completed.Grouped)
        Dim intervals = completed.CopyIntervals()
        Return New AgreementPreparedReport(input, Nothing, settings, completed.Tables(), payload,
            {New AgreementInterval("Intercept", intervals.InterceptCI, False), New AgreementInterval("Slope", intervals.SlopeCI, False)},
            Array.Empty(Of AnalysisMetricArtifact)(), Nothing)
    End Function

    Public Shared Function Deming(input As PreparedAgreementPairs, selection As DemingRequestSelection,
                                  Optional seed As Integer? = Nothing, Optional progress As IProgressReporter = Nothing,
                                  Optional cancellation As CancellationToken = Nothing) As AgreementPreparedReport
        cancellation.ThrowIfCancellationRequested()
        If selection Is Nothing Then Throw New ArgumentNullException(NameOf(selection))
        Dim values = NumericValues(input)
        Dim options = selection.CreateOptions()
        CheckAlpha(options.Alpha)
        If options.VarianceModel = DemingVarianceModel.KnownPointwiseSD Then
            If input.Roles Is Nothing OrElse Not input.Roles.ReferenceSdColumn.HasValue OrElse Not input.Roles.TestSdColumn.HasValue Then
                Throw New ArgumentException("Pointwise Deming requires both SD roles bound to the admitted pair sources.", NameOf(input))
            End If
            If options.SDx IsNot Nothing OrElse options.SDy IsNot Nothing Then
                Throw New ArgumentException("For a captured design, supply SDs only through the verified source roles.", NameOf(selection))
            End If
            options.SDx = input.Pairs.Select(Function(pair) DirectCast(pair.ReferenceSd.Value, Double)).ToArray()
            options.SDy = input.Pairs.Select(Function(pair) DirectCast(pair.TestSd.Value, Double)).ToArray()
        End If
        Dim model As New WeightedDemingRegression(values.Reference, values.Test, input.ReferenceName, input.TestName, options) With {.FitCancellation = cancellation}
        ExecuteDeming(model, selection.Execution, seed, progress)
        cancellation.ThrowIfCancellationRequested()
        Return DemingReport(input, model, options, selection.Execution, seed)
    End Function

    Friend Shared Function FitNativeDeming(input As PreparedAgreementPairs, model As WeightedDemingRegression,
                                          selection As DemingRequestSelection, progress As IProgressReporter) As AgreementPreparedReport
        If model.Result IsNot Nothing Then Throw New InvalidOperationException("The owning Deming model has already completed.")
        Dim raw = model.PairInput()
        VerifyNativePairs(input, raw.Reference.Select(Function(value) CObj(value)), raw.Test.Select(Function(value) CObj(value)),
            raw.ReferenceName, raw.TestName, True, "Reference", "Test")
        Dim options = selection.CreateOptions()
        If options.VarianceModel = DemingVarianceModel.KnownPointwiseSD Then
            If Not MatchesStandardDeviations(options.SDx, input.Pairs.Select(Function(pair) pair.ReferenceSd)) OrElse
               Not MatchesStandardDeviations(options.SDy, input.Pairs.Select(Function(pair) pair.TestSd)) Then
                Throw New InvalidOperationException("The Deming fit standard deviations differ from the bound native SD roles.")
            End If
        End If
        model.Options = options
        ExecuteDeming(model, selection.Execution, progress:=progress)
        Return DemingReport(input, model, options, selection.Execution, Nothing)
    End Function

    Private Shared Function MatchesStandardDeviations(values As Double(), cells As IEnumerable(Of AgreementCell)) As Boolean
        If values Is Nothing Then Return False
        Dim bound = cells.ToArray()
        Return values.Length = bound.Length AndAlso values.Select(Function(value, index) bound(index) IsNot Nothing AndAlso
            LegacyAgreementCapture.SamePrimitive(value, bound(index).Value)).All(Function(matches) matches)
    End Function

    Private Shared Function DemingReport(input As PreparedAgreementPairs, model As WeightedDemingRegression, options As DemingOptions,
                                        execution As DemingExecutionIntent, seed As Integer?) As AgreementPreparedReport
        Dim payload = AgreementPlotPayload.FromVerifiedNativeFit(model, input)
        Dim fitted = model.Result
        Dim settings As New AgreementFitSettings(AgreementMethod.Deming, options.Alpha, fitted.MethodName, seed, options.CiMethod,
            deming:=options, demingExecution:=execution, effectiveBootstrapSeed:=model.FittedBootstrapSeed)
        Return New AgreementPreparedReport(input, Nothing, settings, model.wrapResults(), payload,
            {New AgreementInterval("Intercept", fitted.InterceptCI, True), New AgreementInterval("Slope", fitted.SlopeCI, True)},
            {Metric("Residual SD", fitted.ResidualSD)}, fitted.Notes, intervalUnavailableReason:=model.IntervalUnavailableReason)
    End Function

    Public Shared Sub ExecuteDeming(model As WeightedDemingRegression, execution As DemingExecutionIntent,
                                    Optional seed As Integer? = Nothing, Optional progress As IProgressReporter = Nothing)
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        Select Case execution
            Case DemingExecutionIntent.AnalyticalMcr : model.DemingAnalyticalCI_MCR()
            Case DemingExecutionIntent.AnalyticalClosedForm : model.DemingAnalyticalCI()
            Case DemingExecutionIntent.Jackknife : model.FitJackknifeCI()
            Case DemingExecutionIntent.Bootstrap, DemingExecutionIntent.Fit : model.Fit(progress, If(seed, Integer.MinValue))
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(execution))
        End Select
    End Sub

    Public Shared Function BlandAltman(input As PreparedAgreementPairs, selection As BlandRequestSelection,
                                       Optional seed As Integer? = Nothing, Optional cancellation As CancellationToken = Nothing,
                                       Optional decisionLimits As BlandAgreementDecisionLimits = Nothing) As AgreementPreparedReport
        cancellation.ThrowIfCancellationRequested()
        If selection Is Nothing Then Throw New ArgumentNullException(NameOf(selection))
        Dim values = NumericValues(input)
        Dim options = selection.CreateOptions()
        If options.SubjectIds IsNot Nothing Then Throw New ArgumentException("Use the bound subject role instead of a separate ID array.", NameOf(selection))
        If input.Roles?.KeyColumn.HasValue OrElse input.Pairs.Any(Function(pair) pair.Key IsNot Nothing) Then
            options.SubjectIds = input.Pairs.Select(Function(pair) pair.Key?.Value).ToArray()
        End If
        Dim validation = PairedOptionPolicy.ValidateBland(options, values.Reference, values.Test)
        If validation.HasErrors Then
            Dim mapped = validation.Issues.Select(Function(issue) MapBlandIssue(issue, input))
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport(mapped))
        End If
        Return FitBland(input, values.Reference, values.Test, options, seed, cancellation, decisionLimits, Nothing,
            validation.Issues.Select(Function(issue) MapBlandIssue(issue, input)))
    End Function

    Friend Shared Function FitNativeBland(input As PreparedAgreementPairs, selection As BlandRequestSelection,
                                         decisionLimits As BlandAgreementDecisionLimits) As AgreementPreparedReport
        Dim values = NumericValues(input)
        Dim options = selection.CreateOptions()
        Dim keys As Object() = Nothing
        If input.Pairs(0).Key IsNot Nothing Then
            If input.Pairs.Any(Function(pair) pair.Key Is Nothing) Then Throw New InvalidOperationException("The native subject role is incomplete.")
            keys = input.Pairs.Select(Function(pair) pair.Key.Value).ToArray()
        End If
        If (keys Is Nothing) <> (options.SubjectIds Is Nothing) OrElse
           (keys IsNot Nothing AndAlso Not SameValues(keys, options.SubjectIds)) Then
            Throw New InvalidOperationException("The Bland-Altman subject identifiers differ from the bound native role.")
        End If
        Return FitBland(input, values.Reference, values.Test, options, Nothing, Nothing, decisionLimits, PairedOptionPolicy.BlandScaleLabel(options.Scale), Nothing)
    End Function

    Private Shared Function FitBland(input As PreparedAgreementPairs, reference As Double(), test As Double(),
                                     options As BlandAltmanOptions, seed As Integer?, cancellation As CancellationToken,
                                     decisionLimits As BlandAgreementDecisionLimits, scaleLabel As String,
                                     issues As IEnumerable(Of SpreadsheetValidationIssue)) As AgreementPreparedReport
        Dim model As New BlandAltmanAgreement(reference, test, input.ReferenceName, input.TestName, options) With {
            .RecordSourceMembership = True, .FitCancellation = cancellation}
        Dim fitted = model.Fit(If(seed, Integer.MinValue))
        cancellation.ThrowIfCancellationRequested()
        Dim tables = model.wrapResults()
        Dim plotData = model.GetFittedPlotData()
        If decisionLimits IsNot Nothing Then decisionLimits.AppendTables(tables, fitted, If(scaleLabel, plotData.YLabel))
        Dim membership = model.FittedSourceMembership()
        Dim plot = AgreementPlotPayload.Bland(plotData, fitted, input.Pairs.Count,
            options.PlotMode, membership.Observations, membership.SubjectMeans)
        Dim settings As New AgreementFitSettings(AgreementMethod.BlandAltman, options.Alpha, fitted.MethodName,
            seed, options.CiMethod, bland:=options, effectiveBootstrapSeed:=model.FittedBootstrapSeed)
        Dim metrics As New List(Of AnalysisMetricArtifact) From {Metric("SD of differences", fitted.SdDifference),
            Metric("Repeatability coefficient", fitted.RepeatabilityCoefficient), Metric("Analyzed observations", fitted.ObservationCount),
            Metric("Repeated model subjects", fitted.SubjectCount), Metric("Excluded repeated-model subjects", fitted.ExcludedSubjectCount)}
        If fitted.UsedRepeatedModel Then
            metrics.Add(Metric("Within-subject SD", fitted.WithinSubjectSD))
            metrics.Add(Metric("Between-subject SD", fitted.BetweenSubjectSD))
        End If
        If fitted.ProportionalBias IsNot Nothing AndAlso Not fitted.UsedRepeatedModel Then
            metrics.Add(Probability("Proportional bias", fitted.ProportionalBias.Pvalue))
        End If
        Dim trend As (Slope As Double, MeanX As Double, MeanY As Double)? = Nothing
        If model.FittedTrendAnchor.HasValue Then
            trend = (fitted.ProportionalBias.TestStatistics1, model.FittedTrendAnchor.Value.X, model.FittedTrendAnchor.Value.Y)
        End If
        Return New AgreementPreparedReport(input, Nothing, settings, tables, plot,
            {New AgreementInterval("Bias (test relative to reference)", fitted.BiasCI, True),
             New AgreementInterval("Lower limit of agreement", fitted.LowerLoACI, True),
             New AgreementInterval("Upper limit of agreement", fitted.UpperLoACI, True)}, metrics, fitted.Notes,
             membership.Observations, membership.RepeatedSD, issues:=issues, decisionLimits:=decisionLimits,
             usedRepeatedModel:=fitted.UsedRepeatedModel, blandTrend:=trend, blandJackknifeCounts:=model.FittedJackknifeCounts)
    End Function

    Public Shared Function LinConcordance(input As PreparedAgreementPairs, selection As LinRequestSelection,
                                          Optional seed As Integer? = Nothing, Optional progress As IProgressReporter = Nothing,
                                          Optional cancellation As CancellationToken = Nothing) As AgreementPreparedReport
        cancellation.ThrowIfCancellationRequested()
        If selection Is Nothing Then Throw New ArgumentNullException(NameOf(selection))
        Dim values = NumericValues(input)
        Dim options = selection.CreateOptions()
        If options.SubjectIds IsNot Nothing Then options.SubjectIds = options.SubjectIds.Select(AddressOf ImmutableIdentifier).ToArray()
        CheckAlpha(options.Alpha)
        Dim model As New LinConcordanceCorrelation(values.Reference, values.Test, input.ReferenceName, input.TestName, options)
        model.Fit(progress, If(seed, Integer.MinValue))
        cancellation.ThrowIfCancellationRequested()
        Return LinReport(input, model, options, seed)
    End Function

    Friend Shared Function FitNativeLin(input As PreparedAgreementPairs, model As LinConcordanceCorrelation,
                                       selection As LinRequestSelection, progress As IProgressReporter) As AgreementPreparedReport
        If model.Result IsNot Nothing Then Throw New InvalidOperationException("The owning Lin concordance model has already completed.")
        Dim raw = model.PairInput()
        VerifyNativePairs(input, raw.Reference.Select(Function(value) CObj(value)), raw.Test.Select(Function(value) CObj(value)),
            raw.ReferenceName, raw.TestName, True, "Reference", "Test")
        Dim options = selection.CreateOptions()
        model.Options = options
        model.Fit(progress)
        Return LinReport(input, model, options, Nothing)
    End Function

    Private Shared Function LinReport(input As PreparedAgreementPairs, model As LinConcordanceCorrelation, options As LinConcordanceOptions,
                                    seed As Integer?) As AgreementPreparedReport
        Dim plot = AgreementPlotPayload.FromVerifiedNativeFit(model, input)
        Dim fitted = model.Result
        Dim metrics As New List(Of AnalysisMetricArtifact) From {Metric("Pearson correlation", fitted.PearsonR),
            Metric("Bias correction factor", fitted.BiasCorrectionFactor), Metric("Location shift", fitted.LocationShift),
            Metric("Scale shift", fitted.ScaleShift), Metric("Accuracy", fitted.Accuracy), Metric("Precision", fitted.Precision),
            Metric("Null concordance", options.NullConcordance)}
        If fitted.HypothesisTest IsNot Nothing Then metrics.Add(Probability("Concordance hypothesis test", fitted.HypothesisTest.Pvalue))
        Dim settings As New AgreementFitSettings(AgreementMethod.LinConcordance, options.Alpha, "Lin concordance",
            seed, options.CiMethod, lin:=options, effectiveBootstrapSeed:=model.FittedBootstrapSeed)
        Return New AgreementPreparedReport(input, Nothing, settings, model.wrapResults(), plot,
            {New AgreementInterval("Lin concordance correlation", fitted.ConcordanceCI, True)}, metrics, model.FittedNotes(),
            intervalUnavailableReason:=model.FittedIntervalUnavailableReason)
    End Function

    Public Shared Function Kappa(input As PreparedAgreementPairs, options As KappaOptions,
                                 Optional seed As Integer? = Nothing, Optional progress As IProgressReporter = Nothing,
                                 Optional cancellation As CancellationToken = Nothing) As AgreementPreparedReport
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing OrElse input.IsNumeric Then Throw New ArgumentException("Prepared categorical rating pairs are required.", NameOf(input))
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        Dim selected = KappaRequestSelection.Copy(options)
        CheckAlpha(selected.Alpha)
        If selected.Categories IsNot Nothing Then selected.Categories = selected.Categories.Select(AddressOf ImmutableIdentifier).ToArray()
        Dim reference = input.Pairs.Select(Function(pair) pair.Reference.Value).ToArray()
        Dim test = input.Pairs.Select(Function(pair) pair.Test.Value).ToArray()
        Dim grouped = reference.Concat(test).GroupBy(Function(value) WeightedKappaAgreement.CategoryKey(WeightedKappaAgreement.NormalizeCategoryValue(value)), StringComparer.Ordinal).ToArray()
        Dim levels = If(selected.Categories Is Nothing, grouped.Length, selected.Categories.Length)
        If CLng(levels) * levels > 10000 Then Throw New ArgumentException("The shared kappa category square exceeds 10000 cells.", NameOf(options))
        Dim collisions = grouped.Where(Function(group) group.Distinct().Count() > 1).Select(Function(group) group.Key)
        Dim model As New WeightedKappaAgreement(reference, test, input.ReferenceName, input.TestName, selected)
        model.Fit(progress, If(seed, Integer.MinValue))
        cancellation.ThrowIfCancellationRequested()
        Return KappaReport(input, model, selected, seed, collisions)
    End Function

    Friend Shared Function FitNativeKappa(input As PreparedAgreementPairs, model As WeightedKappaAgreement,
                                         selection As KappaRequestSelection, progress As IProgressReporter) As AgreementPreparedReport
        If model.Result IsNot Nothing Then Throw New InvalidOperationException("The owning kappa model has already completed.")
        Dim raw = model.PairInput()
        VerifyNativePairs(input, raw.Reference, raw.Test, raw.ReferenceName, raw.TestName, False, "Rater 1", "Rater 2")
        Dim options = selection.CreateOptions()
        model.Options = options
        model.Fit(progress)
        Return KappaReport(input, model, options, Nothing)
    End Function

    Private Shared Function KappaReport(input As PreparedAgreementPairs, model As WeightedKappaAgreement, selected As KappaOptions,
                                       seed As Integer?, Optional collisions As IEnumerable(Of String) = Nothing) As AgreementPreparedReport
        Dim fitted = model.Result
        If fitted Is Nothing Then Throw New InvalidOperationException("Weighted kappa has not completed.")
        If collisions Is Nothing Then
            collisions = input.Pairs.SelectMany(Function(pair) {pair.Reference, pair.Test}).
                GroupBy(Function(cell) WeightedKappaAgreement.CategoryKey(WeightedKappaAgreement.NormalizeCategoryValue(cell.Value)), StringComparer.Ordinal).
                Where(Function(group) group.Where(Function(cell) cell.Raw IsNot Nothing).
                  Select(Function(cell) New SpreadsheetCategoryValue(cell.Raw.ToCellValue()).Key).Distinct().Count() > 1).
                Select(Function(group) group.Key)
        End If
        Dim metrics As New List(Of AnalysisMetricArtifact) From {Metric("Observed agreement", fitted.ObservedAgreement),
            Metric("Expected agreement", fitted.ExpectedAgreement), Metric("Weighted observed agreement", fitted.WeightedObservedAgreement),
            Metric("Weighted expected agreement", fitted.WeightedExpectedAgreement)}
        If fitted.HypothesisTest IsNot Nothing Then metrics.Add(Probability("Kappa hypothesis test", fitted.HypothesisTest.Pvalue))
        Dim design As New AgreementKappaDesign(fitted, input, collisions)
        Dim settings As New AgreementFitSettings(AgreementMethod.Kappa, selected.Alpha, selected.Weighting.ToString(),
            seed, selected.CiMethod, kappa:=selected, effectiveBootstrapSeed:=model.FittedBootstrapSeed)
        Return New AgreementPreparedReport(input, Nothing, settings, model.wrapResults(), AgreementPlotPayload.TableOnly(AgreementMethod.Kappa),
            {New AgreementInterval("Kappa", fitted.KappaCI, True)}, metrics, model.FittedNotes(), kappa:=design,
            intervalUnavailableReason:=model.FittedIntervalUnavailableReason)
    End Function

    Public Shared Function Icc(input As PreparedAgreementIcc, intent As IccRequestIntent,
                               Optional cancellation As CancellationToken = Nothing) As AgreementPreparedReport
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        If intent Is Nothing OrElse intent.Choice = IccEstimatorChoice.None Then Throw New ArgumentException("An ICC estimator is required.", NameOf(intent))
        CheckAlpha(intent.Alpha)
        Dim oneWay = intent.Choice = IccEstimatorChoice.OneOne OrElse intent.Choice = IccEstimatorChoice.OneAverage
        If oneWay <> input.OneWay Then Throw New ArgumentException("The selected ICC estimator does not match the prepared design.", NameOf(intent))
        Dim model As New IntraclassCorrelation
        Dim estimate As ConfidenceIntervalResult
        Dim repeatability As ConfidenceIntervalResult = Nothing
        If oneWay Then
            Dim values = input.RaggedValues()
            Dim average = intent.Choice = IccEstimatorChoice.OneAverage
            estimate = If(average, model.ICC1k(values, intent.Alpha), model.ICC11(values, intent.Alpha))
            If intent.Repeatability Then repeatability = model.RepeatabilityCoefficient_OneWay(values, average, intent.Alpha)
        Else
            Dim values = input.CompleteValues()
            Select Case intent.Choice
                Case IccEstimatorChoice.TwoOne : estimate = model.ICC21(values, intent.Alpha)
                Case IccEstimatorChoice.TwoAverage : estimate = model.ICC2k(values, intent.Alpha)
                Case IccEstimatorChoice.ThreeOne : estimate = model.ICC31(values, intent.Alpha)
                Case IccEstimatorChoice.ThreeAverage : estimate = model.ICC3k(values, intent.Alpha)
                Case Else : Throw New ArgumentOutOfRangeException(NameOf(intent))
            End Select
            If intent.Repeatability Then
                repeatability = model.RepeatabilityCoefficient_TwoWay(values,
                    intent.Choice = IccEstimatorChoice.TwoOne OrElse intent.Choice = IccEstimatorChoice.TwoAverage,
                    intent.Choice = IccEstimatorChoice.TwoAverage OrElse intent.Choice = IccEstimatorChoice.ThreeAverage, intent.Alpha)
            End If
        End If
        cancellation.ThrowIfCancellationRequested()
        Return IccReport(input, intent, model, estimate, repeatability)
    End Function

    Private Shared Function IccReport(input As PreparedAgreementIcc, intent As IccRequestIntent, model As IntraclassCorrelation,
                                     estimate As ConfidenceIntervalResult, repeatability As ConfidenceIntervalResult) As AgreementPreparedReport
        Dim label = intent.Label(input.Raters.Count)
        Dim intervals As New List(Of AgreementInterval) From {New AgreementInterval(label, estimate, False)}
        If repeatability IsNot Nothing Then intervals.Add(New AgreementInterval("Repeatability coefficient", repeatability, True))
        Dim settings As New AgreementFitSettings(AgreementMethod.Icc, intent.Alpha, label, icc:=intent)
        Return New AgreementPreparedReport(Nothing, input, settings, model.wrapResults(estimate, label),
            AgreementPlotPayload.TableOnly(AgreementMethod.Icc), intervals,
            {Metric("Admitted subjects", input.AdmittedSubjects.Count), Metric("Measurement columns", input.Raters.Count)}, Nothing)
    End Function

    Private Shared Function NumericValues(input As PreparedAgreementPairs) As (Reference As Double(), Test As Double())
        If input Is Nothing OrElse Not input.IsNumeric Then Throw New ArgumentException("Validated numeric agreement pairs are required.", NameOf(input))
        Return (input.Pairs.Select(Function(pair) DirectCast(pair.Reference.Value, Double)).ToArray(),
            input.Pairs.Select(Function(pair) DirectCast(pair.Test.Value, Double)).ToArray())
    End Function

    Private Shared Function KeyValues(input As PreparedAgreementPairs) As Object()
        If input.Pairs.Any(Function(pair) pair.Key Is Nothing OrElse pair.Key.Value Is Nothing) Then
            Throw New ArgumentException("Every admitted pair requires a bound subject or group key.", NameOf(input))
        End If
        Return input.Pairs.Select(Function(pair) pair.Key.Value).ToArray()
    End Function

    Private Shared Sub VerifyNativePairs(input As PreparedAgreementPairs, reference As IEnumerable(Of Object), test As IEnumerable(Of Object),
                                         referenceName As String, testName As String, numeric As Boolean, defaultReference As String, defaultTest As String)
        If input Is Nothing OrElse input.IsNumeric <> numeric OrElse
           Not String.Equals(referenceName, If(String.IsNullOrWhiteSpace(input.ReferenceName), defaultReference, input.ReferenceName.Trim()), StringComparison.Ordinal) OrElse
           Not String.Equals(testName, If(String.IsNullOrWhiteSpace(input.TestName), defaultTest, input.TestName.Trim()), StringComparison.Ordinal) OrElse
           Not SameValues(input.Pairs.Select(Function(pair) pair.Reference.Value), reference) OrElse
           Not SameValues(input.Pairs.Select(Function(pair) pair.Test.Value), test) Then
            Throw New InvalidOperationException("The owning agreement model differs from its bound native pair roles or values.")
        End If
    End Sub

    Private Shared Function SameValues(first As IEnumerable(Of Object), second As IEnumerable(Of Object)) As Boolean
        Dim expected = first.ToArray()
        Dim actual = second.ToArray()
        Return expected.Length = actual.Length AndAlso expected.Select(Function(value, index) LegacyAgreementCapture.SamePrimitive(value, actual(index))).
            All(Function(matches) matches)
    End Function

    Private Shared Function ImmutableIdentifier(value As Object) As Object
        If value Is Nothing OrElse Convert.IsDBNull(value) OrElse TypeOf value Is String OrElse TypeOf value Is Boolean OrElse
           TypeOf value Is Double OrElse TypeOf value Is Single OrElse TypeOf value Is Decimal OrElse
           TypeOf value Is Integer OrElse TypeOf value Is Long OrElse TypeOf value Is Short OrElse TypeOf value Is Byte Then Return value
        Throw New ArgumentException("An agreement identifier must use a supported immutable spreadsheet value.")
    End Function

    Private Shared Function MapBlandIssue(issue As SpreadsheetValidationIssue, input As PreparedAgreementPairs) As SpreadsheetValidationIssue
        If issue.SelectedRow <= 0 OrElse issue.SelectedRow > input.Pairs.Count Then Return issue
        Dim pair = input.Pairs(issue.SelectedRow - 1)
        Dim source = If(issue.Code.StartsWith("bland.subject", StringComparison.Ordinal), pair.Key, pair.Reference)
        If source Is Nothing OrElse source.Origin Is Nothing OrElse issue.Code = "bland.scale.domain" Then
            Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message, issue.FieldPath)
        End If
        Dim origin = source.Origin
        Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message, issue.FieldPath,
            origin.SelectedRow, origin.SelectedColumn, origin.WorksheetRow, origin.WorksheetColumn)
    End Function

    Private Shared Sub CheckAlpha(alpha As Double)
        If Not AgreementPairPreparation.Finite(alpha) OrElse alpha <= 0 OrElse alpha >= 1 Then Throw New ArgumentOutOfRangeException(NameOf(alpha))
    End Sub

    Private Shared Function Metric(name As String, value As Double) As AnalysisMetricArtifact
        Return New AnalysisMetricArtifact(name, value, AnalysisMetricRole.Statistic)
    End Function

    Private Shared Function Probability(name As String, value As Double) As AnalysisMetricArtifact
        Return New AnalysisMetricArtifact(name, value, AnalysisMetricRole.PValue)
    End Function
End Class
