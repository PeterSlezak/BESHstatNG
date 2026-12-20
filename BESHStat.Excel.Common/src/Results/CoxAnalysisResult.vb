Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.distributions
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Core.survival

Public NotInheritable Class CoxAnalysisResult
    Public Const UnsafeWriteCode As String = "cox.unsafe-write"

    Private Sub New(input As PreparedCoxInput, status As CoxFitStatus, document As OutputDocument, reason As String)
        Me.Input = input
        Me.FitStatus = status
        Me.Document = document
        WriteBlockReason = reason
        Tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToList().AsReadOnly()
    End Sub

    Public ReadOnly Property Input As PreparedCoxInput
    Public ReadOnly Property FitStatus As CoxFitStatus
    Public ReadOnly Property Document As OutputDocument
    Public ReadOnly Property Tables As IReadOnlyList(Of OutputTableArtifact)
    Public ReadOnly Property WriteBlockReason As String

    Friend Shared Function Create(input As PreparedCoxInput, options As CoxOptions, records As List(Of SurvivalRecord),
                                  status As CoxFitStatus, fit As CoxResult, model As CoxPH, cancellation As CancellationToken,
                                  Optional prediction As CoxPredictionRequest = Nothing) As CoxAnalysisResult
        Dim artifacts As New List(Of OutputArtifact)
        Dim reason = FailureMessage(status)
        Dim events = Enumerable.Count(records, Function(record) record.Censorship = 1)
        Dim strata = records.GroupBy(Function(record) record.Stratum, StringComparer.Ordinal).ToArray()
        Dim names = input.Model.PredictorNames.ToArray()
        Dim confidence = 1 - options.Alpha

        artifacts.Add(Table("fit", "Cox proportional hazards fit", {"Measure", "Value"}, {
            {"Fit status", CObj(status.ToString())},
            {"Included", records.Count},
            {"Events", events},
            {"Censored", records.Count - events},
            {"Excluded", input.ExcludedRowIds.Count},
            {"Strata", strata.Length},
            {"Tie method", options.Ties.ToString()},
            {"Variance basis", If(options.RobustVariance, "Individual-score sandwich", "Model-based")},
            {"Confidence level", confidence},
            {"Iterations", If(fit Is Nothing, Nothing, CObj(fit.Iterations))},
            {"Optimizer reported convergence", If(fit Is Nothing, Nothing, CObj(fit.Converged))},
            {"Null partial log likelihood", If(fit Is Nothing, Nothing, Safe(fit.LogLikelihoodNull))},
            {"Final partial log likelihood", If(fit Is Nothing, Nothing, Safe(fit.LogLikelihood))}}))
        Dim byStratum(strata.Length - 1, 3) As Object
        For i = 0 To strata.Length - 1
            Dim group = strata(i)
            Dim nEvents = group.Count(Function(record) record.Censorship = 1)
            byStratum(i, 0) = If(input.Roles.Input.Strata Is Nothing, "Overall", group.Key)
            byStratum(i, 1) = group.Count()
            byStratum(i, 2) = nEvents
            byStratum(i, 3) = group.Count() - nEvents
        Next
        artifacts.Add(Table("strata", "Cox sample by stratum", {"Stratum", "Included", "Events", "Censored"}, byStratum))
        If input.ExcludedRowIds.Count > 0 Then
            Dim omissions = input.Roles.Omissions
            Dim values(omissions.Count - 1, 1) As Object
            For i = 0 To omissions.Count - 1
                values(i, 0) = omissions(i).Row.WorksheetRow
                values(i, 1) = omissions(i).Reason
            Next
            artifacts.Add(Table("exclusions", "Excluded Cox observations", {"Worksheet row", "Reason"}, values))
        End If
        If status = CoxFitStatus.Converged Then
            Dim selected = If(options.RobustVariance, fit.VarCovRobust, fit.VarCov)
            Dim ci = (confidence * 100).ToString("G15", CultureInfo.InvariantCulture) & "% CI "
            Dim boundsValid As Boolean
            Dim coefficients = CoefficientTable(names, fit, selected, options.Alpha, boundsValid)
            artifacts.Add(Table("coefficients", "Cox coefficients and hazard ratios",
                {"Coefficient", "Beta", "Standard error", "Wald z", "P-value", "Hazard ratio", ci & "lower", ci & "upper"}, coefficients, {4},
                "Hazard ratios are per one-unit change in the expanded column, holding other fitted columns fixed. " &
                "Categorical contrasts use the retained reference level. Coefficients use the expanded predictor scale without centering."))
            If Not boundsValid Then
                reason = "The coefficient scale yields a nonrepresentable hazard ratio, confidence limit, or Wald inference. Affected values are blank."
            End If
            AddTests(artifacts, fit, model, names.Length)
            If options.ReturnCovariance Then
                Dim covariance(names.Length - 1, names.Length) As Object
                For i = 0 To names.Length - 1
                    covariance(i, 0) = names(i)
                    For j = 0 To names.Length - 1
                        covariance(i, j + 1) = selected(i, j)
                    Next
                Next
                artifacts.Add(Table("covariance", If(options.RobustVariance, "Robust covariance", "Model-based covariance"),
                    {"Coefficient"}.Concat(names).ToArray(), covariance))
            End If
            AddCoding(artifacts, input)
            If options.AllResiduals Then AddResiduals(artifacts, model, names, records, options, input.Roles.Input.Strata IsNot Nothing, cancellation)
            If options.PHScoreTest Then AddPhTest(artifacts, model, names, records, options, cancellation)
        End If
        If options.IterationDetails AndAlso fit IsNot Nothing Then
            Dim details = model.CaptureIterationDetails()
            If details IsNot Nothing AndAlso fit.Iterations > 0 Then
                Dim body(fit.Iterations - 1, names.Length + 2) As Object
                For i = 0 To fit.Iterations - 1
                    body(i, 0) = i + 1
                    For j = 0 To names.Length + 1
                        body(i, j + 1) = Safe(details(j, i))
                    Next
                Next
                artifacts.Add(Table("iterations", "Cox iteration history",
                    {"Iteration"}.Concat(names).Concat({"Partial log likelihood", "Absolute change"}).ToArray(), body))
            End If
        End If
        If reason IsNot Nothing Then
            Warning(artifacts, "fit." & If(status = CoxFitStatus.Converged, "inference-unavailable", status.ToString()), reason)
            artifacts.Add(New OutputDiagnosticArtifact("cox-unsafe-write", OutputDiagnosticSeverity.Fault, UnsafeWriteCode, reason, "fit"))
        End If
        If status = CoxFitStatus.Converged Then
            CoxSurvivalArtifacts.Append(artifacts, input, options, model, strata, prediction, cancellation)
        ElseIf prediction IsNot Nothing Then
            Warning(artifacts, "prediction.fit-unavailable", "Profile survival predictions require a usable completed Cox fit.")
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New CoxAnalysisResult(input, status, New OutputDocument(artifacts), reason)
    End Function

    Private Shared Function CoefficientTable(names As String(), fit As CoxResult, covariance As Double(,), alpha As Double,
                                              ByRef inferenceAvailable As Boolean) As Object(,)
        Dim values(names.Length - 1, 7) As Object
        Dim critical = ZCritTwoSided(alpha)
        inferenceAvailable = Finite(critical)
        For i = 0 To names.Length - 1
            Dim beta = fit.Coefficients(i)
            Dim se = Math.Sqrt(covariance(i, i))
            Dim z = beta / se
            Dim probability = 2 * PNorm(-Math.Abs(z))
            Dim hr = Math.Exp(beta)
            Dim lower = Math.Exp(beta - critical * se)
            Dim upper = Math.Exp(beta + critical * se)
            values(i, 0) = names(i)
            values(i, 1) = beta
            values(i, 2) = se
            values(i, 3) = Safe(z)
            values(i, 4) = If(Finite(z), Safe(probability), Nothing)
            values(i, 5) = Positive(hr)
            values(i, 6) = Positive(lower)
            values(i, 7) = Positive(upper)
            For column = 3 To 7
                inferenceAvailable = inferenceAvailable AndAlso values(i, column) IsNot Nothing
            Next
        Next
        Return values
    End Function

    Private Shared Sub AddTests(artifacts As List(Of OutputArtifact), fit As CoxResult, model As CoxPH, degrees As Integer)
        Dim lr As Double? = Math.Max(0, 2 * (fit.LogLikelihood - fit.LogLikelihoodNull))
        Dim score = model.CaptureScoreStatistic()
        Dim warnings As New List(Of String)
        Dim body(,) As Object = {
            {"Likelihood-ratio", SafeStatistic(lr), degrees, CheckedTail(lr, degrees, "likelihood-ratio", warnings)},
            {"Model-based score", SafeStatistic(score), degrees, CheckedTail(score, degrees, "model-based score", warnings)}}
        artifacts.Add(Table("tests", "Ordinary Cox model tests", {"Test", "Chi-square", "df", "P-value"}, body, {3},
            "Likelihood-ratio and score tests use the ordinary partial likelihood and model-based information."))
        If warnings.Count > 0 Then Warning(artifacts, "test-unavailable", String.Join(" ", warnings))
    End Sub

    Private Shared Sub AddCoding(artifacts As List(Of OutputArtifact), input As PreparedCoxInput)
        Dim levels = input.Model.CategoricalColumns.SelectMany(Function(column) column.Levels.Select(
            Function(level) New With {.Term = column.ColumnName, .Code = level.Code, .Label = level.Value.DisplayText,
                .IsReference = level.Code = input.Roles.ReferenceCodes(column.SelectedColumn)})).ToArray()
        If levels.Length = 0 Then Return
        Dim body(levels.Length - 1, 3) As Object
        For i = 0 To levels.Length - 1
            body(i, 0) = levels(i).Term
            body(i, 1) = levels(i).Code
            body(i, 2) = levels(i).Label
            body(i, 3) = levels(i).IsReference
        Next
        artifacts.Add(Table("coding", "Cox categorical coding", {"Variable", "Design code", "Worksheet level", "Reference"}, body,
            note:="Factor references use design codes. Numeric levels retain their values and text or mixed levels are numbered in worksheet order before incomplete rows are excluded."))
    End Sub

    Private Shared Sub AddResiduals(artifacts As List(Of OutputArtifact), model As CoxPH, names As String(),
                                    records As List(Of SurvivalRecord), options As CoxOptions, stratified As Boolean,
                                    cancellation As CancellationToken)
        Dim kinds = {ResidualType.Martingale, ResidualType.Deviance, ResidualType.CoxSnell, ResidualType.Score,
            ResidualType.Schoenfeld, ResidualType.SchoenfeldScaled, ResidualType.Dfbeta, ResidualType.Dfbetas}
        Dim labels = {"martingale", "deviance", "cox-snell", "score", "schoenfeld", "scaled-schoenfeld", "dfbeta", "dfbetas"}
        For i = 0 To kinds.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim id = labels(i)
            Dim kind = kinds(i)
            Dim eventOnly = kind = ResidualType.Schoenfeld OrElse kind = ResidualType.SchoenfeldScaled
            Dim scalar = kind = ResidualType.Martingale OrElse kind = ResidualType.Deviance OrElse kind = ResidualType.CoxSnell
            Dim columnLabels = If(scalar, {id}, names)
            Dim ordered = ResidualOrder(records, eventOnly)
            Dim values As Dictionary(Of Integer, Double()) = Nothing
            Try
                values = model.Residuals(kind)
            Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse TypeOf ex Is InvalidOperationException
                Warning(artifacts, id & "-unavailable", id & " residuals are unavailable for this fit.")
                Continue For
            End Try
            If values Is Nothing OrElse ordered.Any(Function(record) Not values.ContainsKey(record.Index) OrElse
                values(record.Index) Is Nothing OrElse values(record.Index).Length <> columnLabels.Length) Then
                Warning(artifacts, id & "-unavailable", id & " residuals lack verified worksheet identity.")
                Continue For
            End If
            Dim body(ordered.Length - 1, 3 + columnLabels.Length) As Object
            Dim allFinite As Boolean = True
            For row = 0 To ordered.Length - 1
                Dim record = ordered(row)
                body(row, 0) = record.Index
                body(row, 1) = record.Time
                body(row, 2) = record.Censorship
                body(row, 3) = If(stratified, CObj(record.Stratum), Nothing)
                For column = 0 To columnLabels.Length - 1
                    Dim value = values(record.Index)(column)
                    body(row, column + 4) = Safe(value)
                    allFinite = allFinite AndAlso Finite(value)
                Next
            Next
            Dim note = If(eventOnly, "Event rows only, ordered by stratum, event time and worksheet row.",
                "Observation rows are ordered by worksheet row.")
            If options.Ties = TieMethod.Efron AndAlso scalar Then
                note &= " Uses the native baseline-exposure convention for tied failures."
            End If
            If kind = ResidualType.Dfbeta OrElse kind = ResidualType.Dfbetas OrElse kind = ResidualType.SchoenfeldScaled Then
                note &= " Uses the model-based covariance."
            End If
            If Not allFinite Then Warning(artifacts, id & "-nonfinite", id & " residuals have unavailable values. Affected cells are blank.")
            artifacts.Add(Table(id, id & " residuals", {"Worksheet row", "Time", "Status", "Stratum"}.Concat(columnLabels).ToArray(), body, note:=note))
        Next
        Warning(artifacts, "likelihood-displacement-unavailable", "Likelihood displacement is unavailable because its native output has no verified worksheet key.")
    End Sub

    Friend Shared Function ResidualOrder(records As List(Of SurvivalRecord), eventOnly As Boolean) As SurvivalRecord()
        Return If(eventOnly, records.Where(Function(record) record.Censorship = 1).
            OrderBy(Function(record) record.Stratum, StringComparer.Ordinal).ThenBy(Function(record) record.Time).ThenBy(Function(record) record.Index),
            records.OrderBy(Function(record) record.Index)).ToArray()
    End Function

    Private Shared Sub AddPhTest(artifacts As List(Of OutputArtifact), model As CoxPH, names As String(),
                                 records As List(Of SurvivalRecord), options As CoxOptions, cancellation As CancellationToken)
        Dim warningId = "ph-unavailable"
        Dim events = records.Where(Function(record) record.Censorship = 1).Select(Function(record) record.Time).ToArray()
        If options.RobustVariance OrElse events.Length < 2 OrElse events.Any(Function(time) time <= 0) OrElse events.Distinct().Count() <> events.Length Then
            Warning(artifacts, warningId, "The native scaled Schoenfeld time-trend test requires model-based variance and at least two distinct positive event times, with no tied events.")
            Return
        End If
        Dim results As New List(Of List(Of TestResult))
        Try
            For Each transform In {"identity", "log", "rank"}
                cancellation.ThrowIfCancellationRequested()
                results.Add(model.ComputePHScoreTest(transform))
            Next
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse TypeOf ex Is InvalidOperationException
            Warning(artifacts, warningId, "The native scaled Schoenfeld time-trend test is unavailable.")
            Return
        End Try
        Dim body(names.Length, 6) As Object
        Dim warnings As New List(Of String)
        For i = 0 To names.Length
            body(i, 0) = If(i = names.Length, "Global test", names(i))
            For j = 0 To results.Count - 1
                Dim statistic = results(j)(i).TestStatistics1
                body(i, 1 + j * 2) = SafeStatistic(statistic)
                body(i, 2 + j * 2) = CheckedTail(statistic, If(i = names.Length, names.Length, 1), "time trend", warnings)
            Next
        Next
        If warnings.Count > 0 Then Warning(artifacts, "ph-tail-unavailable", String.Join(" ", warnings.Distinct(StringComparer.Ordinal)))
        artifacts.Add(Table("ph", "Native scaled Schoenfeld time trend",
            {"Coefficient", "Time chi-square", "Time p-value", "Log time chi-square", "Log time p-value", "Rank time chi-square", "Rank time p-value"},
            body, {2, 4, 6}, "Native scaled-residual trend statistics with identity, log and rank transforms."))
    End Sub

    Private Shared Function CheckedTail(statistic As Double?, degrees As Integer, label As String, warnings As List(Of String)) As Object
        If SafeStatistic(statistic) Is Nothing Then
            warnings.Add("The " & label & " statistic is unavailable.")
            Return Nothing
        End If
        Dim value = statistic.GetValueOrDefault()
        Dim native = 1 - ChiSquareCDF(value, degrees)
        Dim reference = BlockedChiSquareTail.Survival(value, degrees)
        If Not Finite(native) OrElse Not Finite(reference) OrElse Math.Abs(native - reference) > 2.0E-10R * reference Then
            warnings.Add("The " & label & " p-value failed an upper-tail accuracy check.")
            Return Nothing
        End If
        Return native
    End Function

    Friend Shared Function Table(id As String, title As String, headers As String(), body As Object(,),
                                  Optional pvalues As Integer() = Nothing, Optional note As String = Nothing) As OutputTableArtifact
        Dim tableRows = body.GetLength(0)
        Dim values(tableRows + If(note Is Nothing, 0, 1), headers.Length - 1) As Object
        For column = 0 To headers.Length - 1
            values(0, column) = headers(column)
        Next
        For row = 0 To tableRows - 1
            For column = 0 To headers.Length - 1
                values(row + 1, column) = body(row, column)
            Next
        Next
        If note IsNot Nothing Then values(tableRows + 1, 0) = note
        Return New OutputTableArtifact("table-cox-" & id, New ResultTableOutputModel(values, 1, 1, If(note Is Nothing, 0, 1), pvalues), title)
    End Function

    Friend Shared Sub Warning(artifacts As List(Of OutputArtifact), code As String, message As String)
        artifacts.Add(New OutputDiagnosticArtifact("cox-" & code, OutputDiagnosticSeverity.Warning, "cox." & code, message))
    End Sub

    Private Shared Function FailureMessage(status As CoxFitStatus) As String
        Select Case status
            Case CoxFitStatus.NoEvents
                Return "No event was observed in the retained sample. Cox coefficients are unavailable."
            Case CoxFitStatus.NoInformation
                Return "The retained event risk sets contain no within-stratum predictor information for these ties."
            Case CoxFitStatus.NonEstimable
                Return "The expanded effects are rank deficient within the event risk sets, or the fitted likelihood failed its null-model check."
            Case CoxFitStatus.SingularInformation
                Return "The fitted information or selected covariance does not support finite positive standard errors."
            Case CoxFitStatus.Overflow
                Return "The Cox calculation exceeded finite numeric precision. Check predictor scales and starting values."
            Case CoxFitStatus.MonotoneLikelihood
                Return "The selected effects admit a monotone likelihood direction. The partial likelihood has no finite maximum."
            Case CoxFitStatus.IterationLimit
                Return "The Cox optimizer reached the iteration limit before convergence. Inference is unavailable."
            Case CoxFitStatus.InvalidStart
                Return "The starting coefficients do not give a finite initial partial log likelihood."
            Case Else
                Return Nothing
        End Select
    End Function

    Private Shared Function SafeStatistic(value As Double?) As Object
        Return If(value.HasValue AndAlso value.GetValueOrDefault() >= 0, Safe(value.GetValueOrDefault()), Nothing)
    End Function

    Private Shared Function Positive(value As Double) As Object
        Return If(value > 0, Safe(value), Nothing)
    End Function

    Private Shared Function Safe(value As Double) As Object
        Return If(Finite(value), CObj(value), Nothing)
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return CoxFitAvailability.Finite(value)
    End Function
End Class
