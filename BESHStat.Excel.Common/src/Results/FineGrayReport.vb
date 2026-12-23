Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival

Friend NotInheritable Class FineGrayReport
    Private Const BaselineWidth As Integer = 7
    Private Const PredictionWidth As Integer = 5
    Private Const MaximumWorksheetReportText As Long = 32L * 1024L * 1024L

    Private Sub New()
    End Sub

    Friend Shared Sub CheckSize(input As PreparedFineGrayInput, steps As Integer, prediction As FineGrayPredictionRequest,
                                          Optional worksheetReport As Boolean = False)
        Dim statuses = input.Options.FirstEvent.StatusMap.Causes.Count + 1
        Dim factors = input.Design.CategoricalColumns.Sum(Function(c) c.Levels.Count)
        Dim groups = input.Rows.Select(Function(r) r.Group?.Key).Distinct().Count()
        Dim columns = input.Design.DesignColumnCount + 1L
        Dim cells = 50L + (statuses + 1L) * 5 + (factors + 1L) * 5 + (groups + 1L) * 3 +
                    columns * 11 + columns * columns + (steps + 1L) * BaselineWidth
        Dim text = 4000L + input.Design.PredictorNames.Sum(Function(s) CLng(s.Length)) +
                   input.Design.CategoricalColumns.Sum(Function(c) c.Levels.Sum(Function(level) CLng(c.ColumnName.Length) + level.Value.Key.Length))
        For Each choice In input.Options.FirstEvent.StatusMap.Causes.Prepend(input.Options.FirstEvent.StatusMap.Censor)
            text += choice.Label.Length + choice.Code.Key.Length
        Next
        For Each group In input.Rows.Where(Function(row) row.Group IsNot Nothing).Select(Function(row) row.Group.Key).Distinct()
            text += 2L * group.Length
        Next
        If input.Exclusions.Count > 0 Then
            cells += (input.Exclusions.Count + 1L) * 4
            For Each exclusion In input.Exclusions
                text += 32L + If(exclusion.DesignReason?.Length, 0)
            Next
        End If
        If prediction IsNot Nothing Then
            Dim horizons = If(prediction.Horizons?.Count, steps)
            Dim predictionCells = (CLng(horizons) * prediction.Identities.Count + 1L) * PredictionWidth
            If Not worksheetReport AndAlso predictionCells > PortableOutputCodec.MaximumValues Then Throw OutputCapacityFault()
            cells += predictionCells
            text += CLng(horizons) * prediction.Identities.Sum(Function(s) CLng(s.Length) + 32)
        End If
        If cells > OfficeOutputPlanAdapter.MaximumPreparedCells OrElse
           If(worksheetReport, text > MaximumWorksheetReportText,
              (steps + 1L) * BaselineWidth > PortableOutputCodec.MaximumValues OrElse
              50L * cells + 6L * text > 2L * PortableOutputCodec.MaximumCharacters) Then
            Throw OutputCapacityFault()
        End If
    End Sub

    Private Shared Function OutputCapacityFault() As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(RegressionPredictionDesign.Report("fine-gray.output-budget",
            "The baseline, profiles or diagnostics exceed the report staging or per-table transport capacity. Select fewer profiles or horizons.", "output"))
    End Function

    Friend Shared Function Compose(model As FineGrayFittedModel, predictions As List(Of FineGrayPrediction), confidence As Double,
                                   cancellation As CancellationToken) As OutputDocument
        cancellation.ThrowIfCancellationRequested()
        Dim input = model.Input, fit = model.Fit, options = input.Options.FirstEvent
        Dim map = options.StatusMap
        Dim artifacts As New List(Of OutputArtifact)
        If fit.Status <> FineGrayFitStatus.Completed Then
            artifacts.Add(New OutputDiagnosticArtifact("fine-gray-fit-refused", OutputDiagnosticSeverity.Fault,
                "fine-gray." & fit.Status.ToString(), fit.Reason, "fit"))
            Return New OutputDocument(artifacts)
        End If
        Dim summary(24, 1) As Object
        Row(summary, 0, "Measure", "Value")
        Row(summary, 1, "Selected records", input.Rows.Count + input.Exclusions.Count)
        Row(summary, 2, "Fitted subjects", input.Rows.Count)
        Row(summary, 3, "Excluded records", input.Exclusions.Count)
        Row(summary, 4, "Target cause", map.Causes(input.TargetIndex).Label)
        Row(summary, 5, "Time unit", options.TimeUnit)
        Row(summary, 6, "Censoring distribution", If(options.GroupColumn < 0, "Pooled product limit", "Separate group product limits"))
        Row(summary, 7, "Failure ties", "Breslow blocks, exact times")
        Row(summary, 8, "Last observed time", fit.EndOfFollowUp.Value)
        Row(summary, 9, "Iterations", fit.Iterations)
        Row(summary, 10, "Convergence", fit.Reason)
        Row(summary, 11, "Internal score infinity norm", Box(fit.ScoreNorm))
        Row(summary, 12, "Internal inverse condition estimate", Box(fit.ReciprocalCondition))
        Row(summary, 13, "Effective information rank", fit.Rank.Value)
        Row(summary, 14, "Log pseudo-likelihood", fit.LogLikelihood.Value)
        Row(summary, 15, "Null log pseudo-likelihood", fit.NullLogLikelihood.Value)
        Row(summary, 16, "Coefficient inference", fit.CovarianceReason)
        Row(summary, 17, "Prediction uncertainty", "Unsupported")
        Row(summary, 18, "Covariate design", input.Design.NormalizedFormula)
        Row(summary, 19, "Baseline", "Cumulative subdistribution hazard at the zero covariate design.")
        Row(summary, 20, "Coefficient confidence level (%)", confidence * 100)
        Row(summary, 21, "Baseline uncertainty", "Unsupported")
        If fit.CoefficientInferenceAvailable AndAlso (input.Rows.Count < 50 OrElse fit.Baseline.Sum(Function(block) block.Events) < 10 * fit.Coefficients.Count) Then
            Row(summary, 22, "Small-sample caution", "Wald inference uses a large-sample approximation and may be unreliable with few subjects or target events.")
        End If
        Row(summary, 23, "Cumulative incidence is right-continuous. Values beyond observed follow-up are unavailable.")
        Row(summary, 24, "Censoring groups change the censoring distribution while sharing coefficients and the baseline.")
        artifacts.Add(Table("fine-gray-summary", "Fine–Gray subdistribution-hazard regression", summary, footerRows:=2))

        Dim statusCounts(map.Causes.Count) As Integer
        Dim groupCounts As New SortedDictionary(Of String, Tuple(Of SpreadsheetCategoryValue, Integer))(StringComparer.Ordinal)
        For Each subject In input.Rows
            cancellation.ThrowIfCancellationRequested()
            statusCounts(subject.Observation.CauseIndex + 1) += 1
            Dim key = If(subject.Group?.Key, String.Empty)
            Dim prior As Tuple(Of SpreadsheetCategoryValue, Integer) = Nothing
            groupCounts.TryGetValue(key, prior)
            groupCounts(key) = Tuple.Create(subject.Group, If(prior?.Item2, 0) + 1)
        Next
        Dim legend(statusCounts.Length, 4) As Object
        Row(legend, 0, "Status index (0 = censor)", "Code", "Label", "Role", "Count")
        Row(legend, 1, 0, CodeValue(map.Censor.Code), map.Censor.Label, "Censor", statusCounts(0))
        For i = 0 To map.Causes.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Row(legend, i + 2, i + 1, CodeValue(map.Causes(i).Code), map.Causes(i).Label,
                If(i = input.TargetIndex, "Target", "Competing cause"), statusCounts(i + 1))
        Next
        artifacts.Add(Table("fine-gray-statuses", "Event and censor codes in the fitted cohort", legend))
        Dim groupTable(groupCounts.Count, 2) As Object
        Row(groupTable, 0, "Group", "Typed identity", "Subjects")
        Dim index = 1
        For Each group In groupCounts.Values
            Row(groupTable, index, If(group.Item1 Is Nothing, "Pooled", CodeValue(group.Item1)), group.Item1?.Key, group.Item2)
            index += 1
        Next
        artifacts.Add(Table("fine-gray-censoring-groups", "Censoring distribution groups", groupTable))
        If input.References.Count > 0 Then
            Dim levels(input.Design.CategoricalColumns.Sum(Function(factor) factor.Levels.Count), 4) As Object
            Row(levels, 0, "Predictor", "Level", "Typed identity", "Design code", "Reference")
            index = 1
            For Each factor In input.Design.CategoricalColumns
                For Each level In factor.Levels
                    cancellation.ThrowIfCancellationRequested()
                    Row(levels, index, factor.ColumnName, CodeValue(level.Value), level.Value.Key, level.Code,
                        level.Value.Key = input.References(factor.ColumnName).Value.Key)
                    index += 1
                Next
            Next
            artifacts.Add(Table("fine-gray-factor-levels", "Fitted treatment contrasts", levels))
        End If
        Dim covariance = fit.CopyCoefficientCovariance()
        Dim estimates(fit.Coefficients.Count, If(covariance Is Nothing, 2, 10)) As Object
        If covariance Is Nothing Then
            Row(estimates, 0, "Covariate", "Coefficient", "Subdistribution hazard ratio")
        Else
            Row(estimates, 0, "Covariate", "Coefficient", "Subdistribution hazard ratio", "SE(beta)", "Wald z", "Two-sided p",
                "Beta lower", "Beta upper", "sHR lower", "sHR upper", "Inference availability")
        End If
        Dim critical = -distributions.NormSInv((1 - confidence) / 2)
        For i = 0 To fit.Coefficients.Count - 1
            Dim name = input.Design.PredictorNames(i), beta = fit.Coefficients(i), ratio = fit.HazardRatios(i)
            If covariance Is Nothing Then
                Row(estimates, i + 1, name, beta, ratio)
                Continue For
            End If
            Dim se = Math.Sqrt(covariance(i, i)), z = beta / se
            Dim tail = CoefficientTwoSidedTail(z)
            Dim lower = beta - critical * se, upper = beta + critical * se
            Dim ratioLower = Math.Exp(lower), ratioUpper = Math.Exp(upper)
            Dim available = tail > 0 AndAlso IsFinite(lower) AndAlso IsFinite(upper) AndAlso ratioLower > 0 AndAlso IsFinite(ratioUpper)
            Row(estimates, i + 1, name, beta, ratio, se, FiniteCell(z), If(tail > 0, CObj(tail), Nothing),
                FiniteCell(lower), FiniteCell(upper), If(ratioLower > 0, FiniteCell(ratioLower), Nothing), FiniteCell(ratioUpper),
                If(available, "Available", "Blank results are outside numeric range"))
        Next
        Dim probabilities As New List(Of ResultTableCellAddress)
        If covariance IsNot Nothing Then
            For estimateRow As Integer = 1 To estimates.GetUpperBound(0)
                If estimates(estimateRow, 5) IsNot Nothing Then probabilities.Add(New ResultTableCellAddress(estimateRow, 5))
            Next
        End If
        artifacts.Add(Table("fine-gray-coefficients", "Fixed effects and subdistribution hazard ratios", estimates,
                            pvalueCells:=probabilities))
        If covariance IsNot Nothing Then
            Dim matrix(fit.Coefficients.Count, fit.Coefficients.Count) As Object
            matrix(0, 0) = "Covariate"
            For i = 0 To fit.Coefficients.Count - 1
                matrix(0, i + 1) = input.Design.PredictorNames(i)
                matrix(i + 1, 0) = input.Design.PredictorNames(i)
                For j = 0 To fit.Coefficients.Count - 1
                    matrix(i + 1, j + 1) = covariance(i, j)
                Next
            Next
            artifacts.Add(Table("fine-gray-coefficient-covariance", "Coefficient covariance in original design units", matrix))
        End If
        Dim baseline(fit.Baseline.Count, BaselineWidth - 1) As Object
        Row(baseline, 0, "Target time", "Ordinarily at risk", "Target failures", "Weighted relative-hazard denominator",
            "Baseline jump", "Cumulative baseline hazard", "Log pseudo-likelihood contribution")
        For i = 0 To fit.Baseline.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim p = fit.Baseline(i)
            Row(baseline, i + 1, p.Time, p.AtRisk, p.Events, p.Denominator, p.Jump, p.CumulativeHazard, p.LogContribution)
        Next
        artifacts.Add(Table("fine-gray-baseline", "Zero-design baseline at target failures", baseline))
        If predictions.Count > 0 Then
            Dim cif(predictions.Count, PredictionWidth - 1) As Object
            Row(cif, 0, "Profile", "Worksheet row", "Horizon", "Cumulative incidence", "Availability")
            For i = 0 To predictions.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim p = predictions(i)
                Row(cif, i + 1, p.Identity, p.WorksheetRow, p.Horizon, Box(p.Cif), p.Availability)
            Next
            artifacts.Add(Table("fine-gray-predictions", "Profile cumulative incidence probabilities", cif))
        End If
        If input.Exclusions.Count > 0 Then
            Dim excluded(input.Exclusions.Count, 3) As Object
            Row(excluded, 0, "Worksheet row", "Selected time row", "Incomplete event roles", "Incomplete design roles")
            For i = 0 To input.Exclusions.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim entry = input.Exclusions(i)
                Row(excluded, i + 1, entry.Source.WorksheetRow, entry.Source.SelectedRow,
                    String.Join(", ", entry.EventReasons.Select(Function(reason) reason.FieldPath)), entry.DesignReason)
            Next
            artifacts.Add(Table("fine-gray-exclusions", "Rows excluded jointly from the model and censoring distribution", excluded))
            artifacts.Add(New OutputDiagnosticArtifact("fine-gray-excluded-warning", OutputDiagnosticSeverity.Warning,
                "fine-gray.rows-excluded", "Incomplete records were excluded from the complete analysis cohort.", "input"))
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New OutputDocument(artifacts)
    End Function

    Private Shared Function Box(value As Double?) As Object
        Return If(value.HasValue, CObj(value.Value), Nothing)
    End Function

    Private Shared Function IsFinite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared Function FiniteCell(value As Double) As Object
        Return If(IsFinite(value), CObj(value), Nothing)
    End Function

    Private Shared Function CoefficientTwoSidedTail(z As Double) As Double
        Dim probability = distributions.Erfc(Math.Abs(z) / Math.Sqrt(2))
        If probability > 0 OrElse Math.Abs(z) < 35 OrElse Not IsFinite(z) Then Return probability
        ' Recover subnormal tails if Erfc's implementation has a normal-range cutoff.
        Dim x = (z / 2) * z
        Dim term = 1.0, sum = 1.0
        For i = 1 To 8
            term *= -(i - 0.5) / x
            sum += term
        Next
        Return Math.Exp(700 - x - 0.5 * (Math.Log(Math.PI) + Math.Log(x)) + Math.Log(sum)) * Math.Exp(-700)
    End Function

    Private Shared Function Table(id As String, caption As String, values As Object(,), Optional footerRows As Integer = 0,
                                  Optional pvalueCells As IEnumerable(Of ResultTableCellAddress) = Nothing) As OutputTableArtifact
        Return New OutputTableArtifact(id, New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1,
                                                                    footerRows:=footerRows, pvalueCells:=pvalueCells), caption)
    End Function

    Private Shared Sub Row(matrix As Object(,), index As Integer, ParamArray values As Object())
        For c = 0 To values.Length - 1
            matrix(index, c) = values(c)
        Next
    End Sub

    Private Shared Function CodeValue(code As SpreadsheetCategoryValue) As Object
        Select Case code.Kind
            Case SpreadsheetCellKind.Number
                Return code.NumberValue
            Case SpreadsheetCellKind.Bool
                Return code.BooleanValue
            Case Else
                Return code.TextValue
        End Select
    End Function
End Class
