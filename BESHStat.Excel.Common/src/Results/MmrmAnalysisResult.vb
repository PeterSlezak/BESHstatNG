Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Public NotInheritable Class MmrmAnalysisResult
    Public Const UnsafeWriteCode As String = "mmrm.unsafe-write"

    Private Sub New(input As PreparedMmrmInput, document As OutputDocument, reason As String, status As String)
        Me.Input = input
        Me.Document = document
        WriteBlockReason = reason
        FitStatus = status
        Tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToList().AsReadOnly()
    End Sub

    Public ReadOnly Property Input As PreparedMmrmInput
    Public ReadOnly Property Document As OutputDocument
    Public ReadOnly Property Tables As IReadOnlyList(Of OutputTableArtifact)
    Public ReadOnly Property WriteBlockReason As String
    Public ReadOnly Property FitStatus As String

    Friend Shared Function Create(input As PreparedMmrmInput, request As MixedModelWorkflowRequest, options As MixedModelReportOptions,
                                  fit As MixedModelResult, failure As String, cancellation As CancellationToken,
                                  Optional postHoc As MmrmPostHocOptions = Nothing) As MmrmAnalysisResult
        Dim artifacts As New List(Of OutputArtifact)
        Dim reason As String = failure
        Dim status As String = If(failure Is Nothing, "Converged", "FitFailed")
        Dim inferenceAvailable As Boolean = False
        Dim comparisons As MixedModelPostFitComparisons = Nothing
        If fit IsNot Nothing Then
            If Not fit.Converged OrElse fit.Interrupted Then
                status = If(fit.Interrupted, "Interrupted", "NonConverged")
                reason = "The covariance fit did not converge. Current estimates are provisional and worksheet output is held."
                If Not fit.Interrupted AndAlso fit.Message IsNot Nothing AndAlso
                    fit.Message.IndexOf("maximum iterations reached before convergence", StringComparison.OrdinalIgnoreCase) >= 0 AndAlso
                    fit.Message.IndexOf("Final evaluation failed", StringComparison.OrdinalIgnoreCase) < 0 Then
                    status = "IterationLimit"
                    reason = "The covariance optimizer reached the iteration limit before convergence. Inference is unavailable and worksheet output is held."
                End If
            ElseIf Not FitUsable(fit, input.Model.DesignColumnCount) Then
                status = "FitUnavailable"
                reason = "The fit did not return finite likelihood and estimable covariance results."
            Else
                inferenceAvailable = InferenceUsable(fit, request.Decision.EffectiveInference)
                If Not inferenceAvailable Then
                    status = "InferenceUnavailable"
                    reason = "The requested fixed-effect inference is unavailable for this fit. The selected method was not replaced in the report."
                End If
            End If
        End If
        AddExclusions(artifacts, input)
        If request.Decision.CoerceToReml Then AddDiagnostic(artifacts, "fit.reml",
            "Kenward–Roger inference requires REML. This run used REML for the selected ML request.")
        If fit IsNot Nothing AndAlso fit.Beta IsNot Nothing AndAlso fit.Beta.Length = input.Model.DesignColumnCount Then
            If inferenceAvailable Then
                fit.RequireRequestedLinearInference = True
                If postHoc Is Nothing Then
                    Dim supplemental = MmrmSupplementalTables.Create(input, fit, request, options, cancellation, comparisons)
                    If fit.AdditionalResultTables Is Nothing Then fit.AdditionalResultTables = New List(Of ResultTable)()
                    fit.AdditionalResultTables.AddRange(supplemental.LegacyTables())
                    For Each supplementalWarning In supplemental.Document.Warnings
                        AddDiagnostic(artifacts, supplementalWarning.Code, supplementalWarning.Message, supplementalWarning.FieldPath)
                    Next
                ElseIf options.ClassInformation Then
                    If fit.AdditionalResultTables Is Nothing Then fit.AdditionalResultTables = New List(Of ResultTable)()
                    fit.AdditionalResultTables.Add(MmrmSupplementalTables.ClassInformation(input, MmrmAdvancedReport.Group(input, options, postHoc)))
                End If
            Else
                Dim estimates(fit.Beta.Length - 1, 1) As Object
                For i = 0 To fit.Beta.Length - 1
                    estimates(i, 0) = request.FixedNames(i)
                    estimates(i, 1) = FiniteValue(fit.Beta(i))
                Next
                artifacts.Add(Table("fixed-estimates", "MMRM coefficient estimates, inference unavailable", {"Coefficient", "Estimate"}, estimates))
            End If
            If fit.Converged Then AddCovariance(artifacts, request, fit, options, inferenceAvailable)
            Dim native = MixedModelReportPolicy.Project(MixedModelWorkflowKind.MMRM, fit, options, request.Decision)
            For Each nativeWarning In native.Diagnostics.Warnings
                AddDiagnostic(artifacts, nativeWarning.Code, nativeWarning.Message, nativeWarning.FieldPath)
            Next
            For i = 0 To native.Document.Tables.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim tableModel = native.Document.Tables(i).Model
                Dim section = native.Sections(i)
                Dim id = section.Code.Substring("mixed.section.".Length)
                Select Case section.Label
                    Case "Estimated R covariance matrix" : id = "residual-covariance"
                    Case "Estimated R correlation matrix" : id = "residual-correlation"
                    Case Else
                        If id = "core-or-supplemental" Then id &= "-" & i.ToString(Globalization.CultureInfo.InvariantCulture)
                End Select
                If Not inferenceAvailable AndAlso (id = "fixed-effects" OrElse id = "kr-term-tests") Then Continue For
                If Not options.ResidualCovariance AndAlso (id = "residual-covariance" OrElse id = "residual-correlation") Then Continue For
                If id = "kr-term-tests" Then
                    AddDiagnostic(artifacts, "tests.reference-coded", "Kenward–Roger term tests select groups of expanded coefficients. With an interaction, a main-effect test applies at the interacting factor reference or at a zero-valued interacting covariate.")
                End If
                If id = "fixed-effects" AndAlso request.Decision.EffectiveMethod = MixedModelFitMethod.REML AndAlso
                    request.Decision.EffectiveInference = MixedModelFixedInferenceMethod.Satterthwaite AndAlso
                    request.Fitting.Residual.EffectiveCoreType = NameOf(AR1R) AndAlso fit.BetaP.Any(Function(p) p = 0.0R) Then
                    AddDiagnostic(artifacts, "fit.coefficient-tail-unavailable",
                        "Some coefficient tests and intervals are unavailable because their p-values are outside positive working precision. Estimates and supported comparisons remain available.")
                End If
                Dim available = Sanitize(tableModel)
                If Not available AndAlso id = "fixed-effects" AndAlso reason Is Nothing Then
                    status = "InferenceUnavailable"
                    reason = "Some requested coefficient inference values are outside finite numeric precision."
                    inferenceAvailable = False
                End If
                If Not available AndAlso (id.StartsWith("means-", StringComparison.Ordinal) OrElse
                    id.StartsWith("change-", StringComparison.Ordinal) OrElse id.StartsWith("reference-", StringComparison.Ordinal) OrElse
                    id = "group-differences" OrElse id = "difference-in-change" OrElse id = "kr-term-tests") Then
                    AddDiagnostic(artifacts, "means.inference-unavailable",
                        "Some requested inference values are unavailable at the selected method or working precision. Affected cells are blank.", section.Label)
                End If
                artifacts.Add(New OutputTableArtifact("table-mmrm-" & id, tableModel, section.Label))
            Next
            Dim observations = MixedModelObservationPolicy.Prepare(request, fit, options.Residuals)
            For Each diagnostic In observations.Diagnostics
                AddDiagnostic(artifacts, diagnostic.Code, diagnostic.Message, diagnostic.FieldPath)
            Next
            If observations.Available Then
                artifacts.Add(Table("observations", "Included MMRM observations", observations.Headers, observations.Values))
            End If
            If reason Is Nothing AndAlso (Not observations.Available OrElse fit.FittedMarginal Is Nothing OrElse
                fit.FittedMarginal.Length <> input.Model.ObservationCount OrElse
                (options.Residuals AndAlso (fit.ResidualRaw Is Nothing OrElse fit.ResidualRaw.Length <> input.Model.ObservationCount))) Then
                status = "ObservationAxisUnavailable"
                reason = "Fitted observations and residuals could not be verified against their physical worksheet rows."
            End If
        End If
        cancellation.ThrowIfCancellationRequested()
        Dim summary As New List(Of OutputArtifact)
        AddFitSummary(summary, input, request, options, fit, status, inferenceAvailable)
        artifacts.InsertRange(0, summary)
        If postHoc IsNot Nothing Then
            comparisons = MmrmAdvancedReport.Create(input, request, options, postHoc, If(reason Is Nothing, fit, Nothing), artifacts, cancellation)
        End If
        If reason IsNot Nothing OrElse comparisons Is Nothing Then
            comparisons = MixedModelPostFitComparisons.Unavailable("mmrm", "fit-unavailable",
                "A verified completed MMRM fit is required for post-fit comparisons.")
        End If
        comparisons.AppendTo(artifacts)
        If reason IsNot Nothing Then
            AddDiagnostic(artifacts, "fit.unavailable", reason)
            artifacts.Add(New OutputDiagnosticArtifact("mmrm-unsafe-write", OutputDiagnosticSeverity.Fault, UnsafeWriteCode, reason, "fit"))
        End If
        Return New MmrmAnalysisResult(input, New OutputDocument(artifacts), reason, status)
    End Function

    Private Shared Sub AddFitSummary(artifacts As List(Of OutputArtifact), input As PreparedMmrmInput,
                                     request As MixedModelWorkflowRequest, options As MixedModelReportOptions,
                                     fit As MixedModelResult, status As String, inferenceAvailable As Boolean)
        Dim method = request.Decision.EffectiveInference.ToString()
        Dim usedInference As String = If(inferenceAvailable, method, "Unavailable")
        artifacts.Add(Table("fit", "MMRM fit", {"Measure", "Value"}, {
            {"Fit status", CObj(status)},
            {"Included rows", input.Model.ObservationCount},
            {"Excluded rows", input.ExcludedRowIds.Count},
            {"Subjects", request.Data.CoreData.NoSubjects},
            {"Distinct visits", input.VisitLevels.Count},
            {"Requested covariance", request.Fitting.Residual.RequestedToken},
            {"Effective covariance", fit?.ResidualCovarianceStructureName},
            {"Requested fit method", request.Decision.RequestedMethod.ToString()},
            {"Effective fit method", request.Decision.EffectiveMethod.ToString()},
            {"Requested inference", method},
            {"Reported inference", usedInference},
            {"Confidence level", 1 - options.Alpha},
            {"Requested optimizer", request.Fitting.OptimizerMode.ToString()},
            {"Effective optimizer", fit?.PerformanceDiagnostics?.ActualCovarianceOptimizerName},
            {"Requested covariance gradient", request.Fitting.GradientMode.ToString()},
            {"Iterations", If(fit Is Nothing, Nothing, CObj(fit.Iterations))},
            {"Convergence message", fit?.Message},
            {"Effective covariance gradient", fit?.PerformanceDiagnostics?.ActualCovarianceGradientProviderName}
        }))
        Dim support(input.VisitLevels.Count - 1, 2) As Object
        Dim counts = input.Roles.Visits.GroupBy(Function(visit) visit).ToDictionary(Function(group) group.Key, Function(group) group.Count())
        For i = 0 To input.VisitLevels.Count - 1
            Dim visit = input.VisitLevels(i)
            support(i, 0) = i + 1
            support(i, 1) = visit
            support(i, 2) = counts(visit)
        Next
        artifacts.Add(Table("visits", "Retained MMRM visit axis", {"Visit index", "Visit", "Observations"}, support))
        Dim patternGroups = request.Data.CoreData.Blocks.GroupBy(
            Function(block) String.Join(", ", block.Visit.Select(Function(visit) visit.ToString("R", CultureInfo.InvariantCulture))),
            StringComparer.Ordinal).ToArray()
        Dim patterns(patternGroups.Length - 1, 3) As Object
        For i = 0 To patternGroups.Length - 1
            Dim group = patternGroups(i)
            Dim visits = group.First().Nobs
            patterns(i, 0) = group.Key
            patterns(i, 1) = group.Count()
            patterns(i, 2) = visits
            patterns(i, 3) = input.VisitLevels.Count - visits
        Next
        artifacts.Add(Table("visit-patterns", "Retained subject visit patterns",
            {"Observed visits", "Subjects", "Observed visits per subject", "Absent visits per subject"}, patterns))
    End Sub

    Private Shared Sub AddCovariance(artifacts As List(Of OutputArtifact), request As MixedModelWorkflowRequest,
                                    fit As MixedModelResult, options As MixedModelReportOptions, inferenceAvailable As Boolean)
        If Not options.ResidualCovariance Then Return
        Dim names = request.FixedNames
        AddCovarianceTable(artifacts, "fixed-covariance", "Model-based fixed coefficient covariance", names, fit.VarBeta)
        If Not inferenceAvailable Then Return
        If fit.FixedInferenceMethod = MixedModelFixedInferenceMethod.KenwardRoger Then
            AddCovarianceTable(artifacts, "kr-fixed-covariance", "Kenward–Roger adjusted fixed coefficient covariance",
                names, fit.KenwardRogerAdjustedVarBeta)
            AddCovarianceTable(artifacts, "parameter-covariance", "Covariance parameter uncertainty (" &
                fit.KenwardRogerParameterScale.ToString() & ")", fit.KenwardRogerCovarianceParameterNames, fit.KenwardRogerWorkspace?.ThetaCovariance)
        ElseIf fit.FixedInferenceMethod = MixedModelFixedInferenceMethod.Satterthwaite Then
            AddCovarianceTable(artifacts, "parameter-covariance", "Covariance parameter uncertainty (optimizer scale)",
                fit.ThetaRNames, fit.SatterthwaiteThetaCovariance)
        End If
    End Sub

    Private Shared Sub AddCovarianceTable(artifacts As List(Of OutputArtifact), id As String, title As String,
                                         names As String(), covariance As Double(,))
        If names Is Nothing OrElse Not ValidCovariance(covariance) OrElse covariance.GetLength(0) <> names.Length Then Return
        Dim body(names.Length - 1, names.Length) As Object
        For i = 0 To names.Length - 1
            body(i, 0) = names(i)
            For j = 0 To names.Length - 1
                body(i, j + 1) = covariance(i, j)
            Next
        Next
        artifacts.Add(Table(id, title, {"Parameter"}.Concat(names).ToArray(), body))
    End Sub

    Private Shared Sub AddExclusions(artifacts As List(Of OutputArtifact), input As PreparedMmrmInput)
        If input.ExcludedRowIds.Count = 0 Then Return
        Dim omissions = input.Roles.Omissions
        Dim body(omissions.Count - 1, 1) As Object
        For i = 0 To omissions.Count - 1
            body(i, 0) = omissions(i).Row.WorksheetRow
            body(i, 1) = omissions(i).Reason
        Next
        artifacts.Add(Table("exclusions", "Excluded MMRM observations", {"Worksheet row", "Reason"}, body))
    End Sub

    Private Shared Function FitUsable(fit As MixedModelResult, columns As Integer) As Boolean
        Return fit.Beta IsNot Nothing AndAlso fit.Beta.Length = columns AndAlso fit.Beta.All(AddressOf MixedModelWorkflowPolicy.Finite) AndAlso
            MixedModelWorkflowPolicy.Finite(fit.LogLik) AndAlso MixedModelWorkflowPolicy.Finite(fit.Objective) AndAlso
            ValidCovariance(fit.VarBeta) AndAlso ValidCovariance(fit.ResidualCovarianceUserScale)
    End Function

    Private Shared Function InferenceUsable(fit As MixedModelResult, selected As MixedModelFixedInferenceMethod) As Boolean
        If fit.FixedInferenceMethod <> selected OrElse Not ValidVector(fit.BetaSE, fit.P, positive:=True) OrElse
            Not ValidVector(fit.BetaStatistic, fit.P) OrElse Not ValidVector(fit.BetaP, fit.P) OrElse fit.BetaP.Any(Function(value) value < 0 OrElse value > 1) Then Return False
        If selected = MixedModelFixedInferenceMethod.WaldNormal Then Return True
        If Not ValidVector(fit.BetaDF, fit.P, positive:=True) Then Return False
        If selected = MixedModelFixedInferenceMethod.KenwardRoger Then Return ValidCovariance(fit.KenwardRogerAdjustedVarBeta)
        If selected = MixedModelFixedInferenceMethod.Satterthwaite AndAlso fit.strTrace IsNot Nothing AndAlso
            fit.strTrace.IndexOf("Satterthwaite denominator df could not be computed reliably", StringComparison.Ordinal) >= 0 Then Return False
        Return True
    End Function

    Private Shared Function ValidVector(values As Double(), length As Integer, Optional positive As Boolean = False) As Boolean
        Return values IsNot Nothing AndAlso values.Length = length AndAlso
            values.All(Function(value) MixedModelWorkflowPolicy.Finite(value) AndAlso (Not positive OrElse value > 0.0R))
    End Function

    Private Shared Function ValidCovariance(matrix As Double(,)) As Boolean
        If matrix Is Nothing OrElse matrix.GetLength(0) = 0 OrElse matrix.GetLength(0) <> matrix.GetLength(1) Then Return False
        For i = 0 To matrix.GetLength(0) - 1
            If Not MixedModelWorkflowPolicy.Finite(matrix(i, i)) OrElse matrix(i, i) <= 0 Then Return False
            For j = 0 To i - 1
                Dim a = matrix(i, j), b = matrix(j, i)
                Dim scale = Math.Sqrt(matrix(i, i)) * Math.Sqrt(matrix(j, j))
                If Not MixedModelWorkflowPolicy.Finite(a) OrElse Not MixedModelWorkflowPolicy.Finite(b) OrElse
                    Math.Abs(a - b) > 1.0E-10R * scale OrElse Math.Abs(a) > (1.0R + 1.0E-10R) * scale Then Return False
            Next
        Next
        Dim factor As Double(,) = Nothing
        Return MixedModelCovariance.TryCholesky(matrix, factor)
    End Function

    Private Shared Function Table(id As String, caption As String, headers As String(), body As Object(,)) As OutputTableArtifact
        Dim values(body.GetLength(0), headers.Length - 1) As Object
        For column = 0 To headers.Length - 1
            values(0, column) = headers(column)
            For row = 0 To body.GetLength(0) - 1
                values(row + 1, column) = body(row, column)
            Next
        Next
        Dim model As New ResultTableOutputModel(values, 1, 1)
        Sanitize(model)
        Return New OutputTableArtifact("table-mmrm-" & id, model, caption)
    End Function

    Private Shared Function Sanitize(model As ResultTableOutputModel) As Boolean
        Dim allFinite = True
        For row = 0 To model.RowCount - 1
            For col = 0 To model.ColumnCount - 1
                Dim value = model.Values(row, col)
                If TypeOf value Is Double AndAlso Not MixedModelWorkflowPolicy.Finite(CDbl(value)) Then
                    model.Values(row, col) = Nothing
                    allFinite = False
                End If
            Next
        Next
        Return allFinite
    End Function

    Private Shared Function FiniteValue(value As Double) As Object
        Return If(MixedModelWorkflowPolicy.Finite(value), CObj(value), Nothing)
    End Function

    Private Shared Sub AddDiagnostic(artifacts As List(Of OutputArtifact), code As String, message As String,
                                     Optional fieldPath As String = Nothing)
        If String.IsNullOrWhiteSpace(message) Then Return
        Dim normalized = If(code.StartsWith("mmrm.", StringComparison.Ordinal) OrElse code.StartsWith("mixed.", StringComparison.Ordinal), code, "mmrm." & code)
        artifacts.Add(New OutputDiagnosticArtifact("warning-mmrm-" & artifacts.Count.ToString(Globalization.CultureInfo.InvariantCulture),
            OutputDiagnosticSeverity.Warning, normalized, message, fieldPath))
    End Sub
End Class
