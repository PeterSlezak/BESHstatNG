Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Public NotInheritable Class LmmAnalysisResult
    Public Const UnsafeWriteCode As String = "lmm.unsafe-write"

    Private Sub New(input As PreparedLmmInput, artifacts As List(Of OutputArtifact), reason As String, status As String)
        Me.Input = input
        Document = New OutputDocument(artifacts)
        Tables = artifacts.OfType(Of OutputTableArtifact)().ToList().AsReadOnly()
        WriteBlockReason = reason
        FitStatus = status
    End Sub

    Public ReadOnly Property Input As PreparedLmmInput
    Public ReadOnly Property Document As OutputDocument
    Public ReadOnly Property Tables As IReadOnlyList(Of OutputTableArtifact)
    Public ReadOnly Property WriteBlockReason As String
    Public ReadOnly Property FitStatus As String

    Friend Shared Function Create(input As PreparedLmmInput, request As MixedModelWorkflowRequest, options As MixedModelReportOptions,
                                  fit As MixedModelResult, failure As String, validation As SpreadsheetValidationReport,
                                  cancellation As CancellationToken) As LmmAnalysisResult
        Dim artifacts As New List(Of OutputArtifact)
        Dim reason = failure
        Dim status = "FitFailed"
        Dim validFit = False
        Dim inferenceAvailable = False
        Dim expandedKr = request.Decision.EffectiveInference = MixedModelFixedInferenceMethod.KenwardRoger AndAlso Not input.KenwardRogerQualified

        If fit IsNot Nothing Then
            If fit.Interrupted Then
                status = "Interrupted"
                reason = "The covariance fit was interrupted. Worksheet output is held."
            ElseIf Not fit.Converged Then
                If IsIterationLimit(fit.Message) Then
                    status = "IterationLimit"
                    reason = "The covariance optimizer reached the iteration limit before convergence. Worksheet output is held."
                Else
                    status = "NonConverged"
                    reason = "The covariance fit did not converge. Worksheet output is held."
                End If
            ElseIf Not FitUsable(input, fit) Then
                status = "FitUnavailable"
                reason = "The covariance fit did not return finite likelihood and estimable covariance results. Worksheet output is held."
            Else
                validFit = True
                status = "Converged"
                inferenceAvailable = Not expandedKr AndAlso InferenceUsable(fit, request.Decision.EffectiveInference)
                If Not inferenceAvailable Then
                    status = "InferenceUnavailable"
                    reason = If(expandedKr, LmmApplicationService.ExpandedKenwardRogerHold,
                        "The requested fixed-effect inference is unavailable. Fallback inference and worksheet output are held.")
                End If
            End If
        End If

        AddSourceSummary(artifacts, input, request, options)
        For Each issue In validation.Issues.Where(Function(item) item.Code = "lmm.random-support")
            AddDiagnostic(artifacts, "random-support", issue.Message, issue.FieldPath)
        Next
        If request.Decision.CoerceToReml Then AddDiagnostic(artifacts, "fit-reml",
            "Kenward–Roger inference requires REML. This run used REML for the selected ML request.")
        If validFit Then
            fit.RequireRequestedLinearInference = True
            Dim native = MixedModelReportPolicy.Project(MixedModelWorkflowKind.LMM, fit, options, request.Decision)
            For Each warning In native.Diagnostics.Warnings
                AddDiagnostic(artifacts, warning.Code, warning.Message, warning.FieldPath)
            Next
            For i = 0 To native.Document.Tables.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim table = native.Document.Tables(i).Model
                Dim section = native.Sections(i)
                Dim id = section.Code.Substring("mixed.section.".Length)
                If expandedKr AndAlso id.StartsWith("kr-", StringComparison.Ordinal) Then Continue For
                Select Case id
                    Case "fixed-effects"
                        If Not inferenceAvailable Then Continue For
                        If Not Sanitize(table) Then
                            inferenceAvailable = False
                            status = "InferenceUnavailable"
                            reason = "The requested fixed-effect inference exceeds finite numeric precision. Worksheet output is held."
                            Continue For
                        End If
                    Case "kr-term-tests"
                        If Not inferenceAvailable Then Continue For
                        AddDiagnostic(artifacts, "tests.reference-coded", "Kenward–Roger term tests group expanded coefficients. With interactions, main effects are tested at reference levels or at zero-valued covariates.")
                        If Not Sanitize(table) Then AddDiagnostic(artifacts, "term-inference-unavailable",
                            "Some Kenward–Roger term inference values are unavailable. Affected values are blank.")
                    Case "covariance-parameters"
                        id = "optimizer-parameters"
                    Case "random-effects", "core-or-supplemental"
                        ' Publish named, independently checked views of G, R, V and subject BLUPs below.
                        Continue For
                End Select
                Sanitize(table)
                artifacts.Add(New OutputTableArtifact("table-lmm-" & id, table, section.Label))
            Next

            If Not inferenceAvailable Then AddEstimates(artifacts, request.FixedNames, fit.Beta)
            AddCovariance(artifacts, request, options, fit, inferenceAvailable)
            If Not AddObservations(artifacts, input, request, options, fit, cancellation) AndAlso reason Is Nothing Then
                status = "ObservationAxisUnavailable"
                reason = "Fitted observations and subject predictions could not be verified against their physical worksheet rows. Worksheet output is held."
            End If
        ElseIf fit IsNot Nothing Then
            For Each warning In MixedModelDiagnosticPolicy.Capture(fit, options.Alpha).Warnings
                AddDiagnostic(artifacts, warning.Code, warning.Message, warning.FieldPath)
            Next
        End If

        cancellation.ThrowIfCancellationRequested()
        artifacts.Insert(0, FitSummary(input, request, options, fit, status, inferenceAvailable))
        Dim means = If(reason Is Nothing AndAlso validFit,
            MixedModelPostFitComparisons.Lmm(input, fit, request.FixedNames, options.Alpha, cancellation),
            MixedModelPostFitComparisons.Unavailable("lmm", "fit-unavailable",
                "A verified completed LMM fit is required for post-fit population means."))
        means.AppendTo(artifacts)
        If reason IsNot Nothing Then
            AddDiagnostic(artifacts, "status." & status.ToLowerInvariant(), reason, "fit")
            artifacts.Add(New OutputDiagnosticArtifact("lmm-unsafe-write", OutputDiagnosticSeverity.Fault, UnsafeWriteCode, reason, "fit"))
        End If
        Return New LmmAnalysisResult(input, artifacts, reason, status)
    End Function

    Private Shared Function IsIterationLimit(message As String) As Boolean
        Return message IsNot Nothing AndAlso
            message.IndexOf("maximum iterations reached before convergence", StringComparison.OrdinalIgnoreCase) >= 0 AndAlso
            message.IndexOf("Final evaluation failed", StringComparison.OrdinalIgnoreCase) < 0
    End Function

    Private Shared Function FitUsable(input As PreparedLmmInput, fit As MixedModelResult) As Boolean
        Return fit.Nobs = input.Model.ObservationCount AndAlso fit.NoSubjects = input.SubjectCount AndAlso
            fit.P = input.Model.DesignColumnCount AndAlso fit.Q = input.RandomNames.Count AndAlso ValidVector(fit.Beta, fit.P) AndAlso
            MixedModelWorkflowPolicy.Finite(fit.LogLik) AndAlso MixedModelWorkflowPolicy.Finite(fit.Objective) AndAlso
            PositiveCovariance(fit.VarBeta, fit.P) AndAlso
            ValidRandomCovariance(fit.RandomCovarianceUserScale, fit.Q) AndAlso CovarianceDiagonal(fit.ResidualCovarianceUserScale) > 0
    End Function

    Private Shared Function InferenceUsable(fit As MixedModelResult, expected As MixedModelFixedInferenceMethod) As Boolean
        If fit.FixedInferenceMethod <> expected OrElse Not ValidVector(fit.BetaSE, fit.P, positive:=True) OrElse
            Not ValidVector(fit.BetaStatistic, fit.P) OrElse Not ValidVector(fit.BetaP, fit.P) OrElse
            fit.BetaP.Any(Function(value) value < 0 OrElse value > 1) Then Return False
        If expected = MixedModelFixedInferenceMethod.WaldNormal Then Return True
        If Not ValidVector(fit.BetaDF, fit.P, positive:=True) Then Return False
        Return expected <> MixedModelFixedInferenceMethod.KenwardRoger OrElse PositiveCovariance(fit.KenwardRogerAdjustedVarBeta, fit.P)
    End Function

    Private Shared Function ValidVector(values As Double(), length As Integer, Optional positive As Boolean = False) As Boolean
        Return values IsNot Nothing AndAlso values.Length = length AndAlso
            values.All(Function(value) MixedModelWorkflowPolicy.Finite(value) AndAlso (Not positive OrElse value > 0))
    End Function

    Private Shared Function PositiveCovariance(matrix As Double(,), length As Integer) As Boolean
        If matrix Is Nothing OrElse matrix.GetLength(0) <> length OrElse matrix.GetLength(1) <> length Then Return False
        For Each value As Double In matrix
            If Not MixedModelWorkflowPolicy.Finite(value) Then Return False
        Next
        Dim factor As Double(,) = Nothing
        Return MixedModelCovariance.TryCholesky(matrix, factor)
    End Function

    Private Shared Function CovarianceDiagonal(matrix As Double(,)) As Double
        If matrix Is Nothing OrElse matrix.GetLength(0) < 1 OrElse matrix.GetLength(1) < 1 OrElse
            Not MixedModelWorkflowPolicy.Finite(matrix(0, 0)) Then Return Double.NaN
        Return matrix(0, 0)
    End Function

    Private Shared Function ValidRandomCovariance(matrix As Double(,), q As Integer) As Boolean
        If matrix Is Nothing OrElse matrix.GetLength(0) <> q OrElse matrix.GetLength(1) <> q Then Return False
        Dim scale = 0.0R
        For i = 0 To q - 1
            If Not MixedModelWorkflowPolicy.Finite(matrix(i, i)) OrElse matrix(i, i) < 0 Then Return False
            scale = Math.Max(scale, matrix(i, i))
            For j = 0 To i - 1
                If Not MixedModelWorkflowPolicy.Finite(matrix(i, j)) OrElse matrix(i, j) <> matrix(j, i) Then Return False
            Next
        Next
        If q = 1 OrElse PositiveCovariance(matrix, q) Then Return True
        If scale = 0 Then Return matrix.Cast(Of Double)().All(Function(value) value = 0)
        ' Test positive semidefiniteness within floating-point tolerance.
        ' This matrix is used only for validation; the reported fit is untouched.
        Dim normalized(q - 1, q - 1) As Double
        For i = 0 To q - 1
            For j = 0 To q - 1
                normalized(i, j) = matrix(i, j) / scale
            Next
            normalized(i, i) += 1.0E-12R
        Next
        Return PositiveCovariance(normalized, q)
    End Function

    Private Shared Function FitSummary(input As PreparedLmmInput, request As MixedModelWorkflowRequest, options As MixedModelReportOptions,
                                       fit As MixedModelResult, status As String, inferenceAvailable As Boolean) As OutputTableArtifact
        Dim body As Object(,) = {
            {"Fit status", status},
            {"Included rows", input.Model.ObservationCount},
            {"Excluded rows", input.ExcludedRowIds.Count},
            {"Subjects", input.SubjectCount},
            {"Response", input.Model.ResponseName},
            {"Response worksheet column", input.ResponseWorksheetColumn},
            {"Subject", input.Roles.SubjectName},
            {"Subject worksheet column", input.SubjectWorksheetColumn},
            {"Visit", If(input.Roles.VisitName, "(None)")},
            {"Visit worksheet column", input.VisitWorksheetColumn},
            {"Fixed formula (RHS)", request.FixedText},
            {"Fixed intercept", If(input.Model.IncludesIntercept, "Enabled", "Disabled")},
            {"Fixed coefficients", String.Join(", ", request.FixedNames)},
            {"Random term", request.RandomText},
            {"Random coefficients", String.Join(", ", request.RandomNames)},
            {"Requested G covariance", request.Fitting.Random.RequestedToken},
            {"Effective G covariance", fit?.RandomCovarianceStructureName},
            {"Requested R covariance", request.Fitting.Residual.RequestedToken},
            {"Effective R covariance", fit?.ResidualCovarianceStructureName},
            {"Requested fit method", request.Options.FitMethod},
            {"Effective fit method", request.Decision.EffectiveMethod.ToString()},
            {"Requested inference", request.Options.Inference},
            {"Engine inference", If(fit Is Nothing OrElse fit.BetaStatistic Is Nothing OrElse fit.BetaStatistic.Length = 0, "Unavailable", fit.FixedInferenceMethod.ToString())},
            {"Reported inference", If(inferenceAvailable, request.Decision.EffectiveInference.ToString(), "Unavailable")},
            {"Coefficient covariance for reported inference", If(inferenceAvailable,
                If(request.Decision.EffectiveInference = MixedModelFixedInferenceMethod.KenwardRoger, "Kenward–Roger adjusted", "Model-based"), "Unavailable")},
            {"Alpha", options.Alpha},
            {"Confidence level", 1 - options.Alpha},
            {"Maximum iterations", request.Options.MaximumIterations},
            {"Convergence tolerance", request.Options.Epsilon},
            {"Requested optimizer", request.Options.Optimizer},
            {"Effective optimizer", fit?.PerformanceDiagnostics?.ActualCovarianceOptimizerName},
            {"Requested covariance gradient", request.Options.Gradient},
            {"Effective covariance gradient", fit?.PerformanceDiagnostics?.ActualCovarianceGradientProviderName},
            {"Analytic gradient fallback", fit?.PerformanceDiagnostics?.AnalyticGradientFallbackUsed},
            {"Fixed coefficient count", request.FixedNames.Length},
            {"Random coefficient count", request.RandomNames.Length},
            {"G parameter count", request.Fitting.Random.ParameterCount(request.Data.CoreData)},
            {"R parameter count", request.Fitting.Residual.ParameterCount(request.Data.CoreData)},
            {"Covariance parameter count", If(fit?.Theta Is Nothing, Nothing, CObj(fit.Theta.Length))},
            {"Information criterion k", If(fit?.Theta Is Nothing, Nothing, CObj(fit.Theta.Length +
                If(request.Decision.EffectiveMethod = MixedModelFitMethod.ML, fit.P, 0)))},
            {"Information criterion n", input.Model.ObservationCount},
            {"Log likelihood", fit?.LogLik},
            {"Objective", fit?.Objective},
            {"AIC", fit?.AIC},
            {"BIC", fit?.BIC},
            {"Iterations", If(fit Is Nothing, Nothing, CObj(fit.Iterations))},
            {"Convergence message", fit?.Message},
            {"Kenward–Roger status", fit?.KenwardRogerStatusMessage}
        }
        Return Table("fit", "LMM fit", {"Measure", "Value"}, body)
    End Function

    Private Shared Sub AddSourceSummary(artifacts As List(Of OutputArtifact), input As PreparedLmmInput,
                                        request As MixedModelWorkflowRequest, options As MixedModelReportOptions)
        Dim labels = SubjectLabels(input)
        Dim blocks = request.Data.CoreData.Blocks
        Dim subjects(blocks.Count - 1, 1) As Object
        For i = 0 To blocks.Count - 1
            Dim block = blocks(i)
            subjects(i, 0) = labels(block.SubjectKey)
            subjects(i, 1) = block.Nobs
        Next
        artifacts.Add(Table("subjects", "Retained LMM subjects", {"Subject", "Observations"}, subjects))

        Dim omissions = input.Roles.Omissions
        If omissions.Count > 0 Then
            Dim body(omissions.Count - 1, 1) As Object
            For i = 0 To omissions.Count - 1
                body(i, 0) = omissions(i).Row.WorksheetRow
                body(i, 1) = omissions(i).Reason
            Next
            artifacts.Add(Table("exclusions", "Excluded LMM observations", {"Worksheet row", "Reason"}, body))
        End If

        If options.ClassInformation Then
            AddClassInformation(artifacts, input.Model, input.ReferenceCodes, "class-information", "Fixed categorical levels")
            AddClassInformation(artifacts, input.RandomModel, input.RandomReferenceCodes, "random-class-information", "Random categorical levels")
        End If
    End Sub

    Private Shared Sub AddClassInformation(artifacts As List(Of OutputArtifact), model As SpreadsheetModelInput,
                                           references As IReadOnlyDictionary(Of Integer, Double), id As String, caption As String)
        If model IsNot Nothing AndAlso model.CategoricalColumns.Count > 0 Then
            Dim body As New List(Of Object())
            For Each factor In model.CategoricalColumns
                For Each level In factor.Levels
                    body.Add({CObj(factor.ColumnName), level.Value.DisplayText, level.Code,
                        If(references(factor.SelectedColumn) = level.Code, "Reference", String.Empty)})
                Next
            Next
            Dim values(body.Count - 1, 3) As Object
            For i = 0 To body.Count - 1
                For j = 0 To 3
                    values(i, j) = body(i)(j)
                Next
            Next
            artifacts.Add(Table(id, caption, {"Factor", "Level", "Code", "Coding role"}, values))
        End If
    End Sub

    Private Shared Sub AddEstimates(artifacts As List(Of OutputArtifact), names As String(), beta As Double())
        Dim body(beta.Length - 1, 1) As Object
        For i = 0 To beta.Length - 1
            body(i, 0) = names(i)
            body(i, 1) = beta(i)
        Next
        artifacts.Add(Table("fixed-estimates", "Fixed coefficient estimates, inference unavailable", {"Coefficient", "Estimate"}, body))
    End Sub

    Private Shared Sub AddCovariance(artifacts As List(Of OutputArtifact), request As MixedModelWorkflowRequest,
                                     options As MixedModelReportOptions, fit As MixedModelResult, inferenceAvailable As Boolean)
        Dim g = CovarianceDiagonal(fit.RandomCovarianceUserScale)
        Dim r = CovarianceDiagonal(fit.ResidualCovarianceUserScale)
        Dim names = request.RandomNames
        Dim gMatrix = fit.RandomCovarianceUserScale
        If fit.Q = 1 AndAlso request.Options.RandomIntercept Then
            artifacts.Add(Table("covariance-parameters", "LMM covariance parameters on the response scale", {"Side", "Parameter", "Variance"}, {
                {"G", "Between-subject random-intercept variance", CObj(g)},
                {"R", "Within-subject residual variance", CObj(r)}
            }))
            If g = 0 Then AddDiagnostic(artifacts, "variance-boundary", "The fitted random-intercept variance is at the zero boundary.")
        End If
        If fit.Q > 1 OrElse Not request.Options.RandomIntercept Then AddExpandedCovariance(artifacts, request, fit, r)
        If options.RandomCovariance Then
            Dim label = If(fit.Q = 1 AndAlso request.Options.RandomIntercept, "G random-intercept covariance", "G covariance of random coefficients")
            AddCovarianceMatrix(artifacts, "random-covariance", label, names, gMatrix)
        End If
        If options.ResidualCovariance Then
            artifacts.Add(Table("residual-covariance", "R residual covariance within each subject", {"Matrix entry", "Covariance"},
                {{"Diagonal", CObj(r)}, {"Off-diagonal", CObj(0.0R)}}))
        End If
        If fit.Q = 1 AndAlso request.Options.RandomIntercept Then
            artifacts.Add(Table("marginal-covariance", "V marginal covariance within each subject", {"Matrix entry", "Covariance"},
                {{"Diagonal", CObj(g + r)}, {"Off-diagonal", CObj(g)}}))
        End If
        AddCovarianceMatrix(artifacts, "fixed-covariance", "Model-based fixed coefficient covariance", request.FixedNames, fit.VarBeta)
        If inferenceAvailable AndAlso fit.FixedInferenceMethod = MixedModelFixedInferenceMethod.KenwardRoger Then
            AddCovarianceMatrix(artifacts, "kr-fixed-covariance", "Kenward–Roger adjusted fixed coefficient covariance",
                request.FixedNames, fit.KenwardRogerAdjustedVarBeta)
            If fit.KenwardRogerCovarianceParameterNames IsNot Nothing AndAlso
                PositiveCovariance(fit.KenwardRogerWorkspace?.ThetaCovariance, fit.KenwardRogerCovarianceParameterNames.Length) Then
                AddCovarianceMatrix(artifacts, "kr-parameter-covariance", "KR parameter covariance (" & fit.KenwardRogerParameterScale.ToString() & ")",
                    fit.KenwardRogerCovarianceParameterNames, fit.KenwardRogerWorkspace.ThetaCovariance)
            End If
        End If
    End Sub

    Private Shared Sub AddExpandedCovariance(artifacts As List(Of OutputArtifact), request As MixedModelWorkflowRequest,
                                             fit As MixedModelResult, residualVariance As Double)
        Dim names = request.RandomNames
        Dim g = fit.RandomCovarianceUserScale
        Dim body(fit.Q * (fit.Q + 1) \ 2, 4) As Object
        Dim row = 0
        For i = 0 To fit.Q - 1
            body(row, 0) = "G"
            body(row, 1) = names(i)
            body(row, 2) = g(i, i)
            body(row, 3) = Math.Sqrt(g(i, i))
            row += 1
            For j = 0 To i - 1
                body(row, 0) = "G"
                body(row, 1) = names(i) & " / " & names(j)
                body(row, 2) = g(i, j)
                If g(i, i) > 0 AndAlso g(j, j) > 0 Then body(row, 4) = g(i, j) / Math.Sqrt(g(i, i)) / Math.Sqrt(g(j, j))
                row += 1
            Next
        Next
        body(row, 0) = "R"
        body(row, 1) = "Within-subject residual"
        body(row, 2) = residualVariance
        body(row, 3) = Math.Sqrt(residualVariance)
        artifacts.Add(Table("covariance-parameters", "LMM covariance parameters on the response scale",
            {"Side", "Parameter", "Variance or covariance", "SD", "Correlation"}, body))
        If Not PositiveCovariance(g, fit.Q) OrElse Enumerable.Range(0, fit.Q).Any(Function(i) g(i, i) = 0) OrElse
            Enumerable.Range(0, row).Any(Function(i) TypeOf body(i, 4) Is Double AndAlso Math.Abs(CDbl(body(i, 4))) >= 0.99999R) Then
            AddDiagnostic(artifacts, "variance-boundary", "The fitted G is singular or near a variance or correlation boundary.")
        End If

        Dim block = request.Data.CoreData.Blocks.FirstOrDefault(Function(subject) subject.Nobs >= 2 AndAlso subject.Nobs <= 32)
        If block Is Nothing Then Return
        Dim v = MixedModelCovariance.BuildVi(block, request.Data.CoreData, request.Fitting.Random.CreateRandomStructure(),
            request.Fitting.Residual.CreateResidualStructure(), fit.ThetaG, fit.ThetaR)
        Dim rows = block.RowIndices.Select(Function(id) id.ToString(CultureInfo.InvariantCulture)).ToArray()
        AddCovarianceMatrix(artifacts, "marginal-covariance", "V covariance for subject " & block.SubjectKey & " by worksheet row", rows, v)
    End Sub

    Private Shared Sub AddCovarianceMatrix(artifacts As List(Of OutputArtifact), id As String, caption As String,
                                           names As String(), matrix As Double(,))
        Dim body(names.Length - 1, names.Length) As Object
        For i = 0 To names.Length - 1
            body(i, 0) = names(i)
            For j = 0 To names.Length - 1
                body(i, j + 1) = matrix(i, j)
            Next
        Next
        artifacts.Add(Table(id, caption, {"Parameter"}.Concat(names).ToArray(), body))
    End Sub

    Private Shared Function AddObservations(artifacts As List(Of OutputArtifact), input As PreparedLmmInput,
                                             request As MixedModelWorkflowRequest, options As MixedModelReportOptions,
                                             fit As MixedModelResult, cancellation As CancellationToken) As Boolean
        Dim observations = MixedModelObservationPolicy.Prepare(request, fit, options.Residuals)
        For Each diagnostic In observations.Diagnostics
            AddDiagnostic(artifacts, diagnostic.Code, diagnostic.Message, diagnostic.FieldPath)
        Next
        Dim n = input.Model.ObservationCount
        If Not observations.Available OrElse Not ValidVector(fit.FittedMarginal, n) OrElse
            (options.Residuals AndAlso Not ValidVector(fit.ResidualRaw, n)) OrElse fit.RandomEffects Is Nothing Then Return False

        Dim groups = request.Data.CoreData.Blocks
        If groups.Count <> fit.RandomEffects.Count Then Return False
        Dim labels = SubjectLabels(input)
        Dim q = request.RandomNames.Length
        Dim blups(groups.Count - 1, q) As Object
        Dim rowBlups As New Dictionary(Of Integer, Double)
        For i = 0 To groups.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim group = groups(i)
            Dim b As Double() = Nothing
            If Not fit.RandomEffects.TryGetValue(group.SubjectKey, b) OrElse Not ValidVector(b, q) Then Return False
            blups(i, 0) = labels(group.SubjectKey)
            For j = 0 To q - 1
                blups(i, j + 1) = b(j)
            Next
            Dim z = group.Z
            Dim rowIds = group.RowIndices
            For row = 0 To rowIds.Length - 1
                Dim contribution = 0.0R
                For j = 0 To q - 1
                    contribution += z(row, j) * b(j)
                Next
                rowBlups.Add(rowIds(row), contribution)
            Next
        Next

        Dim source = observations.Values
        Dim headers = observations.Headers
        Dim fittedColumn = headers.Length - If(options.Residuals, 2, 1)
        If options.Residuals Then headers(headers.Length - 1) = "Residual marginal"
        Dim extraHeaders = If(options.Residuals, {"Fitted conditional", "Residual conditional"}, {"Fitted conditional"})
        Dim body(n - 1, headers.Length + extraHeaders.Length - 1) As Object
        For i = 0 To n - 1
            cancellation.ThrowIfCancellationRequested()
            For j = 0 To headers.Length - 1
                body(i, j) = source(i, j)
            Next
            Dim b = rowBlups(DirectCast(source(i, 0), Integer))
            Dim conditional = DirectCast(source(i, fittedColumn), Double) + b
            If Not MixedModelWorkflowPolicy.Finite(conditional) Then Return False
            body(i, headers.Length) = conditional
            If options.Residuals Then
                Dim residual = DirectCast(source(i, 1), Double) - conditional
                If Not MixedModelWorkflowPolicy.Finite(residual) Then Return False
                body(i, headers.Length + 1) = residual
            End If
        Next
        If options.RandomEffects Then
            Dim names = If(q = 1 AndAlso request.Options.RandomIntercept, {"Random intercept"}, request.RandomNames)
            Dim label = If(q = 1 AndAlso request.Options.RandomIntercept, "Subject random-intercept predictions (BLUPs)", "Subject random coefficients (BLUPs)")
            artifacts.Add(Table("random-effects", label, {"Subject"}.Concat(names).ToArray(), blups))
        End If
        artifacts.Add(Table("observations", "Included LMM observations", headers.Concat(extraHeaders).ToArray(), body))
        Return True
    End Function

    Private Shared Function SubjectLabels(input As PreparedLmmInput) As Dictionary(Of String, Object)
        Return input.Subjects.ToDictionary(Function(label) Convert.ToString(label, CultureInfo.InvariantCulture), StringComparer.Ordinal)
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
        Return New OutputTableArtifact("table-lmm-" & id, model, caption)
    End Function

    Private Shared Function Sanitize(model As ResultTableOutputModel) As Boolean
        Dim finite = True
        For row = 0 To model.RowCount - 1
            For col = 0 To model.ColumnCount - 1
                Dim value = model.Values(row, col)
                If TypeOf value Is Double AndAlso Not MixedModelWorkflowPolicy.Finite(DirectCast(value, Double)) Then
                    model.Values(row, col) = Nothing
                    finite = False
                End If
            Next
        Next
        Return finite
    End Function

    Private Shared Sub AddDiagnostic(artifacts As List(Of OutputArtifact), code As String, message As String,
                                     Optional fieldPath As String = Nothing)
        If String.IsNullOrWhiteSpace(message) Then Return
        If Not code.StartsWith("mixed.", StringComparison.Ordinal) Then code = "lmm." & code
        artifacts.Add(New OutputDiagnosticArtifact("warning-lmm-" & artifacts.Count.ToString(CultureInfo.InvariantCulture),
            OutputDiagnosticSeverity.Warning, code, message, fieldPath))
    End Sub
End Class
