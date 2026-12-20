Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

''' <summary>Detached post-fit choices calculated before a worker releases its fitted model.</summary>
Friend NotInheritable Class MixedModelPostFitComparisons
    Friend Const MaximumChoices As Integer = 96
    Private ReadOnly _family As String
    Private ReadOnly _tables As New List(Of OutputTableArtifact)
    Private ReadOnly _choices As New List(Of Object())
    Private _warningCode As String
    Private _warning As String

    Friend Sub New(family As String)
        _family = family
    End Sub

    Friend Shared Function Unavailable(family As String, code As String, reason As String) As MixedModelPostFitComparisons
        Return New MixedModelPostFitComparisons(family) With {._warningCode = code, ._warning = reason}
    End Function

    Friend Sub AddTable(table As OutputTableArtifact, label As String, kind As String, status As String)
        _tables.Add(table)
        _choices.Add({table.Id, label, kind, status})
    End Sub

    Friend Sub AppendTo(artifacts As List(Of OutputArtifact))
        Dim table(_choices.Count, 3) As Object
        table(0, 0) = "Choice table ID"
        table(0, 1) = "Label"
        table(0, 2) = "Kind"
        table(0, 3) = "Status"
        For i = 0 To _choices.Count - 1
            For j = 0 To 3
                table(i + 1, j) = _choices(i)(j)
            Next
        Next
        artifacts.Add(New OutputTableArtifact("table-" & _family & "-post-fit-choices",
            New ResultTableOutputModel(table, 1, 0), "Post-fit choices"))
        artifacts.AddRange(_tables)
        If _warning IsNot Nothing Then
            artifacts.Add(New OutputDiagnosticArtifact(_family & "-post-fit-availability", OutputDiagnosticSeverity.Warning,
                _family & ".post-fit." & _warningCode, _warning, "postFit"))
        End If
    End Sub

    Private NotInheritable Class MeanProfile
        Friend Sub New(visit As Double, group As Double?, label As String, row As Double(), count As Integer)
            Me.Visit = visit
            Me.Group = group
            Me.Label = label
            Me.Row = row
            Me.Count = count
        End Sub

        Friend ReadOnly Visit As Double
        Friend ReadOnly Group As Double?
        Friend ReadOnly Label As String
        Friend ReadOnly Row As Double()
        Friend ReadOnly Count As Integer
    End Class

    Friend Shared Function Mmrm(input As PreparedMmrmInput, fit As MixedModelResult, x As Double(,),
                                intent As MixedModelPostEstimationIntent, spec As MixedModelReferenceGridSpec,
                                referenceRows As List(Of MixedModelReferenceGridRow),
                                cancellation As CancellationToken) As MixedModelPostFitComparisons
        Dim options = intent.Options
        If Not options.EstimatedMeans Then
            Return Unavailable("mmrm", "means-unavailable", "Post-fit comparisons require available estimated means.")
        End If
        Dim reference = options.MeansMode = MixedModelMeansMode.ReferenceGrid
        If reference AndAlso (spec Is Nothing OrElse referenceRows Is Nothing) Then
            Return Unavailable("mmrm", "reference-unavailable", "The fitted reference grid is unavailable for post-fit comparisons.")
        End If

        Dim visits = intent.Reference.Visits
        Dim groups = intent.Reference.Groups
        Dim groupKey = intent.Reference.GroupKey
        Dim groupFactor = input.Model.CategoricalColumns.FirstOrDefault(Function(factor) String.Equals(factor.ColumnName, groupKey, StringComparison.Ordinal))
        Dim groupLabels = groupFactor?.Levels.ToDictionary(Function(level) level.Code, Function(level) level.Value.DisplayText)
        Dim levels = If(groups Is Nothing, New Double?() {Nothing},
            groups.Distinct().OrderBy(Function(value) value).Select(Function(value) CType(value, Double?)).ToArray())
        Dim visitLevels = input.VisitLevels
        Dim nVisits = CLng(visitLevels.Count)
        Dim nGroups = CLng(levels.Length)
        ' Two directions for every same-visit group pair and same-group visit pair.
        Dim maxChoices = nVisits * nGroups * (nVisits + nGroups - 2)
        If maxChoices > MaximumChoices Then
            Return Unavailable("mmrm", "choice-limit", "The fitted visit and group axes exceed the post-fit limit of 96 directed comparisons.")
        End If

        Dim visitName = MixedModelReferenceGridService.NormalizeProfileName(intent.Reference.VisitKey)
        Dim groupName = If(groupKey Is Nothing, Nothing, MixedModelReferenceGridService.NormalizeProfileName(groupKey))
        Dim profiles As New List(Of MeanProfile)
        Dim absent = False
        For Each visit In visitLevels
            For Each group In levels
                cancellation.ThrowIfCancellationRequested()
                Dim targetGroup = group.GetValueOrDefault()
                Dim count = MixedModelPostEstimation.CountProfileRows(visits, groups, visit, targetGroup, Nothing)
                Dim linear As Double() = Nothing
                If count > 0 Then
                    If reference Then
                        Dim matched = referenceRows.SingleOrDefault(Function(candidate) candidate.Profile(visitName) = visit AndAlso
                            (Not group.HasValue OrElse candidate.Profile(groupName) = targetGroup))
                        linear = matched?.L
                    Else
                        linear = MixedModelPostEstimation.AverageDesignRowForProfile(x, visits, groups, visit, targetGroup, Nothing)
                    End If
                End If
                If linear Is Nothing OrElse Not linear.All(AddressOf MixedModelWorkflowPolicy.Finite) Then
                    absent = True
                    Continue For
                End If
                Dim label = intent.Reference.VisitKey & "=" & visit.ToString("R", CultureInfo.InvariantCulture)
                If group.HasValue Then label &= ", " & groupKey & "=" & groupLabels(targetGroup)
                profiles.Add(New MeanProfile(visit, group, label, linear, count))
            Next
        Next

        Dim result As New MixedModelPostFitComparisons("mmrm")
        Dim weighting = If(reference, options.Weighting.ToString(), "Equal weight per retained row within each visit/group")
        Dim covariates = If(reference,
            String.Join("; ", spec.Covariates.Select(Function(value) value.Name & "=" & value.ReferenceValue().ToString("R", CultureInfo.InvariantCulture))),
            "Observed covariates within each visit/group")
        If String.IsNullOrEmpty(covariates) Then covariates = "None"
        Dim references = FactorReferences(input.Model, input.ReferenceCodes)
        Dim names = intent.Reference.FixedNames
        For i = 0 To profiles.Count - 1
            For j = i + 1 To profiles.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim left = profiles(i)
                Dim right = profiles(j)
                If left.Visit <> right.Visit AndAlso Not Nullable.Equals(left.Group, right.Group) Then Continue For
                Dim kind = If(left.Visit = right.Visit, "GroupDifference", "VisitChange")
                result.AddContrast(fit, names, kind, right, left, options, weighting, covariates, references)
                result.AddContrast(fit, names, kind, left, right, options, weighting, covariates, references)
            Next
        Next
        If absent Then
            result._warningCode = "absent-profile"
            result._warning = "A fitted visit/group combination has no supported profile. Comparisons requiring that profile are unavailable."
        ElseIf result._choices.Count = 0 Then
            Return Unavailable("mmrm", "no-comparisons", "There are no two supported group or visit means to compare.")
        End If
        Return result
    End Function

    Private Sub AddContrast(fit As MixedModelResult, names As String(), kind As String, left As MeanProfile, right As MeanProfile,
                            options As MixedModelReportOptions, weighting As String, covariates As String, references As String)
        Dim label = left.Label & " minus " & right.Label
        Dim row = MixedModelPostEstimation.MakeDirectedDifference(left.Row, right.Row, Nothing, "", "reverse")
        AddChoice(fit, names, kind, label, row, options.Alpha, options.MeansMode.ToString(), weighting, covariates, references,
            {{"First profile", left.Label}, {"First visit", left.Visit}, {"First group code", left.Group},
             {"First profile retained rows", left.Count}, {"Comparator profile", right.Label}, {"Comparator visit", right.Visit},
             {"Comparator group code", right.Group}, {"Comparator retained rows", right.Count}})
    End Sub

    Friend Shared Function Lmm(input As PreparedLmmInput, fit As MixedModelResult, names As String(), alpha As Double,
                               cancellation As CancellationToken) As MixedModelPostFitComparisons
        cancellation.ThrowIfCancellationRequested()
        Dim x = input.Model.DesignMatrix
        Dim n = x.GetLength(0)
        Dim row = MixedModelPostEstimation.AverageDesignRowForProfile(x, New Double(n - 1) {}, Nothing, 0, 0, Nothing)
        Dim result As New MixedModelPostFitComparisons("lmm")
        result.AddChoice(fit, names, "PopulationMean", "Population mean over retained fixed-effect profiles", row, alpha,
            "ObservedDesign", "Equal weight per retained row", "Observed covariates in the retained rows",
            FactorReferences(input.Model, input.ReferenceCodes), {{"Retained rows", n}, {"Subject BLUP applied", False}})
        Return result
    End Function

    Private Sub AddChoice(fit As MixedModelResult, names As String(), kind As String, label As String, row As Double(),
                          alpha As Double, grid As String, weighting As String, covariates As String, references As String,
                          profiles As Object(,))
        Dim isMean = kind = "PopulationMean"
        Dim estimate = MixedModelPostEstimation.LinearEstimate(row, fit.Beta)
        Dim ordinaryVariance = MixedModelPostEstimation.LinearCombinationVariance(row, fit.VarBeta)
        Dim se = Double.NaN, df = Double.NaN, statistic = Double.NaN, p = Double.NaN
        Dim lower = Double.NaN, upper = Double.NaN, diagnostic = String.Empty
        Dim workingVariance = ordinaryVariance
        Dim scaling As Object = Nothing, lambda As Object = Nothing
        Dim method = fit.FixedInferenceMethod
        Dim inferred = False
        Select Case method
            Case MixedModelFixedInferenceMethod.KenwardRoger
                workingVariance = Double.NaN
                Dim kr As MixedModelKenwardRogerUnivariateInference = Nothing
                If fit.RequireRequestedLinearInference AndAlso MixedModelKenwardRogerInference.TryUnivariateInference(fit, label, row, kr, alpha, diagnostic) Then
                    workingVariance = kr.AdjustedVariance
                    se = kr.AdjustedStdError
                    df = kr.DF
                    statistic = kr.Statistic
                    p = kr.PValue
                    lower = kr.LowerCI
                    upper = kr.UpperCI
                    scaling = kr.Scaling
                    If Positive(df) Then lambda = kr.Lambda
                    inferred = True
                End If
            Case MixedModelFixedInferenceMethod.BetweenWithin
                diagnostic = "The fitted between-within coefficient degrees of freedom do not define a denominator for this linear combination."
            Case MixedModelFixedInferenceMethod.ResidualDF
                If Positive(MixedModelPostEstimation.ResolveLinearEstimateDF(fit)) Then
                    inferred = MixedModelPostEstimation.TryLinearInference(fit, label, row, alpha, estimate, se, df, statistic, p, lower, upper, diagnostic)
                End If
            Case Else
                inferred = MixedModelPostEstimation.TryLinearInference(fit, label, row, alpha, estimate, se, df, statistic, p, lower, upper, diagnostic)
        End Select
        Dim available = inferred AndAlso Positive(se) AndAlso
            (method = MixedModelFixedInferenceMethod.WaldNormal OrElse Positive(df)) AndAlso
            MixedModelWorkflowPolicy.Finite(statistic) AndAlso p >= 0 AndAlso p <= 1 AndAlso
            MixedModelWorkflowPolicy.Finite(lower) AndAlso MixedModelWorkflowPolicy.Finite(upper)
        Dim status = If(available, "Available", "InferenceUnavailable")
        If Not available AndAlso String.IsNullOrWhiteSpace(diagnostic) Then diagnostic = "The selected linear inference is unavailable for this profile."

        Dim facts As Object(,) = {
            {"Label", label}, {"Kind", kind}, {"Status", status}, {"Grid", grid}, {"Weighting", weighting},
            {"Covariates", covariates}, {"Factor references", references}, {"Inference", method.ToString()}, {"Alpha", alpha},
            {"Multiplicity", If(isMean, "Individual confidence interval", "Unadjusted single contrast")},
            {"Estimate", Number(estimate)}, {"Model-based variance", Number(ordinaryVariance)},
            {"Inference variance", Number(workingVariance)}, {"Standard error", Number(se)},
            {"Denominator df", If(available, Number(df), Nothing)}, {"Statistic", If(available, Number(statistic), Nothing)},
            {"Two-sided p", If(available, Number(p), Nothing)}, {"Lower confidence limit", If(available, Number(lower), Nothing)},
            {"Upper confidence limit", If(available, Number(upper), Nothing)}, {"KR t scaling", scaling},
            {"KR F scaling (diagnostic)", lambda}, {"Inference detail", diagnostic}
        }
        Dim values(facts.GetLength(0) + profiles.GetLength(0) + names.Length, 1) As Object
        values(0, 0) = "Measure"
        values(0, 1) = "Value"
        Dim nextRow = 1
        For Each block In {facts, profiles}
            For i = 0 To block.GetLength(0) - 1
                values(nextRow, 0) = block(i, 0)
                values(nextRow, 1) = block(i, 1)
                nextRow += 1
            Next
        Next
        For i = 0 To names.Length - 1
            values(nextRow, 0) = "L: " & names(i)
            values(nextRow, 1) = Number(row(i))
            nextRow += 1
        Next
        Dim id = "table-" & _family & If(isMean, "-population-mean-", "-comparison-") & _choices.Count.ToString(CultureInfo.InvariantCulture)
        _tables.Add(New OutputTableArtifact(id, New ResultTableOutputModel(values, 1, 1), label))
        _choices.Add({id, label, kind, status})
    End Sub

    Private Shared Function Positive(value As Double) As Boolean
        Return MixedModelWorkflowPolicy.Finite(value) AndAlso value > 0
    End Function

    Private Shared Function Number(value As Double) As Object
        Return If(MixedModelWorkflowPolicy.Finite(value), CObj(value), Nothing)
    End Function

    Private Shared Function FactorReferences(model As SpreadsheetModelInput, codes As IReadOnlyDictionary(Of Integer, Double)) As String
        If codes.Count = 0 Then Return "None"
        Return String.Join("; ", model.CategoricalColumns.Select(Function(factor) factor.ColumnName & "=" &
            factor.Levels.Single(Function(level) level.Code = codes(factor.SelectedColumn)).Value.DisplayText))
    End Function
End Class
