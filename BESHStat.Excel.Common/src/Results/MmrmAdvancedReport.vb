Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

''' <summary>Projects typed, bounded post-estimation families while the fit workspace is available.</summary>
Friend NotInheritable Class MmrmAdvancedReport
    Private Const Prefix As String = "table-mmrm-advanced-"
    Private Const SettingsId As String = "table-mmrm-post-hoc-settings"
    Private Const CatalogId As String = "table-mmrm-post-fit-choices"
    Private Const FitIdentityId As String = "table-fitted-model-identity"
    Private Const FitIdentityCells As Integer = 16
    Private Const IncompleteUnCode As String = "mmrm.post-fit.incomplete-un-df"
    Private Const IncompleteArCode As String = "mmrm.post-fit.incomplete-ar1-satterthwaite-df"
    Private Const RawColumn As Integer = 13
    Private Const AdjustedColumn As Integer = 14
    Private Const MemberCountColumn As Integer = 20
    Private Shared ReadOnly Headers As String() = {
        "Subtraction order", "Visit", "Baseline visit", "First group", "Comparator group", "Status", "Profile support",
        "Estimate", "Model-based variance", "Inference variance", "Standard error", "Statistic", "Denominator df",
        "Raw p-value", "Adjusted p-value", "Lower confidence limit", "Upper confidence limit", "Inference detail",
        "Family scope", "Requested rows", "Adjustment members", "Adjustment", "Intervals", "Grid", "Reference population",
        "Weights", "Nuisance levels", "Covariates", "Residual covariance", "Covariance visits", "Inference", "Alpha"}

    Private Sub New()
    End Sub

    Private NotInheritable Class Member
        Friend Sub New(visit As Double, first As SpreadsheetModelCategoryLevel, second As SpreadsheetModelCategoryLevel)
            Me.Visit = visit
            Me.First = first
            Me.Second = second
        End Sub
        Friend ReadOnly Visit As Double
        Friend ReadOnly First As SpreadsheetModelCategoryLevel
        Friend ReadOnly Second As SpreadsheetModelCategoryLevel
    End Class

    Private NotInheritable Class Family
        Friend Sub New(suffix As String, kind As String, label As String, grouped As Boolean, change As Boolean, mean As Boolean)
            Id = Prefix & suffix
            Me.Kind = kind
            Me.Label = label
            Me.Grouped = grouped
            Me.Change = change
            Me.Mean = mean
        End Sub
        Friend ReadOnly Id As String
        Friend ReadOnly Kind As String
        Friend ReadOnly Label As String
        Friend ReadOnly Grouped As Boolean
        Friend ReadOnly Change As Boolean
        Friend ReadOnly Mean As Boolean
        Friend ReadOnly Members As New List(Of Member)
        Friend ReadOnly Property Scope As String
            Get
                Return Label & If(Change, " across retained nonbaseline visits", " across all retained visits")
            End Get
        End Property
    End Class

    Private NotInheritable Class Profiles
        Friend ReadOnly Rows As New Dictionary(Of (Double, Double), Double())
        Friend ReadOnly Counts As New Dictionary(Of (Double, Double), Integer)
        Friend Weighting As String
        Friend Nuisance As String
        Friend Covariates As String
        Friend Population As String
    End Class

    Friend Shared Function Group(input As PreparedMmrmInput, options As MixedModelReportOptions, postHoc As MmrmPostHocOptions) As MixedModelReferenceColumn
        Return GroupColumn(input, New MmrmPostHocPlan(input, options, postHoc).Factor)
    End Function

    Private Shared Function GroupColumn(input As PreparedMmrmInput, factor As SpreadsheetModelCategoricalColumn) As MixedModelReferenceColumn
        If factor Is Nothing Then Return Nothing
        Dim index = Array.IndexOf(input.Roles.PredictorColumns, factor.SelectedColumn - 1)
        Return New MixedModelReferenceColumn(factor.ColumnName, MixedModelReferenceColumnRole.MarginalFactor,
            MmrmSupplementalTables.ColumnValues(input.Model.RawPredictorMatrix, index))
    End Function

    Private Shared Iterator Function Families(plan As MmrmPostHocPlan, options As MixedModelReportOptions,
                                             postHoc As MmrmPostHocOptions) As IEnumerable(Of Family)
        If postHoc.OverallMeans Then
            Yield ProfileFamily(plan, "mean-visit", "MeansByVisit", "Estimated means by visit", False, False, True)
        End If
        If postHoc.GroupedMeans Then
            Yield ProfileFamily(plan, "mean-group", "MeansByGroup", "Estimated means by group within visit", True, False, True)
        End If
        If options.ChangeFromBaseline Then
            Yield ProfileFamily(plan, "change-visit", "ChangesByVisit", "Changes from baseline by visit", False, True, False)
            If plan.Factor IsNot Nothing Then
                Yield ProfileFamily(plan, "change-group", "ChangesByGroup", "Changes from baseline by group", True, True, False)
            End If
        End If
        If options.Contrast <> MixedModelContrastSelection.None AndAlso postHoc.GroupDifferences Then
            Yield PairFamily(plan, "group-difference", "GroupDifferences", "Group differences by visit", False)
        End If
        If options.DifferenceInChange Then
            Yield PairFamily(plan, "difference-in-change", "DifferencesInChange", "Differences in change from baseline", True)
        End If
    End Function

    Private Shared Function ProfileFamily(plan As MmrmPostHocPlan, suffix As String, kind As String, label As String,
                                          grouped As Boolean, change As Boolean, mean As Boolean) As Family
        Dim family As New Family(suffix, kind, label, grouped, change, mean)
        Dim levels = If(grouped, plan.Levels, New SpreadsheetModelCategoryLevel() {Nothing})
        For Each visit In plan.Visits
            If change AndAlso visit = plan.Baseline Then Continue For
            For Each level In levels
                family.Members.Add(New Member(visit, level, Nothing))
            Next
        Next
        Return family
    End Function

    Private Shared Function PairFamily(plan As MmrmPostHocPlan, suffix As String, kind As String, label As String, change As Boolean) As Family
        Dim family As New Family(suffix, kind, label, True, change, False)
        Dim pairs = plan.GroupPairs().ToArray()
        For Each visit In plan.Visits
            If change AndAlso visit = plan.Baseline Then Continue For
            For Each pair In pairs
                family.Members.Add(New Member(visit, pair.First, pair.Second))
            Next
        Next
        Return family
    End Function

    Private Shared Function ScopeFailure(input As PreparedMmrmInput, plan As MmrmPostHocPlan, postHoc As MmrmPostHocOptions) As String
        If plan.ExceedsLimits(postHoc, input.Model.DesignColumnCount, Headers.Length) Then
            Return "The requested families exceed the limit of 96 directed contrasts or the worksheet output budget. Use a selected comparison, remove a family, or fit fewer visits. The fitted model remains available."
        End If
        Return Nothing
    End Function

    Private Shared Function TransportCellLimit(tables As IEnumerable(Of OutputTableArtifact), families As Family(),
                                               designColumns As Integer) As Boolean
        If families.Length = 0 Then Return False
        Dim baseCells = tables.Where(Function(table) table.Id <> CatalogId AndAlso table.Id <> FitIdentityId AndAlso
            Not table.Id.StartsWith(Prefix, StringComparison.Ordinal)).Sum(Function(table) CLng(table.RowCount) * table.ColumnCount)
        Dim catalogCells = 4L * (families.Length + 1)
        Dim familyCells = families.Sum(Function(family) (CLng(family.Members.Count) + 1) * (Headers.Length + designColumns))
        Return baseCells + FitIdentityCells + catalogCells + familyCells > PortableOutputCodec.MaximumValues
    End Function

    Private Shared Function IncompleteMlInferenceHold(request As MixedModelWorkflowRequest, visitCount As Integer) As OutputDiagnosticArtifact
        If request.Decision.EffectiveMethod <> MixedModelFitMethod.ML OrElse
            request.Decision.EffectiveInference <> MixedModelFixedInferenceMethod.Satterthwaite OrElse
            Not request.Data.CoreData.Blocks.Any(Function(block) block.Nobs < visitCount) Then Return Nothing

        Dim code As String, label As String
        Select Case request.Fitting.Residual.EffectiveCoreType
            Case NameOf(UnstructuredR)
                code = IncompleteUnCode
                label = "Unstructured"
            Case NameOf(AR1R)
                code = IncompleteArCode
                label = "homogeneous AR(1)"
            Case Else
                Return Nothing
        End Select
        Return New OutputDiagnosticArtifact(code.Replace("."c, "-"c), OutputDiagnosticSeverity.Warning, code,
            "Advanced Satterthwaite inference with " & label & " covariance and incomplete visits is unavailable under ML. Select REML and run again to request tests and intervals.",
            "postFit")
    End Function

    Friend Shared Function Create(input As PreparedMmrmInput, request As MixedModelWorkflowRequest, options As MixedModelReportOptions,
                                  postHoc As MmrmPostHocOptions, fit As MixedModelResult, artifacts As List(Of OutputArtifact),
                                  cancellation As CancellationToken) As MixedModelPostFitComparisons
        Dim plan As New MmrmPostHocPlan(input, options, postHoc)
        artifacts.Add(New OutputTableArtifact(SettingsId, New ResultTableOutputModel(Settings(plan, request, postHoc), 1, 1),
                                             "MMRM post-estimation settings"))
        Dim report As New MixedModelPostFitComparisons("mmrm")
        If fit Is Nothing Then Return report
        Dim problem = ScopeFailure(input, plan, postHoc)
        If problem IsNot Nothing Then Return MixedModelPostFitComparisons.Unavailable("mmrm", "choice-limit", problem)

        Dim families = MmrmAdvancedReport.Families(plan, options, postHoc).ToArray()
        If TransportCellLimit(artifacts.OfType(Of OutputTableArtifact)(), families, request.FixedNames.Length) Then
            Return MixedModelPostFitComparisons.Unavailable("mmrm", "choice-limit",
                "The full families plus the fit report exceed the Office result capacity. Use a selected comparison, remove a family, or fit fewer visits. The fitted model remains available.")
        End If
        Dim inferenceHold = If(families.Length = 0, Nothing, IncompleteMlInferenceHold(request, plan.Visits.Count))
        If inferenceHold IsNot Nothing Then artifacts.Add(inferenceHold)
        Dim ordinary As Profiles = Nothing, grouped As Profiles = Nothing
        Dim ordinaryProblem As String = Nothing, groupedProblem As String = Nothing
        Dim x = input.Model.DesignMatrix
        If families.Any(Function(family) Not family.Grouped) Then
            ordinary = CollectProfiles(input, request, plan, x, False, cancellation, ordinaryProblem)
        End If
        If families.Any(Function(family) family.Grouped) Then
            grouped = CollectProfiles(input, request, plan, x, True, cancellation, groupedProblem)
        End If
        Dim visits = String.Join(", ", plan.Visits.Select(AddressOf VisitText))
        For Each family In families
            cancellation.ThrowIfCancellationRequested()
            Dim grid = If(family.Grouped, grouped, ordinary)
            Dim body = FamilyRows(family, plan, grid, If(family.Grouped, groupedProblem, ordinaryProblem), fit, visits, request.FixedNames,
                                  inferenceHold?.Message, cancellation)
            Dim status = If(Enumerable.Range(1, family.Members.Count).Any(Function(i) CStr(body(i, 5)) = "Available"),
                "Available", "InferenceUnavailable")
            report.AddTable(New OutputTableArtifact(family.Id, New ResultTableOutputModel(body, 1, 0,
                pvalueColumns:=New Integer() {RawColumn + 1, AdjustedColumn + 1}), family.Label), family.Label, family.Kind, status)
        Next
        Return report
    End Function

    Private Shared Function CollectProfiles(input As PreparedMmrmInput, request As MixedModelWorkflowRequest, plan As MmrmPostHocPlan,
                                           x As Double(,), grouped As Boolean, cancellation As CancellationToken,
                                           ByRef problem As String) As Profiles
        Dim options = plan.Options
        Dim group = If(grouped, GroupColumn(input, plan.Factor), Nothing)
        Dim groupValues = group?.Values
        Dim visits = input.Roles.Visits
        Dim profiles As New Profiles()
        Dim reference = options.MeansMode = MixedModelMeansMode.ReferenceGrid
        Dim gridCount = CLng(plan.Visits.Count) * If(grouped, plan.Levels.Length, 1)
        If gridCount * visits.Length > 16000000L Then
            problem = "The selected profiles exceed the profile work limit. Reduce the number of visits or omit grouped results."
            Return Nothing
        End If
        If MmrmSupplementalTables.DistinctCountWouldChange(visits) OrElse
            (grouped AndAlso MmrmSupplementalTables.DistinctCountWouldChange(groupValues)) Then
            problem = "The shared post-estimation profile tolerance would merge distinct fitted visit or group levels."
            Return Nothing
        End If

        For i = 0 To visits.Length - 1
            Dim key = (visits(i), If(grouped, groupValues(i), 0.0R))
            Dim count As Integer
            profiles.Counts.TryGetValue(key, count)
            profiles.Counts(key) = count + 1
        Next

        If Not reference Then
            profiles.Population = "Retained observations in each visit or visit/group profile"
            profiles.Weighting = "Equal weight per retained row within each profile"
            profiles.Nuisance = "Retained rows within each profile"
            profiles.Covariates = "Values in the retained rows within each profile"
            For Each key In profiles.Counts.Keys
                cancellation.ThrowIfCancellationRequested()
                profiles.Rows(key) = MixedModelPostEstimation.AverageDesignRowForProfile(x, visits, groupValues, key.Item1, key.Item2, Nothing)
            Next
            Return profiles
        End If

        Dim intent As New MixedModelPostEstimationIntent(MixedModelWorkflowKind.MMRM, request.FixedNames, request.VisitKey,
            visits, grouped, group?.Key, groupValues, options, request.Data.InputRowIds, request.Decision)
        Dim spec As MixedModelReferenceGridSpec = Nothing
        Dim rows As List(Of MixedModelReferenceGridRow) = Nothing
        problem = MmrmSupplementalTables.BuildReferenceProfiles(input, x, intent, options, cancellation, spec, rows, True)
        If problem IsNot Nothing Then Return Nothing
        Dim visitName = MixedModelReferenceGridService.NormalizeProfileName(request.VisitKey)
        Dim groupName As String = If(grouped, MixedModelReferenceGridService.NormalizeProfileName(group.Key), Nothing)
        For Each row In rows
            Dim key = (row.Profile(visitName), If(grouped, row.Profile(groupName), 0.0R))
            profiles.Rows(key) = row.L
        Next
        profiles.Population = "Common retained-data distribution over occupied nuisance class cells"
        Dim denominator = If(rows.Count = 0, 0.0R, rows(0).WeightSum)
        profiles.Weighting = If(options.Weighting = MixedModelReferenceGridWeighting.EqualCells,
            "1 / " & VisitText(denominator) & " per pooled occupied nuisance cell",
            "Pooled joint nuisance cell count / " & VisitText(denominator))
        Dim factors = spec.MarginalFactors.Select(Function(nuisance) NuisanceText(input.Model, nuisance)).ToArray()
        profiles.Nuisance = If(factors.Length > 0, String.Join("; ", factors), "None")
        profiles.Covariates = If(spec.Covariates.Count = 0, "None",
            String.Join("; ", spec.Covariates.Select(Function(cov) cov.Name & "=" & VisitText(cov.ReferenceValue()))))
        Return profiles
    End Function

    Private Shared Function NuisanceText(model As SpreadsheetModelInput, nuisance As MixedModelReferenceGridFactor) As String
        Dim factor = model.CategoricalColumns.FirstOrDefault(Function(candidate)
            Return String.Equals(MixedModelReferenceGridService.NormalizeProfileName(candidate.ColumnName), nuisance.Name, StringComparison.OrdinalIgnoreCase)
        End Function)
        Dim labels = If(factor Is Nothing, nuisance.Values.Select(AddressOf VisitText),
            factor.Levels.OrderBy(Function(level) level.Code).Select(AddressOf MmrmPostHocPlan.LevelText))
        Return nuisance.Name & "=" & String.Join(", ", labels)
    End Function

    Private Shared Function FamilyRows(family As Family, plan As MmrmPostHocPlan, profiles As Profiles, problem As String, fit As MixedModelResult,
                                       visits As String, names As String(), inferenceHold As String,
                                       cancellation As CancellationToken) As Object(,)
        Dim values(family.Members.Count, Headers.Length + names.Length - 1) As Object
        Dim columns = Headers.Concat(names.Select(Function(name) "L: " & name)).ToArray()
        For j = 0 To columns.Length - 1
            values(0, j) = columns(j)
        Next
        Dim method = If(family.Mean, MixedModelMultiplicityAdjustment.None, plan.Options.Multiplicity)
        Dim raw As New List(Of Double)
        Dim included As New List(Of Integer)
        For i = 0 To family.Members.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim index = i + 1
            Dim member = family.Members(i)
            Dim identity = IdentityColumns(family, plan, member)
            For j = 0 To identity.Length - 1
                values(index, j) = identity(j)
            Next
            values(index, 18) = family.Scope
            values(index, 19) = family.Members.Count
            values(index, 21) = method.ToString()
            values(index, 22) = "Pointwise, unadjusted"
            values(index, 23) = plan.Options.MeansMode.ToString()
            values(index, 24) = profiles?.Population
            values(index, 25) = profiles?.Weighting
            values(index, 26) = profiles?.Nuisance
            values(index, 27) = profiles?.Covariates
            values(index, 28) = fit.ResidualCovarianceStructureName
            values(index, 29) = visits
            values(index, 30) = fit.FixedInferenceMethod.ToString()
            values(index, 31) = plan.Options.Alpha
            Dim row = ContrastRow(family, plan, member, profiles, values(index, 5), values(index, 6))
            If row Is Nothing Then
                values(index, 17) = If(problem, "At least one required profile is absent or unavailable in the selected grid.")
                Continue For
            End If
            For j = 0 To row.Length - 1
                values(index, Headers.Length + j) = row(j)
            Next
            Dim p = Inference(values, index, fit, row, plan.Options.Alpha, inferenceHold)
            If Not Double.IsNaN(p) Then
                included.Add(index)
                raw.Add(p)
            End If
        Next
        Dim adjusted = Adjust(raw.ToArray(), method)
        For i = 0 To family.Members.Count - 1
            values(i + 1, MemberCountColumn) = If(method = MixedModelMultiplicityAdjustment.None, 0, raw.Count)
        Next
        For i = 0 To adjusted.Length - 1
            values(included(i), AdjustedColumn) = adjusted(i)
        Next
        Return values
    End Function

    Private Shared Function IdentityColumns(family As Family, plan As MmrmPostHocPlan, member As Member) As Object()
        Dim visit = VisitText(member.Visit)
        Dim baseline = VisitText(plan.Baseline)
        Dim first = If(member.First Is Nothing, Nothing, MmrmPostHocPlan.LevelText(member.First))
        Dim second = If(member.Second Is Nothing, Nothing, MmrmPostHocPlan.LevelText(member.Second))
        Dim label = If(first Is Nothing, "Visit " & visit, first & " at visit " & visit)
        If family.Change Then
            label &= " minus " & If(first Is Nothing, "visit " & baseline, first & " at visit " & baseline)
        End If
        If second IsNot Nothing Then
            Dim comparator = second & " at visit " & visit
            If family.Change Then
                comparator &= " minus " & second & " at visit " & baseline
                label = "(" & label & ") minus (" & comparator & ")"
            Else
                label &= " minus " & comparator
            End If
        End If
        Return {label, member.Visit, If(family.Change, CObj(plan.Baseline), Nothing), first, second}
    End Function

    Private Shared Function ContrastRow(family As Family, plan As MmrmPostHocPlan, member As Member, profiles As Profiles,
                                        ByRef status As Object, ByRef support As Object) As Double()
        status = "InferenceUnavailable"
        If profiles Is Nothing Then Return Nothing
        Dim firstCode = If(member.First?.Code, 0.0R)
        Dim secondCode = If(member.Second?.Code, 0.0R)
        Dim keys As New List(Of (Double, Double)) From {(member.Visit, firstCode)}
        If family.Change Then keys.Add((plan.Baseline, firstCode))
        If member.Second IsNot Nothing Then
            keys.Add((member.Visit, secondCode))
            If family.Change Then keys.Add((plan.Baseline, secondCode))
        End If
        Dim absent = keys.Any(Function(key) Not profiles.Counts.ContainsKey(key))
        Dim reference = plan.Options.MeansMode = MixedModelMeansMode.ReferenceGrid
        If absent AndAlso Not reference Then
            status = "AbsentObservedProfile"
            support = "AbsentObservedProfile"
            Return Nothing
        End If
        support = If(absent, "ReferencePrediction", "RetainedProfile")
        Dim rows As New List(Of Double())
        For Each key In keys
            Dim row As Double() = Nothing
            If Not profiles.Rows.TryGetValue(key, row) OrElse row Is Nothing OrElse Not row.All(AddressOf MixedModelWorkflowPolicy.Finite) Then
                status = "NonEstimable"
                Return Nothing
            End If
            rows.Add(row)
        Next
        Dim linear = rows(0)
        If family.Change Then linear = Difference(linear, rows(1))
        If member.Second IsNot Nothing Then
            Dim comparator = If(family.Change, Difference(rows(rows.Count - 2), rows.Last()), rows.Last())
            linear = Difference(linear, comparator)
        End If
        Return linear
    End Function

    Private Shared Function Difference(first As Double(), second As Double()) As Double()
        Return MixedModelPostEstimation.MakeDirectedDifference(first, second, Nothing, "", "reverse")
    End Function

    Private Shared Function Inference(values As Object(,), i As Integer, fit As MixedModelResult, row As Double(),
                                      alpha As Double, inferenceHold As String) As Double
        Dim estimate = MixedModelPostEstimation.LinearEstimate(row, fit.Beta)
        Dim ordinaryVariance = MixedModelPostEstimation.LinearCombinationVariance(row, fit.VarBeta)
        values(i, 7) = Number(estimate)
        values(i, 8) = Number(ordinaryVariance)
        If Not MixedModelWorkflowPolicy.Finite(estimate) OrElse Not MixedModelWorkflowPolicy.Finite(ordinaryVariance) OrElse ordinaryVariance < 0 Then
            values(i, 5) = "NonEstimable"
            values(i, 17) = "The requested linear function has no finite estimate and nonnegative model covariance."
            Return Double.NaN
        End If
        If inferenceHold IsNot Nothing Then
            values(i, 17) = inferenceHold
            Return Double.NaN
        End If
        If fit.FixedInferenceMethod = MixedModelFixedInferenceMethod.BetweenWithin Then
            values(i, 17) = "Between-within coefficient degrees of freedom do not provide a validated denominator for this linear combination."
            Return Double.NaN
        End If
        Dim se, df, statistic, p, lower, upper As Double
        Dim detail As String = Nothing
        Dim available = MixedModelPostEstimation.TryLinearInference(fit, CStr(values(i, 0)), row, alpha,
            estimate, se, df, statistic, p, lower, upper, detail)
        values(i, 9) = Number(se * se)
        values(i, 10) = Number(se)
        If Not available OrElse se <= 0 OrElse Not MixedModelWorkflowPolicy.Finite(statistic) OrElse
            (fit.FixedInferenceMethod <> MixedModelFixedInferenceMethod.WaldNormal AndAlso
             (Not MixedModelWorkflowPolicy.Finite(df) OrElse df <= 0)) OrElse
            Not MixedModelWorkflowPolicy.Finite(p) OrElse p <= 0 OrElse p > 1 OrElse
            Not MixedModelWorkflowPolicy.Finite(lower) OrElse Not MixedModelWorkflowPolicy.Finite(upper) Then
            values(i, 17) = If(p = 0 AndAlso available, "The raw p-value is outside verified positive working precision.",
                If(String.IsNullOrWhiteSpace(detail), "Requested inference is unavailable for this linear function.", detail))
            Return Double.NaN
        End If
        values(i, 5) = "Available"
        values(i, 11) = statistic
        values(i, 12) = Number(df)
        values(i, RawColumn) = p
        values(i, 15) = lower
        values(i, 16) = upper
        values(i, 17) = detail
        Return p
    End Function

    Friend Shared Function Adjust(raw As Double(), method As MixedModelMultiplicityAdjustment) As Double()
        If raw.Length > MixedModelPostFitComparisons.MaximumChoices OrElse
            raw.Any(Function(value) Not MixedModelWorkflowPolicy.Finite(value) OrElse value < 0 OrElse value > 1) Then
            Throw New ArgumentException("Multiplicity requires a bounded family of valid probabilities.", NameOf(raw))
        End If
        If method = MixedModelMultiplicityAdjustment.None Then Return Array.Empty(Of Double)()
        Dim adjusted = MixedModelReferenceGridService.AdjustPValues(raw, method)
        If method = MixedModelMultiplicityAdjustment.Sidak Then
            For i = 0 To raw.Length - 1
                Dim p = raw(i)
                If raw.Length = 1 Then
                    adjusted(i) = p
                ElseIf p > 0 AndAlso p < 0.0001R Then
                    ' Algebraically 1 - (1 - p)^n, without subtraction from one in
                    ' the small tail. The existing Office family cap bounds the recurrence.
                    Dim stable As Double = 0
                    For power = 1 To raw.Length
                        stable += p * (1 - stable)
                    Next
                    adjusted(i) = stable
                End If
            Next
        End If
        Return adjusted
    End Function

    Friend Shared Function Matches(input As PreparedMmrmInput, request As MixedModelWorkflowRequest, options As MixedModelReportOptions,
                                   postHoc As MmrmPostHocOptions, document As OutputDocument) As Boolean
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)().ToDictionary(Function(table) table.Id, StringComparer.Ordinal)
        Dim familyCount = tables.Keys.Where(Function(id) id.StartsWith(Prefix, StringComparison.Ordinal)).Count()
        If postHoc Is Nothing Then Return familyCount = 0 AndAlso Not tables.ContainsKey(SettingsId)
        Dim plan As New MmrmPostHocPlan(input, options, postHoc)
        Dim settings As OutputTableArtifact = Nothing, catalog As OutputTableArtifact = Nothing
        If Not tables.TryGetValue(SettingsId, settings) OrElse Not tables.TryGetValue(CatalogId, catalog) OrElse
            Not SameCells(settings.Model.Values, MmrmAdvancedReport.Settings(plan, request, postHoc)) Then Return False

        Dim choices = catalog.Model.Values
        If choices.GetLength(0) <> familyCount + 1 OrElse choices.GetLength(1) <> 4 OrElse
            Not Object.Equals(choices(0, 0), "Choice table ID") Then Return False
        Dim summary = tables("table-mmrm-fit").Model.Values
        Dim held = document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(
            Function(issue) issue.Code = MmrmAnalysisResult.UnsafeWriteCode AndAlso issue.Severity = OutputDiagnosticSeverity.Fault)
        If held OrElse ScopeFailure(input, plan, postHoc) IsNot Nothing Then Return familyCount = 0

        Dim families = MmrmAdvancedReport.Families(plan, options, postHoc).ToArray()
        If TransportCellLimit(tables.Values, families, request.FixedNames.Length) Then Return familyCount = 0
        If families.Length <> familyCount Then Return False
        If families.Length = 0 Then Return True
        Dim inferenceHold = IncompleteMlInferenceHold(request, plan.Visits.Count)
        Dim holdIssues = document.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            Where(Function(issue) issue.Code = IncompleteUnCode OrElse issue.Code = IncompleteArCode).ToArray()
        If inferenceHold Is Nothing Then
            If holdIssues.Length <> 0 Then Return False
        ElseIf holdIssues.Length <> 1 OrElse holdIssues(0).Id <> inferenceHold.Id OrElse holdIssues(0).Code <> inferenceHold.Code OrElse
            holdIssues(0).Severity <> inferenceHold.Severity OrElse holdIssues(0).FieldPath <> inferenceHold.FieldPath OrElse
            holdIssues(0).Message <> inferenceHold.Message Then
            Return False
        End If
        Dim x = input.Model.DesignMatrix
        Dim ungrouped As Profiles = Nothing, grouped As Profiles = Nothing
        Dim ungroupedProblem As String = Nothing, groupedProblem As String = Nothing
        If families.Any(Function(family) Not family.Grouped) Then
            ungrouped = CollectProfiles(input, request, plan, x, False, CancellationToken.None, ungroupedProblem)
        End If
        If families.Any(Function(family) family.Grouped) Then
            grouped = CollectProfiles(input, request, plan, x, True, CancellationToken.None, groupedProblem)
        End If
        Dim residualStructure As Object = Nothing
        For i = 1 To summary.GetLength(0) - 1
            If Object.Equals(summary(i, 0), "Effective covariance") Then residualStructure = summary(i, 1)
        Next
        If Not Object.Equals(residualStructure, request.Fitting.Residual.EffectiveName) Then Return False

        Dim fixedTable As OutputTableArtifact = Nothing
        If Not tables.TryGetValue("table-mmrm-fixed-effects", fixedTable) Then Return False
        Dim fixedModel = fixedTable.Model
        Dim names = request.FixedNames
        Dim first = fixedModel.TitleRows + fixedModel.HeaderTopRows
        Dim beta = Enumerable.Range(0, names.Length).
            Select(Function(j) Convert.ToDouble(fixedModel.Values(first + j, 1), CultureInfo.InvariantCulture)).ToArray()
        Dim ordinary = ReceiptCovariance(tables, "table-mmrm-fixed-covariance", names.Length)
        Dim inferenceMethod = request.Decision.EffectiveInference
        Dim residualDf = input.Model.ObservationCount - names.Length
        Dim inferenceCovariance = If(inferenceMethod = MixedModelFixedInferenceMethod.KenwardRoger,
            ReceiptCovariance(tables, "table-mmrm-kr-fixed-covariance", names.Length), ordinary)
        Dim visits = String.Join(", ", plan.Visits.Select(AddressOf VisitText))
        For i = 0 To families.Length - 1
            Dim family = families(i)
            Dim table As OutputTableArtifact = Nothing
            If Not tables.TryGetValue(family.Id, table) OrElse
                Not Object.Equals(choices(i + 1, 0), family.Id) OrElse
                Not Object.Equals(choices(i + 1, 1), family.Label) OrElse
                Not Object.Equals(choices(i + 1, 2), family.Kind) Then Return False
            Dim model = table.Model
            If model.HeaderTopRows <> 1 OrElse model.HeaderLeftColumns <> 0 OrElse
                Not model.PvalueColumns.SequenceEqual({RawColumn + 1, AdjustedColumn + 1}) OrElse
                Not MatchFamily(model.Values, family, plan, If(family.Grouped, grouped, ungrouped), names, beta,
                    ordinary, inferenceCovariance, residualStructure, visits, inferenceMethod, residualDf, inferenceHold?.Message,
                    choices(i + 1, 3)) Then Return False
        Next
        Return True
    End Function

    Private Shared Function MatchFamily(body As Object(,), family As Family, plan As MmrmPostHocPlan, profiles As Profiles,
                                        names As String(), beta As Double(), ordinary As Double(,), inferenceCovariance As Double(,),
                                        covariance As Object, visits As String, inferenceMethod As MixedModelFixedInferenceMethod, residualDf As Integer,
                                        inferenceHold As String, catalogStatus As Object) As Boolean
        Dim columns = Headers.Concat(names.Select(Function(name) "L: " & name)).ToArray()
        If body.GetLength(0) <> family.Members.Count + 1 OrElse body.GetLength(1) <> columns.Length Then Return False
        For j = 0 To columns.Length - 1
            If Not Object.Equals(body(0, j), columns(j)) Then Return False
        Next
        Dim method = If(family.Mean, MixedModelMultiplicityAdjustment.None, plan.Options.Multiplicity)
        Dim raw As New List(Of Double), included As New List(Of Integer)
        For i = 1 To family.Members.Count
            Dim member = family.Members(i - 1)
            Dim identity = IdentityColumns(family, plan, member)
            For j = 0 To identity.Length - 1
                If Not SameCell(body(i, j), identity(j)) Then Return False
            Next
            If Not Object.Equals(body(i, 18), family.Scope) OrElse Not SameCell(body(i, 19), family.Members.Count) OrElse
                Not Object.Equals(body(i, 21), method.ToString()) OrElse Not Object.Equals(body(i, 22), "Pointwise, unadjusted") OrElse
                Not Object.Equals(body(i, 23), plan.Options.MeansMode.ToString()) OrElse Not Object.Equals(body(i, 24), profiles?.Population) OrElse
                Not Object.Equals(body(i, 25), profiles?.Weighting) OrElse Not Object.Equals(body(i, 26), profiles?.Nuisance) OrElse
                Not Object.Equals(body(i, 27), profiles?.Covariates) OrElse Not Object.Equals(body(i, 28), covariance) OrElse
                Not Object.Equals(body(i, 29), visits) OrElse Not Object.Equals(body(i, 30), inferenceMethod.ToString()) OrElse
                Not SameCell(body(i, 31), plan.Options.Alpha) Then Return False
            Dim status As Object = Nothing, support As Object = Nothing
            Dim row = ContrastRow(family, plan, member, profiles, status, support)
            If Not Object.Equals(body(i, 6), support) Then Return False
            If row Is Nothing Then
                If Not Object.Equals(body(i, 5), status) Then Return False
                For j = 7 To 16
                    If body(i, j) IsNot Nothing Then Return False
                Next
                For j = Headers.Length To columns.Length - 1
                    If body(i, j) IsNot Nothing Then Return False
                Next
                Continue For
            End If
            For j = 0 To names.Length - 1
                If Not SameCell(body(i, Headers.Length + j), row(j)) Then Return False
            Next
            Dim estimate = MixedModelPostEstimation.LinearEstimate(row, beta)
            If Not Near(body(i, 7), estimate) Then Return False
            If ordinary IsNot Nothing AndAlso Not Near(body(i, 8), MixedModelPostEstimation.LinearCombinationVariance(row, ordinary)) Then Return False
            If inferenceHold IsNot Nothing Then
                If Not Object.Equals(body(i, 5), "InferenceUnavailable") OrElse Not Object.Equals(body(i, 17), inferenceHold) Then Return False
                For j = 9 To 16
                    If body(i, j) IsNot Nothing Then Return False
                Next
            ElseIf Object.Equals(body(i, 5), "Available") Then
                Dim p As Double
                If Not ReceivedInference(body, i, estimate, inferenceMethod, plan.Options.Alpha, row, inferenceCovariance, residualDf, p) Then Return False
                included.Add(i)
                raw.Add(p)
            ElseIf Not Object.Equals(body(i, 5), "InferenceUnavailable") AndAlso Not Object.Equals(body(i, 5), "NonEstimable") Then
                Return False
            Else
                For j = 11 To 16
                    If body(i, j) IsNot Nothing Then Return False
                Next
            End If
        Next
        Dim adjusted = Adjust(raw.ToArray(), method)
        Dim cursor = 0
        For i = 1 To family.Members.Count
            If Not SameCell(body(i, MemberCountColumn), If(method = MixedModelMultiplicityAdjustment.None, 0, raw.Count)) Then Return False
            If cursor < adjusted.Length AndAlso included(cursor) = i Then
                If Not SameCell(body(i, AdjustedColumn), adjusted(cursor)) Then Return False
                cursor += 1
            ElseIf body(i, AdjustedColumn) IsNot Nothing Then
                Return False
            End If
        Next
        Return Object.Equals(catalogStatus, If(raw.Count > 0, "Available", "InferenceUnavailable"))
    End Function

    Private Shared Function ReceivedInference(body As Object(,), i As Integer, estimate As Double,
                                              method As MixedModelFixedInferenceMethod, alpha As Double, row As Double(),
                                              covariance As Double(,), residualDf As Integer, ByRef p As Double) As Boolean
        Dim se, statistic, df As Double
        If method = MixedModelFixedInferenceMethod.BetweenWithin OrElse
            Not ReadNumber(body(i, 10), se) OrElse se <= 0 OrElse Not Near(body(i, 9), se * se) OrElse
            Not ReadNumber(body(i, 11), statistic) OrElse Not Near(statistic, estimate / se) OrElse
            Not ReadNumber(body(i, RawColumn), p) OrElse p <= 0 OrElse p > 1 Then Return False
        If covariance IsNot Nothing AndAlso Not Near(body(i, 9), MixedModelPostEstimation.LinearCombinationVariance(row, covariance)) Then Return False
        Dim expectedP, critical As Double
        If method = MixedModelFixedInferenceMethod.WaldNormal Then
            If body(i, 12) IsNot Nothing Then Return False
            expectedP = 2.0R * BESHStatNG.Core.distributions.Distributions.PNorm(-Math.Abs(statistic))
            critical = BESHStatNG.Core.distributions.Distributions.NormSInv(1.0R - alpha / 2.0R)
        Else
            If Not ReadNumber(body(i, 12), df) OrElse df <= 0 OrElse
                (method = MixedModelFixedInferenceMethod.ResidualDF AndAlso df <> residualDf) Then Return False
            expectedP = BESHStatNG.Core.distributions.Distributions.T_2T(Math.Abs(statistic), df)
            critical = BESHStatNG.Core.distributions.Distributions.T_Inv_2T(alpha, df)
        End If
        Return Math.Abs(p - expectedP) <= 2.1E-10R * expectedP AndAlso
            Near(body(i, 15), estimate - critical * se) AndAlso Near(body(i, 16), estimate + critical * se)
    End Function

    Private Shared Function ReceiptCovariance(tables As Dictionary(Of String, OutputTableArtifact), id As String, size As Integer) As Double(,)
        Dim table As OutputTableArtifact = Nothing
        If Not tables.TryGetValue(id, table) Then Return Nothing
        Dim cells = table.Model.Values
        Dim covariance(size - 1, size - 1) As Double
        For i = 0 To size - 1
            For j = 0 To size - 1
                covariance(i, j) = Convert.ToDouble(cells(i + 1, j + 1), CultureInfo.InvariantCulture)
            Next
        Next
        Return covariance
    End Function

    Private Shared Function SameCells(left As Object(,), right As Object(,)) As Boolean
        If left.GetLength(0) <> right.GetLength(0) OrElse left.GetLength(1) <> right.GetLength(1) Then Return False
        For i = 0 To right.GetLength(0) - 1
            For j = 0 To right.GetLength(1) - 1
                If Not SameCell(left(i, j), right(i, j)) Then Return False
            Next
        Next
        Return True
    End Function

    Private Shared Function SameCell(value As Object, expected As Object) As Boolean
        If expected Is Nothing OrElse TypeOf expected Is String OrElse TypeOf expected Is Boolean Then Return Object.Equals(value, expected)
        Dim number As Double
        Return ReadNumber(value, number) AndAlso number = Convert.ToDouble(expected, CultureInfo.InvariantCulture)
    End Function

    Private Shared Function Near(value As Object, expected As Double) As Boolean
        Dim number As Double
        Return ReadNumber(value, number) AndAlso MixedModelWorkflowPolicy.Finite(expected) AndAlso
            Math.Abs(number - expected) <= 1.0E-10R * Math.Max(1.0R, Math.Abs(expected))
    End Function

    Private Shared Function ReadNumber(value As Object, ByRef number As Double) As Boolean
        If Not (TypeOf value Is Integer OrElse TypeOf value Is Long OrElse TypeOf value Is Double) Then Return False
        number = Convert.ToDouble(value, CultureInfo.InvariantCulture)
        Return MixedModelWorkflowPolicy.Finite(number)
    End Function

    Private Shared Function Settings(plan As MmrmPostHocPlan, request As MixedModelWorkflowRequest, postHoc As MmrmPostHocOptions) As Object(,)
        Dim options = plan.Options
        Return {{"Measure", "Value"}, {"Grid", options.MeansMode.ToString()}, {"Weights", options.Weighting.ToString()},
            {"Covariates", options.CovariateMode.ToString()}, {"Grouping column", Box(postHoc.GroupColumn)},
            {"Grouping factor", plan.Factor?.ColumnName}, {"Baseline visit", If(options.ChangeFromBaseline OrElse options.DifferenceInChange, CObj(plan.Baseline), Nothing)},
            {"Control identity", plan.Control?.Value.Key}, {"Comparison identity", plan.Comparator?.Value.Key},
            {"Group comparison mode", options.Contrast.ToString()}, {"Direction", options.Direction.ToString()},
            {"Multiplicity", options.Multiplicity.ToString()}, {"Alpha", options.Alpha},
            {"Overall means", postHoc.OverallMeans}, {"Grouped means", postHoc.GroupedMeans},
            {"Group differences", postHoc.GroupDifferences}, {"Changes from baseline", options.ChangeFromBaseline},
            {"Differences in change", options.DifferenceInChange}, {"Class information", options.ClassInformation},
            {"Requested covariance", request.Fitting.Residual.RequestedToken}, {"Inference", request.Decision.EffectiveInference.ToString()},
            {"Requested fit method", request.Decision.RequestedMethod.ToString()}, {"Effective fit method", request.Decision.EffectiveMethod.ToString()}}
    End Function

    Private Shared Function VisitText(visit As Double) As String
        Return visit.ToString("R", CultureInfo.InvariantCulture)
    End Function

    Private Shared Function Number(value As Double) As Object
        Return If(MixedModelWorkflowPolicy.Finite(value), CObj(value), Nothing)
    End Function

    Private Shared Function Box(value As Integer?) As Object
        Return If(value.HasValue, CObj(value.Value), Nothing)
    End Function
End Class
