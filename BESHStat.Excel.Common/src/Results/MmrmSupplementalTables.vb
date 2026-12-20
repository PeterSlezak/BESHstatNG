Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Friend NotInheritable Class MmrmSupplementalTables
    Private Const MaximumGridCells As Long = 100000

    Private Sub New()
    End Sub

    Friend Shared Function GetGroup(input As PreparedMmrmInput, options As MixedModelReportOptions) As MixedModelReferenceColumn
        If String.Equals(options.GroupSelection, "(None)", StringComparison.Ordinal) Then Return Nothing
        Dim candidates = input.Model.CategoricalColumns.Where(Function(column) column.SelectedColumn - 1 <> input.Roles.Visit AndAlso
            column.Levels.Count > 1).ToArray()
        Dim chosen As SpreadsheetModelCategoricalColumn = Nothing
        If String.IsNullOrWhiteSpace(options.GroupSelection) OrElse String.Equals(options.GroupSelection, "(Auto)", StringComparison.Ordinal) Then
            chosen = candidates.OrderBy(Function(column) column.Levels.Count).FirstOrDefault()
        Else
            chosen = candidates.FirstOrDefault(Function(column) String.Equals(column.ColumnName, options.GroupSelection, StringComparison.Ordinal))
        End If
        If chosen Is Nothing Then Return Nothing
        Dim raw = input.Model.RawPredictorMatrix
        Dim index = Array.IndexOf(input.Roles.PredictorColumns, chosen.SelectedColumn - 1)
        Return New MixedModelReferenceColumn(chosen.ColumnName, MixedModelReferenceColumnRole.MarginalFactor, ColumnValues(raw, index))
    End Function

    Friend Shared Function Create(input As PreparedMmrmInput, fit As MixedModelResult, request As MixedModelWorkflowRequest,
                                  options As MixedModelReportOptions, cancellation As CancellationToken,
                                  ByRef comparisons As MixedModelPostFitComparisons) As MixedModelSupplementalReport
        Dim group = GetGroup(input, options)
        Dim visits = input.Roles.Visits
        Dim groupValues = group?.Values
        Dim hasGroup = group IsNot Nothing
        Dim x = input.Model.DesignMatrix
        Dim reportOptions = options.Copy()
        Dim warning As AnalysisWarning = Nothing
        If reportOptions.EstimatedMeans AndAlso (DistinctCountWouldChange(visits) OrElse (hasGroup AndAlso DistinctCountWouldChange(groupValues))) Then
            warning = New AnalysisWarning("mmrm.means.visit-resolution",
                "The shared estimated-means routine would merge distinct fitted visit or group levels. Estimated means are unavailable for this design.")
            reportOptions.EstimatedMeans = False
        End If
        Dim intent As New MixedModelPostEstimationIntent(MixedModelWorkflowKind.MMRM, request.FixedNames, request.VisitKey,
            visits, hasGroup, group?.Key, groupValues, reportOptions, request.Data.InputRowIds, request.Decision)
        Dim admittedSpec As MixedModelReferenceGridSpec = Nothing
        Dim admittedRows As List(Of MixedModelReferenceGridRow) = Nothing
        Dim report = MixedModelPostEstimationPolicy.ProjectMMRM(fit, x, intent,
            Function() ClassInformation(input, group),
            Function() ReferenceGrid(input, fit, x, intent, reportOptions, cancellation, admittedSpec, admittedRows))
        cancellation.ThrowIfCancellationRequested()
        comparisons = MixedModelPostFitComparisons.Mmrm(input, fit, x, intent, admittedSpec, admittedRows, cancellation)
        If warning Is Nothing Then Return report
        Return New MixedModelSupplementalReport(report.Sections, report.LegacyTables(), report.Document.Warnings.Concat({warning}))
    End Function

    Friend Shared Function DistinctCountWouldChange(values As Double()) As Boolean
        Return MixedModelPostEstimation.UniqueSortedFiniteValues(values).Length <> values.Distinct().Count()
    End Function

    Friend Shared Function ClassInformation(input As PreparedMmrmInput, group As MixedModelReferenceColumn) As ResultTable
        Dim subjects = input.Roles.Subjects.Select(Function(value) Convert.ToString(value, CultureInfo.InvariantCulture)).
            Distinct(StringComparer.Ordinal).ToArray()
        Dim rows As New List(Of MixedModelClassLevel) From {
            New MixedModelClassLevel(input.Roles.SubjectName, subjects.Length, LimitLabels(subjects)),
            New MixedModelClassLevel(input.Roles.VisitName, input.VisitLevels.Count,
                LimitLabels(input.VisitLevels.Select(Function(value) value.ToString("R", CultureInfo.InvariantCulture)).ToArray()))
        }
        If group IsNot Nothing Then
            Dim factor = input.Model.CategoricalColumns.Single(Function(column) String.Equals(column.ColumnName, group.Key, StringComparison.Ordinal))
            rows.Add(New MixedModelClassLevel(group.Key, factor.Levels.Count, LimitLabels(factor.Levels.Select(
                Function(level) level.Code.ToString("R", CultureInfo.InvariantCulture) & " = " & level.Value.DisplayText).ToArray())))
        End If
        Return MixedModelPostEstimationPolicy.ClassInformation(MixedModelWorkflowKind.MMRM, rows)
    End Function

    Private Shared Function LimitLabels(labels As String()) As String
        Return String.Join(", ", labels.Take(25)) & If(labels.Length > 25, ", …", String.Empty)
    End Function

    Private Shared Function ReferenceGrid(input As PreparedMmrmInput, fit As MixedModelResult, x As Double(,),
                                          intent As MixedModelPostEstimationIntent, options As MixedModelReportOptions,
                                          cancellation As CancellationToken, ByRef admittedSpec As MixedModelReferenceGridSpec,
                                          ByRef admittedRows As List(Of MixedModelReferenceGridRow)) As MixedModelSupplementalReport
        Dim reason = BuildReferenceProfiles(input, x, intent, options, cancellation, admittedSpec, admittedRows, False)
        If reason IsNot Nothing Then Return GridUnavailable(reason)
        Return MixedModelPostEstimationPolicy.ProjectReferenceRows(fit, admittedSpec, intent, admittedRows)
    End Function

    Friend Shared Function BuildReferenceProfiles(input As PreparedMmrmInput, x As Double(,),
                                                  intent As MixedModelPostEstimationIntent, options As MixedModelReportOptions,
                                                  cancellation As CancellationToken, ByRef admittedSpec As MixedModelReferenceGridSpec,
                                                  ByRef admittedRows As List(Of MixedModelReferenceGridRow),
                                                  pooled As Boolean) As String
        Dim spec = intent.Reference.CreateCoreSpec()
        spec.IncludeIntercept = input.Model.IncludesIntercept
        Dim visitName = MixedModelReferenceGridService.NormalizeProfileName(input.Roles.VisitName)
        Dim groupName As String = If(intent.HasGroup, MixedModelReferenceGridService.NormalizeProfileName(intent.Reference.GroupKey), Nothing)
        If groupName IsNot Nothing AndAlso String.Equals(groupName, visitName, StringComparison.OrdinalIgnoreCase) Then
            Return "The chosen group and visit have the same normalized profile name."
        End If
        Dim names = input.Model.RawPredictorNames
        Dim raw = input.Model.RawPredictorMatrix
        Dim columns As New Dictionary(Of String, Double())(StringComparer.OrdinalIgnoreCase)
        For i = 0 To names.Count - 1
            Dim key = input.Roles.Keys(i)
            If Not input.Roles.Spec.RequiredRawVarKeys.Contains(key) Then Continue For
            Dim name = MixedModelReferenceGridService.NormalizeProfileName(names(i))
            Dim values = ColumnValues(raw, i)
            If columns.ContainsKey(name) Then Return "Two fixed predictors have the same normalized profile name."
            columns.Add(name, values)
            If Not MixedModelPostEstimationPolicy.ReferenceColumnIncluded(names(i), visitName, groupName) Then Continue For
            Dim isFactor = input.Roles.Spec.TermSpecs.ContainsKey(RegressionDesignCore.MakeCategoricalEffectKey(key))
            If isFactor AndAlso DistinctCountWouldChange(values) Then Return "Reference-grid factor levels would merge at the shared profile tolerance."
            If isFactor AndAlso pooled Then
                ' Keep a singleton factor's fitted code in the profile as well.
                spec.AddMarginalFactor(name, MixedModelPostEstimation.UniqueSortedFiniteValues(values), values)
            Else
                Dim role = If(isFactor, MixedModelReferenceColumnRole.MarginalFactor, MixedModelReferenceColumnRole.ContinuousCovariate)
                MixedModelPostEstimationPolicy.AddReferenceColumn(spec, New MixedModelReferenceColumn(names(i), role, values), visitName, groupName, options)
            End If
        Next
        Dim cells As Long = 1
        For Each factor In spec.ByFactors.Concat(spec.MarginalFactors)
            If factor.Values.Length = 0 OrElse cells > MaximumGridCells \ x.GetLength(1) \ factor.Values.Length Then
                Return "The selected reference profiles exceed the worksheet output limit."
            End If
            cells *= factor.Values.Length
        Next
        If pooled AndAlso cells * x.GetLength(0) > 16000000L Then
            Return "The pooled reference grid exceeds the profile work limit. Use observed design or fewer nuisance factors."
        End If

        ' The legacy reference evaluator reconstructs design rows from printed term names.
        ' Verify the reconstruction against the actual expanded design before using new profiles.
        For row = 0 To x.GetLength(0) - 1
            cancellation.ThrowIfCancellationRequested()
            Dim profile As New Dictionary(Of String, Double)(StringComparer.OrdinalIgnoreCase)
            For Each source In columns
                profile.Add(source.Key, source.Value(row))
            Next
            Dim generated = MixedModelReferenceGridService.BuildDesignRow(intent.Reference.FixedNames, profile, spec.IncludeIntercept)
            For j = 0 To x.GetLength(1) - 1
                Dim expected = x(row, j)
                If Not MixedModelWorkflowPolicy.Finite(generated(j)) OrElse
                    Math.Abs(generated(j) - expected) > 1.0E-12R * Math.Max(1, Math.Abs(expected)) Then
                    Return "The shared reference-grid evaluator cannot reproduce the fitted fixed-effect design. Use observed-design means for this formula."
                End If
            Next
        Next
        If pooled Then
            ' Use one common retained nuisance distribution for every by-profile.
            For Each factor In spec.ByFactors
                factor.ObservedValues = Nothing
            Next
        End If
        If pooled AndAlso spec.MarginalFactors.Count = 0 Then
            admittedRows = New List(Of MixedModelReferenceGridRow)
            Dim profile = spec.Covariates.ToDictionary(Function(covariate) covariate.Name,
                Function(covariate) covariate.ReferenceValue(), StringComparer.OrdinalIgnoreCase)
            Dim groupLevels = If(spec.ByFactors.Count = 2, spec.ByFactors.Last().Values, New Double() {0})
            For Each visit In spec.ByFactors.First().Values
                For Each level In groupLevels
                    cancellation.ThrowIfCancellationRequested()
                    Dim byProfile As New Dictionary(Of String, Double)(StringComparer.OrdinalIgnoreCase) From {{visitName, visit}}
                    profile(visitName) = visit
                    If intent.HasGroup Then
                        byProfile(groupName) = level
                        profile(groupName) = level
                    End If
                    admittedRows.Add(New MixedModelReferenceGridRow With {.Profile = byProfile, .WeightSum = 1,
                        .L = MixedModelReferenceGridService.BuildDesignRow(spec.FixedEffectNames, profile, spec.IncludeIntercept)})
                Next
            Next
        Else
            cancellation.ThrowIfCancellationRequested()
            admittedRows = MixedModelReferenceGridService.BuildReferenceGridRows(spec)
        End If
        admittedSpec = spec
        Return Nothing
    End Function
    Private Shared Function GridUnavailable(reason As String) As MixedModelSupplementalReport
        Return MixedModelPostEstimationPolicy.EmptyReport(New AnalysisWarning("mmrm.means.reference-unavailable", reason))
    End Function

    Friend Shared Function ColumnValues(matrix As Double(,), column As Integer) As Double()
        Dim values(matrix.GetLength(0) - 1) As Double
        For row = 0 To values.Length - 1
            values(row) = matrix(row, column)
        Next
        Return values
    End Function
End Class
