Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core.regression

''' <summary>Advanced MMRM selections. Source columns are zero-based and visit values use the retained covariance axis.</summary>
Public NotInheritable Class MmrmPostHocOptions
    Public Property GroupColumn As Integer?
    Public Property BaselineVisit As Double?
    Public Property ControlLevel As Double?
    Public Property ComparisonLevel As Double?
    Public Property ControlLevelKey As String
    Public Property ComparisonLevelKey As String
    Public Property OverallMeans As Boolean = True
    Public Property GroupedMeans As Boolean = True
    Public Property GroupDifferences As Boolean = True

    Friend Function Copy() As MmrmPostHocOptions
        Return DirectCast(MemberwiseClone(), MmrmPostHocOptions)
    End Function
End Class

Friend NotInheritable Class MmrmPostHocPlan
    Friend Const MaximumTableCells As Integer = 100000

    Friend ReadOnly Factor As SpreadsheetModelCategoricalColumn
    Friend ReadOnly Baseline As Double
    Friend ReadOnly Control As SpreadsheetModelCategoryLevel
    Friend ReadOnly Comparator As SpreadsheetModelCategoryLevel
    Friend ReadOnly Visits As IReadOnlyList(Of Double)
    Friend ReadOnly Levels As SpreadsheetModelCategoryLevel()
    Friend ReadOnly Options As MixedModelReportOptions

    Friend Sub New(input As PreparedMmrmInput, report As MixedModelReportOptions, postHoc As MmrmPostHocOptions)
        Options = report
        Visits = input.VisitLevels
        Factor = ResolveFactor(input, postHoc)
        Levels = If(Factor Is Nothing, Array.Empty(Of SpreadsheetModelCategoryLevel)(),
            Factor.Levels.OrderBy(Function(level) level.Code).ToArray())
        Baseline = If(postHoc.BaselineVisit, Visits(0))
        If report.Contrast = MixedModelContrastSelection.EachVsControl OrElse report.Contrast = MixedModelContrastSelection.SelectedComparison Then
            Control = ResolveLevel(Levels, postHoc.ControlLevelKey, postHoc.ControlLevel)
            If Control Is Nothing AndAlso postHoc.ControlLevelKey Is Nothing AndAlso Not postHoc.ControlLevel.HasValue Then Control = Levels.FirstOrDefault()
            Comparator = ResolveLevel(Levels, postHoc.ComparisonLevelKey, postHoc.ComparisonLevel)
        End If
    End Sub

    Friend Shared Function Validate(input As PreparedMmrmInput, report As MixedModelReportOptions,
                                    postHoc As MmrmPostHocOptions) As List(Of SpreadsheetValidationIssue)
        Dim issues As New List(Of SpreadsheetValidationIssue)
        Dim plan As New MmrmPostHocPlan(input, report, postHoc)
        Dim mode = report.Contrast
        Dim hasGroup = plan.Factor IsNot Nothing
        Dim hasComparison = mode <> MixedModelContrastSelection.None
        If (postHoc.GroupColumn.HasValue OrElse postHoc.GroupedMeans OrElse hasComparison) AndAlso Not hasGroup Then
            issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.group", "Choose a retained categorical fixed predictor with at least two levels. The covariance visit column has a separate role.", "options.postHoc.groupColumn"))
        End If
        If Not [Enum].IsDefined(GetType(MixedModelContrastSelection), mode) OrElse
            Not [Enum].IsDefined(GetType(MixedModelContrastDirection), report.Direction) Then
            issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.mode", "Choose a recognized group comparison and subtraction order.", "options.postHoc"))
        End If
        If (mode = MixedModelContrastSelection.None OrElse mode = MixedModelContrastSelection.Pairwise) AndAlso
            report.Direction <> MixedModelContrastDirection.HigherMinusLower Then
            issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.direction", "Treatment/control direction applies to comparisons against a control. Pairwise comparisons use higher minus lower.", "options.postHoc.direction"))
        End If
        If postHoc.BaselineVisit.HasValue AndAlso ((Not report.ChangeFromBaseline AndAlso Not report.DifferenceInChange) OrElse Not plan.Visits.Contains(plan.Baseline)) Then
            issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.baseline", "Choose a retained baseline visit when changes from baseline are requested.", "options.postHoc.baselineVisit"))
        End If
        If report.DifferenceInChange AndAlso Not hasComparison Then
            issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.difference-in-change", "Differences in change require a group comparison.", "options.postHoc"))
        End If
        If (postHoc.ControlLevelKey IsNot Nothing OrElse postHoc.ControlLevel.HasValue) AndAlso plan.Control Is Nothing Then
            issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.control", "The selected control must be a retained level of the selected grouping factor and apply to the requested mode.", "options.postHoc.controlLevel"))
        End If
        If mode = MixedModelContrastSelection.SelectedComparison Then
            If plan.Comparator Is Nothing OrElse plan.Control Is Nothing OrElse plan.Comparator.Code = plan.Control.Code Then
                issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.comparison", "Choose distinct retained control and comparison levels.", "options.postHoc.comparisonLevel"))
            End If
        ElseIf postHoc.ComparisonLevelKey IsNot Nothing OrElse postHoc.ComparisonLevel.HasValue Then
            issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.comparison", "A comparison level is applicable in selected-only mode.", "options.postHoc.comparisonLevel"))
        End If
        If report.GroupSelection IsNot Nothing OrElse report.BaselineSelection IsNot Nothing OrElse report.ControlSelection IsNot Nothing OrElse
            report.ComparisonSelection IsNot Nothing OrElse report.BaselineVisit.HasValue OrElse report.ControlLevel.HasValue OrElse report.ComparisonLevel.HasValue OrElse
            report.RequestedContrastText IsNot Nothing OrElse report.RequestedDirectionText IsNot Nothing Then
            issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.legacy-selection", "Use the typed post-estimation fields for advanced selections.", "options.postHoc"))
        End If
        If report.MeansMode = MixedModelMeansMode.ObservedDesign AndAlso
            (report.Weighting <> MixedModelReferenceGridWeighting.EqualCells OrElse report.CovariateMode <> MixedModelCovariateReferenceMode.ObservedMean) Then
            issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.grid-options", "Class-cell weights and covariate settings apply only to the reference grid.", "options.postHoc.grid"))
        End If
        If report.Multiplicity <> MixedModelMultiplicityAdjustment.None AndAlso
            Not hasComparison AndAlso Not report.ChangeFromBaseline Then
            issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.adjustment", "Multiplicity applies to contrast families. Select comparisons or changes from baseline.", "options.postHoc.multiplicity"))
        End If
        If (report.ChangeFromBaseline OrElse report.DifferenceInChange) AndAlso input.VisitLevels.Count < 2 Then
            issues.Add(MmrmApplicationService.Issue("mmrm.post-fit.changes", "Changes from baseline require at least two retained visits.", "options.postHoc.baselineVisit"))
        End If
        Return issues
    End Function

    Friend Function ExceedsLimits(postHoc As MmrmPostHocOptions, designColumns As Integer, tableColumns As Integer) As Boolean
        Dim v = CLng(Visits.Count)
        Dim g = CLng(Levels.Length)
        Dim pairCount As Long
        Select Case Options.Contrast
            Case MixedModelContrastSelection.Pairwise : pairCount = g * (g - 1) \ 2
            Case MixedModelContrastSelection.EachVsControl : pairCount = g - 1
            Case MixedModelContrastSelection.SelectedComparison : pairCount = 1
        End Select
        ' Each bound is evaluated before multiplying potentially large axes.
        Dim maxChoices = MixedModelPostFitComparisons.MaximumChoices
        Dim pairVisits = If(postHoc.GroupDifferences, v, 0) + If(Options.DifferenceInChange, v - 1, 0)
        If pairVisits > 0 AndAlso pairCount > maxChoices \ pairVisits Then Return True
        Dim contrasts = pairVisits * pairCount
        If Options.ChangeFromBaseline Then
            If g + 1 > maxChoices \ (v - 1) Then Return True
            contrasts += (v - 1) * (g + 1)
        End If
        If contrasts > maxChoices Then Return True
        Dim columns = CLng(tableColumns) + designColumns
        Dim rows = contrasts + If(postHoc.OverallMeans, v, 0) + If(postHoc.GroupedMeans, v * g, 0) + 6
        Return rows > MaximumTableCells \ columns
    End Function

    Friend Iterator Function GroupPairs() As IEnumerable(Of (First As SpreadsheetModelCategoryLevel, Second As SpreadsheetModelCategoryLevel))
        Select Case Options.Contrast
            Case MixedModelContrastSelection.Pairwise
                For i = 0 To Levels.Length - 1
                    For j = 0 To i - 1
                        Yield (Levels(i), Levels(j))
                    Next
                Next
            Case MixedModelContrastSelection.EachVsControl, MixedModelContrastSelection.SelectedComparison
                For Each treatment In Levels
                    If treatment.Code = Control.Code OrElse (Comparator IsNot Nothing AndAlso treatment.Code <> Comparator.Code) Then Continue For
                    Dim direction = MixedModelReportPolicy.DirectedPair(Options.Direction, Control.Code, treatment.Code)
                    If direction(0) = Control.Code Then
                        Yield (Control, treatment)
                    Else
                        Yield (treatment, Control)
                    End If
                Next
        End Select
    End Function

    Friend Shared Function LevelText(level As SpreadsheetModelCategoryLevel) As String
        Return String.Format(CultureInfo.InvariantCulture, "{0} [{1:R}]", level.Value.DisplayText, level.Code)
    End Function

    Private Shared Function ResolveFactor(input As PreparedMmrmInput, postHoc As MmrmPostHocOptions) As SpreadsheetModelCategoricalColumn
        If Not postHoc.GroupColumn.HasValue OrElse postHoc.GroupColumn.Value = input.Roles.Visit Then Return Nothing
        Return input.Model.CategoricalColumns.FirstOrDefault(
            Function(candidate) candidate.SelectedColumn - 1 = postHoc.GroupColumn.Value AndAlso candidate.Levels.Count > 1)
    End Function

    Private Shared Function ResolveLevel(levels As IEnumerable(Of SpreadsheetModelCategoryLevel), key As String,
                                         code As Double?) As SpreadsheetModelCategoryLevel
        If key IsNot Nothing Then Return levels.FirstOrDefault(Function(level) String.Equals(level.Value.Key, key, StringComparison.Ordinal))
        If Not code.HasValue Then Return Nothing
        Return levels.FirstOrDefault(Function(level) level.Code = code.Value)
    End Function
End Class