Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public Enum NormalPlotScore
    Blom
    Rankit
    VanDerWaerden
End Enum

Public Enum NormalPlotReference
    SPSS
    OLS
    RQuartiles
End Enum

Public Enum CdfPlotPalette
    Tableau10
    OkabeIto
    ColorBrewerSet1
    Grayscale
End Enum

Public NotInheritable Class DistributionCurveOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(kind As SpreadsheetAnalysisKind)
        Me.Kind = kind
    End Sub

    Public Property Kind As SpreadsheetAnalysisKind
    Public Property Header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required
    Public Property Orientation As SpreadsheetGroupedOrientation = SpreadsheetGroupedOrientation.GroupsInColumns
    Public Property Mode As CumulativeDistributionPlotMode = CumulativeDistributionPlotMode.EmpiricalWithFittedDistribution
    Public Property Distribution As CumulativeDistributionKind = CumulativeDistributionKind.Normal
    Public Property YScale As CumulativeDistributionYScale = CumulativeDistributionYScale.Percent
    Public Property EmpiricalMethod As CumulativeDistributionEmpiricalMethod = CumulativeDistributionEmpiricalMethod.ExactEcdf
    Public Property SeparateCharts As Boolean
    Public Property ShowLegend As Boolean = True
    Public Property AllCurvesInLegend As Boolean
    Public Property ExtendEmpirical As Boolean = True
    Public Property Palette As CdfPlotPalette
    Public Property PercentilesText As String = "25; 50; 75"
    Public Property ShowPercentileLines As Boolean
    Public Property ShowPercentileLabels As Boolean = True
    Public Property PositiveGroupIndex As Integer
    Private _positiveGroupIdentity As String
    Public ReadOnly Property PositiveGroupIdentity As String
        Get
            Return _positiveGroupIdentity
        End Get
    End Property
    Public Sub BindPositiveGroup(identity As String)
        _positiveGroupIdentity = identity
    End Sub
    Public Property LowerScoresPositive As Boolean
    Public Property Alpha As Double = 0.05R
    Public Property ScoreMethod As NormalPlotScore
    Public Property ReferenceMethod As NormalPlotReference
    Public Property Ordinary As Boolean = True
    Public Property Detrended As Boolean
    Public Property DescriptiveStatistics As Boolean = True

    Public Function ReadPercentiles() As Double()
        If Not ShowPercentileLines Then Return Array.Empty(Of Double)()
        Dim result As New List(Of Double)
        For Each token In If(PercentilesText, "").Split({","c, ";"c, ChrW(9), ChrW(10), ChrW(13)}, StringSplitOptions.RemoveEmptyEntries)
            If String.IsNullOrWhiteSpace(token) Then Continue For
            Dim value As Double
            If Not Double.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, value) OrElse
                Double.IsNaN(value) OrElse value <= 0.0R OrElse value >= 100.0R Then
                Throw New ArgumentException("Enter percentiles between 0 and 100 using a decimal point.", NameOf(PercentilesText))
            End If
            If Not result.Any(Function(existing) Math.Abs(existing - value) <= 0.000000000001R) Then result.Add(value)
        Next
        If result.Count = 0 OrElse result.Count > 100 Then Throw New ArgumentException("Enter one to 100 percentile values.", NameOf(PercentilesText))
        result.Sort()
        Return result.ToArray()
    End Function

    Public Sub Validate()
        If Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), Header) OrElse
            Not [Enum].IsDefined(GetType(SpreadsheetGroupedOrientation), Orientation) Then
            Throw New ArgumentException("Invalid distribution input layout.")
        End If
        Select Case Kind
            Case SpreadsheetAnalysisKind.CumulativeDistributionPlot
                If Not [Enum].IsDefined(GetType(CumulativeDistributionPlotMode), Mode) OrElse
                    Not [Enum].IsDefined(GetType(CumulativeDistributionKind), Distribution) OrElse
                    Not [Enum].IsDefined(GetType(CumulativeDistributionYScale), YScale) OrElse
                    Not [Enum].IsDefined(GetType(CumulativeDistributionEmpiricalMethod), EmpiricalMethod) OrElse
                    Not [Enum].IsDefined(GetType(CdfPlotPalette), Palette) Then Throw New ArgumentException("Invalid cumulative distribution options.")
                ReadPercentiles()
            Case SpreadsheetAnalysisKind.RocCurve
                If Not (Alpha > 0.0R AndAlso Alpha < 1.0R) OrElse PositiveGroupIndex < 0 OrElse PositiveGroupIndex > 1 Then
                    Throw New ArgumentException("Choose the positive group and an alpha between zero and one.")
                End If
            Case SpreadsheetAnalysisKind.NormalPlot
                If Not [Enum].IsDefined(GetType(NormalPlotScore), ScoreMethod) OrElse
                    Not [Enum].IsDefined(GetType(NormalPlotReference), ReferenceMethod) OrElse
                    Not (Ordinary OrElse Detrended OrElse DescriptiveStatistics) Then
                    Throw New ArgumentException("Select at least one Normal Plot output and valid score and reference methods.")
                End If
            Case Else
                Throw New ArgumentException("Invalid distribution curve method.")
        End Select
    End Sub

    Friend Function CoreScore() As String
        Return If(ScoreMethod = NormalPlotScore.VanDerWaerden, "Van Der Waerden", ScoreMethod.ToString())
    End Function

    Friend Function CoreReference() As String
        Return If(ReferenceMethod = NormalPlotReference.RQuartiles, "R", ReferenceMethod.ToString())
    End Function
End Class

Friend NotInheritable Class DistributionCurveApplication
    Private Sub New()
    End Sub

    Friend Shared Function RunRange(input As SpreadsheetRangeData, options As DistributionCurveOptions,
                                    expected As SpreadsheetAnalysisKind, cancellation As CancellationToken) As DistributionPlotResult
        options = If(options, New DistributionCurveOptions(expected))
        options.Validate()
        Dim roc = expected = SpreadsheetAnalysisKind.RocCurve
        Dim parsed = ConfigurableGroupedNumericParser.Parse(input, New SpreadsheetGroupedParseOptions With {
            .Header = options.Header, .Orientation = options.Orientation, .MinimumGroups = If(roc, 2, 1),
            .MaximumGroups = If(roc, 2, Integer.MaxValue), .MinimumObservationsPerGroup = 1,
            .WarnOnSkippedObservations = True, .PreserveTypedCategoryIdentity = True})
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, expected, cancellation)
    End Function

    Friend Shared Function Run(input As GroupedNumericData, options As DistributionCurveOptions,
                               expected As SpreadsheetAnalysisKind, cancellation As CancellationToken) As DistributionPlotResult
        options = If(options, New DistributionCurveOptions(expected))
        If options.Kind <> expected Then Throw New ArgumentException("Incompatible distribution curve options.")
        options.Validate()
        Dim groups = input.Groups, names = input.GroupNames
        If groups.Length = 0 OrElse groups.Any(Function(g) g.Length = 0 OrElse g.Any(Function(v) Not Finite(v))) Then
            Throw New ArgumentException("Finite admitted observations are required in each group.")
        End If
        Dim plots As New List(Of OutputPlotArtifact), tables As New List(Of ResultTableOutputModel), warnings As New List(Of AnalysisWarning)
        cancellation.ThrowIfCancellationRequested()
        Select Case expected
            Case SpreadsheetAnalysisKind.CumulativeDistributionPlot
                PrepareCdf(groups, names, options, tables, plots, warnings, cancellation)
            Case SpreadsheetAnalysisKind.RocCurve
                If groups.Length <> 2 Then Throw New ArgumentException("ROC requires exactly two admitted groups.")
                PrepareRoc(groups, RocInputClass.Capture(input, options.Orientation), options, tables, plots, warnings, cancellation)
            Case SpreadsheetAnalysisKind.NormalPlot
                PrepareNormal(groups, names, SourcedGroupedNumericData.SourcesOf(input), options, plots, warnings, cancellation)
                If Not options.DescriptiveStatistics Then
                    tables.Add(Table("Normal Q-Q samples", {"Group", "N", "Normal scores", "Reference method"},
                        groups.Select(Function(values, index) New Object() {names(index), values.Length, options.CoreScore(), options.CoreReference()}).ToList()))
                End If
        End Select
        If options.DescriptiveStatistics AndAlso expected <> SpreadsheetAnalysisKind.CumulativeDistributionPlot Then
            Dim summary = AssumptionReportPolicy.Build(New AssumptionReportInput(groups, names, SourcedGroupedNumericData.SourcesOf(input)),
                                                        New AssumptionReportOptions(AssumptionReportKind.Descriptive), cancellation)
            summary.ThrowIfFailed()
            tables.AddRange(summary.Tables.Select(Function(t) t.ToLegacyTable().ToOutputModel()))
        End If
        Return New DistributionPlotResult(expected, tables, plots, warnings)
    End Function

    Private Shared Sub PrepareCdf(groups As Double()(), names As String(), options As DistributionCurveOptions,
                                 tables As List(Of ResultTableOutputModel), plots As List(Of OutputPlotArtifact),
                                 warnings As List(Of AnalysisWarning), cancellation As CancellationToken)
        Dim coreOptions As New CumulativeDistributionPlotOptions With {
            .Mode = options.Mode, .YScale = options.YScale, .Distribution = options.Distribution,
            .EmpiricalMethod = options.EmpiricalMethod, .Percentiles = options.ReadPercentiles()}
        Dim results(groups.Length - 1) As CumulativeDistributionPlotResult
        Dim fitRows As New List(Of Object()), percentileRows As New List(Of Object())
        For i = 0 To groups.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim prepared = CumulativeDistributionPlotCore.Compute(groups(i), names(i), coreOptions)
            results(i) = prepared
            If prepared.Fit IsNot Nothing Then
                Dim fit = prepared.Fit
                If fit.Succeeded Then
                    Dim parameterNames = fit.ParameterNames, values = fit.ParameterValues
                    For j = 0 To parameterNames.Length - 1
                        fitRows.Add({names(i), parameterNames(j), values(j)})
                    Next
                Else
                    warnings.Add(New AnalysisWarning("cdf.fit-unavailable", fit.Message, names(i)))
                End If
            End If
            For Each percentile In prepared.Percentiles
                percentileRows.Add({names(i), percentile.Percent, percentile.XValue})
            Next
        Next
        tables.Add(Table("CDF sample support", {"Group", "N", "Minimum", "Maximum"},
            results.Select(Function(item, index) New Object() {names(index), item.ValidCount, item.Minimum, item.Maximum}).ToList()))
        If fitRows.Count > 0 Then tables.Add(Table("CDF fitted parameters", {"Group", "Parameter", "Estimate"}, fitRows))
        If percentileRows.Count > 0 Then tables.Add(Table("CDF percentiles", {"Group", "Percentile", "Value"}, percentileRows))
        If options.SeparateCharts Then
            For i = 0 To results.Length - 1
                Dim index = i
                AddPlot(plots, warnings, "cdf-" & IndexKey(i), "cdf-curve", "Cumulative distribution", cancellation,
                        Function() DistributionCurveProjection.Cdf("cdf-" & IndexKey(index), {results(index)}, {names(index)}, {index}, options, cancellation))
            Next
        Else
            AddPlot(plots, warnings, "cdf-overlay", "cdf-curve", "Cumulative distribution", cancellation,
                    Function() DistributionCurveProjection.Cdf("cdf-overlay", results, names, Enumerable.Range(0, groups.Length).ToArray(), options, cancellation))
        End If
    End Sub

    Private Shared Sub PrepareRoc(groups As Double()(), classes As IReadOnlyList(Of RocInputClass), options As DistributionCurveOptions,
                                 tables As List(Of ResultTableOutputModel), plots As List(Of OutputPlotArtifact),
                                 warnings As List(Of AnalysisWarning), cancellation As CancellationToken)
        Dim positive = options.PositiveGroupIndex, negative = 1 - positive
        Dim positiveClass = classes(positive), negativeClass = classes(negative)
        If options.PositiveGroupIdentity IsNot Nothing AndAlso
            Not String.Equals(options.PositiveGroupIdentity, positiveClass.Identity, StringComparison.Ordinal) Then
            Throw New ArgumentException("The selected ROC positive class does not match the admitted source.")
        End If
        Dim classified = {groups(positive), groups(negative)}
        If options.LowerScoresPositive Then classified = classified.Select(Function(g) g.Select(Function(x) -x).ToArray()).ToArray()
        Dim result = RocDataCore.ComputeForWorksheet(classified, options.Alpha)
        cancellation.ThrowIfCancellationRequested()
        Dim summary As New List(Of Object()) From {
            New Object() {"Positive class", positiveClass.Name},
            New Object() {"Positive source", positiveClass.Source},
            New Object() {"Negative class", negativeClass.Name},
            New Object() {"Negative source", negativeClass.Source},
            New Object() {"Score direction", If(options.LowerScoresPositive, "Lower scores", "Higher scores")},
            New Object() {"Decision rule", RocScoreRule(options.LowerScoresPositive)},
            New Object() {"Wilcoxon AUC", result.Auc},
            New Object() {"DeLong " & If(result.DeLongInterval?.CIlabel, "confidence interval"), IntervalText(result.DeLongInterval)},
            New Object() {"DeLong Standard error", If(result.DeLongInterval Is Nothing, Nothing, Cell(result.DeLongStandardError))},
            New Object() {"Hanley–McNeil " & result.Interval.CIlabel, IntervalText(result.Interval)},
            New Object() {"Hanley–McNeil Standard error", Cell(result.StandardError)},
            New Object() {"Two-sided p-value (AUC different from 0.5)", Cell(result.PValue)}}
        tables.Add(Table("", {"Receiver Operating Characteristic (ROC) Curve", ""}, summary, True))
        If result.DeLongInterval Is Nothing Then
            warnings.Add(New AnalysisWarning("roc.delong-unavailable", "DeLong uncertainty requires at least two observations in each class.", "roc-curve"))
        End If
        Dim roc As New RocPlotSeriesData(result), cutoffs = roc.Cutoffs, sensitivity = roc.Y, specificity = roc.Specificity
        If cutoffs.Any(Function(value) Not Finite(value)) Then
            warnings.Add(New AnalysisWarning("roc.cutoff-unavailable", "The terminal cutoff is outside the finite score range. The zero-positive endpoint remains available.", "roc-curve"))
        End If
        Dim cutoffRows As New List(Of Object())
        For i = 0 To cutoffs.Length - 1
            cancellation.ThrowIfCancellationRequested()
            cutoffRows.Add({Cell(If(options.LowerScoresPositive, -cutoffs(i), cutoffs(i))), sensitivity(i + 1), specificity(i)})
        Next
        tables.Add(Table("", {"Cut-Off", "Sensitivity", "Specificity"}, cutoffRows))
        AddPlot(plots, warnings, "roc", "roc-curve", "ROC curve", cancellation,
                Function() DistributionCurveProjection.Roc("roc", roc, positive, positiveClass.Name, positiveClass.Source,
                    negativeClass.Name, negativeClass.Source, options.LowerScoresPositive, cancellation))
    End Sub

    Friend Shared Function RocScoreRule(lowerScores As Boolean) As String
        Return If(lowerScores, "score ≤ c → positive; score > c → negative", "score ≥ c → positive; score < c → negative")
    End Function

    Private Shared Sub PrepareNormal(groups As Double()(), names As String(), sources As IReadOnlyList(Of UnivariateObservationSource),
                                    options As DistributionCurveOptions, plots As List(Of OutputPlotArtifact),
                                    warnings As List(Of AnalysisWarning), cancellation As CancellationToken)
        If Not (options.Ordinary OrElse options.Detrended) Then Return
        Dim groupSources = sources.ToLookup(Function(s) s.GroupIndex)
        For i = 0 To groups.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim groupIndex = i, values = groups(i), label = names(i)
            Dim groupId = IndexKey(i)
            Dim qq As NormalPlotSeriesData = Nothing
            Dim reason = ""
            If values.Length < 2 OrElse values.All(Function(x) x = values(0)) Then
                reason = "Normal Q-Q requires at least two distinct observations."
            ElseIf values.Length > ChartDocument.MaximumPoints - 2 Then
                reason = "The complete Normal Q-Q curve exceeds the chart point capacity."
            Else
                Try
                    qq = NormalPlotSeriesData.Compute(values, options.CoreScore(), options.CoreReference())
                Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException
                    reason = ex.Message
                End Try
            End If
            If options.Ordinary Then
                Dim id = "qq-" & groupId
                AddPlot(plots, warnings, id, "normal-qq", "Normal Q-Q Plot", cancellation,
                        Function() DistributionCurveProjection.Normal(id, label, groupId, qq, groupSources(groupIndex), False, reason, cancellation))
            End If
            If options.Detrended Then
                Dim id = "qq-detrended-" & groupId
                AddPlot(plots, warnings, id, "detrended-normal-qq", "Detrended Normal Q-Q Plot", cancellation,
                        Function() DistributionCurveProjection.Normal(id, label, groupId, qq, groupSources(groupIndex), True, reason, cancellation))
            End If
        Next
    End Sub

    Private Shared Function Cell(value As Double) As Object
        Return If(Finite(value), CType(value, Object), Nothing)
    End Function

    Private Shared Function IntervalText(interval As ConfidenceIntervalResult) As String
        If interval Is Nothing OrElse Not Finite(interval.LowerLimit) OrElse Not Finite(interval.UpperLimit) Then Return "Unavailable"
        Return interval.strConfidenceInterval(CIformat.LL_to_UL)
    End Function

    Private Shared Function Table(title As String, headers As String(), rows As IReadOnlyList(Of Object()),
                                  Optional rocSummary As Boolean = False) As ResultTableOutputModel
        Dim report As New ResultTable
        Dim values(rows.Count - 1, headers.Length - 1) As Object
        For r = 0 To rows.Count - 1
            For c = 0 To headers.Length - 1
                values(r, c) = rows(r)(c)
            Next
        Next
        If title.Length > 0 Then report.AddTitle(title)
        report.AddHeaderTopRow(headers)
        report.SetBody(values)
        If rocSummary Then report.AddPvalueCellToFormat(rows.Count, 2)
        Return report.ToOutputModel()
    End Function

    Private Shared Sub AddPlot(plots As List(Of OutputPlotArtifact), warnings As List(Of AnalysisWarning), id As String,
                              reference As String, caption As String, cancellation As CancellationToken, project As Func(Of ChartDescription))
        Dim data As OutputPlotData
        Dim chart As ChartDescription
        Try
            chart = project()
            data = OutputPlotData.FromPreparedXY(chart, cancellation)
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is FormatException OrElse TypeOf ex Is ArithmeticException
            Dim code = If(TypeOf ex Is ChartContractException AndAlso DirectCast(ex, ChartContractException).Code = "chart.resource-limit",
                          ChartAvailability.TransportUnavailable, ChartAvailability.InvalidData)
            chart = DistributionCurveProjection.Unavailable(id, reference, caption, ex.Message, code)
            data = OutputPlotData.FromPreparedXY(chart, cancellation)
        End Try
        If Not data.Available Then
            warnings.Add(New AnalysisWarning("distribution.curve-unavailable", data.Diagnostic, reference))
        End If
        plots.Add(New OutputPlotArtifact(id, reference, chart.Purpose, data, chart.Caption, chart.Description))
    End Sub

    Friend Shared Function IndexKey(index As Integer) As String
        Return index.ToString(CultureInfo.InvariantCulture)
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class
