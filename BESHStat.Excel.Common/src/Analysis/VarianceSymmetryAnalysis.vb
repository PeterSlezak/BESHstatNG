Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public NotInheritable Class HomogeneityAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional methods As HomogeneityMethods = HomogeneityMethods.All,
                   Optional includeCochranC As Boolean = False, Optional alpha As Double = 0.05R,
                   Optional includeDescriptive As Boolean = True, Optional includeBoxPlot As Boolean = True,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Auto,
                   Optional orientation As SpreadsheetGroupedOrientation = SpreadsheetGroupedOrientation.GroupsInColumns,
                   Optional categoryColumnIndex As Integer = 0, Optional valueColumnIndex As Integer = 1)
        If (CInt(methods) And Not CInt(HomogeneityMethods.All)) <> 0 Then Throw New ArgumentOutOfRangeException(NameOf(methods))
        If includeCochranC AndAlso Not (alpha >= 0.000001R AndAlso alpha <= 0.5R) Then
            Throw New ArgumentOutOfRangeException(NameOf(alpha), "Cochran C requires an alpha from 0.000001 through 0.5.")
        End If
        VarianceSymmetryPreparation.ValidateLayout(header, orientation, categoryColumnIndex, valueColumnIndex)
        Me.Methods = methods
        Me.IncludeCochranC = includeCochranC
        Me.Alpha = If(includeCochranC, alpha, 0.05R)
        Me.IncludeDescriptive = includeDescriptive
        Me.IncludeBoxPlot = includeBoxPlot
        Me.Header = header
        Me.Orientation = orientation
        Me.CategoryColumnIndex = If(orientation = SpreadsheetGroupedOrientation.LongFormat, categoryColumnIndex, 0)
        Me.ValueColumnIndex = If(orientation = SpreadsheetGroupedOrientation.LongFormat, valueColumnIndex, 1)
    End Sub

    Public ReadOnly Property Methods As HomogeneityMethods
    Public ReadOnly Property IncludeCochranC As Boolean
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property IncludeBoxPlot As Boolean
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property Orientation As SpreadsheetGroupedOrientation
    Public ReadOnly Property CategoryColumnIndex As Integer
    Public ReadOnly Property ValueColumnIndex As Integer
End Class

Public NotInheritable Class SymmetryAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional method As AssumptionSymmetryMethod = AssumptionSymmetryMethod.MiaoGelGastwirth,
                   Optional includeDescriptive As Boolean = True, Optional includeSymmetryPlot As Boolean = True,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Auto,
                   Optional orientation As SpreadsheetGroupedOrientation = SpreadsheetGroupedOrientation.GroupsInColumns,
                   Optional categoryColumnIndex As Integer = 0, Optional valueColumnIndex As Integer = 1)
        If Not [Enum].IsDefined(GetType(AssumptionSymmetryMethod), method) Then Throw New ArgumentOutOfRangeException(NameOf(method))
        VarianceSymmetryPreparation.ValidateLayout(header, orientation, categoryColumnIndex, valueColumnIndex)
        Me.Method = method
        Me.IncludeDescriptive = includeDescriptive
        Me.IncludeSymmetryPlot = includeSymmetryPlot
        Me.Header = header
        Me.Orientation = orientation
        Me.CategoryColumnIndex = If(orientation = SpreadsheetGroupedOrientation.LongFormat, categoryColumnIndex, 0)
        Me.ValueColumnIndex = If(orientation = SpreadsheetGroupedOrientation.LongFormat, valueColumnIndex, 1)
    End Sub

    Public ReadOnly Property Method As AssumptionSymmetryMethod
    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property IncludeSymmetryPlot As Boolean
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property Orientation As SpreadsheetGroupedOrientation
    Public ReadOnly Property CategoryColumnIndex As Integer
    Public ReadOnly Property ValueColumnIndex As Integer
End Class

Public NotInheritable Class AssumptionAnalysisResult
    Friend Sub New(input As AssumptionReportInput, options As SpreadsheetAnalysisOptions, report As AssumptionReportResult,
                   tables As List(Of AnalysisTableArtifact), plots As List(Of OutputPlotArtifact), warnings As List(Of AnalysisWarning))
        Me.Input = input
        Me.Options = options
        Me.Report = report
        Me.Tables = tables.AsReadOnly()
        Me.PlotArtifacts = plots.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
    End Sub

    Public ReadOnly Property Input As AssumptionReportInput
    Public ReadOnly Property Options As SpreadsheetAnalysisOptions
    Public ReadOnly Property Report As AssumptionReportResult
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property PlotArtifacts As IReadOnlyList(Of OutputPlotArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

Public NotInheritable Class HomogeneityApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Run(input As SpreadsheetRangeData, Optional options As HomogeneityAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As AssumptionAnalysisResult
        Dim selected = If(options, New HomogeneityAnalysisOptions())
        Dim issues As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim admitted = VarianceSymmetryPreparation.Parse(input, selected.Header, selected.Orientation,
            selected.CategoryColumnIndex, selected.ValueColumnIndex, cancellation, issues)
        Return Prepare(admitted, selected, issues, cancellation)
    End Function

    Public Shared Function Run(input As GroupedNumericData, Optional options As HomogeneityAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As AssumptionAnalysisResult
        Return Prepare(VarianceSymmetryPreparation.FromGrouped(input), If(options, New HomogeneityAnalysisOptions()),
                       Array.Empty(Of SpreadsheetValidationIssue)(), cancellation)
    End Function

    Private Shared Function Prepare(input As AssumptionReportInput, options As HomogeneityAnalysisOptions,
                                    issues As IEnumerable(Of SpreadsheetValidationIssue), token As CancellationToken) As AssumptionAnalysisResult
        token.ThrowIfCancellationRequested()
        If options.Methods = HomogeneityMethods.None AndAlso Not options.IncludeCochranC AndAlso
            Not options.IncludeDescriptive AndAlso Not options.IncludeBoxPlot Then
            Throw New ArgumentException("Select at least one variance test or report supplement.", NameOf(options))
        End If
        Dim cochran = If(options.IncludeCochranC, New CochranCOptions(variancePlot:=True), Nothing)
        Dim reportOptions As New AssumptionReportOptions(AssumptionReportKind.Homogeneity, cochran,
            alpha:=CDec(options.Alpha), homogeneity:=options.Methods, descriptive:=options.IncludeDescriptive,
            boxSummary:=options.IncludeBoxPlot)
        Dim report = AssumptionReportPolicy.BuildPortableVarianceOrSymmetry(input, reportOptions, token)
        report.ThrowIfFailed()
        Dim tables = report.Tables.Select(Function(table, index) table.ToArtifact(index)).ToList()
        Dim warnings = VarianceSymmetryPreparation.Warnings(issues, report)
        Dim plots As New List(Of OutputPlotArtifact)
        If options.IncludeBoxPlot Then AddBox(input, tables, plots, warnings, token)
        If report.CochranC IsNot Nothing AndAlso report.CochranC.Plot IsNot Nothing Then
            Dim plot = report.CochranC.Plot
            plots.Add(New OutputPlotArtifact("plot-cochran", "cochran-variance", "Cochran variance plot data",
                OutputPlotData.FromCochran(plot).WithSources(input.Sources), plot.Title, plot.AccessibleDescription()))
        End If
        If tables.Count = 0 Then Throw New ArgumentException("The selected supplements produced no writable report.", NameOf(options))
        token.ThrowIfCancellationRequested()
        Return New AssumptionAnalysisResult(input, options, report, tables, plots, warnings)
    End Function

    Private Shared Sub AddBox(input As AssumptionReportInput, tables As List(Of AnalysisTableArtifact),
                              plots As List(Of OutputPlotArtifact), warnings As List(Of AnalysisWarning), token As CancellationToken)
        Try
            Dim box = AssumptionReportPolicy.PrepareDescriptiveBox(input, token)
            Dim groups = box.Groups
            Dim summary = AssumptionReportPolicy.BoxSummary(input.Names,
                groups.Select(Function(g) g.Aggregate.LQuartile).ToArray(),
                groups.Select(Function(g) g.Aggregate.Median).ToArray(),
                groups.Select(Function(g) g.Aggregate.UQuartile).ToArray(),
                groups.Select(Function(g) CLng(g.Aggregate.SmallOutliers.Length)).ToArray(),
                groups.Select(Function(g) CLng(g.Aggregate.LargeOutliers.Length)).ToArray())
            tables.Add(summary.ToArtifact(tables.Count))
            plots.Add(New OutputPlotArtifact("plot-box", "grouped-box", "Box plot geometry",
                OutputPlotData.FromBox(box).WithSources(input.Sources), "Box plot", "Descriptive quartiles, whiskers and Tukey outliers."))
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException
            warnings.Add(New AnalysisWarning("ASSUMPTION_BOX_UNAVAILABLE", "The descriptive box summary or geometry is unavailable.", "options.box"))
        End Try
    End Sub
End Class

Public NotInheritable Class SymmetryApplicationService
    Private Const MaximumPlots As Integer = 20

    Private Sub New()
    End Sub

    Public Shared Function Run(input As SpreadsheetRangeData, Optional options As SymmetryAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As AssumptionAnalysisResult
        Dim selected = If(options, New SymmetryAnalysisOptions())
        Dim issues As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim admitted = VarianceSymmetryPreparation.Parse(input, selected.Header, selected.Orientation,
            selected.CategoryColumnIndex, selected.ValueColumnIndex, cancellation, issues)
        Return Prepare(admitted, selected, issues, cancellation)
    End Function

    Public Shared Function Run(input As GroupedNumericData, Optional options As SymmetryAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As AssumptionAnalysisResult
        Return Prepare(VarianceSymmetryPreparation.FromGrouped(input), If(options, New SymmetryAnalysisOptions()),
                       Array.Empty(Of SpreadsheetValidationIssue)(), cancellation)
    End Function

    Private Shared Function Prepare(input As AssumptionReportInput, options As SymmetryAnalysisOptions,
                                    issues As IEnumerable(Of SpreadsheetValidationIssue), token As CancellationToken) As AssumptionAnalysisResult
        Dim reportOptions As New AssumptionReportOptions(AssumptionReportKind.Symmetry,
            symmetry:=options.Method, descriptive:=options.IncludeDescriptive)
        Dim report = AssumptionReportPolicy.BuildPortableVarianceOrSymmetry(input, reportOptions, token)
        report.ThrowIfFailed()
        Dim tables = report.Tables.Select(Function(table, index) table.ToArtifact(index)).ToList()
        Dim warnings = VarianceSymmetryPreparation.Warnings(issues, report)
        Dim plots As New List(Of OutputPlotArtifact)
        If options.IncludeSymmetryPlot Then
            Dim groups = input.Groups
            Dim names = input.Names
            Dim primary = tables(0).Model.Values
            If groups.Length > MaximumPlots Then
                warnings.Add(New AnalysisWarning("SYMMETRY_PLOT_QUOTA", "Symmetry geometry is omitted above 20 groups. All reports are retained.", "plots"))
            Else
                For g = 0 To groups.Length - 1
                    token.ThrowIfCancellationRequested()
                    Dim index = g
                    Dim spec = SymmetryPlotSpec.Build(g, names(g), groups(g), options.Method,
                        input.Sources.Where(Function(source) source.GroupIndex = index), token).
                        WithInference(SymmetryInference.FromReportCells(primary(2, g + 1), primary(3, g + 1)))
                    plots.Add(New OutputPlotArtifact("plot-symmetry-" & spec.GroupId, "symmetry", "Paired tail distances",
                        OutputPlotData.FromSymmetry(spec), spec.GroupLabel,
                        If(spec.Available, "Upper distances on X and lower distances on Y. The equality line is descriptive.", spec.Diagnostic)))
                Next
            End If
        End If
        token.ThrowIfCancellationRequested()
        Return New AssumptionAnalysisResult(input, options, report, tables, plots, warnings)
    End Function
End Class

Friend NotInheritable Class VarianceSymmetryPreparation
    Private Sub New()
    End Sub

    Friend Shared Sub ValidateLayout(header As SpreadsheetHeaderMode, orientation As SpreadsheetGroupedOrientation,
                                    categoryColumnIndex As Integer, valueColumnIndex As Integer)
        If Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), header) Then Throw New ArgumentOutOfRangeException(NameOf(header))
        If Not [Enum].IsDefined(GetType(SpreadsheetGroupedOrientation), orientation) Then Throw New ArgumentOutOfRangeException(NameOf(orientation))
        If orientation = SpreadsheetGroupedOrientation.LongFormat AndAlso
            (categoryColumnIndex < 0 OrElse valueColumnIndex < 0 OrElse categoryColumnIndex = valueColumnIndex) Then
            Throw New ArgumentException("Long format requires distinct category and response columns.")
        End If
    End Sub

    Friend Shared Function Parse(input As SpreadsheetRangeData, header As SpreadsheetHeaderMode, orientation As SpreadsheetGroupedOrientation,
                                 category As Integer, value As Integer, token As CancellationToken,
                                 ByRef issues As IReadOnlyList(Of SpreadsheetValidationIssue)) As AssumptionReportInput
        token.ThrowIfCancellationRequested()
        Dim parsed = ConfigurableGroupedNumericParser.Parse(input, New SpreadsheetGroupedParseOptions With {
            .Header = header, .Orientation = orientation, .CategoryColumnIndex = category, .ValueColumnIndex = value,
            .MinimumGroups = 1, .MinimumObservationsPerGroup = 1, .PreserveTypedCategoryIdentity = True})
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        NormalityApplicationService.VerifyEvaluatedObservations(input, parsed.Data, parsed.ObservationSources, parsed)
        issues = parsed.Validation.Issues
        Return New AssumptionReportInput(parsed.Data.Groups, parsed.Data.GroupNames, parsed.ObservationSources)
    End Function

    Friend Shared Function FromGrouped(input As GroupedNumericData) As AssumptionReportInput
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        Dim sources = SourcedGroupedNumericData.SourcesOf(input)
        Dim ordinals As New HashSet(Of (Integer, Integer))
        Dim cells As New HashSet(Of (String, String, Integer, Integer))
        For Each source In sources
            If source Is Nothing OrElse Not ordinals.Add((source.GroupIndex, source.ObservationIndex)) OrElse
                source.SelectedRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse source.SelectedColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse
                source.WorksheetRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse source.WorksheetColumn > SpreadsheetRangeAddress.ExcelMaxColumns Then
                Throw New ArgumentException("Invalid or duplicate observation provenance.", NameOf(input))
            End If
            If source.WorksheetRow > 0 AndAlso source.WorksheetColumn > 0 AndAlso
                Not cells.Add((source.WorkbookId, If(source.WorksheetId.Length > 0, source.WorksheetId, source.WorksheetName),
                               source.WorksheetRow, source.WorksheetColumn)) Then
                Throw New ArgumentException("Two observations refer to the same worksheet cell.", NameOf(input))
            End If
        Next
        Return New AssumptionReportInput(input.Groups, input.GroupNames, sources)
    End Function

    Friend Shared Function Warnings(issues As IEnumerable(Of SpreadsheetValidationIssue), report As AssumptionReportResult) As List(Of AnalysisWarning)
        Return issues.Concat(report.Validation.Issues).Select(
            Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()
    End Function
End Class
