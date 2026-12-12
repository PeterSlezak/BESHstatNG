Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core

''' <summary>Exact integer denominator and its event meaning. The rate is a projection, never inference.</summary>
Public NotInheritable Class CategoricalRate
    Friend Sub New(name As String, responders As Integer, total As Integer)
        Me.Name = name : Me.Responders = responders : Me.Total = total
    End Sub
    Public ReadOnly Property Name As String
    Public ReadOnly Property Responders As Integer
    Public ReadOnly Property Total As Integer
    Public ReadOnly Property Value As Double
        Get
            Return CDbl(Responders) / Total
        End Get
    End Property
End Class

Public NotInheritable Class PreparedProportionsInput
    Inherits SpreadsheetAnalysisInput
    Friend Sub New(request As ProportionsRequest, validation As SpreadsheetValidationReport)
        Me.Request = request : Me.Validation = validation
        Dim rates As New List(Of CategoricalRate)
        If request IsNot Nothing Then
            If request.Mode = ProportionsMode.Paired Then
                rates.Add(New CategoricalRate("first condition marginal responders", request.Responders1 + request.Both, request.Total1))
                rates.Add(New CategoricalRate("second condition marginal responders", request.Responders2 + request.Both, request.Total1))
            Else
                rates.Add(New CategoricalRate("sample 1 responders", request.Responders1, request.Total1))
                If request.Mode = ProportionsMode.Independent Then rates.Add(New CategoricalRate("sample 2 responders", request.Responders2, request.Total2))
            End If
        End If
        Me.Rates = Array.AsReadOnly(rates.ToArray())
    End Sub
    Public ReadOnly Property Request As ProportionsRequest
    Public ReadOnly Property Rates As IReadOnlyList(Of CategoricalRate)
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property Contrast As String
        Get
            If Request.Mode = ProportionsMode.SingleSample Then Return "response proportion; historical two-sided binomial null 0.5"
            If Request.Mode = ProportionsMode.Independent AndAlso Request.Hypothesis <> IndependentProportionsHypothesis.Superiority Then Return "experimental minus control (sample 2 minus sample 1)"
            Return "first minus second"
        End Get
    End Property
End Class

''' <summary>Copied selected report options; no mutable option instance escapes.</summary>
Public NotInheritable Class CategoricalReportOptionsSnapshot
    Friend Sub New(options As TwoByTwoReportOptions)
        Method = "TwoByTwo" : Alpha = options.Alpha
        Fisher = options.Fisher : ChiSquare = options.ChiSquare : Association = options.Association
        Liddell = options.Liddell : OddsRatio = options.OddsRatio : RiskRatio = options.RiskRatio
    End Sub
    Friend Sub New(options As RxCReportOptions)
        Method = "RxC" : Alpha = options.Alpha
        Nominal = options.Nominal : Exact = options.Exact : Ordinal = options.Ordinal : Trend = options.Trend
    End Sub
    Public ReadOnly Property Method As String
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Fisher As Boolean
    Public ReadOnly Property ChiSquare As Boolean
    Public ReadOnly Property Association As Boolean
    Public ReadOnly Property Liddell As Boolean
    Public ReadOnly Property OddsRatio As Boolean
    Public ReadOnly Property RiskRatio As Boolean
    Public ReadOnly Property Nominal As Boolean
    Public ReadOnly Property Exact As Boolean
    Public ReadOnly Property Ordinal As Boolean
    Public ReadOnly Property Trend As Boolean
    Friend Function TwoByTwo() As TwoByTwoReportOptions
        Return New TwoByTwoReportOptions With {.Alpha = Alpha, .Fisher = Fisher, .ChiSquare = ChiSquare, .Association = Association,
            .Liddell = Liddell, .OddsRatio = OddsRatio, .RiskRatio = RiskRatio}
    End Function
    Friend Function RxC() As RxCReportOptions
        Return New RxCReportOptions With {.Alpha = Alpha, .Nominal = Nominal, .Exact = Exact, .Ordinal = Ordinal, .Trend = Trend}
    End Function
End Class

Public NotInheritable Class CategoricalProbabilityCell
    Friend Sub New(table As Integer, row As Integer, column As Integer, raw As Object, inferenceAvailable As Boolean)
        TableIndex = table : BodyRow = row : BodyColumn = column : RawValue = raw
        If TypeOf raw Is Double Then
            Dim n = CDbl(raw)
            Available = inferenceAvailable AndAlso Not Double.IsNaN(n) AndAlso Not Double.IsInfinity(n) AndAlso n >= 0 AndAlso n <= 1
            If Available Then Value = n
        End If
    End Sub
    Public ReadOnly Property TableIndex As Integer
    Public ReadOnly Property BodyRow As Integer
    Public ReadOnly Property BodyColumn As Integer
    Public ReadOnly Property RawValue As Object
    Public ReadOnly Property Available As Boolean
    Public ReadOnly Property Value As Double?
End Class

''' <summary>One actual report owner execution, retained with its exact immutable input and typed formatting metadata.</summary>
Public NotInheritable Class PreparedCategoricalReport
    Friend Sub New(contingency As PreparedContingencyInput, proportions As PreparedProportionsInput,
                   options As CategoricalReportOptionsSnapshot, report As ContingencyReportResult)
        Me.Contingency = contingency : Me.Proportions = proportions : Me.Options = options : Me.Report = report
        Dim pearsonIndex = -1
        If contingency IsNot Nothing Then
            Dim rowTotals = contingency.Table.RowTotals, columnTotals = contingency.Table.ColumnTotals
            EffectiveDegreesOfFreedom = (rowTotals.Count(Function(n) n > 0) - 1) * (columnTotals.Count(Function(n) n > 0) - 1)
            If options IsNot Nothing Then
                If options.Method = "RxC" Then
                    pearsonIndex = 1
                ElseIf options.ChiSquare OrElse options.Association Then
                    pearsonIndex = 1 + If(options.Fisher AndAlso contingency.Table.GrandTotal <= 1000, 1, 0)
                End If
            End If
            PearsonAvailable = report.Success AndAlso pearsonIndex >= 0 AndAlso EffectiveDegreesOfFreedom > 0
            SmallExpectedCounts = rowTotals.Any(Function(r) r > 0 AndAlso columnTotals.Any(Function(c) c > 0 AndAlso r * c < 5L * contingency.Table.GrandTotal))
        End If
        Dim artifacts As New List(Of AnalysisTableArtifact), probabilities As New List(Of CategoricalProbabilityCell)
        For i = 0 To report.Tables.Count - 1
            Dim semantic = report.Tables(i), model = semantic.ToCoreTable().ToOutputModel(), body = semantic.Body
            artifacts.Add(semantic.ToArtifact(i))
            Dim roles As New HashSet(Of Tuple(Of Integer, Integer))
            For Each c In model.PvalueColumns
                For r = 1 To body.GetLength(0) : roles.Add(Tuple.Create(r, c)) : Next
            Next
            For Each cell In model.PvalueCells : roles.Add(Tuple.Create(cell.BodyRow, cell.BodyColumn)) : Next
            For Each cell In roles.OrderBy(Function(c) c.Item1).ThenBy(Function(c) c.Item2)
                probabilities.Add(New CategoricalProbabilityCell(i, cell.Item1, cell.Item2, body(cell.Item1 - 1, cell.Item2 - 1), i <> pearsonIndex OrElse PearsonAvailable))
            Next
        Next
        Tables = Array.AsReadOnly(artifacts.ToArray()) : Me.Probabilities = Array.AsReadOnly(probabilities.ToArray())
        Dim issues As New List(Of SpreadsheetValidationIssue)(report.Validation.Issues)
        If contingency IsNot Nothing Then
            issues.AddRange(contingency.Validation.Issues)
            If pearsonIndex >= 0 AndAlso EffectiveDegreesOfFreedom = 0 Then issues.Add(New SpreadsheetValidationIssue("categorical.pearson-unavailable", SpreadsheetValidationSeverity.Warning, "Effective nonzero margins leave no Pearson degrees of freedom; historical table cells are retained without claiming reliable inference.", "analysis.pearson"))
            If SmallExpectedCounts Then issues.Add(New SpreadsheetValidationIssue("categorical.small-expected", SpreadsheetValidationSeverity.Warning, "Some effective expected counts are below five; asymptotic inference requires qualification.", "analysis.pearson"))
        End If
        For Each p In probabilities.Where(Function(v) Not v.Available)
            issues.Add(New SpreadsheetValidationIssue("categorical.probability-unavailable", SpreadsheetValidationSeverity.Warning, "The report owner retained an unavailable or nonfinite probability; no numeric probability is fabricated.", "tables[" & p.TableIndex.ToString(Globalization.CultureInfo.InvariantCulture) & "]"))
        Next
        UnavailableMetrics = Array.AsReadOnly(report.Metrics.Where(Function(m) Double.IsNaN(m.Value) OrElse Double.IsInfinity(m.Value)).ToArray())
        If UnavailableMetrics.Count > 0 Then issues.Add(New SpreadsheetValidationIssue("categorical.metric-unavailable", SpreadsheetValidationSeverity.Warning, "Some raw owner metrics are nonfinite; historical cells and full-precision values are retained without claiming an available numeric interval.", "analysis.metrics"))
        Validation = New SpreadsheetValidationReport(issues)
    End Sub
    Public ReadOnly Property Contingency As PreparedContingencyInput
    Public ReadOnly Property Proportions As PreparedProportionsInput
    Public ReadOnly Property Options As CategoricalReportOptionsSnapshot
    Public ReadOnly Property Report As ContingencyReportResult
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Probabilities As IReadOnlyList(Of CategoricalProbabilityCell)
    Public ReadOnly Property UnavailableMetrics As IReadOnlyList(Of AnalysisMetricArtifact)
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property EffectiveDegreesOfFreedom As Integer
    Public ReadOnly Property PearsonAvailable As Boolean
    Public ReadOnly Property SmallExpectedCounts As Boolean
    Public ReadOnly Property Success As Boolean
        Get
            Return Report.Success AndAlso Validation.IsValid
        End Get
    End Property
End Class

Public NotInheritable Class CategoricalReportPreparation
    Private Sub New()
    End Sub
    Private Shared Function Refusal(code As String) As ContingencyReportResult
        Return New ContingencyReportResult(Array.Empty(Of ContingencySemanticTable)(), {ContingencyInputPolicy.ErrorIssue(code, "Validated categorical input and explicit report options are required.", "categorical")})
    End Function
    Public Shared Function TwoByTwo(input As PreparedContingencyInput, options As TwoByTwoReportOptions) As PreparedCategoricalReport
        Dim snapshot = If(options Is Nothing, Nothing, New CategoricalReportOptionsSnapshot(options))
        Dim report = If(input Is Nothing OrElse snapshot Is Nothing, Refusal("categorical.input"), ContingencyReportPolicy.TwoByTwo(input.Selection, snapshot.TwoByTwo()))
        Return New PreparedCategoricalReport(input, Nothing, snapshot, report)
    End Function
    Public Shared Function RxC(input As PreparedContingencyInput, options As RxCReportOptions) As PreparedCategoricalReport
        Dim snapshot = If(options Is Nothing, Nothing, New CategoricalReportOptionsSnapshot(options))
        Dim report = If(input Is Nothing OrElse snapshot Is Nothing, Refusal("categorical.input"), ContingencyReportPolicy.RxC(input.Selection, snapshot.RxC()))
        Return New PreparedCategoricalReport(input, Nothing, snapshot, report)
    End Function
    Public Shared Function PrepareProportions(mode As ProportionsMode, hypothesis As IndependentProportionsHypothesis,
                                             n1 As Double, r1 As Double, n2 As Double, r2 As Double, both As Double,
                                             alpha As Double, margin As Double) As SpreadsheetTypedParseResult(Of PreparedProportionsInput)
        Dim parsed = ProportionsInputPolicy.Validate(mode, hypothesis, n1, r1, n2, r2, both, alpha, margin)
        Return New SpreadsheetTypedParseResult(Of PreparedProportionsInput)(If(parsed.Success, New PreparedProportionsInput(parsed.Data, parsed.Validation), Nothing), parsed.Validation)
    End Function
    Public Shared Function Proportions(input As PreparedProportionsInput) As PreparedCategoricalReport
        Return New PreparedCategoricalReport(Nothing, input, Nothing, If(input Is Nothing, Refusal("categorical.proportions-input"), ProportionsReportPolicy.Analyze(input.Request)))
    End Function
End Class
