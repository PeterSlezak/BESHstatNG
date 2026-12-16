Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement

Public NotInheritable Class AgreementInterval
    Friend Sub New(name As String, value As ConfidenceIntervalResult, hasStandardError As Boolean)
        Me.Name = name
        If value Is Nothing Then Return
        Estimate = Finite(value.Estimate)
        Lower = Finite(value.LowerLimit)
        Upper = Finite(value.UpperLimit)
        LowerUnbounded = Double.IsNegativeInfinity(value.LowerLimit)
        UpperUnbounded = Double.IsPositiveInfinity(value.UpperLimit)
        If hasStandardError Then StandardError = Finite(value.StdErr)
        Alpha = value.alpha
    End Sub

    Public ReadOnly Property Name As String
    Public ReadOnly Property Estimate As Double?
    Public ReadOnly Property Lower As Double?
    Public ReadOnly Property Upper As Double?
    Public ReadOnly Property LowerUnbounded As Boolean
    Public ReadOnly Property UpperUnbounded As Boolean
    Public ReadOnly Property StandardError As Double?
    Public ReadOnly Property Alpha As Double?
    Public ReadOnly Property IntervalAvailable As Boolean
        Get
            Return Estimate.HasValue AndAlso Lower.HasValue AndAlso Upper.HasValue
        End Get
    End Property

    Friend Shared Function Finite(value As Double) As Double?
        If AgreementPairPreparation.Finite(value) Then Return value
        Return Nothing
    End Function
End Class

Public NotInheritable Class AgreementFitSettings
    Private ReadOnly demingSnapshot As DemingOptions
    Private ReadOnly linSnapshot As LinConcordanceOptions
    Private ReadOnly blandSnapshot As BlandAltmanOptions
    Private ReadOnly kappaSnapshot As KappaOptions

    Friend Sub New(method As AgreementMethod, alpha As Double, estimator As String,
                   Optional seed As Integer? = Nothing, Optional ci As AgreementCiMethod? = Nothing,
                   Optional deming As DemingOptions = Nothing, Optional lin As LinConcordanceOptions = Nothing,
                   Optional bland As BlandAltmanOptions = Nothing, Optional kappa As KappaOptions = Nothing,
                   Optional icc As IccRequestIntent = Nothing, Optional demingExecution As DemingExecutionIntent? = Nothing,
                   Optional grouped As Boolean = False, Optional effectiveBootstrapSeed As Integer? = Nothing)
        Me.Method = method
        Me.Alpha = alpha
        Me.Estimator = estimator
        Me.RequestedSeed = seed
        Me.EffectiveBootstrapSeed = effectiveBootstrapSeed
        Me.RequestedCiMethod = ci
        Me.Icc = icc
        Me.DemingExecution = demingExecution
        Me.Grouped = grouped
        If deming IsNot Nothing Then demingSnapshot = DemingRequestSelection.Copy(deming)
        If lin IsNot Nothing Then linSnapshot = LinRequestSelection.Copy(lin)
        If bland IsNot Nothing Then blandSnapshot = BlandRequestSelection.Copy(bland)
        If kappa IsNot Nothing Then kappaSnapshot = KappaRequestSelection.Copy(kappa)
    End Sub

    Public ReadOnly Property Method As AgreementMethod
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Estimator As String
    Public ReadOnly Property RequestedSeed As Integer?
    Public ReadOnly Property EffectiveBootstrapSeed As Integer?
    Public ReadOnly Property RequestedCiMethod As AgreementCiMethod?
    Public ReadOnly Property Icc As IccRequestIntent
    Public ReadOnly Property DemingExecution As DemingExecutionIntent?
    Public ReadOnly Property Grouped As Boolean

    Public Function DemingOptionsCopy() As DemingOptions
        Return If(demingSnapshot Is Nothing, Nothing, DemingRequestSelection.Copy(demingSnapshot))
    End Function

    Public Function LinOptionsCopy() As LinConcordanceOptions
        Return If(linSnapshot Is Nothing, Nothing, LinRequestSelection.Copy(linSnapshot))
    End Function

    Public Function BlandOptionsCopy() As BlandAltmanOptions
        Return If(blandSnapshot Is Nothing, Nothing, BlandRequestSelection.Copy(blandSnapshot))
    End Function

    Public Function KappaOptionsCopy() As KappaOptions
        Return If(kappaSnapshot Is Nothing, Nothing, KappaRequestSelection.Copy(kappaSnapshot))
    End Function
End Class

Public NotInheritable Class AgreementKappaDesign
    Private ReadOnly counts As Double(,)
    Private ReadOnly weights As Double(,)

    Friend Sub New(fit As KappaResult, input As PreparedAgreementPairs, collisions As IEnumerable(Of String))
        Categories = Array.AsReadOnly(DirectCast(fit.Categories.Clone(), Object()))
        counts = DirectCast(fit.ConfusionMatrix.Clone(), Double(,))
        weights = DirectCast(fit.WeightMatrix.Clone(), Double(,))
        NormalizedCollisions = Array.AsReadOnly(collisions.ToArray())
        Dim axis = Categories.Select(Function(value, index) (Key:=Normalize(value), Level:=index)).
            ToDictionary(Function(item) item.Key, Function(item) item.Level, StringComparer.Ordinal)
        Dim assigned As New List(Of (First As Integer, Second As Integer))
        Dim totals(Categories.Count - 1, Categories.Count - 1) As Integer
        For Each pair In input.Pairs
            Dim first = axis(Normalize(pair.Reference.Value))
            Dim second = axis(Normalize(pair.Test.Value))
            assigned.Add((first, second))
            totals(first, second) += 1
        Next
        For first = 0 To Categories.Count - 1
            For secondLevel = 0 To Categories.Count - 1
                If totals(first, secondLevel) <> counts(first, secondLevel) Then Throw New InvalidOperationException("The fitted kappa square does not match the admitted rating pairs.")
            Next
        Next
        PairLevels = assigned.AsReadOnly()
    End Sub

    Public ReadOnly Property Categories As IReadOnlyList(Of Object)
    Public ReadOnly Property NormalizedCollisions As IReadOnlyList(Of String)
    Public ReadOnly Property PairLevels As IReadOnlyList(Of (First As Integer, Second As Integer))

    Private Shared Function Normalize(value As Object) As String
        Return WeightedKappaAgreement.CategoryKey(WeightedKappaAgreement.NormalizeCategoryValue(value))
    End Function

    Public Function CopyCounts() As Double(,)
        Return DirectCast(counts.Clone(), Double(,))
    End Function

    Public Function CopyWeights() As Double(,)
        Return DirectCast(weights.Clone(), Double(,))
    End Function
End Class

''' <summary>Report produced by one completed owner execution, detached from all caller-owned objects.</summary>
Public NotInheritable Class AgreementPreparedReport
    Private ReadOnly nativeTables As ResultTable()

    Friend Sub New(pairInput As PreparedAgreementPairs, iccInput As PreparedAgreementIcc, settings As AgreementFitSettings,
                   tableSource As IEnumerable(Of ResultTable), plot As AgreementPlotPayload, intervals As IEnumerable(Of AgreementInterval),
                   metrics As IEnumerable(Of AnalysisMetricArtifact), notes As String, Optional analyzedPairs As IEnumerable(Of Integer) = Nothing,
                   Optional repeatedSdPairs As IEnumerable(Of Integer) = Nothing, Optional kappa As AgreementKappaDesign = Nothing,
                   Optional issues As IEnumerable(Of SpreadsheetValidationIssue) = Nothing,
                   Optional decisionLimits As BlandAgreementDecisionLimits = Nothing, Optional usedRepeatedModel As Boolean? = Nothing,
                   Optional blandTrend As (Slope As Double, MeanX As Double, MeanY As Double)? = Nothing,
                   Optional blandJackknifeCounts As (Attempted As Integer, Used As Integer)? = Nothing,
                   Optional intervalUnavailableReason As String = Nothing)
        Me.PairInput = pairInput
        Me.IccInput = iccInput
        Me.Settings = settings
        Me.Plot = plot
        Me.Intervals = Array.AsReadOnly(intervals.ToArray())
        Me.Metrics = Array.AsReadOnly(metrics.ToArray())
        Me.Notes = If(notes, String.Empty)
        Me.Kappa = kappa
        Me.DecisionLimits = decisionLimits
        Me.UsedRepeatedModel = usedRepeatedModel
        Me.BlandTrend = blandTrend
        Me.BlandJackknifeCounts = blandJackknifeCounts
        Me.IntervalUnavailableReason = intervalUnavailableReason
        Me.AnalyzedPairs = Array.AsReadOnly(If(analyzedPairs, Enumerable.Range(0, If(pairInput Is Nothing, 0, pairInput.Pairs.Count))).ToArray())
        Me.RepeatedSdPairs = Array.AsReadOnly(If(repeatedSdPairs, Array.Empty(Of Integer)()).ToArray())
        nativeTables = tableSource.Select(Function(table) table.CopyStructure()).ToArray()
        Tables = Array.AsReadOnly(nativeTables.Select(Function(table, index) New AnalysisTableArtifact(index, table.ToOutputModel())).ToArray())
        Dim diagnostics As New List(Of SpreadsheetValidationIssue)(If(pairInput IsNot Nothing, pairInput.Validation.Issues, iccInput.Validation.Issues))
        If issues IsNot Nothing Then diagnostics.AddRange(issues)
        If plot.Availability = AgreementPlotAvailability.Unavailable Then diagnostics.Add(Warning("agreement.plot-unavailable", plot.Reason))
        If Me.Intervals.Any(Function(interval) Not interval.IntervalAvailable) OrElse Me.Metrics.Any(Function(metric) Not AgreementPairPreparation.Finite(metric.Value)) Then
            diagnostics.Add(Warning("agreement.metric-unavailable", "The owning result contains an unavailable interval or nonfinite metric."))
        End If
        Validation = New SpreadsheetValidationReport(diagnostics)
    End Sub

    Public Const ContractVersion As Integer = 1
    Public ReadOnly Property PairInput As PreparedAgreementPairs
    Public ReadOnly Property IccInput As PreparedAgreementIcc
    Public ReadOnly Property Settings As AgreementFitSettings
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Plot As AgreementPlotPayload
    Public ReadOnly Property Intervals As IReadOnlyList(Of AgreementInterval)
    Public ReadOnly Property Metrics As IReadOnlyList(Of AnalysisMetricArtifact)
    Public ReadOnly Property Notes As String
    Public ReadOnly Property AnalyzedPairs As IReadOnlyList(Of Integer)
    Public ReadOnly Property RepeatedSdPairs As IReadOnlyList(Of Integer)
    Public ReadOnly Property Kappa As AgreementKappaDesign
    Public ReadOnly Property DecisionLimits As BlandAgreementDecisionLimits
    Public ReadOnly Property UsedRepeatedModel As Boolean?
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Friend ReadOnly Property BlandTrend As (Slope As Double, MeanX As Double, MeanY As Double)?
    Friend ReadOnly Property BlandJackknifeCounts As (Attempted As Integer, Used As Integer)?
    Friend ReadOnly Property IntervalUnavailableReason As String

    Public Function TablesForWriter() As List(Of ResultTable)
        Return nativeTables.Select(Function(table) table.CopyStructure()).ToList()
    End Function

    ''' <summary>Generic passive table projection. No agreement plot wire kind or workbook permission is created.</summary>
    Public Function ToPassiveTables() As OutputDocument
        Dim artifacts As New List(Of OutputArtifact)(Tables.Select(Function(table)
            Return New OutputTableArtifact("table-" & (table.Index + 1).ToString(Globalization.CultureInfo.InvariantCulture), table.Model)
        End Function))
        If Plot.Availability <> AgreementPlotAvailability.TableOnly Then
            artifacts.Add(New OutputDiagnosticArtifact("agreement-plot", OutputDiagnosticSeverity.Warning,
                If(Plot.Availability = AgreementPlotAvailability.Available, "agreement.plot-managed-only", "agreement.plot-unavailable"),
                If(Plot.Availability = AgreementPlotAvailability.Available,
                    "Agreement plot geometry is available only through the managed payload or existing native chart adapter.", Plot.Reason)))
        End If
        Return New OutputDocument(artifacts)
    End Function

    Public Function NativeRowSpan(tableRows As Integer) As Integer
        Dim sections = nativeTables.Length
        If Settings.Method = AgreementMethod.BlandAltman OrElse Settings.Method = AgreementMethod.PassingBablok Then sections *= 2
        Return tableRows + sections - 1
    End Function

    Private Shared Function Warning(code As String, message As String) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Warning, message, "agreement.result")
    End Function
End Class
