Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Collections.ObjectModel
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.distributions

Namespace nonparametric
    <Global.System.Runtime.Serialization.DataContract(Name:="FriedmanNemenyiStatus", Namespace:="http://schemas.datacontract.org/2004/07/BESHStatNG.nonparametric")>
    Public Enum FriedmanNemenyiStatus
        <Global.System.Runtime.Serialization.EnumMember(Value:="Available")>
        Available
        <Global.System.Runtime.Serialization.EnumMember(Value:="RanksUnavailable")>
        RanksUnavailable
        <Global.System.Runtime.Serialization.EnumMember(Value:="InsufficientBlocks")>
        InsufficientBlocks
        <Global.System.Runtime.Serialization.EnumMember(Value:="InsufficientTreatments")>
        InsufficientTreatments
        <Global.System.Runtime.Serialization.EnumMember(Value:="InvalidTreatmentIdentities")>
        InvalidTreatmentIdentities
        <Global.System.Runtime.Serialization.EnumMember(Value:="UnsupportedTreatmentCount")>
        UnsupportedTreatmentCount
        <Global.System.Runtime.Serialization.EnumMember(Value:="NumericalFailure")>
        NumericalFailure
        <Global.System.Runtime.Serialization.EnumMember(Value:="WorkLimit")>
        WorkLimit
    End Enum

    ''' <summary>One-based ordinal is the identity; labels need not be unique.</summary>
    Public NotInheritable Class FriedmanNemenyiTreatment
        Friend Sub New(ordinal As Integer, label As String, sum As Double, blocks As Integer)
            Me.Ordinal = ordinal
            Me.Label = If(label, String.Empty)
            Me.SumRank = sum
            Me.MeanRank = sum / blocks
        End Sub
        Public ReadOnly Property Ordinal As Integer
        Public ReadOnly Property Label As String
        Public ReadOnly Property SumRank As Double
        Public ReadOnly Property MeanRank As Double
    End Class

    Public NotInheritable Class FriedmanNemenyiComparison
        Friend Sub New(first As FriedmanNemenyiTreatment, second As FriedmanNemenyiTreatment,
                       difference As Double, q As Double, p As Double, cd As Double, alpha As Double)
            Me.FirstTreatment = first
            Me.SecondTreatment = second
            Me.MeanRankDifference = difference
            Me.AbsoluteMeanRankDifference = Math.Abs(difference)
            Me.Q = q
            Me.AdjustedPValue = p
            Me.Reject = FriedmanNemenyi51.RejectFromCD(Me.AbsoluteMeanRankDifference, cd)
            Me.PValueDecisionDisagreement = Me.Reject <> (p < alpha)
        End Sub
        Public ReadOnly Property FirstTreatment As FriedmanNemenyiTreatment
        Public ReadOnly Property SecondTreatment As FriedmanNemenyiTreatment
        Public ReadOnly Property MeanRankDifference As Double
        Public ReadOnly Property AbsoluteMeanRankDifference As Double
        Public ReadOnly Property Q As Double
        Public ReadOnly Property AdjustedPValue As Double
        Public ReadOnly Property Reject As Boolean
        Public ReadOnly Property PValueDecisionDisagreement As Boolean
    End Class

    ''' <summary>Immutable inference input for subsequent consumers, without plot geometry.
    ''' Nullable numerical fields are absent when unavailable; no partial pair table is returned.</summary>
    Public NotInheritable Class FriedmanNemenyiResult
        Public Const MethodId As String = "Friedman-Nemenyi-Classical-InfiniteDf-51"
        Public Const Convention As String = "Full normal range Q(k, +Infinity); classical untied-null variance; single-step all-pairs"
        Friend Sub New(status As FriedmanNemenyiStatus, reason As String, blocks As Integer, groups As Integer,
                       alpha As Double, treatments As IEnumerable(Of FriedmanNemenyiTreatment),
                       comparisons As IEnumerable(Of FriedmanNemenyiComparison), ties As Boolean?, noInformation As Boolean?,
                       omnibusAvailable As Boolean?, Optional scale As Double? = Nothing,
                       Optional qCritical As Double? = Nothing, Optional cd As Double? = Nothing,
                       Optional quantileRelativeUncertainty As Double? = Nothing)
            Me.Status = status : Me.Diagnostic = reason
            Me.BlockCount = blocks : Me.TreatmentCount = groups : Me.Alpha = alpha
            Me.Treatments = Array.AsReadOnly(treatments.ToArray())
            Me.Comparisons = Array.AsReadOnly(comparisons.ToArray())
            Me.HasTies = ties : Me.NoWithinBlockDiscrimination = noInformation
            Me.LegacyOmnibusAvailable = omnibusAvailable
            Me.Scale = scale : Me.QCritical = qCritical : Me.CriticalDifference = cd
            Me.QuantileRelativeUncertainty = quantileRelativeUncertainty
            Me.StandardErrorDifference = If(scale.HasValue, CType(Math.Sqrt(2.0) * scale.GetValueOrDefault(), Double?), Nothing)
        End Sub
        Public ReadOnly Property Status As FriedmanNemenyiStatus
        Public ReadOnly Property MethodIdentifier As String
            Get
                Return MethodId
            End Get
        End Property
        Public ReadOnly Property ConventionDescription As String
            Get
                Return Convention
            End Get
        End Property
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property IsAvailable As Boolean
            Get
                Return Status = FriedmanNemenyiStatus.Available
            End Get
        End Property
        Public ReadOnly Property BlockCount As Integer
        Public ReadOnly Property TreatmentCount As Integer
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property Treatments As ReadOnlyCollection(Of FriedmanNemenyiTreatment)
        Public ReadOnly Property Comparisons As ReadOnlyCollection(Of FriedmanNemenyiComparison)
        Public ReadOnly Property HasTies As Boolean?
        Public ReadOnly Property NoWithinBlockDiscrimination As Boolean?
        ''' <summary>Availability of the unchanged legacy chi-square statistic/p-value.</summary>
        Public ReadOnly Property LegacyOmnibusAvailable As Boolean?
        Public ReadOnly Property Scale As Double?
        Public ReadOnly Property StandardErrorDifference As Double?
        Public ReadOnly Property QCritical As Double?
        Public ReadOnly Property CriticalDifference As Double?
        ''' <summary>Existing solver's posterior relative quantile bracket, not a decision epsilon.</summary>
        Public ReadOnly Property QuantileRelativeUncertainty As Double?
    End Class

    ''' <summary>Separate asymptotic blocked Nemenyi procedure. No ranking, omnibus gate,
    ''' tie variance correction, finite residual df or additional p-value adjustment.</summary>
    Friend NotInheritable Class FriedmanNemenyi51
        Friend Const MaximumTreatments As Integer = 200
        Private Const EvaluationBudget As Integer = 4000000
        Private Sub New()
        End Sub

        Friend Shared Function RejectFromCD(absoluteDifference As Double, cd As Double) As Boolean
            Return absoluteDifference > cd
        End Function

        Friend Shared Function Compute(sums As Double(), names As String(), blocks As Integer, groups As Integer,
                                       alpha As Double, ties As Boolean?, noInformation As Boolean?,
                                       omnibusAvailable As Boolean?) As FriedmanNemenyiResult
            NumericGuards.ValidateAlpha(alpha)
            Dim treatments As New List(Of FriedmanNemenyiTreatment)
            Dim unavailable As Func(Of FriedmanNemenyiStatus, String, FriedmanNemenyiResult) =
                Function(status, reason) New FriedmanNemenyiResult(status, reason, blocks, groups, alpha,
                    treatments, Array.Empty(Of FriedmanNemenyiComparison)(), ties, noInformation, omnibusAvailable)
            If sums Is Nothing Then Return unavailable(FriedmanNemenyiStatus.RanksUnavailable, "No completed finite nonempty rank computation is available.")
            If blocks < 2 Then Return unavailable(FriedmanNemenyiStatus.InsufficientBlocks, "Nemenyi requires at least two admitted complete blocks.")
            If groups < 3 Then Return unavailable(FriedmanNemenyiStatus.InsufficientTreatments, "Nemenyi requires at least three treatments.")
            If groups > MaximumTreatments Then Return unavailable(FriedmanNemenyiStatus.UnsupportedTreatmentCount, "This bounded Nemenyi implementation supports at most 200 treatments.")
            If names Is Nothing OrElse names.Length <> groups OrElse sums.Length <> groups Then
                Return unavailable(FriedmanNemenyiStatus.InvalidTreatmentIdentities, "Treatment identities do not match the computed rank snapshot.")
            End If
            For i = 0 To groups - 1
                If Not NumericGuards.IsFinite(sums(i)) Then Return unavailable(FriedmanNemenyiStatus.RanksUnavailable, "Nonfinite rank sums are unavailable.")
                treatments.Add(New FriedmanNemenyiTreatment(i + 1, names(i), sums(i), blocks))
            Next
            Dim scale As Double = Math.Sqrt((CDbl(groups) * (CDbl(groups) + 1.0)) / (12.0 * CDbl(blocks)))
            Dim critical = StudentizedRangeIntegration.EvaluateCriticalValue(alpha, Double.PositiveInfinity, groups)
            If Not critical.Converged OrElse Not NumericGuards.IsFinite(critical.Value) OrElse critical.Value <= 0.0 Then
                Return unavailable(FriedmanNemenyiStatus.NumericalFailure, "The infinite-df range quantile could not be resolved.")
            End If
            Dim cd As Double = critical.Value * scale
            If Not NumericGuards.IsFinite(cd) OrElse cd <= 0.0 Then Return unavailable(FriedmanNemenyiStatus.NumericalFailure, "Critical difference is not representable.")
            Dim evaluations As Long = critical.Evaluations
            Dim probabilities As New Dictionary(Of Double, Double) From {{0.0, 1.0}}
            Dim comparisons As New List(Of FriedmanNemenyiComparison)
            Dim boundaryDisagreement As Boolean = False
            For i = 0 To groups - 2
                For j = i + 1 To groups - 1
                    Dim difference As Double = (sums(i) - sums(j)) / CDbl(blocks)
                    Dim q As Double = Math.Abs(difference) / scale
                    Dim p As Double
                    If Not probabilities.TryGetValue(q, p) Then
                        If evaluations >= EvaluationBudget Then Return unavailable(FriedmanNemenyiStatus.WorkLimit, "The per-call quadrature work budget was reached.")
                        Dim tail = StudentizedRangeIntegration.EvaluateProbability(q, Double.PositiveInfinity, groups, True)
                        evaluations += tail.Evaluations
                        If Not tail.Converged OrElse Not NumericGuards.IsFinite(tail.Value) OrElse tail.Value <= 0.0 OrElse tail.Value > 1.0 OrElse tail.Quantized Then
                            Return unavailable(FriedmanNemenyiStatus.NumericalFailure, "An adjusted range tail is unresolved or outside normal Double representation; no partial comparisons are reported.")
                        End If
                        p = tail.Value
                        probabilities.Add(q, p)
                    End If
                    Dim pair As New FriedmanNemenyiComparison(treatments(i), treatments(j), difference, q, p, cd, alpha)
                    If pair.PValueDecisionDisagreement Then
                        ' This interval is supplied by the existing inverse solver's
                        ' verified log-quantile bracket; it never alters the CD decision.
                        Dim lower As Double = cd * Math.Exp(-critical.EstimatedRelativeError)
                        Dim upper As Double = cd * Math.Exp(critical.EstimatedRelativeError)
                        If pair.AbsoluteMeanRankDifference < lower OrElse pair.AbsoluteMeanRankDifference > upper Then
                            Return unavailable(FriedmanNemenyiStatus.NumericalFailure, "Adjusted p and CD decisions disagree outside the quantile solver's reported uncertainty.")
                        End If
                        boundaryDisagreement = True
                    End If
                    comparisons.Add(pair)
                Next
            Next
            If evaluations > EvaluationBudget Then Return unavailable(FriedmanNemenyiStatus.WorkLimit, "The per-call quadrature work budget was reached.")
            Dim diagnostic As String = "Asymptotic single-step all-pairs inference; interpret with the omnibus test. Non-rejection is not equivalence."
            If ties.GetValueOrDefault() Then diagnostic &= " Average ties use classical untied-null variance; approximation may be conservative/inexact."
            If noInformation.GetValueOrDefault() Then diagnostic &= " No within-block discrimination; equal ranks still define the conventional CD and p=1."
            If boundaryDisagreement Then diagnostic &= " A p/CD classification differs within reported quantile precision; the unrounded strict CD decision is authoritative."
            Return New FriedmanNemenyiResult(FriedmanNemenyiStatus.Available, diagnostic, blocks, groups, alpha,
                treatments, comparisons, ties, noInformation, omnibusAvailable, scale, critical.Value, cd, critical.EstimatedRelativeError)
        End Function
    End Class
End Namespace
