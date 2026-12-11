Option Explicit On
Option Strict On
Imports System

Namespace nonparametric
    ''' <summary>Copy of the ranks and inference already produced by the existing engine.</summary>
    Public NotInheritable Class MannWhitneyRankSnapshot
        Private ReadOnly _firstRanks As Double(), _secondRanks As Double()
        Friend Sub New(first As Double(), second As Double(), sum1 As Double, sum2 As Double,
                       result As TestResult, variance As Double, z As Double, allocations As Long)
            _firstRanks = DirectCast(first.Clone(), Double()) : _secondRanks = DirectCast(second.Clone(), Double())
            RankSum1 = sum1 : RankSum2 = sum2 : U1 = result.TestStatistics1 : U2 = result.TestStatistics2
            NormalPValue = result.Pvalue : NormalVariance = variance : NormalZ = z
            ExactAvailable = result.bExactAvailable : ExactAllocationCount = allocations
            ExactLowerPValue = If(ExactAvailable, result.pValueExactLowerSide, Double.NaN)
            ExactUpperPValue = If(ExactAvailable, result.pValueExactUpperSide, Double.NaN)
            ExactTwoSidedPValue = If(ExactAvailable, result.PvalueExact, Double.NaN)
        End Sub
        Public ReadOnly Property FirstRanks As Double()
            Get
                Return DirectCast(_firstRanks.Clone(), Double())
            End Get
        End Property
        Public ReadOnly Property SecondRanks As Double()
            Get
                Return DirectCast(_secondRanks.Clone(), Double())
            End Get
        End Property
        Public ReadOnly Property RankSum1 As Double
        Public ReadOnly Property RankSum2 As Double
        Public ReadOnly Property NumberOfFirst As Integer
            Get
                Return _firstRanks.Length
            End Get
        End Property
        Public ReadOnly Property NumberOfSecond As Integer
            Get
                Return _secondRanks.Length
            End Get
        End Property
        Public ReadOnly Property MeanRank1 As Double
            Get
                Return RankSum1 / _firstRanks.Length
            End Get
        End Property
        Public ReadOnly Property MeanRank2 As Double
            Get
                Return RankSum2 / _secondRanks.Length
            End Get
        End Property
        Public ReadOnly Property U1 As Double
        Public ReadOnly Property U2 As Double
        Public ReadOnly Property NormalPValue As Double
        Public ReadOnly Property NormalVariance As Double
        Public ReadOnly Property NormalZ As Double
        Public ReadOnly Property NormalAvailable As Boolean
            Get
                Return NormalVariance > 0 AndAlso Not Double.IsNaN(NormalZ) AndAlso Not Double.IsInfinity(NormalZ)
            End Get
        End Property
        Public ReadOnly Property ExactAvailable As Boolean
        Public ReadOnly Property ExactAllocationCount As Long
        Public ReadOnly Property ExactLowerPValue As Double
        Public ReadOnly Property ExactUpperPValue As Double
        Public ReadOnly Property ExactTwoSidedPValue As Double
    End Class

    ''' <summary>Copy-only shift state: a point may exist even when legacy CI indexing refused.</summary>
    Public NotInheritable Class MannWhitneyShiftSnapshot
        Friend Sub New(ci As ConfidenceIntervalResult, pointAvailable As Boolean, complete As Boolean, method As String)
            PointComputed = pointAvailable : Estimate = If(pointAvailable, ci.Estimate, Double.NaN)
            Me.PointAvailable = pointAvailable AndAlso Not Double.IsNaN(Estimate) AndAlso Not Double.IsInfinity(Estimate)
            IntervalComputed = complete : Me.Method = method
            Alpha = If(ci Is Nothing, Double.NaN, ci.alpha)
            IntervalAvailable = complete AndAlso Not Double.IsNaN(ci.LowerLimit) AndAlso Not Double.IsInfinity(ci.LowerLimit) AndAlso
                Not Double.IsNaN(ci.UpperLimit) AndAlso Not Double.IsInfinity(ci.UpperLimit)
            LowerLimit = If(complete, ci.LowerLimit, Double.NaN) : UpperLimit = If(complete, ci.UpperLimit, Double.NaN)
        End Sub
        Public ReadOnly Property PointComputed As Boolean
        Public ReadOnly Property IntervalComputed As Boolean
        Public ReadOnly Property Method As String
        Public ReadOnly Property PointAvailable As Boolean
        Public ReadOnly Property IntervalAvailable As Boolean
        Public ReadOnly Property Estimate As Double
        Public ReadOnly Property LowerLimit As Double
        Public ReadOnly Property UpperLimit As Double
        Public ReadOnly Property Alpha As Double
    End Class
End Namespace
