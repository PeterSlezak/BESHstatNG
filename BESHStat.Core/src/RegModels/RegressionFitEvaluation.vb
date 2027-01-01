Option Strict On

Imports System
Imports BESHStatNG.Core.AppInfrastructure

Namespace regression
    ''' <summary>Scalar statistics from the same estimation path used for a full model.</summary>
    Public NotInheritable Class RegressionFitEvaluation
        Friend Sub New(observations As Integer, rank As Integer, parameterCount As Integer, logLikelihood As Double,
                       Optional logResidualSum As Double = Double.NaN, Optional logTotalSum As Double = Double.NaN,
                       Optional failure As String = Nothing, Optional failureCode As String = Nothing)
            Me.Observations = observations
            Me.Rank = rank
            Me.ParameterCount = parameterCount
            Me.LogLikelihood = logLikelihood
            Me.LogResidualSum = logResidualSum
            Me.LogTotalSum = logTotalSum
            Me.Failure = failure
            Me.FailureCode = failureCode
        End Sub

        Public Shared Function Unavailable(observations As Integer, reason As String) As RegressionFitEvaluation
            If String.IsNullOrWhiteSpace(reason) Then Throw New ArgumentException("An unavailable fit requires a diagnostic.")
            Return New RegressionFitEvaluation(observations, 0, 0, Double.NaN, failure:=reason)
        End Function

        Public Function WithFailureCode(code As String) As RegressionFitEvaluation
            If Failure Is Nothing Then Return Me
            Return New RegressionFitEvaluation(Observations, Rank, ParameterCount, LogLikelihood,
                                               LogResidualSum, LogTotalSum, Failure, code)
        End Function

        Public ReadOnly Property FailureCode As String
        Public ReadOnly Property Observations As Integer
        Public ReadOnly Property Rank As Integer
        Public ReadOnly Property ResidualDegrees As Integer
            Get
                Return Observations - Rank
            End Get
        End Property
        Public ReadOnly Property ParameterCount As Integer
        Public ReadOnly Property LogLikelihood As Double
        Public ReadOnly Property LogResidualSum As Double
        Public ReadOnly Property LogTotalSum As Double
        Public ReadOnly Property Failure As String

        Friend Shared Function Hypot(a As Double, b As Double) As Double
            Dim high = Math.Max(Math.Abs(a), Math.Abs(b))
            If high = 0.0R OrElse Double.IsInfinity(high) Then Return high
            Dim ratio = Math.Min(Math.Abs(a), Math.Abs(b)) / high
            Return high * Math.Sqrt(1.0R + ratio * ratio)
        End Function

        Friend Shared Function Gaussian(observations As Integer, rank As Integer, logRss As Double, logTss As Double,
                                        logWeightScale As Double, weights As Double()) As RegressionFitEvaluation
            Dim logRelativeWeightSum = 0.0R
            For Each weight In weights
                logRelativeWeightSum += Math.Log(weight) - logWeightScale
            Next
            Dim likelihood = Double.NaN
            If NumericGuards.IsFinite(logRss) Then
                likelihood = -0.5R * (observations * (Math.Log(2.0R * Math.PI) + 1.0R + logRss - Math.Log(observations)) -
                     logRelativeWeightSum)
            End If
            Return New RegressionFitEvaluation(observations, rank, rank + 1, likelihood, logRss, logTss)
        End Function
    End Class
End Namespace
