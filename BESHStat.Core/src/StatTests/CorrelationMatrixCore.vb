Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core.DataManagement

Namespace Matrix

    ''' <summary>
    ''' Host-neutral correlation-matrix calculation used by the legacy Matrix.CorrelMatrix facade.
    ''' The upper triangle contains coefficients and the lower triangle contains p-values.
    ''' </summary>
    Friend NotInheritable Class CorrelationMatrixCore

        Private Sub New()
        End Sub

        Friend Shared Function Compute(inputData(,) As Double, correlationType As String) As Double(,)
            Dim rowCount As Integer = inputData.GetLength(0)
            Dim variableCount As Integer = inputData.GetLength(1)
            Dim correlationMatrix(variableCount - 1, variableCount - 1) As Double

            For i As Integer = 0 To variableCount - 1
                Dim firstVariable() As Double = ArrayUtilities.GetColumn(inputData, i)

                For j As Integer = 0 To variableCount - 1
                    If i >= j Then
                        Dim secondVariable() As Double = ArrayUtilities.GetColumn(inputData, j)

                        If correlationType = "r" Then
                            Dim coefficient As Double = StatFunc.Correl(firstVariable, secondVariable)
                            correlationMatrix(j, i) = coefficient
                            If i <> j Then
                                correlationMatrix(i, j) = PearsonTwoSidedProbability(coefficient, rowCount)
                            End If
                        ElseIf correlationType = "rho" Then
                            ComputeSpearmanPair(firstVariable, secondVariable, correlationMatrix, i, j)
                        ElseIf correlationType = "tau" Then
                            Dim kendall As New Global.BESHStatNG.Core.nonparametric.KendallsTau(firstVariable, secondVariable, "x", "pY")
                            kendall.compute()
                            correlationMatrix(i, j) = kendall.pvalue
                            correlationMatrix(j, i) = kendall.correlCoef
                        End If
                    End If
                Next
            Next

            Return correlationMatrix
        End Function

        Private Shared Function PearsonTwoSidedProbability(coefficient As Double, rowCount As Integer) As Double
            If rowCount < 3 OrElse Double.IsNaN(coefficient) Then Return Double.NaN
            Dim magnitude As Double = Math.Abs(coefficient)
            If magnitude > 1.0R Then Return Double.NaN
            If magnitude = 1.0R Then Return 0.0R

            Dim degreesOfFreedom As Double = rowCount - 2
            Dim statistic As Double = magnitude * Math.Sqrt(degreesOfFreedom / ((1.0R - magnitude) * (1.0R + magnitude)))
            ' The log-tail routine already includes both tails. Stay in log space until
            ' the final conversion so a representable probability survives a tiny half-tail.
            Dim probability As Double = Math.Exp(Global.BESHStatNG.Core.distributions.TwoSidedStudentLogTail(statistic, degreesOfFreedom))
            ' For nonperfect r, a rounded zero is an unavailable probability.
            Return If(probability > 0.0R, probability, Double.NaN)
        End Function

        Private Shared Sub ComputeSpearmanPair(x As Double(), y As Double(), result(,) As Double,
                                               row As Integer, column As Integer)
            Dim completeX As New List(Of Double)
            Dim completeY As New List(Of Double)
            For i As Integer = 0 To x.Length - 1
                If Double.IsNaN(x(i)) OrElse Double.IsNaN(y(i)) Then Continue For
                If Double.IsInfinity(x(i)) OrElse Double.IsInfinity(y(i)) Then
                    result(row, column) = Double.NaN
                    result(column, row) = Double.NaN
                    Return
                End If
                completeX.Add(x(i))
                completeY.Add(y(i))
            Next

            Dim spearman As New Global.BESHStatNG.Core.nonparametric.SpearmanRho(completeX.ToArray(), completeY.ToArray(), "x", "pY")
            spearman.Compute()
            result(row, column) = spearman.pvalue
            result(column, row) = spearman.correlCoef
        End Sub

    End Class

End Namespace
