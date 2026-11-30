Option Explicit On
Option Strict On

Imports System
Imports System.Linq

Namespace parametric
    ' ISOLATED_PROPOSAL_NOT_CURRENT_PRODUCT. Exact owner approval is still required.
    Friend NotInheritable Class NestedAnovaScienceProposalV1
        Private Sub New()
        End Sub

        Private Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        Friend Shared Function Apply(main As Object(,), sw As Object(,), groupCounts As Integer(), cellCounts As Integer()()) As String
            Dim groups As Integer = groupCounts.Length
            Dim cells As Integer = cellCounts.Sum(Function(a) a.Length)
            Dim observations As Integer = groupCounts.Sum()
            Dim dfA As Integer = groups - 1
            Dim dfB As Integer = cells - groups
            Dim dfE As Integer = observations - cells
            Dim msA As Double = Convert.ToDouble(main(0, 2))
            Dim msB As Double = Convert.ToDouble(main(1, 2))
            Dim msE As Double = Convert.ToDouble(main(2, 2))
            Dim finiteA As Boolean = Finite(msA) AndAlso msA >= 0.0R
            Dim finiteB As Boolean = Finite(msB) AndAlso msB >= 0.0R
            Dim finiteE As Boolean = Finite(msE) AndAlso msE >= 0.0R
            Dim allCounts As Integer() = cellCounts.SelectMany(Function(a) a).ToArray()
            Dim equalCellReplication As Boolean = allCounts.Length > 0 AndAlso allCounts.Min() = allCounts.Max()
            Dim aRatioAvailable As Boolean = dfA > 0 AndAlso dfB > 0 AndAlso finiteA AndAlso finiteB AndAlso msB > 0.0R
            Dim bRatioAvailable As Boolean = dfB > 0 AndAlso dfE > 0 AndAlso finiteB AndAlso finiteE AndAlso msE > 0.0R
            main(0, 3) = If(aRatioAvailable, msA / msB, Double.NaN)
            main(1, 3) = If(bRatioAvailable, msB / msE, Double.NaN)
            Dim statusA As String = "UNAVAILABLE_DEGENERATE_A"
            If aRatioAvailable AndAlso equalCellReplication Then
                main(0, 4) = Global.BESHStatNG.Core.distributions.F_RT(CDbl(main(0, 3)), dfA, dfB)
                statusA = "EXACT_EQUAL_CELL_REPLICATION_A_NULL_GAUSSIAN_RANDOM_NESTED"
            Else
                main(0, 4) = Double.NaN
                If aRatioAvailable Then statusA = "UNCALIBRATED_UNEQUAL_REPLICATION_A_RATIO"
            End If
            Dim statusB As String = "UNAVAILABLE_DEGENERATE_B"
            If bRatioAvailable Then
                main(1, 4) = Global.BESHStatNG.Core.distributions.F_RT(CDbl(main(1, 3)), dfB, dfE)
                statusB = "EXACT_B_VARIANCE_ZERO_NULL_GAUSSIAN"
            Else
                main(1, 4) = Double.NaN
            End If

            ' No general unbalanced Satterthwaite calibration has been established.
            ' Reuse the actual historical Not Applicable sentinel, not a new fake result.
            sw(0, 3) = -99
            sw(0, 4) = -9
            sw(1, 3) = main(1, 3)
            sw(1, 4) = main(1, 4)
            For row As Integer = 0 To 3
                main(row, 5) = Double.NaN
            Next
            Dim componentStatus As String = "UNAVAILABLE_COMPONENT_IDENTIFIABILITY_OR_SCALE"
            If dfA > 0 AndAlso dfB > 0 AndAlso dfE > 0 AndAlso finiteA AndAlso finiteB AndAlso finiteE Then
                Dim withinCountTrace As Double = 0.0R
                Dim allCellSquares As Double = 0.0R
                For group As Integer = 0 To groups - 1
                    Dim groupCellSquares As Double = 0.0R
                    For Each count As Integer In cellCounts(group)
                        groupCellSquares += CDbl(count) * CDbl(count)
                    Next
                    withinCountTrace += groupCellSquares / CDbl(groupCounts(group))
                    allCellSquares += groupCellSquares
                Next
                Dim n0 As Double = (observations - withinCountTrace) / dfB
                Dim n0p As Double = (withinCountTrace - allCellSquares / observations) / dfA
                Dim nA As Double = (observations - groupCounts.Sum(Function(n) CDbl(n) * CDbl(n)) / observations) / dfA
                If Finite(n0) AndAlso n0 > 0.0R AndAlso Finite(n0p) AndAlso Finite(nA) AndAlso nA > 0.0R Then
                    ' Solve all three UNCONSTRAINED EMS equations before any truncation.
                    Dim rawB As Double = (msB - msE) / n0
                    Dim rawA As Double = (msA - msE - n0p * rawB) / nA
                    Dim boundedA As Double = Math.Max(0.0R, rawA)
                    Dim boundedB As Double = Math.Max(0.0R, rawB)
                    Dim boundedE As Double = Math.Max(0.0R, msE)
                    Dim total As Double = boundedA + boundedB + boundedE
                    If Finite(rawA) AndAlso Finite(rawB) AndAlso Finite(total) AndAlso total > 0.0R Then
                        main(0, 5) = Math.Round(100.0R * (boundedA / total), 2)
                        main(1, 5) = Math.Round(100.0R * (boundedB / total), 2)
                        main(2, 5) = Math.Round(100.0R * (boundedE / total), 2)
                        main(3, 5) = 100
                        componentStatus = "UNCONSTRAINED_MOM_THEN_COMPONENTWISE_ZERO_TRUNCATED_DISPLAY"
                    ElseIf Finite(total) AndAlso total = 0.0R Then
                        componentStatus = "UNAVAILABLE_ZERO_TOTAL_VARIANCE_PERCENTAGES"
                    End If
                End If
            End If
            Return statusA & ";" & statusB & ";" & componentStatus & ";SW=WITHHELD_UNESTABLISHED_CALIBRATION"
        End Function
    End Class
End Namespace
