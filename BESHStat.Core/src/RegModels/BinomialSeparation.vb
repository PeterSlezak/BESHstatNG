Option Strict On
Option Explicit On

Imports BESHStatNG.Core.AppInfrastructure
Imports System.Threading

Namespace regression
    Friend Enum BinomialSeparationKind
        Unresolved
        Overlap
        Complete
        QuasiComplete
    End Enum

    Friend NotInheritable Class BinomialSeparation
        Private Const PivotTolerance As Double = 2.0E-13R
        Private Const CertificateTolerance As Double = 2.0E-11R
        Private Const StrictMargin As Double = 2.0E-10R

        Private Sub New()
        End Sub

        Friend Shared Function Classify(design As Double(,), y As Double(), weights As Double(),
                                        Optional cancellation As CancellationToken = Nothing) As BinomialSeparationKind
            Dim columns = design.GetLength(1)
            Dim scales(columns - 1) As Double
            Dim count = 0
            For row As Integer = 0 To y.Length - 1
                cancellation.ThrowIfCancellationRequested()
                If weights IsNot Nothing AndAlso weights(row) = 0.0R Then Continue For
                Dim weight = If(weights Is Nothing, 1.0R, weights(row))
                If Not NumericGuards.IsFinite(weight) OrElse weight < 0.0R OrElse
                   Not NumericGuards.IsFinite(y(row)) OrElse y(row) < 0.0R OrElse y(row) > 1.0R Then Return BinomialSeparationKind.Unresolved
                count += If(y(row) > 0.0R AndAlso y(row) < 1.0R, 2, 1)
                For col As Integer = 0 To columns - 1
                    If Not NumericGuards.IsFinite(design(row, col)) Then Return BinomialSeparationKind.Unresolved
                    scales(col) = Math.Max(scales(col), Math.Abs(design(row, col)))
                Next
            Next
            If count = 0 Then Return BinomialSeparationKind.Unresolved
            For col As Integer = 0 To columns - 1
                If scales(col) = 0.0R Then scales(col) = 1.0R
            Next

            Dim margins(count - 1, columns - 1) As Double
            Dim constraint = 0
            For row As Integer = 0 To y.Length - 1
                If weights IsNot Nothing AndAlso weights(row) = 0.0R Then Continue For
                For sign As Integer = -1 To 1 Step 2
                    If (sign = -1 AndAlso y(row) = 1.0R) OrElse (sign = 1 AndAlso y(row) = 0.0R) Then Continue For
                    For col As Integer = 0 To columns - 1
                        margins(constraint, col) = sign * design(row, col) / scales(col)
                    Next
                    constraint += 1
                Next
            Next

            Dim direction As Double() = Nothing
            Dim upperBound As Double
            If Not Solve(margins, True, direction, upperBound, cancellation) Then Return BinomialSeparationKind.Unresolved
            Dim low As Double, high As Double
            CheckOriginalMargins(design, y, weights, scales, direction, low, high)
            If low > StrictMargin Then Return BinomialSeparationKind.Complete
            If upperBound > CertificateTolerance Then Return BinomialSeparationKind.Unresolved

            If Not Solve(margins, False, direction, upperBound, cancellation) Then Return BinomialSeparationKind.Unresolved
            CheckOriginalMargins(design, y, weights, scales, direction, low, high)
            If low = 0.0R AndAlso high > StrictMargin Then Return BinomialSeparationKind.QuasiComplete
            If upperBound <= PivotTolerance AndAlso high <= PivotTolerance Then Return BinomialSeparationKind.Overlap
            Return BinomialSeparationKind.Unresolved
        End Function

        Private Shared Sub CheckOriginalMargins(design As Double(,), y As Double(), weights As Double(), scales As Double(),
                                                 direction As Double(), ByRef low As Double, ByRef high As Double)
            low = Double.PositiveInfinity
            high = Double.NegativeInfinity
            For row As Integer = 0 To y.Length - 1
                If weights IsNot Nothing AndAlso weights(row) = 0.0R Then Continue For
                Dim value = 0.0R
                For col As Integer = 0 To scales.Length - 1
                    value += (design(row, col) / scales(col)) * direction(col)
                Next
                If y(row) < 1.0R Then
                    low = Math.Min(low, -value) : high = Math.Max(high, -value)
                End If
                If y(row) > 0.0R Then
                    low = Math.Min(low, value) : high = Math.Max(high, value)
                End If
            Next
        End Sub

        ' Two bounded linear programs. Write d = d+ - d-, with each part in
        ' [0,1]. First maximize the minimum signed margin; then maximize their
        ' mean subject to all margins being nonnegative. The origin is feasible.
        ' A simplex dictionary stores only nonbasic columns, including slacks.
        Private Shared Function Solve(margins As Double(,), complete As Boolean,
                                      ByRef direction As Double(), ByRef upperBound As Double, cancellation As CancellationToken) As Boolean
            Dim count = margins.GetLength(0), columns = margins.GetLength(1)
            Dim parts = 2 * columns, variables = parts + If(complete, 1, 0)
            Dim constraints = count + variables
            Dim table(constraints, variables) As Double
            Dim basic(constraints - 1) As Integer, nonbasic(variables - 1) As Integer
            Dim objective(variables - 1) As Double
            For j As Integer = 0 To variables - 1
                nonbasic(j) = j
                table(count + j, j) = 1.0R
                table(count + j, variables) = 1.0R
            Next
            For i As Integer = 0 To constraints - 1
                basic(i) = variables + i
            Next
            For i As Integer = 0 To count - 1
                For j As Integer = 0 To columns - 1
                    table(i, j) = -margins(i, j)
                    table(i, j + columns) = margins(i, j)
                    If Not complete Then objective(j) += margins(i, j)
                Next
                If complete Then table(i, parts) = 1.0R
            Next
            If complete Then
                objective(parts) = 1.0R
            Else
                For j As Integer = 0 To columns - 1
                    objective(j) /= count
                    objective(j + columns) = -objective(j)
                Next
            End If
            For j As Integer = 0 To variables - 1
                table(constraints, j) = -objective(j)
            Next

            For iteration As Integer = 0 To 9999
                cancellation.ThrowIfCancellationRequested()
                CoreServices.Regression.ThrowIfCancellationRequested("GLM separation check cancelled by user.")
                ' Bland's rule makes degenerate pivots deterministic.
                Dim enter = -1
                For j As Integer = 0 To variables - 1
                    If table(constraints, j) < -PivotTolerance AndAlso
                       (enter < 0 OrElse nonbasic(j) < nonbasic(enter)) Then enter = j
                Next
                If enter < 0 Then
                    Dim solution(variables - 1) As Double
                    Dim dual(constraints - 1) As Double
                    For i As Integer = 0 To constraints - 1
                        If basic(i) < variables Then solution(basic(i)) = table(i, variables)
                    Next
                    For j As Integer = 0 To variables - 1
                        If nonbasic(j) >= variables Then dual(nonbasic(j) - variables) = Math.Max(0.0R, table(constraints, j))
                    Next
                    upperBound = 0.0R
                    For j As Integer = 0 To variables - 1
                        If Not NumericGuards.IsFinite(solution(j)) OrElse solution(j) < -PivotTolerance OrElse solution(j) > 1.0R + PivotTolerance Then Return False
                        Dim lhs = dual(count + j)
                        upperBound += lhs
                        For i As Integer = 0 To count - 1
                            Dim coefficient = If(j = parts, 1.0R, If(j < columns, -margins(i, j), margins(i, j - columns)))
                            lhs += dual(i) * coefficient
                        Next
                        ' Any positive dual deficit can be charged to this
                        ' variable's unit bound, giving an independent upper bound.
                        upperBound += Math.Max(0.0R, objective(j) - lhs)
                    Next
                    ReDim direction(columns - 1)
                    For j As Integer = 0 To columns - 1
                        direction(j) = solution(j) - solution(j + columns)
                    Next
                    Return NumericGuards.IsFinite(upperBound)
                End If

                Dim leave = -1, best = Double.PositiveInfinity
                For i As Integer = 0 To constraints - 1
                    If table(i, enter) <= PivotTolerance Then Continue For
                    If table(i, variables) < -PivotTolerance Then Return False
                    Dim ratio = Math.Max(0.0R, table(i, variables)) / table(i, enter)
                    If ratio < best - PivotTolerance OrElse
                       (Math.Abs(ratio - best) <= PivotTolerance AndAlso (leave < 0 OrElse basic(i) < basic(leave))) Then
                        leave = i : best = ratio
                    End If
                Next
                If leave < 0 Then Return False

                Dim pivot = table(leave, enter)
                For j As Integer = 0 To variables
                    table(leave, j) /= pivot
                Next
                table(leave, enter) = 1.0R / pivot
                For i As Integer = 0 To constraints
                    If i = leave Then Continue For
                    Dim multiplier = table(i, enter)
                    For j As Integer = 0 To variables
                        If j <> enter Then table(i, j) -= multiplier * table(leave, j)
                    Next
                    table(i, enter) = -multiplier / pivot
                Next
                Dim previous = basic(leave)
                basic(leave) = nonbasic(enter)
                nonbasic(enter) = previous
            Next
            Return False
        End Function
    End Class
End Namespace
