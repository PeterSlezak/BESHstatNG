Option Strict On
Option Explicit On

Imports BESHStatNG.Core.AppInfrastructure
Imports System.Collections.Generic
Imports System.Numerics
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
        Private Const UnitRoundoff As Double = 1.1102230246251565E-16R
        Private Const ExactTableauWork As Long = 2_000_000
        Private Const MaxExactCoefficientBytes As Integer = 4096

        Private Sub New()
        End Sub

        Friend Shared Function Classify(design As Double(,), y As Double(), weights As Double(),
                                        Optional cancellation As CancellationToken = Nothing) As BinomialSeparationKind
            Dim columns = design.GetLength(1)
            Dim scales(columns - 1) As Double
            Dim count = 0
            Dim hasEquality As Boolean = False
            For row As Integer = 0 To y.Length - 1
                cancellation.ThrowIfCancellationRequested()
                If weights IsNot Nothing AndAlso weights(row) = 0.0R Then Continue For
                Dim weight = If(weights Is Nothing, 1.0R, weights(row))
                If Not NumericGuards.IsFinite(weight) OrElse weight < 0.0R OrElse
                   Not NumericGuards.IsFinite(y(row)) OrElse y(row) < 0.0R OrElse y(row) > 1.0R Then Return BinomialSeparationKind.Unresolved
                Dim mixed = y(row) > 0.0R AndAlso y(row) < 1.0R
                hasEquality = hasEquality OrElse mixed
                count += If(mixed, 2, 1)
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
            Dim sourceRows(count - 1) As Integer, signs(count - 1) As Integer
            Dim constraint = 0
            For row As Integer = 0 To y.Length - 1
                If weights IsNot Nothing AndAlso weights(row) = 0.0R Then Continue For
                For sign As Integer = -1 To 1 Step 2
                    If (sign = -1 AndAlso y(row) = 1.0R) OrElse (sign = 1 AndAlso y(row) = 0.0R) Then Continue For
                    sourceRows(constraint) = row
                    signs(constraint) = sign
                    For col As Integer = 0 To columns - 1
                        margins(constraint, col) = sign * design(row, col) / scales(col)
                    Next
                    constraint += 1
                Next
            Next

            Dim direction As Double() = Nothing
            If Not hasEquality AndAlso SolveStrictDirection(margins, direction, cancellation) AndAlso
               HasStrictMargins(margins, direction, cancellation) Then Return BinomialSeparationKind.Complete

            ' A small floating-point dual bound cannot distinguish zero from
            ' a narrow gap. Certify the two objectives on the original rows.
            Dim exact = ToIntegerMargins(design, sourceRows, signs, cancellation)
            Dim sums(columns - 1) As BigInteger
            For row As Integer = 0 To count - 1
                For col As Integer = 0 To columns - 1
                    sums(col) += exact(row, col)
                Next
            Next

            Dim active As New List(Of Integer)
            If count <= 32 Then
                For row As Integer = 0 To count - 1
                    active.Add(row)
                Next
                active.Sort(Function(left, right) CompareRows(exact, left, right))
            End If
            Dim budget = ExactTableauWork
            If Not hasEquality Then
                Dim strict = Certify(exact, active, sums, True, budget, cancellation)
                If Not strict.HasValue Then Return BinomialSeparationKind.Unresolved
                If strict.Value Then Return BinomialSeparationKind.Complete
            End If

            Dim weak = Certify(exact, active, sums, False, budget, cancellation)
            If Not weak.HasValue Then Return BinomialSeparationKind.Unresolved
            Return If(weak.Value, BinomialSeparationKind.QuasiComplete, BinomialSeparationKind.Overlap)
        End Function

        Private Shared Function HasStrictMargins(margins As Double(,), direction As Double(), cancellation As CancellationToken) As Boolean
            Dim columns = direction.Length
            ' Enclose rounding from column scaling, multiplication and summation.
            ' The absolute term covers subnormal scaling and multiplication.
            Dim relativeError = 8.0R * (columns + 1.0R) * UnitRoundoff
            Dim absoluteError = 8.0R * (columns + 1.0R) * Double.Epsilon
            For row As Integer = 0 To margins.GetLength(0) - 1
                cancellation.ThrowIfCancellationRequested()
                Dim value = 0.0R, magnitude = 0.0R
                For col As Integer = 0 To columns - 1
                    Dim term = margins(row, col) * direction(col)
                    value += term
                    magnitude += Math.Abs(term)
                Next
                If Not (value > relativeError * magnitude + absoluteError) Then Return False
            Next
            Return True
        End Function

        ' Every finite binary64 value is an integer times a power of two.
        ' Remove a common power of two per column, an invertible positive
        ' scaling. No represented distinctions are lost, including subnormals.
        Private Shared Function ToIntegerMargins(design As Double(,), sourceRows As Integer(), signs As Integer(),
                                                 cancellation As CancellationToken) As BigInteger(,)
            Dim result(sourceRows.Length - 1, design.GetUpperBound(1)) As BigInteger
            For col As Integer = 0 To design.GetUpperBound(1)
                cancellation.ThrowIfCancellationRequested()
                Dim exponents(sourceRows.Length - 1) As Integer
                Dim minimum = Integer.MaxValue
                For row As Integer = 0 To sourceRows.Length - 1
                    If (row And 255) = 0 Then CheckCancellation(cancellation)
                    Dim mantissa = BinaryMantissa(design(sourceRows(row), col), exponents(row))
                    result(row, col) = signs(row) * mantissa
                    If mantissa <> 0 Then minimum = Math.Min(minimum, exponents(row))
                Next
                For row As Integer = 0 To sourceRows.Length - 1
                    If Not result(row, col).IsZero Then result(row, col) <<= exponents(row) - minimum
                Next
            Next
            Return result
        End Function

        Private Shared Function BinaryMantissa(value As Double, ByRef exponent As Integer) As Long
            Dim bits = BitConverter.DoubleToInt64Bits(value)
            Dim significand = bits And &HFFFFFFFFFFFFFL
            Dim encodedExponent = CInt((bits >> 52) And &H7FFL)
            exponent = If(encodedExponent = 0, -1074, encodedExponent - 1075)
            If encodedExponent <> 0 Then significand += &H10000000000000L
            If significand = 0 Then Return 0
            While (significand And 1L) = 0L
                significand >>= 1
                exponent += 1
            End While
            Return If(bits < 0, -significand, significand)
        End Function

        Private Shared Function CompareRows(margins As BigInteger(,), left As Integer, right As Integer) As Integer
            For col As Integer = 0 To margins.GetUpperBound(1)
                Dim comparison = margins(left, col).CompareTo(margins(right, col))
                If comparison <> 0 Then Return comparison
            Next
            Return 0
        End Function

        ' A zero optimum on even a subset excludes improvement on the full
        ' design. A positive optimum needs its direction checked on every
        ' original row. Refine the relaxation with the most violated constraint.
        Private Shared Function Certify(margins As BigInteger(,), active As List(Of Integer), sums As BigInteger(),
                                        complete As Boolean, ByRef budget As Long, cancellation As CancellationToken) As Boolean?
            Dim columns = sums.Length
            For refinement As Integer = 0 To 31
                CheckCancellation(cancellation)
                Dim direction As BigInteger() = Nothing, target As BigInteger
                If Not SolveExact(margins, active, sums, complete, budget, cancellation, direction, target) Then Return Nothing
                If target.IsZero Then Return False
                Dim worstRow = -1, worstMargin = If(complete, target, BigInteger.Zero)
                For row As Integer = 0 To margins.GetUpperBound(0)
                    cancellation.ThrowIfCancellationRequested()
                    Dim margin = BigInteger.Zero
                    For col As Integer = 0 To columns - 1
                        margin += margins(row, col) * direction(col)
                    Next
                    ' Use the signed row to break ties, so a reordered
                    ' worksheet reaches the same refinement and work limits.
                    If margin < worstMargin OrElse
                       (worstRow >= 0 AndAlso margin = worstMargin AndAlso CompareRows(margins, row, worstRow) < 0) Then
                        worstMargin = margin
                        worstRow = row
                    End If
                Next
                If worstRow < 0 Then Return True
                active.Add(worstRow)
            Next
            Return Nothing
        End Function

        ' The same simplex dictionary over integers with a common positive
        ' denominator. Fraction-free pivots keep that denominator equal to a
        ' basis determinant. Exact Bland pivots certify optimality, including
        ' a zero objective, without a feasibility or reduced-cost threshold.
        Private Shared Function SolveExact(margins As BigInteger(,), active As List(Of Integer), sums As BigInteger(),
                                           complete As Boolean, ByRef budget As Long, cancellation As CancellationToken,
                                           ByRef direction As BigInteger(), ByRef target As BigInteger) As Boolean
            Dim columns = sums.Length, parts = 2 * columns
            Dim variables = parts + If(complete, 1, 0), constraints = active.Count + variables
            Dim work = (CLng(constraints) + 1) * (CLng(variables) + 1)
            If work > budget Then Return False
            budget -= work
            Dim table(constraints, variables) As BigInteger
            Dim basic(constraints - 1) As Integer, nonbasic(variables - 1) As Integer
            For j As Integer = 0 To variables - 1
                nonbasic(j) = j
                table(active.Count + j, j) = BigInteger.One
                table(active.Count + j, variables) = BigInteger.One
            Next
            For i As Integer = 0 To constraints - 1
                basic(i) = variables + i
            Next
            For i As Integer = 0 To active.Count - 1
                For j As Integer = 0 To columns - 1
                    table(i, j) = -margins(active(i), j)
                    table(i, j + columns) = margins(active(i), j)
                Next
                If complete Then table(i, parts) = BigInteger.One
            Next
            If complete Then
                table(constraints, parts) = -BigInteger.One
            Else
                For j As Integer = 0 To columns - 1
                    table(constraints, j) = -sums(j)
                    table(constraints, j + columns) = sums(j)
                Next
            End If

            Dim denominator = BigInteger.One
            Do
                CheckCancellation(cancellation)
                Dim enter = -1
                For j As Integer = 0 To variables - 1
                    If table(constraints, j).Sign < 0 AndAlso (enter < 0 OrElse nonbasic(j) < nonbasic(enter)) Then enter = j
                Next
                If enter < 0 Then
                    Dim solution(variables - 1) As BigInteger
                    For i As Integer = 0 To constraints - 1
                        If basic(i) < variables Then solution(basic(i)) = table(i, variables)
                    Next
                    ReDim direction(columns - 1)
                    For j As Integer = 0 To columns - 1
                        direction(j) = solution(j) - solution(j + columns)
                    Next
                    target = table(constraints, variables)
                    Return target.Sign >= 0
                End If
                If work > budget Then Return False
                budget -= work

                Dim leave = -1
                For i As Integer = 0 To constraints - 1
                    If table(i, enter).Sign <= 0 Then Continue For
                    If leave < 0 Then
                        leave = i
                    Else
                        Dim comparison = (table(i, variables) * table(leave, enter)).CompareTo(table(leave, variables) * table(i, enter))
                        If comparison < 0 OrElse (comparison = 0 AndAlso basic(i) < basic(leave)) Then leave = i
                    End If
                Next
                If leave < 0 Then Return False

                Dim pivot = table(leave, enter)
                If pivot.ToByteArray().Length > MaxExactCoefficientBytes Then Return False
                For i As Integer = 0 To constraints
                    If i = leave Then Continue For
                    Dim multiplier = table(i, enter)
                    For j As Integer = 0 To variables
                        If j <> enter Then table(i, j) = (table(i, j) * pivot - multiplier * table(leave, j)) / denominator
                    Next
                    table(i, enter) = -multiplier
                Next
                table(leave, enter) = denominator
                denominator = pivot
                Dim previous = basic(leave)
                basic(leave) = nonbasic(enter)
                nonbasic(enter) = previous
            Loop
        End Function

        Private Shared Sub CheckCancellation(cancellation As CancellationToken)
            cancellation.ThrowIfCancellationRequested()
            CoreServices.Regression.ThrowIfCancellationRequested("GLM separation check cancelled by user.")
        End Sub

        ' Propose a strict separator with a bounded floating-point simplex
        ' solve. No classification is inferred from its reduced costs.
        Private Shared Function SolveStrictDirection(margins As Double(,), ByRef direction As Double(),
                                                     cancellation As CancellationToken) As Boolean
            Dim count = margins.GetLength(0), columns = margins.GetLength(1)
            Dim parts = 2 * columns, variables = parts + 1
            Dim constraints = count + variables
            Dim table(constraints, variables) As Double
            Dim basic(constraints - 1) As Integer, nonbasic(variables - 1) As Integer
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
                Next
                table(i, parts) = 1.0R
            Next
            table(constraints, parts) = -1.0R

            For iteration As Integer = 0 To 9999
                CheckCancellation(cancellation)
                ' Bland's rule makes degenerate pivots deterministic.
                Dim enter = -1
                For j As Integer = 0 To variables - 1
                    If table(constraints, j) < -PivotTolerance AndAlso
                       (enter < 0 OrElse nonbasic(j) < nonbasic(enter)) Then enter = j
                Next
                If enter < 0 Then
                    Dim solution(variables - 1) As Double
                    For i As Integer = 0 To constraints - 1
                        If basic(i) < variables Then solution(basic(i)) = table(i, variables)
                    Next
                    For Each value In solution
                        If Not NumericGuards.IsFinite(value) OrElse value < -PivotTolerance OrElse value > 1.0R + PivotTolerance Then Return False
                    Next
                    ReDim direction(columns - 1)
                    For j As Integer = 0 To columns - 1
                        direction(j) = solution(j) - solution(j + columns)
                    Next
                    Return True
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
