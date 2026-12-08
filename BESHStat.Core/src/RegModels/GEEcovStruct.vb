Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure

Namespace regression

    ''' <summary>
    ''' Internal formatting helpers used only for diagnostic logging in the GEE engine.
    ''' </summary>
    Friend Module GEECoreFormatting

        Friend Function ArrayToString(Of T)(values() As T) As String
            If values Is Nothing Then Return String.Empty
            Return String.Join(", ", values.Select(Function(value) Convert.ToString(value, System.Globalization.CultureInfo.CurrentCulture)))
        End Function

        Friend Function ArrayToString(Of T)(values(,) As T) As String
            If values Is Nothing Then Return String.Empty

            Dim builder As New System.Text.StringBuilder()
            For row As Integer = 0 To values.GetUpperBound(0)
                If row > 0 Then builder.Append("; ")
                For col As Integer = 0 To values.GetUpperBound(1)
                    If col > 0 Then builder.Append(", ")
                    builder.Append(Convert.ToString(values(row, col), System.Globalization.CultureInfo.CurrentCulture))
                Next
            Next

            Return builder.ToString()
        End Function

    End Module

    Public Module GEEcovStructUtils
        Public Function createGEEcovMat(type As String) As Global.BESHStatNG.Core.regression.GEEcovStruct
            Dim key As String = NormalizeGeeCovarianceName(type)

            Select Case key
                Case "Independence"
                    Return New Global.BESHStatNG.Core.regression.Independence
                Case "Exchangable"
                    Return New Global.BESHStatNG.Core.regression.Exchangable
                Case "Autoregressive"
                    Return New Global.BESHStatNG.Core.regression.Autoregressive
                Case "Toeplitz"
                    Return New Global.BESHStatNG.Core.regression.Toeplitz
                Case "Unstructured"
                    Return New Global.BESHStatNG.Core.regression.Unstructured
                Case Else
                    CoreServices.Errors.LogAndThrow(New ApplicationException("Unsupported gee correlation type = " & If(type, String.Empty)))
                    Return Nothing
            End Select
        End Function

        Friend Function NormalizeGeeCovarianceName(type As String) As String
            Dim s As String = If(type, String.Empty).Trim()
            If s = String.Empty Then Return "Independence"

            Dim key As String = New String(s.ToLowerInvariant().Where(Function(ch) Char.IsLetterOrDigit(ch)).ToArray())

            Select Case key
                Case "independence", "independent", "id", "identity"
                    Return "Independence"
                Case "exchangable", "exchangeable", "exch", "cs", "compoundsymmetry", "exchangeablecs", "compoundsymmetrycs"
                    Return "Exchangable"
                Case "autoregressive", "ar", "ar1", "arone", "autoregressivear1", "ar1autoregressive"
                    Return "Autoregressive"
                Case "toeplitz", "toep", "toeplitztoep", "toeptoeplitz", "stationary", "stationarymdependent"
                    Return "Toeplitz"
                Case "unstructured", "un", "uns", "unstructuredun"
                    Return "Unstructured"
                Case Else
                    Return s
            End Select
        End Function

        ''' <summary>Solves an already certified weighted T/UN covariance block with bounded compensated-residual refinement.</summary>
        ''' <remarks>Covariance only: this does not estimate/repair R or change the mean solver. All inputs are read without mutation.</remarks>
        Friend Function SolveWeightedCovarianceWorkingBlock(correlation(,) As Double, rightHandSides(,) As Double) As Double(,)
            Const eps As Double = 0.00000000000000022204460492503131R
            Const safeMagnitude As Double = 6.6969287949141708E+299R '2^996
            Const scaleDown As Double = 0.0000000037252902984619140625R '2^-28
            Const scaleUp As Double = 268435456.0R '2^28
            If correlation Is Nothing OrElse rightHandSides Is Nothing Then Throw New ArgumentNullException("Weighted covariance working-block inputs")
            Dim size As Integer = correlation.GetLength(0), columns As Integer = rightHandSides.GetLength(1)
            If size < 1 OrElse size > 128 OrElse correlation.GetLength(1) <> size OrElse rightHandSides.GetLength(0) <> size OrElse columns < 1 OrElse columns > 128 Then Throw New ArgumentException("Weighted covariance working-block dimensions exceed the admitted 128-slot/column scope.")
            Dim normMatrix As Double = 0.0
            For row As Integer = 0 To size - 1
                Dim rowNorm As Double = 0.0
                If correlation(row, row) <> 1.0 Then Throw New ArgumentException("Weighted covariance working block must retain exact unit diagonal.")
                For column As Integer = 0 To size - 1
                    If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(correlation(row, column)) OrElse correlation(row, column) <> correlation(column, row) OrElse Math.Abs(correlation(row, column)) > 1.0 Then Throw New ArgumentException("Weighted covariance working block must be finite symmetric correlation; no repair was substituted.")
                    rowNorm += Math.Abs(correlation(row, column))
                Next
                normMatrix = Math.Max(normMatrix, rowNorm)
            Next
            If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(rightHandSides) Then Throw New GEE.WeightedNumericalException("Weighted covariance working RHS is nonfinite.")
            CoreServices.Regression.ThrowIfCancellationRequested("Weighted covariance working-block solve cancelled.")
            Dim fault As Integer = 0, lower(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(correlation, fault, False)
            If fault <> 0 OrElse Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(lower) Then Throw New GEE.WeightedNumericalException("The actual covariance working block did not establish its existing finite Cholesky solve.")
            Dim rhs(,) As Double = DirectCast(rightHandSides.Clone(), Double(,)), scales(columns - 1) As Double
            For column As Integer = 0 To columns - 1
                Dim maximum As Double = 0.0
                For row As Integer = 0 To size - 1 : maximum = Math.Max(maximum, Math.Abs(rhs(row, column))) : Next
                scales(column) = If(maximum > safeMagnitude, scaleDown, 1.0)
                For row As Integer = 0 To size - 1 : rhs(row, column) *= scales(column) : Next
            Next
            Dim solution(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(lower, rhs)
            If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(solution) Then Throw New GEE.WeightedNumericalException("Weighted covariance working solve exceeds finite representation.")
            For pass As Integer = 0 To 2
                CoreServices.Regression.ThrowIfCancellationRequested("Weighted covariance working-block refinement cancelled.")
                Dim residual(,) As Double = CompensatedWorkingResidual(correlation, rhs, solution)
                Dim correction(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(lower, residual), changed As Boolean = False
                If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.MatrixIsFinite(correction) Then Throw New GEE.WeightedNumericalException("Weighted covariance working refinement correction is nonfinite.")
                For row As Integer = 0 To size - 1
                    For column As Integer = 0 To columns - 1
                        Dim updated As Double = solution(row, column) + correction(row, column)
                        If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(updated) Then Throw New GEE.WeightedNumericalException("Weighted covariance working refinement exceeds finite representation.")
                        changed = changed OrElse updated <> solution(row, column) : solution(row, column) = updated
                    Next
                Next
                If Not changed Then Exit For
            Next
            Dim finalResidual(,) As Double = CompensatedWorkingResidual(correlation, rhs, solution)
            For column As Integer = 0 To columns - 1
                Dim normSolution As Double = 0.0, normRhs As Double = 0.0, normResidual As Double = 0.0
                For row As Integer = 0 To size - 1
                    normSolution = Math.Max(normSolution, Math.Abs(solution(row, column))) : normRhs = Math.Max(normRhs, Math.Abs(rhs(row, column))) : normResidual = Math.Max(normResidual, Math.Abs(finalResidual(row, column)))
                Next
                Dim magnitude As Double = Math.Max(1.0, Math.Max(normSolution, normRhs))
                Dim normalizedLimit As Double = 64.0 * size * eps * Math.Max(1.0 / magnitude, normMatrix * (normSolution / magnitude) + normRhs / magnitude)
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(normalizedLimit) OrElse normResidual / magnitude > normalizedLimit Then Throw New GEE.WeightedNumericalException("Weighted covariance working refinement did not establish the unchanged normwise backward-error certificate.")
                Dim unscale As Double = If(scales(column) = 1.0, 1.0, scaleUp)
                For row As Integer = 0 To size - 1
                    solution(row, column) *= unscale
                    If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(solution(row, column)) Then Throw New GEE.WeightedNumericalException("Weighted covariance working solution is outside finite representation after exact power-of-two scaling.")
                Next
            Next
            Return solution
        End Function

        Private Function CompensatedWorkingResidual(correlation(,) As Double, rhs(,) As Double, solution(,) As Double) As Double(,)
            Const safeMagnitude As Double = 6.6969287949141708E+299R
            Const scaleDown As Double = 0.0000000037252902984619140625R
            Const scaleUp As Double = 268435456.0R
            Dim size As Integer = correlation.GetLength(0), columns As Integer = rhs.GetLength(1), residual(size - 1, columns - 1) As Double
            For column As Integer = 0 To columns - 1
                CoreServices.Regression.ThrowIfCancellationRequested("Weighted covariance compensated residual cancelled.")
                Dim maximum As Double = 0.0
                For row As Integer = 0 To size - 1 : maximum = Math.Max(maximum, Math.Max(Math.Abs(solution(row, column)), Math.Abs(rhs(row, column)))) : Next
                Dim scale As Double = If(maximum > safeMagnitude, scaleDown, 1.0), unscale As Double = If(scale = 1.0, 1.0, scaleUp)
                For row As Integer = 0 To size - 1
                    If row Mod 32 = 0 Then CoreServices.Regression.ThrowIfCancellationRequested("Weighted covariance compensated row evaluation cancelled.")
                    Dim high As Double = 0.0, low As Double = 0.0
                    For inner As Integer = 0 To size - 1
                        Dim product As Double = 0.0, productError As Double = 0.0, nextHigh As Double = 0.0, additionError As Double = 0.0
                        WorkingTwoProduct(correlation(row, inner), solution(inner, column) * scale, product, productError)
                        WorkingTwoSum(high, product, nextHigh, additionError)
                        Dim nextLow As Double = low + productError + additionError
                        WorkingTwoSum(nextHigh, nextLow, high, low)
                    Next
                    Dim difference As Double = 0.0, differenceError As Double = 0.0
                    WorkingTwoSum(rhs(row, column) * scale, -high, difference, differenceError)
                    residual(row, column) = (difference + (differenceError - low)) * unscale
                    If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(residual(row, column)) Then Throw New GEE.WeightedNumericalException("Weighted covariance compensated residual exceeds finite representation.")
                Next
            Next
            Return residual
        End Function

        Private Sub WorkingTwoSum(first As Double, second As Double, ByRef high As Double, ByRef low As Double)
            high = first + second
            Dim secondRounded As Double = high - first
            low = (first - (high - secondRounded)) + (second - secondRounded)
        End Sub

        Private Sub WorkingTwoProduct(first As Double, second As Double, ByRef high As Double, ByRef low As Double)
            Const splitter As Double = 134217729.0R
            high = first * second
            Dim firstSplit As Double = splitter * first, secondSplit As Double = splitter * second
            Dim firstHigh As Double = firstSplit - (firstSplit - first), firstLow As Double = first - firstHigh
            Dim secondHigh As Double = secondSplit - (secondSplit - second), secondLow As Double = second - secondHigh
            low = ((firstHigh * secondHigh - high) + firstHigh * secondLow + firstLow * secondHigh) + firstLow * secondLow
        End Sub


        Friend Function RepairWeightedWorkingCorrelation(raw(,) As Double, Optional workBudget As WeightedCorrelationWorkBudget = Nothing) As WeightedWorkingCorrelationRepair
            Const eps As Double = 0.00000000000000022204460492503131R
            If raw Is Nothing Then Throw New ArgumentNullException(NameOf(raw))
            Dim q As Integer = raw.GetLength(0)
            If q = 0 OrElse raw.GetLength(1) <> q Then Throw New ArgumentException("Weighted working-correlation repair requires a nonempty square matrix.", NameOf(raw))
            If q > 128 Then Throw WeightedWorkingFailure("Weighted working-correlation repair is unavailable above 128 global visit positions under the bounded matrix-work budget; mathematical infeasibility is not asserted.", workBudget)
            If workBudget IsNot Nothing Then workBudget.Charge(CLng(q) * q, "working raw matrix admission")
            For i As Integer = 0 To q - 1
                If raw(i, i) <> 1.0 Then Throw New ArgumentException("Weighted raw working correlation must have exact unit diagonal; no normalization was performed.", NameOf(raw))
                For j As Integer = 0 To q - 1
                    If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(raw(i, j)) OrElse raw(i, j) <> raw(j, i) Then Throw New ArgumentException("Weighted raw working correlation must be finite and exactly symmetric; no averaging was performed.", NameOf(raw))
                Next
            Next
            Dim rawMinimum As Double = 0.0, rawMaximum As Double = 0.0
            WeightedSignedSpectralExtrema(raw, rawMinimum, rawMaximum, workBudget)
            Dim limit As Double = Math.Sqrt(eps) / (q * eps), condition As Double = 0.0, effectiveMinimum As Double = 0.0, effectiveMaximum As Double = 0.0
            Dim certificate As WeightedConditionCertificate
            If CertifyWeightedWorkingMatrix(raw, limit, condition, effectiveMinimum, effectiveMaximum, certificate, workBudget) Then Return New WeightedWorkingCorrelationRepair(raw, raw, 0.0, 0.0, rawMinimum, rawMaximum, effectiveMinimum, effectiveMaximum, condition, limit, False, certificate.ConditionUpperBound, certificate.ResidualBound, certificate.UOrthogonalityBound, certificate.VOrthogonalityBound, certificate.SingularLowerBound, certificate.SingularUpperBound, certificate.NormalizedGuardUpper)
            Dim numerator As Double = rawMaximum - limit * rawMinimum
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(numerator) Then Throw WeightedWorkingFailure("Weighted raw working correlation exceeds the finite spectral-arithmetic budget; repair is unavailable.", workBudget)
            Dim analyticTau As Double = If(numerator <= 0.0, 0.0, numerator / (numerator + limit - 1.0))
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(analyticTau) OrElse analyticTau < 0.0 OrElse analyticTau > 1.0 Then Throw WeightedWorkingFailure("Weighted working-correlation identity shrink did not establish a finite admissible amount.", workBudget)
            Dim candidate(,) As Double = ShrinkWeightedWorkingMatrix(raw, analyticTau, workBudget)
            If CertifyWeightedWorkingMatrix(candidate, limit, condition, effectiveMinimum, effectiveMaximum, certificate, workBudget) Then Return New WeightedWorkingCorrelationRepair(raw, candidate, analyticTau, analyticTau, rawMinimum, rawMaximum, effectiveMinimum, effectiveMaximum, condition, limit, False, certificate.ConditionUpperBound, certificate.ResidualBound, certificate.UOrthogonalityBound, certificate.VOrthogonalityBound, certificate.SingularLowerBound, certificate.SingularUpperBound, certificate.NormalizedGuardUpper)
            Dim lower As Double = analyticTau, upper As Double = 1.0
            If Not CertifyWeightedWorkingMatrix(ShrinkWeightedWorkingMatrix(raw, upper, workBudget), limit, condition, effectiveMinimum, effectiveMaximum, certificate, workBudget) Then Throw WeightedWorkingFailure("Weighted working-correlation identity endpoint could not be certified; repair is unavailable.", workBudget)
            For attempt As Integer = 0 To 63
                CoreServices.Regression.ThrowIfCancellationRequested("Weighted working-correlation rounding repair cancelled.")
                Dim middle As Double = lower + (upper - lower) / 2.0
                If middle = lower OrElse middle = upper Then Exit For
                candidate = ShrinkWeightedWorkingMatrix(raw, middle, workBudget)
                If CertifyWeightedWorkingMatrix(candidate, limit, condition, effectiveMinimum, effectiveMaximum, certificate, workBudget) Then
                    upper = middle
                Else
                    lower = middle
                End If
            Next
            candidate = ShrinkWeightedWorkingMatrix(raw, upper, workBudget)
            If Not CertifyWeightedWorkingMatrix(candidate, limit, condition, effectiveMinimum, effectiveMaximum, certificate, workBudget) Then Throw WeightedWorkingFailure("Weighted working-correlation repair did not certify the actual effective matrix within bounded rounding checks.", workBudget)
            Return New WeightedWorkingCorrelationRepair(raw, candidate, analyticTau, upper, rawMinimum, rawMaximum, effectiveMinimum, effectiveMaximum, condition, limit, True, certificate.ConditionUpperBound, certificate.ResidualBound, certificate.UOrthogonalityBound, certificate.VOrthogonalityBound, certificate.SingularLowerBound, certificate.SingularUpperBound, certificate.NormalizedGuardUpper)
        End Function

        Private Function ShrinkWeightedWorkingMatrix(raw(,) As Double, tau As Double, Optional workBudget As WeightedCorrelationWorkBudget = Nothing) As Double(,)
            Dim q As Integer = raw.GetLength(0)
            If workBudget IsNot Nothing Then workBudget.Charge(CLng(q) * q, "working matrix shrink construction")
            Dim result(q - 1, q - 1) As Double
            For i As Integer = 0 To q - 1
                result(i, i) = 1.0
                For j As Integer = i + 1 To q - 1
                    result(i, j) = (1.0 - tau) * raw(i, j) : result(j, i) = result(i, j)
                Next
            Next
            Return result
        End Function

        Private Sub WeightedSignedSpectralExtrema(raw(,) As Double, ByRef minimum As Double, ByRef maximum As Double, Optional workBudget As WeightedCorrelationWorkBudget = Nothing)
            Dim q As Integer = raw.GetLength(0), shift As Double = 0.0
            For i As Integer = 0 To q - 1
                Dim row As Double = 0.0
                For j As Integer = 0 To q - 1 : row += Math.Abs(raw(i, j)) : Next
                shift = Math.Max(shift, row)
            Next
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(shift) OrElse shift > Double.MaxValue / 4.0 Then Throw WeightedWorkingFailure("Weighted raw working correlation exceeds the finite spectral-arithmetic budget; repair is unavailable.", workBudget)
            If workBudget IsNot Nothing Then workBudget.Charge(CLng(q) * q, "working spectral shift construction")
            Dim shifted(,) As Double = DirectCast(raw.Clone(), Double(,))
            For i As Integer = 0 To q - 1 : shifted(i, i) += shift : Next
            CoreServices.Regression.ThrowIfCancellationRequested("Weighted working-correlation spectral check cancelled.")
            Dim spectrum() As Double = WeightedWorkingSvd(shifted, workBudget).SingularValues
            CoreServices.Regression.ThrowIfCancellationRequested("Weighted working-correlation spectral check cancelled.")
            minimum = Double.PositiveInfinity : maximum = Double.NegativeInfinity
            For Each value As Double In spectrum
                Dim signed As Double = Math.Abs(value) - shift
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(signed) Then Throw WeightedWorkingFailure("Weighted working-correlation signed spectrum is non-finite; repair is unavailable.", workBudget)
                minimum = Math.Min(minimum, signed) : maximum = Math.Max(maximum, signed)
            Next
        End Sub

        Private Structure WeightedConditionCertificate
            Friend ConditionUpperBound As Double
            Friend ResidualBound As Double
            Friend UOrthogonalityBound As Double
            Friend VOrthogonalityBound As Double
            Friend SingularLowerBound As Double
            Friend SingularUpperBound As Double
            Friend NormalizedGuardUpper As Double
        End Structure

        Friend Function WeightedNextUp(value As Double) As Double
            If Double.IsNaN(value) OrElse Double.IsPositiveInfinity(value) Then Return value
            If Double.IsNegativeInfinity(value) Then Return -Double.MaxValue
            If value = 0.0 Then Return Double.Epsilon
            Dim bits As Long = BitConverter.DoubleToInt64Bits(value)
            Return BitConverter.Int64BitsToDouble(bits + If(value > 0.0, 1L, -1L))
        End Function

        Friend Function WeightedNextDown(value As Double) As Double
            If Double.IsNaN(value) OrElse Double.IsNegativeInfinity(value) Then Return value
            If Double.IsPositiveInfinity(value) Then Return Double.MaxValue
            If value = 0.0 Then Return -Double.Epsilon
            Dim bits As Long = BitConverter.DoubleToInt64Bits(value)
            Return BitConverter.Int64BitsToDouble(bits + If(value > 0.0, -1L, 1L))
        End Function

        Private Sub WeightedIntervalProductSum(ByRef lower As Double, ByRef upper As Double, first As Double, second As Double,
                                                Optional triple As Boolean = False, Optional third As Double = 1.0)
            Dim product As Double = first * second, productLower As Double = WeightedNextDown(product), productUpper As Double = WeightedNextUp(product)
            If triple Then
                Dim originalLower As Double = productLower
                If third >= 0.0 Then
                    productLower = WeightedNextDown(productLower * third) : productUpper = WeightedNextUp(productUpper * third)
                Else
                    productLower = WeightedNextDown(productUpper * third) : productUpper = WeightedNextUp(originalLower * third)
                End If
            End If
            lower = WeightedNextDown(lower + productLower) : upper = WeightedNextUp(upper + productUpper)
        End Sub

        Private Function WeightedOrthogonalityBound(factor(,) As Double) As Double
            Dim q As Integer = factor.GetLength(0), squared As Double = 0.0
            For i As Integer = 0 To q - 1
                CoreServices.Regression.ThrowIfCancellationRequested("Weighted working-correlation orthogonality certificate cancelled.")
                For j As Integer = 0 To q - 1
                    Dim lower As Double = 0.0, upper As Double = 0.0
                    For k As Integer = 0 To q - 1 : WeightedIntervalProductSum(lower, upper, factor(k, i), factor(k, j)) : Next
                    Dim target As Double = If(i = j, 1.0, 0.0)
                    Dim bound As Double = Math.Max(Math.Abs(WeightedNextDown(lower - target)), Math.Abs(WeightedNextUp(upper - target)))
                    squared = WeightedNextUp(squared + WeightedNextUp(bound * bound))
                Next
            Next
            Return WeightedNextUp(Math.Sqrt(squared))
        End Function

        Private Function WeightedSvdResidualBound(matrix(,) As Double, svd As Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.SvdResult) As Double
            Dim q As Integer = matrix.GetLength(0), squared As Double = 0.0
            For i As Integer = 0 To q - 1
                CoreServices.Regression.ThrowIfCancellationRequested("Weighted working-correlation reconstruction certificate cancelled.")
                For j As Integer = 0 To q - 1
                    Dim lower As Double = 0.0, upper As Double = 0.0
                    For k As Integer = 0 To q - 1 : WeightedIntervalProductSum(lower, upper, svd.U(i, k), svd.SingularValues(k), True, svd.V(j, k)) : Next
                    Dim bound As Double = Math.Max(Math.Abs(WeightedNextDown(matrix(i, j) - upper)), Math.Abs(WeightedNextUp(matrix(i, j) - lower)))
                    squared = WeightedNextUp(squared + WeightedNextUp(bound * bound))
                Next
            Next
            Return WeightedNextUp(Math.Sqrt(squared))
        End Function

        Private Function WeightedSvdConditionCertificate(matrix(,) As Double, svd As Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.SvdResult,
                                                         ByRef certificate As WeightedConditionCertificate, Optional workBudget As WeightedCorrelationWorkBudget = Nothing) As Boolean
            Const eps As Double = 0.00000000000000022204460492503131R
            If workBudget IsNot Nothing Then workBudget.Charge(3L * matrix.GetLength(0) * matrix.GetLength(0) * matrix.GetLength(0), "working interval reconstruction/orthogonality certificate")
            Dim uBound As Double = WeightedOrthogonalityBound(svd.U), vBound As Double = WeightedOrthogonalityBound(svd.V)
            Dim residual As Double = WeightedSvdResidualBound(matrix, svd)
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(uBound) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(vBound) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(residual) OrElse uBound >= 1.0 OrElse vBound >= 1.0 Then Return False
            Dim uLower As Double = WeightedNextDown(1.0 - uBound), vLower As Double = WeightedNextDown(1.0 - vBound)
            If uLower <= 0.0 OrElse vLower <= 0.0 Then Return False
            Dim minimum As Double = svd.SingularValues.Min(Function(value) Math.Abs(value)), maximum As Double = svd.SingularValues.Max(Function(value) Math.Abs(value))
            Dim rootULower As Double = WeightedNextDown(Math.Sqrt(uLower)), rootVLower As Double = WeightedNextDown(Math.Sqrt(vLower))
            Dim lowerProduct As Double = WeightedNextDown(rootULower * rootVLower)
            Dim lower As Double = WeightedNextDown(WeightedNextDown(lowerProduct * minimum) - residual)
            Dim rootUUpper As Double = WeightedNextUp(Math.Sqrt(WeightedNextUp(1.0 + uBound))), rootVUpper As Double = WeightedNextUp(Math.Sqrt(WeightedNextUp(1.0 + vBound)))
            Dim upperProduct As Double = WeightedNextUp(rootUUpper * rootVUpper)
            Dim upper As Double = WeightedNextUp(WeightedNextUp(upperProduct * maximum) + residual)
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(lower) OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(upper) OrElse lower <= 0.0 Then Return False
            Dim conditionUpper As Double = WeightedNextUp(upper / lower)
            Dim guard As Double = WeightedNextUp(WeightedNextUp(CDbl(matrix.GetLength(0)) * eps) * conditionUpper)
            certificate = New WeightedConditionCertificate With {.ConditionUpperBound = conditionUpper, .ResidualBound = residual, .UOrthogonalityBound = uBound, .VOrthogonalityBound = vBound, .SingularLowerBound = lower, .SingularUpperBound = upper, .NormalizedGuardUpper = guard}
            Return Global.BESHStatNG.Core.AppInfrastructure.IsFinite(conditionUpper) AndAlso Global.BESHStatNG.Core.AppInfrastructure.IsFinite(guard) AndAlso guard <= Math.Sqrt(eps)
        End Function

        Private Function CertifyWeightedWorkingMatrix(candidate(,) As Double, limit As Double, ByRef condition As Double,
                                                       ByRef minimum As Double, ByRef maximum As Double, ByRef certificate As WeightedConditionCertificate, Optional workBudget As WeightedCorrelationWorkBudget = Nothing) As Boolean
            CoreServices.Regression.ThrowIfCancellationRequested("Weighted working-correlation verification cancelled.")
            Dim fault As Integer = 0
            If workBudget IsNot Nothing Then workBudget.Charge(CLng(candidate.GetLength(0)) * candidate.GetLength(0) * candidate.GetLength(0), "working Cholesky certificate")
            Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(candidate, fault, False)
            CoreServices.Regression.ThrowIfCancellationRequested("Weighted working-correlation verification cancelled.")
            If fault <> 0 Then Return False
            Dim svd = WeightedWorkingSvd(candidate, workBudget)
            CoreServices.Regression.ThrowIfCancellationRequested("Weighted working-correlation verification cancelled.")
            Dim smallest As Double = svd.SingularValues.Min(Function(value) Math.Abs(value)), largest As Double = svd.SingularValues.Max(Function(value) Math.Abs(value))
            condition = If(smallest > 0.0, largest / smallest, Double.PositiveInfinity)
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(condition) OrElse condition > limit OrElse Not WeightedSvdConditionCertificate(candidate, svd, certificate, workBudget) Then Return False
            WeightedSignedSpectralExtrema(candidate, minimum, maximum, workBudget)
            Return minimum > 0.0 AndAlso Global.BESHStatNG.Core.AppInfrastructure.IsFinite(maximum)
        End Function
        Private Function WeightedWorkingFailure(message As String, workBudget As WeightedCorrelationWorkBudget) As InvalidOperationException
            If workBudget Is Nothing Then Return New InvalidOperationException(message)
            Return New GEE.WeightedNumericalException(message)
        End Function

        Private Function WeightedWorkingSvd(matrix(,) As Double, workBudget As WeightedCorrelationWorkBudget) As Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.SvdResult
            If workBudget IsNot Nothing Then workBudget.Charge(256L * matrix.GetLength(0) * matrix.GetLength(0) * matrix.GetLength(0), "working SVD certificate")
            Try
                Return Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.DecomposeSvd(matrix)
            Catch failure As ApplicationException When workBudget IsNot Nothing
                Throw New GEE.WeightedNumericalException("Weighted working-matrix SVD did not establish its bounded numerical certificate.", failure)
            End Try
        End Function

    End Module

    'Internal result for the elected weighted global working-matrix repair.
    'Scalar entry access serves actual cluster operators without cloning each cell;
    'matrix properties are detached for diagnostics and independent verification.
    Friend NotInheritable Class WeightedWorkingCorrelationRepair
        Private ReadOnly pRaw(,) As Double
        Private ReadOnly pEffective(,) As Double
        Friend Sub New(raw(,) As Double, effective(,) As Double, analytic As Double, applied As Double,
                       rawMinimum As Double, rawMaximum As Double, effectiveMinimum As Double, effectiveMaximum As Double,
                       condition As Double, limit As Double, rounding As Boolean, conditionUpper As Double, residualBound As Double,
                       uBound As Double, vBound As Double, singularLower As Double, singularUpper As Double, guardUpper As Double)
            pRaw = DirectCast(raw.Clone(), Double(,)) : pEffective = DirectCast(effective.Clone(), Double(,))
            AnalyticTau = analytic : AppliedTau = applied : RawMinimumEigenvalue = rawMinimum : RawMaximumEigenvalue = rawMaximum
            EffectiveMinimumEigenvalue = effectiveMinimum : EffectiveMaximumEigenvalue = effectiveMaximum
            ConditionNumber = condition : ConditionLimit = limit : RoundingAdjusted = rounding
            ConditionUpperBound = conditionUpper : SvdResidualBound = residualBound : UOrthogonalityBound = uBound : VOrthogonalityBound = vBound
            SingularLowerBound = singularLower : SingularUpperBound = singularUpper : NormalizedGuardUpper = guardUpper
        End Sub
        Friend ReadOnly Property RawMatrix As Double(,)
            Get
                Return DirectCast(pRaw.Clone(), Double(,))
            End Get
        End Property
        Friend ReadOnly Property EffectiveMatrix As Double(,)
            Get
                Return DirectCast(pEffective.Clone(), Double(,))
            End Get
        End Property
        Friend Function EffectiveEntry(row As Integer, column As Integer) As Double
            Return pEffective(row, column)
        End Function
        Friend ReadOnly Property AnalyticTau As Double
        Friend ReadOnly Property AppliedTau As Double
        Friend ReadOnly Property RawMinimumEigenvalue As Double
        Friend ReadOnly Property RawMaximumEigenvalue As Double
        Friend ReadOnly Property EffectiveMinimumEigenvalue As Double
        Friend ReadOnly Property EffectiveMaximumEigenvalue As Double
        Friend ReadOnly Property ConditionNumber As Double
        Friend ReadOnly Property ConditionLimit As Double
        Friend ReadOnly Property RoundingAdjusted As Boolean
        Friend ReadOnly Property ConditionUpperBound As Double
        Friend ReadOnly Property SvdResidualBound As Double
        Friend ReadOnly Property UOrthogonalityBound As Double
        Friend ReadOnly Property VOrthogonalityBound As Double
        Friend ReadOnly Property SingularLowerBound As Double
        Friend ReadOnly Property SingularUpperBound As Double
        Friend ReadOnly Property NormalizedGuardUpper As Double
    End Class

    ''' <summary>
    ''' Abstract base class for all Generalized Estimating Equation (GEE)
    ''' working‑correlation (covariance) structures.  
    ''' Provides the interface for:
    ''' <list type="bullet">
    '''   <item><description>Constructing the working covariance matrix</description></item>
    '''   <item><description>Solving weighted residual and design‑matrix systems</description></item>
    '''   <item><description>Updating association (correlation) parameters</description></item>
    '''   <item><description>Returning the current dependence‑parameter matrix</description></item>
    ''' </list>
    ''' Concrete subclasses implement specific structures such as independence,
    ''' exchangeable, AR(1), Toeplitz, and unstructured covariance.
    ''' </summary>
    Public MustInherit Class GEEcovStruct

        Protected Friend pDepParams(,) As Double = Nothing 'for Exchangeble, Autoregressive structure it is double; for Unstructured it is a double array
        Public Shared CovStructsList() As String = {"Independence", "Exchangable", "Autoregressive", "Toeplitz", "Unstructured"}

        ''' <summary>
        ''' Solves the weighted design‑matrix and residual systems using the
        ''' inverse of the working covariance matrix.
        ''' </summary>
        ''' <param name="expval">Expected values for the cluster.</param>
        ''' <param name="index">Cluster index.</param>
        ''' <param name="gee">The parent <c>GEE</c> model.</param>
        ''' <param name="stDev">Standard deviations for the variance function.</param>
        ''' <param name="wdmat">Weighted design matrix.</param>
        ''' <param name="wresid">Weighted residual vector.</param>
        ''' <param name="res_wdmat">Output: transformed design matrix.</param>
        ''' <param name="res_wresid">Output: transformed residual vector.</param>
        ''' <param name="strTrace">Optional trace/debug output.</param>
        Public MustOverride Sub covarianceMatrixSolve(expval() As Double, index As Integer, gee As GEE, stDev() As Double,
                          wdmat(,) As Double, wresid() As Double,
                          ByRef res_wdmat(,) As Double, ByRef res_wresid() As Double,
                          ByRef Optional strTrace As String = Nothing)

        ''' <summary>
        ''' Updates the association (correlation) parameters for the covariance structure
        ''' using the current residuals and fitted values.
        ''' </summary>
        ''' <param name="gee">The parent <c>GEE</c> model.</param>
        ''' <param name="strTrace">Optional trace/debug output.</param>
        Public MustOverride Sub updateAssoc(gee As GEE, ByRef Optional strTrace As String = Nothing)

        ''' <summary>
        ''' Computes the working covariance matrix for a given cluster.
        ''' </summary>
        ''' <param name="endog_expval">Expected values for the cluster.</param>
        ''' <param name="gee">The parent <c>GEE</c> model.</param>
        ''' <param name="index">Cluster index.</param>
        ''' <returns>The working covariance matrix.</returns>
        Public MustOverride Function covarianceMatrix(endog_expval() As Double, gee As GEE, index As Integer) As Double(,)

        ''' <summary>
        ''' Returns the current dependence‑parameter matrix for the covariance structure.
        ''' </summary>
        ''' <param name="gee">The parent <c>GEE</c> model.</param>
        ''' <param name="bFullCov">
        ''' If True, returns the full working‑correlation matrix.  
        ''' Subclasses may override to return reduced or structured forms.
        ''' </param>
        ''' <returns>A matrix of dependence parameters.</returns>
        Public Overridable Function DepParams(gee As GEE, Optional bFullCov As Boolean = True) As Double(,)
            Return Me.pDepParams
        End Function

    End Class


    ''' <summary>
    ''' Implements the independence working‑correlation structure for GEE.
    ''' The working covariance matrix is the identity matrix and no association
    ''' parameters are estimated.
    ''' </summary>
    Public Class Independence
        Inherits GEEcovStruct
        Private Shadows pDepParams As Double = 1

        Public Overrides Function tostring() As String
            Return "Independence"
        End Function

        ''' <summary>
        ''' Returns the identity matrix as the dependence‑parameter matrix.
        ''' </summary>
        Public Overrides Function DepParams(gee As GEE, Optional bFullCov As Boolean = True) As Double(,)
            Return Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.IdentityMatrix(gee.pUniqueTimesDict.Count - 1)
        End Function

        ''' <summary>
        ''' Solves the covariance system by dividing each row/column by the
        ''' variance function (diagonal covariance).
        ''' </summary>
        Public Overrides Sub covarianceMatrixSolve(expval() As Double, index As Integer, gee As GEE, stDev() As Double,
                                               wdmat(,) As Double, wresid() As Double,
                                               ByRef res_wdmat(,) As Double, ByRef res_wresid() As Double,
                                               ByRef Optional strTrace As String = Nothing)

            Dim V(stDev.GetUpperBound(0)) As Double, tmpTrace As String = String.Empty
            For i = 0 To stDev.GetUpperBound(0)
                V(i) = stDev(i) ^ 2
            Next

            res_wdmat = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(wdmat, V, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace
            res_wresid = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(wresid, V, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace
        End Sub

        ''' <summary>
        ''' Independence structure has no association parameter to update.
        ''' </summary>
        Public Overrides Sub updateAssoc(gee As GEE, ByRef Optional strTrace As String = Nothing)
            'there is nothing to update for Independence structure
        End Sub

        ''' <summary>
        ''' Returns an identity working‑correlation matrix for the cluster.
        ''' </summary>
        Public Overrides Function covarianceMatrix(endog_expval() As Double, gee As GEE, index As Integer) As Double(,)
            Return Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.IdentityMatrix(gee.pUniqueTimesDict.Count - 1)
        End Function
    End Class


    ''' <summary>
    ''' Implements the exchangeable (compound‑symmetry) working‑correlation
    ''' structure for GEE.  
    ''' All off‑diagonal correlations equal ρ, and diagonal entries equal 1.
    ''' </summary>
    Public Class Exchangable
        Inherits GEEcovStruct
        Private Shadows pDepParams As Double
        Private pWeightedMomentResidual As Double
        Private pWeightedRawMoment As Double = Double.NaN
        Private pWeightedWorkingCondition As Double = Double.NaN
        Private pWeightedSolverDescription As String = "primary half relaxation"

        Friend ReadOnly Property WeightedAssociationDiagnostic As String
            Get
                Dim culture As System.Globalization.CultureInfo = System.Globalization.CultureInfo.InvariantCulture
                Return "Weighted Exchangeable association: raw moment=" & pWeightedRawMoment.ToString("R", culture) & "; effective rho=" & pDepParams.ToString("R", culture) & "; absolute moment residual=" & pWeightedMomentResidual.ToString("R", culture) & "; effective working-correlation condition=" & pWeightedWorkingCondition.ToString("R", culture) & "; solver=" & pWeightedSolverDescription & "."
            End Get
        End Property

        Friend ReadOnly Property WeightedMomentResidual As Double
            Get
                Return pWeightedMomentResidual
            End Get
        End Property

        Friend ReadOnly Property WeightedAssociation As Double
            Get
                Return pDepParams
            End Get
        End Property

        Friend Sub ResetWeightedAssociation()
            pDepParams = 0.0
            pWeightedMomentResidual = Double.PositiveInfinity
            pWeightedRawMoment = Double.NaN : pWeightedWorkingCondition = Double.NaN
            pWeightedSolverDescription = "primary half relaxation"
        End Sub

        Public Overrides Function tostring() As String
            Return "Exchangable"
        End Function

        ''' <summary>
        ''' Returns the full exchangeable correlation matrix with diagonal 1
        ''' and off‑diagonal entries equal to the estimated correlation parameter ρ.
        ''' </summary>
        Public Overrides Function DepParams(gee As GEE, Optional bFullCov As Boolean = True) As Double(,)
            Dim out(gee.pUniqueTimesDict.Count - 1, gee.pUniqueTimesDict.Count - 1) As Double
            For i = 0 To gee.pUniqueTimesDict.Count - 1
                For j = 0 To gee.pUniqueTimesDict.Count - 1
                    out(i, j) = If(i = j, 1, Me.pDepParams)
                Next
            Next
            Return out
        End Function

        ''' <summary>
        ''' Solves the covariance system using the closed‑form inverse of the
        ''' exchangeable correlation matrix.
        ''' </summary>
        Public Overrides Sub covarianceMatrixSolve(expval() As Double, index As Integer, gee As GEE, stDev() As Double,
                                               wdmat(,) As Double, wresid() As Double,
                                               ByRef res_wdmat(,) As Double, ByRef res_wresid() As Double,
                                               ByRef Optional strTrace As String = Nothing)
            Dim k As Integer = expval.Length
            Dim c As Double = (Me.pDepParams / (1.0 - Me.pDepParams)) / (1.0 + Me.pDepParams * (k - 1))

            'Process WDMAT and WRESID
            res_wdmat = CovMatSolveExchangable(c, wdmat, stDev)
            res_wresid = CovMatSolveExchangable(c, wresid, stDev)
        End Sub

        ''' <summary>
        ''' Updates the exchangeable correlation parameter ρ using the method of
        ''' moments based on standardized residuals.  
        ''' Supports both Pearson‑based and model‑based scale estimation.
        ''' </summary>
        Public Overrides Sub updateAssoc(gee As GEE, ByRef Optional strTrace As String = Nothing)
            If gee.HasNonUnitWeights Then
                UpdateWeightedAssociation(gee)
                Return
            End If
            Dim fsum1 As Double, fsum2 As Double, residsq_sum As Double, ngrp As Long, npr As Double, n_pairs As Double
            Dim tmpTrace As String = String.Empty, scaleEst As Double
            Dim tmpCachedMeans As List(Of (Double(), Double(,))) = gee.pCachedMeans
            Dim tmpEndogLi As List(Of Double()) = gee.pEndogLi

            For i = 0 To gee.NoGroup - 1
                Dim expval() As Double = tmpCachedMeans(i).Item1
                Dim endog() As Double = tmpEndogLi(i)

                Dim sdev(expval.GetUpperBound(0)) As Double
                For j = 0 To expval.GetUpperBound(0)
                    Dim v As Double = gee.Family.Variance(expval(j))
                    If v < 0.000000000001 Then v = 0.000000000001
                    sdev(j) = Math.Sqrt(v)
                Next

                Dim resid() As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(endog, expval), sdev, tmpTrace)
                If tmpTrace <> String.Empty Then strTrace &= Environment.NewLine & tmpTrace
                Dim ssr As Double = SumSq(resid)
                ngrp = resid.Length
                scaleEst += ssr
                fsum1 += endog.Length

                residsq_sum += ((resid.Sum() ^ 2 - ssr) / 2.0)
                npr = 0.5 * ngrp * (ngrp - 1)
                fsum2 += npr
                n_pairs += npr
            Next

            If gee.UseP Then
                scaleEst /= (fsum1 * gee.DFresid / gee.Nobs)
                residsq_sum /= scaleEst
                Me.pDepParams = residsq_sum / (fsum2 * (n_pairs - gee.Nparams) / n_pairs)
            Else
                scaleEst /= fsum1
                residsq_sum /= scaleEst
                Me.pDepParams = residsq_sum / fsum2
            End If
        End Sub

        Friend Function EvaluateWeightedMoment(gee As GEE, ByRef maximumSize As Integer) As Double
            Dim numerator As Double = 0.0, pairWeight As Double = 0.0, pearson As Double = 0.0, weightSum As Double = 0.0
            Dim pairCount As Double = 0.0
            maximumSize = 1
            Dim cached = gee.pCachedMeans, observed = gee.pEndogLi
            For group As Integer = 0 To gee.NoGroup - 1
                Dim means() As Double = cached(group).Item1, w() As Double = gee.ClusterObservationWeights(group)
                Dim residual(means.Length - 1) As Double
                maximumSize = Math.Max(maximumSize, means.Length)
                Dim prefixRootWeight As Double = 0.0, prefixWeightedResidual As Double = 0.0
                For i As Integer = 0 To means.Length - 1
                    Dim variance As Double = Math.Max(0.000000000001R, gee.Family.Variance(means(i)))
                    residual(i) = (observed(group)(i) - means(i)) / Math.Sqrt(variance)
                    pearson += w(i) * residual(i) * residual(i) : weightSum += w(i)
                    Dim rootWeight As Double = Math.Sqrt(w(i))
                    numerator += rootWeight * residual(i) * prefixWeightedResidual
                    pairWeight += rootWeight * prefixRootWeight : pairCount += i
                    prefixRootWeight += rootWeight : prefixWeightedResidual += rootWeight * residual(i)
                Next
            Next
            If maximumSize = 1 Then Return 0.0
            Dim correction As Double = If(gee.UseP, CDbl(gee.Nobs - gee.Nparams) / gee.Nobs, 1.0)
            Dim scale As Double = pearson / (weightSum * correction)
            Dim pairCorrection As Double = If(gee.UseP, (pairCount - gee.Nparams) / pairCount, 1.0)
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(scale) OrElse scale <= 0.0 OrElse pairCorrection <= 0.0 Then Return Double.NaN
            Return numerator / (scale * pairWeight * pairCorrection)
        End Function

        Friend Function TrySetWeightedAssociation(value As Double, maximumSize As Integer) As Boolean
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(value) Then Return False
            Const eps As Double = 0.00000000000000022204460492503131R
            If maximumSize <= 1 Then
                If value <> 0.0 Then Return False
                pDepParams = 0.0 : pWeightedWorkingCondition = 1.0
                Return True
            End If
            Dim lower As Double = -1.0 / (maximumSize - 1)
            Dim eigen1 As Double = 1.0 - value, eigen2 As Double = 1.0 + (maximumSize - 1) * value
            Dim condition As Double = Math.Max(eigen1, eigen2) / Math.Min(eigen1, eigen2)
            If value <= lower OrElse value >= 1.0 OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(condition) OrElse maximumSize * eps * condition > Math.Sqrt(eps) Then Return False
            pDepParams = value : pWeightedWorkingCondition = condition
            Return True
        End Function

        Friend Sub RecordWeightedMoment(value As Double, solver As String)
            pWeightedRawMoment = value : pWeightedMomentResidual = Math.Abs(value - pDepParams)
            pWeightedSolverDescription = solver
        End Sub

        Private Sub UpdateWeightedAssociation(gee As GEE)
            Dim maximumSize As Integer = 1
            Dim raw As Double = EvaluateWeightedMoment(gee, maximumSize)
            If maximumSize = 1 Then
                pDepParams = 0.0
                pWeightedMomentResidual = 0.0
                pWeightedRawMoment = 0.0 : pWeightedWorkingCondition = 1.0
                gee.AddDiagnostic("Exchangeable association is not estimable with singleton clusters; the effective correlation is identity.")
                Return
            End If
            pWeightedRawMoment = raw
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(raw) Then Throw New GEE.WeightedNumericalException("Weighted Exchangeable association moment is undefined: a finite positive Pearson scale and positive effective pair degrees of freedom are required.")
            'Relax the association ITERATE, not the moment equation or covariance.
            'Half relaxation stabilizes alternating mean/moment roots. Backtrack
            'further only to retain an admissible, numerically reliable working R.
            Dim fraction As Double = 0.5, candidate As Double = pDepParams
            Dim accepted As Boolean = False
            For attempt As Integer = 0 To 100
                candidate = pDepParams + fraction * (raw - pDepParams)
                If TrySetWeightedAssociation(candidate, maximumSize) Then accepted = True : Exit For
                fraction *= 0.5
            Next
            If Not accepted Then Throw New GEE.WeightedNumericalException("Weighted Exchangeable update cannot establish a positive-definite well-conditioned working correlation within bounded association backtracking; inference unavailable.")
            pDepParams = candidate
            pWeightedMomentResidual = Math.Abs(raw - candidate)
            pWeightedSolverDescription = "primary half relaxation"
            gee.AddDiagnostic("Weighted Exchangeable association uses normalized sqrt(w_j)*sqrt(w_k) Pearson pair moments. Association iterates use bounded admissible relaxation; convergence additionally requires the unchanged raw moment equation and mean score. No covariance ridge or final moment repair is applied.")
        End Sub

        ''' <summary>
        ''' Returns the exchangeable working‑correlation matrix for the cluster.
        ''' </summary>
        Public Overrides Function covarianceMatrix(endog_expval() As Double, gee As GEE, index As Integer) As Double(,)
            Dim out(endog_expval.GetUpperBound(0), endog_expval.GetUpperBound(0)) As Double
            For i = 0 To endog_expval.GetUpperBound(0)
                For j = 0 To endog_expval.GetUpperBound(0)
                    out(i, j) = If(i = j, 1, Me.pDepParams)
                Next
            Next
            Return out
        End Function

        ''' <summary>
        ''' Helper routine for solving the exchangeable covariance system when the
        ''' input is a vector (1‑D case).
        ''' </summary>
        Private Function CovMatSolveExchangable(c As Double, inM() As Double, stDev() As Double, ByRef Optional strTrace As String = "") As Double()
            'helper sub to process Exchangable covariance structure when inM is 1D
            Dim tmp2() As Double, tmpTrace As String = String.Empty

            Dim tmp() As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(inM, stDev)
            Dim sumTot As Double = tmp.Sum()
            ReDim tmp2(tmp.GetUpperBound(0))
            For i = 0 To tmp.GetUpperBound(0)
                tmp2(i) = (tmp(i) / (1 - Me.pDepParams)) - (c * sumTot)
            Next

            CovMatSolveExchangable = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(tmp2, stDev, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace &= Environment.NewLine & tmpTrace
        End Function

        ''' <summary>
        ''' Helper routine for solving the exchangeable covariance system when the
        ''' input is a matrix (2‑D case).
        ''' </summary>
        Private Function CovMatSolveExchangable(c As Double, inM(,) As Double, stDev() As Double, ByRef Optional strTrace As String = "") As Double(,)
            'helper sub to process Exchangable covariance structure when inM is 2D
            Dim tmpTrace As String = String.Empty

            Dim tmp(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(inM, stDev)
            Dim tmp2(tmp.GetUpperBound(0), tmp.GetUpperBound(1)) As Double, arrSumtot(tmp.GetUpperBound(1)) As Double
            'Get column sums
            For i = 0 To tmp.GetUpperBound(0)
                For j = 0 To tmp.GetUpperBound(1)
                    arrSumtot(j) += tmp(i, j)
                Next
            Next

            For i = 0 To tmp.GetUpperBound(0)
                For j = 0 To tmp.GetUpperBound(1)
                    tmp2(i, j) = (tmp(i, j) / (1 - Me.pDepParams)) - (c * arrSumtot(j))
                Next
            Next

            CovMatSolveExchangable = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(tmp2, stDev, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace &= Environment.NewLine & tmpTrace
        End Function

    End Class


    ''' <summary>
    ''' Implements the AR(1) working‑correlation structure for GEE.  
    ''' Correlation between time points i and j is ρ^{|i−j|}.  
    ''' Assumes equally spaced measurement times.
    ''' </summary>
    Public Class Autoregressive
        Inherits GEEcovStruct
        Private Shadows pDepParams As Double

        Public Overrides Function tostring() As String
            Return "Autoregressive"
        End Function

        ''' <summary>
        ''' Returns the AR(1) correlation matrix with entries ρ^{|i−j|}.
        ''' </summary>
        Public Overrides Function DepParams(gee As GEE, Optional bFullCov As Boolean = True) As Double(,)
            If gee.WorkingCorrelationUsesObservationPositions Then Return gee.WeightedFullGlobalMatrix(Not bFullCov)
            Dim out(gee.pUniqueTimesDict.Count - 1, gee.pUniqueTimesDict.Count - 1) As Double
            For i = 0 To gee.pUniqueTimesDict.Count - 1
                For j = i To gee.pUniqueTimesDict.Count - 1
                    If i = j Then
                        out(i, j) = 1
                    Else
                        out(i, j) = Me.pDepParams ^ (j - i)
                        out(j, i) = out(i, j)
                    End If
                Next
            Next
            Return out
        End Function


        ''' <summary>
        ''' Solves the covariance system using the closed‑form inverse of the AR(1)
        ''' correlation matrix.  
        ''' Handles the special cases k=1 and k=2 separately.
        ''' </summary>
        Public Overrides Sub covarianceMatrixSolve(expval() As Double, index As Integer, gee As GEE, stDev() As Double,
                                               wdmat(,) As Double, wresid() As Double,
                                               ByRef res_wdmat(,) As Double, ByRef res_wresid() As Double,
                                               ByRef Optional strTrace As String = Nothing)
            'The AR(1) working correlation matrix structure is computed assuming the measurements are equally spaced for all subjects.
            Dim tmpTrace As String = String.Empty
            Dim rho As Double = If(gee.WorkingCorrelationUsesObservationPositions, gee.WeightedArParameter, Me.pDepParams)

            Dim k As Integer = expval.Length
            If k = 1 Then 'wdmat/wresid has one row
                Dim V(stDev.GetUpperBound(0)) As Double
                For i = 0 To stDev.GetUpperBound(0)
                    V(i) = stDev(i) * stDev(i)
                Next

                res_wdmat = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(wdmat, V, tmpTrace)
                If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace
                res_wresid = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(wresid, V, tmpTrace)
                If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace

            ElseIf k = 2 Then 'wdmat/wresid has two rows
                Dim mat(1, 1) As Double
                For i = 0 To 1
                    For j = 0 To 1
                        mat(i, j) = If(i = j, 1.0 / (1.0 - rho ^ 2), -rho / (1.0 - rho ^ 2))
                    Next
                Next
                res_wdmat = covMatSolveAR1_2(wdmat, stDev, mat, tmpTrace)
                If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace
                res_wresid = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(covMatSolveAR1_2(wresid, stDev, mat, tmpTrace), 0)
                If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace

            ElseIf k >= 3 Then ' >= 3 rows: values c0, c1, c2 defined below give the inverse.
                ' c0 is on the diagonal, except for the 1st and last position.
                ' c1 is on the first and last position of the diagonal.
                ' c2 is on the sub/super diagonal.
                Dim c0 As Double = (1.0 + rho ^ 2) / (1.0 - rho ^ 2)
                Dim c1 As Double = 1.0 / (1.0 - rho ^ 2)
                Dim c2 As Double = -rho / (1.0 - rho ^ 2)

                res_wdmat = covMatSolveAR1_3(wdmat, stDev, c0, c1, c2, tmpTrace)
                If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace
                res_wresid = covMatSolveAR1_3(wresid, stDev, c0, c1, c2, tmpTrace)
                If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace
            End If
        End Sub


        ''' <summary>
        ''' Updates the AR(1) correlation parameter ρ using lag‑0 and lag‑1
        ''' standardized residual products.  
        ''' Supports both Pearson‑based and model‑based scale estimation.
        ''' </summary>
        Public Overrides Sub updateAssoc(gee As GEE, ByRef Optional strTrace As String = Nothing)
            'This is a grid implementation. Assumptions are:
            ' - equal spacing between time points
            ' - time-points can be missing but only at the end (i.e. right-censored)
            Dim tmpTrace As String = String.Empty, totN As Integer, totN1 As Integer, lg0 As Double, lg1 As Double
            Dim tmpCachedMeans As List(Of (Double(), Double(,))) = gee.pCachedMeans
            Dim tmpEndogLi As List(Of Double()) = gee.pEndogLi
            Dim scaleEst As Double = gee.EstimateScale()
            Dim lag0 As Double = 0.0
            Dim lag1 As Double = 0.0

            For i = 0 To gee.NoGroup - 1
                Dim expval() As Double = tmpCachedMeans(i).Item1
                Dim endog() As Double = tmpEndogLi(i)
                Dim n As Integer = expval.Length
                Dim resid(n - 1) As Double, sdev(n - 1) As Double

                For j = 0 To n - 1
                    Dim v As Double = scaleEst * gee.Family.Variance(expval(j))
                    If v < 0.000000000001 Then v = 0.000000000001
                    sdev(j) = Math.Sqrt(v)
                Next

                resid = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(endog, expval), sdev, tmpTrace)
                If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace

                totN1 += (n - 1)
                totN += n
                If n > 1 Then
                    lg0 = 0 : lg1 = 0
                    For j = 0 To n - 1
                        If j < n - 1 Then lg1 += (resid(j) * resid(j + 1))
                        lg0 += resid(j) * resid(j)
                    Next

                    lag1 += lg1 'this should match SPSS and R
                    lag0 += lg0 'this should match SPSS and R 
                End If
            Next

            'pDepParams = lag1 / lag0 'this will match python statsmodels
            If gee.UseP Then
                Me.pDepParams = (lag1 / (totN1 - gee.Nparams)) / (lag0 / (totN - gee.Nparams)) 'this should match SPSS and R
            Else
                Me.pDepParams = (lag1 / totN1) / (lag0 / totN)
            End If
        End Sub

        ''' <summary>
        ''' AR(1) does not provide a direct covariance‑matrix constructor for
        ''' arbitrary time patterns; calling this method raises an exception.
        ''' </summary>
        Public Overrides Function covarianceMatrix(endog_expval() As Double, gee As GEE, index As Integer) As Double(,)
            If gee.WorkingCorrelationUsesObservationPositions Then Return gee.WeightedFullClusterMatrix(index)
            CoreServices.Errors.LogAndThrow(New NotImplementedException("convarianceMatrix not applicable"))
            Return Nothing
        End Function

        ''' <summary>
        ''' Solves the AR(1) covariance system for clusters of size 2.
        ''' </summary>
        Private Function covMatSolveAR1_2(inM(,) As Double, stDev() As Double,
                                      mat(,) As Double, ByRef Optional strTrace As String = "") As Double(,)
            Dim tmpTrace As String = String.Empty

            Dim x(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(inM, stDev, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace &= Environment.NewLine & tmpTrace
            Dim x1(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(mat, x)
            covMatSolveAR1_2 = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(x1, stDev, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace &= Environment.NewLine & tmpTrace
        End Function

        ''' <summary>
        ''' Solves the AR(1) covariance system for clusters of size 2.
        ''' </summary>
        Private Function covMatSolveAR1_2(inM() As Double, stDev() As Double,
                                      mat(,) As Double, ByRef Optional strTrace As String = "") As Double(,)
            Dim tmpTrace As String = String.Empty

            Dim x() As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(inM, stDev, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace &= Environment.NewLine & tmpTrace
            Dim x1(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Multiply(mat, x)
            covMatSolveAR1_2 = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(x1, stDev, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace &= Environment.NewLine & tmpTrace
        End Function

        ''' <summary>
        ''' Solves the AR(1) covariance system for clusters of size ≥ 3 using the
        ''' tridiagonal inverse of the AR(1) correlation matrix.
        ''' </summary>
        Private Function covMatSolveAR1_3(inM() As Double, stDev() As Double,
                                      c0 As Double, c1 As Double, c2 As Double, ByRef Optional strTrace As String = "") As Double()
            Dim tmpTrace As String = String.Empty
            Dim x() As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(inM, stDev, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace

            Dim y(x.GetUpperBound(0)) As Double, rhs1(x.GetUpperBound(0)) As Double, rhs2(x.GetUpperBound(0)) As Double
            For i = 0 To x.GetUpperBound(0) - 1
                rhs1(i) = x(i + 1)
                rhs2(i + 1) = x(i)
            Next

            For i = 0 To x.GetUpperBound(0)
                If i = 0 Then
                    y(i) = c1 * x(i) + c2 * x(i + 1)
                ElseIf i = x.GetUpperBound(0) Then
                    y(i) = c1 * x(i) + c2 * x(i - 1)
                Else
                    y(i) = c0 * x(i) + c2 * rhs1(i) + c2 * rhs2(i)
                End If
            Next

            covMatSolveAR1_3 = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(y, stDev, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace

        End Function

        ''' <summary>
        ''' Solves the AR(1) covariance system for clusters of size ≥ 3 using the
        ''' tridiagonal inverse of the AR(1) correlation matrix.
        ''' </summary>
        Private Function covMatSolveAR1_3(inM(,) As Double, stDev() As Double,
                                      c0 As Double, c1 As Double, c2 As Double, ByRef Optional strTrace As String = "") As Double(,)

            Dim tmpTrace As String = String.Empty
            Dim x(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(inM, stDev, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace

            Dim y(x.GetUpperBound(0), x.GetUpperBound(1)) As Double, rhs1(x.GetUpperBound(0), x.GetUpperBound(1)) As Double, rhs2(x.GetUpperBound(0), x.GetUpperBound(1)) As Double
            For i = 0 To x.GetUpperBound(0) - 1
                For j = 0 To x.GetUpperBound(1)
                    rhs1(i, j) = x(i + 1, j)
                    rhs2(i + 1, j) = x(i, j)
                Next
            Next
            For i = 0 To x.GetUpperBound(0)
                For j = 0 To x.GetUpperBound(1)
                    If i = 0 Then
                        y(i, j) = c1 * x(i, j) + c2 * x(i + 1, j)
                    ElseIf i = x.GetUpperBound(0) Then
                        y(i, j) = c1 * x(i, j) + c2 * x(i - 1, j)
                    Else
                        y(i, j) = c0 * x(i, j) + c2 * rhs1(i, j) + c2 * rhs2(i, j)
                    End If
                Next
            Next

            covMatSolveAR1_3 = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(y, stDev, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace
        End Function

    End Class

    ''' <summary>
    ''' Implements a stationary Toeplitz working-correlation structure for GEE.
    ''' Each lag has its own correlation parameter, so observations one time step apart share
    ''' one correlation, observations two time steps apart share another, and so on.
    ''' </summary>
    Public Class Toeplitz
        Inherits GEEcovStruct

        Public Overrides Function tostring() As String
            Return "Toeplitz"
        End Function

        Public Overrides Function DepParams(gee As GEE, Optional bFullCov As Boolean = True) As Double(,)
            If gee.IsWeightedFullCorrelationRequest Then Return gee.WeightedFullGlobalMatrix(Not bFullCov)
            Dim q As Integer = Math.Max(1, gee.pUniqueTimesDict.Count)
            If Me.pDepParams Is Nothing OrElse Me.pDepParams.GetLength(0) <> q Then
                Me.pDepParams = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.IdentityMatrix(q - 1)
            End If
            Return Me.pDepParams
        End Function

        Public Overrides Sub covarianceMatrixSolve(expval() As Double, index As Integer, gee As GEE, stDev() As Double,
                                               wdmat(,) As Double, wresid() As Double,
                                               ByRef res_wdmat(,) As Double, ByRef res_wresid() As Double,
                                               ByRef Optional strTrace As String = Nothing)
            If gee.IsWeightedFullCorrelationRequest Then
                gee.SolveWeightedFullWorking(index, stDev, wdmat, wresid, res_wdmat, res_wresid)
                Return
            End If

            Dim vco(,) As Double = Nothing, iErr As Integer, bSuccess As Boolean
            Dim vmat(,) As Double = covarianceMatrix(expval, gee, index)
            Dim tmp(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.OuterProduct(stDev, stDev)

            For i = 0 To vmat.GetUpperBound(0)
                For k = 0 To vmat.GetUpperBound(1)
                    vmat(i, k) = vmat(i, k) * tmp(i, k)
                Next
            Next

            Dim threshold As Double = 0.01
            For i = 0 To 20
                iErr = 0
                vco = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(vmat, iErr, False)
                If iErr > 0 Then
                    strTrace &= " WARNING: CHOLESKY. Toeplitz working correlation was not positive-definite. Calling CovNearest." & Environment.NewLine
                    bSuccess = False
                    vmat = StatFunc.CovNearest(vmat, threshold)
                    threshold *= 2
                Else
                    bSuccess = True
                    Exit For
                End If
            Next

            If Not bSuccess Then
                For i = 0 To vmat.GetUpperBound(0)
                    For k = 0 To vmat.GetUpperBound(1)
                        If i <> k Then vmat(i, k) = 0
                    Next
                Next
                CoreServices.Log($"WARNING: Toeplitz CovNearest was Not successful. Using diagonal working covariance. vmat={GEECoreFormatting.ArrayToString(vmat)}", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
                strTrace &= $"WARNING: Toeplitz CovNearest was Not successful. Using diagonal working covariance. vmat={GEECoreFormatting.ArrayToString(vmat)}"
                vco = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(vmat, iErr, False)
            End If

            res_wdmat = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(vco, wdmat)
            res_wresid = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(vco, wresid)
        End Sub

        Public Overrides Sub updateAssoc(gee As GEE, ByRef Optional strTrace As String = Nothing)
            Dim q As Integer = Math.Max(1, gee.pUniqueTimesDict.Count)
            Dim corr(q - 1, q - 1) As Double
            For i = 0 To q - 1
                corr(i, i) = 1.0R
            Next

            If q <= 1 Then
                Me.pDepParams = corr
                Return
            End If

            Dim crossProducts(q - 1, q - 1) As Double
            Dim pairCounts(q - 1, q - 1) As Double
            Dim tmpTrace As String = String.Empty
            'For association-parameter estimation we need the Pearson dispersion even for
            'families such as Poisson and Binomial where the estimating-equation scale is
            'otherwise fixed at 1.  Using EstimateScale() here would return 1 for Poisson,
            'which over-inflates Toeplitz lag correlations on overdispersed count data and
            'then collapses the fitted lags to the +/-0.99 safety clamp.
            Dim scaleEst As Double = gee.EstimateScale(True)
            If Double.IsNaN(scaleEst) OrElse Double.IsInfinity(scaleEst) OrElse scaleEst <= 0.0R Then scaleEst = 1.0R

            Dim tmpCachedMeans As List(Of (Double(), Double(,))) = gee.pCachedMeans
            Dim tmpEndogLi As List(Of Double()) = gee.pEndogLi
            Dim tmpTimeLi As List(Of Double()) = gee.pTimeLi
            Dim dict As Dictionary(Of Double, Integer) = gee.pUniqueTimesDict

            For g = 0 To gee.NoGroup - 1
                Dim expval() As Double = tmpCachedMeans(g).Item1
                Dim endog() As Double = tmpEndogLi(g)
                Dim times() As Double = tmpTimeLi(g)
                Dim n As Integer = expval.Length
                If n <= 1 Then Continue For

                Dim resid(n - 1) As Double, sdev(n - 1) As Double
                For j = 0 To n - 1
                    Dim v As Double = gee.Family.Variance(expval(j))
                    If v < 0.000000000001 Then v = 0.000000000001
                    sdev(j) = Math.Sqrt(v)
                Next

                resid = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(endog, expval), sdev, tmpTrace)
                If tmpTrace <> String.Empty Then strTrace &= Environment.NewLine & tmpTrace

                For a = 0 To n - 2
                    If Not dict.ContainsKey(times(a)) Then Continue For
                    Dim ia As Integer = dict.Item(times(a))
                    For b = a + 1 To n - 1
                        If Not dict.ContainsKey(times(b)) Then Continue For
                        Dim ib As Integer = dict.Item(times(b))
                        If ia = ib Then Continue For

                        crossProducts(ia, ib) += resid(a) * resid(b)
                        crossProducts(ib, ia) = crossProducts(ia, ib)
                        pairCounts(ia, ib) += 1.0R
                        pairCounts(ib, ia) = pairCounts(ia, ib)
                    Next
                Next
            Next

            For lag = 1 To q - 1
                Dim lagNumer As Double = 0.0R
                Dim lagDenom As Double = 0.0R

                For i = 0 To q - 1 - lag
                    Dim count As Double = pairCounts(i, i + lag)
                    If count <= 0.0R Then Continue For

                    Dim denom As Double
                    If gee.UseP Then
                        If count >= gee.Nparams Then
                            denom = (count - gee.Nparams) * scaleEst
                        Else
                            'Match the existing unstructured-working-correlation fallback for sparse pairs.
                            denom = count * scaleEst
                        End If
                    Else
                        denom = count * scaleEst
                    End If

                    If denom <= 0.0R OrElse Double.IsNaN(denom) OrElse Double.IsInfinity(denom) Then Continue For

                    lagNumer += crossProducts(i, i + lag)
                    lagDenom += denom
                Next

                Dim rho As Double = 0.0R
                If lagDenom > 0.0R Then rho = lagNumer / lagDenom
                If Double.IsNaN(rho) OrElse Double.IsInfinity(rho) Then rho = 0.0R
                If rho > 0.99R Then rho = 0.99R
                If rho < -0.99R Then rho = -0.99R

                For i = 0 To q - 1 - lag
                    corr(i, i + lag) = rho
                    corr(i + lag, i) = rho
                Next
            Next

            Dim iErr As Integer = 0
            Dim testChol(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(corr, iErr, False)
            If iErr > 0 Then
                corr = StatFunc.CovNearest(corr, 0.01)
                For i = 0 To q - 1
                    corr(i, i) = 1.0R
                Next
            End If

            Me.pDepParams = corr
        End Sub

        Public Overrides Function covarianceMatrix(endog_expval() As Double, gee As GEE, index As Integer) As Double(,)
            If gee.IsWeightedFullCorrelationRequest Then Return gee.WeightedFullClusterMatrix(index)
            Dim out(,) As Double
            If Me.pDepParams Is Nothing Then Me.pDepParams = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.IdentityMatrix(Math.Max(1, gee.pUniqueTimesDict.Count) - 1)

            If gee.hasTime Then
                Dim time_li As List(Of Double()) = gee.pTimeLi
                Dim dict As Dictionary(Of Double, Integer) = gee.pUniqueTimesDict
                ReDim out(time_li(index).GetUpperBound(0), time_li(index).GetUpperBound(0))

                Dim i As Integer = 0
                For Each idi In time_li(index)
                    Dim j As Integer = 0
                    For Each idj In time_li(index)
                        out(i, j) = Me.pDepParams(dict.Item(idi), dict.Item(idj))
                        j += 1
                    Next idj
                    i += 1
                Next idi
            Else
                Dim endog_li As List(Of Double()) = gee.pEndogLi
                ReDim out(endog_li(index).GetUpperBound(0), endog_li(index).GetUpperBound(0))
                For i = 0 To endog_li(index).GetUpperBound(0)
                    For j = 0 To endog_li(index).GetUpperBound(0)
                        out(i, j) = Me.pDepParams(i, j)
                    Next
                Next
            End If

            Return out
        End Function
    End Class


    ''' <summary>
    ''' Implements the unstructured working‑correlation matrix for GEE.  
    ''' All pairwise correlations are estimated freely without constraints.
    ''' </summary>
    Public Class Unstructured
        Inherits GEEcovStruct

        Public Overrides Function tostring() As String
            Return "Unstructured"
        End Function

        ''' <summary>
        ''' Solves the covariance system by:
        ''' <list type="bullet">
        '''   <item><description>Constructing the full covariance matrix</description></item>
        '''   <item><description>Scaling by variance function</description></item>
        '''   <item><description>Attempting Cholesky factorization</description></item>
        '''   <item><description>Applying nearest‑positive‑definite correction if needed</description></item>
        ''' </list>
        ''' </summary>
        Public Overrides Function DepParams(gee As GEE, Optional bFullCov As Boolean = True) As Double(,)
            If gee.IsWeightedFullCorrelationRequest Then Return gee.WeightedFullGlobalMatrix(Not bFullCov)
            Return MyBase.DepParams(gee, bFullCov)
        End Function

        Public Overrides Sub covarianceMatrixSolve(expval() As Double, index As Integer, gee As GEE, stDev() As Double,
                                               wdmat(,) As Double, wresid() As Double,
                                               ByRef res_wdmat(,) As Double, ByRef res_wresid() As Double,
                                               ByRef Optional strTrace As String = Nothing)
            If gee.IsWeightedFullCorrelationRequest Then
                gee.SolveWeightedFullWorking(index, stDev, wdmat, wresid, res_wdmat, res_wresid)
                Return
            End If

            Dim vco(,) As Double = Nothing, iErr As Integer, bSuccess As Boolean

            Dim vmat(,) As Double = covarianceMatrix(expval, gee, index)
            Dim tmp(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.OuterProduct(stDev, stDev)

            For i = 0 To vmat.GetUpperBound(0)
                For k = 0 To vmat.GetUpperBound(1)
                    vmat(i, k) = vmat(i, k) * tmp(i, k)
                Next
            Next

            Dim threshold As Double = 0.01
            'Factor the covariance matrix.  If the factorization fails, attempt to condition it into a factorizable matrix.
            For i = 0 To 20
                iErr = 0
                vco = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(vmat, iErr, False)
                If iErr > 0 Then 'MatrixType not positive-definite. Compute pseudoinverse
                    strTrace = strTrace & " WARNING: CHOLESKY. bmat Not positive-definite. Calling CovNearest." & Environment.NewLine
                    strTrace = strTrace & " i=" & Convert.ToString(i, System.Globalization.CultureInfo.CurrentCulture) & " vmat=" &
                                GEECoreFormatting.ArrayToString(vmat) & " treshold=" & threshold.ToString(System.Globalization.CultureInfo.CurrentCulture) &
                                " bSuccess=" & bSuccess.ToString() & Environment.NewLine
                    bSuccess = False
                    vmat = StatFunc.CovNearest(vmat, threshold)
                    threshold *= 2
                Else
                    bSuccess = True
                    Exit For
                End If
            Next

            If Not bSuccess Then
                ' Last resort if we still cannot factor the covariance matrix.
                For i = 0 To vmat.GetUpperBound(0)
                    For k = 0 To vmat.GetUpperBound(1)
                        If i <> k Then vmat(i, k) = 0
                    Next
                Next
                CoreServices.Log($"WARNING: CovNearest was Not successful. Using vmat.  vmat={GEECoreFormatting.ArrayToString(vmat)}", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
                strTrace &= $"WARNING: CovNearest was not successful. Using vmat.  vmat={GEECoreFormatting.ArrayToString(vmat)}"
                vco = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(vmat, iErr, False)
            End If

            res_wdmat = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(vco, wdmat)
            res_wresid = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(vco, wresid)
        End Sub

        ''' <summary>
        ''' Updates the full unstructured correlation matrix using standardized
        ''' residual cross‑products aggregated across clusters.  
        ''' Applies SPSS‑style small‑sample corrections when <c>gee.UseP</c> is True.
        ''' </summary>
        Public Overrides Sub updateAssoc(gee As GEE, ByRef Optional strTrace As String = Nothing)
            Dim tmpTrace As String = String.Empty, wsum As Double
            Dim tmpTimeLi As List(Of Double()) = gee.pTimeLi
            Dim tmpCachedMeans As List(Of (Double(), Double(,))) = gee.pCachedMeans
            Dim tmpEndogLi As List(Of Double()) = gee.pEndogLi

            Dim dict As Dictionary(Of Double, Integer) = gee.pUniqueTimesDict 'dictionary - unique time values, counts
            Dim q As Integer = dict.Count
            Dim cov(q - 1, q - 1) As Double, csum(q - 1, q - 1) As Double 'it automaticialy initialize all elements to 0

            Dim scaleEst As Double = 0.0
            Dim lg0 As Double = 0.0
            For i = 0 To gee.NoGroup - 1
                Dim expval() As Double = tmpCachedMeans(i).Item1
                Dim endog() As Double = tmpEndogLi(i)
                Dim ix() As Double = tmpTimeLi(i)

                Dim resid(expval.GetUpperBound(0)) As Double, sdev(expval.GetUpperBound(0)) As Double
                For j = 0 To expval.GetUpperBound(0)
                    Dim v As Double = gee.Family.Variance(expval(j))
                    If v < 0.000000000001 Then v = 0.000000000001
                    sdev(j) = Math.Sqrt(v)
                Next


                resid = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Subtract(endog, expval), sdev, tmpTrace)
                If tmpTrace <> String.Empty Then strTrace = strTrace & Environment.NewLine & tmpTrace
                Dim ssr As Double = SumSq(resid)
                Dim ii As Integer = 0
                For Each id1 In ix
                    Dim jj As Integer = 0
                    For Each id2 In ix
                        csum(dict.Item(id1), dict.Item(id2)) += 1
                        cov(dict.Item(id1), dict.Item(id2)) += (resid(ii) * resid(jj)) 'tmp(dict.Item(id1), dict.Item(id2))
                        jj += 1
                    Next id2
                    ii += 1
                Next id1
                wsum += ix.Length
                scaleEst += ssr
            Next


            If gee.UseP Then
                scaleEst = scaleEst / (wsum - gee.Nparams)
            Else
                'do not use the n-p correction for dispersion and correlation estimates, as in Liang and Zeger.
                'This can be useful when the number of observations is small, as subtracting p may yield correlations greater than 1.
                scaleEst /= wsum
            End If

            For i = 0 To csum.GetUpperBound(0)
                For j = 0 To csum.GetUpperBound(1)
                    If gee.UseP Then
                        If csum(i, j) >= gee.Nparams Then
                            csum(i, j) = (csum(i, j) - gee.Nparams) * scaleEst
                        Else 'this is based on SPSS alogorithms 22, pg 442/443 note
                            csum(i, j) *= scaleEst
                        End If
                    Else
                        csum(i, j) *= scaleEst 'do not use the n-p correction for dispersion and correlation estimates, as in Liang and Zeger. This can be useful when the number of observations is small, as subtracting p may yield correlations greater than 1.
                    End If
                Next
            Next
            cov = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.Divide(cov, csum, tmpTrace)
            If tmpTrace <> String.Empty Then strTrace &= Environment.NewLine & tmpTrace

            For i = 0 To cov.GetUpperBound(0)
                For j = 0 To cov.GetUpperBound(1)
                    If i = j Then cov(i, j) = 1.0
                Next
            Next

            Me.pDepParams = cov
        End Sub

        ''' <summary>
        ''' Returns the appropriate submatrix of the full unstructured correlation
        ''' matrix for the current cluster, based on observed time points.
        ''' </summary>
        Public Overrides Function covarianceMatrix(endog_expval() As Double, gee As GEE, index As Integer) As Double(,)
            If gee.IsWeightedFullCorrelationRequest Then Return gee.WeightedFullClusterMatrix(index)
            Dim out(,) As Double
            If pDepParams Is Nothing Then Me.pDepParams = Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.IdentityMatrix(gee.pUniqueTimesDict.Count - 1)
            If gee.hasTime Then
                'TODO: need to test this on live data. I assume that the subset of the pDepParams matrix should be returned
                ' based on what times we have in the current cluster

                Dim time_li As List(Of Double()) = gee.pTimeLi
                Dim dict As Dictionary(Of Double, Integer) = gee.pUniqueTimesDict 'dictionary - unique time values, counts
                ReDim out(time_li(index).GetUpperBound(0), time_li(index).GetUpperBound(0))

                Dim i As Integer = 0
                For Each idi In time_li(index)
                    Dim j As Integer = 0
                    For Each idj In time_li(index)
                        out(i, j) = pDepParams(dict.Item(idi), dict.Item(idj))
                        j += 1
                    Next idj
                    i += 1
                Next idi
            Else
                Dim endog_li As List(Of Double()) = gee.pEndogLi
                ReDim out(endog_li(index).GetUpperBound(0), endog_li(index).GetUpperBound(0))
                For i = 0 To endog_li(index).GetUpperBound(0)
                    For j = 0 To endog_li(index).GetUpperBound(0)
                        out(i, j) = pDepParams(i, j)
                    Next
                Next
            End If

            Return out
        End Function

    End Class
    Friend NotInheritable Class WeightedCorrelationWorkLimitException
        Inherits InvalidOperationException
        Friend Sub New(message As String)
            MyBase.New(message)
        End Sub
    End Class

    Friend NotInheritable Class WeightedCorrelationWorkBudget
        Friend Const Limit As Long = 10000000000L
        Private pUsed As Long
        Friend ReadOnly Property Used As Long
            Get
                Return pUsed
            End Get
        End Property
        Friend Sub Charge(units As Long, purpose As String)
            If units < 0L OrElse units > Limit - pUsed Then Throw New WeightedCorrelationWorkLimitException("Weighted GEE main correlation algebra-work proxy budget exhausted before " & purpose & "; used=" & pUsed.ToString(System.Globalization.CultureInfo.InvariantCulture) & "; limit=" & Limit.ToString(System.Globalization.CultureInfo.InvariantCulture) & ". This proxy is not CPU time or a mathematical infeasibility claim; auxiliary/reference work has its separate 256-attempt bound.")
            pUsed += units
        End Sub
    End Class

    Friend NotInheritable Class WeightedAssociationState
        Private ReadOnly pKind As String
        Private ReadOnly pN As Integer
        Private ReadOnly pP As Integer
        Private ReadOnly pUseP As Boolean
        Private ReadOnly pSizes() As Integer
        Private ReadOnly pMaps As New List(Of Integer())
        Private ReadOnly pWeights As New List(Of Double())
        Private ReadOnly pPairs As New List(Of (Integer, Integer))
        Private ReadOnly pCounts(,) As Integer
        Private ReadOnly pCellWeights(,) As Double
        Private ReadOnly pNormalizers() As Double
        Private ReadOnly pBudget As WeightedCorrelationWorkBudget
        Private ReadOnly pMaximum As Integer
        Private ReadOnly pQ As Integer
        Private ReadOnly pDimension As Integer
        Private ReadOnly pPairCount As Long
        Private ReadOnly pPointCost As Long
        Private ReadOnly pSparseFallbacks As Integer
        Private ReadOnly pOmittedCells As Integer
        Private ReadOnly pAdjacentCount As Long
        Private ReadOnly pAdjacentWeight As Double
        Private ReadOnly pWeightSum As Double
        Private pParameters() As Double
        Private pMoments() As Double
        Private pRepair As WeightedWorkingCorrelationRepair
        Private pArCondition As Double = Double.NaN
        Private pArGuard As Double = Double.NaN

        Friend Sub New(gee As GEE, kind As String, budget As WeightedCorrelationWorkBudget)
            pKind = kind : pN = gee.Nobs : pP = gee.Nparams : pUseP = gee.UseP : pBudget = budget
            pSizes = gee.pEndogLi.Select(Function(values) values.Length).ToArray() : pMaximum = pSizes.Max()
            Dim totalCubic As Long = 0L, pairCount As Long = 0L, adjacentCount As Long = 0L, weightSum As Double = 0.0, adjacentWeight As Double = 0.0
            For group As Integer = 0 To pSizes.Length - 1
                CoreServices.Regression.ThrowIfCancellationRequested("Weighted GEE association admission cancelled.")
                Dim weights() As Double = gee.ClusterObservationWeights(group) : pWeights.Add(weights)
                weightSum += weights.Sum() : adjacentCount += pSizes(group) - 1L
                For row As Integer = 1 To weights.Length - 1 : adjacentWeight += Math.Sqrt(weights(row - 1)) * Math.Sqrt(weights(row)) : Next
                If kind <> "Autoregressive" Then
                    If pSizes(group) > 128 Then Throw New NotSupportedException("Weighted " & kind & " actual cluster order exceeds the bounded 128-slot working map or contains duplicate mapped visits; no matrix was allocated.")
                    pairCount += CLng(pSizes(group)) * (pSizes(group) - 1L) \ 2L
                    totalCubic += CLng(pSizes(group)) * pSizes(group) * pSizes(group)
                End If
            Next
            pWeightSum = weightSum : pAdjacentCount = adjacentCount : pAdjacentWeight = adjacentWeight : pPairCount = pairCount
            pQ = If(kind = "Autoregressive", pMaximum, gee.pUniqueTimesDict.Count)
            If kind <> "Autoregressive" AndAlso pQ > 128 Then Throw New NotSupportedException("Weighted " & kind & " has more than 128 effective global visit slots; the bounded working-matrix budget is unavailable, not mathematically infeasible.")
            If kind <> "Autoregressive" AndAlso pairCount > 1048576L Then Throw New NotSupportedException("Weighted " & kind & " exceeds the 1048576 physical-pair working budget; no association fit was started.")
            Dim associationCount As Integer = If(kind = "Autoregressive", If(pMaximum > 1, 1, 0), If(kind = "Toeplitz", pQ - 1, CInt(CLng(pQ) * (pQ - 1L) \ 2L)))
            pDimension = pP + associationCount
            If pDimension > 128 Then Throw New NotSupportedException("Weighted " & kind & " mean plus association dimension exceeds the bounded 128-column coupled-solve budget; no joint Jacobian was allocated.")
            If kind = "Autoregressive" AndAlso associationCount > 0 AndAlso (pAdjacentWeight <= 0.0 OrElse (pUseP AndAlso pAdjacentCount <= pP)) Then Throw New NotSupportedException("Weighted AR(1) adjacent-pair moment is unidentified or has nonpositive corrected pair degrees of freedom; no association fit was started.")
            pPointCost = 8L * pN * pP * pP + pN + If(kind = "Autoregressive", CLng(pMaximum), 8L * pairCount + 2L * totalCubic)
            If pPointCost > WeightedCorrelationWorkBudget.Limit Then Throw New NotSupportedException("Weighted " & kind & " exceeds the main correlation algebra-work proxy for even one point; no numerical fit was started.")
            pCounts = New Integer(If(kind = "Autoregressive", 0, pQ - 1), If(kind = "Autoregressive", 0, pQ - 1)) {}
            pCellWeights = New Double(If(kind = "Autoregressive", 0, pQ - 1), If(kind = "Autoregressive", 0, pQ - 1)) {}
            pNormalizers = New Double(associationCount - 1) {}
            If kind <> "Autoregressive" Then
                For group As Integer = 0 To pSizes.Length - 1
                    Dim map(pSizes(group) - 1) As Integer, seen As New HashSet(Of Integer)
                    For row As Integer = 0 To map.Length - 1
                        map(row) = gee.pUniqueTimesDict(gee.pTimeLi(group)(row))
                        If Not seen.Add(map(row)) Then Throw New NotSupportedException("Weighted " & kind & " requires distinct within-cluster time labels: duplicate mapped visits would make the actual working block singular. No row was silently removed.")
                    Next
                    pMaps.Add(map)
                    For first As Integer = 0 To map.Length - 2
                        For second As Integer = first + 1 To map.Length - 1
                            Dim a As Integer = Math.Min(map(first), map(second)), b As Integer = Math.Max(map(first), map(second))
                            pCounts(a, b) += 1 : pCellWeights(a, b) += Math.Sqrt(pWeights(group)(first)) * Math.Sqrt(pWeights(group)(second))
                        Next
                    Next
                Next
                Dim sparse As Integer = 0, omitted As Integer = 0
                For a As Integer = 0 To pQ - 2
                    For b As Integer = a + 1 To pQ - 1
                        Dim count As Integer = pCounts(a, b), correction As Double = CellCorrection(count)
                        If pUseP AndAlso count > 0 AndAlso count < pP Then sparse += 1
                        If pUseP AndAlso count = pP Then omitted += 1
                        If kind = "Unstructured" Then
                            If count = 0 OrElse correction <= 0.0 Then Throw New NotSupportedException("Weighted Unstructured association requires every global visit pair with a positive corrected normalizer; a missing pair or count equal to p with UseP is undefined. No zero completion was performed.")
                            pPairs.Add((a, b))
                            Dim normalizer As Double = pCellWeights(a, b) * correction
                            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(normalizer) OrElse normalizer <= 0.0 Then Throw New NotSupportedException("Weighted Unstructured corrected pair weight is not finitely representable; no zero completion was performed.")
                            pNormalizers(pPairs.Count - 1) = normalizer
                        ElseIf count > 0 AndAlso correction > 0.0 Then
                            Dim normalizer As Double = pCellWeights(a, b) * correction
                            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(normalizer) OrElse normalizer <= 0.0 Then Throw New NotSupportedException("Weighted Toeplitz corrected pair weight is not finitely representable.")
                            pNormalizers(b - a - 1) += normalizer
                        End If
                    Next
                Next
                If kind = "Toeplitz" AndAlso pNormalizers.Any(Function(value) value <= 0.0 OrElse Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(value)) Then Throw New NotSupportedException("Weighted Toeplitz association requires at least one usable global pair cell for every slot lag; a wholly unidentified lag is unavailable. No zero lag was invented.")
                pSparseFallbacks = sparse : pOmittedCells = omitted
            End If
            pParameters = New Double(associationCount - 1) {} : pMoments = Enumerable.Repeat(Double.NaN, associationCount).ToArray()
            If kind = "Autoregressive" Then pBudget.Charge(pMaximum, "initial AR working-condition bound")
            Dim reason As String = Nothing
            If Not TrySetParameters(pParameters, reason) Then Throw New InvalidOperationException("Weighted " & kind & " could not establish its identity initial working map: " & reason)
        End Sub

        Private Function CellCorrection(count As Integer) As Double
            If pUseP AndAlso count >= pP Then Return CDbl(count - pP) / count
            Return 1.0
        End Function

        Friend ReadOnly Property Dimension As Integer
            Get
                Return pDimension
            End Get
        End Property
        Friend ReadOnly Property AssociationCount As Integer
            Get
                Return pParameters.Length
            End Get
        End Property
        Friend ReadOnly Property AxisSize As Integer
            Get
                Return pQ
            End Get
        End Property
        Friend ReadOnly Property IsAutoregressive As Boolean
            Get
                Return pKind = "Autoregressive"
            End Get
        End Property
        Friend ReadOnly Property ArParameter As Double
            Get
                Return If(pParameters.Length = 0, 0.0, pParameters(0))
            End Get
        End Property
        Friend Sub ChargePoint()
            pBudget.Charge(pPointCost, "candidate mean/moment evaluation")
        End Sub
        Friend Function Parameters() As Double()
            Return DirectCast(pParameters.Clone(), Double())
        End Function

        Friend Function EvaluateMoments(gee As GEE) As Double()
            Dim result(pParameters.Length - 1) As Double
            If result.Length = 0 Then Return result
            Dim cross(If(IsAutoregressive, 0, pQ - 1), If(IsAutoregressive, 0, pQ - 1)) As Double
            Dim lag0 As Double = 0.0, lag1 As Double = 0.0
            For group As Integer = 0 To pSizes.Length - 1
                CoreServices.Regression.ThrowIfCancellationRequested("Weighted GEE association moments cancelled.")
                Dim means() As Double = gee.pCachedMeans(group).Item1, observed() As Double = gee.pEndogLi(group), residual(means.Length - 1) As Double
                For row As Integer = 0 To residual.Length - 1 : residual(row) = (observed(row) - means(row)) / Math.Sqrt(Math.Max(0.000000000001R, gee.Family.Variance(means(row)))) : Next
                If IsAutoregressive Then
                    If means.Length > 1 Then
                        For row As Integer = 0 To residual.Length - 1
                            lag0 += pWeights(group)(row) * residual(row) * residual(row)
                            If row > 0 Then lag1 += Math.Sqrt(pWeights(group)(row - 1)) * Math.Sqrt(pWeights(group)(row)) * residual(row - 1) * residual(row)
                        Next
                    End If
                Else
                    For first As Integer = 0 To residual.Length - 2
                        For second As Integer = first + 1 To residual.Length - 1
                            Dim a As Integer = Math.Min(pMaps(group)(first), pMaps(group)(second)), b As Integer = Math.Max(pMaps(group)(first), pMaps(group)(second))
                            cross(a, b) += Math.Sqrt(pWeights(group)(first)) * Math.Sqrt(pWeights(group)(second)) * residual(first) * residual(second)
                        Next
                    Next
                End If
            Next
            If IsAutoregressive Then
                Dim scaleCorrection As Double = If(pUseP, CDbl(pN - pP) / pN, 1.0), pairCorrection As Double = If(pUseP, CDbl(pAdjacentCount - pP) / pAdjacentCount, 1.0)
                result(0) = (lag1 / (pAdjacentWeight * pairCorrection)) / (lag0 / (pWeightSum * scaleCorrection))
            Else
                Dim scale As Double = gee.EstimateScale(True)
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(scale) OrElse scale <= 0.0 Then Throw New GEE.WeightedNumericalException("Weighted " & pKind & " association requires a finite positive forced Pearson scale; no scale substitute was used.")
                If pKind = "Unstructured" Then
                    For index As Integer = 0 To pPairs.Count - 1 : result(index) = cross(pPairs(index).Item1, pPairs(index).Item2) / (scale * pNormalizers(index)) : Next
                Else
                    For a As Integer = 0 To pQ - 2
                        For b As Integer = a + 1 To pQ - 1
                            If pCounts(a, b) > 0 AndAlso CellCorrection(pCounts(a, b)) > 0.0 Then result(b - a - 1) += cross(a, b)
                        Next
                    Next
                    For index As Integer = 0 To result.Length - 1 : result(index) /= scale * pNormalizers(index) : Next
                End If
            End If
            If Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(result) Then Throw New GEE.WeightedNumericalException("Weighted " & pKind & " association moment is undefined or outside finite numerical representation; no clamp or zero replacement was applied.")
            Return result
        End Function

        Friend Sub RecordMoments(moments() As Double)
            pMoments = DirectCast(moments.Clone(), Double())
        End Sub
        Friend Function TrySetParameters(parameters() As Double, ByRef reason As String) As Boolean
            If parameters Is Nothing OrElse parameters.Length <> pParameters.Length OrElse Not Global.BESHStatNG.Core.Matrix.MatrixArithmeticCore.VectorIsFinite(parameters) Then reason = "raw association vector is not finite or aligned" : Return False
            Dim same As Boolean = True
            For index As Integer = 0 To parameters.Length - 1
                If BitConverter.DoubleToInt64Bits(parameters(index)) <> BitConverter.DoubleToInt64Bits(pParameters(index)) Then same = False : Exit For
            Next
            If same AndAlso (pRepair IsNot Nothing OrElse (IsAutoregressive AndAlso Global.BESHStatNG.Core.AppInfrastructure.IsFinite(pArCondition))) Then Return True
            If IsAutoregressive Then
                Dim rho As Double = If(parameters.Length = 0, 0.0, parameters(0)), condition As Double = 0.0, guard As Double = 0.0
                If Not TryArCondition(rho, condition, guard) Then reason = "AR rho is outside its strictly interior, certified positional working-correlation domain" : Return False
                pParameters = DirectCast(parameters.Clone(), Double()) : pArCondition = condition : pArGuard = guard
                Return True
            End If
            Dim raw(pQ - 1, pQ - 1) As Double
            For a As Integer = 0 To pQ - 1 : raw(a, a) = 1.0 : Next
            If pKind = "Toeplitz" Then
                For a As Integer = 0 To pQ - 2
                    For b As Integer = a + 1 To pQ - 1 : raw(a, b) = parameters(b - a - 1) : raw(b, a) = raw(a, b) : Next
                Next
            Else
                For index As Integer = 0 To pPairs.Count - 1 : raw(pPairs(index).Item1, pPairs(index).Item2) = parameters(index) : raw(pPairs(index).Item2, pPairs(index).Item1) = parameters(index) : Next
            End If
            Try
                Dim repaired As WeightedWorkingCorrelationRepair = GEEcovStructUtils.RepairWeightedWorkingCorrelation(raw, pBudget)
                pParameters = DirectCast(parameters.Clone(), Double()) : pRepair = repaired
                Return True
            Catch failure As GEE.WeightedNumericalException
                reason = failure.Message : Return False
            End Try
        End Function

        Private Function TryArCondition(rho As Double, ByRef condition As Double, ByRef guard As Double) As Boolean
            Const eps As Double = 0.00000000000000022204460492503131R
            Dim radius As Double = Math.Abs(rho)
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(radius) OrElse radius >= 1.0 Then Return False
            If radius = 0.0 OrElse pMaximum = 1 Then
                condition = 1.0
            Else
                Dim left As Integer = (pMaximum - 1) \ 2, right As Integer = pMaximum - 1 - left
                Dim norm As Double = 1.0, power As Double = 1.0
                For lag As Integer = 1 To right
                    If lag Mod 1024 = 0 Then CoreServices.Regression.ThrowIfCancellationRequested("Weighted AR working-condition bound cancelled.")
                    power = GEEcovStructUtils.WeightedNextUp(power * radius)
                    norm = GEEcovStructUtils.WeightedNextUp(norm + If(lag <= left, GEEcovStructUtils.WeightedNextUp(2.0 * power), power))
                Next
                Dim denominator As Double = GEEcovStructUtils.WeightedNextDown(1.0 - radius)
                Dim inverseNorm As Double = If(pMaximum = 2, GEEcovStructUtils.WeightedNextUp(1.0 / denominator), GEEcovStructUtils.WeightedNextUp(GEEcovStructUtils.WeightedNextUp(1.0 + radius) / denominator))
                condition = GEEcovStructUtils.WeightedNextUp(norm * inverseNorm)
            End If
            guard = GEEcovStructUtils.WeightedNextUp(GEEcovStructUtils.WeightedNextUp(CDbl(pMaximum) * eps) * condition)
            Return Global.BESHStatNG.Core.AppInfrastructure.IsFinite(condition) AndAlso Global.BESHStatNG.Core.AppInfrastructure.IsFinite(guard) AndAlso guard <= Math.Sqrt(eps)
        End Function

        Friend Function GlobalMatrix(raw As Boolean) As Double(,)
            If Not IsAutoregressive Then Return If(raw, pRepair.RawMatrix, pRepair.EffectiveMatrix)
            If raw Then Return New Double(,) {{ArParameter}}
            If pMaximum > 1024 Then Return Nothing
            Return ArMatrix(pMaximum)
        End Function

        Friend Function ClusterMatrix(group As Integer) As Double(,)
            If IsAutoregressive Then
                If pSizes(group) > 1024 Then Return Nothing
                Return ArMatrix(pSizes(group))
            End If
            Dim map() As Integer = pMaps(group), result(map.Length - 1, map.Length - 1) As Double
            For i As Integer = 0 To map.Length - 1
                For j As Integer = 0 To map.Length - 1 : result(i, j) = pRepair.EffectiveEntry(map(i), map(j)) : Next
            Next
            Return result
        End Function

        Private Function ArMatrix(size As Integer) As Double(,)
            Dim result(size - 1, size - 1) As Double
            For i As Integer = 0 To size - 1
                If i Mod 32 = 0 Then CoreServices.Regression.ThrowIfCancellationRequested("Weighted AR dense working-matrix output cancelled.")
                result(i, i) = 1.0
                For j As Integer = i + 1 To size - 1 : result(i, j) = Math.Pow(ArParameter, j - i) : result(j, i) = result(i, j) : Next
            Next
            Return result
        End Function

        Friend NotInheritable Class Snapshot
            Friend ReadOnly Owner As WeightedAssociationState
            Friend ReadOnly Parameters() As Double
            Friend ReadOnly Moments() As Double
            Friend ReadOnly Repair As WeightedWorkingCorrelationRepair
            Friend ReadOnly ArCondition As Double
            Friend ReadOnly ArGuard As Double
            Friend Sub New(ownerState As WeightedAssociationState)
                Owner = ownerState : Parameters = DirectCast(ownerState.pParameters.Clone(), Double()) : Moments = DirectCast(ownerState.pMoments.Clone(), Double())
                Repair = ownerState.pRepair : ArCondition = ownerState.pArCondition : ArGuard = ownerState.pArGuard
            End Sub
        End Class

        Friend Function Capture() As Snapshot
            Return New Snapshot(Me)
        End Function
        Friend Sub Restore(saved As Snapshot)
            If saved Is Nothing OrElse Not Object.ReferenceEquals(saved.Owner, Me) Then Throw New InvalidOperationException("Weighted GEE working-map snapshot does not belong to this current fit.")
            pParameters = DirectCast(saved.Parameters.Clone(), Double()) : pMoments = DirectCast(saved.Moments.Clone(), Double())
            pRepair = saved.Repair : pArCondition = saved.ArCondition : pArGuard = saved.ArGuard
        End Sub

        Friend Function DiagnosticSnapshot() As String()
            Dim culture As System.Globalization.CultureInfo = System.Globalization.CultureInfo.InvariantCulture
            Dim rawText As String = String.Join(",", pParameters.Select(Function(value) value.ToString("R", culture)))
            Dim momentText As String = String.Join(",", pMoments.Select(Function(value) value.ToString("R", culture)))
            Dim rows As New List(Of String)
            If IsAutoregressive Then
                rows.Add("Weighted AR(1) uses effective within-cluster setter occurrence positions, including repeated labels; numeric time distances and missing-label gaps are ignored/compressed. Existing GUI/UDF import ordering occurs before the Core setter. Raw rho=" & rawText & "; current adjacent moment=" & momentText & "; conservative working-condition upper=" & pArCondition.ToString("R", culture) & "; normalized condition guard upper=" & pArGuard.ToString("R", culture) & ". No association shrink or final rho clamp.")
                If pMaximum > 1024 Then rows.Add("The dense positional working-correlation matrix is unavailable above 1024 positions. Analytic AR mean/model/robust fitting remains available; WCORR alone is unavailable and weighted dense bias reduction retains its separate 1024-observation bound.")
            Else
                rows.Add("Weighted " & pKind & " uses global sorted distinct effective observed time-label slots (synthesized occurrence slots without time); raw parameters=" & rawText & "; current raw moments=" & momentText & ". Actual cluster operators use the corresponding principal effective repaired matrix.")
                rows.Add("Weighted global identity shrink: analytic tau=" & pRepair.AnalyticTau.ToString("R", culture) & "; applied tau=" & pRepair.AppliedTau.ToString("R", culture) & "; SVD condition point estimate=" & pRepair.ConditionNumber.ToString("R", culture) & "; condition upper certificate=" & pRepair.ConditionUpperBound.ToString("R", culture) & "; normalized guard upper=" & pRepair.NormalizedGuardUpper.ToString("R", culture) & "; rounding adjusted=" & pRepair.RoundingAdjusted.ToString() & "; reconstruction bound=" & pRepair.SvdResidualBound.ToString("R", culture) & "; U/V orthogonality bounds=" & pRepair.UOrthogonalityBound.ToString("R", culture) & "," & pRepair.VOrthogonalityBound.ToString("R", culture) & ".")
                If pSparseFallbacks > 0 Then rows.Add("Weighted " & pKind & " retains the existing UseP sparse-cell convention: " & pSparseFallbacks.ToString(culture) & " observed global pair cells have count below p and use the uncorrected denominator; weights do not supply frequency degrees of freedom.")
                If pOmittedCells > 0 Then rows.Add("Weighted Toeplitz omitted " & pOmittedCells.ToString(culture) & " global pair cells with count equal to p and zero corrected denominator from both lag sums, preserving the existing per-cell rule.")
            End If
            If AssociationCount = 0 Then rows.Add("Association is unavailable/unidentified for this one-position working structure; effective identity blocks are a convention and only the mean-score root is certified.")
            rows.Add("Weighted main correlation algebra-work proxy used=" & pBudget.Used.ToString(culture) & "; limit=" & WeightedCorrelationWorkBudget.Limit.ToString(culture) & "; candidate cost proxy=" & pPointCost.ToString(culture) & ". This is not CPU time, exact flops or overall-fit cost. Auxiliary/reference work has its separate 256-attempt bound; later covariance/output availability has separate guards.")
            Return rows.ToArray()
        End Function
    End Class

End Namespace
