Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq

Friend NotInheritable Partial Class AncovaReport
    Private Sub JohnsonNeyman()
        If twoWay OrElse input.A.Count <> 2 OrElse covariateNames.Length <> 1 OrElse Not options.Heterogeneous Then
            Warn("ancova.jn-design", T("Johnson–Neyman intervals require one factor with two levels, one covariate and factor-dependent slopes."))
            Return
        End If
        If Not fit.HasErrorVariance Then
            Warn("ancova.jn-variance", T("Johnson–Neyman intervals require positive residual variance."))
            Return
        End If
        Dim low = input.Cells.Max(Function(cell) cell.Min(Function(r) r.X(0)))
        Dim high = input.Cells.Min(Function(cell) cell.Max(Function(r) r.X(0)))
        If low > high Then
            Warn("ancova.jn-overlap", T("Johnson–Neyman intervals are unavailable because the observed groups have no common covariate support."))
            Return
        End If
        Dim center = If(low < 0 AndAlso high > 0, (low + high) / 2, low + (high - low) / 2)
        Dim scale = Math.Max(center - low, high - center)
        Dim intercept = AncovaModel.Difference(model.GridAt(1, 0, 0, center), model.GridAt(0, 0, 0, center))
        Dim scaledSlope = AncovaModel.Difference(model.Slope(1, 0, 0, scale), model.Slope(0, 0, 0, scale))
        If Not AncovaInput.Finite(scale) OrElse (low < high AndAlso scale = 0) OrElse
            scaledSlope.Any(Function(value) Not AncovaInput.Finite(value)) OrElse
            intercept.Any(Function(value) Not AncovaInput.Finite(value)) Then
            JohnsonNeymanPrecision()
            Return
        End If
        Dim d0 = fit.Estimate(intercept), d1 = fit.Estimate(scaledSlope)
        Dim s00 = fit.Covariance(intercept, intercept), s01 = fit.Covariance(intercept, scaledSlope)
        Dim s11 = fit.Covariance(scaledSlope, scaledSlope)
        Dim magnitude = {Math.Abs(d0), Math.Abs(d1), critical * Math.Sqrt(s00), critical * Math.Sqrt(s11)}.Max()
        Dim title = T("Johnson–Neyman: {0} − {1}", input.A(1), input.A(0))
        If Not AncovaInput.Finite(magnitude) Then
            JohnsonNeymanPrecision()
            Return
        End If
        If magnitude = 0 Then magnitude = 1
        d0 /= magnitude
        d1 /= magnitude
        Dim se0 = Math.Sqrt(s00), se1 = Math.Sqrt(s11)
        Dim c0 = critical * se0 / magnitude, c1 = critical * se1 / magnitude
        Dim cross = If(se0 > 0 AndAlso se1 > 0,
            (s01 / Math.Max(se0, se1) / Math.Min(se0, se1)) * c0 * c1, 0)
        Dim aa = (d1 - c1) * (d1 + c1)
        Dim bb = 2 * (d0 * d1 - cross)
        Dim cc = (d0 - c0) * (d0 + c0)
        Dim lower = If(scale = 0, 0, (low - center) / scale)
        Dim upper = If(scale = 0, 0, (high - center) / scale)
        Const boundaryError As Double = 32 * 2.2204460492503131E-16
        Dim test As Func(Of Double, Double) =
            Function(u)
                Dim contrast = intercept.Select(Function(value, i) value + u * scaledSlope(i)).ToArray()
                Return (Math.Abs(fit.Estimate(contrast)) - critical * Math.Sqrt(fit.Covariance(contrast, contrast))) / magnitude
            End Function
        Dim candidates = QuadraticRoots(aa, bb, cc)
        If candidates Is Nothing Then
            JohnsonNeymanPrecision()
            Return
        End If
        Dim lowerEquality = Math.Abs(test(lower)) <= boundaryError
        Dim upperEquality = Math.Abs(test(upper)) <= boundaryError
        Dim roots = candidates.Where(Function(root) root >= lower - boundaryError AndAlso root <= upper + boundaryError).
            Select(Function(root) If(lowerEquality AndAlso Math.Abs(root - lower) <= boundaryError, lower,
                If(upperEquality AndAlso Math.Abs(root - upper) <= boundaryError, upper, root))).
            Where(Function(root) root >= lower AndAlso root <= upper).ToList()
        If aa <> 0 OrElse bb <> 0 OrElse cc <> 0 OrElse low = high Then
            If lowerEquality Then roots.Add(lower)
            If upperEquality Then roots.Add(upper)
        End If
        roots = roots.Distinct().OrderBy(Function(root) root).ToList()
        Dim physical As Func(Of Double, Double) = Function(u) If(u = lower, low, If(u = upper, high, center + u * scale))
        Dim boundaries = roots.Select(physical).ToArray()
        For i = 0 To roots.Count - 1
            Dim check = test(roots(i))
            If Not AncovaInput.Finite(boundaries(i)) OrElse Not AncovaInput.Finite(check) OrElse Math.Abs(check) > boundaryError OrElse
                (scale > 0 AndAlso Math.Abs((boundaries(i) - center) / scale - roots(i)) > 1.0E-10) OrElse
                (i > 0 AndAlso boundaries(i) <= boundaries(i - 1)) Then
                JohnsonNeymanPrecision()
                Return
            End If
        Next
        Dim cuts = {lower, upper}.Concat(roots).Distinct().OrderBy(Function(value) value).ToArray()
        Dim regions As New List(Of Object())
        For i = 0 To Math.Max(0, cuts.Length - 2)
            Dim left = cuts(i), right = cuts(Math.Min(i + 1, cuts.Length - 1))
            Dim middle = left + (right - left) / 2
            Dim sign = test(middle)
            If Not AncovaInput.Finite(sign) OrElse (left < right AndAlso Math.Abs(sign) <= boundaryError AndAlso
                (aa <> 0 OrElse bb <> 0 OrElse cc <> 0)) Then
                JohnsonNeymanPrecision()
                Return
            End If
            If sign > boundaryError Then
                regions.Add({physical(left), physical(right), Not roots.Contains(left) AndAlso test(left) > boundaryError,
                    Not roots.Contains(right) AndAlso test(right) > boundaryError, If(d0 + d1 * middle > 0, input.A(1), input.A(0))})
            End If
        Next
        Table("jn-support", title, {T("Covariate"), T("Common support lower"), T("Common support upper"), T("Boundaries inside support")},
            {New Object() {covariateNames(0), low, high, roots.Count}},
            note:=T("Pointwise two-sided inference. Boundary equality is excluded. The regions do not provide simultaneous coverage."))
        If roots.Count > 0 Then
            Table("jn-boundaries", T("Johnson–Neyman boundaries"), {covariateNames(0)},
                boundaries.Select(Function(value) New Object() {value}))
        End If
        If regions.Count > 0 Then
            Table("jn-regions", T("Significant regions within common support"), {T("From"), T("To"), T("Include from"), T("Include to"), T("Higher fitted response")}, regions)
        Else
            Warn("ancova.jn-no-region", T("There is no significant pointwise difference within common observed support."))
        End If
    End Sub

    Private Sub JohnsonNeymanPrecision()
        Warn("ancova.jn-precision", T("Johnson–Neyman boundaries could not be resolved at this numeric scale."))
    End Sub

    Friend Shared Function QuadraticRoots(a As Double, b As Double, c As Double) As Double()
        If a = 0 Then Return If(b = 0, Array.Empty(Of Double)(), {-c / b})
        If b = 0 AndAlso c = 0 Then Return {0.0}
        Dim product = 4 * a * c
        Dim discriminant = b * b - product
        Dim roundoff = (b * b + Math.Abs(product)) * 8.8817841970012523E-16
        If discriminant < -roundoff Then Return Array.Empty(Of Double)()
        If Math.Abs(discriminant) <= roundoff Then
            If discriminant = 0 AndAlso ProductError(b, b, b * b) = ProductError(4 * a, c, product) Then
                Return {-b / (2 * a)}
            End If
            Return Nothing
        End If
        Dim root = Math.Sqrt(discriminant)
        Dim q = -0.5 * (b + If(b >= 0, root, -root))
        Return {q / a, c / q}.OrderBy(Function(value) value).ToArray()
    End Function

    ' Coefficients are normalized before multiplication. Splitting each operand
    ' recovers the rounding residual and identifies an exact double root.
    Private Shared Function ProductError(a As Double, b As Double, product As Double) As Double
        Const splitter As Double = 134217729.0
        Dim partA = splitter * a, partB = splitter * b
        Dim highA = partA - (partA - a), highB = partB - (partB - b)
        Dim lowA = a - highA, lowB = b - highB
        Return ((highA * highB - product) + highA * lowB + lowA * highB) + lowA * lowB
    End Function
End Class
