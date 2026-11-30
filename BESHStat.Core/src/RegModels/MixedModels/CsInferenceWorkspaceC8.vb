Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core.Matrix

Namespace regression
    ''' <summary>NONSHIPPING opt-in workspace at a supplied, frozen CS REML solution.
    ''' No fitting, theta updates, model selection, or coverage assertion.</summary>
    Public NotInheritable Class CsInferenceWorkspaceC8
        Private Sub New()
        End Sub

        Private Shared Function Finite(v As Double) As Boolean
            Return Not Double.IsNaN(v) AndAlso Not Double.IsInfinity(v)
        End Function

        Private Shared Function Inv(a As Double(,)) As Double(,)
            Dim code As Integer = 0
            Return MatrixDecompositionCore.InvertMatrix(a, "CHOL", code, False)
        End Function

        Private Shared Function Mul(a As Double(,), b As Double(,)) As Double(,)
            Return MatrixArithmeticCore.Multiply(a, b)
        End Function

        Private Shared Function Tr(a As Double(,)) As Double
            Dim value As Double = 0.0R
            For j As Integer = 0 To a.GetLength(0) - 1
                value += a(j, j)
            Next
            Return value
        End Function

        Private Shared Function Quad(a As Double(,), z As Double(,)) As Double
            Dim zz As Double(,) = MatrixArithmeticCore.Transpose(z)
            Return Mul(Mul(zz, a), z)(0, 0)
        End Function

        ''' <summary>Frozen V supplied as [diagonal variance, common covariance].
        ''' Affine chart V=vI+cK has D2V=0. Nonlinear control uses retained C7 chart.
        ''' Three scheduled visits, complete-case observations within subjects; blocks may
        ''' omit visits. Expected/observed use identical analytic first/second derivatives.
        ''' Resource bounds are for this research helper only, not a production election.</summary>
        Public Shared Function TryBuild(yInput As Double(), xInput As Double(,), subjectInput As Integer(),
                                        covarianceInput As Double(), expectedInformation As Boolean, affineChart As Boolean,
                                        ByRef ws As MixedModelKrWorkspace, ByRef beta As Double(),
                                        ByRef information As Double(,), ByRef message As String) As Boolean
            ws = Nothing : beta = Nothing : information = Nothing : message = String.Empty
            Try
                If yInput Is Nothing OrElse xInput Is Nothing OrElse subjectInput Is Nothing OrElse covarianceInput Is Nothing Then
                    message = "Missing frozen workspace input." : Return False
                End If
                Dim n As Integer = yInput.Length, p As Integer = xInput.GetLength(1)
                If n < 4 OrElse n > 128 OrElse p < 1 OrElse p > 8 OrElse n <= p OrElse
                   xInput.GetLength(0) <> n OrElse subjectInput.Length <> n OrElse covarianceInput.Length <> 2 Then
                    message = "Outside bounded CS research workspace domain." : Return False
                End If
                Dim y As Double() = DirectCast(yInput.Clone(), Double())
                Dim x As Double(,) = DirectCast(xInput.Clone(), Double(,))
                Dim ids As Integer() = DirectCast(subjectInput.Clone(), Integer())
                Dim theta As Double() = DirectCast(covarianceInput.Clone(), Double())
                For Each value As Double In y
                    If Not Finite(value) Then message = "Nonfinite response." : Return False
                Next
                For Each value As Double In x
                    If Not Finite(value) Then message = "Nonfinite design." : Return False
                Next
                If Not Finite(theta(0)) OrElse Not Finite(theta(1)) Then message = "Nonfinite theta." : Return False
                Dim variance As Double = theta(0), commonCovariance As Double = theta(1)
                Dim rho As Double = commonCovariance / variance
                Dim logistic As Double = (rho + 0.5R) / 1.5R
                Dim rp As Double = 1.5R * logistic * (1.0R - logistic)
                Dim rpp As Double = rp * (1.0R - 2.0R * logistic)
                If Not Finite(variance) OrElse variance <= 0.0R OrElse Not Finite(commonCovariance) OrElse rho <= -0.5R OrElse rho >= 1.0R Then
                    message = "Degenerate frozen CS chart." : Return False
                End If
                If Not affineChart Then theta = {0.5R * Math.Log(variance), Math.Log(logistic / (1.0R - logistic))}
                Dim groups As New SortedDictionary(Of Integer, List(Of Integer))()
                For i As Integer = 0 To n - 1
                    If Not groups.ContainsKey(ids(i)) Then groups.Add(ids(i), New List(Of Integer)())
                    groups(ids(i)).Add(i)
                Next
                If groups.Count < 2 OrElse groups.Count > 64 Then message = "Subject bound." : Return False
                Dim iv(n - 1, n - 1), d0(n - 1, n - 1), d1(n - 1, n - 1) As Double
                Dim dd00(n - 1, n - 1), dd01(n - 1, n - 1), dd11(n - 1, n - 1) As Double
                Dim blocks As New List(Of MixedModelKrBlock)()
                For Each g As List(Of Integer) In groups.Values
                    Dim m As Integer = g.Count
                    If m > 3 Then message = "More than three visits in a subject." : Return False
                    Dim v(m - 1, m - 1), xb(m - 1, p - 1), dv(1, m - 1, m - 1), ddv(1, 1, m - 1, m - 1) As Double
                    For i As Integer = 0 To m - 1
                        For j As Integer = 0 To p - 1
                            xb(i, j) = x(g(i), j)
                        Next
                        For j As Integer = 0 To m - 1
                            Dim off As Double = If(i = j, 0.0R, 1.0R)
                            v(i, j) = If(i = j, variance, commonCovariance)
                            If affineChart Then
                                dv(0, i, j) = If(i = j, 1.0R, 0.0R)
                                dv(1, i, j) = off
                            Else
                            dv(0, i, j) = 2.0R * v(i, j) : dv(1, i, j) = variance * rp * off
                            ddv(0, 0, i, j) = 4.0R * v(i, j)
                            ddv(0, 1, i, j) = 2.0R * dv(1, i, j) : ddv(1, 0, i, j) = ddv(0, 1, i, j)
                            ddv(1, 1, i, j) = variance * rpp * off
                            End If
                            d0(g(i), g(j)) = dv(0, i, j) : d1(g(i), g(j)) = dv(1, i, j)
                            dd00(g(i), g(j)) = ddv(0, 0, i, j) : dd01(g(i), g(j)) = ddv(0, 1, i, j)
                            dd11(g(i), g(j)) = ddv(1, 1, i, j)
                        Next
                    Next
                    Dim inverse As Double(,) = Inv(v)
                    For i As Integer = 0 To m - 1
                        For j As Integer = 0 To m - 1
                            iv(g(i), g(j)) = inverse(i, j)
                        Next
                    Next
                    blocks.Add(New MixedModelKrBlock With {.X = xb, .VInv = inverse, .DV = dv, .D2V = ddv})
                Next
                Dim xt As Double(,) = MatrixArithmeticCore.Transpose(x)
                Dim phi As Double(,) = Inv(Mul(Mul(xt, iv), x))
                Dim yy(n - 1, 0) As Double
                For i As Integer = 0 To n - 1
                    yy(i, 0) = y(i)
                Next
                Dim bb As Double(,) = Mul(Mul(Mul(phi, xt), iv), yy)
                Dim projection As Double(,) = DirectCast(iv.Clone(), Double(,))
                Dim subtraction As Double(,) = Mul(Mul(Mul(Mul(iv, x), phi), xt), iv)
                For i As Integer = 0 To n - 1
                    For j As Integer = 0 To n - 1
                        projection(i, j) -= subtraction(i, j)
                    Next
                Next
                Dim z As Double(,) = Mul(projection, yy)
                Dim info(1, 1) As Double
                For h As Integer = 0 To 1
                    For j As Integer = h To 1
                        Dim dh As Double(,) = If(h = 0, d0, d1), dj As Double(,) = If(j = 0, d0, d1)
                        Dim pdh As Double(,) = Mul(projection, dh), pdj As Double(,) = Mul(projection, dj)
                        Dim value As Double = 0.5R * Tr(Mul(pdh, pdj))
                        If Not expectedInformation Then
                            Dim dd As Double(,) = If(h = 0 AndAlso j = 0, dd00, If(h = 1 AndAlso j = 1, dd11, dd01))
                            value = 0.5R * (Tr(Mul(projection, dd)) - Tr(Mul(pdj, pdh)) +
                                Quad(Mul(Mul(dj, projection), dh), z) +
                                Quad(Mul(Mul(dh, projection), dj), z) - Quad(dd, z))
                        End If
                        If Not Finite(value) Then message = "Nonfinite information." : Return False
                        info(h, j) = value : info(j, h) = value
                    Next
                Next
                Dim candidate As New MixedModelKrWorkspace With {.P = p, .K = 2, .VarBeta = phi,
                    .ThetaCovariance = Inv(info), .Theta = theta, .Blocks = blocks,
                    .CovarianceParameterNames = If(affineChart, New String() {"diagonal_variance", "common_covariance"}, New String() {"log_sd", "rescaled_logit_rho"}),
                    .ParameterScale = If(affineChart, MixedModelKrParameterScale.Covariance, MixedModelKrParameterScale.OptimizerInternal),
                    .AdjustmentKind = MixedModelKenwardRogerAdjustmentKind.Full, .AllowLinearFallback = False}
                If Not MixedModelKenwardRogerBackend.TryBuildKrMatrices(candidate, message) Then Return False
                Dim adjusted As Double(,) = Nothing
                If Not MixedModelKenwardRogerBackend.TryComputeAdjustedVarBeta(candidate, adjusted, message) Then Return False
                candidate.AdjustedVarBeta = adjusted
                Dim answer(p - 1) As Double
                For i As Integer = 0 To p - 1
                    answer(i) = bb(i, 0)
                Next
                ws = candidate : beta = answer : information = info
                Return True
            Catch ex As Exception
                message = ex.GetType().Name & ": " & ex.Message
                Return False
            End Try
        End Function
    End Class
End Namespace
