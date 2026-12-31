Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.DataManagement

Namespace regression
    Partial Friend NotInheritable Class LinearModelQr
        Friend Function RobustInference(method As LinearModelCovariance, residual As LinearModelNumber(), df As Integer,
                                        exact As Boolean, sourceRows As Integer(), includeMatrix As Boolean,
                                        ByRef se As Double(), ByRef covariance As Double(,),
                                        ByRef hats As Double(), ByRef complements As LinearModelNumber()) As String
            se = Enumerable.Repeat(Double.NaN, width).ToArray()
            If includeMatrix Then
                ReDim covariance(width - 1, width - 1)
                For i = 0 To width - 1
                    For j = 0 To width - 1
                        covariance(i, j) = Double.NaN
                    Next
                Next
            End If
            If exact Then Return "Coefficient inference is unavailable for an effectively exact fit."

            Dim work(rows - 1) As LinearModelNumber
            Dim q(rows - 1, width - 1) As LinearModelNumber
            For j = 0 To width - 1
                CoreServices.Regression.ThrowIfCancellationRequested()
                UnitColumn(j, work)
                For i = 0 To rows - 1
                    q(i, j) = work(i)
                Next
            Next
            If method = LinearModelCovariance.HC2 OrElse method = LinearModelCovariance.HC3 Then
                Leverage(hats, complements, q)
                Dim unavailable As New List(Of Integer)
                For i = 0 To rows - 1
                    Dim value = complements(i).Value
                    If Not LinearModelWeightedDesign.Finite(value) OrElse value <= 0.0R OrElse value > 1.0R Then unavailable.Add(sourceRows(i))
                Next
                If unavailable.Count > 0 Then
                    Dim more = If(unavailable.Count > 20, $" (and {unavailable.Count - 20} more)", "")
                    Return "Coefficient inference is unavailable at unit leverage or an unresolved leverage complement. Source rows: " &
                        String.Join(", ", unavailable.Take(20)) & more & "."
                End If
            End If

            ' R^-1 Q' applied to the weighted residual scores. The weight scale cancels.
            Dim triangle = InverseTriangle()
            Dim products(width - 1) As LinearModelNumber
            Dim gram(width - 1, width - 1) As LinearModelNumber
            For i = 0 To rows - 1
                If i Mod 128 = 0 Then CoreServices.Regression.ThrowIfCancellationRequested()
                Dim multiplier = residual(i)
                Select Case method
                    Case LinearModelCovariance.HC1 : multiplier *= Math.Sqrt(rows / CDbl(df))
                    Case LinearModelCovariance.HC2 : multiplier /= LinearModelNumber.Sqrt(complements(i))
                    Case LinearModelCovariance.HC3 : multiplier /= complements(i)
                End Select
                For j = 0 To width - 1
                    Dim coordinate As New LinearModelNumber(0.0R)
                    For k = j To width - 1
                        coordinate += triangle(j, k) * q(i, k)
                    Next
                    products(j) = coordinate * multiplier
                Next
                For j = 0 To width - 1
                    For k = j To width - 1
                        gram(j, k) += products(j) * products(k)
                    Next
                Next
            Next

            ' Check rank on the correlation scale before restoring units.
            Dim norms(width - 1) As LinearModelNumber
            Dim correlation(width - 1, width - 1) As LinearModelNumber
            For j = 0 To width - 1
                If Not LinearModelWeightedDesign.Finite(gram(j, j).Value) OrElse gram(j, j).Value <= 0.0R Then
                    Return "Coefficient inference is unavailable because the robust covariance has zero or unrepresentable variance."
                End If
                norms(j) = LinearModelNumber.Sqrt(gram(j, j))
            Next
            For j = 0 To width - 1
                For k = j To width - 1
                    Dim value = gram(j, k) / norms(j) / norms(k)
                    For previous = 0 To j - 1
                        value -= correlation(previous, j) * correlation(previous, k)
                    Next
                    If j = k Then
                        If Not LinearModelWeightedDesign.Finite(value.Value) OrElse value.Value <= 1.0E-26R Then
                            Return "Coefficient inference is unavailable because the robust covariance is singular at working precision."
                        End If
                        correlation(j, j) = LinearModelNumber.Sqrt(value)
                    Else
                        correlation(j, k) = value / correlation(j, j)
                    End If
                Next
            Next

            Dim restored(width - 1) As LinearModelNumber
            For j = 0 To width - 1
                restored(j) = norms(j) * source.ResponseScale / source.Scales(order(j))
                Dim variance = (restored(j) * restored(j)).Value
                If Not LinearModelWeightedDesign.Finite(variance) OrElse variance <= 0.0R Then
                    Return "Coefficient inference is unavailable because the robust covariance exceeds representable precision."
                End If
            Next
            For j = 0 To width - 1
                se(order(j)) = restored(j).Value
                If Not includeMatrix Then Continue For
                For k = j To width - 1
                    Dim value = (gram(j, k) / norms(j) / norms(k) * restored(j) * restored(k)).Value
                    covariance(order(j), order(k)) = value
                    covariance(order(k), order(j)) = value
                Next
            Next
            Return Nothing
        End Function
    End Class

    Partial Public Class LinearModel
        Private Function RobustCoefficientTable() As ResultTable
            Dim labels = If(pIncludeIntercept, {"Intercept"}.Concat(results.varNames).ToArray(), results.varNames)
            Dim table As New ResultTable
            Dim confidence = ((1.0R - Alpha) * 100.0R).ToString("G12", Globalization.CultureInfo.InvariantCulture) & "%"
            table.AddHeaderTopRow({"Coefficient", CoefficientCovariance.ToString() & " Std. Error", "T", "P-value",
                                   confidence & " CI Lower", confidence & " CI Upper"})
            table.AddHeaderLeftRow(labels)
            Dim body(p - 1, 5) As Object
            Dim statistic = results.Coeffs_Tstat, probability = results.Coeffs_PvaluesT
            Dim lower = results.Coeffs_CIlowT, upper = results.Coeffs_CIhighT
            Dim unavailable As Boolean
            For i = 0 To p - 1
                body(i, 0) = results.Coeffs_est(i)
                If Not PositiveFinite(results.Coeffs_SEsT(i)) Then Continue For
                body(i, 1) = results.Coeffs_SEsT(i)
                If LinearModelWeightedDesign.Finite(statistic(i)) AndAlso PositiveFinite(probability(i)) AndAlso
                   LinearModelWeightedDesign.Finite(lower(i)) AndAlso LinearModelWeightedDesign.Finite(upper(i)) Then
                    body(i, 2) = statistic(i)
                    body(i, 3) = probability(i)
                    body(i, 4) = lower(i)
                    body(i, 5) = upper(i)
                Else
                    unavailable = True
                End If
            Next
            table.SetBody(body)
            table.AddFootnote("Coefficient tests use the residual degrees of freedom and assume independent observations. ANOVA and term F tests are model-based.")
            If robustDiagnostic IsNot Nothing Then table.AddFootnote(robustDiagnostic)
            If unavailable Then table.AddFootnote("Some coefficient tests or intervals are unavailable at working precision.")
            Return table
        End Function

        Public Function WeightedResiduals() As Double()
            If results Is Nothing Then Throw New InvalidOperationException("The linear model is not fitted.")
            Return pResiduals.Select(Function(value, i) Math.Sqrt(w(i)) * value).ToArray()
        End Function
    End Class
End Namespace
