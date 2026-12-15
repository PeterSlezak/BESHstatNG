Option Explicit On
Option Strict On

Imports BESHStatNG.Core.AppInfrastructure

Namespace SampleSizeCalc
    ''' <summary>Integer search and representability checks for the existing t sizing criterion.</summary>
    Friend NotInheritable Class TSampleSizeSearch
        Private Sub New()
        End Sub

        Friend Shared Function FirstPairedCount(diff As Double, sd As Double, alpha As Double, beta As Double) As Integer
            ValidateInput(diff, sd, alpha, beta)
            Dim criterion As New TSampleSizeCriterion(diff, sd, alpha, beta, Nothing)
            Return FirstQualifyingCount(2, Integer.MaxValue, criterion.NormalSeed, AddressOf criterion.Qualifies)
        End Function

        Friend Shared Function FirstExperimentalCount(diff As Double, sd As Double, kappa As Double, alpha As Double, beta As Double) As Integer
            ValidateInput(diff, sd, alpha, beta)
            ValidatePositive(kappa, NameOf(kappa))

            ' Both arms and their total must fit the existing integer output representation.
            Dim low As Integer = 0
            Dim high As Integer = Integer.MaxValue
            While low < high
                Dim middle = CInt(low + (CLng(high) - low + 1L) \ 2L)
                If ControlCount(middle, kappa) <= Integer.MaxValue - middle Then
                    low = middle
                Else
                    high = middle - 1
                End If
            End While
            Dim maximum = low
            If Not HasPooledVariance(maximum, kappa) Then Throw CapacityFailure()

            ' A pooled variance can be estimated with one observation in one arm if
            ' the other arm contributes positive residual degrees of freedom.
            low = 1
            high = maximum
            While low < high
                Dim middle = low + (high - low) \ 2
                If HasPooledVariance(middle, kappa) Then
                    high = middle
                Else
                    low = middle + 1
                End If
            End While

            Dim criterion As New TSampleSizeCriterion(diff, sd, alpha, beta, kappa)
            Return FirstQualifyingCount(low, maximum, criterion.NormalSeed, AddressOf criterion.Qualifies)
        End Function

        Friend Shared Function ControlCount(experimental As Integer, kappa As Double) As Double
            ' Preserve historical floor of the control-to-experimental allocation product.
            Return Math.Floor(CDbl(experimental) * kappa)
        End Function

        Private Shared Function HasPooledVariance(experimental As Integer, kappa As Double) As Boolean
            Dim controls = ControlCount(experimental, kappa)
            Return experimental >= 1 AndAlso controls >= 1.0R AndAlso controls + experimental >= 3.0R
        End Function

        Private Shared Sub ValidateInput(diff As Double, sd As Double, alpha As Double, beta As Double)
            ValidateFinite(diff, NameOf(diff))
            If diff = 0.0R Then Throw New ArgumentOutOfRangeException(NameOf(diff), "The expected difference must be nonzero.")
            ValidatePositive(sd, NameOf(sd))
            ValidateOpenUnitInterval(alpha, NameOf(alpha))
            ValidateOpenUnitInterval(beta, NameOf(beta))
        End Sub

        Private Shared Function FirstQualifyingCount(minimum As Integer, maximum As Integer, normalSeed As Double,
                                                     qualifies As Func(Of Integer, Boolean)) As Integer
            If qualifies(minimum) Then Return minimum
            If minimum = maximum Then Throw CapacityFailure()
            Dim lower = minimum
            Dim upper = minimum + 1
            If Not Double.IsNaN(normalSeed) AndAlso normalSeed > upper Then
                upper = CInt(Math.Min(maximum, Math.Ceiling(normalSeed)))
            End If

            ' The absolute sum of signed t criticals decreases with df. For equal
            ' signs this follows from monotone critical magnitudes. For opposite
            ' signs it is the gap between positive quantiles, which also decreases:
            ' the higher-df t has greater density at matching positive quantiles.
            ' Thus eligible counts form a monotone strict-inequality predicate.
            Dim stepSize As Long = 1L
            While Not qualifies(upper)
                If upper = maximum Then Throw CapacityFailure()
                lower = upper
                upper = CInt(Math.Min(CLng(maximum), CLng(upper) + stepSize))
                stepSize *= 2L
            End While
            While upper - lower > 1
                Dim middle = lower + (upper - lower) \ 2
                If qualifies(middle) Then
                    upper = middle
                Else
                    lower = middle
                End If
            End While
            Return upper
        End Function

        Private Shared Function CapacityFailure() As OverflowException
            Return New OverflowException("No qualifying allocation fits the supported integer sample size and total.")
        End Function
    End Class
End Namespace
