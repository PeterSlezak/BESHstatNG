Option Explicit On
Option Strict On

Imports System
Imports System.Numerics

Namespace parametric
    ''' <summary>Exact sum of finite binary64 observations in units of 2^-1074.</summary>
    Friend NotInheritable Class OneWayMeanSum
        Private Const HiddenBit As Long = 1L << 52
        Private Const WordMask As Long = &HFFFFFFFFL
        Private ReadOnly words(65) As Long

        Private Shared Function Parts(value As Double) As (Significand As Long, Shift As Integer)
            Dim bits = BitConverter.DoubleToInt64Bits(value)
            Dim exponent = CInt((bits >> 52) And &H7FFL)
            Dim fraction = bits And (HiddenBit - 1)
            Dim significand = If(exponent = 0, fraction, fraction Or HiddenBit)
            Return (If(bits < 0, -significand, significand), Math.Max(0, exponent - 1))
        End Function

        Friend Sub Add(value As Double)
            Dim part = Parts(value)
            If part.Significand = 0 Then Return
            Dim magnitude = Math.Abs(part.Significand), sign = Math.Sign(part.Significand)
            Dim index = part.Shift \ 32, offset = part.Shift Mod 32
            Dim low = (magnitude And WordMask) << offset
            Dim high = magnitude >> (32 - offset)

            ' Each bin receives at most one unsigned 32-bit fragment per observation.
            ' Even Integer.MaxValue observations cannot overflow a signed 64-bit bin.
            words(index) += sign * (low And WordMask)
            words(index + 1) += sign * (high And WordMask)
            words(index + 2) += sign * (high >> 32)
        End Sub

        Friend Function ToExactSum() As BigInteger
            Dim sum = BigInteger.Zero
            For i = 0 To words.Length - 1
                If words(i) <> 0 Then sum += New BigInteger(words(i)) << (32 * i)
            Next
            Return sum
        End Function

        Friend Shared Function FromSuppliedMean(mean As Double, count As Integer) As BigInteger
            If Not Dunnett.Finite(mean) OrElse count < 1 Then Return BigInteger.Zero
            Dim part = Parts(mean)
            Return (New BigInteger(part.Significand) * count) << part.Shift
        End Function

        Friend Shared Function ToDouble(numerator As BigInteger, denominator As Long) As Double
            If numerator.IsZero Then Return 0
            Dim magnitude = BigInteger.Abs(numerator)
            Dim divisor As New BigInteger(denominator)
            Dim shift = Math.Max(0, BitLength(magnitude) - BitLength(divisor) - 53)
            divisor <<= shift

            ' Round the exact quotient to the nearest binary64, ties to even.
            ' Retain unit spacing for subnormals and avoid a second floating-point rounding.
            Dim remainder As BigInteger
            Dim quotient = BigInteger.DivRem(magnitude, divisor, remainder)
            If quotient >= 2 * HiddenBit Then
                divisor <<= 1
                shift += 1
                quotient = BigInteger.DivRem(magnitude, divisor, remainder)
            End If
            Dim significand = CLng(quotient)
            Dim half = (remainder << 1).CompareTo(divisor)
            If half > 0 OrElse (half = 0 AndAlso (significand And 1L) <> 0) Then significand += 1
            If significand = 2 * HiddenBit Then
                significand >>= 1
                shift += 1
            End If

            Dim bits = significand
            If significand >= HiddenBit Then
                bits = (CLng(Math.Min(shift + 1, &H7FF)) << 52)
                If shift < 2046 Then bits = bits Or (significand - HiddenBit)
            End If
            If numerator.Sign < 0 Then bits = bits Or Long.MinValue
            Return BitConverter.Int64BitsToDouble(bits)
        End Function

        Private Shared Function BitLength(value As BigInteger) As Integer
            Dim bytes = value.ToByteArray()
            Dim index = bytes.Length - 1
            If bytes(index) = 0 Then index -= 1
            Dim word = CInt(bytes(index)), length = index * 8
            While word > 0
                word >>= 1
                length += 1
            End While
            Return length
        End Function
    End Class
End Namespace
