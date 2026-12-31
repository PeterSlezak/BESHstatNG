Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Numerics
Imports System.Text

''' <summary>Worksheet exact-match identity and its separate, human-readable label.</summary>
Public NotInheritable Class PsmExactGroup
    Private Sub New(key As String, label As String)
        Me.Key = key
        Me.Label = label
    End Sub

    Public ReadOnly Property Key As String
    Public ReadOnly Property Label As String

    Public Shared Function FromCells(values As IReadOnlyList(Of Object)) As PsmExactGroup
        Dim key As New StringBuilder()
        Dim labels(values.Count - 1) As String
        For i = 0 To values.Count - 1
            Dim value = values(i)
            Dim tag As Char
            Dim component As String
            If value Is Nothing OrElse value Is DBNull.Value Then
                tag = "M"c
                component = ""
                labels(i) = ""
            ElseIf TypeOf value Is String Then
                tag = "T"c
                component = DirectCast(value, String)
                labels(i) = If(values.Count = 1, component, """" & component.Replace("""", """""") & """")
            ElseIf TypeOf value Is Boolean Then
                tag = "B"c
                component = If(DirectCast(value, Boolean), "1", "0")
                labels(i) = If(component = "1", "TRUE", "FALSE")
            ElseIf TypeOf value Is DateTime Then
                tag = "D"c
                Dim dateValue = DirectCast(value, DateTime)
                component = dateValue.Ticks.ToString(CultureInfo.InvariantCulture)
                labels(i) = dateValue.ToString("s", CultureInfo.InvariantCulture)
            Else
                tag = "N"c
                component = NumberIdentity(value)
                labels(i) = Convert.ToString(value, CultureInfo.InvariantCulture)
            End If
            key.Append(tag).Append(component.Length.ToString(CultureInfo.InvariantCulture)).Append(":"c).Append(component)
        Next
        Return New PsmExactGroup(key.ToString(), String.Join(" | ", labels))
    End Function

    Private Shared Function NumberIdentity(value As Object) As String
        If value.GetType().IsEnum Then Throw New ArgumentException("Correct the error in the exact-match input.")
        Select Case Type.GetTypeCode(value.GetType())
            Case TypeCode.Double, TypeCode.Single
                Dim number = Convert.ToDouble(value, CultureInfo.InvariantCulture)
                If Double.IsNaN(number) OrElse Double.IsInfinity(number) Then
                    Throw New ArgumentException("Enter a finite number in the exact-match input.")
                End If
                Dim bits = BitConverter.DoubleToInt64Bits(number)
                Dim biasedExponent = CInt((bits >> 52) And &H7FFL)
                Dim mantissa = bits And &HFFFFFFFFFFFFFL
                If biasedExponent <> 0 Then mantissa += &H10000000000000L
                Return NormalizeNumber(New BigInteger(If(bits < 0, -mantissa, mantissa)), Math.Max(1, biasedExponent) - 1075, 0)
            Case TypeCode.Byte, TypeCode.SByte, TypeCode.Int16, TypeCode.UInt16, TypeCode.Int32, TypeCode.UInt32,
                 TypeCode.Int64, TypeCode.UInt64, TypeCode.Decimal
                Dim bits = Decimal.GetBits(Convert.ToDecimal(value, CultureInfo.InvariantCulture))
                Dim mantissa As BigInteger = (New BigInteger(bits(2) And &HFFFFFFFFL) << 64) +
                    (New BigInteger(bits(1) And &HFFFFFFFFL) << 32) + New BigInteger(bits(0) And &HFFFFFFFFL)
                Dim scale = (bits(3) >> 16) And &HFF
                Return NormalizeNumber(If(bits(3) < 0, -mantissa, mantissa), -scale, -scale)
            Case Else
                Throw New ArgumentException("Use text, numbers, dates or logical values in the exact-match input.")
        End Select
    End Function

    ' An exact reduced mantissa times 2^twos times 5^fives unifies equal numbers
    ' across CLR numeric types without rounding a raw value to a Double.
    Private Shared Function NormalizeNumber(mantissa As BigInteger, twos As Integer, fives As Integer) As String
        If mantissa.IsZero Then Return "0"
        While mantissa.IsEven
            mantissa >>= 1
            twos += 1
        End While
        While mantissa Mod 5 = BigInteger.Zero
            mantissa /= 5
            fives += 1
        End While
        Return mantissa.ToString(CultureInfo.InvariantCulture) & "," & twos.ToString(CultureInfo.InvariantCulture) &
            "," & fives.ToString(CultureInfo.InvariantCulture)
    End Function
End Class
