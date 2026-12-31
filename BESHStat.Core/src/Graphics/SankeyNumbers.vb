Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Text.RegularExpressions

Friend Enum SankeyNumberKind
    Label
    Number
    InvalidNumber
End Enum

''' <summary>One invariant grammar for pasted Sankey numbers. The input role decides whether ordinary labels are allowed.</summary>
Friend Module SankeyNumbers
    Private Const SyntaxOptions As RegexOptions = RegexOptions.CultureInvariant
    Private ReadOnly Candidate As New Regex("\A[+-]?(?=[0-9., ]*[0-9])[0-9., ]+(?:[Ee][+-]?[0-9]*)*\z", SyntaxOptions)
    Private ReadOnly DotDecimal As Regex = Convention("\.", ",")
    Private ReadOnly CommaDecimal As Regex = Convention(",", "\.")

    Private Function Convention(decimalMark As String, groupMark As String) As Regex
        Dim integerPart = "(?:[0-9]+|[0-9]{1,3}(?:" & groupMark & "[0-9]{3})+|[0-9]{1,3}(?: [0-9]{3})+)"
        Return New Regex("\A[+-]?(?:" & integerPart & "(?:" & decimalMark & "[0-9]*)?|" &
                         decimalMark & "[0-9]+)(?:[Ee][+-]?[0-9]+)?\z", SyntaxOptions)
    End Function

    Friend Function Read(value As Object, ByRef number As Double, ByRef whole As Boolean) As SankeyNumberKind
        number = 0.0R
        whole = False
        If value Is Nothing Then Return SankeyNumberKind.Label
        Select Case Type.GetTypeCode(value.GetType())
            Case TypeCode.Byte, TypeCode.SByte, TypeCode.Int16, TypeCode.UInt16,
                 TypeCode.Int32, TypeCode.UInt32, TypeCode.Int64, TypeCode.UInt64,
                 TypeCode.Single, TypeCode.Double, TypeCode.Decimal
                number = Convert.ToDouble(value, CultureInfo.InvariantCulture)
                If Not Finite(number) Then Return SankeyNumberKind.InvalidNumber
                whole = number = Math.Truncate(number)
                If TypeOf value Is Decimal Then whole = CDec(value) = Decimal.Truncate(CDec(value))
                Return SankeyNumberKind.Number
            Case TypeCode.String
                Return ReadText(DirectCast(value, String), number, whole)
            Case Else
                Return SankeyNumberKind.Label
        End Select
    End Function

    Private Function ReadText(text As String, ByRef number As Double, ByRef whole As Boolean) As SankeyNumberKind
        Dim token = text.Trim().Replace(Convert.ToChar(&HA0), " "c).Replace(Convert.ToChar(&H202F), " "c)
        Dim unsigned = token.TrimStart("+"c, "-"c)
        If unsigned.Equals("NaN", StringComparison.OrdinalIgnoreCase) OrElse
           unsigned.Equals("Infinity", StringComparison.OrdinalIgnoreCase) OrElse unsigned = "∞" Then Return SankeyNumberKind.InvalidNumber
        If Not Candidate.IsMatch(token) Then Return SankeyNumberKind.Label
        Dim dot = DotDecimal.IsMatch(token), comma = CommaDecimal.IsMatch(token)
        If Not dot AndAlso Not comma Then Return SankeyNumberKind.InvalidNumber
        Dim exponentAt = token.IndexOfAny({"E"c, "e"c})
        Dim mantissa = If(exponentAt < 0, token, token.Substring(0, exponentAt))
        Dim nonzero = mantissa.Any(Function(c) c >= "1"c AndAlso c <= "9"c)
        ' Both separator readings can only differ if a single separator could
        ' designate either three decimal places or a group of three digits.
        If dot AndAlso comma AndAlso nonzero AndAlso mantissa.IndexOfAny({"."c, ","c}) >= 0 Then Return SankeyNumberKind.InvalidNumber
        Dim canonical = If(dot, token.Replace(",", ""), token.Replace(".", "").Replace(","c, "."c)).Replace(" ", "")
        If Not Double.TryParse(canonical, NumberStyles.Float, CultureInfo.InvariantCulture, number) OrElse
            Not Finite(number) OrElse (number = 0.0R AndAlso nonzero) Then Return SankeyNumberKind.InvalidNumber
        whole = Not nonzero OrElse IsWhole(canonical)
        Return SankeyNumberKind.Number
    End Function

    Private Function IsWhole(canonical As String) As Boolean
        Dim e = canonical.IndexOfAny({"E"c, "e"c})
        Dim mantissa = If(e < 0, canonical, canonical.Substring(0, e))
        Dim point = mantissa.IndexOf("."c)
        Dim fraction = If(point < 0, 0, mantissa.Length - point - 1)
        Dim trailingZeros = mantissa.Length - mantissa.TrimEnd("0"c).Length
        If point >= 0 AndAlso trailingZeros = fraction Then
            ' Count integer trailing zeros as well when the fractional part is all zeros.
            trailingZeros += point - mantissa.Substring(0, point).TrimEnd("0"c).Length
        End If
        Dim exponent As Integer
        If e >= 0 Then
            Dim digits = canonical.Substring(e + 1)
            Dim negative = digits(0) = "-"c
            digits = digits.TrimStart("+"c, "-"c).TrimStart("0"c)
            If digits.Length > 0 AndAlso Not Integer.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, exponent) Then
                Return Not negative
            End If
            If negative Then exponent = -exponent
        End If
        Return CLng(exponent) + trailingZeros >= fraction
    End Function

    Private Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Module
