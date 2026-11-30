Option Explicit On
Option Strict On

Imports System
Imports System.Globalization



    ''' <summary>Excel workbook date basis. Unknown never silently assumes 1900.</summary>
    <Global.System.Runtime.Serialization.DataContract(Name:="SpreadsheetDateSystem", Namespace:="http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon")>
    Public Enum SpreadsheetDateSystem
        <Global.System.Runtime.Serialization.EnumMember(Value:="Unknown")>
        Unknown = 0
        <Global.System.Runtime.Serialization.EnumMember(Value:="Excel1900")>
        Excel1900 = 1
        <Global.System.Runtime.Serialization.EnumMember(Value:="Excel1904")>
        Excel1904 = 2
    End Enum

    Public Enum SpreadsheetMissingTextPolicy
        BlankOnly = 0
        BlankOrEmptyText = 1
        BlankOrWhitespaceText = 2
    End Enum

    Public Enum SpreadsheetErrorPolicy
        Reject = 0
        Preserve = 1
        TreatAsMissing = 2
    End Enum

    Public Enum SpreadsheetNumericTextPolicy
        Reject = 0
        Invariant = 1
        ExplicitCulture = 2
    End Enum

    ''' <summary>
    ''' An explicit opt-in set of conversion rules. Defaults preserve Stage 3.04 numeric
    ''' input semantics: only Number is numeric, only Blank is missing, errors are rejected.
    ''' </summary>
    Public NotInheritable Class SpreadsheetCellPolicyOptions
        Public Property MissingText As SpreadsheetMissingTextPolicy = SpreadsheetMissingTextPolicy.BlankOnly
        Public Property Errors As SpreadsheetErrorPolicy = SpreadsheetErrorPolicy.Reject
        Public Property NumericText As SpreadsheetNumericTextPolicy = SpreadsheetNumericTextPolicy.Reject
        Public Property NumericCultureName As String = "en-US"
        Public Property AllowBooleanNumbers As Boolean
        Public Property AllowDateSerialNumbers As Boolean

        Public Function GetNumericCulture() As CultureInfo
            Select Case NumericText
                Case SpreadsheetNumericTextPolicy.Invariant
                    Return CultureInfo.InvariantCulture
                Case SpreadsheetNumericTextPolicy.ExplicitCulture
                    If String.IsNullOrWhiteSpace(NumericCultureName) Then
                        Throw New ArgumentException("An explicit culture name is required.", NameOf(NumericCultureName))
                    End If
                    Return CultureInfo.GetCultureInfo(NumericCultureName)
                Case Else
                    Return CultureInfo.InvariantCulture
            End Select
        End Function
    End Class

    ''' <summary>Preserved spreadsheet error payload with an optional canonical Excel error code.</summary>
    Public NotInheritable Class SpreadsheetExcelErrorValue
        Public Sub New(rawText As String)
            Me.New(rawText, Nothing)
        End Sub

        Public Sub New(rawText As String, nativeCode As String)
            Me.RawText = If(rawText, String.Empty)
            Me.NativeCode = If(nativeCode, String.Empty)
            Me.Code = SpreadsheetExcelErrors.Canonicalize(Me.RawText)
        End Sub
        ''' <summary>Original host-provided error display, preserved even when not an Excel error.</summary>
        Public ReadOnly Property RawText As String
        ''' <summary>Recognized Excel error spelling, or empty if unknown to Excel.</summary>
        Public ReadOnly Property Code As String
        ''' <summary>Opaque host-specific error identifier. Never treated as an Excel code.</summary>
        Public ReadOnly Property NativeCode As String
    End Class

    Public NotInheritable Class SpreadsheetExcelErrors
        Private Sub New()
        End Sub

        Public Shared Function Canonicalize(value As String) As String
            Dim code As String = If(value, String.Empty).Trim().ToUpperInvariant()
            Select Case code
                Case "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!", "#UNKNOWN!", "#PYTHON!", "#CIRC!"
                    Return code
                Case Else
                    Return String.Empty
            End Select
        End Function
    End Class

    Public NotInheritable Class SpreadsheetCellEvaluation
        Public Property IsMissing As Boolean
        Public Property IsError As Boolean
        Public Property [Error] As SpreadsheetExcelErrorValue
        Public Property HasNumericValue As Boolean
        Public Property NumericValue As Double
        Public Property HasDateValue As Boolean
        Public Property DateValue As DateTime
    End Class

    ''' <summary>
    ''' Applies canonical interpretation without rewriting the source cell. No implicit
    ''' Boolean/text/date coercion, locale guesswork, or Excel error-string detection.
    ''' </summary>
    Public NotInheritable Class SpreadsheetCellValuePolicy
        Private Sub New()
        End Sub

        Public Shared Function Evaluate(cell As SpreadsheetCellValue,
                                        Optional options As SpreadsheetCellPolicyOptions = Nothing,
                                        Optional dateSystem As SpreadsheetDateSystem = SpreadsheetDateSystem.Unknown,
                                        Optional interpretNumberAsDate As Boolean = False) As SpreadsheetCellEvaluation
            Return Evaluate(cell, options, dateSystem, interpretNumberAsDate, Nothing)
        End Function

        Public Shared Function Evaluate(cell As SpreadsheetCellValue,
                                        options As SpreadsheetCellPolicyOptions,
                                        dateSystem As SpreadsheetDateSystem,
                                        interpretNumberAsDate As Boolean,
                                        dateSerialOrigin As Nullable(Of DateTime)) As SpreadsheetCellEvaluation
            Dim policy As SpreadsheetCellPolicyOptions = If(options, New SpreadsheetCellPolicyOptions())
            Dim answer As New SpreadsheetCellEvaluation()
            If cell Is Nothing OrElse cell.Kind = SpreadsheetCellKind.Blank Then
                answer.IsMissing = True
                Return answer
            End If
            Select Case cell.Kind
                Case SpreadsheetCellKind.CellError
                    answer.IsError = True
                    answer.Error = New SpreadsheetExcelErrorValue(cell.TextValue, cell.NativeErrorCode)
                    answer.IsMissing = policy.Errors = SpreadsheetErrorPolicy.TreatAsMissing
                    Return answer

                Case SpreadsheetCellKind.Number
                    If Double.IsNaN(cell.NumberValue) OrElse Double.IsInfinity(cell.NumberValue) Then
                        Throw New ArgumentException("Non-finite spreadsheet numbers are not valid input.", NameOf(cell))
                    End If
                    answer.NumericValue = cell.NumberValue
                    answer.HasNumericValue = Not interpretNumberAsDate OrElse policy.AllowDateSerialNumbers
                    If interpretNumberAsDate Then
                        Dim d As DateTime = DateTime.MinValue
                        If dateSerialOrigin.HasValue AndAlso dateSystem <> SpreadsheetDateSystem.Unknown Then
                            Throw New ArgumentException("Specify either an Excel date system or a host date origin, not both.", NameOf(dateSerialOrigin))
                        End If
                        Dim validDate As Boolean = If(dateSerialOrigin.HasValue,
                            SpreadsheetDateSerialConverter.TryToDateTime(cell.NumberValue, dateSerialOrigin.GetValueOrDefault(), d),
                            ExcelDateSerialConverter.TryToDateTime(cell.NumberValue, dateSystem, d))
                        If Not validDate Then
                            Throw New ArgumentException("Invalid date serial or unverified date origin.", NameOf(cell))
                        End If
                        answer.HasDateValue = True
                        answer.DateValue = d
                    End If

                Case SpreadsheetCellKind.Text
                    Dim value As String = If(cell.TextValue, String.Empty)
                    If policy.MissingText = SpreadsheetMissingTextPolicy.BlankOrEmptyText AndAlso value.Length = 0 Then
                        answer.IsMissing = True
                    ElseIf policy.MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText AndAlso String.IsNullOrWhiteSpace(value) Then
                        answer.IsMissing = True
                    ElseIf policy.NumericText <> SpreadsheetNumericTextPolicy.Reject Then
                        Dim result As Double
                        ' Float allows a leading sign, decimals and exponent; thousands separators are not inferred.
                        If Double.TryParse(value, NumberStyles.Float, policy.GetNumericCulture(), result) AndAlso
                            Not Double.IsNaN(result) AndAlso Not Double.IsInfinity(result) Then
                            answer.HasNumericValue = True
                            answer.NumericValue = result
                        End If
                    End If

                Case SpreadsheetCellKind.Bool
                    If policy.AllowBooleanNumbers Then
                        answer.HasNumericValue = True
                        answer.NumericValue = If(cell.BooleanValue, 1.0R, 0.0R)
                    End If

                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(cell), "Unknown spreadsheet cell kind.")
            End Select
            Return answer
        End Function

        Public Shared Function ReadNumeric(cell As SpreadsheetCellValue,
                                           Optional options As SpreadsheetCellPolicyOptions = Nothing) As Double
            Dim policy As SpreadsheetCellPolicyOptions = If(options, New SpreadsheetCellPolicyOptions())
            Dim result As SpreadsheetCellEvaluation = Evaluate(cell, policy)
            If result.IsError AndAlso policy.Errors = SpreadsheetErrorPolicy.Reject Then
                Throw New ArgumentException("A spreadsheet error cell cannot be used as a numeric observation.", NameOf(cell))
            End If
            If Not result.HasNumericValue OrElse result.IsMissing Then
                Throw New ArgumentException("The cell is not a permitted numeric observation.", NameOf(cell))
            End If
            Return result.NumericValue
        End Function
    End Class

    ''' <summary>
    ''' Explicit host-origin date conversion: serial units are days from the supplied
    ''' midnight DateTime. No Excel 1900 phantom leap-day convention is applied.
    ''' Host adapters must normalize their serial units before invoking this converter.
    ''' </summary>
    Public NotInheritable Class SpreadsheetDateSerialConverter
        Private Sub New()
        End Sub

        Public Shared Function TryToDateTime(serial As Double, origin As DateTime, ByRef value As DateTime) As Boolean
            value = DateTime.MinValue
            If Double.IsNaN(serial) OrElse Double.IsInfinity(serial) OrElse origin.TimeOfDay <> TimeSpan.Zero Then Return False
            Try
                value = origin.AddDays(serial)
                Return True
            Catch ex As ArgumentOutOfRangeException
                Return False
            End Try
        End Function
    End Class

    ''' <summary>Excel date serial conversion with the historical phantom 1900-02-29 rejected.</summary>
    Public NotInheritable Class ExcelDateSerialConverter
        Private Sub New()
        End Sub

        Public Shared Function TryToDateTime(serial As Double, basis As SpreadsheetDateSystem, ByRef value As DateTime) As Boolean
            value = DateTime.MinValue
            If Double.IsNaN(serial) OrElse Double.IsInfinity(serial) OrElse serial < 0.0R Then Return False
            If basis <> SpreadsheetDateSystem.Excel1900 AndAlso basis <> SpreadsheetDateSystem.Excel1904 Then Return False
            If basis = SpreadsheetDateSystem.Excel1900 AndAlso serial >= 60.0R AndAlso serial < 61.0R Then Return False
            Dim oaValue As Double = If(basis = SpreadsheetDateSystem.Excel1904, serial + 1462.0R,
                                       If(serial < 60.0R, serial + 1.0R, serial))
            Try
                value = DateTime.FromOADate(oaValue)
                Return True
            Catch ex As ArgumentException
                Return False
            End Try
        End Function

        Public Shared Function ToSerial(value As DateTime, basis As SpreadsheetDateSystem) As Double
            If basis <> SpreadsheetDateSystem.Excel1900 AndAlso basis <> SpreadsheetDateSystem.Excel1904 Then
                Throw New ArgumentException("The workbook date system must be known.", NameOf(basis))
            End If
            Dim oa As Double = value.ToOADate()
            Dim serial As Double = If(basis = SpreadsheetDateSystem.Excel1904, oa - 1462.0R,
                                      If(oa < 61.0R, oa - 1.0R, oa))
            If serial < 0.0R Then Throw New ArgumentOutOfRangeException(NameOf(value), "Excel dates before the workbook epoch are unsupported.")
            Return serial
        End Function
    End Class
