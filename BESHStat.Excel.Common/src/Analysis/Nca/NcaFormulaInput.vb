Option Strict On

Imports System
Imports System.Globalization
Imports System.Threading
Imports BESHStatNG.Core.Nca

Namespace Nca
    Friend NotInheritable Class NcaFormulaInputException
        Inherits Exception

        Friend Sub New(code As String)
            ErrorValue = New SpreadsheetExcelErrorValue(code)
        End Sub

        Friend ReadOnly Property ErrorValue As SpreadsheetExcelErrorValue
    End Class

    Friend NotInheritable Class NcaFormulaInput
        Friend Const InvalidValue As String = "#VALUE!"
        Friend Const InvalidNumber As String = "#NUM!"
        Friend Const Unavailable As String = "#N/A"

        Private ReadOnly _args As Object()
        Private ReadOnly _cancellation As CancellationToken

        Friend Sub New(args As Object(), cancellation As CancellationToken)
            _args = If(args, Array.Empty(Of Object)())
            _cancellation = cancellation
        End Sub

        Friend Function PrecedentError(maxCells As Long) As SpreadsheetExcelErrorValue
            For Each arg As Object In _args
                Dim matrix = TryCast(arg, Object(,))
                Dim count = If(matrix Is Nothing, If(arg Is Nothing, 0L, 1L), matrix.LongLength)
                If count > maxCells Then Throw New NcaFormulaInputException(InvalidNumber)
                maxCells -= count
            Next

            ' Argument order, then row-major order. Never infer errors from text.
            For Each arg As Object In _args
                Dim matrix = TryCast(arg, Object(,))
                If matrix Is Nothing Then
                    Dim capturedError = TryCast(CellValue(arg), SpreadsheetExcelErrorValue)
                    If capturedError IsNot Nothing Then Return capturedError
                Else
                    For Each cell In matrix
                        _cancellation.ThrowIfCancellationRequested()
                        Dim capturedError = TryCast(CellValue(cell), SpreadsheetExcelErrorValue)
                        If capturedError IsNot Nothing Then Return capturedError
                    Next
                End If
            Next
            Return Nothing
        End Function

        Friend Function Prepare(contract As NcaFormulaDescriptor) As NcaValidation
            Dim handle = contract Is Nothing
            Dim requiresDose = handle OrElse contract.RequiresDose
            If _args.Length > If(handle, 16, If(requiresDose, 7, 6)) Then Throw New NcaFormulaInputException(InvalidValue)
            Dim time = Column(Argument(0))
            Dim concentration = Column(Argument(1))
            If time.GetLength(0) <> concentration.GetLength(0) Then Throw New NcaFormulaInputException(InvalidValue)

            Dim routeIndex = If(requiresDose, 3, 2)
            Dim options As New NcaWorksheetOptions With {
                .DoseTime = 0,
                .Route = Route(Token(Argument(routeIndex), If(handle, Nothing, "EV"))),
                .Integration = Integration(Token(Argument(If(handle, 7, routeIndex + 1)), "LINEAR")),
                .InfusionDuration = Quantity(Argument(If(handle, 9, routeIndex + 3)))
            }
            If requiresDose Then options.Dose = Quantity(Argument(2), required:=True)
            Dim mask = TerminalMask(Argument(If(handle, 8, routeIndex + 2)), time.GetLength(0))
            options.ManualTerminal = mask IsNot Nothing
            If handle Then
                options.TimeUnit = Token(Argument(4), "h")
                options.ConcentrationUnit = Token(Argument(5), "mg/L")
                options.DoseUnit = Token(Argument(6), "mg")
                options.Origin = Origin(Token(Argument(10), "MEASURED"))
                options.SuppliedC0 = Quantity(Argument(11), options.Origin = NcaOrigin.Supplied)
                options.Lloq = Quantity(Argument(12))
                options.Cutoff = Quantity(Argument(13))
                options.PartialStart = Quantity(Argument(14))
                options.PartialEnd = Quantity(Argument(15))
                If options.Route <> NcaRoute.Bolus AndAlso Not Omitted(Argument(10)) Then Throw New NcaFormulaInputException(InvalidValue)
                If options.SuppliedC0.HasValue AndAlso options.SuppliedC0.Value <= 0 Then Throw New NcaFormulaInputException(InvalidNumber)
            End If

            Dim rows(time.GetLength(0) - 1) As NcaSourceRow
            For index = 0 To rows.Length - 1
                _cancellation.ThrowIfCancellationRequested()
                Dim t = Quantity(CellValue(time(index, 0)), required:=True).Value
                Dim c = Quantity(CellValue(concentration(index, 0)), allowBlank:=True)
                If c.HasValue AndAlso c.Value < 0 Then Throw New NcaFormulaInputException(InvalidNumber)
                rows(index) = New NcaSourceRow With {
                    .Row = index + 1, .Time = t, .Concentration = c,
                    .Terminal = If(mask Is Nothing, Nothing, CType(Mark(mask(index, 0)), Object))
                }
            Next
            Dim validation = NcaWorksheet.PrepareCapture(New NcaCapture With {.Rows = rows, .Complete = True},
                                                        options, Not requiresDose, _cancellation)
            Select Case validation.Status
                Case "available"
                Case "unsupported-units", "origin-route", "origin-value-unused"
                    Throw New NcaFormulaInputException(InvalidValue)
                Case Else
                    Throw New NcaFormulaInputException(InvalidNumber)
            End Select

            Dim profile = validation.Prepared(0)
            For Each sample In profile.Samples
                If sample.ConcentrationStatus = "nonfinite" OrElse
                    (sample.RelativeTime.GetValueOrDefault(1) = 0 AndAlso DirectCast(sample.Source.Time, Double) <> 0) Then
                    Throw New NcaFormulaInputException(InvalidNumber)
                End If
            Next
            If Not validation.CanRun Then
                Throw New NcaFormulaInputException(If(profile.Status = "no-usable-sample", Unavailable, InvalidNumber))
            End If
            If handle AndAlso options.Route = NcaRoute.Bolus Then
                Dim originEvaluation = NcaEngine.EvaluateOrigin(profile.Points, profile.Options)
                Select Case originEvaluation.Status
                    Case "bolus-c0-required", "time-zero-replacement-refused", "invalid-time-zero-row"
                        Throw New NcaFormulaInputException(InvalidValue)
                    Case NcaEngine.NonpositiveBolusOrigin, "back-extrapolation-numeric-limit"
                        Throw New NcaFormulaInputException(InvalidNumber)
                    Case "measured-time-zero", "supplied-c0", "back-extrapolated-c0", "first-sample-c0"
                    Case Else
                        Throw New NcaFormulaInputException(Unavailable)
                End Select
            End If
            Return validation
        End Function

        Friend Function Argument(index As Integer) As Object
            Return If(index < _args.Length, CellValue(_args(index)), Nothing)
        End Function

        Friend Shared Function CellValue(value As Object) As Object
            Dim cell = TryCast(value, SpreadsheetCellValue)
            If cell Is Nothing Then Return value
            Select Case cell.Kind
                Case SpreadsheetCellKind.Number : Return cell.NumberValue
                Case SpreadsheetCellKind.Text : Return cell.TextValue
                Case SpreadsheetCellKind.Bool : Return cell.BooleanValue
                Case SpreadsheetCellKind.CellError : Return New SpreadsheetExcelErrorValue(cell.TextValue, cell.NativeErrorCode)
                Case Else : Return cell
            End Select
        End Function

        Private Shared Function Omitted(value As Object) As Boolean
            Return value Is Nothing
        End Function

        Private Shared Function Column(value As Object) As Object(,)
            Dim matrix = TryCast(value, Object(,))
            If matrix Is Nothing OrElse matrix.GetLength(1) <> 1 OrElse matrix.GetLength(0) = 0 OrElse
                matrix.GetLowerBound(0) <> 0 OrElse matrix.GetLowerBound(1) <> 0 Then
                Throw New NcaFormulaInputException(InvalidValue)
            End If
            If matrix.GetLength(0) > SpreadsheetRangeAddress.ExcelMaxRows Then Throw New NcaFormulaInputException(InvalidNumber)
            Return matrix
        End Function

        Private Shared Function Quantity(value As Object, Optional required As Boolean = False,
                                         Optional allowBlank As Boolean = False) As Double?
            If Not required AndAlso (value Is Nothing OrElse
                (allowBlank AndAlso TypeOf value Is SpreadsheetCellValue AndAlso
                    DirectCast(value, SpreadsheetCellValue).Kind = SpreadsheetCellKind.Blank)) Then Return Nothing
            If value Is Nothing OrElse value.GetType().IsEnum Then Throw New NcaFormulaInputException(InvalidValue)
            Select Case Type.GetTypeCode(value.GetType())
                Case TypeCode.Double, TypeCode.Single, TypeCode.Decimal, TypeCode.Byte, TypeCode.SByte,
                    TypeCode.Int16, TypeCode.UInt16, TypeCode.Int32, TypeCode.UInt32, TypeCode.Int64, TypeCode.UInt64
                    Dim number = Convert.ToDouble(value, CultureInfo.InvariantCulture)
                    If Double.IsNaN(number) OrElse Double.IsInfinity(number) Then Throw New NcaFormulaInputException(InvalidNumber)
                    Return number
                Case Else
                    Throw New NcaFormulaInputException(InvalidValue)
            End Select
        End Function

        Private Shared Function Token(value As Object, fallback As String) As String
            If value Is Nothing AndAlso fallback IsNot Nothing Then Return fallback
            If Not TypeOf value Is String Then Throw New NcaFormulaInputException(InvalidValue)
            Return DirectCast(value, String).Trim()
        End Function

        Private Shared Function Route(value As String) As NcaRoute
            Select Case value.ToUpperInvariant()
                Case "EV" : Return NcaRoute.EV
                Case "BOLUS" : Return NcaRoute.Bolus
                Case "INFUSION" : Return NcaRoute.Infusion
                Case Else : Throw New NcaFormulaInputException(InvalidValue)
            End Select
        End Function

        Private Shared Function Integration(value As String) As NcaIntegration
            Select Case value.ToUpperInvariant()
                Case "LINEAR" : Return NcaIntegration.Linear
                Case "LOG-LINEAR" : Return NcaIntegration.LogLinear
                Case "LINEAR-UP/LOG-DOWN" : Return NcaIntegration.LinearUpLogDown
                Case Else : Throw New NcaFormulaInputException(InvalidValue)
            End Select
        End Function

        Private Shared Function Origin(value As String) As NcaOrigin
            Select Case value.ToUpperInvariant()
                Case "MEASURED" : Return NcaOrigin.Default
                Case "SUPPLIED" : Return NcaOrigin.Supplied
                Case "BACK-EXTRAPOLATE" : Return NcaOrigin.BackExtrapolated
                Case "FIRST-SAMPLE" : Return NcaOrigin.FirstSample
                Case Else : Throw New NcaFormulaInputException(InvalidValue)
            End Select
        End Function

        Private Shared Function TerminalMask(value As Object, rows As Integer) As Object(,)
            If Omitted(value) OrElse IsAuto(value) Then Return Nothing
            Dim matrix = Column(value)
            If matrix.GetLength(0) = 1 AndAlso IsAuto(CellValue(matrix(0, 0))) Then Return Nothing
            If rows <> matrix.GetLength(0) Then Throw New NcaFormulaInputException(InvalidValue)
            Return matrix
        End Function

        Private Shared Function IsAuto(value As Object) As Boolean
            Return TypeOf value Is String AndAlso String.Equals(DirectCast(value, String).Trim(), "AUTO", StringComparison.OrdinalIgnoreCase)
        End Function

        Private Shared Function Mark(value As Object) As Boolean
            value = CellValue(value)
            If TypeOf value Is Boolean Then Return DirectCast(value, Boolean)
            If value IsNot Nothing AndAlso Not value.GetType().IsEnum Then
                Select Case Type.GetTypeCode(value.GetType())
                    Case TypeCode.Double, TypeCode.Single, TypeCode.Decimal, TypeCode.Byte, TypeCode.SByte,
                        TypeCode.Int16, TypeCode.UInt16, TypeCode.Int32, TypeCode.UInt32, TypeCode.Int64, TypeCode.UInt64
                        Dim number = Convert.ToDouble(value, CultureInfo.InvariantCulture)
                        If number = 0 OrElse number = 1 Then Return number = 1
                End Select
            End If
            Throw New NcaFormulaInputException(InvalidValue)
        End Function
    End Class
End Namespace
