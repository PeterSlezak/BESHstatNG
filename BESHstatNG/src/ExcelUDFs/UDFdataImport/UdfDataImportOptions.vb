Option Explicit On
Option Strict On
Imports BESHStatNG.Core.WorksheetCompatibility
Imports BESHStatNG.Excel.Common

Imports System
Imports System.Collections.Generic

' Option and scalar import helpers shared by worksheet UDF argument readers.
Partial Friend Module UdfDataImport

    ''' <summary>
    ''' Converts the histogram bin-rule worksheet argument into the GUI histogram rule label.
    ''' </summary>
    Friend Function GetHistogramBinRule(arg As Object) As String
        Return Global.BESHStatNG.Excel.Common.UdfDataImportOptions38.GetHistogramBinRule(Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.AsString(arg))
    End Function

    ''' <summary>
    ''' Parses an optional scalar, row-vector, or column-vector of probability thresholds.
    ''' Blank cells are ignored; values must be finite probabilities in [0, 1].
    ''' Returned thresholds are sorted and de-duplicated using the legacy tolerance.
    ''' </summary>
    Friend Function TryGetOptionalProbabilityThresholds(arg As Object, ByRef thresholds() As Double) As Boolean
        thresholds = Nothing
        If Global.BESHStatNG.WorksheetFunctions.ExcelArgPredicates.IsMissingArg(arg) Then Return True

        Dim scalarValue As Double
        If Global.BESHStatNG.WorksheetFunctions.ExcelArgNumeric.TryGetFiniteDouble(arg, scalarValue) Then
            If Not Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation38.IsValidProbability(scalarValue) Then Return False
            thresholds = New Double() {Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation38.ClampProbabilityValue(scalarValue)}
            Return True
        End If

        Dim arr As Object(,) = Get2D(arg)
        If arr Is Nothing Then Return False

        Dim rows As Integer = arr.GetLength(0)
        Dim cols As Integer = arr.GetLength(1)
        Return Global.BESHStatNG.Excel.Common.UdfNumericImportPreparation38.TryReadProbabilityThresholdsPrepared(
            rows, cols, Function(row, column, values) TryAppendProbabilityThreshold(arr(row, column), values), thresholds)
    End Function

    Private Function TryAppendProbabilityThreshold(cell As Object, values As List(Of Double)) As Boolean
        If Global.BESHStatNG.WorksheetFunctions.ExcelArgPredicates.IsBlankCell(cell) Then Return True

        Dim d As Double
        If Not Global.BESHStatNG.WorksheetFunctions.ExcelArgNumeric.TryGetFiniteDouble(cell, d) Then Return False
        If Not Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation38.IsValidProbability(d) Then Return False

        values.Add(Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation38.ClampProbabilityValue(d))
        Return True
    End Function

    Friend Function TryGetEquivalenceMargins(lowerArg As Object, upperArg As Object, ByRef lowerValue As Double, ByRef upperValue As Double) As Boolean
        lowerValue = Double.NaN
        upperValue = Double.NaN

        If Not Global.BESHStatNG.WorksheetFunctions.ExcelArgNumeric.TryGetFiniteDouble(lowerArg, lowerValue) Then Return False

        If Global.BESHStatNG.WorksheetFunctions.ExcelArgPredicates.IsMissingArg(upperArg) Then
            Dim m As Double = Math.Abs(lowerValue)
            If m <= 0.0 Then Return False
            lowerValue = -m
            upperValue = m
            Return True
        End If

        If Not Global.BESHStatNG.WorksheetFunctions.ExcelArgNumeric.TryGetFiniteDouble(upperArg, upperValue) Then Return False
        Return True
    End Function

    ''' <summary>
    ''' Attempts to parse and validate an alpha value from an optional Excel argument.
    ''' </summary>
    ''' <param name="arg">
    ''' The Excel argument to parse. May be missing, numeric, or a string representation of a number.
    ''' </param>
    ''' <param name="alpha">
    ''' When this method returns <c>True</c>, contains the parsed alpha value.
    ''' Defaults to <c>0.05</c> when the argument is missing.
    ''' </param>
    ''' <returns>
    ''' <c>True</c> if a valid alpha in the open interval <c>(0, 1)</c> could be obtained;
    ''' otherwise <c>False</c>.
    ''' </returns>
    Friend Function TryParseAlpha(arg As Object, ByRef alpha As Double) As Boolean
        alpha = 0.05
        If Global.BESHStatNG.WorksheetFunctions.ExcelArgPredicates.IsMissingArg(arg) Then Return True

        Try
            If TypeOf arg Is String Then
                Dim s As String = Convert.ToString(arg).Trim()
                Return Global.BESHStatNG.Excel.Common.UdfScalarChoice38.TryAlphaText(s, alpha)
            Else
                alpha = Convert.ToDouble(arg)
            End If
        Catch
            Return False
        End Try

        Return Global.BESHStatNG.Excel.Common.UdfScalarChoice38.IsOpenProbability(alpha)
    End Function
End Module
