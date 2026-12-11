Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Threading

''' <summary>Two separate vector parses: missing observations are independent, never paired-deleted.</summary>
Public NotInheritable Class IndependentSampleAdmission
    Private Sub New()
    End Sub
    Public Shared Function Parse(first As SpreadsheetRangeData, second As SpreadsheetRangeData, header As SpreadsheetHeaderMode,
                                 Optional cancellation As CancellationToken = Nothing) As SourcedGroupedNumericData
        Return Parse(first, second, header, 2, cancellation)
    End Function
    Public Shared Function Parse(first As SpreadsheetRangeData, second As SpreadsheetRangeData, header As SpreadsheetHeaderMode,
                                 minimumObservations As Integer, Optional cancellation As CancellationToken = Nothing) As SourcedGroupedNumericData
        If minimumObservations < 1 Then Throw New ArgumentOutOfRangeException(NameOf(minimumObservations))
        Dim ranges = {first, second}, groups(1)() As Double, names(1) As String
        Dim sources As New List(Of UnivariateObservationSource)
        For g = 0 To 1
            cancellation.ThrowIfCancellationRequested()
            Dim range = ranges(g)
            If range Is Nothing OrElse (range.RowCount <> 1 AndAlso range.ColumnCount <> 1) Then Throw New ArgumentException("Each independent input must be a single row or column.")
            Dim parsed = TypedNumericRangeParsers.ParseVector(range, New SpreadsheetVectorParseOptions With {.Header = header, .MinimumObservations = minimumObservations, .Missing = SpreadsheetIncompleteObservationPolicy.Skip})
            If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
            names(g) = parsed.Data.Name : groups(g) = parsed.Data.Values
            For i = 0 To parsed.Data.Count - 1
                Dim o = parsed.Data.Observations(i)
                sources.Add(New UnivariateObservationSource(g, i, o.SelectedRow, o.SelectedColumn, o.WorksheetRow, o.WorksheetColumn,
                    range.WorkbookId, range.WorksheetId, range.WorksheetName, range.Address))
            Next
        Next
        Return New SourcedGroupedNumericData(names, groups, sources)
    End Function
End Class
