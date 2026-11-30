Option Explicit On
Option Strict On
Imports BESHStatNG.Core.WorksheetCompatibility

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq


    Public NotInheritable Class UdfNumericImportPreparation38
        Private Sub New()
        End Sub

        Public Shared Function TryGetGroupedCompleteMatrix(dataArr As Object(,), groupArr As Object(,),
            header As Func(Of Object(,), Integer(), Boolean), labelText As Func(Of Object, String), numeric As Func(Of Object, Double?),
            ByRef groupMatrices As List(Of Double(,)), ByRef groupNames As List(Of String)) As Boolean
            groupMatrices = Nothing
            groupNames = Nothing
            Return TryGetGroupedCompleteMatrixPrepared(dataArr, groupArr, header, labelText, numeric, groupMatrices, groupNames)
        End Function

        Public Shared Function TryGetGroupedCompleteMatrixPrepared(dataArr As Object(,), groupArr As Object(,),
            header As Func(Of Object(,), Integer(), Boolean), labelText As Func(Of Object, String), numeric As Func(Of Object, Double?),
            ByRef groupMatrices As List(Of Double(,)), ByRef groupNames As List(Of String)) As Boolean
            If dataArr Is Nothing OrElse groupArr Is Nothing Then Return False
            If groupArr.GetLength(1) <> 1 Then Return False

            Dim dataRows As Integer = dataArr.GetLength(0)
            Dim dataCols As Integer = dataArr.GetLength(1)
            If dataRows < 1 OrElse dataCols < 1 Then Return False

            Dim dataColIndexes(dataCols - 1) As Integer
            For c As Integer = 0 To dataCols - 1
                dataColIndexes(c) = c
            Next

            Dim dataHasHeader As Boolean = header(dataArr, dataColIndexes)
            Dim startData As Integer = If(dataHasHeader, 1, 0)

            Dim usableRows As Integer = dataRows - startData
            Dim groupRows As Integer = groupArr.GetLength(0)

            Dim startGroup As Integer
            If groupRows = usableRows Then
                startGroup = 0
            ElseIf groupRows = usableRows + 1 Then
                startGroup = 1
            Else
                Return False
            End If

            Dim buckets As New Dictionary(Of String, List(Of Double()))(StringComparer.OrdinalIgnoreCase)
            Dim order As New List(Of String)()

            For i As Integer = 0 To usableRows - 1
                Dim label As String = labelText(groupArr(startGroup + i, 0))
                If String.IsNullOrWhiteSpace(label) Then Continue For

                Dim row(dataCols - 1) As Double
                Dim ok As Boolean = True
                For c As Integer = 0 To dataCols - 1
                    Dim d As Double? = numeric(dataArr(startData + i, c))
                    If Not d.HasValue OrElse Double.IsNaN(d.Value) OrElse Double.IsInfinity(d.Value) Then
                        ok = False
                        Exit For
                    End If
                    row(c) = d.Value
                Next
                If Not ok Then Continue For

                If Not buckets.ContainsKey(label) Then
                    buckets(label) = New List(Of Double())()
                    order.Add(label)
                End If
                buckets(label).Add(row)
            Next

            groupMatrices = New List(Of Double(,))()
            groupNames = New List(Of String)(order)
            For Each label As String In order
                groupMatrices.Add(Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation38.RowsToMatrix(buckets(label), dataCols))
            Next

            Return True
        End Function

        Public Shared Function TryGetNestedThreeColumnData(arr As Object(,), labelText As Func(Of Object, String),
            numeric As Func(Of Object, Double?), ByRef data As Object(,), ByRef names As String()) As Boolean
            data = Nothing
            names = Nothing
            Return TryGetNestedThreeColumnDataPrepared(arr, labelText, numeric, data, names)
        End Function

        Public Shared Function TryGetNestedThreeColumnDataPrepared(arr As Object(,), labelText As Func(Of Object, String),
            numeric As Func(Of Object, Double?), ByRef data As Object(,), ByRef names As String()) As Boolean
            If arr Is Nothing Then Return False

            Dim rows As Integer = arr.GetLength(0)
            Dim cols As Integer = arr.GetLength(1)
            If cols <> 3 OrElse rows < 1 Then Return False

            Dim hasHeader As Boolean = False
            If rows >= 2 Then
                Dim firstRespNumeric As Boolean = numeric(arr(0, 2)).HasValue
                Dim belowRespNumeric As Boolean = False
                For r As Integer = 1 To rows - 1
                    If numeric(arr(r, 2)).HasValue Then
                        belowRespNumeric = True
                        Exit For
                    End If
                Next
                hasHeader = (Not firstRespNumeric) AndAlso belowRespNumeric
            End If
            Dim startRow As Integer = If(hasHeader, 1, 0)

            names = New String() {
                If(hasHeader, labelText(arr(0, 0)), "Group"),
                If(hasHeader, labelText(arr(0, 1)), "Subgroup"),
                If(hasHeader, labelText(arr(0, 2)), "Response")
            }

            Dim rowsOut As New List(Of Object())()
            For r As Integer = startRow To rows - 1
                Dim g As String = labelText(arr(r, 0))
                Dim sg As String = labelText(arr(r, 1))
                Dim y As Double? = numeric(arr(r, 2))
                If Not LegacyUdfText38.EqualText(g, "") AndAlso Not LegacyUdfText38.EqualText(sg, "") AndAlso y.HasValue Then
                    rowsOut.Add(New Object() {g, sg, y.Value})
                End If
            Next

            If rowsOut.Count < 1 Then Return False
            data = New Object(rowsOut.Count - 1, 2) {}
            For r As Integer = 0 To rowsOut.Count - 1
                data(r, 0) = rowsOut(r)(0)
                data(r, 1) = rowsOut(r)(1)
                data(r, 2) = rowsOut(r)(2)
            Next
            Return True
        End Function

        Public Shared Function TryStrictVector(count As Integer, blank As Func(Of Integer, Boolean),
                                                numeric As Func(Of Integer, Double?), ByRef values As Double()) As Boolean
            values = Nothing
            If count < 1 Then Return False
            Dim last As Integer = count - 1
            While last >= 0 AndAlso blank(last)
                last -= 1
            End While
            If last < 0 Then Return False
            Dim start As Integer = 0
            If Not numeric(0).HasValue Then
                If last = 0 Then Return False
                start = 1
            End If
            If start > last Then Return False
            Dim result As New List(Of Double)()
            For index As Integer = start To last
                If blank(index) Then Return False
                Dim value As Double? = numeric(index)
                If Not value.HasValue Then Return False
                result.Add(value.Value)
            Next
            If result.Count = 0 Then Return False
            values = result.ToArray()
            Return True
        End Function

        Public Shared Function TryExtractNumericGroupsFromMatrix(rows As Integer, cols As Integer, startRow As Integer, hasHeader As Boolean, defaultPrefix As String, numeric As Func(Of Integer, Integer, Double?), text As Func(Of Integer, Integer, String), ByRef groups()() As Double, ByRef names() As String) As Boolean
        groups = Nothing
        names = Nothing

        If rows < 1 OrElse cols < 1 Then Return False

        Dim groupList As New List(Of Double())()
        Dim nameList As New List(Of String)()

        For c As Integer = 0 To cols - 1
            Dim values As New List(Of Double)(Math.Max(0, rows - startRow))
            For r As Integer = startRow To rows - 1
                Dim d As Double? = numeric(r, c)
                If d.HasValue Then values.Add(d.Value)
            Next

            If values.Count > 0 Then
                groupList.Add(values.ToArray())
                If hasHeader Then
                    nameList.Add(text(0, c))
                Else
                    nameList.Add(defaultPrefix & (groupList.Count).ToString(CultureInfo.InvariantCulture))
                End If
            End If
        Next

        groups = groupList.ToArray()
        names = nameList.ToArray()
        Return True
        End Function

        Public Shared Function ExtractCompleteNumericMatrixCompleteCases(r As Integer, c As Integer, numeric As Func(Of Integer, Integer, Double?), ByRef mat As Double(,), ByRef noRows As Integer, ByRef noCols As Integer) As Boolean
        mat = Nothing
        noRows = 0
        noCols = 0
            Return ExtractCompleteNumericMatrixCompleteCasesPrepared(r, c, numeric, mat, noRows, noCols)
        End Function

        Public Shared Function TryReadCompleteNumericMatrixWithHeaders(rows As Integer, cols As Integer, numeric As Func(Of Integer, Integer, Double?), text As Func(Of Integer, Integer, String), ByRef mat As Double(,), ByRef names() As String) As Boolean
        mat = Nothing
        names = Nothing
            Return TryReadCompleteNumericMatrixWithHeadersPrepared(rows, cols, numeric, text, mat, names)
        End Function

        Public Shared Function TryReadCompleteNumericMatrixWithHeadersPrepared(rows As Integer, cols As Integer, numeric As Func(Of Integer, Integer, Double?), text As Func(Of Integer, Integer, String), ByRef mat As Double(,), ByRef names() As String) As Boolean


        Dim numericCols As Integer() = Enumerable.Range(0, cols).ToArray()
        Dim hasHeader As Boolean = UdfRangePreparation38.LooksLikeHeaderRow(rows, numericCols, Function(row, column) numeric(row, column).HasValue)
        Dim startRow As Integer = If(hasHeader, 1, 0)

        names = New String(cols - 1) {}
        For c As Integer = 0 To cols - 1
            names(c) = If(hasHeader, text(0, c), "Condition " & (c + 1).ToString())
        Next

        Dim keepRows As New List(Of Double())()
        For r As Integer = startRow To rows - 1
            Dim row(cols - 1) As Double
            Dim ok As Boolean = True

            For c As Integer = 0 To cols - 1
                Dim d As Double? = numeric(r, c)
                If Not d.HasValue Then
                    ok = False
                    Exit For
                End If
                row(c) = d.Value
            Next

            If ok Then keepRows.Add(row)
        Next

        If keepRows.Count < 1 Then Return False

        mat = New Double(keepRows.Count - 1, cols - 1) {}
        For r As Integer = 0 To keepRows.Count - 1
            For c As Integer = 0 To cols - 1
                mat(r, c) = keepRows(r)(c)
            Next
        Next

        Return True
        End Function

        Public Shared Function ExtractCompleteNumericMatrixCompleteCasesPrepared(r As Integer, c As Integer, numeric As Func(Of Integer, Integer, Double?), ByRef mat As Double(,), ByRef noRows As Integer, ByRef noCols As Integer) As Boolean


        Dim rows As New List(Of Double())()

        For i As Integer = 0 To r - 1
            Dim rowVals(c - 1) As Double
            Dim ok As Boolean = True

            For j As Integer = 0 To c - 1
                Dim d As Double? = numeric(i, j)
                If Not d.HasValue Then
                    ok = False
                    Exit For
                End If
                rowVals(j) = d.Value
            Next

            If ok Then rows.Add(rowVals)
        Next

        noRows = rows.Count
        noCols = c
        If noRows < 2 Then Return True

        mat = New Double(noRows - 1, c - 1) {}
        For i As Integer = 0 To noRows - 1
            For j As Integer = 0 To c - 1
                mat(i, j) = rows(i)(j)
            Next
        Next

        Return True
        End Function

        Public Shared Function TryReadIndependentNumericColumnsPrepared(rowsX As Integer, rowsY As Integer,
            startRowX As Integer, startRowY As Integer, hasHeaderX As Boolean, hasHeaderY As Boolean,
            numericX As Func(Of Integer, Double?), numericY As Func(Of Integer, Double?),
            textX As Func(Of String), textY As Func(Of String), ByRef groups()() As Double, ByRef names() As String) As Boolean
        Dim gx As New List(Of Double)
        For r As Integer = startRowX To rowsX - 1
            Dim d = numericX(r)
            If d.HasValue Then gx.Add(d.Value)
        Next

        Dim gy As New List(Of Double)
        For r As Integer = startRowY To rowsY - 1
            Dim d = numericY(r)
            If d.HasValue Then gy.Add(d.Value)
        Next

        groups = New Double()() {gx.ToArray(), gy.ToArray()}
        names = New String() {
            If(hasHeaderX, textX(), "Group 1"),
            If(hasHeaderY, textY(), "Group 2")
        }

        Return True
        End Function

        Public Shared Function ReadFiniteColumn(rows As Integer, startRow As Integer, numeric As Func(Of Integer, Double?),
            Optional initialCapacity As Integer? = Nothing) As Double()
        Dim list As List(Of Double) = If(initialCapacity.HasValue, New List(Of Double)(initialCapacity.Value), New List(Of Double)())
        For r As Integer = startRow To rows - 1
            Dim d As Double? = numeric(r)
            If d.HasValue AndAlso Not Double.IsNaN(d.Value) AndAlso Not Double.IsInfinity(d.Value) Then list.Add(d.Value)
        Next

        Return list.ToArray()
        End Function

        Public Shared Function TryReadProbabilityThresholdsPrepared(rows As Integer, cols As Integer,
            appendCell As Func(Of Integer, Integer, List(Of Double), Boolean), ByRef thresholds() As Double) As Boolean
        If rows <> 1 AndAlso cols <> 1 Then Return False

        Dim values As New List(Of Double)()
        If rows = 1 Then
            For j As Integer = 0 To cols - 1
                If Not appendCell(0, j, values) Then Return False
            Next
        Else
            For i As Integer = 0 To rows - 1
                If Not appendCell(i, 0, values) Then Return False
            Next
        End If

        If values.Count = 0 Then Return True

        values.Sort()
        Dim uniqueValues As New List(Of Double)(values.Count)
        For i As Integer = 0 To values.Count - 1
            If i = 0 OrElse Math.Abs(values(i) - values(i - 1)) > 0.000000000001R Then
                uniqueValues.Add(values(i))
            End If
        Next

        thresholds = uniqueValues.ToArray()
        Return True
        End Function
        ' Prepared phases: acquisition, resets and lazy header conversions stay in Windows.
        Public Shared Sub CopyTrimmedColumnPrepared(source As Object(,), startRow As Integer, rows As Integer,
                                                    ByRef column As Object(,))
            ReDim column(rows - 1, 0)
            For i As Integer = 0 To rows - 1
                column(i, 0) = source(startRow + i, 0)
            Next
        End Sub

        Public Shared Sub CopyTrimmedMatrixPrepared(source As Object(,), startRow As Integer, rows As Integer, columns As Integer,
                                                    ByRef matrix As Object(,))
            ReDim matrix(rows - 1, columns - 1)
            For i As Integer = 0 To rows - 1
                For j As Integer = 0 To columns - 1
                    matrix(i, j) = source(startRow + i, j)
                Next
            Next
        End Sub

    End Class
