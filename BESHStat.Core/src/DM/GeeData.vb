Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports BESHStatNG.Core.DataManagement

Public Class geeData
    Inherits DataObj


    ''' <summary>Flag indicating whether weight data is present.</summary>
    Public bWeights As Boolean
    ''' <summary>Flag indicating whether offset data is present.</summary>
    Public bOffset As Boolean
    ''' <summary>Array of imported offset values.</summary>
    Public OffsetData() As Double
    ''' <summary>Array of imported weight values.</summary>
    Public WeightData() As Double
    ''' <summary>Name of the offset variable (last column in the imported range).</summary>
    Public OffsetVarName As String
    ''' <summary>Name of the weight variable (last column in the imported range).</summary>
    Public WeightVarName As String
    ''' <summary>Flag indicating whether Time (within cluster orderig) data is present. It's used in the GEE.</summary>
    Public bTime As Boolean
    ''' <summary>Array of imported Time (within-cluster ordering) values.</summary>
    Public TimeData() As Double
    ''' <summary>Array of imported Cluster ID values.</summary>
    Public ClusterIdData() As Object
    ''' <summary>Name of the Time variable.</summary>
    Public TimeVarName As String
    ''' <summary>Name of the Cluster ID variable.</summary>
    Public ClusterIdVarName As String

    ''' <summary>
    ''' Initializes a new instance of the <c>glmData</c> class with weights and offsets disabled.
    ''' </summary>
    Sub New()
        MyBase.New()
        Me.bWeights = False
        Me.bOffset = False
        Me.bTime = False
    End Sub

    Private _admittedObservationCount As Integer
    Private _excludedZeroWeightRowIds As Integer() = Array.Empty(Of Integer)()
    Public ReadOnly Property AdmittedObservationCount As Integer
        Get
            Return _admittedObservationCount
        End Get
    End Property
    Public ReadOnly Property ExcludedZeroWeightRowIds As Integer()
        Get
            Return DirectCast(_excludedZeroWeightRowIds.Clone(), Integer())
        End Get
    End Property

    ''' <summary>GEE-only admission before categorical design expansion. Zero weights are excluded, not replicated or imputed.</summary>
    Public Sub ExcludeZeroWeightRows()
        If Not bWeights Then Return
        If WeightData Is Nothing OrElse WeightData.Length <> nRows OrElse RowIds Is Nothing OrElse RowIds.Length <> nRows Then Throw New ArgumentException("gee.weights.alignment: Weights and source rows must align.")
        Dim keep As New Dictionary(Of Integer, Integer), excluded As New List(Of Integer)
        For i As Integer = 0 To nRows - 1
            Dim w = WeightData(i)
            If Double.IsNaN(w) OrElse Double.IsInfinity(w) OrElse w < 0 Then Throw New ArgumentException("gee.weights.value: Case weights must be finite and nonnegative; positive rows enter fitting.")
            If w = 0 Then
                excluded.Add(RowIds(i))
            Else
                keep.Add(i, RowIds(i))
            End If
        Next
        If excluded.Count = 0 Then Return
        If keep.Count = 0 Then Throw New ArgumentException("gee.weights.empty: No positive-weight observations remain.")
        _excludedZeroWeightRowIds = excluded.ToArray()
        SubsetByRowIdValues(keep)
    End Sub

    Public Overrides Sub SubsetByRowIdValues(rIds As Dictionary(Of Integer, Integer))
        Me.FinalData = RowArrayUtilities.SubsetRowsByIds(Me.FinalData, rIds.Keys)
        Me.ClusterIdData = RowArrayUtilities.SubsetItemsByIds(Me.ClusterIdData, rIds.Keys)
        If Me.bOffset Then Me.OffsetData = RowArrayUtilities.SubsetItemsByIds(Me.OffsetData, rIds.Keys)
        If Me.bWeights Then Me.WeightData = RowArrayUtilities.SubsetItemsByIds(Me.WeightData, rIds.Keys)
        If Me.bTime Then Me.TimeData = RowArrayUtilities.SubsetItemsByIds(Me.TimeData, rIds.Keys)
        Me.RowIds = New List(Of Integer)(rIds.Values).ToArray()
        Me.nRows = Me.RowIds.Length
    End Sub

    Public Overrides Sub DataImportRawMatrix(rawInput(,) As Object,
                                         variableNames() As String,
                                         Optional firstSourceRow As Integer = 1,
                                         Optional sourceInfo As DataSourceInfo = Nothing,
                                         Optional CharCols As Integer = -1,
                                         Optional SkipRow As Integer = 0)

        MyBase.DataImportRawMatrix(rawInput, variableNames, firstSourceRow, sourceInfo, CharCols, SkipRow)
    End Sub

    Protected Overrides Sub OnDataImported()
        _admittedObservationCount = nRows
        _excludedZeroWeightRowIds = Array.Empty(Of Integer)()
        If Me.bZeroValid OrElse Me.FinalData Is Nothing Then Return
        FinalizeGeeImport()
    End Sub

    Private Sub FinalizeGeeImport()

        'Sort by repeats clusterid (subject) and within cluster ordering varianble (if provided)
        'It is required by some GEE algorithms logic
        Dim data2(Me.nRows - 1, Me.nCols) As Object
        For i = 0 To Me.nRows - 1
            For j = 0 To Me.nCols - 1
                data2(i, j) = Me.FinalData(i, j)
            Next
            data2(i, Me.nCols) = Me.RowIds(i)
        Next

        Dim iClasterPos As Integer = Me.nCols - 1  'will be the clusterID column position in the array. Time is right after it
        If bWeights Then iClasterPos -= 1
        If bOffset Then iClasterPos -= 1
        If bTime Then iClasterPos -= 1

        If bTime Then 'Sort by Claster ID only and by time
            RowArrayUtilities.SortRows(data2, $"{iClasterPos},A,{iClasterPos + 1},A", 0, Me.nRows - 1)
        Else
            'Order is get by source doata ordering (i.e. RowIds)
            RowArrayUtilities.SortRows(data2, $"{iClasterPos},A,{Me.nCols},A", 0, Me.nRows - 1)
        End If
        'move back to original arrays
        For i = 0 To Me.nRows - 1
            For j = 0 To Me.nCols - 1
                Me.FinalData(i, j) = data2(i, j)
            Next
            Me.RowIds(i) = Convert.ToInt32(data2(i, Me.nCols), CultureInfo.CurrentCulture)
        Next

        'process offset and weights
        If Me.bWeights Then
            'Last column is offset. Put it to separate array
            ReDim Me.WeightData(Me.nRows - 1)
            For i = 0 To Me.nRows - 1
                Me.WeightData(i) = Convert.ToDouble(Me.FinalData(i, Me.nCols - 1), CultureInfo.CurrentCulture)
            Next
            Me.WeightVarName = Me.varNames(Me.nCols - 1)
            ReDim Preserve Me.FinalData(Me.nRows - 1, Me.nCols - 2)
            ReDim Preserve Me.varNames(Me.nCols - 2)
            Me.nCols -= 1
        End If
        If Me.bOffset Then
            'Last column is offset. Put it to separate array
            ReDim Me.OffsetData(Me.nRows - 1)
            For i = 0 To Me.nRows - 1
                Me.OffsetData(i) = Convert.ToDouble(Me.FinalData(i, Me.nCols - 1), CultureInfo.CurrentCulture)
            Next
            Me.OffsetVarName = Me.varNames(Me.nCols - 1)
            ReDim Preserve Me.FinalData(Me.nRows - 1, Me.nCols - 2)
            ReDim Preserve Me.varNames(Me.nCols - 2)
            Me.nCols -= 1
        End If
        'process Time and ClusterID
        If Me.bTime Then
            'Last column now is Time. Put it to separate array
            ReDim Me.TimeData(Me.nRows - 1)
            For i = 0 To Me.nRows - 1
                Me.TimeData(i) = Convert.ToDouble(Me.FinalData(i, Me.nCols - 1), CultureInfo.CurrentCulture)
            Next
            Me.TimeVarName = Me.varNames(Me.nCols - 1)
            ReDim Preserve Me.FinalData(Me.nRows - 1, Me.nCols - 2)
            ReDim Preserve Me.varNames(Me.nCols - 2)
            Me.nCols -= 1
        End If
        'Cluster ID - now it should be the last column in the Final Data
        ReDim Me.ClusterIdData(Me.nRows - 1)
        For i = 0 To Me.nRows - 1
            Me.ClusterIdData(i) = Me.FinalData(i, Me.nCols - 1)
        Next
        Me.ClusterIdVarName = Me.varNames(Me.nCols - 1)
        ReDim Preserve Me.FinalData(Me.nRows - 1, Me.nCols - 2)
        ReDim Preserve Me.varNames(Me.nCols - 2)
        Me.nCols -= 1

    End Sub

End Class
