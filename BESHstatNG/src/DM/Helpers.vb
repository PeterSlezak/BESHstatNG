Option Explicit On
Option Strict On

Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.DataManagement

Public Module Helpers

    ''' <summary>
    ''' Creates a subset of the input 2D array by selecting specific rows whose indices
    ''' are provided in <paramref name="rIds"/>. The resulting array contains only the
    ''' selected rows, in the order of the dictionary's key enumeration.
    ''' </summary>
    ''' <typeparam name="T">
    ''' The element type of the 2D array.
    ''' </typeparam>
    ''' <param name="data">
    ''' The source 2D array from which rows will be extracted.
    ''' </param>
    ''' <param name="rIds">
    ''' A dictionary whose keys represent the row indices to extract from <paramref name="data"/>.
    ''' The dictionary values are ignored; only the keys are used.
    ''' </param>
    ''' <returns>
    ''' A new 2D array containing only the rows specified by <paramref name="rIds"/>.
    ''' The number of rows equals <c>rIds.Count</c>, and the number of columns matches
    ''' the second dimension of <paramref name="data"/>.
    ''' </returns>
    ''' <exception cref="ArgumentOutOfRangeException">
    ''' Thrown when any key in <paramref name="rIds"/> is outside the valid range of row indices
    ''' for <paramref name="data"/>.
    ''' </exception>
    ''' <remarks>
    ''' This function performs a direct row copy using nested loops.
    ''' Time complexity is <c>O(k * m)</c>, where <c>k</c> is the number of selected rows
    ''' and <c>m</c> is the number of columns.
    ''' </remarks>
    ''' <example>
    ''' <code>
    ''' Dim mat(,) As Integer = {
    '''     {1, 2, 3},
    '''     {4, 5, 6},
    '''     {7, 8, 9}
    ''' }
    '''
    ''' Dim ids As New Dictionary(Of Integer, Integer) From {
    '''     {2, 0},
    '''     {0, 0}
    ''' }
    '''
    ''' Dim subset = SubsetArrayByIds(mat, ids)
    ''' ' subset =
    ''' '   { {7, 8, 9},
    ''' '     {1, 2, 3} }
    ''' </code>
    ''' </example>
    Public Function SubsetArrayByIds(Of T)(data(,) As T, rIds As Dictionary(Of Integer, Integer)) As T(,)
        Return RowArrayUtilities.SubsetRowsByIds(data, rIds.Keys)
    End Function

    ''' <summary>
    ''' Creates a subset of a one-dimensional array by selecting specific elements whose
    ''' indices are provided in <paramref name="rIds"/>. The resulting array contains only
    ''' the selected elements, in the enumeration order of the dictionary's keys.
    ''' </summary>
    ''' <typeparam name="T">
    ''' The element type of the input array.
    ''' </typeparam>
    ''' <param name="data">
    ''' The source one-dimensional array from which elements will be extracted.
    ''' </param>
    ''' <param name="rIds">
    ''' A dictionary whose keys represent the element indices to extract from <paramref name="data"/>.
    ''' The dictionary values are ignored; only the keys are used.
    ''' </param>
    ''' <returns>
    ''' A new one-dimensional array containing the elements of <paramref name="data"/> located at
    ''' the indices specified in <paramref name="rIds"/>.  
    ''' The length of the returned array equals <c>rIds.Count</c>.
    ''' </returns>
    ''' <exception cref="ArgumentOutOfRangeException">
    ''' Thrown when any key in <paramref name="rIds"/> is outside the valid index range
    ''' of <paramref name="data"/>.
    ''' </exception>
    ''' <remarks>
    ''' This function performs direct element copying using a simple loop.  
    ''' Time complexity is <c>O(k)</c>, where <c>k</c> is the number of selected indices.
    ''' </remarks>
    ''' <example>
    ''' <code>
    ''' Dim arr() As String = {"A", "B", "C", "D"}
    ''' Dim ids As New Dictionary(Of Integer, Integer) From {
    '''     {3, 0},
    '''     {1, 0}
    ''' }
    '''
    ''' Dim subset = Subset1DArrayByIds(arr, ids)
    ''' ' subset = {"D", "B"}
    ''' </code>
    ''' </example>
    Public Function Subset1DArrayByIds(Of T)(data() As T, rIds As Dictionary(Of Integer, Integer)) As T()
        Return RowArrayUtilities.SubsetItemsByIds(data, rIds.Keys)
    End Function

End Module
