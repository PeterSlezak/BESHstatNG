Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports System.Collections.Generic
Imports BESHStatNG.Excel.Common

''' <summary>Enriches only Grubbs' same-acquisition sidecar with validated physical column/context.
''' Legacy cleaning/grouping/RowIds are unchanged; no additional worksheet read occurs.</summary>
Friend NotInheritable Class WindowsGrubbsInput
    Private Sub New()
    End Sub
    Friend Shared Function Acquire(byId As Boolean,groupAddress As String,dataAddress As String,workbookName As String,read As Func(Of String,Integer,DataObj),ByRef errorText As String,Optional bounds As IColumnBounds=Nothing,
                                   Optional readSamples As Func(Of String(), DataObj()) = Nothing) As MultiGroupsUnpairedData
        Dim data=WindowsInputRanges.AcquireGrouped(byId,groupAddress,dataAddress,workbookName,read,errorText,bounds,readSamples)
        If data Is Nothing Then Return Nothing
        Dim original=WindowsUnivariateInputAdapter.GetOriginalSelection(data)
        If original Is Nothing Then Return data
        Dim enriched As New List(Of UnivariateObservationSource)
        For Each source In original.Sources
            Dim column=source.WorksheetColumn,sheet=source.WorksheetName
            If column=0 AndAlso source.WorksheetRow>0 AndAlso source.SelectedColumn>0 AndAlso Not String.IsNullOrWhiteSpace(source.Address) Then
                Try
                    Dim columns=WindowsInputRanges.Columns(source.Address)
                    If source.SelectedColumn<=columns.Length Then
                        Dim area=columns(source.SelectedColumn-1)
                        If source.WorksheetRow>=area.StartRow AndAlso source.WorksheetRow<=area.EndRow AndAlso (sheet="" OrElse String.Equals(sheet,area.WorksheetName,StringComparison.OrdinalIgnoreCase)) Then
                            column=area.StartColumn
                            If sheet="" Then sheet=area.WorksheetName
                        End If
                    End If
                Catch ex As ArgumentException
                    'Unknown context stays explicitly unknown, never inferred from group offset.
                End Try
            End If
            enriched.Add(New UnivariateObservationSource(source.GroupIndex,source.ObservationIndex,source.SelectedRow,source.SelectedColumn,source.WorksheetRow,column,If(source.WorkbookId="",workbookName,source.WorkbookId),source.WorksheetId,sheet,source.Address))
        Next
        WindowsUnivariateInputAdapter.AttachOriginalSelection(data,New AssumptionReportInput(original.Groups,original.Names,enriched))
        Return data
    End Function
End Class
