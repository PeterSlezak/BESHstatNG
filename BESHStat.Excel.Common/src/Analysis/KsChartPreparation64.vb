Option Strict On
Imports System
Imports System.Linq
Imports System.Collections.Generic

Namespace ExcelCommon
    Public NotInheritable Class KsPreparedCharts64
        Friend Sub New(specs As IEnumerable(Of KsPlotSpec64),status As AssumptionTableSpecification,hasUnavailable As Boolean,diagnostic As String)
            Me.Specs=Array.AsReadOnly(specs.ToArray()) : Me.StatusTable=status : Me.HasUnavailable=hasUnavailable : Me.Diagnostic=diagnostic
        End Sub
        Public ReadOnly Property Specs As IReadOnlyList(Of KsPlotSpec64)
        Public ReadOnly Property StatusTable As AssumptionTableSpecification
        Public ReadOnly Property HasUnavailable As Boolean
        Public ReadOnly Property Diagnostic As String
    End Class
    Public NotInheritable Class KsChartPreparation64
        Public Const MaximumCharts As Integer=20
        Private Sub New()
        End Sub
        Public Shared Function Prepare(groups As IReadOnlyList(Of KsGroupResult63)) As KsPreparedCharts64
            If groups Is Nothing Then Throw New ArgumentNullException(NameOf(groups))
            Dim eligible=groups.Where(Function(g) g.Statistic IsNot Nothing AndAlso g.Statistic.StatisticAvailable).Count()
            Dim quota=eligible>MaximumCharts,plots As New List(Of KsPlotSpec64),rows As New List(Of Object()),unavailable=False
            Dim reason="KS chart quota exceeded: at most 20 statistic-available groups per request; no groups were silently dropped."
            For Each group In groups
                Dim plot As KsPlotSpec64=Nothing
                If Not quota Then
                    plot=KsPlotSpec64.Build(group.Statistic,group.GroupId,group.GroupLabel,group.NullMode,group.CalibrationMethod,group.PValue,fitted:=group.Fitted)
                    plots.Add(plot)
                End If
                Dim available=plot IsNot Nothing AndAlso plot.Available
                unavailable=unavailable OrElse Not available
                rows.Add(New Object(){group.GroupLabel & " [" & group.GroupId & "]",available,If(quota,reason,If(available,"ECDF/reference and D geometry available; " & If(group.PValue.HasValue,If(group.Statistic.HasTies,"approximate p and nominal decision use an unrounded continuous reference; ties/rounding/discreteness may materially affect validity. See calibration and diagnostic.","calibration as reported."),"p unavailable; " & group.Diagnostic),plot.Diagnostic))})
            Next
            If rows.Count=0 Then
                rows.Add(New Object(){"No KS group result",False,"No KS chart geometry was prepared."}) : unavailable=True
            End If
            Dim body(rows.Count-1,2) As Object
            For i=0 To rows.Count-1 : For col=0 To 2 : body(i,col)=rows(i)(col) : Next : Next
            Dim table As New AssumptionTableSpecification(body,{New String(){"KS group","Geometry available","Reason"}},footnotes:={"Prepared geometry is not confirmation of native chart visibility. Automatic plots use the exact stored test/fit, at most 20 statistic-available groups and 50000 points per chart; quota failures do not remove numerical output."})
            Return New KsPreparedCharts64(plots,table,unavailable,If(quota,reason,If(unavailable,"Some KS geometry is unavailable; see the chart-status table.","All selected KS geometry is available.")))
        End Function
    End Class
End Namespace
