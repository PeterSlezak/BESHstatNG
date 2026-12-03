Option Explicit On
Option Strict On
Option Infer On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports System.Collections.Generic
Imports BESHStatNG.Core.StatisticalProcessControl

Public Enum SpcSeriesRole
    Statistic
    Center
    Control
    Zone
    Specification
    Target
    Excluded
    Signal
End Enum

Public NotInheritable Class SpcSeriesIntent
    Private ReadOnly _values As Double?()
    Public ReadOnly Property Role As SpcSeriesRole
    Public ReadOnly Property Name As String
    Public ReadOnly Property LastValueOrdinal As Integer
    Public ReadOnly Property ShowLimitLabel As Boolean
    Public ReadOnly Property HideLegend As Boolean
    Friend Sub New(role As SpcSeriesRole, name As String, values As IEnumerable(Of Double?), showLabel As Boolean, hide As Boolean)
        Me.Role=role : Me.Name=name : _values=values.ToArray()
        LastValueOrdinal=LastFiniteOrdinal(_values) : ShowLimitLabel=showLabel : HideLegend=hide
    End Sub
    Public ReadOnly Property Values As Double?()
        Get
            Return DirectCast(_values.Clone(),Double?())
        End Get
    End Property
    Public Shared Function LastFiniteOrdinal(values As IReadOnlyList(Of Double?)) As Integer
        For i=values.Count-1 To 0 Step -1
            If values(i).HasValue AndAlso Not Double.IsNaN(values(i).Value) AndAlso Not Double.IsInfinity(values(i).Value) Then Return i
        Next
        Return -1
    End Function
End Class

''' <summary>Ordered rendering intent for an accepted aligned panel. Never fits or recomputes limits/signals.</summary>
Public NotInheritable Class SpcPanelPresentation
    Public ReadOnly Property Series As IReadOnlyList(Of SpcSeriesIntent)
    Public ReadOnly Property IncludesBands As Boolean
    Public Shared Function AxisBounds(panel As SpcPanelSeriesProjection, specifications As SpcSpecificationLimits, showSpecs As Boolean, showTarget As Boolean) As ChartAxisScaleResult
        Dim minimum=Double.PositiveInfinity, maximum=Double.NegativeInfinity
        For channel=0 To 7
            For Each sample As Double? In panel.Channels(channel)
                Dim nextBounds=SpcAxisBoundsCore.SpcOptionalExtent(sample,minimum,maximum)
                minimum=nextBounds.Min : maximum=nextBounds.Max
            Next
        Next
        If Global.BESHStatNG.Excel.Common.ChartPreparation.SpcChartPreparation.PanelSupportsSpecificationLimits(panel.Panel.PanelType) Then
            If showSpecs Then
                Dim lower=SpcAxisBoundsCore.SpcOptionalExtent(specifications.LowerSpecificationLimit,minimum,maximum)
                minimum=lower.Min : maximum=lower.Max
                Dim upper=SpcAxisBoundsCore.SpcOptionalExtent(specifications.UpperSpecificationLimit,minimum,maximum)
                minimum=upper.Min : maximum=upper.Max
            End If
            If showTarget Then
                Dim target=SpcAxisBoundsCore.SpcOptionalExtent(specifications.Target,minimum,maximum)
                minimum=target.Min : maximum=target.Max
            End If
        End If
        Return SpcAxisBoundsCore.FromExtents(minimum,maximum,panel.Panel.PanelType)
    End Function
    'Restores completed rendering intent without projecting channels or recomputing limits/signals.
    Friend Sub New(series As IEnumerable(Of SpcSeriesIntent), includesBands As Boolean)
        If series Is Nothing Then Throw New ArgumentNullException(NameOf(series))
        Me.Series = series.ToList().AsReadOnly()
        Me.IncludesBands = includesBands
    End Sub
    Public Sub New(panel As SpcPanelSeriesProjection, specifications As SpcSpecificationLimits, zoneMode As Integer, showSpecs As Boolean, showTarget As Boolean, showExcluded As Boolean, showLabels As Boolean, showZoneLegend As Boolean)
        Dim result As New List(Of SpcSeriesIntent)
        IncludesBands=zoneMode=2 OrElse zoneMode=3
        Dim add As Action(Of SpcSeriesRole,String,IEnumerable(Of Double?),Boolean,Boolean)=Sub(role,name,values,label,hide)
            Dim intent As New SpcSeriesIntent(role,name,values,label,hide)
            If role=SpcSeriesRole.Statistic OrElse intent.LastValueOrdinal>=0 Then result.Add(intent)
        End Sub
        Dim c=panel.Channels
        add(SpcSeriesRole.Statistic,panel.Panel.DisplayName,c(CInt(SpcChartChannel.Statistic)),False,False)
        add(SpcSeriesRole.Center,"CL",c(CInt(SpcChartChannel.CenterLine)),showLabels,False)
        add(SpcSeriesRole.Control,"UCL",c(CInt(SpcChartChannel.UpperControlLimit)),showLabels,False)
        add(SpcSeriesRole.Control,"LCL",c(CInt(SpcChartChannel.LowerControlLimit)),showLabels,False)
        If zoneMode=1 OrElse zoneMode=3 Then
            add(SpcSeriesRole.Zone,"-2 sigma",c(CInt(SpcChartChannel.LowerTwoSigma)),False,Not showZoneLegend)
            add(SpcSeriesRole.Zone,"-1 sigma",c(CInt(SpcChartChannel.LowerOneSigma)),False,Not showZoneLegend)
            add(SpcSeriesRole.Zone,"+1 sigma",c(CInt(SpcChartChannel.UpperOneSigma)),False,Not showZoneLegend)
            add(SpcSeriesRole.Zone,"+2 sigma",c(CInt(SpcChartChannel.UpperTwoSigma)),False,Not showZoneLegend)
        End If
        If Global.BESHStatNG.Excel.Common.ChartPreparation.SpcChartPreparation.PanelSupportsSpecificationLimits(panel.Panel.PanelType) Then
            Dim count=c(0).Count
            Dim constant As Func(Of Double,Double?())=Function(v) SpcAxisBoundsCore.SpcConstantReference(count,v).Select(Function(x) CType(x,Double?)).ToArray()
            If showSpecs Then
                If specifications.LowerSpecificationLimit.HasValue Then add(SpcSeriesRole.Specification,"LSL",constant(specifications.LowerSpecificationLimit.Value),showLabels,False)
                If specifications.UpperSpecificationLimit.HasValue Then add(SpcSeriesRole.Specification,"USL",constant(specifications.UpperSpecificationLimit.Value),showLabels,False)
            End If
            If showTarget AndAlso specifications.Target.HasValue Then add(SpcSeriesRole.Target,"Target",constant(specifications.Target.Value),showLabels,False)
        End If
        If showExcluded Then add(SpcSeriesRole.Excluded,"Excluded",c(CInt(SpcChartChannel.Excluded)),False,False)
        add(SpcSeriesRole.Signal,"Signal",c(CInt(SpcChartChannel.Signal)),False,False)
        Series=result.AsReadOnly()
    End Sub
End Class
