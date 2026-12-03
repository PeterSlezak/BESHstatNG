Option Explicit On
Option Strict On
Option Infer On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic
Imports System.Runtime.Serialization


    ''' <summary>Independent display options. Individual mean crosses, medians,
    ''' boxes and KDE options belong to their existing contracts.</summary>
    Public NotInheritable Class ViolinConnectionOptions
        Public Property ConnectMeans As Boolean = False
        Public Property ConnectMinima As Boolean = False
        Public Property ConnectMaxima As Boolean = False
    End Class

    <DataContract(Name:="ViolinConnectionPoint", Namespace:="http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon")>
    Public NotInheritable Class ViolinConnectionPoint
        <DataMember(Name:="groupOrdinal", Order:=0)> Private ordinal As Integer
        <DataMember(Name:="groupName", Order:=1)> Private label As String
        <DataMember(Name:="groupValueType", Order:=2)> Private valueType As String
        <DataMember(Name:="groupValueText", Order:=3)> Private valueText As String
        <DataMember(Name:="sourceObservationOrdinals", Order:=4)> Private rows As Integer()
        <DataMember(Name:="x", Order:=5)> Private xValue As Double
        <DataMember(Name:="y", Order:=6)> Private yValue As Double?
        <DataMember(Name:="startsSegment", Order:=7)> Private segmentStart As Boolean

        Friend Sub New(groupOrdinal As Integer, groupName As String, groupValueType As String, groupValueText As String,
                       sourceOrdinals As Integer(), x As Double, y As Double?, startsSegment As Boolean)
            ordinal = groupOrdinal : label = groupName : valueType = groupValueType : valueText = groupValueText
            rows = If(sourceOrdinals Is Nothing, Nothing, DirectCast(sourceOrdinals.Clone(), Integer()))
            xValue = x : yValue = y : segmentStart = startsSegment
        End Sub

        Friend Sub New(anchor As ViolinSummaryAnchor)
            ordinal = anchor.GroupOrdinal : label = anchor.GroupName
            valueType = anchor.GroupValueType : valueText = anchor.GroupValueText
            rows = anchor.SourceObservationOrdinals
            xValue = anchor.X : yValue = anchor.Y : segmentStart = anchor.StartsSegment
        End Sub

        Public ReadOnly Property GroupOrdinal As Integer
            Get
                Return ordinal
            End Get
        End Property
        Public ReadOnly Property GroupName As String
            Get
                Return label
            End Get
        End Property
        Public ReadOnly Property GroupValueType As String
            Get
                Return valueType
            End Get
        End Property
        Public ReadOnly Property GroupValueText As String
            Get
                Return valueText
            End Get
        End Property
        Public ReadOnly Property SourceObservationOrdinals As Integer()
            Get
                Return If(rows Is Nothing, Nothing, DirectCast(rows.Clone(), Integer()))
            End Get
        End Property
        Public ReadOnly Property X As Double
            Get
                Return xValue
            End Get
        End Property
        Public ReadOnly Property Y As Double?
            Get
                Return yValue
            End Get
        End Property
        Public ReadOnly Property StartsSegment As Boolean
            Get
                Return segmentStart
            End Get
        End Property
    End Class

    <DataContract(Name:="ViolinConnectionSeries", Namespace:="http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon")>
    Public NotInheritable Class ViolinConnectionSeries
        <DataMember(Name:="role", Order:=0)> Private roleValue As String
        <DataMember(Name:="name", Order:=1)> Private nameValue As String
        <DataMember(Name:="points", Order:=2)> Private data As ViolinConnectionPoint()

        Friend Sub New(role As String, name As String, points As ViolinConnectionPoint())
            roleValue = role : nameValue = name : data = DirectCast(points.Clone(), ViolinConnectionPoint())
        End Sub

        Friend Sub New(path As ViolinSummaryPath)
            Select Case path.Role
                Case ViolinSummaryRole.Mean : roleValue = "mean" : nameValue = "Group means"
                Case ViolinSummaryRole.Minimum : roleValue = "minimum" : nameValue = "Group minima"
                Case ViolinSummaryRole.Maximum : roleValue = "maximum" : nameValue = "Group maxima"
            End Select
            Dim points As New List(Of ViolinConnectionPoint)()
            For Each anchor In path.Anchors
                points.Add(New ViolinConnectionPoint(anchor))
            Next
            data = points.ToArray()
        End Sub

        Public ReadOnly Property Role As String
            Get
                Return roleValue
            End Get
        End Property
        Public ReadOnly Property Name As String
            Get
                Return nameValue
            End Get
        End Property
        Public ReadOnly Property Points As ViolinConnectionPoint()
            Get
                Return DirectCast(data.Clone(), ViolinConnectionPoint())
            End Get
        End Property

        ''' <summary>Only adjacent available anchors form edges. One anchor cannot
        ''' form a line. Clipping leaves the serialized raw coordinates intact.</summary>
        Public Function VisibleEdges(minimum As Double, maximum As Double) As PlotCoordinatesData()
            Dim edges As New List(Of PlotCoordinatesData)()
            For i As Integer = 1 To data.Length - 1
                If data(i).StartsSegment OrElse Not data(i - 1).Y.HasValue OrElse Not data(i).Y.HasValue Then Continue For
                Dim edge = ViolinSummaryPaths.ClipEdge(data(i - 1).X, data(i - 1).Y.Value, data(i).X, data(i).Y.Value, minimum, maximum)
                If edge IsNot Nothing Then edges.Add(edge)
            Next
            Return edges.ToArray()
        End Function
    End Class

    ''' <summary>Additive distribution spec, version 1. Contains only selected
    ''' roles, existing Core statistics, ordered identity/provenance and breaks.
    ''' DataContract serializers can round-trip this payload without Excel.</summary>
    <DataContract(Name:="ViolinConnectionSpec", Namespace:="http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon")>
    Public NotInheritable Class ViolinConnectionSpec
        <DataMember(Name:="version", Order:=0)> Private versionValue As Integer = 1
        <DataMember(Name:="series", Order:=1)> Private data As ViolinConnectionSeries()

        Friend Sub New(series As ViolinConnectionSeries())
            data = DirectCast(series.Clone(), ViolinConnectionSeries())
        End Sub

        Public Sub New(result As ViolinPlotResult, domain As ViolinPlotDomainData,
                       Optional options As ViolinConnectionOptions = Nothing)
            If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
            If domain Is Nothing Then Throw New ArgumentNullException(NameOf(domain))
            Dim selected = If(options, New ViolinConnectionOptions())
            Dim paths As New List(Of ViolinConnectionSeries)()
            Dim roles As New List(Of ViolinSummaryRole)()
            If selected.ConnectMeans Then roles.Add(ViolinSummaryRole.Mean)
            If selected.ConnectMinima Then roles.Add(ViolinSummaryRole.Minimum)
            If selected.ConnectMaxima Then roles.Add(ViolinSummaryRole.Maximum)
            For Each role In roles
                paths.Add(New ViolinConnectionSeries(ViolinSummaryPaths.Build(result, domain.GroupPositions, role)))
            Next
            data = paths.ToArray()
        End Sub

        Public ReadOnly Property Version As Integer
            Get
                Return versionValue
            End Get
        End Property
        Public ReadOnly Property Series As ViolinConnectionSeries()
            Get
                Return DirectCast(data.Clone(), ViolinConnectionSeries())
            End Get
        End Property
    End Class
