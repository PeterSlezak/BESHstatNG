Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core.Nca

Namespace Nca
    Public NotInheritable Class NcaCapture
        Public Property Rows As NcaSourceRow()
        Public Property Complete As Boolean
        Public Property HasHeader As Boolean
        Public Property Source As String
        ''' <summary>Explicit physical worksheet columns. Nothing retains legacy value-based role inference.</summary>
        Public Property ProfileColumns As NcaProfileColumns
    End Class

    Public NotInheritable Class NcaProfileColumns
        Public Sub New(worksheetName As String, subject As Integer, period As Integer, treatment As Integer, analyte As Integer)
            For Each column In {subject, period, treatment, analyte}
                If column < 0 OrElse column > SpreadsheetRangeAddress.ExcelMaxColumns Then
                    Throw New ArgumentOutOfRangeException(NameOf(column))
                End If
            Next
            Me.WorksheetName = If(worksheetName, "")
            Me.Subject = subject
            Me.Period = period
            Me.Treatment = treatment
            Me.Analyte = analyte
        End Sub

        Public ReadOnly Property WorksheetName As String
        Public ReadOnly Property Subject As Integer
        Public ReadOnly Property Period As Integer
        Public ReadOnly Property Treatment As Integer
        Public ReadOnly Property Analyte As Integer
    End Class

    Friend Enum NcaGroupingRole
        Subject
        Period
        Treatment
        Analyte
    End Enum

    Public NotInheritable Class NcaSourceRow
        Public Property Row As Integer
        Public Property Address As String
        Public Property Time As Object
        Public Property Concentration As Object
        Public Property Subject As Object
        Public Property Period As Object
        Public Property Treatment As Object
        Public Property Analyte As Object
        Public Property Sequence As Object
        Public Property DoseEvent As Object
        Public Property Dose As Object
        Public Property DoseTime As Object
        Public Property InfusionDuration As Object
        Public Property InfusionRate As Object
        Public Property Terminal As Object

        Friend Function Snapshot() As NcaSourceRow
            Return DirectCast(MemberwiseClone(), NcaSourceRow)
        End Function
    End Class

    Public NotInheritable Class NcaWorksheetOptions
        Public Property Route As NcaRoute
        Public Property Integration As NcaIntegration = NcaIntegration.LinearUpLogDown
        Public Property Origin As NcaOrigin
        Public Property TimeUnit As String = "h"
        Public Property ConcentrationUnit As String = "mg/L"
        Public Property DoseUnit As String = "mg"
        Public Property Dose As Double?
        Public Property DoseTime As Double?
        Public Property InfusionDuration As Double?
        Public Property InfusionRate As Double?
        Public Property SuppliedC0 As Double?
        Public Property Lloq As Double?
        Public Property Cutoff As Double?
        Public Property PartialStart As Double?
        Public Property PartialEnd As Double?
        Public Property Keyed As Boolean
        Public Property ManualTerminal As Boolean
    End Class

    Public NotInheritable Class NcaValidation
        Friend Sub New(source As String, hasHeader As Boolean, status As String, profiles As List(Of NcaPreparedProfile),
                       Optional groupingRole As NcaGroupingRole? = Nothing, Optional groupingAddress As String = Nothing)
            Me.Source = If(source, "")
            Me.HasHeader = hasHeader
            Me.Status = status
            Me.Prepared = profiles.AsReadOnly()
            Me.GroupingRole = groupingRole
            Me.GroupingAddress = groupingAddress
        End Sub

        Public ReadOnly Property Source As String
        Public ReadOnly Property HasHeader As Boolean
        Public ReadOnly Property Status As String
        Friend ReadOnly Property Prepared As IReadOnlyList(Of NcaPreparedProfile)
        Friend ReadOnly Property GroupingRole As NcaGroupingRole?
        Friend ReadOnly Property GroupingAddress As String

        Public ReadOnly Property CanRun As Boolean
            Get
                If Status <> "available" Then Return False
                For Each profile In Prepared
                    If profile.Status = "eligible" Then Return True
                Next
                Return False
            End Get
        End Property
    End Class

    Public NotInheritable Class NcaWorksheetResult
        Friend Sub New(validation As NcaValidation, results As List(Of NcaResult))
            Me.Validation = validation
            Me.Results = results.AsReadOnly()
        End Sub

        Public ReadOnly Property Validation As NcaValidation
        Public ReadOnly Property Results As IReadOnlyList(Of NcaResult)
    End Class

    Friend NotInheritable Class NcaPreparedSample
        Public Property Source As NcaSourceRow
        Public Property RelativeTime As Double?
        Public Property NormalizedConcentration As Double?
        Public Property Status As String
        Public Property ConcentrationStatus As String
        Public Property TerminalInputStatus As String
        Public Property [Error] As SpreadsheetExcelErrorValue
        Public Property Terminal As Boolean
    End Class

    Friend NotInheritable Class NcaPreparedProfile
        Public Property Key As Tuple(Of Object, Object, Object, Object)
        Public Property Sequence As Object
        Public Property EventId As Object
        Public Property Status As String = "eligible"
        Public Property DoseTime As Double?
        Public Property OriginalDose As Double?
        Public Property OriginalDuration As Double?
        Public Property OriginalRate As Double?
        Public Property Lloq As Double?
        Public Property TimeUnit As String
        Public Property ConcentrationUnit As String
        Public Property DoseUnit As String
        Public Property TimeFactor As Double
        Public Property ConcentrationFactor As Double
        Public Property DoseFactor As Double
        Public Property Reordered As Boolean
        Public ReadOnly Property Samples As New List(Of NcaPreparedSample)
        Public Property Points As IReadOnlyList(Of NcaPoint)
        Public Property Options As NcaOptions
    End Class
End Namespace
