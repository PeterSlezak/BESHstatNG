Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core

''' <summary>The stored calculation and original admitted locations for one Rosner group.</summary>
Public NotInheritable Class RosnerGroupResult
    Friend Sub New(index As Integer, label As String, result As RosnerResult, sources As IEnumerable(Of UnivariateObservationSource))
        Me.GroupIndex = index
        Me.GroupId = "group-" & (index + 1).ToString(CultureInfo.InvariantCulture)
        Me.GroupLabel = label
        Me.Result = result
        Me.Sources = Array.AsReadOnly(sources.ToArray())
    End Sub

    Public ReadOnly Property GroupIndex As Integer
    Public ReadOnly Property GroupId As String
    Public ReadOnly Property GroupLabel As String
    Public ReadOnly Property Result As RosnerResult
    Public ReadOnly Property Sources As IReadOnlyList(Of UnivariateObservationSource)
End Class
