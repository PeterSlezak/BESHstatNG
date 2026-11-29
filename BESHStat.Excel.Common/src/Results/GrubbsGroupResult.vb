Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq

Namespace ExcelCommon
    ''' <summary>One admitted group, one corrected calculation and the matching original admission sidecar.</summary>
    Public NotInheritable Class GrubbsGroupResult
        Friend Sub New(index As Integer,label As String,result As GrubbsResult,sources As IEnumerable(Of UnivariateObservationSource))
            Me.GroupId="group-" & (index+1).ToString(Globalization.CultureInfo.InvariantCulture)
            Me.GroupLabel=label : Me.Result=result : Me.Sources=Array.AsReadOnly(sources.ToArray())
        End Sub
        Public ReadOnly Property GroupId As String
        Public ReadOnly Property GroupLabel As String
        Public ReadOnly Property Result As GrubbsResult
        Public ReadOnly Property Sources As IReadOnlyList(Of UnivariateObservationSource)
        Public Function PreparePlot() As GrubbsPlotSpec
            Return GrubbsPlotSpec.Build(Result,GroupId,GroupLabel,Sources)
        End Function
    End Class
End Namespace
