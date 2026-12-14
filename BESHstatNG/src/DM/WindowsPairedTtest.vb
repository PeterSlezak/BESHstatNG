Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common

Imports System
Imports System.Collections.Generic
Imports System.Linq

Friend NotInheritable Class WindowsPreparedPairedTtest
    Friend Sub New(tables As List(Of ResultTable), differences As Double(), plot As PairedDifferencePlotData)
        Me.Tables = tables : _differences = DirectCast(differences.Clone(), Double()) : Me.Plot = plot
    End Sub
    Private ReadOnly _differences As Double()
    Friend ReadOnly Property Tables As List(Of ResultTable)
    Friend ReadOnly Property Plot As PairedDifferencePlotData
    Friend ReadOnly Property Differences As Double()
        Get
            Return DirectCast(_differences.Clone(), Double())
        End Get
    End Property
End Class

''' <summary>One inference computation, then a snapshot before any optional descriptive sort.</summary>
Friend NotInheritable Class WindowsPairedTtest
    Private Sub New()
    End Sub
    Friend Shared Function Prepare(data As TwoGroupsPairedData, createPlot As Boolean,
                                   Optional descriptive As Func(Of TwoGroupsPairedData, Double(), ResultTable) = Nothing) As WindowsPreparedPairedTtest
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim evidence = If(createPlot, WindowsPairedInputAdapter.GetPairEvidence(data), Nothing)
        Dim sourceRows = If(evidence Is Nothing, Nothing, evidence.Pairs.Select(Function(pair) pair.First.WorksheetRow).ToArray())
        Dim describe As Func(Of Double(), ResultTable) = Nothing
        If descriptive IsNot Nothing Then describe = Function(differences) descriptive(data, differences)
        Dim completed = PairedTTestApplicationService.PrepareLegacy(data.X, data.name1, data.name2, createPlot, sourceRows, describe)
        Return New WindowsPreparedPairedTtest(completed.Tables, completed.Differences, completed.Plot)
    End Function
End Class
