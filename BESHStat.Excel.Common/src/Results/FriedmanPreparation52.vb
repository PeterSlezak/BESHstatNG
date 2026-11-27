Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports BESHStatNG.nonparametric

Namespace ExcelCommon
    ''' <summary>One inference object owns the table and chart preparation for a run.</summary>
    Public NotInheritable Class FriedmanPreparation52
        Private ReadOnly tableData As ResultTable()
        Friend Sub New(inference As FriedmanNemenyiResult, tables As IEnumerable(Of ResultTable), options As FriedmanPlotOptions52)
            Me.Inference = inference : Me.Options = options
            Dim output As New List(Of ResultTable)(tables)
            If options.Any Then
                Me.Plots = FriedmanPlotSpec52.Create(inference)
                If Not Me.Plots.NativeAvailable Then
                    Dim diagnostic As New ResultTable
                    diagnostic.AddHeaderTopRow({"Requested Friedman plots unavailable", "Diagnostic"})
                    diagnostic.SetBody(New Object(,) {{"CD diagram / mean-rank plot", Me.Plots.NativeDiagnostic}})
                    output.Add(diagnostic)
                End If
            End If
            tableData = output.ToArray()
        End Sub
        Public ReadOnly Property Inference As FriedmanNemenyiResult
        Public ReadOnly Property Options As FriedmanPlotOptions52
        Public ReadOnly Property Plots As FriedmanPlotSpec52
        Public ReadOnly Property Tables As ResultTable()
            Get
                Return CType(tableData.Clone(), ResultTable())
            End Get
        End Property
    End Class
End Namespace
