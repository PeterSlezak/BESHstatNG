Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core.nonparametric


    ''' <summary>One inference object owns the table and chart preparation for a run.</summary>
    Public NotInheritable Class FriedmanPreparation
        Private ReadOnly tableData As ResultTable()
        Friend Sub New(inference As FriedmanNemenyiResult, fApproximation As Friedman.FApproximationResult,
                       chiSquare As Double?, chiSquareProbability As Double?,
                       tables As IEnumerable(Of ResultTable), options As FriedmanPlotOptions)
            Me.Inference = inference : Me.Options = options
            Me.FApproximation = fApproximation
            Me.ChiSquare = chiSquare
            Me.ChiSquareUpperTailProbability = chiSquareProbability
            Dim output As New List(Of ResultTable)(tables)
            If options.Any Then
                Me.Plots = FriedmanPlotSpec.Create(inference)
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
        Public ReadOnly Property FApproximation As Friedman.FApproximationResult
        Public ReadOnly Property ChiSquare As Double?
        Public ReadOnly Property ChiSquareUpperTailProbability As Double?
        Public ReadOnly Property Options As FriedmanPlotOptions
        Public ReadOnly Property Plots As FriedmanPlotSpec
        Public ReadOnly Property Tables As ResultTable()
            Get
                Return CType(tableData.Clone(), ResultTable())
            End Get
        End Property
    End Class
