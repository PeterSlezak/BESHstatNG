Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports BESHStatNG.nonparametric

Namespace ExcelCommon
    ''' <summary>Shared Friedman report for the already-admitted complete blocks.
    ''' Number of blocks in the first table is the denominator of Mean Rank and
    ''' the number of within-block average ranks accumulated in Sum Rank.</summary>
    Public NotInheritable Class FriedmanReportPolicy
        Private Sub New()
        End Sub

        Public Shared Function Create(data As Double(,), names As String(), alpha As Double) As List(Of ResultTable)
            Dim test As New Friedman(data, names)
            test.compute()
            test.MCP(alpha)
            Return test.wrapResults()
        End Function

        ''' <summary>Explicit GUI report route. Legacy Create and UDF callers retain four tables.
        ''' An unavailable Nemenyi result adds its diagnostic summary without pairwise output.</summary>
        Public Shared Function CreateWithNemenyi(data As Double(,), names As String(), alpha As Double) As List(Of ResultTable)
            Return New List(Of ResultTable)(Prepare(data, names, alpha).Tables)
        End Function

        Public Shared Function Prepare(data As Double(,), names As String(), alpha As Double,
                                       Optional options As FriedmanPlotOptions52 = Nothing) As FriedmanPreparation52
            Dim test As New Friedman(data, names)
            test.compute()
            test.MCP(alpha)
            Dim output = test.wrapResults()
            Dim inference = test.Nemenyi(alpha)
            output.AddRange(FriedmanNemenyiReport51.Create(inference))
            Return New FriedmanPreparation52(inference, output, If(options, New FriedmanPlotOptions52()))
        End Function
    End Class
End Namespace
