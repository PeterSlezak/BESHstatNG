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
    End Class
End Namespace
