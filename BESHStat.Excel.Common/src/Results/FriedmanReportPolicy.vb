Option Explicit On
Option Strict On
Imports BESHStatNG.Core

Imports System.Collections.Generic
Imports BESHStatNG.Core.nonparametric


    ''' <summary>Shared Friedman report for the already-admitted complete blocks.
    ''' Number of blocks in the first table is the denominator of Mean Rank and
    ''' the number of within-block average ranks accumulated in Sum Rank.</summary>
    Public NotInheritable Class FriedmanReportPolicy
        Private Sub New()
        End Sub

        Public Shared Function Create(data As Double(,), names As String(), alpha As Double) As List(Of ResultTable)
            Dim test As New Friedman(data, names)
            test.ComputeFriedman()
            test.MCP(alpha)
            Return test.wrapResults()
        End Function

        ''' <summary>Explicit GUI report route. Legacy Create and UDF callers retain four tables.
        ''' An unavailable Nemenyi result adds its diagnostic summary without pairwise output.</summary>
        Public Shared Function CreateWithNemenyi(data As Double(,), names As String(), alpha As Double) As List(Of ResultTable)
            Return New List(Of ResultTable)(Prepare(data, names, alpha).Tables)
        End Function

        Public Shared Function Prepare(data As Double(,), names As String(), alpha As Double,
                                       Optional options As FriedmanPlotOptions = Nothing) As FriedmanPreparation
            Return Prepare(data, names, alpha, options, includeNemenyi:=True)
        End Function

        Public Shared Function Prepare(data As Double(,), names As String(), alpha As Double,
                                       options As FriedmanPlotOptions, includeNemenyi As Boolean) As FriedmanPreparation
            Dim test As New Friedman(data, names)
            Dim omnibus = test.ComputeFriedman()
            test.MCP(alpha)
            Dim output = test.wrapResults()
            Dim inference = test.Nemenyi(alpha)
            If includeNemenyi Then output.AddRange(FriedmanNemenyiReport.Create(inference))
            Dim statistic As Double? = Nothing
            Dim probability As Double? = Nothing
            If Not Double.IsNaN(omnibus.TestStatistics1) AndAlso Not Double.IsInfinity(omnibus.TestStatistics1) AndAlso
                omnibus.TestStatistics1 >= 0.0R AndAlso omnibus.Pvalue >= 0.0R AndAlso omnibus.Pvalue <= 1.0R Then
                statistic = omnibus.TestStatistics1
                probability = omnibus.Pvalue
            End If
            Return New FriedmanPreparation(inference, test.FApproximation, statistic, probability, output, If(options, New FriedmanPlotOptions()))
        End Function
    End Class
