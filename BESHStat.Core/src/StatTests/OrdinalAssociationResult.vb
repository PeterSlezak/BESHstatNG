Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq

Namespace contingencytable
    ''' <summary>One original measure, SE, p and raw untruncated interval; display text is copied without parsing.</summary>
    Public NotInheritable Class OrdinalAssociationMeasure
        Friend Sub New(id As String, label As String, legacy As TestResult, lower As Double, upper As Double, alpha As Double)
            Me.Id=id : Me.Label=label : Estimate=legacy.TestStatistics1 : StandardError=legacy.DF1
            PValue=legacy.Pvalue : LegacyInterval=legacy.strSpecialInformation
            LowerLimit=lower : UpperLimit=upper : Me.Alpha=alpha
        End Sub
        Public ReadOnly Property Id As String
        Public ReadOnly Property Label As String
        Public ReadOnly Property Estimate As Double
        Public ReadOnly Property StandardError As Double
        Public ReadOnly Property PValue As Double
        Public ReadOnly Property LowerLimit As Double
        Public ReadOnly Property UpperLimit As Double
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property LegacyInterval As String
        Public Function ToLegacyResult() As TestResult
            Return New TestResult With {.TestStatistics1=Estimate,.DF1=StandardError,.Pvalue=PValue,.strSpecialInformation=LegacyInterval}
        End Function
    End Class
    Public NotInheritable Class OrdinalAssociationResult
        Friend Sub New(measures As IEnumerable(Of OrdinalAssociationMeasure), comparisonAvailable As Boolean)
            Me.Measures=Array.AsReadOnly(measures.ToArray())
            PlotAvailable=comparisonAvailable
            PlotDiagnostic=If(comparisonAvailable,String.Empty,"Ordinal plot unavailable: a row or column variable has no varying admitted categories (degenerate margins); legacy estimates, SEs, intervals and p-values are retained.")
        End Sub
        Public ReadOnly Property Measures As IReadOnlyList(Of OrdinalAssociationMeasure)
        Public ReadOnly Property PlotAvailable As Boolean
        Public ReadOnly Property PlotDiagnostic As String
        Public Function ToLegacyResults() As (TestResult,TestResult,TestResult,TestResult)
            Return (Measures(0).ToLegacyResult(),Measures(1).ToLegacyResult(),Measures(2).ToLegacyResult(),Measures(3).ToLegacyResult())
        End Function
    End Class
End Namespace
