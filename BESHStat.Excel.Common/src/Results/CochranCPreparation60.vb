Option Strict On
Imports System
Imports System.Linq
Imports System.Threading
Imports System.Globalization
Imports BESHStatNG.parametric
Namespace ExcelCommon
    Public NotInheritable Class CochranCPreparation60
        Private Sub New()
        End Sub
        Public Shared Function Prepare(input As AssumptionReportInput,alpha As Double,Optional cancellation As CancellationToken=Nothing) As CochranCResult60
            If input Is Nothing Then Return CochranC60.Analyze(Nothing,Nothing,Nothing,alpha,cancellation)
            Dim groups=input.Groups
            Dim ids=If(groups Is Nothing,Nothing,Enumerable.Range(0,groups.Length).Select(Function(i) "admitted:" & i.ToString(CultureInfo.InvariantCulture)).ToArray())
            Return CochranC60.Analyze(groups,ids,input.Names,alpha,cancellation)
        End Function
    End Class
End Namespace
