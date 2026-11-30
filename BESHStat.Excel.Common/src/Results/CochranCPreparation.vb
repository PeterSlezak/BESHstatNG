Option Strict On
Imports System
Imports System.Linq
Imports System.Threading
Imports System.Globalization
Imports BESHStatNG.Core.parametric

    Public NotInheritable Class CochranCPreparation
        Private Sub New()
        End Sub
        Public Shared Function Prepare(input As AssumptionReportInput,alpha As Double,Optional cancellation As CancellationToken=Nothing) As CochranCResult
            If input Is Nothing Then Return CochranC.Analyze(Nothing,Nothing,Nothing,alpha,cancellation)
            Dim groups=input.Groups
            Dim ids=If(groups Is Nothing,Nothing,Enumerable.Range(0,groups.Length).Select(Function(i) "admitted:" & i.ToString(CultureInfo.InvariantCulture)).ToArray())
            Return CochranC.Analyze(groups,ids,input.Names,alpha,cancellation)
        End Function
    End Class
