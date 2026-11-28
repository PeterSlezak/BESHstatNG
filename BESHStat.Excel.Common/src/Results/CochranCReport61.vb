Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.parametric
Namespace ExcelCommon
    Public NotInheritable Class CochranCOptions61
        Public Sub New(Optional variancePlot As Boolean=False)
            Me.VariancePlot=variancePlot
        End Sub
        Public ReadOnly Property VariancePlot As Boolean
    End Class
    Public NotInheritable Class CochranCPrepared61
        Public Sub New(result As CochranCResult60,Optional variancePlot As Boolean=False)
            If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
            Me.Result=result
            If variancePlot Then Plot=CochranVarianceSpec61.Build(result)
            Dim summary As New AssumptionTableSpecification({{"Procedure","Classical equal-replication upper-tail C; F/beta union calibration"},{"Available",result.Available},{"Diagnostic",result.Diagnostic},{"Groups k",If(result.Available,CType(result.GroupCount,Object),Nothing)},{"Replication n",If(result.Available,CType(result.Replicates,Object),Nothing)},{"Per-group df",If(result.Available,CType(result.GroupDegreesOfFreedom,Object),Nothing)},{"Alpha",result.Alpha},{"C",Number(result.Statistic)},{"C critical",Number(result.Critical)},{"p (upper bound)",Number(result.ProbabilityBound)},{"Tail calibration",If(result.Available,result.ProbabilityCalibration.ToString(),"Unavailable")},{"Critical calibration",If(result.Available,result.CriticalCalibration.ToString(),"Unavailable")},{"Strict C > critical",If(result.Available,CType(result.Reject,Object),Nothing)},{"Numerical boundary unresolved",result.BoundaryUnresolved},{"Sum of sample variances",Number(result.SumVariance)},{"Pooled within-group variance",Number(result.PooledVariance)},{"Overall sample variance (N-1)",Number(result.OverallVariance)},{"Critical variance (Ccrit * sum)",Number(result.CriticalVariance)}}, {New String(){"Cochran C variance-outlier test","Value"}},pvalues:={New ResultTableCellAddress(10,2)},footnotes:={"Independent normal groups, equal replication; common variance under H0. Upper-tail maximum only; no deletion. Non-rejection is not proof of homogeneity.","p is an upper bound below C=0.5, exact for disjoint exceedances C>=0.5/k=2. Critical calibration is separate. Stored unrounded strict decision governs flags; equality does not reject.",If(Plot Is Nothing,"No portable chart requested.","Variance plot: " & If(Plot.Available,"spec available; Windows chart requested after successful output; native NOT_RUN",Plot.Diagnostic))})
            Dim tables As New List(Of AssumptionTableSpecification) From {summary}
            If result.Available Then
                Dim body(result.Groups.Count-1,6) As Object
                For i=0 To result.Groups.Count-1
                    Dim g=result.Groups(i)
                    body(i,0)=Display(g) : body(i,1)=g.Count : body(i,2)=g.Count-1 : body(i,3)=g.Variance : body(i,4)=g.Share : body(i,5)=g.IsObservedMaximum : body(i,6)=g.IsFlagged
                Next
                tables.Add(New AssumptionTableSpecification(body,{New String(){"Cochran group [identity]","n","df","Sample variance","Variance share","Observed maximum","Flagged maximum"}}))
            End If
            Me.Tables=tables.AsReadOnly()
        End Sub
        Public ReadOnly Property Result As CochranCResult60
        Public ReadOnly Property Plot As CochranVarianceSpec61
        Public ReadOnly Property Tables As IReadOnlyList(Of AssumptionTableSpecification)
        Private Shared Function Number(value As Double) As Object
            Return If(Double.IsNaN(value) OrElse Double.IsInfinity(value),Nothing,CType(value,Object))
        End Function
        Public Shared Function Display(group As CochranGroup60) As String
            Return If(String.IsNullOrEmpty(group.Label),"(blank)",group.Label) & " [" & group.Id & "]"
        End Function
        Public Shared Function Prepare(input As AssumptionReportInput,options As CochranCOptions61,alpha As Double,Optional cancellation As CancellationToken=Nothing) As CochranCPrepared61
            If options Is Nothing Then Return Nothing
            Return New CochranCPrepared61(CochranCPreparation60.Prepare(input,alpha,cancellation),options.VariancePlot)
        End Function
    End Class
End Namespace
