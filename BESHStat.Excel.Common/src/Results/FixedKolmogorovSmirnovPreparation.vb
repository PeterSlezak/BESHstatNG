Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports System.Threading


    ''' <summary>Fixed, independently specified continuous-null KS. No fitting or host reads.</summary>
    Public NotInheritable Class FixedKolmogorovSmirnovPreparation
        Private Sub New(groupLabel As String, result As KsResult)
            Me.GroupLabel=If(groupLabel,"") : Me.Result=result
            Me.Table=KolmogorovSmirnovReport.Build(result,Me.GroupLabel)
        End Sub
        Public ReadOnly Property GroupLabel As String
        Public ReadOnly Property Result As KsResult
        Public ReadOnly Property Table As AssumptionTableSpecification
        Public Shared Function Prepare(values As Double(),groupLabel As String,cdf As IFixedContinuousCdf,alpha As Double,Optional cancellation As CancellationToken=Nothing) As FixedKolmogorovSmirnovPreparation
            Return New FixedKolmogorovSmirnovPreparation(groupLabel,KolmogorovSmirnov.Compute(values,cdf,alpha,cancellation))
        End Function
    End Class

    Public NotInheritable Class KolmogorovSmirnovReport
        Private Sub New()
        End Sub
        Public Shared Function Build(result As KsResult,groupLabel As String) As AssumptionTableSpecification
            If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
            Dim rows As New List(Of Object()) From {
                New Object(){"N",result.N},New Object(){"Null mode","Fully specified continuous CDF; parameters fixed independently"},
                New Object(){"Null",result.NullIdentity},New Object(){"Parameters",result.NullParameters},New Object(){"Provenance",result.NullProvenance},
                New Object(){"D+ (ECDF above reference, right limit)",Number(result.StatisticAvailable,result.DPlus)},
                New Object(){"D- magnitude (reference above ECDF, left limit)",Number(result.StatisticAvailable,result.DMinus)},
                New Object(){"D",Number(result.StatisticAvailable,result.D)},New Object(){"p",If(result.PValue.HasValue,CType(result.PValue.GetValueOrDefault(),Object),"Unavailable")},
                New Object(){"Calibration",result.CalibrationMethod},New Object(){"Alpha",result.Alpha},
                New Object(){"Reject (stored p <= alpha)",If(result.Reject.HasValue,CType(result.Reject.GetValueOrDefault(),Object),"Unavailable")},
                New Object(){"Ties",result.HasTies},New Object(){"Diagnostic",result.Diagnostic}}
            If result.PositiveWitness IsNot Nothing Then
                rows.Add(New Object(){"D+ maximizing x",result.PositiveWitness.X})
                rows.Add(New Object(){"D+ ECDF right endpoint",result.PositiveWitness.Empirical})
                rows.Add(New Object(){"D+ reference endpoint",result.PositiveWitness.Reference})
            End If
            If result.NegativeWitness IsNot Nothing Then
                rows.Add(New Object(){"D- maximizing x",result.NegativeWitness.X})
                rows.Add(New Object(){"D- ECDF left endpoint",result.NegativeWitness.Empirical})
                rows.Add(New Object(){"D- reference endpoint",result.NegativeWitness.Reference})
            End If
            Dim body(rows.Count-1,1) As Object
            For i=0 To rows.Count-1 : body(i,0)=rows(i)(0) : body(i,1)=rows(i)(1) : Next
            Return New AssumptionTableSpecification(body,{New String(){"One-sample KS / " & If(groupLabel,""),"Value"}},pvalues:=If(result.PValue.HasValue,New ResultTableCellAddress(){New ResultTableCellAddress(9,2)},Array.Empty(Of ResultTableCellAddress)()),footnotes:={"Independent identically distributed observations and a continuous fully specified null. Sample-point checks do not certify an arbitrary evaluator as a continuous CDF. Exact statistical calibration is not a floating-point error certificate.",If(result.HasTies,result.Diagnostic,"D- is a nonnegative magnitude. No exact admitted ties were detected. Rejection uses stored unrounded p <= alpha; non-rejection is not proof of the null.")})
        End Function
        Friend Shared Function Number(available As Boolean,value As Double) As Object
            Return If(available,CType(value,Object),"Unavailable")
        End Function
    End Class
