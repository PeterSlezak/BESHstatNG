Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports System.Collections.Generic
Imports System.Threading


    Public Enum KolmogorovSmirnovNormalityMode
        FittedNormalMonteCarlo=0
        FixedNormal=1
    End Enum
    Public NotInheritable Class KolmogorovSmirnovNormalityOptions
        Public Sub New(Optional mode As KolmogorovSmirnovNormalityMode=KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo,Optional mean As Double=0,Optional standardDeviation As Double=1,Optional replicates As Integer=9999,Optional seed As UInteger=FittedNormalKsOptions.DefaultSeed)
            Me.Mode=mode : Me.Mean=mean : Me.StandardDeviation=standardDeviation : Me.Replicates=replicates : Me.Seed=seed
        End Sub
        Public ReadOnly Property Mode As KolmogorovSmirnovNormalityMode
        Public ReadOnly Property Mean As Double
        Public ReadOnly Property StandardDeviation As Double
        Public ReadOnly Property Replicates As Integer
        Public ReadOnly Property Seed As UInteger
    End Class

    ''' <summary>A single admitted group and the exact one-time tested snapshot.
    ''' Source metadata is retained only when supplied by the original admission.</summary>
    Public NotInheritable Class KolmogorovSmirnovGroupResult
        Friend Sub New(index As Integer,label As String,n As Integer,mode As KolmogorovSmirnovNormalityMode,alpha As Double,statistic As KsResult,fitted As FittedNormalKsResult,sources As IEnumerable(Of UnivariateObservationSource),Optional diagnostic As String="")
            Me.GroupIndex=index : Me.GroupId="group-" & (index+1).ToString(Globalization.CultureInfo.InvariantCulture) : Me.GroupLabel=If(label,"")
            Me.N=n : Me.Mode=mode : Me.Alpha=alpha
            Me.Statistic=statistic : Me.Fitted=fitted : Me.Sources=Array.AsReadOnly(sources.ToArray())
            Me.Diagnostic=If(diagnostic<>"",diagnostic,If(fitted IsNot Nothing,fitted.Diagnostic,If(statistic IsNot Nothing,statistic.Diagnostic,"KS unavailable.")))
            Me.Table=BuildTable()
        End Sub
        Public ReadOnly Property GroupIndex As Integer
        Public ReadOnly Property N As Integer
        Public ReadOnly Property Mode As KolmogorovSmirnovNormalityMode
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property GroupId As String
        Public ReadOnly Property GroupLabel As String
        Public ReadOnly Property Statistic As KsResult
        Public ReadOnly Property Fitted As FittedNormalKsResult
        Public ReadOnly Property Sources As IReadOnlyList(Of UnivariateObservationSource)
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property Table As AssumptionTableSpecification
        Public ReadOnly Property NullMode As String
            Get
                Return If(Mode=KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo,"Normality: mean and unbiased SD estimated; refitted Monte Carlo",If(Mode=KolmogorovSmirnovNormalityMode.FixedNormal,"Goodness-of-fit: fixed normal parameters","Unsupported KS null mode"))
            End Get
        End Property
        Public ReadOnly Property PValue As Double?
            Get
                Return If(Fitted IsNot Nothing,Fitted.PValue,If(Statistic Is Nothing,Nothing,Statistic.PValue))
            End Get
        End Property
        Public ReadOnly Property Reject As Boolean?
            Get
                Return If(Fitted IsNot Nothing,Fitted.Reject,If(Statistic Is Nothing,Nothing,Statistic.Reject))
            End Get
        End Property
        Public ReadOnly Property CalibrationMethod As String
            Get
                Return If(Fitted IsNot Nothing,Fitted.CalibrationMethod,If(Statistic IsNot Nothing,Statistic.CalibrationMethod,"Unavailable"))
            End Get
        End Property
        Private Function BuildTable() As AssumptionTableSpecification
            Dim valid=Statistic IsNot Nothing AndAlso Statistic.StatisticAvailable
            Dim mean=If(Fitted IsNot Nothing,Fitted.Mean,If(Statistic IsNot Nothing,Statistic.Mean,Nothing))
            Dim sd=If(Fitted IsNot Nothing,Fitted.StandardDeviation,If(Statistic IsNot Nothing,Statistic.StandardDeviation,Nothing))
            Dim rows As New List(Of Object()) From {
                New Object(){"N",n},New Object(){"Null mode",NullMode},New Object(){"Mean",Number(mean)},New Object(){"SD (fitted: n-1 divisor)",Number(sd)},
                New Object(){"D+ (ECDF right above reference)",If(valid,CType(If(Statistic Is Nothing,0,Statistic.DPlus),Object),"Unavailable")},
                New Object(){"D- magnitude (reference above ECDF left)",If(valid,CType(If(Statistic Is Nothing,0,Statistic.DMinus),Object),"Unavailable")},
                New Object(){"D",If(valid,CType(If(Statistic Is Nothing,0,Statistic.D),Object),"Unavailable")},
                New Object(){"p",Number(PValue)},New Object(){"Calibration",CalibrationMethod},New Object(){"Alpha",Number(Alpha)},
                New Object(){"Reject (stored unrounded p <= alpha)",If(Reject.HasValue,CType(Reject.GetValueOrDefault(),Object),"Unavailable")},New Object(){"Diagnostic",Diagnostic}}
            If valid Then
                rows.Add(New Object(){"D+ witness x",Statistic.PositiveWitness.X}) : rows.Add(New Object(){"D+ ECDF endpoint",Statistic.PositiveWitness.Empirical}) : rows.Add(New Object(){"D+ reference endpoint",Statistic.PositiveWitness.Reference})
                rows.Add(New Object(){"D- witness x",Statistic.NegativeWitness.X}) : rows.Add(New Object(){"D- ECDF endpoint",Statistic.NegativeWitness.Empirical}) : rows.Add(New Object(){"D- reference endpoint",Statistic.NegativeWitness.Reference})
                rows.Add(New Object(){"Exact ties",Statistic.HasTies})
            End If
            If Fitted IsNot Nothing Then
                rows.Add(New Object(){"B",Fitted.B}) : rows.Add(New Object(){"Exceedances b (D_sim >= D_obs)",If(Fitted.Exceedances.HasValue,CType(Fitted.Exceedances.GetValueOrDefault(),Object),"Unavailable")})
                rows.Add(New Object(){"Seed",Fitted.Seed}) : rows.Add(New Object(){"MC generator/calibration version",Fitted.Version}) : rows.Add(New Object(){"MC p resolution",Fitted.Resolution})
                rows.Add(New Object(){"Uncertainty method",Fitted.UncertaintyMethod}) : rows.Add(New Object(){"MC uncertainty lower",Number(Fitted.UncertaintyLower)}) : rows.Add(New Object(){"MC uncertainty upper",Number(Fitted.UncertaintyUpper)})
                rows.Add(New Object(){"MC uncertainty straddles alpha",If(Fitted.CalibrationAvailable,CType(Fitted.NearAlpha,Object),"Unavailable")})
            End If
            Dim body(rows.Count-1,1) As Object
            For i=0 To rows.Count-1 : body(i,0)=rows(i)(0) : body(i,1)=rows(i)(1) : Next
            Return New AssumptionTableSpecification(body,{New String(){"Kolmogorov-Smirnov / " & GroupLabel & " [" & GroupId & "]","Value"}},pvalues:=If(PValue.HasValue,New ResultTableCellAddress(){New ResultTableCellAddress(8,2)},Array.Empty(Of ResultTableCellAddress)()),footnotes:={"Independent identically distributed continuous observations. D- is a nonnegative magnitude; N is sample size, never degrees of freedom. " & If(valid AndAlso Statistic.HasTies,Diagnostic,"No exact admitted ties with available geometry; no rounding/discrete model is assumed."),"Fitted calibration refits mean and unbiased SD in every replicate; p=(b+1)/(B+1), never an ordinary exact KS p after fitting. A near-alpha MC decision is not claimed stable. Non-rejection is not proof of the null."})
        End Function
        Private Shared Function Number(value As Double?) As Object
            Return If(value.HasValue AndAlso Not Double.IsNaN(value.GetValueOrDefault()) AndAlso Not Double.IsInfinity(value.GetValueOrDefault()),CType(value.GetValueOrDefault(),Object),"Unavailable")
        End Function
    End Class

    Public NotInheritable Class KolmogorovSmirnovNormalityPreparation
        Private Sub New()
        End Sub
        Public Shared Function Prepare(input As AssumptionReportInput,options As KolmogorovSmirnovNormalityOptions,alpha As Double,Optional cancellation As CancellationToken=Nothing) As IReadOnlyList(Of KolmogorovSmirnovGroupResult)
            If options Is Nothing Then Return Array.Empty(Of KolmogorovSmirnovGroupResult)()
            Dim groups=input.Groups,names=input.Names,session As New FittedNormalKsSession,results As New List(Of KolmogorovSmirnovGroupResult)
            For g=0 To groups.Length-1
                cancellation.ThrowIfCancellationRequested()
                Dim statistic As KsResult=Nothing,fitted As FittedNormalKsResult=Nothing,diagnostic=""
                If options.Mode=KolmogorovSmirnovNormalityMode.FixedNormal Then
                    statistic=KolmogorovSmirnov.Compute(groups(g),New FixedNormalCdf(options.Mean,options.StandardDeviation),alpha,cancellation)
                ElseIf options.Mode=KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo Then
                    Try
                        fitted=FittedNormalKs.Compute(groups(g),New FittedNormalKsOptions(options.Replicates,options.Seed),alpha,session,cancellation)
                        statistic=fitted.Statistic
                    Catch ex As ArgumentException
                        diagnostic="KS calibration options unavailable: choose 1999 or 9999 replicates and a nonzero versioned seed."
                    End Try
                Else
                    diagnostic="Unsupported KS null mode; no fitted/fixed substitution was made."
                End If
                Dim index=g
                results.Add(New KolmogorovSmirnovGroupResult(g,names(g),groups(g).Length,options.Mode,alpha,statistic,fitted,input.Sources.Where(Function(s) s.GroupIndex=index),diagnostic))
            Next
            Return results.AsReadOnly()
        End Function
    End Class
