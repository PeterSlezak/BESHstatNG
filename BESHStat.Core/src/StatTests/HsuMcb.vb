Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Globalization
Imports System.Threading

Namespace parametric
    Public Enum BestDirection
        HighestMean = 1
        LowestMean = -1
    End Enum
    Public NotInheritable Class HsuMcbProbability
        Friend Sub New(value As Double, errorBound As Double, available As Boolean, diagnostic As String, evaluations As Integer)
            Me.Value=value : Me.ErrorBound=errorBound : Me.Available=available : Me.Diagnostic=diagnostic : Me.Evaluations=evaluations
        End Sub
        Public ReadOnly Property Value As Double
        Public ReadOnly Property ErrorBound As Double
        Public ReadOnly Property Available As Boolean
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property Evaluations As Integer
    End Class
    Public NotInheritable Class HsuMcbCalibration
        Friend Sub New(id As String, lower As Double, upper As Double, probability As HsuMcbProbability, work As Integer, reused As Boolean)
            GroupId=id : Me.Lower=lower : Me.Upper=upper : Me.Probability=probability : Me.Work=work : Me.Reused=reused
        End Sub
        Public ReadOnly Property GroupId As String
        Public ReadOnly Property Lower As Double
        ''' <summary>Conservative resolved upper endpoint used in every bound.</summary>
        Public ReadOnly Property Upper As Double
        Public ReadOnly Property Probability As HsuMcbProbability
        Public ReadOnly Property Work As Integer
        Public ReadOnly Property Reused As Boolean
    End Class
    Public NotInheritable Class HsuMcbComparison
        Friend Sub New(group As DunnettGroup, referenceMean As Double, references As String(), estimate As Double, lower As Double, upper As Double,
                       retained As Boolean, boundary As Boolean, margin As Double, lowerDrivers As String(), upperDrivers As String(),
                       upperCandidates As String(), observedBest As Boolean)
            Me.Group=group : BestOtherMean=referenceMean : BestOtherIds=Array.AsReadOnly(DirectCast(references.Clone(),String()))
            Me.Estimate=estimate : Me.Lower=lower : Me.Upper=upper : Me.Retained=retained : Me.Boundary=boundary : CandidateMargin=margin
            LowerCandidateIds=Array.AsReadOnly(DirectCast(lowerDrivers.Clone(),String())) : MarginCompetitorIds=Array.AsReadOnly(DirectCast(upperDrivers.Clone(),String()))
            UpperCandidateIds=Array.AsReadOnly(DirectCast(upperCandidates.Clone(),String())) : Me.ObservedBest=observedBest
        End Sub
        Public ReadOnly Property Group As DunnettGroup
        Public ReadOnly Property BestOtherMean As Double
        Public ReadOnly Property BestOtherIds As IReadOnlyList(Of String)
        Public ReadOnly Property Estimate As Double
        Public ReadOnly Property Lower As Double
        Public ReadOnly Property Upper As Double
        Public ReadOnly Property Retained As Boolean
        Public ReadOnly Property Boundary As Boolean
        ''' <summary>Oriented partition margin m_i; not a nonlinear-contrast SE or p value.</summary>
        Public ReadOnly Property CandidateMargin As Double
        Public ReadOnly Property LowerCandidateIds As IReadOnlyList(Of String)
        Public ReadOnly Property UpperCandidateIds As IReadOnlyList(Of String)
        Public ReadOnly Property MarginCompetitorIds As IReadOnlyList(Of String)
        Public ReadOnly Property ObservedBest As Boolean
    End Class
    Public NotInheritable Class HsuMcbResult
        Friend Sub New(groups As DunnettGroup(), direction As BestDirection, alpha As Double, df As Double, mse As Double, sse As Double,
                       calibrations As HsuMcbCalibration(), comparisons As HsuMcbComparison(), diagnostic As String, work As Integer, elapsed As Double)
            Me.Groups=Array.AsReadOnly(DirectCast(groups.Clone(),DunnettGroup())) : Me.Direction=direction : Me.Alpha=alpha
            DegreesOfFreedom=df : MeanSquareError=mse : WithinSse=sse
            Me.Calibrations=Array.AsReadOnly(DirectCast(calibrations.Clone(),HsuMcbCalibration()))
            Me.Comparisons=Array.AsReadOnly(DirectCast(comparisons.Clone(),HsuMcbComparison()))
            Me.Diagnostic=diagnostic : Me.Work=work : ElapsedMilliseconds=elapsed
            CandidateIds=Array.AsReadOnly(comparisons.Where(Function(c) c.Retained).Select(Function(c) c.Group.Id).ToArray())
        End Sub
        Public ReadOnly Property Groups As IReadOnlyList(Of DunnettGroup)
        Public ReadOnly Property Direction As BestDirection
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property DegreesOfFreedom As Double
        Public ReadOnly Property MeanSquareError As Double
        Public ReadOnly Property WithinSse As Double
        Public ReadOnly Property Calibrations As IReadOnlyList(Of HsuMcbCalibration)
        Public ReadOnly Property Comparisons As IReadOnlyList(Of HsuMcbComparison)
        Public ReadOnly Property CandidateIds As IReadOnlyList(Of String)
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property Work As Integer
        Public ReadOnly Property ElapsedMilliseconds As Double
        Public ReadOnly Property Method As String = "Hsu single-step constrained MCB; candidate partition projection (unequal n)"
        Public ReadOnly Property Available As Boolean
            Get
                Return Diagnostic="" AndAlso Comparisons.Count>0
            End Get
        End Property
    End Class
    Friend NotInheritable Class HsuMcbWorkLimit
        Inherits Exception
    End Class
    Friend NotInheritable Class HsuMcbWork
        Private ReadOnly maximum As Integer, milliseconds As Double, token As CancellationToken
        Private ReadOnly watch As Diagnostics.Stopwatch=Diagnostics.Stopwatch.StartNew()
        Friend Used As Integer
        Friend Sub New(maximum As Integer, milliseconds As Double, token As CancellationToken)
            Me.maximum=maximum : Me.milliseconds=milliseconds : Me.token=token
        End Sub
        Friend Sub Charge()
            token.ThrowIfCancellationRequested()
            If Used>=maximum OrElse watch.Elapsed.TotalMilliseconds>milliseconds Then Throw New HsuMcbWorkLimit()
            Used+=1
        End Sub
        Friend ReadOnly Property Elapsed As Double
            Get
                Return watch.Elapsed.TotalMilliseconds
            End Get
        End Property
    End Class
    ''' <summary>Independent normal one-way means with positive common pooled variance.
    ''' Invert the one-sided pivotal event inside each possible-best partition, then
    ''' project its gap box. No observed-winner control, p/SE fiction or omnibus gate.</summary>
    Public NotInheritable Class HsuMcb
        Private Sub New()
        End Sub
        Public Shared Function Tail(q As Double, competitorCounts As Integer(), candidateCount As Integer, df As Double,
                                    Optional cancellation As CancellationToken=Nothing, Optional maximumWork As Integer=64000000) As HsuMcbProbability
            Dim work As New HsuMcbWork(maximumWork,300000,cancellation)
            Try
                Return New HsuMcbIntegrator(competitorCounts,candidateCount,df,cancellation,maximumWork,work).Tail(q)
            Catch ex As HsuMcbWorkLimit
                Return New HsuMcbProbability(Double.NaN,Double.NaN,False,"HSU_MCB_WORK_LIMIT: probability work, subdivision or time limit.",work.Used)
            End Try
        End Function
        Private Shared Function Calibrate(counts As Integer(), nc As Integer, df As Double, alpha As Double, work As HsuMcbWork,
                                          token As CancellationToken, perSolve As Integer) As HsuMcbCalibration
            Dim before=work.Used, evaluator As New HsuMcbIntegrator(counts,nc,df,token,perSolve,work)
            If counts.Length=1 Then
                Dim critical=If(alpha=0.5,0,Global.BESHStatNG.Core.distributions.T_Inv_2T(2*alpha,df)), p=evaluator.Tail(critical)
                If Not p.Available Then Throw New ArithmeticException(p.Diagnostic)
                If alpha=0.5 Then Return New HsuMcbCalibration("",0,0,p,work.Used-before,False)
                If critical<=0 OrElse Not Dunnett.Finite(critical) Then Throw New ArithmeticException("HSU_MCB_CRITICAL: Student inverse did not resolve a positive critical.")
                Dim unit=BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(critical)+1)-critical
                Dim lower=critical,upper=critical,pl=p,pu=p,delta=unit
                For expansion=0 To 63
                    If pl.Value-pl.ErrorBound>alpha AndAlso pu.Value+pu.ErrorBound<=alpha Then Exit For
                    lower=Math.Max(0,critical-delta) : upper=critical+delta
                    If Not Dunnett.Finite(upper) Then Throw New ArithmeticException("HSU_MCB_CRITICAL: nonrepresentable Student bracket.")
                    If work.Used-before+2>perSolve Then Throw New HsuMcbWorkLimit()
                    work.Charge() : pl=evaluator.Tail(lower)
                    work.Charge() : pu=evaluator.Tail(upper)
                    If Not pl.Available OrElse Not pu.Available Then Throw New ArithmeticException("HSU_MCB_CRITICAL: Student tail unresolved.")
                    delta*=2
                Next
                If pl.Value-pl.ErrorBound<=alpha OrElse pu.Value+pu.ErrorBound>alpha OrElse upper-lower>1e-7*Math.Max(1,upper) Then Throw New ArithmeticException("HSU_MCB_CRITICAL: unresolved Student bracket; no approximate/zero fallback.")
                Return New HsuMcbCalibration("",lower,upper,pu,work.Used-before,False)
            End If
            Dim lo=If(alpha=0.5,0,Global.BESHStatNG.Core.distributions.T_Inv_2T(2*alpha,df)), hi=Global.BESHStatNG.Core.distributions.T_Inv_2T(2*alpha/counts.Length,df)
            Dim pHi=evaluator.Tail(hi)
            For expansion=0 To 15
                If Not pHi.Available Then Throw New ArithmeticException(pHi.Diagnostic)
                If pHi.Value+pHi.ErrorBound<=alpha Then Exit For
                hi=hi*1.2+0.1 : pHi=evaluator.Tail(hi)
            Next
            If Not pHi.Available OrElse pHi.Value+pHi.ErrorBound>alpha Then Throw New ArithmeticException("HSU_MCB_CRITICAL: no resolved upper bracket.")
            For iteration=0 To 63
                If hi-lo<=1.0E-7*Math.Max(1,hi) Then Exit For
                Dim mid=lo+(hi-lo)/2, p=evaluator.Tail(mid)
                If Not p.Available Then Throw New ArithmeticException(p.Diagnostic)
                If p.Value-p.ErrorBound>alpha Then
                    lo=mid
                ElseIf p.Value+p.ErrorBound<=alpha Then
                    hi=mid : pHi=p
                Else
                    Dim left=lo+(hi-lo)/4,right=hi-(hi-lo)/4
                    Dim pl=evaluator.Tail(left),pr=evaluator.Tail(right), advanced=False
                    If Not pl.Available OrElse Not pr.Available Then Throw New ArithmeticException("HSU_MCB_CRITICAL: refinement unavailable.")
                    If pl.Value-pl.ErrorBound>alpha Then lo=left : advanced=True
                    If pr.Value+pr.ErrorBound<=alpha Then hi=right : pHi=pr : advanced=True
                    If Not advanced Then Exit For
                End If
            Next
            If Not Dunnett.Finite(hi) OrElse hi-lo>2.0E-6*Math.Max(1,hi) Then Throw New ArithmeticException("HSU_MCB_CRITICAL: unresolved critical bracket.")
            Return New HsuMcbCalibration("",lo,hi,pHi,work.Used-before,False)
        End Function
        Public Shared Function Analyze(groups As IEnumerable(Of DunnettGroup), direction As BestDirection, Optional alpha As Double=0.05,
                                       Optional cancellation As CancellationToken=Nothing, Optional admittedAnovaMse As Double?=Nothing,
                                       Optional maximumWork As Integer=256000000, Optional perSolveWork As Integer=64000000,
                                       Optional maximumMilliseconds As Double=300000) As HsuMcbResult
            cancellation.ThrowIfCancellationRequested()
            Dim all=If(groups,Enumerable.Empty(Of DunnettGroup)()).ToArray(),df As Double=0,mse=Double.NaN,sse=Double.NaN
            Dim work As New HsuMcbWork(maximumWork,maximumMilliseconds,cancellation)
            Dim unavailable As Func(Of String,HsuMcbResult)=Function(reason) New HsuMcbResult(all,direction,alpha,df,mse,sse,{}, {},reason,work.Used,work.Elapsed)
            If direction<>BestDirection.HighestMean AndAlso direction<>BestDirection.LowestMean Then Return unavailable("HSU_MCB_DIRECTION: choose highest or lowest mean.")
            If all.Length<2 OrElse all.Length>20 OrElse all.Any(Function(g) g Is Nothing) Then Return unavailable("HSU_MCB_GROUPS: require 2..20 admitted groups.")
            If Not Dunnett.Finite(alpha) OrElse alpha<0.000001 OrElse alpha>0.5 Then Return unavailable("HSU_MCB_ALPHA: supported alpha is 0.000001..0.5.")
            If maximumWork<=0 OrElse perSolveWork<=0 OrElse Not Dunnett.Finite(maximumMilliseconds) OrElse maximumMilliseconds<=0 Then Return unavailable("HSU_MCB_BUDGET: positive finite work/time budgets required.")
            Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
            For Each g In all
                If String.IsNullOrWhiteSpace(g.Id) OrElse Not ids.Add(g.Id) Then Return unavailable("HSU_MCB_ID: distinct nonblank stable identities required.")
                If g.Count<1 OrElse Not Dunnett.Finite(g.Mean) OrElse Not Dunnett.Finite(g.WithinSse) OrElse g.WithinSse<0 OrElse (g.Count=1 AndAlso g.WithinSse<>0) Then Return unavailable("HSU_MCB_SUMMARY: invalid count/mean/SSE; singleton SSE must be zero.")
                df+=CDbl(g.Count)-1
            Next
            If df<1 OrElse df>1000000 OrElse CDbl(all.Max(Function(g) g.Count))/all.Min(Function(g) g.Count)>10000 Then Return unavailable("HSU_MCB_DOMAIN: df 1..1000000 and count ratios <=10000 required.")
            sse=OneWayGroupMoments.WithinSum(all.Select(Function(g) g.WithinSse)) : mse=sse/df
            If Not Dunnett.Finite(sse) OrElse Not Dunnett.Finite(mse) OrElse mse<=0 Then Return unavailable("HSU_MCB_VARIANCE: finite SSE and positive finite pooled MSE required.")
            If admittedAnovaMse.HasValue Then
                Dim supplied=admittedAnovaMse.Value,bound=64*2.2204460492503131E-16*all.Sum(Function(g) CDbl(g.Count))*Math.Max(mse,Math.Abs(supplied))
                If Not Dunnett.Finite(supplied) OrElse supplied<=0 OrElse Math.Abs(supplied-mse)>bound Then Return unavailable("HSU_MCB_POOLED_DISAGREEMENT: actual admitted ANOVA MSE differs from SSE/df.")
                mse=supplied
            End If
            Try
                Dim cache As New Dictionary(Of String,HsuMcbCalibration), calibrations As New List(Of HsuMcbCalibration)
                'Direction affects projection only. Caller-specific work/time limits bypass shared reuse.
                Dim shareCalibration = all.Length > 2 AndAlso maximumWork = 256000000 AndAlso perSolveWork = 64000000 AndAlso
                    maximumMilliseconds = 300000 AndAlso McpCalibrationCache.Enabled
                Dim completed = If(shareCalibration, New Dictionary(Of String, McpCalibrationCertificate)(StringComparer.Ordinal), Nothing)
                For b=0 To all.Length-1
                    cancellation.ThrowIfCancellationRequested()
                    Dim candidate=all(b)
                    Dim competitors=all.Where(Function(g) g.Id<>candidate.Id).Select(Function(g) g.Count).OrderBy(Function(n) n).ToArray()
                    Dim key="Hsu56-v2:" & all(b).Count & ":" & String.Join(",",competitors) & ":" & df.ToString("R",CultureInfo.InvariantCulture) & ":" & alpha.ToString("R",CultureInfo.InvariantCulture)
                    Dim value As HsuMcbCalibration=Nothing,reused=cache.TryGetValue(key,value)
                    If Not reused Then
                        If shareCalibration Then
                            Dim sharedKey = McpCalibrationCache.Key("HsuMCB:one-sided:GK15-v1", competitors, candidate.Count, df, alpha)
                            Dim saved As McpCalibrationCertificate = Nothing
                            reused = McpCalibrationCache.TryGet(sharedKey, saved)
                            If reused Then
                                Dim probability As New HsuMcbProbability(saved.Probability, saved.ErrorBound, True, "", saved.Evaluations)
                                value = New HsuMcbCalibration("", saved.Lower, saved.Upper, probability, 0, True)
                            Else
                                value = Calibrate(competitors, candidate.Count, df, alpha, work, cancellation, perSolveWork)
                                completed.Add(sharedKey, New McpCalibrationCertificate(value.Lower, value.Upper, value.Upper,
                                    value.Probability.Value, value.Probability.ErrorBound, value.Probability.Evaluations))
                            End If
                        Else
                            'Retain the direct Student/custom-budget sequential route.
                            value = Calibrate(competitors, candidate.Count, df, alpha, work, cancellation, perSolveWork)
                        End If
                        cache.Add(key, value)
                    End If
                    calibrations.Add(New HsuMcbCalibration(all(b).Id,value.Lower,value.Upper,value.Probability,If(reused,0,value.Work),reused))
                Next
                Dim k=all.Length,s=CDbl(direction), h(k-1,k-1) As Double, margins(k-1) As Double,boundary(k-1) As Boolean,retained(k-1) As Boolean
                Dim differences(k - 1, k - 1) As Double, meanOrder(k - 1, k - 1) As Integer
                For b=0 To k-1
                    Dim minimum=Double.PositiveInfinity,lowMinimum=Double.PositiveInfinity
                    For j=0 To k-1
                        If j=b Then Continue For
                        work.Charge()
                        If b < j Then
                            differences(b, j) = all(b).MeanDifference(all(j), meanOrder(b, j))
                            differences(j, b) = -differences(b, j)
                            meanOrder(j, b) = -meanOrder(b, j)
                        End If
                        Dim gap=s*differences(b,j),se=Math.Sqrt(mse)*Math.Sqrt(1.0/all(b).Count+1.0/all(j).Count)
                        h(b,j)=gap+calibrations(b).Upper*se
                        Dim low=gap+calibrations(b).Lower*se
                        If Not Dunnett.Finite(h(b,j)) OrElse Not Dunnett.Finite(low) OrElse Not Dunnett.Finite(se) OrElse se<=0 Then Return unavailable("HSU_MCB_GEOMETRY: nonrepresentable gap/SE/partition bound.")
                        minimum=Math.Min(minimum,h(b,j)) : lowMinimum=Math.Min(lowMinimum,low)
                    Next
                    margins(b)=minimum : retained(b)=minimum>=0 : boundary(b)=lowMinimum<=0 AndAlso minimum>=0
                Next
                If Not retained.Any(Function(b) b) Then Return unavailable("HSU_MCB_PARTITIONS: no feasible candidate.")
                Dim rows As New List(Of HsuMcbComparison)
                For i=0 To k-1
                    Dim index=i,others=Enumerable.Range(0,k).Where(Function(j) j<>index).ToArray()
                    Dim best = others(0)
                    For Each j In others
                        If s * meanOrder(j, best) > 0 Then best = j
                    Next
                    Dim references = others.Where(Function(j) meanOrder(j, best) = 0).Select(Function(j) all(j).Id).ToArray()
                    Dim referenceMean = all(best).Mean, estimate = differences(i, best)
                    Dim lower=0.0,upper=If(retained(i),margins(i),0.0)
                    For b=0 To k-1
                        If b<>i AndAlso retained(b) Then lower=Math.Min(lower,-h(b,i))
                    Next
                    Dim lowerIds=others.Where(Function(b) retained(b) AndAlso -h(b,index)=lower).Select(Function(b) all(b).Id).ToArray()
                    Dim drivers=others.Where(Function(j) h(index,j)=margins(index)).Select(Function(j) all(j).Id).ToArray()
                    Dim originalLower=If(direction=BestDirection.HighestMean,lower,-upper),originalUpper=If(direction=BestDirection.HighestMean,upper,-lower)
                    If Not Dunnett.Finite(estimate) OrElse originalLower>estimate OrElse originalUpper<estimate OrElse originalLower>0 OrElse originalUpper<0 Then Return unavailable("HSU_MCB_PROJECTION: finite ordered zero-containing bounds must enclose the stored estimate.")
                    Dim ownPartition=If(retained(i),New String(){all(i).Id},New String(){})
                    'Every feasible partition attains a projected zero endpoint.
                    'For nonzero extrema retain only the exact attaining partitions.
                    Dim feasibleIds=Enumerable.Range(0,k).Where(Function(b) retained(b)).Select(Function(b) all(b).Id).ToArray()
                    Dim lowerCandidates=If(lower=0,feasibleIds,lowerIds),upperCandidates=If(upper=0,feasibleIds,ownPartition)
                    rows.Add(New HsuMcbComparison(all(i),referenceMean,references,estimate,originalLower,originalUpper,retained(i),boundary(i),margins(i),If(direction=BestDirection.HighestMean,lowerCandidates,upperCandidates),drivers,If(direction=BestDirection.HighestMean,upperCandidates,lowerCandidates),s*meanOrder(i,best)>=0))
                Next
                cancellation.ThrowIfCancellationRequested()
                'Never publish a cancelled, exhausted, invalid or partially projected family.
                If completed IsNot Nothing Then
                    For Each entry In completed
                        McpCalibrationCache.Publish(entry.Key, entry.Value)
                    Next
                End If
                Return New HsuMcbResult(all,direction,alpha,df,mse,sse,calibrations.ToArray(),rows.ToArray(),"",work.Used,work.Elapsed)
            Catch ex As HsuMcbWorkLimit
                Return unavailable("HSU_MCB_WORK_LIMIT: cumulative/per-solve work, subdivision depth or elapsed-time budget exhausted; no partial family.")
            Catch ex As ArithmeticException
                Return unavailable(ex.Message)
            End Try
        End Function
    End Class
End Namespace
