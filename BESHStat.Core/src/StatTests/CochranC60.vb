Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports System.Globalization
Imports System.Text
Imports System.Security.Cryptography
Imports System.Numerics

Namespace parametric
    Public Enum CochranCalibration60
        ExactDisjointTail
        ConservativeUpperBound
    End Enum
    Public NotInheritable Class CochranGroup60
        Friend Sub New(id As String,label As String,n As Integer,variance As Double,share As Double,maximum As Boolean,flagged As Boolean)
            Me.Id=id : Me.Label=If(label,"") : Me.Count=n : Me.Variance=variance : Me.Share=share : Me.IsObservedMaximum=maximum : Me.IsFlagged=flagged
        End Sub
        Public ReadOnly Property Id As String
        Public ReadOnly Property Label As String
        Public ReadOnly Property Count As Integer
        Public ReadOnly Property Variance As Double
        Public ReadOnly Property Share As Double
        Public ReadOnly Property IsObservedMaximum As Boolean
        Public ReadOnly Property IsFlagged As Boolean
    End Class
    Public NotInheritable Class CochranCResult60
        Friend Sub New(alpha As Double,diagnostic As String,rows As CochranGroup60(),statistic As Double,critical As Double,probability As Double,sumVariance As Double,overallVariance As Double,complement As Double,unresolved As Boolean,sourceIdentity As String,criticalVariance As Double,pooledVariance As Double,varianceScale As Double,scaledVarianceSum As Double)
            Me.New(alpha,diagnostic,rows,statistic,critical,probability,sumVariance,overallVariance,complement,unresolved,sourceIdentity,criticalVariance,pooledVariance)
            Me.VarianceScale=varianceScale : Me.ScaledVarianceSum=scaledVarianceSum
        End Sub
        Friend Sub New(alpha As Double,diagnostic As String,rows As CochranGroup60(),statistic As Double,critical As Double,probability As Double,sumVariance As Double,overallVariance As Double,complement As Double,unresolved As Boolean,sourceIdentity As String,criticalVariance As Double,pooledVariance As Double)
            Me.New(alpha,diagnostic,rows,statistic,critical,probability,sumVariance,overallVariance,complement,unresolved,sourceIdentity)
            _criticalVariance=criticalVariance : _pooledVariance=pooledVariance
        End Sub
        Friend Sub New(alpha As Double,diagnostic As String,rows As CochranGroup60(),statistic As Double,critical As Double,probability As Double,sumVariance As Double,overallVariance As Double,complement As Double,unresolved As Boolean,sourceIdentity As String)
            Me.New(alpha,diagnostic,rows,statistic,critical,probability,sumVariance,overallVariance,complement,unresolved)
            Me.SourceIdentity=sourceIdentity
        End Sub
        Friend Sub New(alpha As Double,diagnostic As String,Optional rows As CochranGroup60()=Nothing,Optional statistic As Double=Double.NaN,Optional critical As Double=Double.NaN,Optional probability As Double=Double.NaN,Optional sumVariance As Double=Double.NaN,Optional overallVariance As Double=Double.NaN,Optional complement As Double=Double.NaN,Optional unresolved As Boolean=False)
            Me.Alpha=alpha : Me.Diagnostic=diagnostic : _groups=If(rows,Array.Empty(Of CochranGroup60)())
            Me.Statistic=statistic : Me.Critical=critical : Me.ProbabilityBound=probability : Me.SumVariance=sumVariance : Me.OverallVariance=overallVariance
            Me.StatisticComplement=complement : Me.BoundaryUnresolved=unresolved
            Me.Reject=statistic>critical
            _criticalVariance=critical*sumVariance
            _pooledVariance=sumVariance/_groups.Length
        End Sub
        Private ReadOnly _groups As CochranGroup60()
        Private ReadOnly _criticalVariance As Double,_pooledVariance As Double
        ''' <summary>Admitted-data fingerprint, not an invented workbook/worksheet identity.</summary>
        Public ReadOnly Property SourceIdentity As String=""
        Public ReadOnly Property Groups As IReadOnlyList(Of CochranGroup60)
            Get
                Return Array.AsReadOnly(DirectCast(_groups.Clone(),CochranGroup60()))
            End Get
        End Property
        Public ReadOnly Property MaximumIds As IReadOnlyList(Of String)
            Get
                Return Array.AsReadOnly(_groups.Where(Function(g) g.IsObservedMaximum).Select(Function(g) g.Id).ToArray())
            End Get
        End Property
        Public ReadOnly Property Available As Boolean
            Get
                Return _groups.Length>=2
            End Get
        End Property
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property Statistic As Double
        Public ReadOnly Property StatisticComplement As Double
        Public ReadOnly Property Critical As Double
        Public ReadOnly Property ProbabilityBound As Double
        Public ReadOnly Property SumVariance As Double
        Public ReadOnly Property VarianceScale As Double=Double.NaN
        Public ReadOnly Property ScaledVarianceSum As Double=Double.NaN
        Public ReadOnly Property OverallVariance As Double
        Public ReadOnly Property BoundaryUnresolved As Boolean
        Public ReadOnly Property Reject As Boolean
        Public ReadOnly Property GroupCount As Integer
            Get
                Return _groups.Length
            End Get
        End Property
        Public ReadOnly Property Replicates As Integer
            Get
                Return If(_groups.Length=0,0,_groups(0).Count)
            End Get
        End Property
        Public ReadOnly Property GroupDegreesOfFreedom As Integer
            Get
                Return Replicates-1
            End Get
        End Property
        Public ReadOnly Property PooledVariance As Double
            Get
                Return _pooledVariance
            End Get
        End Property
        Public ReadOnly Property ProbabilityCalibration As CochranCalibration60
            Get
                Return If(_groups.Length=2 OrElse Statistic>=.5,CochranCalibration60.ExactDisjointTail,CochranCalibration60.ConservativeUpperBound)
            End Get
        End Property
        Public ReadOnly Property CriticalCalibration As CochranCalibration60
            Get
                Return If(_groups.Length=2 OrElse Critical>=.5,CochranCalibration60.ExactDisjointTail,CochranCalibration60.ConservativeUpperBound)
            End Get
        End Property
        Public ReadOnly Property CriticalVariance As Double
            Get
                Return _criticalVariance
            End Get
        End Property
    End Class

    'Classical equal-replication upper-tail C. No G/lower/two-sided/iterative extension.
    Public NotInheritable Class CochranC60
        Private Sub New()
        End Sub
        Private Shared Function Finite(x As Double) As Boolean
            Return Not Double.IsNaN(x) AndAlso Not Double.IsInfinity(x)
        End Function
        Private Shared Function Sum(values As IEnumerable(Of Double)) As Double
            Dim total=0.0,correction=0.0
            For Each value In values
                Dim y=value-correction,t=total+y
                correction=(t-total)-y : total=t
            Next
            Return total
        End Function
        'Binary64 inputs are exact integers in units 2^-1074. With equal n,
        'n*sum(x^2)-sum(x)^2 compares variances exactly (no epsilon tie policy).
        'BigInteger is part of the existing framework, not a runtime package.
        Private Shared Function VarianceNumerator(values As Double(), cancellation As CancellationToken) As BigInteger
            Dim total=BigInteger.Zero,squares=BigInteger.Zero
            For i=0 To values.Length-1
                If (i And 63)=0 Then cancellation.ThrowIfCancellationRequested()
                Dim bits=BitConverter.DoubleToInt64Bits(values(i)),exponent=CInt((bits >> 52) And &H7FFL)
                Dim mantissa=New BigInteger(bits And &HFFFFFFFFFFFFFL)
                If exponent<>0 Then mantissa=(mantissa+BigInteger.Pow(2,52)) << (exponent-1)
                If bits<0 Then mantissa= -mantissa
                total+=mantissa : squares+=mantissa*mantissa
            Next
            Return values.Length*squares-total*total
        End Function
        Private Shared Function BitLength(value As BigInteger) As Integer
            Dim bytes=value.ToByteArray(),last=bytes.Length-1
            While last>0 AndAlso bytes(last)=0 : last-=1 : End While
            Dim top=CInt(bytes(last)),bits=last*8
            While top>0 : bits+=1 : top=top >> 1 : End While
            Return bits
        End Function
        Private Shared Function VarianceValue(numerator As BigInteger,n As Integer) As Double
            If numerator.IsZero Then Return 0
            Dim denominator=New BigInteger(CLng(n)*(n-1)),binaryExponent=BitLength(numerator)-BitLength(denominator)
            If binaryExponent>=0 Then
                If numerator<(denominator << binaryExponent) Then binaryExponent-=1
            ElseIf (numerator << -binaryExponent)<denominator Then
                binaryExponent-=1
            End If
            Dim exponent=binaryExponent-2148
            If exponent>1023 Then Return Double.NaN
            Dim power=Math.Max(-1074,exponent-52),shift= -2148-power
            Dim dividend=numerator,divisor=denominator
            If shift>=0 Then dividend=dividend << shift Else divisor=divisor << -shift
            Dim remainder As BigInteger,significand=BigInteger.DivRem(dividend,divisor,remainder)
            Dim rounding=(remainder*2).CompareTo(divisor)
            If rounding>0 OrElse (rounding=0 AndAlso Not significand.IsEven) Then significand+=1
            Dim result=CDbl(significand)*Math.Pow(2,power)
            If Not Finite(result) OrElse result=0 Then Return Double.NaN
            Return result
        End Function
        Public Shared Function Analyze(groups As Double()(),ids As String(),labels As String(),Optional alpha As Double=.05,Optional cancellation As CancellationToken=Nothing) As CochranCResult60
            cancellation.ThrowIfCancellationRequested()
            Dim sourceIdentity=""
            Dim unavailable As Func(Of String,CochranCResult60)=Function(reason) New CochranCResult60(alpha,reason,Nothing,Double.NaN,Double.NaN,Double.NaN,Double.NaN,Double.NaN,Double.NaN,False,sourceIdentity)
            If Not Finite(alpha) OrElse alpha<1E-6 OrElse alpha>.5 Then Return unavailable("Cochran C supports finite alpha from 0.000001 through 0.5.")
            If groups Is Nothing OrElse ids Is Nothing OrElse labels Is Nothing OrElse groups.Length<2 OrElse groups.Length>200 OrElse ids.Length<>groups.Length OrElse labels.Length<>groups.Length Then Return unavailable("Cochran C requires 2–200 named admitted groups.")
            If ids.Any(Function(id) String.IsNullOrWhiteSpace(id)) OrElse ids.Distinct(StringComparer.Ordinal).Count()<>ids.Length Then Return unavailable("Cochran C requires unique nonblank stable group identities.")
            If groups.Any(Function(g) g Is Nothing OrElse g.Length<2 OrElse g.Any(Function(v) Not Finite(v))) Then Return unavailable("Cochran C requires at least two finite observations in every admitted group.")
            Dim n=groups(0).Length,k=groups.Length
            If groups.Any(Function(g) g.Length<>n) Then Return unavailable("Cochran C requires equal replication; unequal group counts are unavailable (no G extension).")
            If CLng(n)*k>10000 Then Return unavailable("Cochran C supports at most 10,000 admitted observations, consistent with host transport limits.")
            Dim fingerprint As New StringBuilder("CochranC60/admitted-binary64/v1;")
            For i=0 To k-1
                Dim label=If(labels(i),"")
                fingerprint.Append(ids(i).Length.ToString(CultureInfo.InvariantCulture)).Append(":"c).Append(ids(i)).Append(label.Length.ToString(CultureInfo.InvariantCulture)).Append(":"c).Append(label).Append(";"c).Append(n.ToString(CultureInfo.InvariantCulture)).Append(";"c)
                For Each value In groups(i)
                    fingerprint.Append(BitConverter.DoubleToInt64Bits(value).ToString("X16",CultureInfo.InvariantCulture))
                Next
                cancellation.ThrowIfCancellationRequested()
            Next
            Using hash=SHA256.Create()
                sourceIdentity=BitConverter.ToString(hash.ComputeHash(Encoding.UTF8.GetBytes(fingerprint.ToString()))).Replace("-","").ToLowerInvariant()
            End Using
            Dim variances(k-1) As Double
            Dim numerators(k-1) As BigInteger
            For i=0 To k-1
                cancellation.ThrowIfCancellationRequested()
                numerators(i)=VarianceNumerator(groups(i),cancellation)
                variances(i)=VarianceValue(numerators(i),n)
            Next
            If variances.Any(Function(v) Not Finite(v) OrElse v<0) Then Return unavailable("A sample variance cannot be represented safely in original squared units.")
            Dim exactMaximum=numerators.Max(),maximum=variances.Max()
            If Enumerable.Range(0,k).Any(Function(i) numerators(i)<>exactMaximum AndAlso variances(i)=maximum) Then Return unavailable("Distinct maximum variances round to the same binary64 value; maximum identity is unresolved.")
            If maximum=0 Then Return unavailable("Cochran C is undefined when every sample variance is zero.")
            Dim scaled=variances.Select(Function(v) v/maximum).ToArray(),total=Sum(scaled),statistic=1/total
            Dim maxIndex=Array.IndexOf(variances,maximum),others=Sum(scaled.Where(Function(v,i) i<>maxIndex)),complement=others/total
            If complement=0 AndAlso variances.Where(Function(v,i) i<>maxIndex).Any(Function(v) v>0) Then Return unavailable("Positive variance complement is unrepresentable; no fabricated zero probability.")
            Dim a=(n-1)/2.0,b=(k-1)*a
            Dim marginal=If(complement=0,0,Global.BESHStatNG.Core.distributions.RegularizedIncompleteBeta(complement,b,a))
            If Not Finite(marginal) OrElse marginal<0 OrElse marginal>1 Then Return unavailable("Cochran C marginal beta tail is invalid; no probability is fabricated.")
            Dim probability=Math.Min(1,k*marginal)
            Dim criticalComplement=Global.BESHStatNG.Core.distributions.InverseRegularizedIncompleteBeta(alpha/k,b,a),critical=1-criticalComplement
            Dim residual=k*Global.BESHStatNG.Core.distributions.RegularizedIncompleteBeta(criticalComplement,b,a)
            If Not Finite(residual) OrElse Not Finite(probability) OrElse probability<0 OrElse Not Finite(critical) OrElse critical<1.0/k OrElse critical>=1 OrElse Math.Abs(residual-alpha)>1E-10+1E-8*alpha Then Return unavailable("Cochran C beta calibration is numerically unresolved.")
            If probability=0 AndAlso complement>0 Then Return unavailable("Positive Cochran tail is below representable probability range.")
            cancellation.ThrowIfCancellationRequested()
            Dim reject=statistic>critical,unresolved=(reject<>(probability<alpha))
            Dim rows=Enumerable.Range(0,k).Select(Function(i) New CochranGroup60(ids(i),labels(i),n,variances(i),scaled(i)/total,numerators(i)=exactMaximum,numerators(i)=exactMaximum AndAlso reject AndAlso Not unresolved)).ToArray()
            Dim sumVariance=maximum*total
            If Not Finite(sumVariance) Then sumVariance=Double.NaN
            Dim threshold=maximum*(critical*total),pooled=maximum*(total/k)
            If Not Finite(threshold) Then threshold=Double.NaN
            Dim allValues=groups.SelectMany(Function(g) g).ToArray()
            Dim overall=VarianceValue(VarianceNumerator(allValues,cancellation),allValues.Length)
            Dim diagnostic=If(unresolved,"Numerical critical boundary unresolved; strict stored C > critical decision is disclosed, no group is flagged.","")
            If Double.IsNaN(sumVariance) Then diagnostic &= " Raw variance sum is unrepresentable; scaled inference, pooled variance and critical variance are retained where representable."
            Return New CochranCResult60(alpha,diagnostic.Trim(),rows,statistic,critical,probability,sumVariance,overall,complement,unresolved,sourceIdentity,threshold,pooled,maximum,total)
        End Function
    End Class
End Namespace
