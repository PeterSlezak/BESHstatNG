Option Strict On
Imports BESHStatNG.Core.distributions
Imports System
Imports System.Linq
Imports System.Globalization
Imports System.Xml.Linq
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class HsuMcbTests
    Private Shared Function FixturePath(name As String) As String
        Return IO.Path.Combine(AppContext.BaseDirectory,"TestData","HsuMcb56",name)
    End Function
    Private Shared Function Rows(name As String) As String()()
        Return IO.File.ReadAllLines(FixturePath(name)).Skip(1).Select(Function(line) line.Split(ChrW(9))).ToArray()
    End Function
    Private Shared Function Number(value As String) As Double
        Return Double.Parse(value,CultureInfo.InvariantCulture)
    End Function
    Public Shared Function RawFixture(key As String) As DunnettGroup()
        Dim lines=IO.File.ReadAllLines(FixturePath("raw.csv")).Skip(1).Select(Function(line) line.Split(","c)).Where(Function(c) c(0)=key)
        Return lines.GroupBy(Function(c) c(1)).Select(Function(g) Dunnett.Summarize(g.Key,If(g.Key="g1","", "duplicate"),g.Select(Function(v) Number(v(2))).ToArray())).ToArray()
    End Function
    <DataTestMethod> <DataRow("balanced",0.05)> <DataRow("balanced",0.01)> <DataRow("tie",0.05)> <DataRow("tie",0.01)>
    <DataRow("unequal",0.05)> <DataRow("unequal",0.01)> <DataRow("imbalance",0.05)> <DataRow("imbalance",0.01)>
    Public Sub IndependentRCalibrationsAndAllProjectedRows(key As String,alpha As Double)
        Dim groups=RawFixture(key),cal=Rows("r-calibrations.tsv").Where(Function(v) v(0)=key AndAlso Number(v(1))=alpha).ToArray()
        For Each direction In {BestDirection.HighestMean,BestDirection.LowestMean}
            Dim result=HsuMcb.Analyze(groups,direction,alpha)
            Assert.IsTrue(result.Available,result.Diagnostic)
            Assert.AreEqual(Number(cal(0)(5)),result.DegreesOfFreedom)
            Assert.AreEqual(Number(cal(0)(7)),result.MeanSquareError,1e-10+1e-10*result.MeanSquareError)
            For Each c In result.Calibrations
                Dim expected=cal.Single(Function(v) v(2)=c.GroupId),reference=Number(expected(8))
                Assert.AreEqual(reference,c.Upper,1e-7+1e-6*Math.Abs(reference))
                Assert.IsTrue(c.Lower<=c.Upper)
                If groups.Length>2 Then Assert.IsTrue(c.Probability.Value+c.Probability.ErrorBound<=alpha)
            Next
            Dim expectedRows=Rows("r-rows.tsv").Where(Function(v) v(0)=key AndAlso Number(v(1))=alpha AndAlso Number(v(2))=CInt(direction)).ToArray()
            For Each row In result.Comparisons
                Dim expected=expectedRows.Single(Function(v) v(3)=row.Group.Id)
                Dim scale=Math.Max(1,Math.Max(Math.Abs(row.Estimate),Math.Max(Math.Abs(row.Lower),Math.Abs(row.Upper))))
                Assert.AreEqual(Number(expected(4)),row.Estimate,1e-10)
                Assert.AreEqual(Number(expected(5)),row.Lower,1e-7*scale+1e-6*Math.Abs(Number(expected(5))))
                Assert.AreEqual(Number(expected(6)),row.Upper,1e-7*scale+1e-6*Math.Abs(Number(expected(6))))
                Assert.AreEqual(Boolean.Parse(expected(7)),row.Retained)
                CollectionAssert.AreEqual(expected(9).Split(";"c),row.BestOtherIds.ToArray())
                CollectionAssert.AreEqual(expected(12).Split(";"c),row.LowerCandidateIds.ToArray())
                CollectionAssert.AreEqual(expected(13).Split(";"c),row.UpperCandidateIds.ToArray())
            Next
            If key="imbalance" AndAlso direction=BestDirection.HighestMean Then
                Assert.IsTrue(result.Comparisons.Any(Function(row) row.LowerCandidateIds.Contains("g0")),"Non-observed-best feasible partition must drive a lower endpoint.")
            End If
            Capture(key & "-" & CInt(direction) & "-" & alpha.ToString(CultureInfo.InvariantCulture),result)
        Next
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)> <DataRow(8)> <DataRow(9)> <DataRow(10)>
    Public Sub IndependentProbabilityMatrixMarginalUnionAndTinyTails(index As Integer)
        Dim input=Rows("probability-inputs.tsv")(index),reference=Rows("r-probabilities.tsv")(index)
        Dim counts=input(1).Split(";"c).Select(Function(v) Integer.Parse(v,CultureInfo.InvariantCulture)).ToArray(),q=Number(input(3)),df=Number(input(2))
        Dim p=HsuMcb.Tail(q,counts.Skip(1).ToArray(),counts(0),df)
        Assert.IsTrue(p.Available,p.Diagnostic)
        Dim expected=Number(reference(3)),errorValue=Number(reference(4)),budget=1e-8+1e-6*Math.Abs(expected)
        Assert.IsTrue(errorValue<budget,"Reference uncertainty exceeds prespecified budget.")
        Assert.AreEqual(expected,p.Value,budget)
        If expected>0 AndAlso expected<=1e-6 Then Assert.IsTrue(Math.Abs(p.Value-expected)/expected<=.01)
        Dim marginal=Number(reference(6))
        Assert.IsTrue(p.Value+p.ErrorBound>=marginal AndAlso p.Value-p.ErrorBound<=Math.Min(1,(counts.Length-1)*marginal))
        Dim folder=Environment.GetEnvironmentVariable("BESH_MCB_CAPTURE")
        If Not String.IsNullOrEmpty(folder) Then
            folder=IO.Path.Combine(folder,If(Environment.Version.Major<5,"net48","net10")) : IO.Directory.CreateDirectory(folder)
            Dim xml As New XDocument(New XElement("probability",New XAttribute("id",index),New XAttribute("q",q),New XAttribute("df",df),New XAttribute("actual",p.Value),New XAttribute("reference",expected),New XAttribute("referenceError",errorValue),New XAttribute("estimatedError",p.ErrorBound),New XAttribute("work",p.Evaluations)))
            xml.Save(IO.Path.Combine(folder,"probability-" & index & ".xml"))
        End If
    End Sub
    Public Shared Function Balanced(Optional tie As Boolean=False) As DunnettGroup()
        Dim raw={New Double(){1,2,3},New Double(){2,3,4},New Double(){6,7,8},If(tie,New Double(){6,7,8},New Double(){6.25,7.25,8.25})}
        Return raw.Select(Function(v,i) Dunnett.Summarize("g" & i,ChrW(65+i).ToString(),v)).ToArray()
    End Function
    Public Shared Function Unequal() As DunnettGroup()
        Dim raw={New Double(){11,12,13,14},New Double(){7,8,9,10,11,12},New Double(){8,9,10,11,12},New Double(){13,14,15,16,17,18,19}}
        Return raw.Select(Function(v,i) Dunnett.Summarize("g" & i,ChrW(65+i).ToString(),v)).ToArray()
    End Function
    Public Shared Sub Capture(key As String,result As HsuMcbResult)
        Dim directory=Environment.GetEnvironmentVariable("BESH_MCB_CAPTURE")
        If String.IsNullOrEmpty(directory) Then Return
        directory=IO.Path.Combine(directory,If(Environment.Version.Major<5,"net48","net10")) : IO.Directory.CreateDirectory(directory)
        Dim root As New XElement("mcb",New XAttribute("key",key),New XAttribute("available",result.Available),New XAttribute("diagnostic",result.Diagnostic),New XAttribute("direction",CInt(result.Direction)),New XAttribute("alpha",result.Alpha),New XAttribute("df",result.DegreesOfFreedom),New XAttribute("mse",result.MeanSquareError),New XAttribute("sse",result.WithinSse),New XAttribute("work",result.Work),New XAttribute("milliseconds",result.ElapsedMilliseconds))
        For Each g In result.Groups
            root.Add(New XElement("group",New XAttribute("id",g.Id),New XAttribute("label",g.Label),New XAttribute("n",g.Count),New XAttribute("mean",g.Mean),New XAttribute("sse",g.WithinSse)))
        Next
        For Each c In result.Calibrations
            root.Add(New XElement("calibration",New XAttribute("id",c.GroupId),New XAttribute("lower",c.Lower),New XAttribute("upper",c.Upper),New XAttribute("tail",c.Probability.Value),New XAttribute("error",c.Probability.ErrorBound),New XAttribute("work",c.Work),New XAttribute("reused",c.Reused)))
        Next
        For Each row In result.Comparisons
            root.Add(New XElement("row",New XAttribute("id",row.Group.Id),New XAttribute("referenceMean",row.BestOtherMean),New XAttribute("references",String.Join(",",row.BestOtherIds)),New XAttribute("estimate",row.Estimate),New XAttribute("lower",row.Lower),New XAttribute("upper",row.Upper),New XAttribute("retained",row.Retained),New XAttribute("boundary",row.Boundary),New XAttribute("margin",row.CandidateMargin),New XAttribute("lowerDrivers",String.Join(",",row.LowerCandidateIds)),New XAttribute("upperDrivers",String.Join(",",row.UpperCandidateIds)),New XAttribute("marginDrivers",String.Join(",",row.MarginCompetitorIds))))
        Next
        Dim document As New XDocument(root) : document.Save(IO.Path.Combine(directory,key & ".xml"))
    End Sub
    <DoNotParallelize>
    <TestMethod>
    Public Sub BalancedCalibrationProjectionAndClosedZeroBounds()
        Dim groups = Balanced()
        Try
            ' Simulate a predecessor that left the identical calibration key warm.
            Dim predecessor = HsuMcb.Analyze(groups, BestDirection.HighestMean)
            Assert.IsTrue(predecessor.Available, predecessor.Diagnostic)
            Dim primed = HsuMcb.Analyze(groups, BestDirection.HighestMean)
            AssertBalancedProjection(primed, 4)

            McpCalibrationCache.Clear()
            CollectionAssert.AreEqual(New Long() {0, 0, 0, 0}, McpCalibrationCache.Statistics())
            Dim cold = HsuMcb.Analyze(groups, BestDirection.HighestMean)
            AssertBalancedProjection(cold, 3)
            Dim warm = HsuMcb.Analyze(groups, BestDirection.HighestMean)
            AssertBalancedProjection(warm, 4)
            For i As Integer = 0 To cold.Comparisons.Count - 1
                Dim before = cold.Comparisons(i), after = warm.Comparisons(i)
                Assert.AreEqual(before.Group.Id, after.Group.Id)
                Assert.AreEqual(before.Estimate, after.Estimate)
                Assert.AreEqual(before.Lower, after.Lower)
                Assert.AreEqual(before.Upper, after.Upper)
            Next
            For i As Integer = 0 To cold.Calibrations.Count - 1
                Assert.AreEqual(cold.Calibrations(i).Lower, warm.Calibrations(i).Lower)
                Assert.AreEqual(cold.Calibrations(i).Upper, warm.Calibrations(i).Upper)
            Next
            Capture("balanced-high-.05", cold)
            Capture("balanced-high-.05-warm", warm)
        Finally
            McpCalibrationCache.Clear()
        End Try
    End Sub

    Private Shared Sub AssertBalancedProjection(result As HsuMcbResult, expectedReuses As Integer)
        Assert.IsTrue(result.Available,result.Diagnostic)
        Assert.AreEqual(8.0,result.DegreesOfFreedom) : Assert.AreEqual(1.0,result.MeanSquareError)
        Assert.AreEqual(expectedReuses,result.Calibrations.Where(Function(c) c.Reused).Count())
        Dim width=result.Calibrations(0).Upper*Math.Sqrt(2.0/3)
        For Each row In result.Comparisons
            Assert.AreEqual(Math.Min(0,row.Estimate-width),row.Lower,1.0E-12)
            Assert.AreEqual(Math.Max(0,row.Estimate+width),row.Upper,1.0E-12)
            Assert.IsTrue(row.Lower<=0 AndAlso row.Upper>=0)
        Next
    End Sub
    <TestMethod>
    Public Sub SingleComparisonFiniteDfAndExactHalfAlphaBoundary()
        Dim groups={New DunnettGroup("a","",1,1,0),New DunnettGroup("b","",2,0,1)}
        Dim result=HsuMcb.Analyze(groups,BestDirection.HighestMean)
        Assert.IsTrue(result.Available,result.Diagnostic)
        Dim c=result.Calibrations(0)
        Assert.AreEqual(Global.BESHStatNG.Core.distributions.T_Inv_2T(.1,1),c.Upper,1e-7)
        Assert.IsTrue(c.Lower<c.Upper AndAlso c.Probability.Value+c.Probability.ErrorBound<=.05)
        Dim half=HsuMcb.Analyze({New DunnettGroup("a","same",2,0,1),New DunnettGroup("b","same",2,0,1)},BestDirection.LowestMean,.5)
        Assert.IsTrue(half.Available,half.Diagnostic)
        Assert.IsTrue(half.Comparisons.All(Function(r) r.Retained AndAlso r.Boundary AndAlso r.Lower=0 AndAlso r.Upper=0))
        For Each row In half.Comparisons
            CollectionAssert.AreEqual(New String(){"a","b"},row.LowerCandidateIds.ToArray())
            CollectionAssert.AreEqual(New String(){"a","b"},row.UpperCandidateIds.ToArray())
        Next
        Capture("single-boundary",half)
    End Sub
    <TestMethod>
    Public Sub InvalidFamiliesCancellationWorkAndDefensiveCollections()
        Dim bad=HsuMcb.Analyze({New DunnettGroup("a","A",2,0,0),New DunnettGroup("b","B",2,1,0)},BestDirection.HighestMean)
        Assert.IsFalse(bad.Available)
        Assert.IsFalse(HsuMcb.Analyze(Balanced(),CType(0,BestDirection)).Available)
        Assert.IsFalse(HsuMcb.Analyze(Balanced(),BestDirection.HighestMean,maximumWork:=1).Available)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() HsuMcb.Analyze(Balanced(),BestDirection.HighestMean,cancellation:=New Threading.CancellationToken(True)))
        Dim raw=Balanced(), result=HsuMcb.Analyze(raw,BestDirection.HighestMean,.5)
        Assert.IsTrue(result.Available,result.Diagnostic)
        raw(0)=Nothing : Assert.IsNotNull(result.Groups(0))
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(result.CandidateIds,Collections.Generic.IList(Of String)).Add("invented"))
    End Sub
#If BESHSTAT_WINDOWS_PARALLEL_POLICY Then
    <DoNotParallelize>
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)> <DataRow(8)> <DataRow(9)>
    Public Sub DeclaredEngineeringDomainAndCumulativeBudget(index As Integer)
#Else
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)> <DataRow(8)> <DataRow(9)>
    Public Sub DeclaredEngineeringDomainAndCumulativeBudget(index As Integer)
#End If
        'Frozen before this matrix's first execution; probability-level cases are separate.
        Dim sizes={New Integer(){1,2},New Integer(){2,2},New Integer(){1,1,1,6},Enumerable.Repeat(4,5).ToArray(),Enumerable.Repeat(4,10).ToArray(),Enumerable.Repeat(6,20).ToArray(),New Integer(){500001,500001},New Integer(){1,1,10000},Enumerable.Repeat(2,5).Concat(Enumerable.Repeat(5,5)).Concat(Enumerable.Repeat(20,5)).Concat(Enumerable.Repeat(100,5)).ToArray(),Enumerable.Repeat(20001,5).ToArray()}
        Dim alphas={.000001,.001,.1,.001,.1,.001,.000001,.05,.05,.01},n=sizes(index)
        Dim groups=n.Select(Function(v,i) New DunnettGroup("domain:" & i,"group " & i,v,CDbl(i)/n.Length,CDbl(v)-1)).ToArray()
        Dim result=HsuMcb.Analyze(groups,BestDirection.HighestMean,alphas(index))
        Capture("domain-" & index,result)
        Assert.IsTrue(result.Available,result.Diagnostic)
        Assert.IsTrue(result.Work<=256000000 AndAlso result.ElapsedMilliseconds<=300000)
        For Each c In result.Calibrations
            Dim marginal=Global.BESHStatNG.Core.distributions.T_Inv_2T(2*alphas(index),result.DegreesOfFreedom)
            Dim bonf=Global.BESHStatNG.Core.distributions.T_Inv_2T(2*alphas(index)/(n.Length-1),result.DegreesOfFreedom)
            Assert.IsTrue(c.Upper>=marginal AndAlso c.Upper<=bonf+2e-6*Math.Max(1,bonf))
            Assert.IsTrue(c.Upper>=c.Lower)
        Next
    End Sub
    <TestMethod>
    Public Sub ExactBoundaryAdjacentValuesAndRepresentableAffineInvariance()
        Dim seed=HsuMcb.Analyze({New DunnettGroup("a","same",2,0,1),New DunnettGroup("b","same",2,0,1)},BestDirection.HighestMean)
        Assert.IsTrue(seed.Available,seed.Diagnostic)
        Dim d=seed.Calibrations(0).Upper
        Dim atBoundary={New DunnettGroup("a","same",2,0,1),New DunnettGroup("b","same",2,d,1)}
        Dim exact=HsuMcb.Analyze(atBoundary,BestDirection.HighestMean)
        Assert.IsTrue(exact.Available,exact.Diagnostic)
        Assert.IsTrue(exact.Comparisons(0).Retained AndAlso exact.Comparisons(0).Boundary)
        Dim bits=BitConverter.DoubleToInt64Bits(d)
        For Each delta In {-1L,1L}
            Dim g={atBoundary(0),New DunnettGroup("b","same",2,BitConverter.Int64BitsToDouble(bits+delta),1)}
            Dim r=HsuMcb.Analyze(g,BestDirection.HighestMean)
            Assert.AreEqual(delta<0,r.Comparisons(0).Retained)
        Next
        Dim baseline={New DunnettGroup("a","",2,2,1),New DunnettGroup("b","",2,4,1)}
        Dim high=HsuMcb.Analyze(baseline,BestDirection.HighestMean)
        Dim shifted=HsuMcb.Analyze(baseline.Reverse().Select(Function(g) New DunnettGroup(g.Id,g.Label,g.Count,1024-2*g.Mean,4*g.WithinSse)),BestDirection.LowestMean)
        For Each row In high.Comparisons
            Dim reflected=shifted.Comparisons.Single(Function(v) v.Group.Id=row.Group.Id)
            Assert.AreEqual(-2*row.Estimate,reflected.Estimate)
            Assert.AreEqual(-2*row.Upper,reflected.Lower,1e-12)
            Assert.AreEqual(-2*row.Lower,reflected.Upper,1e-12)
            Assert.AreEqual(row.Retained,reflected.Retained)
        Next
        For Each bad In {Double.NaN,Double.PositiveInfinity,-1.0}
            Assert.IsFalse(HsuMcb.Analyze({New DunnettGroup("a","A",2,0,bad),baseline(1)},BestDirection.HighestMean).Available)
        Next
        Assert.IsFalse(HsuMcb.Analyze({New DunnettGroup("a","A",1,0,1),baseline(1)},BestDirection.HighestMean).Available)
        Assert.IsFalse(HsuMcb.Analyze({baseline(0),baseline(0)},BestDirection.HighestMean).Available)
        Assert.IsFalse(HsuMcb.Analyze(baseline,BestDirection.HighestMean,admittedAnovaMse:=2).Available)
    End Sub
    <TestMethod>
    Public Sub MonotonicOneSidedTailsZeroRankIdentityAndInverseBracket()
        Dim tails={0.0,1.0,3.0}.Select(Function(q) HsuMcb.Tail(q,{3,3},3,5)).ToArray()
        Assert.IsTrue(tails.All(Function(p) p.Available))
        Assert.AreEqual(2.0/3,tails(0).Value,1e-9)
        Assert.IsTrue(tails(0).Value>tails(1).Value AndAlso tails(1).Value>tails(2).Value)
        Dim twenty=HsuMcb.Tail(0,Enumerable.Repeat(3,19).ToArray(),3,1)
        Assert.IsTrue(twenty.Available,twenty.Diagnostic) : Assert.AreEqual(.95,twenty.Value,1e-9)
        Dim result=HsuMcb.Analyze({New DunnettGroup("a","",3,0,2),New DunnettGroup("b","",3,0,2),New DunnettGroup("c","",3,0,2)},BestDirection.HighestMean)
        Assert.IsTrue(result.Available,result.Diagnostic)
        For Each row In result.Comparisons
            Dim other=result.Groups.Where(Function(g) g.Id<>row.Group.Id).Select(Function(g) g.Id).ToArray()
            Assert.IsTrue(row.ObservedBest)
            CollectionAssert.AreEqual(other,row.BestOtherIds.ToArray())
            CollectionAssert.AreEqual(other,row.LowerCandidateIds.ToArray())
            CollectionAssert.AreEqual(New String(){row.Group.Id},row.UpperCandidateIds.ToArray())
            CollectionAssert.AreEqual(other,row.MarginCompetitorIds.ToArray())
        Next
        Dim c=result.Calibrations(0),lo=HsuMcb.Tail(c.Lower,{3,3},3,6),hi=HsuMcb.Tail(c.Upper,{3,3},3,6)
        Assert.IsTrue(lo.Available AndAlso hi.Available)
        Assert.IsTrue(lo.Value-lo.ErrorBound>.05 AndAlso hi.Value+hi.ErrorBound<=.05)
        Assert.IsFalse(HsuMcb.Tail(-1,{3},3,6).Available)
        Assert.IsFalse(HsuMcb.Tail(Double.NaN,{3},3,6).Available)
        Assert.IsFalse(HsuMcb.Analyze({},BestDirection.HighestMean).Available)
        Assert.IsFalse(HsuMcb.Analyze({New DunnettGroup("a","",2,Double.NaN,1),New DunnettGroup("b","",2,0,1)},BestDirection.HighestMean).Available)
    End Sub
#If BESHSTAT_WINDOWS_PARALLEL_POLICY Then
    <DoNotParallelize>
    <TestMethod>
    Public Sub ActiveQuadratureCancellationAndIndependentWorkTimeDomainLimits()
#Else
    <TestMethod>
    Public Sub ActiveQuadratureCancellationAndIndependentWorkTimeDomainLimits()
#End If
        McpCalibrationCache.Clear() ' Require active quadrature, independently of prior tests.
        Dim groups={New DunnettGroup("a","",1,0,0),New DunnettGroup("b","",1,1,0),New DunnettGroup("c","",1,2,0),New DunnettGroup("d","",2,3,1)}
        Using cancel As New Threading.CancellationTokenSource()
            cancel.CancelAfter(10)
            Dim watch=Diagnostics.Stopwatch.StartNew()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() HsuMcb.Analyze(groups,BestDirection.HighestMean,cancellation:=cancel.Token))
            Assert.IsTrue(watch.ElapsedMilliseconds<5000)
        End Using
        For Each limited In {HsuMcb.Analyze(groups,BestDirection.HighestMean,perSolveWork:=1),HsuMcb.Analyze(groups,BestDirection.HighestMean,maximumMilliseconds:=.000001)}
            Assert.IsFalse(limited.Available) : Assert.AreEqual(0,limited.Comparisons.Count)
            StringAssert.Contains(limited.Diagnostic,"HSU_MCB_WORK_LIMIT")
        Next
        For Each alpha In {Double.NaN,.0000001,.500001}
            Assert.IsFalse(HsuMcb.Analyze(groups,BestDirection.HighestMean,alpha).Available)
        Next
        Assert.IsFalse(HsuMcb.Analyze({New DunnettGroup("a","",1,0,0),New DunnettGroup("b","",10001,1,10000)},BestDirection.HighestMean).Available)
        Assert.IsFalse(HsuMcb.Analyze({New DunnettGroup("a","",2,0,Double.MaxValue),New DunnettGroup("b","",2,1,Double.MaxValue)},BestDirection.HighestMean).Available)
        Assert.IsFalse(HsuMcb.Analyze({New DunnettGroup("a","",2,Double.MaxValue,1),New DunnettGroup("b","",2,-Double.MaxValue,1)},BestDirection.HighestMean).Available)
        Assert.IsFalse(HsuMcb.Analyze(Enumerable.Range(0,21).Select(Function(i) New DunnettGroup("id" & i,"",2,i,1)),BestDirection.HighestMean).Available)
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)>
    Public Sub ConservativeStudentBracketsAgainstDirectUpperTailRQuantiles(index As Integer)
        Dim row=Rows("student-reference.tsv")(index),n1=Integer.Parse(row(1)),n2=Integer.Parse(row(2)),alpha=Number(row(3)),reference=Number(row(6))
        Dim result=HsuMcb.Analyze({New DunnettGroup("domain:0","A",n1,0,n1-1.0),New DunnettGroup("domain:1","B",n2,.5,n2-1.0)},BestDirection.HighestMean,alpha)
        Assert.IsTrue(result.Available,result.Diagnostic)
        For Each c In result.Calibrations
            Assert.IsTrue(c.Lower<=reference AndAlso c.Upper>=reference,"Independent Student quantile must lie inside the computational bracket.")
            Assert.AreEqual(reference,c.Upper,1e-7+1e-6*Math.Abs(reference))
            Assert.IsTrue(c.Probability.Value+c.Probability.ErrorBound<=alpha)
            Dim counts=If(c.GroupId="domain:0",New Integer(){n2},New Integer(){n1}),nc=If(c.GroupId="domain:0",n1,n2)
            Dim p=HsuMcb.Tail(reference,counts,nc,result.DegreesOfFreedom)
            Assert.IsTrue(p.Available)
            Assert.IsTrue(Math.Abs(p.Value-alpha)<=p.ErrorBound,"Student tail computational allowance must cover independent pt/qt discrepancy.")
        Next
        Capture(If(Integer.Parse(row(4))>=0,"domain-" & row(4),"student-" & index),result)
    End Sub
    <TestMethod>
    Public Sub LargeRepresentableRawTranslationAndReflectionPreserveInference()
        Dim original=HsuMcb.Analyze(RawFixture("balanced"),BestDirection.HighestMean)
        Assert.IsTrue(original.Available,original.Diagnostic)
        Dim reference=Rows("r-calibrations.tsv").Single(Function(v) v(0)="balanced" AndAlso Number(v(1))=.05 AndAlso v(2)="g0")
        Assert.AreEqual(Number(reference(8)),original.Calibrations(0).Upper,1e-7+1e-6*Math.Abs(Number(reference(8))))
        Dim raw=IO.File.ReadAllLines(FixturePath("raw.csv")).Skip(1).Select(Function(line) line.Split(","c)).Where(Function(v) v(0)="balanced").GroupBy(Function(v) v(1)).ToArray(),offset=Math.Pow(2,40)
        For Each factor In {1.0,-2.0}
            Dim groups=raw.Select(Function(g) Dunnett.Summarize(g.Key,"",g.Select(Function(v) offset+factor*Number(v(2))).ToArray())).ToArray()
            Dim transformed=HsuMcb.Analyze(groups,If(factor>0,BestDirection.HighestMean,BestDirection.LowestMean))
            Assert.IsTrue(transformed.Available,transformed.Diagnostic)
            Assert.AreEqual(8*factor*factor,transformed.WithinSse)
            For i=0 To 3
                Dim a=original.Comparisons(i),b=transformed.Comparisons(i)
                Assert.AreEqual(a.Estimate*factor,b.Estimate)
                Assert.AreEqual(If(factor>0,a.Lower*factor,a.Upper*factor),b.Lower)
                Assert.AreEqual(If(factor>0,a.Upper*factor,a.Lower*factor),b.Upper)
                Assert.AreEqual(a.Retained,b.Retained)
            Next
        Next
    End Sub
    <TestMethod>
    Public Sub UnequalGroupPermutationRetainsIdentityAlignedIndependentBounds()
        Dim input=RawFixture("unequal"),ordered={input(3),input(1),input(0),input(2)}
        Dim result=HsuMcb.Analyze(ordered,BestDirection.HighestMean)
        Assert.IsTrue(result.Available,result.Diagnostic)
        CollectionAssert.AreEqual(New String(){"g3","g1","g0","g2"},result.Groups.Select(Function(g) g.Id).ToArray())
        Dim rowsReference=Rows("r-rows.tsv").Where(Function(v) v(0)="unequal" AndAlso Number(v(1))=.05 AndAlso Number(v(2))=1).ToArray()
        Dim cals=Rows("r-calibrations.tsv").Where(Function(v) v(0)="unequal" AndAlso Number(v(1))=.05).ToArray()
        For Each row In result.Comparisons
            Dim expected=rowsReference.Single(Function(v) v(3)=row.Group.Id),cal=cals.Single(Function(v) v(2)=row.Group.Id)
            Dim scale=Math.Max(1,Math.Max(Math.Abs(row.Estimate),Math.Max(Math.Abs(row.Lower),Math.Abs(row.Upper))))
            Assert.AreEqual(Number(expected(4)),row.Estimate,1e-10)
            Assert.AreEqual(Number(expected(5)),row.Lower,1e-7*scale+1e-6*Math.Abs(Number(expected(5))))
            Assert.AreEqual(Number(expected(6)),row.Upper,1e-7*scale+1e-6*Math.Abs(Number(expected(6))))
            Assert.AreEqual(Boolean.Parse(expected(7)),row.Retained)
            CollectionAssert.AreEquivalent(expected(12).Split(";"c),row.LowerCandidateIds.ToArray())
            CollectionAssert.AreEquivalent(expected(13).Split(";"c),row.UpperCandidateIds.ToArray())
            Dim actualCal=result.Calibrations.Single(Function(c) c.GroupId=row.Group.Id)
            Assert.AreEqual(Number(cal(8)),actualCal.Upper,1e-7+1e-6*Math.Abs(Number(cal(8))))
        Next
        Capture("permuted-unequal",result)
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)>
    Public Sub JointCalibrationSupportedAlphaExtremesUseIndependentOneSidedReference(index As Integer)
        Dim row=Rows("joint-extreme-reference.tsv")(index),alpha=Number(row(0)),reference=Number(row(1))
        Dim result=HsuMcb.Analyze(Balanced(),BestDirection.HighestMean,alpha)
        Assert.IsTrue(result.Available,result.Diagnostic)
        Assert.IsTrue(result.Calibrations(0).Upper>0,"At alpha .5 only a single comparison has critical zero.")
        Assert.AreEqual(reference,result.Calibrations(0).Upper,1e-7+1e-6*Math.Abs(reference))
        Assert.IsTrue(result.Calibrations(0).Probability.Value+result.Calibrations(0).Probability.ErrorBound<=alpha)
        Capture("joint-extreme-" & index,result)
    End Sub
    <DataTestMethod>
    <DataRow(-1)> <DataRow(0)> <DataRow(1)>
    Public Sub Binary64MeanOrderKeepsExactTiesAndAdjacentValues(adjacent As Integer)
        Dim bits = BitConverter.DoubleToInt64Bits(0.5)
        Dim raw = {New Double() {0, 0.1, 1.5}, New Double() {0.1, BitConverter.Int64BitsToDouble(bits + adjacent), 1},
                   New Double() {0, 0.1, 0.2}}
        Dim labels = {"A", "B", "C"}
        Dim permutations = {New Integer() {0, 1, 2}, New Integer() {0, 2, 1}, New Integer() {1, 0, 2},
                            New Integer() {1, 2, 0}, New Integer() {2, 0, 1}, New Integer() {2, 1, 0}}
        ' Exact rational differences from the represented observations.
        Dim bMinusA = If(adjacent < 0, -1.0 / 54043195528445952.0, If(adjacent > 0, 1.0 / 27021597764222976.0, 0.0))
        Dim trueRank = {0, adjacent, -2}
        For Each scale In {1.0, -1.0, 8.0}
            For Each shift In If(scale = 1, New Double() {0, -0.5}, New Double() {0})
                For Each duplicate In {False, True}
                    For Each order In permutations
                        Dim groups = order.Select(Function(i)
                                                      Dim values = raw(i).Select(Function(x) x * scale + shift).Reverse().ToArray()
                                                      If duplicate AndAlso i = 1 Then values = values.Concat(values).ToArray()
                                                      Return Dunnett.Summarize(labels(i), labels(i), values)
                                                  End Function).ToArray()
                        Dim a = groups.Single(Function(g) g.Id = "A"), b = groups.Single(Function(g) g.Id = "B")
                        If shift = 0 Then Assert.AreEqual(a.Mean, b.Mean)
                        Dim ordering As Integer
                        Assert.AreEqual(scale * bMinusA, b.MeanDifference(a, ordering))
                        Assert.AreEqual(Math.Sign(scale) * adjacent, ordering)
                        For Each direction In {BestDirection.HighestMean, BestDirection.LowestMean}
                            Dim oriented = CInt(direction) * Math.Sign(scale)
                            Dim result = HsuMcb.Analyze(groups, direction)
                            Assert.IsTrue(result.Available, result.Diagnostic)
                            CollectionAssert.AreEqual(order.Select(Function(i) labels(i)).ToArray(), result.Comparisons.Select(Function(row) row.Group.Id).ToArray())
                            For j = 0 To order.Length - 1
                                Dim i = order(j)
                                Dim row = result.Comparisons(j)
                                Dim others = order.Where(Function(index) index <> i).ToArray()
                                Dim bestRank = others.Max(Function(index) oriented * trueRank(index))
                                Dim expectedIds = others.Where(Function(index) oriented * trueRank(index) = bestRank).Select(Function(index) labels(index)).ToArray()
                                CollectionAssert.AreEqual(expectedIds, row.BestOtherIds.ToArray())
                                Assert.AreEqual(oriented * trueRank(i) >= bestRank, row.ObservedBest)
                                Assert.IsTrue(row.Retained)
                                Assert.IsTrue(row.Lower <= Math.Min(0, row.Estimate) AndAlso row.Upper >= Math.Max(0, row.Estimate))
                                If i < 2 AndAlso expectedIds(0) <> "C" Then
                                    Assert.AreEqual(If(i = 0, -scale * bMinusA, scale * bMinusA), row.Estimate)
                                Else
                                    Assert.AreEqual(If(i = 2, -1, 1) * scale * 13.0 / 30.0, row.Estimate, 2.0E-15)
                                End If
                            Next
                        Next
                    Next
                Next
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub ObservedBestRetainsExactOrderingEvenWhenContrastRoundsToZero()
        Dim groups = {Dunnett.Summarize("A", "A", {-1.0, 0.0, 1.0}),
                      Dunnett.Summarize("B", "B", {-1.0, Double.Epsilon, 1.0}),
                      Dunnett.Summarize("C", "C", {-2.0, -1.0, 0.0})}
        Dim ordered = HsuMcb.Analyze(groups, BestDirection.HighestMean)
        Assert.IsTrue(ordered.Available, ordered.Diagnostic)
        Assert.AreEqual(0.0, ordered.Comparisons(0).Estimate)
        Assert.AreEqual(0.0, ordered.Comparisons(1).Estimate)
        Assert.IsFalse(ordered.Comparisons(0).ObservedBest)
        Assert.IsTrue(ordered.Comparisons(1).ObservedBest)
        CollectionAssert.AreEqual(New String() {"B"}, ordered.Comparisons(2).BestOtherIds.ToArray())

        Dim summaryOnly = groups.Select(Function(g) New DunnettGroup(g.Id, g.Label, g.Count, g.Mean, g.WithinSse)).ToArray()
        Dim tied = HsuMcb.Analyze(summaryOnly, BestDirection.HighestMean)
        Assert.IsTrue(tied.Available, tied.Diagnostic)
        Assert.IsTrue(tied.Comparisons(0).ObservedBest AndAlso tied.Comparisons(1).ObservedBest)
        CollectionAssert.AreEqual(New String() {"A", "B"}, tied.Comparisons(2).BestOtherIds.ToArray())
    End Sub
End Class
