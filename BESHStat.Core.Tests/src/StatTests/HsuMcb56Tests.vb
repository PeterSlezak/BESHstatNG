Option Strict On
Imports System
Imports System.Linq
Imports System.Globalization
Imports System.Xml.Linq
Imports BESHStatNG.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class HsuMcb56Tests
    Private Shared Function FixturePath(name As String) As String
        Return IO.Path.Combine(AppContext.BaseDirectory,"TestData","HsuMcb56",name)
    End Function
    Private Shared Function Rows(name As String) As String()()
        Return IO.File.ReadAllLines(FixturePath(name)).Skip(1).Select(Function(line) line.Split(ChrW(9))).ToArray()
    End Function
    Private Shared Function Number(value As String) As Double
        Return Double.Parse(value,CultureInfo.InvariantCulture)
    End Function
    Public Shared Function RawFixture(key As String) As DunnettGroup53()
        Dim lines=IO.File.ReadAllLines(FixturePath("raw.csv")).Skip(1).Select(Function(line) line.Split(","c)).Where(Function(c) c(0)=key)
        Return lines.GroupBy(Function(c) c(1)).Select(Function(g) Dunnett53.Summarize(g.Key,If(g.Key="g1","", "duplicate"),g.Select(Function(v) Number(v(2))).ToArray())).ToArray()
    End Function
    <DataTestMethod> <DataRow("balanced",0.05)> <DataRow("balanced",0.01)> <DataRow("tie",0.05)> <DataRow("tie",0.01)>
    <DataRow("unequal",0.05)> <DataRow("unequal",0.01)> <DataRow("imbalance",0.05)> <DataRow("imbalance",0.01)>
    Public Sub IndependentRCalibrationsAndAllProjectedRows(key As String,alpha As Double)
        Dim groups=RawFixture(key),cal=Rows("r-calibrations.tsv").Where(Function(v) v(0)=key AndAlso Number(v(1))=alpha).ToArray()
        For Each direction In {BestDirection.HighestMean,BestDirection.LowestMean}
            Dim result=HsuMcb56.Analyze(groups,direction,alpha)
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
        Dim p=HsuMcb56.Tail(q,counts.Skip(1).ToArray(),counts(0),df)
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
    Public Shared Function Balanced(Optional tie As Boolean=False) As DunnettGroup53()
        Dim raw={New Double(){1,2,3},New Double(){2,3,4},New Double(){6,7,8},If(tie,New Double(){6,7,8},New Double(){6.25,7.25,8.25})}
        Return raw.Select(Function(v,i) Dunnett53.Summarize("g" & i,ChrW(65+i).ToString(),v)).ToArray()
    End Function
    Public Shared Function Unequal() As DunnettGroup53()
        Dim raw={New Double(){11,12,13,14},New Double(){7,8,9,10,11,12},New Double(){8,9,10,11,12},New Double(){13,14,15,16,17,18,19}}
        Return raw.Select(Function(v,i) Dunnett53.Summarize("g" & i,ChrW(65+i).ToString(),v)).ToArray()
    End Function
    Public Shared Sub Capture(key As String,result As HsuMcbResult56)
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
            root.Add(New XElement("row",New XAttribute("id",row.Group.Id),New XAttribute("referenceMean",row.BestOtherMean),New XAttribute("references",String.Join(",",row.BestOtherIds)),New XAttribute("estimate",row.Estimate),New XAttribute("lower",row.Lower),New XAttribute("upper",row.Upper),New XAttribute("retained",row.Retained),New XAttribute("boundary",row.Boundary),New XAttribute("margin",row.CandidateMargin),New XAttribute("lowerDrivers",String.Join(",",row.LowerCandidateIds)),New XAttribute("marginDrivers",String.Join(",",row.MarginCompetitorIds))))
        Next
        Dim document As New XDocument(root) : document.Save(IO.Path.Combine(directory,key & ".xml"))
    End Sub
    <TestMethod>
    Public Sub BalancedCalibrationProjectionAndClosedZeroBounds()
        Dim result=HsuMcb56.Analyze(Balanced(),BestDirection.HighestMean)
        Assert.IsTrue(result.Available,result.Diagnostic)
        Assert.AreEqual(8.0,result.DegreesOfFreedom) : Assert.AreEqual(1.0,result.MeanSquareError)
        Assert.AreEqual(3,result.Calibrations.Where(Function(c) c.Reused).Count())
        Dim width=result.Calibrations(0).Upper*Math.Sqrt(2.0/3)
        For Each row In result.Comparisons
            Assert.AreEqual(Math.Min(0,row.Estimate-width),row.Lower,1.0E-12)
            Assert.AreEqual(Math.Max(0,row.Estimate+width),row.Upper,1.0E-12)
            Assert.IsTrue(row.Lower<=0 AndAlso row.Upper>=0)
        Next
        Capture("balanced-high-.05",result)
    End Sub
    <TestMethod>
    Public Sub SingleComparisonFiniteDfAndExactHalfAlphaBoundary()
        Dim groups={New DunnettGroup53("a","",1,1,0),New DunnettGroup53("b","",2,0,1)}
        Dim result=HsuMcb56.Analyze(groups,BestDirection.HighestMean)
        Assert.IsTrue(result.Available,result.Diagnostic)
        Assert.AreEqual(BESHStatNG.distributions.T_Inv_2T(.1,1),result.Calibrations(0).Upper)
        Dim half=HsuMcb56.Analyze({New DunnettGroup53("a","same",2,0,1),New DunnettGroup53("b","same",2,0,1)},BestDirection.LowestMean,.5)
        Assert.IsTrue(half.Available,half.Diagnostic)
        Assert.IsTrue(half.Comparisons.All(Function(r) r.Retained AndAlso r.Boundary AndAlso r.Lower=0 AndAlso r.Upper=0))
        Capture("single-boundary",half)
    End Sub
    <TestMethod>
    Public Sub InvalidFamiliesCancellationWorkAndDefensiveCollections()
        Dim bad=HsuMcb56.Analyze({New DunnettGroup53("a","A",2,0,0),New DunnettGroup53("b","B",2,1,0)},BestDirection.HighestMean)
        Assert.IsFalse(bad.Available)
        Assert.IsFalse(HsuMcb56.Analyze(Balanced(),CType(0,BestDirection)).Available)
        Assert.IsFalse(HsuMcb56.Analyze(Balanced(),BestDirection.HighestMean,maximumWork:=1).Available)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() HsuMcb56.Analyze(Balanced(),BestDirection.HighestMean,cancellation:=New Threading.CancellationToken(True)))
        Dim raw=Balanced(), result=HsuMcb56.Analyze(raw,BestDirection.HighestMean,.5)
        Assert.IsTrue(result.Available,result.Diagnostic)
        raw(0)=Nothing : Assert.IsNotNull(result.Groups(0))
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(result.CandidateIds,Collections.Generic.IList(Of String)).Add("invented"))
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)> <DataRow(8)> <DataRow(9)>
    Public Sub DeclaredEngineeringDomainAndCumulativeBudget(index As Integer)
        'Frozen before this matrix's first execution; probability-level cases are separate.
        Dim sizes={New Integer(){1,2},New Integer(){2,2},New Integer(){1,1,1,6},Enumerable.Repeat(4,5).ToArray(),Enumerable.Repeat(4,10).ToArray(),Enumerable.Repeat(6,20).ToArray(),New Integer(){500001,500001},New Integer(){1,1,10000},Enumerable.Repeat(2,5).Concat(Enumerable.Repeat(5,5)).Concat(Enumerable.Repeat(20,5)).Concat(Enumerable.Repeat(100,5)).ToArray(),Enumerable.Repeat(20001,5).ToArray()}
        Dim alphas={.000001,.001,.1,.001,.1,.001,.000001,.05,.05,.01},n=sizes(index)
        Dim groups=n.Select(Function(v,i) New DunnettGroup53("domain:" & i,"group " & i,v,CDbl(i)/n.Length,CDbl(v)-1)).ToArray()
        Dim result=HsuMcb56.Analyze(groups,BestDirection.HighestMean,alphas(index))
        Capture("domain-" & index,result)
        Assert.IsTrue(result.Available,result.Diagnostic)
        Assert.IsTrue(result.Work<=256000000 AndAlso result.ElapsedMilliseconds<=300000)
        For Each c In result.Calibrations
            Dim marginal=BESHStatNG.distributions.T_Inv_2T(2*alphas(index),result.DegreesOfFreedom)
            Dim bonf=BESHStatNG.distributions.T_Inv_2T(2*alphas(index)/(n.Length-1),result.DegreesOfFreedom)
            Assert.IsTrue(c.Upper>=marginal AndAlso c.Upper<=bonf+2e-6*Math.Max(1,bonf))
            Assert.IsTrue(c.Upper>=c.Lower)
        Next
    End Sub
    <TestMethod>
    Public Sub ExactBoundaryAdjacentValuesAndRepresentableAffineInvariance()
        Dim d=BESHStatNG.distributions.T_Inv_2T(.1,2)
        Dim atBoundary={New DunnettGroup53("a","same",2,0,1),New DunnettGroup53("b","same",2,d,1)}
        Dim exact=HsuMcb56.Analyze(atBoundary,BestDirection.HighestMean)
        Assert.IsTrue(exact.Available,exact.Diagnostic)
        Assert.IsTrue(exact.Comparisons(0).Retained AndAlso exact.Comparisons(0).Boundary)
        Dim bits=BitConverter.DoubleToInt64Bits(d)
        For Each delta In {-1L,1L}
            Dim g={atBoundary(0),New DunnettGroup53("b","same",2,BitConverter.Int64BitsToDouble(bits+delta),1)}
            Dim r=HsuMcb56.Analyze(g,BestDirection.HighestMean)
            Assert.AreEqual(delta<0,r.Comparisons(0).Retained)
        Next
        Dim baseline={New DunnettGroup53("a","",2,2,1),New DunnettGroup53("b","",2,4,1)}
        Dim high=HsuMcb56.Analyze(baseline,BestDirection.HighestMean)
        Dim shifted=HsuMcb56.Analyze(baseline.Reverse().Select(Function(g) New DunnettGroup53(g.Id,g.Label,g.Count,1024-2*g.Mean,4*g.WithinSse)),BestDirection.LowestMean)
        For Each row In high.Comparisons
            Dim reflected=shifted.Comparisons.Single(Function(v) v.Group.Id=row.Group.Id)
            Assert.AreEqual(-2*row.Estimate,reflected.Estimate)
            Assert.AreEqual(-2*row.Upper,reflected.Lower,1e-12)
            Assert.AreEqual(-2*row.Lower,reflected.Upper,1e-12)
            Assert.AreEqual(row.Retained,reflected.Retained)
        Next
        For Each bad In {Double.NaN,Double.PositiveInfinity,-1.0}
            Assert.IsFalse(HsuMcb56.Analyze({New DunnettGroup53("a","A",2,0,bad),baseline(1)},BestDirection.HighestMean).Available)
        Next
        Assert.IsFalse(HsuMcb56.Analyze({New DunnettGroup53("a","A",1,0,1),baseline(1)},BestDirection.HighestMean).Available)
        Assert.IsFalse(HsuMcb56.Analyze({baseline(0),baseline(0)},BestDirection.HighestMean).Available)
        Assert.IsFalse(HsuMcb56.Analyze(baseline,BestDirection.HighestMean,admittedAnovaMse:=2).Available)
    End Sub
End Class
