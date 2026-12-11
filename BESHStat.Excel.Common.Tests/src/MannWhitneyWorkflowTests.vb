Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports System.Globalization
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MannWhitneyWorkflowTests
    Public Property TestContext As TestContext
    Private Shared Function Parse(text As String) As Double
        Return If(text = "NA", Double.NaN, Double.Parse(text, CultureInfo.InvariantCulture))
    End Function
    Private Shared Function Vector(text As String) As Double()
        Return text.Split(";"c).Select(Function(s) Parse(s)).ToArray()
    End Function
    Private Shared Sub Close(expected As Double, actual As Double, field As String, Optional tolerance As Double = 0.00000000002)
        If Double.IsNaN(expected) Then : Assert.IsTrue(Double.IsNaN(actual), field) : Return : End If
        Assert.AreEqual(expected, actual, Math.Max(tolerance, Math.Abs(expected) * 0.000000000002), field)
    End Sub
    <DataTestMethod>
    <DataRow("worked", 0.05R)>
    <DataRow("worked", 0.1R)>
    <DataRow("reversed", 0.05R)>
    <DataRow("reversed", 0.1R)>
    <DataRow("untied", 0.05R)>
    <DataRow("untied", 0.1R)>
    <DataRow("singleton-tie", 0.05R)>
    <DataRow("singleton-tie", 0.1R)>
    <DataRow("singleton-separated", 0.05R)>
    <DataRow("singleton-separated", 0.1R)>
    <DataRow("equal", 0.05R)>
    <DataRow("equal", 0.1R)>
    <DataRow("central", 0.05R)>
    <DataRow("central", 0.1R)>
    <DataRow("half-ties", 0.05R)>
    <DataRow("half-ties", 0.1R)>
    <DataRow("offset", 0.05R)>
    <DataRow("offset", 0.1R)>
    <DataRow("valid-shift", 0.05R)>
    <DataRow("valid-shift", 0.1R)>
    <DataRow("six-shift", 0.05R)>
    <DataRow("six-shift", 0.1R)>
    <DataRow("boundary20", 0.05R)>
    <DataRow("boundary20", 0.1R)>
    <DataRow("boundary21", 0.05R)>
    <DataRow("boundary21", 0.1R)>
    <DataRow("exact50", 0.05R)>
    <DataRow("exact50", 0.1R)>
    <DataRow("approx51", 0.05R)>
    <DataRow("approx51", 0.1R)>
    <DataRow("tiny", 0.05R)>
    <DataRow("tiny", 0.1R)>
    <DataRow("shape195", 0.05R)>
    <DataRow("shape195", 0.1R)>
    Public Sub IndependentMidranksInclusiveTailsFixedContinuityAndShiftReference(name As String, alpha As Double)
        Dim rows = File.ReadAllLines(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "MannWhitneyReferences", "reference.tsv"))
        Dim h = rows(0).Split(ControlChars.Tab), fields = rows.Skip(1).Select(Function(line) line.Split(ControlChars.Tab)).Single(Function(row) row(0)=name AndAlso Parse(row(1))=alpha)
        Dim getValue As Func(Of String, Double) = Function(k) Parse(fields(Array.IndexOf(h,k)))
        Dim a=Vector(fields(2)), b=Vector(fields(3)), originalA=DirectCast(a.Clone(),Double()), originalB=DirectCast(b.Clone(),Double())
        Dim result=MannWhitneyApplicationService.Run(New GroupedNumericData({"同","同"},{a,b}),New MannWhitneyOptions(True,False,False,alpha))
        Dim r=result.Ranks
        CollectionAssert.AreEqual(originalA,a) : CollectionAssert.AreEqual(originalB,b)
        CollectionAssert.AreEqual(Vector(fields(4)),r.FirstRanks) : CollectionAssert.AreEqual(Vector(fields(5)),r.SecondRanks)
        Close(getValue("rankSum1"),r.RankSum1,"R1",0) : Close(getValue("rankSum2"),r.RankSum2,"R2",0)
        Close(getValue("u1"),r.U1,"U1",0) : Close(getValue("u2"),r.U2,"U2",0)
        Close(CDbl(a.Length)*b.Length,r.U1+r.U2,"U identity",0)
        Close(getValue("meanRank1"),r.MeanRank1,"mean rank1") : Close(getValue("meanRank2"),r.MeanRank2,"mean rank2")
        Close(getValue("normalVariance"),r.NormalVariance,"normal variance")
        If fields(Array.IndexOf(h,"normalP"))="NA" Then
            Assert.IsFalse(r.NormalAvailable) : Assert.AreEqual(0R,r.NormalPValue)
            Assert.IsTrue(result.Warnings.Any(Function(w) w.Code="mann-whitney.normal-unavailable"))
            Assert.IsFalse(result.Tables(0).Artifact.Model.PvalueCells.Any(Function(c) c.BodyRow=6))
        Else
            Assert.IsTrue(r.NormalAvailable) : Close(getValue("normalP"),r.NormalPValue,"normal p",If(getValue("normalP")<0.0000000001,Math.Abs(getValue("normalP"))*0.00000002,0.000000000002))
        End If
        Assert.AreEqual(getValue("exactAvailable")=1,r.ExactAvailable)
        If r.ExactAvailable Then
            Assert.AreEqual(CLng(getValue("allocations")),r.ExactAllocationCount)
            Close(getValue("exactLower"),r.ExactLowerPValue,"inclusive lower",0.000000000000002)
            Close(getValue("exactUpper"),r.ExactUpperPValue,"inclusive upper",0.000000000000002)
            Close(getValue("exactTwo"),r.ExactTwoSidedPValue,"twice-min",0.000000000000002)
        Else
            Assert.IsTrue(Double.IsNaN(r.ExactLowerPValue)) : Assert.AreEqual(0L,r.ExactAllocationCount)
        End If
        Close(getValue("shiftEstimate"),result.Shift.Estimate,"HL point")
        Assert.AreEqual(getValue("shiftCIAvailable")=1,result.Shift.IntervalAvailable,name & " shift availability")
        If result.Shift.IntervalAvailable Then
            Close(getValue("shiftLower"),result.Shift.LowerLimit,"HL lower") : Close(getValue("shiftUpper"),result.Shift.UpperLimit,"HL upper")
            Assert.AreEqual(2,result.Tables.Count)
        Else
            Assert.AreEqual(1,result.Tables.Count) : Assert.IsTrue(result.Warnings.Any(Function(w) w.Code="mann-whitney.shift-unavailable"))
        End If
        Dim copied=r.FirstRanks : copied(0)=999 : Assert.AreNotEqual(999R,r.FirstRanks(0))
    End Sub

    <DataTestMethod><DataRow(False,False,False)><DataRow(True,False,False)><DataRow(False,True,False)><DataRow(False,False,True)>
    <DataRow(True,True,False)><DataRow(True,False,True)><DataRow(False,True,True)><DataRow(True,True,True)>
    Public Sub IndependentSupplementsKeepOneInferenceAndOriginalHistogram(shift As Boolean, descriptive As Boolean, box As Boolean)
        Dim groups={New Double(){1,2,2,5,7},New Double(){2,4,6,8,10}},options As New MannWhitneyOptions(shift,descriptive,box)
        Dim result=SharedAnalysisApplicationService.Run(AnalysisIds.MannWhitney,New GroupedNumericData({"01","01"},groups),options)
        Dim detail=DirectCast(result.Detail,MannWhitneyApplicationResult),document=OutputDocument.FromPreparedAnalysis(result.Document)
        Assert.AreEqual(1+If(shift,1,0)+If(descriptive,1,0)+If(box,1,0),detail.Tables.Count)
        Assert.AreEqual(box,detail.BoxPlot IsNot Nothing) : Assert.AreEqual(descriptive,detail.SupplementaryReport IsNot Nothing)
        Assert.IsNotNull(detail.Histogram) : Assert.IsNotNull(detail.HistogramPayload)
        Dim decoded=PortableOutputCodec.ReadCategoricalHistogram(detail.HistogramPayload)
        Assert.AreEqual(2,decoded.Series.Length) : Assert.AreNotEqual(decoded.Series(0).Name,decoded.Series(1).Name)
        For g=0 To 1 : CollectionAssert.AreEqual(detail.Histogram.Series(g).Counts,decoded.Series(g).Counts) : Next
        Dim wire=PortableOutputCodec.WriteDocument(document),roundtrip=PortableOutputCodec.ReadDocument(wire)
        Assert.AreEqual(document.Artifacts.Count,roundtrip.Artifacts.Count)
        Dim folder=Path.Combine(TestContext.TestRunDirectory,"mann-whitney-" & shift & "-" & descriptive & "-" & box)
        Directory.CreateDirectory(folder)
        For Each item In New String(){"document.json","histogram.json"}
            Dim text=If(item="document.json",wire,detail.HistogramPayload)
            Dim file=Path.Combine(folder,item) : System.IO.File.WriteAllText(file,text) : TestContext.AddResultFile(file)
        Next
        Dim semantic=OutputSemanticPlanner.Create(document,Nothing,options.Alpha,"")
        Dim layout=OutputLayoutPlanner.Create(document,New SpreadsheetOutputTarget With {.Destination=SpreadsheetOutputDestination.CurrentWorksheet,.StartRow=3,.StartColumn=8},semanticPlan:=semantic)
        Dim plan=OfficeOutputPlanAdapter.PrepareWithPortableErrors(document,semantic,layout)
        For i=0 To result.Tables.Count-1
            Dim model=result.Tables(i)
            For r=0 To model.RowCount-1
                For c=0 To model.ColumnCount-1
                    Dim rr=r,cc=c,raw=model.Values(r,c)
                    If TypeOf raw Is Double AndAlso Not Double.IsNaN(CDbl(raw)) AndAlso Not Double.IsInfinity(CDbl(raw)) Then
                        Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(raw)),BitConverter.DoubleToInt64Bits(plan.Tables(i).Cells.Single(Function(cell) cell.Row=rr AndAlso cell.Column=cc).Value.NumberValue.Value))
                    End If
                Next
            Next
        Next
#If NETCOREAPP Then
        Dim settings As New System.Text.Json.JsonSerializerOptions With {.PropertyNamingPolicy=System.Text.Json.JsonNamingPolicy.CamelCase}
        For Each pair In New Collections.Generic.Dictionary(Of String,String) From {{"metrics.json",System.Text.Json.JsonSerializer.Serialize(result.Document.ToContractSnapshot(),settings)},{"plan.json",System.Text.Json.JsonSerializer.Serialize(plan,settings)}}
            Dim file=Path.Combine(folder,pair.Key) : System.IO.File.WriteAllText(file,pair.Value) : TestContext.AddResultFile(file)
        Next
#End If
    End Sub
    <TestMethod>
    Public Sub DefaultsInvalidOptionsSingletonsAndCancellationRemainExplicit()
        Dim options As New MannWhitneyOptions()
        Assert.IsTrue(options.IncludeShift AndAlso options.IncludeDescriptive AndAlso options.IncludeBoxPlot) : Assert.AreEqual(.05R,options.Alpha)
        For Each bad In {Double.NaN,Double.PositiveInfinity,0R,1R,-.1R}
            Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() New MannWhitneyOptions(alpha:=bad))
        Next
        Assert.ThrowsException(Of ArgumentException)(Function() New MannWhitneyOptions(header:=CType(99,SpreadsheetHeaderMode)))
        Assert.ThrowsException(Of ArgumentException)(Sub() MannWhitneyApplicationService.Run(New GroupedNumericData({"a","b"},{New Double(){},New Double(){1}}),New MannWhitneyOptions(False,False,False)))
        Assert.ThrowsException(Of ArgumentException)(Sub() MannWhitneyApplicationService.Run(New GroupedNumericData({"a","b"},{New Double(){Double.NaN},New Double(){1}}),New MannWhitneyOptions(False,False,False)))
        Dim singleton=MannWhitneyApplicationService.Run(New GroupedNumericData({"a","b"},{New Double(){1},New Double(){2}}),New MannWhitneyOptions(False,False,False))
        Assert.AreEqual(0R,singleton.Ranks.U1) : Assert.AreEqual(1R,singleton.Ranks.ExactTwoSidedPValue)
        Assert.IsNull(singleton.Shift)
        Dim source As New CancellationTokenSource() : source.Cancel()
        Assert.ThrowsException(Of OperationCanceledException)(Sub() MannWhitneyApplicationService.Run(New GroupedNumericData({"a","b"},{New Double(){1},New Double(){2}}),cancellation:=source.Token))
    End Sub

    <TestMethod>
    Public Sub WorkedRawHistogramAndProbabilityRolesKeepTheExistingOwners()
        Dim detail=MannWhitneyApplicationService.Run(New GroupedNumericData({"01","01"},{New Double(){1,2,2,5},New Double(){2,4,6}}),New MannWhitneyOptions(False,False,False))
        Dim raw=MannWhitneyApplicationService.HistogramInput(detail.Input.Groups,detail.Input.Names)
        Dim original=CategoricalHistogramCore.Compute(raw.Item1,raw.Item2,New CategoricalHistogramOptions With {.PlotType=CategoricalHistogramPlotType.Comparative,.ComparativeOrientation=CategoricalHistogramComparativeOrientation.Vertical,.BinningRule=CategoricalHistogramBinningRule.FreedmanDiaconis})
        CollectionAssert.AreEqual(original.Edges,detail.Histogram.Edges)
        CollectionAssert.AreEqual(New Double(){3,1},detail.Histogram.Series(0).Counts)
        CollectionAssert.AreEqual(New Double(){2,1},detail.Histogram.Series(1).Counts)
        Dim model=detail.Tables(0).Artifact.Model
        CollectionAssert.AreEqual(New Integer(){6,7,8,9},model.PvalueCells.Select(Function(c) c.BodyRow).ToArray())
        For Each cell In model.PvalueCells : Assert.AreEqual(2,cell.BodyColumn) : Next
        Assert.IsNull(detail.Shift) : Assert.IsNull(detail.SupplementaryReport) : Assert.IsNull(detail.BoxPlot)
        Assert.AreEqual(0,detail.Input.Sources.Count)
    End Sub
    <TestMethod>
    Public Sub BoxOnlyMixedSignedZerosKeepOriginalBitPermutationAndPhysicalGap()
        Dim minus=BitConverter.Int64BitsToDouble(Long.MinValue),a=Enumerable.Range(0,40).Select(Function(i) If(i Mod 2=0,minus,0R)).ToArray()
        Dim first As New SpreadsheetRangeData With {.WorkbookId="book",.WorksheetId="sheet",.StartRow=5,.StartColumn=2,.RowCount=42,.ColumnCount=1,.Address="B5:B46"}
        first.Rows.Add(New Collections.Generic.List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("zero")})
        For i=0 To 39
            If i=20 Then first.Rows.Add(New Collections.Generic.List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.BlankCell()})
            first.Rows.Add(New Collections.Generic.List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(a(i))})
        Next
        Dim second As New SpreadsheetRangeData With {.WorkbookId="book",.WorksheetId="sheet",.StartRow=5,.StartColumn=7,.RowCount=42,.ColumnCount=1,.Address="G5:G46",.Rows=first.Rows.Select(Function(row) New Collections.Generic.List(Of SpreadsheetCellValue)(row)).ToList()}
        Dim detail=MannWhitneyApplicationService.Run(first,second,New MannWhitneyOptions(False,False,True))
        Assert.IsNull(detail.SupplementaryReport) : Assert.AreEqual(2,detail.Tables.Count) : Assert.IsNull(detail.Histogram)
        For Each group In detail.BoxPlot.Groups
            Dim aggregate=group.Aggregate
            CollectionAssert.AreEqual(a.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray(),aggregate.RawValues.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray())
            For i=0 To 39 : Assert.AreEqual(BitConverter.DoubleToInt64Bits(aggregate.RawValues(aggregate.SortedToInput(i))),BitConverter.DoubleToInt64Bits(aggregate.SortedValues(i))) : Next
        Next
        Assert.IsFalse(detail.Input.Sources.Any(Function(s) s.WorksheetRow=26))
        Assert.AreEqual(27,detail.Input.Sources.Single(Function(s) s.GroupIndex=0 AndAlso s.ObservationIndex=20).WorksheetRow)
        Dim replay=PortableOutputCodec.ReadBox(PortableOutputCodec.WriteBox(detail.BoxPlot))
        CollectionAssert.AreEqual(detail.BoxPlot.Groups(0).Aggregate.SortedToInput,replay.Groups(0).Aggregate.SortedToInput)
        Assert.IsFalse(detail.Ranks.NormalAvailable) : Assert.IsFalse(detail.Ranks.ExactAvailable)
    End Sub
End Class
