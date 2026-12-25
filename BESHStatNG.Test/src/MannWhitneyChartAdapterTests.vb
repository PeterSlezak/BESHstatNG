Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MannWhitneyChartAdapterTests

    Friend Class BoundedReader
        Inherits DunnettInputFollowupTests.GridReader
        Implements IColumnBounds
        Public OnBounds As System.Action
        Public Function BoundColumn(address As String) As String Implements IColumnBounds.BoundColumn
            OnBounds?.Invoke()
            Return MannWhitneyRangeReader.ResolveBound(address,Function(qualified)
                Dim col=WindowsInputRanges.Columns(qualified)(0).StartColumn
                Finds.Add(qualified)
                Return Cells.Keys.Where(Function(k) k.StartsWith(col & ":",StringComparison.Ordinal)).Select(Function(k) Integer.Parse(k.Split(":"c)(1))).DefaultIfEmpty(1).Max()
            End Function)
        End Function
    End Class
    Public Class Legend
        Public Property Position As Integer
    End Class
    Private Class ProgressAction
        Implements IProgressReporter
        Friend Work As System.Action
        Public Sub Report(percent As Integer,Optional message As String=Nothing) Implements IProgressReporter.Report
            Work()
        End Sub
    End Class
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualTwoGroupAcquisitionWholeBoundedAndAutomaticDesignerPolicy(wide As Boolean)
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            Assert.IsNull(GetType(UibyID).GetField("ckMannWhitneyRankHistogram",Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Public))
            Dim reader As New BoundedReader
            reader.Put(1,1,If(wide,"A","Group")) : reader.Put(1,2,If(wide,"B","Value"))
            Dim first As Double()={1,2,2,5},second As Double()={2,4,6}
            For i=0 To 3
                reader.Put(i+2,1,If(wide,DirectCast(first(i),Object),"A"))
                If Not wide Then reader.Put(i+2,2,first(i))
            Next
            If wide Then
                reader.Put(2,2,2.0) : reader.Put(4,2,4.0) : reader.Put(5,2,6.0)
            Else
                For Each row In {6,7,8,9} : reader.Put(row,1,"B") : Next
                reader.Put(6,2,2.0) : reader.Put(8,2,4.0) : reader.Put(9,2,6.0)
            End If
            form.GroupedRangeReader=reader
            form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
            Dim runs As New List(Of TwoGroupsData)
            For Each bounded In {True,False}
                form.RefEdit1.txtAddress.Text="'Sheet7'!" & If(bounded,"A1:A9","$A:$A")
                form.RefEdit2.txtAddress.Text="'Sheet7'!" & If(bounded,"B1:B9","$B:$B")
                Dim message="" : runs.Add(form.AcquireMannWhitneyInput(message))
                Assert.AreEqual("",message)
                CollectionAssert.AreEqual(first,runs.Last().X1) : CollectionAssert.AreEqual(second,runs.Last().X2)
            Next
            CollectionAssert.AreEqual(runs(0).X1,runs(1).X1) : CollectionAssert.AreEqual(runs(0).X2,runs(1).X2)
            Assert.IsTrue(reader.MaxReadRows<=9)
        End Using
        Using other As New UibyID(HelpTopic.OneWayANOVA)
            Assert.ThrowsException(Of InvalidOperationException)(Sub() other.PrepareMannWhitneyGui(Nothing))
        End Using
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)>
    Public Sub ActualProducerKeepsEveryLegacyTableCellTypeFormatAndFlagCombination(mask As Integer)
        For Each n In {6,26}
            For Each alpha In {.05,.01}
                Dim raw={Enumerable.Range(1,n).Select(Function(i) CDbl(i)).ToArray(),Enumerable.Range(2,n-1).Select(Function(i) CDbl(i)).ToArray()},names={"first","second"},shift=(mask And 1)<>0,desc=(mask And 2)<>0,box=(mask And 4)<>0
                Dim baseline As New Global.BESHStatNG.Core.nonparametric.MannWhitney(raw.Select(Function(g) DirectCast(g.Clone(),Double())).ToArray(),names(0),names(1))
                baseline.Compute() : If shift Then baseline.ComputeShift(alpha)
                Dim expected=baseline.wrapResults()
                Dim legacy As New MultiGroupsUnpairedData With {.X=raw.Select(Function(g) DirectCast(g.Clone(),Double())).ToArray(),.varNames=names}
                If desc Then expected.Add(WindowsAssumptionReportAdapter.Descriptive(legacy))
                If box Then
                    Dim summary=DirectCast(Activator.CreateInstance(GetType(graphics.BoxPlot),New Object(){legacy.X,names,Nothing,""}),graphics.BoxPlot)
                    summary.Calculate() : summary.CalcForPlotting() : expected.Add(summary.wrapResults())
                End If
                For Each plot In {False,True}
                    Dim actual=WindowsMannWhitneyChart.Prepare(New MultiGroupsUnpairedData With {.X=raw.Select(Function(g) DirectCast(g.Clone(),Double())).ToArray(),.varNames=names},shift,desc,box,plot,alpha)
                    Assert.AreEqual(expected.Count,actual.Tables.Count)
                    For t=0 To expected.Count-1 : AssumptionReportAdapterTests.Same(expected(t),actual.Tables(t)) : Next
                    Assert.AreEqual(plot,actual.Histogram IsNot Nothing)
                    Assert.AreEqual("",actual.HistogramDiagnostic)
                    Assert.AreEqual(box,actual.Box IsNot Nothing)
                Next
            Next
        Next
    End Sub
    <DataTestMethod> <DataRow("success")> <DataRow("decline")> <DataRow("write-fault")> <DataRow("chart-fault")> <DataRow("cancel")>
    Public Sub ShippingOptionalOutputBoundaryGatesWriterBoxPlacementAndChart(mode As String)
        Dim events As New List(Of String),wrote=False
        Try
            OptionalChartOutput.Execute(Function() mode<>"decline",Sub()
                events.Add("write")
                If mode="write-fault" Then Throw New InvalidOperationException("write fault")
                wrote=True
            End Sub,Function()
                events.Add("box") : Return 1600.0
            End Function,Sub(top)
                events.Add("chart") : Assert.IsTrue(wrote) : Assert.AreEqual(1624.0,top)
                If mode="chart-fault" Then Throw New InvalidOperationException("chart fault")
            End Sub,Function()
                Assert.IsTrue(wrote) : Return 987.0
            End Function,Function() mode="cancel")
        Catch ex As InvalidOperationException
            Assert.IsTrue(mode="write-fault" OrElse mode="chart-fault")
        Catch ex As OperationCanceledException
            Assert.AreEqual("cancel",mode)
        End Try
        CollectionAssert.AreEqual(If(mode="success" OrElse mode="chart-fault",New String(){"write","box","chart"},If(mode="write-fault",New String(){"write"},New String(){})),events.ToArray())
        If mode="chart-fault" Then Assert.IsTrue(wrote)
        'IL verifies that the real Run methods call the exact tested policy/producer.
        For Each methodName In {"RunMannWhitney","RunHomogeneityVar"}
            Dim method=GetType(UibyID).GetMethod(methodName,Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic),bytes=method.GetMethodBody().GetILAsByteArray(),found=False
            For i=0 To bytes.Length-5
                If bytes(i)<>&H28 Then Continue For
                Try
                    If method.Module.ResolveMethod(BitConverter.ToInt32(bytes,i+1)).Name=If(methodName="RunMannWhitney","PublishPreparedReport","PublishWorksheetTables") Then found=True
                Catch ex As ArgumentException
                End Try
            Next
            Assert.IsTrue(found,methodName)
        Next
    End Sub
    <DataTestMethod>
    <DataRow(False)> <DataRow(True)>
    Public Sub NativeSampleTransportRetainsMoreThanFiveThousandObservationsPerGroup(wholeColumns As Boolean)
        Dim original = If(wholeColumns, {"'Data'!B:B", "'Data'!C:C"}, {"'Data'!B1:B5002", "'Data'!C1:C5002"})
        Dim selected = WindowsInputRanges.BoundColumns(original, Function(address) 5002)
        Dim refs = selected.Select(Function(address) SpreadsheetRangeReference.FromAddress(address, "Data", "Book")).ToArray()
        Dim unrestricted = New WorksheetColumnReadPlan(refs, Long.MaxValue, independent:=True)
        Dim limited = New WorksheetColumnReadPlan(refs, 10001, independent:=True)
        CollectionAssert.AreEqual({5002, 5002}, unrestricted.RoleRows.ToArray())
        CollectionAssert.AreEqual({5001, 5000}, limited.RoleRows.ToArray())
        Assert.IsNull(ExcelDnaDataImporter.DescribeIndependentInput(unrestricted, Long.MaxValue, original))
        Dim warning = ExcelDnaDataImporter.DescribeIndependentInput(limited, 10001, original)
        StringAssert.Contains(warning, "10001 of 10004")
        StringAssert.Contains(warning, "5001, 5000")
        For Each plan In {unrestricted, limited}
            Dim imported As New List(Of DataObj)
            For index = 0 To refs.Length - 1
                Dim role = index
                Dim span = plan.Transfers.Single(Function(part) part.Column = refs(role).StartColumn)
                Dim address = SpreadsheetRangeAddress.ColumnLetters(span.Column) & "1:" &
                    SpreadsheetRangeAddress.ColumnLetters(span.Column) & span.Rows
                Dim payload(span.Rows - 1, 0) As Object
                payload(0, 0) = If(role = 0, "Control", "Treatment")
                For row = 1 To span.Rows - 1
                    payload(row, 0) = CDbl(row + role * 10000)
                Next
                Dim selection As New SpreadsheetRangeSelection
                selection.Ranges.Add(SpreadsheetRangeReference.FromAddress(address, "Data", "Book"))
                Dim table = ExcelDnaDataImporter.ImportPhysicalSelection(original(role), {address},
                    Function(addresses) ExcelDnaSharedApplicationAdapter.SnapshotSelection(selection,
                        Function(reference) ExcelDnaSharedApplicationAdapter.SnapshotValues(reference, payload, Nothing,
                            Nothing, SpreadsheetDateSystem.Excel1900), InputSizeLimits.NativeWorksheet))
                Dim sample As New DataObj
                sample.LoadCoreDataTable(table, cloneTable:=False)
                imported.Add(sample)
            Next
            Dim message As String = ""
            Dim groups = WindowsUnivariateInputAdapter.SelectColumns(imported, message)
            Assert.IsNotNull(groups, message)
            CollectionAssert.AreEqual({"Control", "Treatment"}, groups.varNames)
            For index = 0 To 1
                Dim offset = index * 10000
                CollectionAssert.AreEqual(Enumerable.Range(1, plan.RoleRows(index) - 1).
                    Select(Function(row) CDbl(row + offset)).ToArray(), groups.X(index))
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub SeparateNativeColumnsKeepTheirSheetContextAndSparseValuesPastThePortableQuota()
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            Dim reader As New BoundedReader
            reader.Put(1,1,"A") : reader.Put(1,2,"B")
            reader.Put(2,1,1.0) : reader.Put(3,1,2.0) : reader.Put(4000,1,17.0)
            reader.Put(2,2,3.0) : reader.Put(3,2,4.0)
            form.GroupedRangeReader=reader : form.optByColumn.Checked=True
            form.RefEdit1.txtAddress.Text="'Sheet7'!A:A" : form.RefEdit2.txtAddress.Text="'Other sheet'!B:B"
            Dim message="",data=form.AcquireMannWhitneyInput(message)
            Assert.AreEqual("",message) : CollectionAssert.AreEqual(New Double(){1,2,17},data.X1)
            CollectionAssert.AreEqual(New Double(){3,4},data.X2)
            Assert.IsTrue(reader.Reads.Any(Function(a) a.Contains("Other sheet")))
            Assert.AreEqual(4000,reader.MaxReadRows)
            reader.Reads.Clear()
            form.RefEdit1.txtAddress.Text="'Sheet7'!A1:A6000" : form.RefEdit2.txtAddress.Text="'Other sheet'!B1:B6000"
            Dim bounded = form.AcquireMannWhitneyInput(message)
            Assert.AreEqual("", message)
            CollectionAssert.AreEqual(data.X1, bounded.X1)
            CollectionAssert.AreEqual(data.X2, bounded.X2)
            Assert.AreEqual(2, reader.Reads.Count)
            Assert.IsTrue(reader.Reads.Any(Function(selection) selection.Contains("Other sheet")))
            Assert.AreEqual(6000, reader.MaxReadRows)
        End Using
    End Sub
    <TestMethod>
    Public Sub RealOptionalInputGuardRejectsChangedDataOrUiAndFreezesBeforeOwnedOutput()
        Dim context As New DocumentLifecycleSnapshot("book","sheet","Sheet7"),current=True,doc As New WindowsDocumentLifecycle
        Dim lease=doc.Watch(Function() context)
        Using guard As New OptionalChartInputGuard(doc,Function() current,{lease})
            guard.EnsureCurrent() : guard.NoticeDataChange("unrelated","sheet") : guard.EnsureCurrent()
            guard.NoticeDataChange("book","sheet")
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
        End Using
        doc=New WindowsDocumentLifecycle : lease=doc.Watch(Function() context)
        Using guard As New OptionalChartInputGuard(doc,Function() current,{lease})
            guard.FreezeInput() : guard.EnsureCurrent()
            current=False
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
        End Using
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            form.OptionalChartLifecycle=Function() New WindowsDocumentLifecycle
            form.RefEdit1.txtAddress.Text="'Sheet7'!A:A" : form.RefEdit2.txtAddress.Text="'Sheet7'!B:B"
            Using guard=form.CaptureOptionalChartInput(True)
                guard.EnsureCurrent()
                form.RefEdit1.txtAddress.Text="'Sheet7'!C:C"
                Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
            End Using
        End Using
    End Sub
    <TestMethod>
    Public Sub CorrectionProductionGuardStartsBeforeAcquisitionRejectsReentryAndRetainsDestination()
        Dim source=New DocumentLifecycleSnapshot("source","data","Sheet7"),target=New DocumentLifecycleSnapshot("target","out","Output")
        Dim sourceDoc As New WindowsDocumentLifecycle,targetDoc As New WindowsDocumentLifecycle
        Dim sourceLease=sourceDoc.Watch(Function() source)
        targetDoc.Watch(Function() target)
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            form.OptionalChartLifecycle=Function() sourceDoc : form.OptionalChartDestination=Function() targetDoc
            form.optByColumn.Checked=True
            form.RefEdit1.txtAddress.Text="'Sheet7'!A:A" : form.RefEdit2.txtAddress.Text="'Sheet7'!B:B"
            Dim reader As New BoundedReader
            reader.Put(1,1,"Starch") : reader.Put(1,2,"Cereals")
            For r=2 To 7 : reader.Put(r,1,CDbl(r)) : reader.Put(r,2,CDbl(r+2)) : Next
            form.GroupedRangeReader=reader
            Using guard=form.BeginOptionalChartRun()
                Assert.ThrowsException(Of InvalidOperationException)(Sub() form.BeginOptionalChartRun())
                reader.OnBounds=Sub() sourceLease.Invalidate(DocumentInvalidationReason.DocumentChanged)
                Dim errorText=""
                Assert.ThrowsException(Of DocumentLifecycleException)(Sub() form.AcquireGuardedMannWhitney(errorText))
            End Using
        End Using
        sourceDoc=New WindowsDocumentLifecycle : targetDoc=New WindowsDocumentLifecycle
        sourceDoc.Watch(Function() source) : targetDoc.Watch(Function() target)
        Using guard As New OptionalChartInputGuard(sourceDoc,Function() True,Nothing,targetDoc)
            guard.FreezeInput() : guard.EnsureCurrent()
            target=New DocumentLifecycleSnapshot("target","replacement","Output")
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
        End Using
        target=New DocumentLifecycleSnapshot("target","out","Output")
        sourceDoc=New WindowsDocumentLifecycle : targetDoc=New WindowsDocumentLifecycle
        targetDoc.Watch(Function() target)
        Using guard As New OptionalChartInputGuard(sourceDoc,Function() True,Nothing,targetDoc)
            guard.FreezeInput()
            Dim wrote=False
            Using form As New UibyID(HelpTopic.MannWhitneyTest)
                Assert.ThrowsException(Of DocumentLifecycleException)(Sub() form.ExecuteOptionalChart(guard,Function()
                    target=New DocumentLifecycleSnapshot("target","out","Output",available:=False) : Return True
                End Function,Sub() wrote=True,Nothing,Nothing,Function() 1000.0,Nothing))
            End Using
            Assert.IsFalse(wrote)
            guard.Dispose()
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
        End Using
    End Sub
    <TestMethod>
    Public Sub CorrectionProgressRetirementAndChartOnlyFailureAreDistinctFromWriteFailure()
        Dim current=True,doc As New WindowsDocumentLifecycle
        Using guard As New OptionalChartInputGuard(doc,Function() current)
            Dim progress=New GuardedChartProgress(guard,New ProgressAction With {.Work=Sub() current=False})
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() progress.Report(50))
        End Using
        Dim wrote=False,noticed=False
        OptionalChartOutput.Execute(Function() True,Sub() wrote=True,Nothing,Sub(top) Throw New InvalidOperationException("draw"),Function() 987.0,Nothing,Sub(ex) noticed=True)
        Assert.IsTrue(wrote AndAlso noticed)
        'No new chart => no report-bottom read. Existing optional box remains.
        Dim boxes=0
        OptionalChartOutput.Execute(Function() True,Sub() wrote=True,Function()
            boxes+=1 : Return 1600.0
        End Function,Nothing,Function()
            Throw New InvalidOperationException("must not read extent")
            Return 0.0
        End Function)
        Assert.AreEqual(1,boxes)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() OptionalChartOutput.Execute(Function() True,Sub() wrote=True,Nothing,Sub(top) Throw New OperationCanceledException(),Function() 987.0,Nothing,Sub(ex) Assert.Fail("Cancellation must propagate")))
    End Sub
    Private Shared Function OrdinaryOptions() As CategoricalHistogramOptions
        Return New CategoricalHistogramOptions With {.PlotType=CategoricalHistogramPlotType.Comparative,.ComparativeOrientation=CategoricalHistogramComparativeOrientation.Vertical,.BinningRule=CategoricalHistogramBinningRule.FreedmanDiaconis}
    End Function
    Private Shared Sub SameHistogram(expected As CategoricalHistogramResult,actual As CategoricalHistogramResult)
        Assert.IsNotNull(actual)
        CollectionAssert.AreEqual(expected.BinMidpoints,actual.BinMidpoints)
        Assert.AreEqual(expected.BinWidth,actual.BinWidth) : Assert.AreEqual(expected.BinMinimum,actual.BinMinimum) : Assert.AreEqual(expected.BinMaximum,actual.BinMaximum)
        Assert.AreEqual(expected.SourceObservationCount,actual.SourceObservationCount)
        Assert.AreEqual(expected.UsableObservationCount,actual.UsableObservationCount) : Assert.AreEqual(expected.ExcludedObservationCount,actual.ExcludedObservationCount)
        Assert.AreEqual(expected.Options.PlotType,actual.Options.PlotType) : Assert.AreEqual(expected.Options.BinningRule,actual.Options.BinningRule) : Assert.AreEqual(expected.Options.ComparativeOrientation,actual.Options.ComparativeOrientation)
        Assert.AreEqual(2,actual.Series.Length)
        Dim plot=GetType(CategoricalHistogramExcel).GetMethod("ResolvePlottedValues",Reflection.BindingFlags.Static Or Reflection.BindingFlags.NonPublic)
        For i=0 To 1
            Dim a=expected.Series(i),b=actual.Series(i)
            Assert.AreEqual(a.Name,b.Name) : Assert.AreEqual(a.SampleSize,b.SampleSize)
            CollectionAssert.AreEqual(a.Counts,b.Counts) : CollectionAssert.AreEqual(a.PerGroupPercent,b.PerGroupPercent)
            CollectionAssert.AreEqual(a.PlotValues,b.PlotValues) : CollectionAssert.AreEqual(a.PerGroupDensity,b.PerGroupDensity) : CollectionAssert.AreEqual(a.PooledDensityContribution,b.PooledDensityContribution)
            Assert.AreEqual(CDbl(b.SampleSize),b.Counts.Sum()) : Assert.AreEqual(100.0,b.PerGroupPercent.Sum(),1E-10)
            Dim rendered=DirectCast(plot.Invoke(Nothing,New Object(){actual.Options,b,i}),Double())
            Dim direct=DirectCast(plot.Invoke(Nothing,New Object(){expected.Options,a,i}),Double())
            CollectionAssert.AreEqual(direct,rendered)
            CollectionAssert.AreEqual(If(i=0,b.PlotValues,b.PlotValues.Select(Function(v) -v).ToArray()),rendered)
        Next
    End Sub
    Private Shared Sub Capture(id As String,values As Double(),groups As String(),histogram As CategoricalHistogramResult)
        Dim folder=Environment.GetEnvironmentVariable("BESH_5961_CAPTURE")
        If String.IsNullOrEmpty(folder) Then Return
        IO.Directory.CreateDirectory(folder)
        Dim root=New Xml.Linq.XElement("ordinary-fd-comparison",New Xml.Linq.XAttribute("native","NOT_RUN"),New Xml.Linq.XAttribute("width",histogram.BinWidth),New Xml.Linq.XAttribute("minimum",histogram.BinMinimum),New Xml.Linq.XAttribute("maximum",histogram.BinMaximum),New Xml.Linq.XElement("observations",values.Select(Function(v,i) New Xml.Linq.XElement("row",New Xml.Linq.XAttribute("group",groups(i)),v))),New Xml.Linq.XElement("midpoints",histogram.BinMidpoints.Select(Function(v) New Xml.Linq.XElement("value",v))),histogram.Series.Select(Function(item) New Xml.Linq.XElement("series",New Xml.Linq.XAttribute("name",item.Name),New Xml.Linq.XAttribute("n",item.SampleSize),New Xml.Linq.XElement("counts",item.Counts.Select(Function(v) New Xml.Linq.XElement("value",v))),New Xml.Linq.XElement("percentages",item.PerGroupPercent.Select(Function(v) New Xml.Linq.XElement("value",v))))))
        root.Save(IO.Path.Combine(folder,id & ".xml"))
    End Sub
    <DataTestMethod> <DataRow("twenty")> <DataRow("twenty-three")> <DataRow("one-ninety-five")> <DataRow("tied")> <DataRow("negative")> <DataRow("constant")> <DataRow("zero-iqr")> <DataRow("small")> <DataRow("over-old-rank-limit")>
    Public Sub OrdinaryFdPreparationMatchesDedicatedComputationOnOriginalMeasurements(example As String)
        Dim first As Double(),second As Double()
        Select Case example
            Case "twenty"
                first=Enumerable.Range(1,20).Select(Function(i) 100.0+i*7.0).ToArray()
                second=Enumerable.Range(1,20).Select(Function(i) 200.0+i*9.0).ToArray()
            Case "twenty-three"
                first=Enumerable.Range(1,23).Select(Function(i) -200.0+i*.125).ToArray()
                second=Enumerable.Range(1,23).Select(Function(i) 300.0+i*.25).ToArray()
            Case "one-ninety-five"
                first=Enumerable.Range(1,195).Select(Function(i) -400.0+i*.75).ToArray()
                second=Enumerable.Range(1,195).Select(Function(i) 125.0+i*1.125).ToArray()
            Case "tied" : first={1,2,2,5} : second={2,4,6}
            Case "negative" : first={-12,-10,-9,-9} : second={-5,-4,-2}
            Case "constant" : first={7,7,7,7} : second={7,7,7}
            Case "zero-iqr" : first={0,0,0,0,0,0,0,0,1} : second={0,0,0,0,0,0,0,0,2}
            Case "small" : first={-2} : second={3}
            Case Else
                first=Enumerable.Range(1,130).Select(Function(i) CDbl(i)).ToArray()
                second=Enumerable.Range(131,130).Select(Function(i) CDbl(i)).ToArray()
        End Select
        Dim input=WindowsMannWhitneyChart.HistogramInput({first,second},{"A","B"})
        CollectionAssert.AreEqual(first.Concat(second).ToArray(),input.Item1)
        If example="constant" OrElse example="zero-iqr" Then
            'The exact restored engine is authority: these fixtures currently
            'throw rather than supply an FD fallback. Do not change its algorithm.
            Assert.ThrowsException(Of OverflowException)(Sub() Global.BESHStatNG.Core.CategoricalHistogramCore.Compute(input.Item1,input.Item2,OrdinaryOptions()))
            Dim noChart=WindowsMannWhitneyChart.Prepare(New MultiGroupsUnpairedData With {.X={first,second},.varNames={"A","B"}},False,False,False,False,.05)
            Dim unavailable=WindowsMannWhitneyChart.Prepare(New MultiGroupsUnpairedData With {.X={first,second},.varNames={"A","B"}},False,False,False,True,.05)
            Assert.IsNull(unavailable.Histogram) : Assert.IsFalse(String.IsNullOrEmpty(unavailable.HistogramDiagnostic))
            For t=0 To noChart.Tables.Count-1 : AssumptionReportAdapterTests.Same(noChart.Tables(t),unavailable.Tables(t)) : Next
            Return
        End If
        Dim direct=Global.BESHStatNG.Core.CategoricalHistogramCore.Compute(input.Item1,input.Item2,OrdinaryOptions())
        Dim prepared=WindowsMannWhitneyChart.Prepare(New MultiGroupsUnpairedData With {.X={DirectCast(first.Clone(),Double()),DirectCast(second.Clone(),Double())},.varNames={"A","B"}},False,False,False,True,.05)
        SameHistogram(direct,prepared.Histogram)
        Assert.AreEqual(first.Length,prepared.Histogram.Series(0).SampleSize) : Assert.AreEqual(second.Length,prepared.Histogram.Series(1).SampleSize)
        Capture(example,input.Item1,input.Item2,prepared.Histogram)
        first(0)=99999 : second(0)=99998
        Assert.AreNotEqual(99999.0,input.Item1(0),"The input adapter owns a snapshot; it must not expose admitted arrays.")
    End Sub
    <DataTestMethod> <DataRow("same","same")> <DataRow("","")> <DataRow(" ","Group 1")> <DataRow("A [sample 2]","A [sample 1]")> <DataRow("1","1.0")> <DataRow("Žluťoučký","Žluťoučký")>
    Public Sub OrdinaryLabelsRemainTwoDistinctLevelsIncludingGeneratedSuffixCollisions(firstName As String,secondName As String)
        Dim input=WindowsMannWhitneyChart.HistogramInput({New Double(){1,2,3},New Double(){4,5}},{firstName,secondName})
        Assert.AreEqual(2,input.Item2.Distinct().Count())
        Dim result=Global.BESHStatNG.Core.CategoricalHistogramCore.Compute(input.Item1,input.Item2,OrdinaryOptions())
        Assert.AreEqual(2,result.Series.Length) : Assert.AreEqual(3,result.Series(0).SampleSize) : Assert.AreEqual(2,result.Series(1).SampleSize)
        If Not String.IsNullOrWhiteSpace(firstName) Then StringAssert.Contains(result.Series(0).Name,firstName.Trim())
        If Not String.IsNullOrWhiteSpace(secondName) Then StringAssert.Contains(result.Series(1).Name,secondName.Trim())
        CollectionAssert.AreEqual(New String(){input.Item2(0),input.Item2(3)},result.Series.Select(Function(item) item.Name).ToArray())
    End Sub
    <TestMethod>
    Public Sub OrdinaryLabelsHaveNoRetiredRankLengthLimitAndHistogramFailureKeepsTables()
        Dim longName=New String("x"c,300)
        Dim prepared=WindowsMannWhitneyChart.Prepare(New MultiGroupsUnpairedData With {.X={New Double(){1,2,3},New Double(){4,5,6}},.varNames={longName,longName}},False,False,False,True,.05)
        Assert.IsNotNull(prepared.Histogram) : Assert.AreEqual("",prepared.HistogramDiagnostic)
        'A deliberately unsupported direct-producer chart input tests the plot-only
        'boundary; GUI admission still rejects nonfinite observations as before.
        Dim data As New MultiGroupsUnpairedData With {.X={New Double(){1,2,Double.PositiveInfinity},New Double(){3,4,5}},.varNames={"A","B"}}
        Dim without=WindowsMannWhitneyChart.Prepare(data,False,False,False,False,.05)
        Dim failed=WindowsMannWhitneyChart.Prepare(data,False,False,False,True,.05)
        Assert.IsNull(failed.Histogram) : Assert.IsFalse(String.IsNullOrEmpty(failed.HistogramDiagnostic))
        For t=0 To without.Tables.Count-1 : AssumptionReportAdapterTests.Same(without.Tables(t),failed.Tables(t)) : Next
        Dim writes=0,notices=0
        OptionalChartOutput.Execute(Function() True,Sub() writes+=1,Nothing,Sub(top) Throw New InvalidOperationException(failed.HistogramDiagnostic),Function() 1000.0,Nothing,Sub(ex) notices+=1)
        Assert.AreEqual(1,writes) : Assert.AreEqual(1,notices)
    End Sub
    <DataTestMethod> <DataRow(True,True)> <DataRow(True,False)> <DataRow(False,True)> <DataRow(False,False)>
    Public Sub OrdinaryAutomaticGuiAcquisitionAndPlacementUseBothLayoutsAndDestinations(wide As Boolean,bounded As Boolean)
        For Each box In {False,True}
            For Each destination In {0,1}
                Using form As New UibyID(HelpTopic.MannWhitneyTest)
                    form.OptionalChartLifecycle=Function() New WindowsDocumentLifecycle
                    form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
                    form.optOutputRange.Checked=destination=0 : form.optWorksheet.Checked=destination=1
                    form.ckEstimateOfShift.Checked=False : form.ckDescriptiveStatistics.Checked=False : form.ckBoxPlot.Checked=box
                    form.RefEdit1.txtAddress.Text="'Sheet3'!" & If(bounded,"A1:A47","$A:$A")
                    form.RefEdit2.txtAddress.Text="'Sheet3'!" & If(bounded,"B1:B47","$B:$B")
                    Dim reader As New BoundedReader
                    reader.Put(1,1,If(wide,"A","Group")) : reader.Put(1,2,If(wide,"B","Value"))
                    For j=1 To 23
                        reader.Put(j+1,1,If(wide,DirectCast(100.0+j*2,Object),"A")) : reader.Put(j+1,2,If(wide,300.0+j*3,100.0+j*2))
                        If Not wide Then reader.Put(j+24,1,"B") : reader.Put(j+24,2,300.0+j*3)
                    Next
                    form.GroupedRangeReader=reader
                    Using guard=form.BeginOptionalChartRun()
                        Dim message="",input=form.AcquireGuardedMannWhitney(message)
                        Assert.AreEqual("",message) : Assert.IsTrue(reader.MaxReadRows<=47)
                        Dim data As New MultiGroupsUnpairedData With {.X={input.X1,input.X2},.varNames={input.name1,input.name2}}
                        Dim prepared=form.PrepareMannWhitneyGui(data)
                        Assert.IsNotNull(prepared.Histogram) : Assert.AreEqual(23,prepared.Histogram.Series(0).SampleSize) : Assert.AreEqual(23,prepared.Histogram.Series(1).SampleSize)
                        Dim pair=WindowsMannWhitneyChart.HistogramInput(data.X,data.varNames)
                        SameHistogram(Global.BESHStatNG.Core.CategoricalHistogramCore.Compute(pair.Item1,pair.Item2,OrdinaryOptions()),prepared.Histogram)
                        guard.FreezeInput()
                        Dim acquired="",writes=0,draws=0,boxes=0,moves=0
                        OptionalChartOutput.AcquireTarget(form.SelectedOptionalDestination(),Sub() acquired="workbook",Sub() acquired="worksheet",Sub() acquired="range")
                        Assert.AreEqual(If(destination=0,"range","worksheet"),acquired)
                        Dim owned As New Object,initialLeft=If(destination=0,320.0,20.0),initialTop=If(destination=0,480.0,20.0),left=initialLeft
                        Dim events As New List(Of String)
                        form.ExecuteMannWhitneyChartFirst(guard,Function() True,Function()
                            events.Add("create") : draws+=1 : Assert.AreEqual(0,writes) : Assert.AreEqual(0,boxes)
                            Assert.AreEqual(initialLeft,left) : Assert.IsTrue(initialTop>=20)
                            Return owned
                        End Function,Sub()
                            events.Add("write") : writes+=1 : left=777.0 'Post-AutoFit column position.
                        End Sub,If(box,DirectCast(Function()
                            events.Add("box") : boxes+=1 : Return 1600.0
                        End Function,Func(Of Double)),Nothing),Function() 1000.0,Sub(actual,top)
                            events.Add("move") : guard.EnsureCurrent() : moves+=1 : Assert.AreSame(owned,actual)
                            Assert.AreEqual(1,writes) : Assert.AreEqual(777.0,left) : Assert.AreEqual(If(box,1624.0,1024.0),top)
                        End Sub,Sub(actual) Assert.Fail("Completed histogram must not be discarded."),Sub(ex) Assert.Fail(ex.ToString()))
                        CollectionAssert.AreEqual(If(box,New String(){"create","write","box","move"},New String(){"create","write","move"}),events.ToArray())
                        Assert.AreEqual(1,writes) : Assert.AreEqual(1,draws) : Assert.AreEqual(1,moves) : Assert.AreEqual(If(box,1,0),boxes)
                    End Using
                End Using
            Next
        Next
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)>
    Public Sub OrdinaryAutomaticRequestIsIndependentOfAllRemainingOptions(mask As Integer)
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            form.ckEstimateOfShift.Checked=(mask And 1)<>0 : form.ckDescriptiveStatistics.Checked=(mask And 2)<>0 : form.ckBoxPlot.Checked=(mask And 4)<>0
            Dim actual=form.PrepareMannWhitneyGui(New MultiGroupsUnpairedData With {.X={New Double(){1,2,2,5,7,8},New Double(){2,4,6,9,10,11}},.varNames={"A","B"}})
            Assert.IsNotNull(actual.Histogram)
            Assert.AreEqual(CategoricalHistogramBinningRule.FreedmanDiaconis,actual.Histogram.Options.BinningRule)
            Assert.AreEqual((mask And 4)<>0,actual.Box IsNot Nothing)
        End Using
    End Sub
    <TestMethod>
    Public Sub ProductionRoutesCallOrdinaryComputeAndAddChartWithoutASecondMwCalculation()
        Dim flags=Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Public Or Reflection.BindingFlags.Static Or Reflection.BindingFlags.Instance
        Assert.IsTrue(CallsMethod(GetType(WindowsMannWhitneyChart).GetMethod("Prepare",flags),"BESHStatNG.Excel.Common.MannWhitneyApplicationService","PrepareCompatibilityInput"))
        Assert.IsTrue(CallsMethod(GetType(MannWhitneyApplicationService).GetMethod("PrepareCompatibilityInput",flags),"BESHStatNG.Excel.Common.MannWhitneyApplicationService","Prepare"))
        Assert.IsTrue(CallsMethod(GetType(MannWhitneyApplicationService).GetMethod("Prepare",flags),"BESHStatNG.Core.CategoricalHistogramCore","Compute"))
        Assert.IsFalse(CallsMethod(GetType(WindowsMannWhitneyChart).GetMethod("Prepare",flags),"BESHStatNG.Core.nonparametric.MannWhitney","Compute"))
        Assert.IsTrue(CallsMethod(GetType(UibyID).GetMethod("PrepareMannWhitneyHistogram", flags),
            "BESHStatNG.CategoricalHistogramExcel", "AddOwnedChart"))
        Assert.IsTrue(CallsMethod(GetType(UibyID).GetMethod("RunCategoricalHistogram", flags),
            "BESHStatNG.CategoricalHistogramExcel", "AddChart"))
    End Sub
    <TestMethod>
    Public Sub OwnerChartFirstSequenceRejectsReportFirstOrder()
        Dim events As New List(Of String)
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            form.ExecuteOptionalChart(Nothing,Function() True,Sub() events.Add("write"),Function()
                events.Add("box") : Return 200.0
            End Function,Sub(top) events.Add("create"),Function() 100.0,Nothing)
        End Using
        Assert.ThrowsException(Of AssertFailedException)(Sub() CollectionAssert.AreEqual(New String(){"create","write","box","move"},events.ToArray()))
        CollectionAssert.AreEqual(New String(){"write","box","create"},events.ToArray(),"Shared Cochran/default order is unchanged.")
        CaptureChartFirst("default-report-first",events)
        events.Clear()
        Dim owned As New Object
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            form.ExecuteMannWhitneyChartFirst(Nothing,Function() True,Function()
                events.Add("create") : Return owned
            End Function,Sub() events.Add("write"),Function()
                events.Add("box") : Return 200.0
            End Function,Function() 100.0,Sub(actual,top)
                Assert.AreSame(owned,actual) : Assert.AreEqual(224.0,top) : events.Add("move")
            End Sub,Sub(actual) Assert.Fail("Successful chart discarded"),Nothing)
        End Using
        CaptureChartFirst("MW-chart-first",events)
        CollectionAssert.AreEqual(New String(){"create","write","box","move"},events.ToArray())
        Dim command = GetType(UibyID).GetMethod("RunMannWhitney", Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Instance)
        Assert.IsTrue(CallsMethod(command, "BESHStatNG.StatisticalOutputSession", "PublishWorksheetReport"))
        Assert.IsFalse(CallsMethod(command, "BESHStatNG.UibyID", "ExecuteMannWhitneyChartFirst"))
    End Sub
    <DataTestMethod>
    <DataRow("decline")> <DataRow("unavailable")> <DataRow("create-fault")> <DataRow("create-null")>
    <DataRow("write-fault")> <DataRow("box-fault")> <DataRow("move-fault")>
    <DataRow("create-fault-write-fault")> <DataRow("create-fault-box-fault")>
    <DataRow("retire-before")> <DataRow("retire-create")> <DataRow("retire-write")>
    <DataRow("retire-before-box")> <DataRow("retire-box")> <DataRow("retire-move")>
    <DataRow("cancel-create")> <DataRow("cancel-move")> <DataRow("lifecycle-create")> <DataRow("lifecycle-move")>
    Public Sub ChartFirstFaultsKeepHonestReportAndOwnedCleanupContracts(mode As String)
        Dim events As New List(Of String),owned As New Object,preexisting As New Object,retained As Object=Nothing
        Dim current=mode<>"retire-before",writes=0,boxes=0,moves=0,notices=0,deletes=0
        Dim writeError As New InvalidOperationException("write"),boxError As New InvalidOperationException("box"),caught As Exception=Nothing
        Using guard As New OptionalChartInputGuard(New WindowsDocumentLifecycle,Function() current)
            Using form As New UibyID(HelpTopic.MannWhitneyTest)
                Try
                    form.ExecuteMannWhitneyChartFirst(guard,Function() mode<>"decline",Function()
                        events.Add("create")
                        If mode="cancel-create" Then Throw New OperationCanceledException()
                        If mode="lifecycle-create" Then Throw New DocumentLifecycleException(DocumentInvalidationReason.DocumentChanged)
                        If mode="create-null" Then Return Nothing
                        If mode="unavailable" OrElse mode.StartsWith("create-fault",StringComparison.Ordinal) Then Throw New InvalidOperationException("chart unavailable")
                        retained=owned
                        If mode="retire-create" Then current=False
                        Return owned
                    End Function,Sub()
                        events.Add("write") : writes+=1
                        If mode.EndsWith("write-fault",StringComparison.Ordinal) Then Throw writeError
                        If mode="retire-write" Then current=False
                    End Sub,Function()
                        events.Add("box") : boxes+=1
                        If mode.EndsWith("box-fault",StringComparison.Ordinal) Then Throw boxError
                        If mode="retire-box" Then current=False
                        Return 200.0
                    End Function,Function()
                        If mode="retire-before-box" Then current=False
                        Return 250.0 'Report taller than box; never include provisional histogram.
                    End Function,Sub(actual,top)
                        events.Add("move") : moves+=1 : Assert.AreSame(owned,actual) : Assert.AreEqual(274.0,top)
                        If mode="cancel-move" Then Throw New OperationCanceledException()
                        If mode="lifecycle-move" Then Throw New DocumentLifecycleException(DocumentInvalidationReason.DocumentChanged)
                        If mode="move-fault" Then Throw New InvalidOperationException("move")
                        If mode="retire-move" Then current=False
                    End Sub,Sub(actual)
                        events.Add("delete") : deletes+=1 : Assert.AreSame(owned,actual) : Assert.AreNotSame(preexisting,actual)
                    End Sub,Sub(ex)
                        events.Add("notice") : notices+=1 : Assert.AreEqual(1,writes) : Assert.AreEqual(1,boxes)
                        If retained IsNot Nothing Then Assert.AreEqual(1,deletes,"Clean provisional histogram before showing the notice.")
                    End Sub)
                Catch ex As Exception
                    caught=ex
                End Try
            End Using
        End Using
        CaptureChartFirst("fault-" & mode,events)
        Dim ordinaryNotice={"unavailable","create-fault","create-null","move-fault"}.Contains(mode)
        Assert.AreEqual(If(ordinaryNotice,1,0),notices)
        If mode="decline" Then Assert.AreEqual(0,events.Count)
        If mode.EndsWith("write-fault",StringComparison.Ordinal) Then Assert.AreSame(writeError,caught)
        If mode.EndsWith("box-fault",StringComparison.Ordinal) Then Assert.AreSame(boxError,caught)
        If mode.StartsWith("retire-",StringComparison.Ordinal) OrElse mode.StartsWith("lifecycle-",StringComparison.Ordinal) Then Assert.IsInstanceOfType(caught,GetType(DocumentLifecycleException))
        If mode.StartsWith("cancel-",StringComparison.Ordinal) Then Assert.IsInstanceOfType(caught,GetType(OperationCanceledException))
        If ordinaryNotice OrElse mode="decline" Then Assert.IsNull(caught)
        Assert.AreEqual(If(retained IsNot Nothing,1,0),deletes)
        Assert.IsTrue(writes<=1 AndAlso boxes<=1 AndAlso moves<=1 AndAlso notices<=1)
        If mode="retire-create" OrElse mode="cancel-create" OrElse mode="lifecycle-create" OrElse mode="retire-before" Then Assert.AreEqual(0,writes)
        If mode="retire-write" OrElse mode.EndsWith("write-fault",StringComparison.Ordinal) OrElse mode="retire-before-box" Then Assert.AreEqual(0,boxes)
    End Sub
    <TestMethod>
    Public Sub ChartFirstCancellationBeforeConsentDoesNothing()
        Assert.ThrowsException(Of OperationCanceledException)(Sub() MannWhitneyChartOutput.Execute(Of Object)(Function()
            Assert.Fail("Consent reached after cancellation") : Return True
        End Function,Function()
            Assert.Fail("Creation reached after cancellation") : Return Nothing
        End Function,Sub() Assert.Fail("Write"),Nothing,Function() 0.0,Sub(chart,top) Assert.Fail("Move"),Sub(chart) Assert.Fail("Delete"),Function() True))
    End Sub
    Private Shared Sub CaptureChartFirst(id As String,events As IEnumerable(Of String))
        Dim folder=Environment.GetEnvironmentVariable("BESH_5961_CAPTURE")
        If String.IsNullOrEmpty(folder) Then Return
        IO.Directory.CreateDirectory(folder)
        IO.File.WriteAllLines(IO.Path.Combine(folder,id & ".txt"),events)
    End Sub
    Private Shared Function CallsMethod(root As Reflection.MethodBase,targetType As String,target As String) As Boolean
        Dim pending As New Queue(Of Reflection.MethodBase),seen As New HashSet(Of Integer)
        pending.Enqueue(root)
        While pending.Count>0 AndAlso seen.Count<128
            Dim method=pending.Dequeue()
            If Not seen.Add(method.MetadataToken) Then Continue While
            Dim body=method.GetMethodBody()
            If body Is Nothing Then Continue While
            Dim bytes=body.GetILAsByteArray()
            For i=0 To bytes.Length-5
                Dim at= -1
                If bytes(i)=&H28 OrElse bytes(i)=&H6F Then at=i+1
                If i<bytes.Length-5 AndAlso bytes(i)=&HFE AndAlso bytes(i+1)=&H6 Then at=i+2
                If at<0 OrElse at+4>bytes.Length Then Continue For
                Try
                    Dim called=method.Module.ResolveMethod(BitConverter.ToInt32(bytes,at))
                    If called.Name=target AndAlso called.DeclaringType.FullName=targetType Then Return True
                    If called.Module Is root.Module AndAlso called.DeclaringType.FullName.StartsWith(root.DeclaringType.FullName,StringComparison.Ordinal) Then pending.Enqueue(called)
                Catch ex As ArgumentException
                End Try
            Next
        End While
        Return False
    End Function
End Class
