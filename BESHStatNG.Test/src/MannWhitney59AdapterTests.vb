Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.ExcelCommon
Imports BESHStatNG.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MannWhitney59AdapterTests

    Friend Class BoundedReader
        Inherits DunnettInputFollowupTests.GridReader
        Implements IColumnBounds59
        Public OnBounds As System.Action
        Public Function BoundColumn(address As String) As String Implements IColumnBounds59.BoundColumn
            OnBounds?.Invoke()
            Return MannWhitneyRangeReader59.ResolveBound(address,Function(qualified)
                Dim col=WindowsInputRanges55.Columns(qualified)(0).StartColumn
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
            form.GroupedRangeReader55=reader
            form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
            Dim runs As New List(Of TwoGroupsData)
            For Each bounded In {True,False}
                form.RefEdit1.txtAddress.Text="'Sheet7'!" & If(bounded,"A1:A9","$A:$A")
                form.RefEdit2.txtAddress.Text="'Sheet7'!" & If(bounded,"B1:B9","$B:$B")
                Dim message="" : runs.Add(form.AcquireMannWhitneyInput59(message))
                Assert.AreEqual("",message)
                CollectionAssert.AreEqual(first,runs.Last().X1) : CollectionAssert.AreEqual(second,runs.Last().X2)
            Next
            CollectionAssert.AreEqual(runs(0).X1,runs(1).X1) : CollectionAssert.AreEqual(runs(0).X2,runs(1).X2)
            Assert.IsTrue(reader.MaxReadRows<=9)
        End Using
        Using other As New UibyID(HelpTopic.OneWayANOVA)
            Assert.ThrowsException(Of InvalidOperationException)(Sub() other.PrepareMannWhitneyGui61(Nothing))
        End Using
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)>
    Public Sub ActualProducerKeepsEveryLegacyTableCellTypeFormatAndFlagCombination(mask As Integer)
        For Each n In {6,26}
            For Each alpha In {.05,.01}
                Dim raw={Enumerable.Range(1,n).Select(Function(i) CDbl(i)).ToArray(),Enumerable.Range(2,n-1).Select(Function(i) CDbl(i)).ToArray()},names={"first","second"},shift=(mask And 1)<>0,desc=(mask And 2)<>0,box=(mask And 4)<>0
                Dim baseline As New nonparametric.MannWhitney(raw.Select(Function(g) DirectCast(g.Clone(),Double())).ToArray(),names(0),names(1))
                baseline.Compute() : If shift Then baseline.ComputeShift(alpha)
                Dim expected=baseline.wrapResults()
                Dim legacy As New MultiGroupsUnpairedData With {.X=raw.Select(Function(g) DirectCast(g.Clone(),Double())).ToArray(),.varNames=names}
                If desc Then expected.Add(WindowsAssumptionReportAdapter.Descriptive(legacy))
                If box Then
                    Dim summary=DirectCast(Activator.CreateInstance(GetType(graphics.BoxPlot),New Object(){legacy.X,names,Nothing,""}),graphics.BoxPlot)
                    summary.Calculate() : summary.CalcForPlotting() : expected.Add(summary.wrapResults())
                End If
                For Each plot In {False,True}
                    Dim actual=WindowsMannWhitney59.Prepare(New MultiGroupsUnpairedData With {.X=raw.Select(Function(g) DirectCast(g.Clone(),Double())).ToArray(),.varNames=names},shift,desc,box,plot,alpha)
                    Assert.AreEqual(expected.Count,actual.Tables.Count)
                    For t=0 To expected.Count-1 : AssumptionReport06AdapterTests.Same(expected(t),actual.Tables(t)) : Next
                Next
            Next
        Next
    End Sub
    <DataTestMethod> <DataRow("success")> <DataRow("decline")> <DataRow("write-fault")> <DataRow("chart-fault")> <DataRow("cancel")>
    Public Sub ShippingOptionalOutputBoundaryGatesWriterBoxPlacementAndChart(mode As String)
        Dim events As New List(Of String),wrote=False
        Try
            OptionalChartOutput61.Execute(Function() mode<>"decline",Sub()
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
                    If method.Module.ResolveMethod(BitConverter.ToInt32(bytes,i+1)).Name="ExecuteOptionalChart61" Then found=True
                Catch ex As ArgumentException
                End Try
            Next
            Assert.IsTrue(found,methodName)
        Next
    End Sub
    <TestMethod>
    Public Sub SeparateWideSheetContextAndCombinedBudgetArePreservedBeforeReads()
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            Dim reader As New BoundedReader
            reader.Put(1,1,"A") : reader.Put(1,2,"B")
            reader.Put(2,1,1.0) : reader.Put(3,1,2.0) : reader.Put(4000,1,17.0)
            reader.Put(2,2,3.0) : reader.Put(3,2,4.0)
            form.GroupedRangeReader55=reader : form.optByColumn.Checked=True
            form.RefEdit1.txtAddress.Text="'Sheet7'!A:A" : form.RefEdit2.txtAddress.Text="'Other sheet'!B:B"
            Dim message="",data=form.AcquireMannWhitneyInput59(message)
            Assert.AreEqual("",message) : CollectionAssert.AreEqual(New Double(){1,2,17},data.X1)
            CollectionAssert.AreEqual(New Double(){3,4},data.X2)
            Assert.IsTrue(reader.Reads.Any(Function(a) a.Contains("Other sheet")))
            Assert.AreEqual(4000,reader.MaxReadRows)
            reader.Reads.Clear()
            form.RefEdit1.txtAddress.Text="'Sheet7'!A1:A6000" : form.RefEdit2.txtAddress.Text="'Other sheet'!B1:B6000"
            Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() form.AcquireMannWhitneyInput59(message))
            Assert.AreEqual(0,reader.Reads.Count)
        End Using
    End Sub
    <TestMethod>
    Public Sub RealOptionalInputGuardRejectsChangedDataOrUiAndFreezesBeforeOwnedOutput()
        Dim context As New DocumentLifecycleSnapshot("book","sheet","Sheet7"),current=True,doc As New WindowsDocumentLifecycle
        Dim lease=doc.Watch(Function() context)
        Using guard As New OptionalChartInputGuard61(doc,Function() current,{lease})
            guard.EnsureCurrent() : guard.NoticeDataChange("unrelated","sheet") : guard.EnsureCurrent()
            guard.NoticeDataChange("book","sheet")
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
        End Using
        doc=New WindowsDocumentLifecycle : lease=doc.Watch(Function() context)
        Using guard As New OptionalChartInputGuard61(doc,Function() current,{lease})
            guard.FreezeInput() : guard.EnsureCurrent()
            current=False
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
        End Using
        Using form As New UibyID(HelpTopic.MannWhitneyTest)
            form.OptionalChartLifecycle61=Function() New WindowsDocumentLifecycle
            form.RefEdit1.txtAddress.Text="'Sheet7'!A:A" : form.RefEdit2.txtAddress.Text="'Sheet7'!B:B"
            Using guard=form.CaptureOptionalChartInput61(True)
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
            form.OptionalChartLifecycle61=Function() sourceDoc : form.OptionalChartDestination61=Function() targetDoc
            form.optByColumn.Checked=True
            form.RefEdit1.txtAddress.Text="'Sheet7'!A:A" : form.RefEdit2.txtAddress.Text="'Sheet7'!B:B"
            Dim reader As New BoundedReader
            reader.Put(1,1,"Starch") : reader.Put(1,2,"Cereals")
            For r=2 To 7 : reader.Put(r,1,CDbl(r)) : reader.Put(r,2,CDbl(r+2)) : Next
            form.GroupedRangeReader55=reader
            Using guard=form.BeginOptionalChartRun61()
                Assert.ThrowsException(Of InvalidOperationException)(Sub() form.BeginOptionalChartRun61())
                reader.OnBounds=Sub() sourceLease.Invalidate(DocumentInvalidationReason.DocumentChanged)
                Dim errorText=""
                Assert.ThrowsException(Of DocumentLifecycleException)(Sub() form.AcquireGuardedMannWhitney61(errorText))
            End Using
        End Using
        sourceDoc=New WindowsDocumentLifecycle : targetDoc=New WindowsDocumentLifecycle
        sourceDoc.Watch(Function() source) : targetDoc.Watch(Function() target)
        Using guard As New OptionalChartInputGuard61(sourceDoc,Function() True,Nothing,targetDoc)
            guard.FreezeInput() : guard.EnsureCurrent()
            target=New DocumentLifecycleSnapshot("target","replacement","Output")
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
        End Using
        target=New DocumentLifecycleSnapshot("target","out","Output")
        sourceDoc=New WindowsDocumentLifecycle : targetDoc=New WindowsDocumentLifecycle
        targetDoc.Watch(Function() target)
        Using guard As New OptionalChartInputGuard61(sourceDoc,Function() True,Nothing,targetDoc)
            guard.FreezeInput()
            Dim wrote=False
            Using form As New UibyID(HelpTopic.MannWhitneyTest)
                Assert.ThrowsException(Of DocumentLifecycleException)(Sub() form.ExecuteOptionalChart61(guard,Function()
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
        Using guard As New OptionalChartInputGuard61(doc,Function() current)
            Dim progress=New GuardedChartProgress61(guard,New ProgressAction With {.Work=Sub() current=False})
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() progress.Report(50))
        End Using
        Dim wrote=False,noticed=False
        OptionalChartOutput61.Execute(Function() True,Sub() wrote=True,Nothing,Sub(top) Throw New InvalidOperationException("draw"),Function() 987.0,Nothing,Sub(ex) noticed=True)
        Assert.IsTrue(wrote AndAlso noticed)
        'No new chart => no report-bottom read. Existing optional box remains.
        Dim boxes=0
        OptionalChartOutput61.Execute(Function() True,Sub() wrote=True,Function()
            boxes+=1 : Return 1600.0
        End Function,Nothing,Function()
            Throw New InvalidOperationException("must not read extent")
            Return 0.0
        End Function)
        Assert.AreEqual(1,boxes)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() OptionalChartOutput61.Execute(Function() True,Sub() wrote=True,Nothing,Sub(top) Throw New OperationCanceledException(),Function() 987.0,Nothing,Sub(ex) Assert.Fail("Cancellation must propagate")))
    End Sub
End Class
